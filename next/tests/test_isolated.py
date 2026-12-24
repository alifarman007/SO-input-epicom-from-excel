"""next_so.isolated: the reading in a process of its own, so that nothing in a file can stop the caller (the portal).

Never give far_twin() to a function of next_so that reads in this process: calamine would make pytest die."""

import io
import struct
import sys
import time
import zipfile
import zlib

import openpyxl
import pytest

import next_so
from helpers import Delivery, Item, report_file, to_bytes
from next_so import InputFileError, UnreadableFile, isolated
from next_so.isolated import Busy, ChildError, ReaderStopped

REPORT = report_file([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20])])])
SHEET = "xl/worksheets/sheet1.xml"
HEADER = ("import json, sys\nheader = json.loads(sys.stdin.buffer.readline())\nsys.path[:0] = header['path']\n")


def far_twin(far: str = "XFD1048576") -> bytes:
    """A workbook whose sheet 'Data' Python's zipfile reads as A1:B1, while calamine (the Rust zip crate) reads a twin
    from A1 to ``far``: the twin's Info-ZIP Unicode Path field (version 2: Python takes version 1 only) gives it the name
    of the sheet's part. next_so measures the near part, calamine reads the far one: with XFD1048576 calamine asks for
    550 GB and the process dies (round 3, R3A-01). The portal is safe because it reads in a process of its own."""
    book = openpyxl.Workbook()
    book.active.title = "Data"
    book.active["A1"], book.active["B1"] = "Item Number", 1
    row = "".join(ch for ch in far if ch.isdigit())
    xml = ('<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
           f'2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="{row}"><c r="{far}"><v>1</v></c>'
           '</row></sheetData></worksheet>').encode()
    raw = b"xl/worksheets/twin.xml"
    field = struct.pack("<BL", 2, zlib.crc32(raw)) + SHEET.encode()
    twin = zipfile.ZipInfo(raw.decode())
    twin.compress_type = zipfile.ZIP_DEFLATED
    twin.extra = struct.pack("<HH", 0x7075, len(field)) + field
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(to_bytes(book))) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            target.writestr(info.filename, source.read(info))
        target.writestr(twin, xml)
    return out.getvalue()


def without_time(report):
    """The report without generated_at (the time it was made, to the second: two readings may differ by one)."""
    return {key: value for key, value in report.items() if key != "generated_at"}


def test_the_same_report_as_in_this_process():
    assert without_time(isolated.extract_orders(REPORT, name="x.xlsx")) == without_time(
        next_so.extract_orders(REPORT, name="x.xlsx"))
    assert isolated.is_order_file(REPORT) is True


def test_other_files():
    other = openpyxl.Workbook()
    other.active["A1"] = "Style"
    data = to_bytes(other)
    assert isolated.is_order_file(data) is False and isolated.is_order_file(b"not a workbook") is False
    with pytest.raises(InputFileError) as found:
        isolated.extract_orders(data, name="other.xlsx")
    with pytest.raises(InputFileError) as here:
        next_so.extract_orders(data, name="other.xlsx")
    assert str(found.value) == str(here.value) and type(found.value) is type(here.value)


def test_the_twin_is_measured_near_but_read_far():
    """The same file with the far cell in XFD200 (3,276,800 cells: safe to read here): next_so measures the near part,
    calamine reads the twin, and only the check after calamine's reading stops it."""
    book = next_so.open_workbook(far_twin("XFD200"))
    try:
        assert book.scan("Data").extent.cells == 2                            # A1:B1, as Python's zipfile reads it
        with pytest.raises(UnreadableFile, match="its cells reach column XFD and row 200"):
            book.read("Data")                                                 # calamine read A1:XFD200
    finally:
        book.close()


def test_a_file_that_kills_the_reading_does_not_kill_the_caller(caplog):
    data = far_twin()
    started = time.perf_counter()
    assert isolated.is_order_file(data) is False
    with pytest.raises(ReaderStopped) as found:
        isolated.extract_orders(data, name="twin.xlsx")
    assert time.perf_counter() - started < 20
    assert str(found.value) == "'twin.xlsx' is not read: the reader stopped while reading it (it ran out of memory)."
    assert isinstance(found.value, UnreadableFile) and "memory allocation" in found.value.details
    logged = [r.getMessage() for r in caplog.records if r.name == "next_so.isolated"]
    assert len(logged) == 2 and all("gave no answer: exit code" in text for text in logged)      # (the check, the reading)


def test_a_reader_that_dies():
    with pytest.raises(ReaderStopped, match="the reader stopped while reading it.$"):
        isolated._run("extract_orders", REPORT, {"name": "x.xlsx"}, 30, 0, boot="import os; os._exit(3)")


def test_a_reader_that_takes_too_long():
    """The child ends itself (faulthandler's watchdog), also inside C code that holds the GIL, and also after it wrote
    something else to stderr first."""
    boot = HEADER + ("import faulthandler, time\nfaulthandler.dump_traceback_later(header['timeout'], exit=True)\n"
                     "sys.stderr.write('a warning first\\n'); sys.stderr.flush()\ntime.sleep(60)\n")
    started = time.perf_counter()
    with pytest.raises(ReaderStopped, match="reading it took more than 1 seconds"):
        isolated._run("extract_orders", REPORT, {"name": "x.xlsx"}, 1, 0, boot=boot)
    assert time.perf_counter() - started < 10
    started = time.perf_counter()                       # the real child, with a time limit it cannot keep
    with pytest.raises(ReaderStopped, match="took more than 0.3 seconds"):
        isolated._run("extract_orders", slow_file(), {"name": "x.xlsx"}, 0.3, isolated.EXTRACT_MEMORY)
    assert time.perf_counter() - started < 10


def slow_file() -> bytes:
    """A workbook whose sheet is 1,500,000 empty cells: measuring it takes seconds (a cell without a value is no value)."""
    book = openpyxl.Workbook()
    book.active.title = "Data"
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(to_bytes(book))) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info)
            if info.filename == SHEET:
                data = (b'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/'
                        b'spreadsheetml/2006/main"><sheetData><row r="1">' + b"<c/>" * 1_500_000 +
                        b"</row></sheetData></worksheet>")
            target.writestr(info.filename, data)
    return out.getvalue()


@pytest.mark.skipif(sys.platform != "win32" and not sys.platform.startswith("linux"), reason="no memory limit here")
def test_the_memory_limit():
    boot = HEADER + ("from next_so.isolated import _MARK, limit_memory\ncapped = limit_memory(header['memory'])\n"
                     "block = bytearray(600 * 1024 * 1024)\n"
                     "sys.stdout.buffer.write(_MARK + json.dumps({'ok': True, 'value': capped}).encode())\n")
    with pytest.raises(ReaderStopped, match="it ran out of memory"):
        isolated._run("x", b"", {}, 60, 256 * 1024 * 1024, boot=boot)
    assert isolated._run("x", b"", {}, 60, 0, boot=boot) is False       # (no limit: the block is there)


def test_what_the_child_prints_before_its_answer_does_not_count():
    boot = HEADER + ("from next_so.isolated import _MARK\nprint('{\"ok\": true, \"value\": \"printed\"}')\n"
                     "sys.stdout.flush()\nsys.stdout.buffer.write(_MARK + json.dumps({'ok': True, 'value': 'answer'}).encode())\n")
    assert isolated._run("x", b"", {}, 30, 0, boot=boot) == "answer"
    with pytest.raises(ReaderStopped):                      # no answer at all: only what was printed
        isolated._run("x", b"", {}, 30, 0, boot=HEADER + "print('{\"ok\": true, \"value\": 1}')\n")


@pytest.mark.parametrize("panic, message", [
    ("PyObject pointer is null", "reading it needs more memory than is allowed (512 MB)"),   # pyo3, at the memory limit
    ("TimeDelta::milliseconds out of bounds", "the Excel reader could not read it"),
])
def test_a_panic_inside_calamine_is_a_file_that_cannot_be_read(panic, message):
    """A Rust panic in python-calamine (pyo3's PanicException) is a file it cannot read, not a bug of next_so:
    ReaderStopped with a plain message (the panic's text goes to the log), not ChildError."""
    boot = HEADER + ("from next_so.isolated import _child\nclass PanicException(BaseException):\n    pass\n"
                     "import next_so.builder\ndef panic(data, **kwargs):\n"
                     f"    raise PanicException({panic!r})\n"
                     "next_so.builder.extract_orders = panic\n_child(header)\n")
    with pytest.raises(ReaderStopped) as found:
        isolated._run("extract_orders", REPORT, {"name": "x.xlsx"}, 30, isolated.EXTRACT_MEMORY, boot=boot)
    assert str(found.value) == f"'x.xlsx' is not read: {message}." and panic in found.value.details


def test_a_report_too_big_to_send(monkeypatch):
    """Round 4: a 22 KB file made a 225 MB report (a 5,000,000-character description in every line's style), held
    whole by the portal. The child sends at most MAX_ANSWER bytes."""
    monkeypatch.setattr(isolated, "MAX_ANSWER", 1000)
    with pytest.raises(ReaderStopped, match=r"its report would be 0 MB of data, more than the 0 MB of data that are "
                                            r"taken \(far too many order lines, or a text far too long\)") as found:
        isolated.extract_orders(REPORT, name="x.xlsx")
    assert found.value.kind == "too_big"


def test_busy_when_no_child_can_start(monkeypatch):
    monkeypatch.setattr(isolated, "WAIT_SECONDS", 0.1)
    taken = [isolated._slots.acquire(timeout=1) for _ in range(isolated.MAX_CHILDREN)]
    try:
        assert all(taken)
        with pytest.raises(Busy, match="other files are being read"):
            isolated.extract_orders(REPORT, name="x.xlsx")
        with pytest.raises(Busy):
            isolated.is_order_file(REPORT)
    finally:
        for _ in taken:
            isolated._slots.release()


def test_a_fault_of_the_setup_is_no_fault_of_the_file(monkeypatch):
    """A child that cannot import next_so, or cannot be started at all: ChildError (the portal: INTERNAL_ERROR, with an
    id), not ReaderStopped (which tells the user to mend the file)."""
    with pytest.raises(ChildError, match="the reader process failed before it read the file .*ModuleNotFoundError"):
        isolated._run("extract_orders", REPORT, {}, 30, 0, boot=HEADER + "import no_such_module_here\n")
    monkeypatch.setattr(sys, "executable", "C:/no/such/python.exe")
    with pytest.raises(ChildError, match="the reader process could not be started"):
        isolated.extract_orders(REPORT, name="x.xlsx")
    assert isolated.is_order_file(REPORT) is False


def test_the_name_of_the_file_is_in_the_log(caplog):
    """Round 5: every failed check was logged as 'upload.xlsx'."""
    assert isolated.is_order_file(far_twin(), name="My Next order.xlsx") is False
    assert any("the reader of 'My Next order.xlsx' (is_order_file" in r.getMessage() for r in caplog.records)


def test_the_check_passes_over_sheets_too_big_for_a_report_at_once():
    """Round 6: a 65 KB file of 64 MB of empty cells kept a check child busy for its whole time limit (a burst of them
    made real uploads wait for BUSY). The check passes over a sheet of more than CHECK_PART bytes of XML at once."""
    book = openpyxl.Workbook()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(to_bytes(book))) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info)
            if info.filename == SHEET:
                data = (b'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/'
                        b'main"><sheetData><row r="1">' + b"<c/>" * (isolated.CHECK_PART // 4 + 10) +
                        b"</row></sheetData></worksheet>")
            target.writestr(info.filename, data)
    started = time.perf_counter()
    assert isolated.is_order_file(out.getvalue()) is False
    assert time.perf_counter() - started < 3


def test_a_bug_in_the_reader_is_logged(caplog):
    with pytest.raises(ChildError):
        isolated._run("nothing", REPORT, {"name": "x.xlsx"}, 30, isolated.EXTRACT_MEMORY)
    assert any("the reader of 'x.xlsx' (nothing) failed: ValueError" in r.getMessage() for r in caplog.records)


def test_an_old_xls_may_take_more_memory():
    """calamine reads the sheets of an .xls whole before they can be measured (Excel's largest takes 671 MB)."""
    xls = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(100)
    assert isolated._memory(xls, None, isolated.CHECK_MEMORY) == isolated.XLS_MEMORY
    assert isolated._memory(REPORT, None, isolated.CHECK_MEMORY) == isolated.CHECK_MEMORY
    assert isolated._memory(xls, 1234, isolated.CHECK_MEMORY) == 1234


def test_a_failure_after_the_file_was_read_is_the_files():
    """Round 5: a traceback in stderr made any later failure a fault of the setup (500). Once the child has the file
    (its marker in stderr), a failure is ReaderStopped."""
    boot = HEADER + ("from next_so.isolated import _READING\nsys.stdin.buffer.read()\n"
                     "sys.stderr.buffer.write(_READING + b'\\n')\n"
                     "sys.stderr.write('Exception ignored in: x\\nTraceback (most recent call last):\\nValueError\\n')\n"
                     "sys.stderr.flush()\nimport os\nos._exit(3)\n")
    with pytest.raises(ReaderStopped, match="the reader stopped while reading it.$"):
        isolated._run("extract_orders", REPORT, {"name": "x.xlsx"}, 30, 0, boot=boot)


def test_a_bug_in_the_reader():
    with pytest.raises(ChildError, match="ValueError in the reader process: no function 'nothing'") as found:
        isolated._run("nothing", REPORT, {}, 30, isolated.EXTRACT_MEMORY)
    assert "Traceback" in "".join(getattr(found.value, "__notes__", []))
