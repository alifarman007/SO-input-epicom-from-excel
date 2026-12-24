"""What must not stop the program: a value far out in a sheet (python-calamine would allocate rows x columns cells in
one piece and the process would die, with no Python exception), numbers too big to round, codes of thousands of
digits. Every such file gives an InputFileError or a report, never a crash."""

import io
import json
import os
import struct
import subprocess
import sys
import time
import warnings
import zipfile
import zlib
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from helpers import Delivery, Item, codes, quantities, report_file, to_bytes, workbook
import next_so
from next_so import extract_orders, is_order_file
from next_so import builder, excel
from next_so.excel import MAX_CELLS, Extent, NumberTooBig, open_workbook, parse_number

SRC = Path(__file__).resolve().parents[1] / "src"


def one(quantities, **fields):
    return [Item(355889, "PULL ON BROWN BG", [Delivery(quantities, **fields)])]


def messages(report):
    return [issue["message"] for issue in report["errors"]]


# --- a value far out in a sheet ----------------------------------------------------------------------

def far_files(folder: Path) -> None:
    """data.xlsx: any workbook with a value in XFD1048576 (550 GB as calamine reads it); report.xlsx: a Next report
    with such a value on a second sheet; far_report.xlsx: on the report sheet itself; styled.xlsx: only a format there."""
    other = openpyxl.Workbook()
    other.active.title = "Data"
    other.active["A1"], other.active["XFD1048576"] = "hello", "x"
    (folder / "data.xlsx").write_bytes(to_bytes(other))
    book, _ = workbook(one([10, 20]), more={"Sheet1": [["summary"]]})
    book["Sheet1"]["XFD1048576"] = "x"
    (folder / "report.xlsx").write_bytes(to_bytes(book))
    book, _ = workbook(one([10, 20]))
    book.active["XFD1048576"] = "x"
    (folder / "far_report.xlsx").write_bytes(to_bytes(book))
    book, _ = workbook(one([10, 20]))
    book.active["XFD1048576"].font = openpyxl.styles.Font(bold=True)
    (folder / "styled.xlsx").write_bytes(to_bytes(book))


CHILD = """
import json, sys
from pathlib import Path
from next_so import InputFileError, extract_orders, is_order_file
out = {}
for path in sorted(Path(sys.argv[1]).glob("*.xlsx")):
    data = path.read_bytes()
    try:
        report = extract_orders(data, name=path.name)
        read = [report["status"], len(report["orders"]), [w["code"] for w in report["warnings"]]]
    except InputFileError as exc:
        read = str(exc)
    out[path.name] = [is_order_file(data), read]
print(json.dumps(out))
"""


OLD_COPY_CHILD = """
import json, sys
from next_so import extract_orders
report = extract_orders(open(sys.argv[1], "rb").read(), name="x.xlsx")
print(json.dumps([report["status"], report["source"]["sheet"], [e["code"] for e in report["errors"]],
                  [w["code"] for w in report["warnings"]], [e["message"] for e in report["errors"]]]))
"""


def test_a_far_value_in_the_report_does_not_switch_to_an_older_copy_unseen(tmp_path):
    """Round 4: a stray value far out in the report made it be passed over, and an older copy of the report in the next
    sheet was read instead, with PASS and no word. Now that is an error (SHEET_NOT_READ). (In a process of its own.)"""
    book, _ = workbook(one([10, 20]), more={"Old version": []})
    for row in book.active.iter_rows():
        for found in row:
            book["Old version"][found.coordinate] = found.value
    book["Old version"]["K19"] = 9
    book.active["XFD1048576"] = "x"
    (tmp_path / "old_copy.xlsx").write_bytes(to_bytes(book))
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(filter(None, [str(SRC), os.environ.get("PYTHONPATH")]))}
    done = subprocess.run([sys.executable, "-c", OLD_COPY_CHILD, str(tmp_path / "old_copy.xlsx")], capture_output=True,
                          text=True, env=env, timeout=300)
    assert done.returncode == 0, done.stderr[-2000:]
    status, sheet, errors, warnings_, messages_ = json.loads(done.stdout)
    assert (status, sheet, errors) == ("CHECK FAILED", "Old version", ["SHEET_NOT_READ"])
    assert messages_[0].startswith("Sheet 'D05273 NSL Bangladesh' is not read, as it is too big: its cells reach column "
                                   "XFD and row 1,048,576")
    assert messages_[0].endswith("Sheet 'Old version', which comes after it, is read instead: check that it is the "
                                 "report, or mend that sheet and upload the file again.")


def test_the_save_advice_is_given_once(monkeypatch):
    """Two sheets that cannot be read safely: the advice to save the file again comes once, at the end."""
    data = report_file(one([10, 20]), more={"A": [["x"]]})
    real = excel.Workbook.read

    def read(self, sheet, nrows=None):
        if sheet in ("D05273 NSL Bangladesh", "A"):
            raise excel.SheetUnreadable(self.name, sheet, "its XML is nested too deeply")
        return real(self, sheet, nrows)

    monkeypatch.setattr(excel.Workbook, "read", read)
    with pytest.raises(next_so.UnreadableFile) as found:
        extract_orders(data, name="x.xlsx")
    assert str(found.value) == (
        "No sheet of 'x.xlsx' is a Next Contract Confirmation Report that can be read. Sheet 'D05273 NSL Bangladesh' is "
        "not read, as it cannot be read safely: its XML is nested too deeply. Sheet 'A' is not read, as it cannot be read "
        "safely: its XML is nested too deeply. Open the file in Excel, save it again (as .xlsx) and use the saved file.")


def test_a_panic_inside_calamine_in_the_check_is_no_next_file(monkeypatch):
    """Round 4: a date cell holding -inf made calamine panic (pyo3's PanicException, a BaseException) right through
    is_order_file, which never raises."""
    class PanicException(BaseException):
        pass

    def panic(self, sheet, nrows=None):
        raise PanicException("TimeDelta::milliseconds out of bounds")

    monkeypatch.setattr(excel.Workbook, "read", panic)
    assert is_order_file(report_file(one([10, 20]))) is False

    def interrupt(self, sheet, nrows=None):
        raise KeyboardInterrupt

    monkeypatch.setattr(excel.Workbook, "read", interrupt)
    with pytest.raises(KeyboardInterrupt):
        is_order_file(report_file(one([10, 20])))


@pytest.mark.parametrize("inside, container", [
    ({"[Content_Types].xml": "<Types/>", "_rels/.rels": '<Relationships><Relationship Id="rId1" Type="http://schemas.'
      'openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="theme/theme/themeManager.xml"/>'
      '</Relationships>', "theme/theme/themeManager.xml": "<a:themeManager/>", "theme/theme/theme1.xml": "<a:theme/>",
      "theme/theme/_rels/themeManager.xml.rels": '<Relationships><Relationship Id="rId1" Type="http://schemas.'
      'openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme1.xml"/></Relationships>'},
     "xls"),                                                                            # Excel's theme in an .xls
    ({"xl/workbook.xml": "<workbook/>"}, "other"),                                      # a workbook in an .xls
    ({"_rels/.rels": '<Relationships><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/'
      'relationships/officeDocument" Target="elsewhere/book.xml"/></Relationships>', "elsewhere/book.xml": "<workbook/>",
      "elsewhere/_rels/book.xml.rels": '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
      'officeDocument/2006/relationships/worksheet" Target="s.xml"/></Relationships>'}, "other"),   # a workbook elsewhere
])
def test_an_xls_with_a_zip_inside(inside, container):
    """Round 4: Excel 2007 and later keep the theme of an .xls as a small ZIP inside it; such a real .xls was refused
    (any ZIP inside an .xls was). Only a workbook's archive inside makes it unreadable (calamine reads that archive
    when the .xls itself cannot be read)."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, content in inside.items():
            archive.writestr(name, content)
    assert excel._container(OLE2 + bytes(504) + buffer.getvalue()) == container
    assert excel._container(OLE2 + bytes(1000)) == "xls"


def test_a_value_far_out_does_not_kill_the_process(tmp_path):
    """Run in a process of its own: if calamine were given such a sheet, that process would die, not the tests."""
    far_files(tmp_path)
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(filter(None, [str(SRC), os.environ.get("PYTHONPATH")]))}
    done = subprocess.run([sys.executable, "-c", CHILD, str(tmp_path)], capture_output=True, text=True, env=env,
                          timeout=300)
    assert done.returncode == 0, done.stderr[-2000:]
    got = json.loads(done.stdout)
    too_big = ("is not read, as it is too big: its cells reach column XFD and row 1,048,576 (XFD1048576), so it would "
               "be read as 17,179,869,184 cells (at most 2,000,000 are read). If that is a stray value, delete it (in "
               "Excel, Ctrl+End goes to the last cell) and save the file again.")
    assert got["data.xlsx"] == [False, "No sheet of 'data.xlsx' is a Next Contract Confirmation Report that can be read. "
                                       f"Sheet 'Data' {too_big}"]
    assert got["report.xlsx"] == [True, ["PASS", 2, ["SHEET_NOT_READ"]]]  # the far sheet (after the report) is not read
    assert got["far_report.xlsx"][0] is False and got["far_report.xlsx"][1].endswith(
        f"Sheet 'D05273 NSL Bangladesh' {too_big}")
    assert got["styled.xlsx"] == [True, ["PASS", 2, []]]                 # a format alone is no value


def test_the_reach_of_a_sheet_is_measured_without_reading_it(tmp_path):
    far_files(tmp_path)
    book = open_workbook(tmp_path / "far_report.xlsx")
    try:
        assert book.extent("D05273 NSL Bangladesh") == Extent(1048576, 16384, "XFD1048576", "XFD1048576")
        with pytest.raises(excel.SheetTooBig):
            book.read("D05273 NSL Bangladesh")                            # (raised before calamine sees the sheet)
    finally:
        book.close()
    book = open_workbook(tmp_path / "styled.xlsx")
    try:
        assert book.extent("D05273 NSL Bangladesh") == Extent(21, 12)    # up to the Fabric Contract No row, column L
    finally:
        book.close()


@pytest.mark.parametrize("xml, rows, columns", [
    (b'<sheetData><row r="2"><c r="B2" t="s"><v>0</v></c><c r="XFD2" s="1"/></row></sheetData>', 2, 2),
    (b'<sheetData><row r="9"><c r="C9"><v>1</v></c></row><row r="3"><c r="AA3"><v>1</v></c></row></sheetData>', 9, 27),
    # cells without a reference: right after the cell before them; rows without one: right after the row before
    (b'<sheetData><row r="5"><c><v>1</v></c><c/><c><v>2</v></c></row><row><c><v>3</v></c></row></sheetData>', 6, 3),
    (b'<x:sheetData><x:row r="4"><x:c r="D4"><x:v>1</x:v></x:c></x:row></x:sheetData>', 4, 4),       # a prefix
    (b'<sheetData><row r="1"><c r="A1" t="e"><v>#N/A</v></c></row></sheetData>', 1, 1),               # an error is a value
    (b'<sheetData><row r="1048576" s="2" customFormat="1"/></sheetData>', 0, 0),                     # a formatted row
    (b'<sheetData><row r="1"><c r="K99999999"><v>1</v></c></row></sheetData>', 99999999, 11),
    # spelled otherwise than Excel spells it, as calamine reads it all the same
    (b'<sheetData><row r="2"><c\tr="XFD2"><v>1</v></c></row></sheetData>', 2, 16384),                 # a tab, a new line
    (b'<sheetData><row r="2"><c\r\nr="XFD2"><v>1</v></c></row></sheetData>', 2, 16384),
    (b'<sheetData><row r="2"><c r="XFD2" a="/>"><v>1</v></c></row></sheetData>', 2, 16384),           # '/>' in a value
    (b'<sheetData><row r="1"><c r="C1"><v>1</v></c></row><row r="A9"><c><v>1</v></c></row></sheetData>', 9, 3),  # A9: 9
    (b'<sheetData><row r="2"><c r="xfd0002"><v>1</v></c></row></sheetData>', 2, 16384),
    (b'<sheetData><row r="2"><c x:r="XFD2"><v>1</v></c></row></sheetData>', 2, 1),                    # x:r is no r
    (b'<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetData><row r="9"><c r="Z9"><v>1</v></c>'
     b'</row></sheetData>', 1, 1),                                                    # (calamine reads no further)
    (b'<sheetData><!-- <row r="9"><c r="Z9"><v>1</v></c></row> --></sheetData>', 0, 0),             # a comment
    # no value: no element in the cell (as Go's encoding/xml writes an empty cell), or a formula alone
    (b'<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="200000"><c r="T200000" s="1"></c></row></sheetData>', 1, 1),
    (b'<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="XFD1"><f>SUM(A1:A2)</f></c></row></sheetData>', 1, 1),
    (b'<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="XFD1" t="inlineStr"><is><t/></is></c></row></sheetData>', 1, 16384),
])
def test_extent(xml, rows, columns):
    found = excel._extent(xml)
    assert (found.rows, found.columns) == (rows, columns)


@pytest.mark.parametrize("xml", [
    b'<sheetData><row r="1"><c r="5X"><v>1</v></c></row></sheetData>',                    # calamine refuses these too
    b'<sheetData><row r="1"><c r="XFD"><v>1</v></c></row></sheetData>',
    b'<sheetData><row r="0"><c><v>1</v></c></row></sheetData>',
    b'<sheetData><row r="1"><c r="A1"><c r="XFD1"><v>1</v></c></c></row></sheetData>',
    b'<sheetData><row r="1"><c r="A1"><v>1</v></c>',                                     # not well-formed: cut short
    b'<!DOCTYPE x [<!ENTITY a "b">]><sheetData/>',
    b'<?xml version="1.0" encoding="ISO-8859-1"?><sheetData/>',
    b'<worksheet>' + b'<x>' * 101 + b'</x>' * 101 + b'<sheetData/></worksheet>',          # nested too deeply
])
def test_a_sheet_that_cannot_be_measured_is_refused(xml):
    with pytest.raises(excel._Unreadable):
        excel._extent(xml)


def test_deep_xml_is_refused_at_once():
    """30 KB of nested tags took 600 MB (expat keeps every open tag): refused at the 101st level."""
    started = time.perf_counter()
    with pytest.raises(excel._Unreadable, match="nested too deeply"):
        excel._extent(b'<worksheet>' + b'<x>' * 1_000_000)
    assert time.perf_counter() - started < 1
    assert excel._extent(b'<worksheet>' + b'<x>' * 98 + b'</x>' * 98 + b'<sheetData><row r="1"><c r="B2"><v>1</v>'
                         b'</c></row></sheetData></worksheet>').cells == 4


@pytest.mark.parametrize("settings, date_1904", [
    ([[("date1904", "1")]], True), ([[("date1904", "true")]], True), ([[("date1904", "1")], [("chartTracking", "1")]], True),
    ([[("date1904", "1")], [("date1904", "0")]], False), ([[("date1904", "TRUE")]], False), ([[("date1904", " 1")]], False),
    ([[("x:date1904", "1")]], False), ([], False), ([[]], False),
])
def test_the_date_system_as_calamine_reads_it(settings, date_1904):
    """Every <workbookPr> with an attribute date1904 (that very name) sets it, to its value as written: "1" or "true"."""
    assert excel._date_1904(settings) is date_1904


def test_unclosed_tags_are_refused_at_once():
    """A part of cell tags without their '>' made the former scan (regular expressions) take time squared: 1.8 KB of
    upload froze the portal for 77 seconds. expat reads any XML in one pass."""
    for xml in (b'<worksheet><sheetData><row r="1">' + b'<c r="A1" ' * 200_000,
                b'<worksheet><sheetData><row r="1">' + b'<x:c r="A1" ' * 200_000):
        with pytest.raises(excel._Unreadable):
            excel._extent(xml)


# --- the part of a sheet, found as calamine finds it ----------------------------------------------------

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
FAR = '<row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>1</v></c></row>'
OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def package(cells: str = FAR, *, name: str = "Data", id_attr: str = "r:id", target: str = "worksheets/sheet1.xml",
            entry: str = "xl/worksheets/sheet1.xml", document: str = "xl/workbook.xml", workbook_entry: str | None = None,
            more: dict[str, str | bytes] | None = None) -> bytes:
    """An .xlsx written part by part: one sheet ``name`` (raw XML: entities as written) whose sheetData holds ``cells``.
    ``document``: the workbook part as _rels/.rels names it; ``workbook_entry``: its name in the ZIP (default: the same)."""
    folder, file = document.rsplit("/", 1) if "/" in document else ("", document)
    folder = folder + "/" if folder else ""
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-'
                               'types"><Default Extension="xml" ContentType="application/xml"/></Types>',
        "_rels/.rels": f'<?xml version="1.0"?><Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" '
                       f'Type="{REL}/officeDocument" Target="{document}"/></Relationships>',
        workbook_entry or document: f'<?xml version="1.0"?><workbook xmlns="{NS}" xmlns:r="{REL}" xmlns:x="{REL}" '
                                    f'xmlns:relationships="{REL}"><sheets><sheet name="{name}" sheetId="1" {id_attr}="rId1"/>'
                                    '</sheets></workbook>',
        f"{folder}_rels/{file}.rels": f'<?xml version="1.0"?><Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" '
                                      f'Type="{REL}/worksheet" Target="{target}"/></Relationships>',
        entry: f'<?xml version="1.0"?><worksheet xmlns="{NS}"><sheetData>{cells}</sheetData></worksheet>',
    }
    parts.update(more or {})
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for part, content in parts.items():
            archive.writestr(part, content)
    return buffer.getvalue()


def declared(data: bytes, entry: str, size: int, crc: int | None = None) -> bytes:
    """The ZIP with the size (and CRC) its headers give for ``entry`` changed: both headers lie alike."""
    found = bytearray(data)
    name = entry.encode()
    for signature, name_at, size_at, crc_at in ((b"PK\x03\x04", 30, 22, 14), (b"PK\x01\x02", 46, 24, 16)):
        at = found.find(signature)
        while at >= 0:
            length = struct.unpack_from("<H", found, at + name_at - (4 if signature == b"PK\x03\x04" else 18))[0]
            if bytes(found[at + name_at:at + name_at + length]) == name:
                struct.pack_into("<I", found, at + size_at, size)
                if crc is not None:
                    struct.pack_into("<I", found, at + crc_at, crc)
            at = found.find(signature, at + 4)
    return bytes(found)


SPELLINGS = {                       # how the far cell, or the sheet's part, may be written: calamine reads them all
    "plain": {},
    "relationships:id": {"id_attr": "relationships:id"},
    "x:id": {"id_attr": "x:id"},
    "target in other letters": {"target": "worksheets/Sheet1.xml"},
    "target from the root": {"target": "/xl/worksheets/sheet1.xml"},
    "workbook entry in other letters": {"workbook_entry": "xl/Workbook.xml"},
    "workbook part elsewhere": {"document": "book/main.xml", "entry": "book/worksheets/sheet1.xml"},
    "name with an entity": {"name": "Donn&#233;es"},
    "tab before r": {"cells": FAR.replace('<c r="XFD', '<c\tr="XFD')},
    "row number with letters": {"cells": '<row r="1"><c r="XFD1"><v>1</v></c></row><row r="A1048576"><c><v>1</v></c></row>'},
}


@pytest.mark.parametrize("spelling", list(SPELLINGS))
def test_the_reach_of_a_sheet_is_measured_as_calamine_reads_it(spelling):
    """Each spelling made the former measure miss the far cell (or the part): calamine then read 17 billion cells and the
    process died. Measured here without calamine reading the sheet (open_workbook reads no sheet)."""
    book = open_workbook(package(**SPELLINGS[spelling]))
    try:
        assert len(book.sheet_names) == 1
        found = book.extent(book.sheet_names[0])
        assert (found.rows, found.columns) == (1048576, 16384)
        with pytest.raises(excel.SheetTooBig):
            book.read(book.sheet_names[0])
    finally:
        book.close()


def unreadable_files() -> dict[str, bytes]:
    """Workbooks whose sheet cannot be measured for sure (each holds a value in XFD1048576)."""
    plain = package()
    xml = f'<?xml version="1.0"?><worksheet xmlns="{NS}"><sheetData>{FAR}</sheetData></worksheet>'.encode()
    files = {
        "junk_in_front.xlsx": b"JUNK" + plain,                       # calamine finds the ZIP all the same
        "ole2_in_front.xlsx": OLE2 + bytes(504) + plain,
        "size_lies.xlsx": declared(plain, "xl/worksheets/sheet1.xml", 64),
        "size_and_crc_lie.xlsx": declared(plain, "xl/worksheets/sheet1.xml", 64, zlib.crc32(xml[:64])),
        "xlsb_parts_too.xlsx": package(more={"xl/workbook.bin": b"\x83\x01\x00"}),
    }
    with warnings.catch_warnings():                                   # (zipfile warns of the name written twice)
        warnings.simplefilter("ignore")
        buffer = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(package(cells='<row r="1"><c r="A1"><v>1</v></c></row>'))) as near, \
                zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as twice:
            for info in near.infolist():
                twice.writestr(info.filename, near.read(info))
            twice.writestr("xl/worksheets/sheet1.xml", xml)               # the part a second time: far
        files["part_twice.xlsx"] = buffer.getvalue()
    return files


def test_files_whose_sheets_cannot_be_measured_are_never_read(tmp_path):
    """Run in a process of its own (if calamine were given one of these sheets, that process would die): each is no Next
    file and gives an InputFileError, never a crash."""
    for name, data in unreadable_files().items():
        (tmp_path / name).write_bytes(data)
    for spelling, options in SPELLINGS.items():
        (tmp_path / f"spelling {spelling.replace(':', '_')}.xlsx").write_bytes(package(**options))
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(filter(None, [str(SRC), os.environ.get("PYTHONPATH")]))}
    done = subprocess.run([sys.executable, "-c", CHILD, str(tmp_path)], capture_output=True, text=True, env=env,
                          timeout=300)
    assert done.returncode == 0, done.stderr[-2000:]
    got = json.loads(done.stdout)
    assert len(got) == len(SPELLINGS) + len(unreadable_files())
    for name, (is_next, read) in got.items():
        assert is_next is False and isinstance(read, str), (name, read)
        measured = name.startswith("spelling") or name == "part_twice.xlsx"      # (twice: the farther one counts)
        assert ("is too big" if measured else "cannot be read safely") in read, (name, read)
    assert got["junk_in_front.xlsx"][1].startswith(
        "No sheet of 'junk_in_front.xlsx' is a Next Contract Confirmation Report that can be read. Sheet 'Data' is not "
        "read, as it cannot be read safely: the file is neither a plain .xlsx nor a plain .xls file (calamine would read "
        "a ZIP archive in it that does not start at its first byte). Open the file in Excel, save it again")
    assert "a part of it is bigger than its ZIP header says" in got["size_and_crc_lie.xlsx"][1]


def test_the_sheets_measured_in_one_workbook_are_limited(monkeypatch):
    """(Many big sheets would take minutes.) Past the limit a sheet is not read."""
    data = report_file(one([10, 20]), more={"Sheet1": [["summary"]]})
    book = open_workbook(data)
    try:
        sizes = {sheet: sum(p.file_size for p in book._parts().parts[sheet]) for sheet in book.sheet_names}
        monkeypatch.setattr(excel, "_MAX_WORKBOOK", sizes["D05273 NSL Bangladesh"] + sizes["Sheet1"] - 1)
        assert book.read("D05273 NSL Bangladesh")
        with pytest.raises(excel.SheetUnreadable, match="the sheets of the file hold more than"):
            book.read("Sheet1")
    finally:
        book.close()


def test_a_sheet_part_too_big_to_measure():
    found = Extent(0, 0, part_size=200 * 1024 * 1024)
    assert found.cells > MAX_CELLS and found.describe() == "its data is 200 MB, more than is read."


def test_an_xlsb_or_ods_is_not_looked_at_by_is_order_file(monkeypatch):
    """Their sheets cannot be measured before calamine reads them (Next sends .xlsx; old .xls is read too)."""
    data = report_file(one([1]))
    monkeypatch.setattr(excel.Workbook, "kind", property(lambda self: "other"))
    assert is_order_file(data) is False
    monkeypatch.setattr(excel.Workbook, "kind", property(lambda self: "xlsx"))
    assert is_order_file(data) is True


def test_the_kind_of_a_workbook():
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("xl/workbook.bin", b"")
    assert excel.Workbook("x", [], None, buffer.getvalue()).kind == "other"
    assert excel.Workbook("x", [], None, report_file(one([1]))).kind == "xlsx"
    assert excel.Workbook("x", [], None, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1").kind == "xls"


def test_is_order_file_reads_a_sheet_whole_only_when_its_first_rows_have_an_item_number(monkeypatch):
    calls = []
    read = excel.Workbook.read
    monkeypatch.setattr(excel.Workbook, "read", lambda self, sheet, nrows=None: calls.append((sheet, nrows)) or read(
        self, sheet, nrows))
    other = openpyxl.Workbook()
    other.active.append(["Style", "Units"])
    assert is_order_file(to_bytes(other)) is False and calls == [("Sheet", 80)]
    calls.clear()
    assert is_order_file(report_file(one([1]))) is True and calls == [("D05273 NSL Bangladesh", 80),
                                                                       ("D05273 NSL Bangladesh", None)]


# --- numbers too big -----------------------------------------------------------------------------------

@pytest.mark.parametrize("value", ["12345678901234567890123456789", 1e28, 1e10, "1,000,000,001"])
def test_a_quantity_too_big(value):
    """A 29-digit number crashed the rounding (decimal.InvalidOperation): now it is no quantity (INVALID_NUMBER)."""
    report = extract_orders(report_file(one([value, 5], total=None)), name="x.xlsx")
    assert codes(report, "errors") == ["INVALID_NUMBER"] and quantities(report) == [5]
    assert messages(report)[0].startswith("1 quantity is not a number from 0 to 1,000,000,000: K19 ")


def test_a_total_too_big():
    report = extract_orders(report_file(one([1, 2], total=1e28)), name="x.xlsx")
    assert codes(report, "errors") == ["INVALID_NUMBER"] and quantities(report) == [1, 2]
    assert messages(report) == ["Row 19 (contract KG8545774, delivery 1): the Total '9999999999999999583119736832' is not a "
                                "number from 0 to 1,000,000,000, so it cannot be checked that the sizes add up to it."]


def test_parse_number_limits():
    assert parse_number(1_000_000_000) == Decimal(1_000_000_000) and parse_number("999,999,999.5") == Decimal("999999999.5")
    for value in (1_000_000_001, "1000000000.000001", 1e300):
        with pytest.raises(NumberTooBig):
            parse_number(value)
    assert parse_number(-1e-9) == 0                                     # float noise below 0 is still 0
    with pytest.raises(ValueError):
        parse_number(-1e30)


def test_half_up_of_a_big_sum():
    assert builder.half_up(Decimal("123456789012345678901234567890.5")) == 123456789012345678901234567891


# --- codes of thousands of digits ---------------------------------------------------------------------

def test_an_option_code_or_item_number_of_thousands_of_digits():
    """int() refuses a text of more than 4,300 digits: the digits are compared as text."""
    report = extract_orders(report_file([Item(355889, "PULL ON BROWN BG", [Delivery([1], options=["1" * 5000 + "-101"])])]))
    assert codes(report, "errors") == ["ITEM_MISMATCH"] and "item 1111111111" in messages(report)[0]
    assert len(messages(report)[0]) < 400                               # the code is shortened in the message
    report = extract_orders(report_file([Item("9" * 5000, "PULL ON BROWN BG", [Delivery([1], options=["355-889-101"])])]))
    assert codes(report, "errors") == ["ITEM_MISMATCH"]
    assert builder._option_fits("1" * 5000 + "-101", "1" * 5000) and builder._option_fits("00355-889-101", "355889")
    assert not builder._option_fits("355-909-101", "355889")
