"""Next (the Contract Confirmation Report, a sheet named after the supplier): POST /api/extract, detection by the
headings, the customer lists, the file numbers' buyer, send to Epicoms."""

from __future__ import annotations

import io
import json
import os
import subprocess
import sys

import openpyxl
import pytest

import next_so
import so_portal
from conftest import DOCKERS_FILE, KIABI_FSW26, NEXT_FILE, QUINCE_FILE, error_of, sample, upload, workbook
from so_portal import detect
from so_portal.customers import CUSTOMERS
from so_portal.detect import inspect_workbook

# where so_portal and next_so are imported from: a process started by a test imports the same ones
SOURCES = [os.path.dirname(os.path.dirname(so_portal.__file__)), os.path.dirname(os.path.dirname(next_so.__file__))]

FIRST_LINE = {"po": "KG8545774", "type": "Online", "delivery_no": "1", "style": "355889-PULL ON BROWN BG",
              "colour": "Brown", "size": "26 S", "item_option": "355-889-101", "delivery_date": "2026-03-02",
              "quantity": 40}


# --- the sample file ----------------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["next", "auto", None])
def test_sample_file(client, customer):
    response = upload(client, sample(NEXT_FILE), customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:5] == ["customer", "customer_name", "detected", "status", "message"]
    assert (body["customer"], body["customer_name"], body["detected"]) == ("next", "Next", customer != "next")
    assert body["status"] == "PASS" and body["errors"] == []
    assert body["booking_ref"] == "NXTB1373244" and body["supplier"] == "D05273 NSL Bangladesh"
    assert body["totals"]["lines"] == 165 and body["totals"]["quantity"] == 23625
    assert len(body["orders"]) == 165
    assert body["orders"][0] == FIRST_LINE
    assert list(body["orders"][0]) == list(FIRST_LINE)


def test_the_lines_add_up(client):
    body = upload(client, sample(NEXT_FILE), customer="next").json()
    assert sum(line["quantity"] for line in body["orders"]) == 23625
    assert all(isinstance(line["quantity"], int) and line["quantity"] > 0 for line in body["orders"])


# --- the customer lists -------------------------------------------------------------------------

def test_customer_entry(client):
    entry = [c for c in client.get("/api/customers").json()["customers"] if c["id"] == "next"]
    assert len(entry) == 1
    assert entry[0]["name"] == "Next" and entry[0]["extra_fields"] == ["po", "type", "delivery_no", "item_option"]
    assert entry[0]["extensions"] == [".xlsx", ".xlsm", ".xls"] and entry[0]["needs_style"] is False


def test_health_entry(client):
    assert client.get("/api/health").json()["customers"]["next"] == {"ready": True, "tool": "next-so 1.0.0",
                                                                      "error": None}


def test_invalid_customer_lists_next(client):
    body = error_of(upload(client, sample(NEXT_FILE), customer="Tesco"), 400, "INVALID_CUSTOMER")
    assert body["error"]["message"].endswith("kiabi, next, academy, kontoor.")


# --- whose file it is ---------------------------------------------------------------------------

def test_detected_by_the_headings(client):
    detection = inspect_workbook(sample(NEXT_FILE).read_bytes(), "x.xlsx")[1]
    assert (detection.customer, detection.candidates) == ("next", ["next"])
    assert "Sheet1" in detection.sheets          # (the sheet is named after the supplier: only the headings tell)


def test_the_other_samples_are_still_detected_as_before():
    assert inspect_workbook(sample(KIABI_FSW26).read_bytes(), "x.xlsx")[1].candidates == ["kiabi"]
    assert inspect_workbook(sample(DOCKERS_FILE).read_bytes(), "x.xlsx")[1].candidates == ["dockers"]


def test_an_unknown_workbook_is_not_detected(client):
    data = workbook({"Forecast": [["Style", "Units"], ["A", 1]]})
    assert inspect_workbook(data, "x.xlsx")[1].candidates == []
    error_of(upload(client, data, customer="auto"), 422, "CUSTOMER_NOT_DETECTED")


def test_a_big_workbook_is_not_opened_to_look_for_nexts_headings(monkeypatch):
    data = sample(NEXT_FILE).read_bytes()
    monkeypatch.setattr(detect, "NEXT_MAX_BYTES", len(data) - 1)
    assert inspect_workbook(data, "x.xlsx")[1].candidates == []


def test_a_next_report_in_a_sheet_named_sheet(client):
    """Kiabi's sheet name: Kiabi's headings are looked for first (they are not there), then Next's."""
    book = openpyxl.load_workbook(sample(NEXT_FILE))
    book.worksheets[0].title = "Sheet"
    del book["Sheet1"]
    buffer = io.BytesIO()
    book.save(buffer)
    data = buffer.getvalue()
    assert inspect_workbook(data, "x.xlsx")[1].candidates == ["next"]
    body = upload(client, data, "booking.xlsx").json()
    assert (body["customer"], body["detected"], body["status"], body["totals"]["quantity"]) == ("next", True, "PASS", 23625)


def sample_with(change) -> bytes:
    """The sample, changed by ``change(book)``, as bytes."""
    book = openpyxl.load_workbook(sample(NEXT_FILE))
    change(book)
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


WEAK_SHEETS = {"Detail": "quince", "EPIC": "dockers"}


@pytest.mark.parametrize("sheet", list(WEAK_SHEETS))
def test_a_next_report_with_a_sheet_named_like_quinces_or_dockers(client, sheet):
    """'Detail' (Quince) and 'EPIC' (Dockers) are common names that count only when nothing else matches: Next's headings
    win over them for auto, as an extra sheet the merchandiser added (like the sample's 'Sheet1'). Quince or Dockers can
    still be chosen."""
    data = sample_with(lambda book: book.create_sheet(sheet))
    detection = inspect_workbook(data, "x.xlsx")[1]
    assert (detection.customer, detection.candidates) == ("next", ["next", WEAK_SHEETS[sheet]])
    for customer in ("next", "auto"):
        body = upload(client, data, "booking.xlsx", customer=customer).json()
        assert (body["customer"], body["status"], body["totals"]["quantity"]) == ("next", "PASS", 23625), body


@pytest.mark.parametrize("sheet", list(WEAK_SHEETS))
def test_a_next_report_in_a_sheet_named_like_quinces_or_dockers(client, sheet):
    def rename(book):
        book.worksheets[0].title = sheet
        del book["Sheet1"]
    data = sample_with(rename)
    assert inspect_workbook(data, "x.xlsx")[1].candidates == ["next", WEAK_SHEETS[sheet]]
    assert upload(client, data, "booking.xlsx", customer="next").json()["status"] == "PASS"


@pytest.mark.parametrize("path, own", [(DOCKERS_FILE, "dockers"), (QUINCE_FILE, "quince")])
def test_a_dockers_or_quince_file_with_a_copy_of_a_next_report(client, path, own):
    """A copy of a Next report in a Dockers or Quince workbook: Next wins for auto, but Dockers (Quince) can still be
    chosen: it gave WRONG_CUSTOMER ('This file looks like a Next Contract Confirmation Report, but Dockers was chosen')."""
    book = openpyxl.load_workbook(sample(path))
    report = openpyxl.load_workbook(sample(NEXT_FILE)).worksheets[0]
    copy = book.create_sheet(report.title)
    for row in report.iter_rows():
        for cell in row:
            if cell.value is not None:
                copy.cell(cell.row, cell.column, cell.value)
    buffer = io.BytesIO()
    book.save(buffer)
    data = buffer.getvalue()
    detection = inspect_workbook(data, "x.xlsx")[1]
    assert (detection.customer, detection.candidates) == ("next", ["next", own])
    assert upload(client, data, "mixed.xlsx").json()["customer"] == "next"
    response = upload(client, data, "mixed.xlsx", customer=own)
    assert response.status_code == 200, response.text
    assert response.json()["customer"] == own
    error_of(upload(client, data, "mixed.xlsx", customer="kiabi"), 422, "WRONG_CUSTOMER")


def test_quinces_and_dockers_files_stay_theirs():
    """(Next's headings are now also looked for in them: they are not there.)"""
    assert inspect_workbook(sample(QUINCE_FILE).read_bytes(), "x.xlsx")[1].candidates == ["quince"]
    assert inspect_workbook(sample(DOCKERS_FILE).read_bytes(), "x.xlsx")[1].candidates == ["dockers"]


@pytest.mark.parametrize("path, chosen, checked", [
    (QUINCE_FILE, "quince", False), (DOCKERS_FILE, "dockers", False),     # the chosen customer's sheets are there
    (NEXT_FILE, "next", False),                                           # Next chosen, nobody else's sheets
    (QUINCE_FILE, None, True), (DOCKERS_FILE, None, True), (NEXT_FILE, None, True),     # auto
    (NEXT_FILE, "dunnes", True), (QUINCE_FILE, "next", True), (DOCKERS_FILE, "walmart", True),
])
def test_nexts_check_runs_only_when_it_can_change_the_answer(monkeypatch, path, chosen, checked):
    """Round 4: the check (a process of its own, some 0.2 s) ran for every Quince and Dockers upload, also when that
    customer was chosen (the page always sends the customer): there it cannot change the outcome."""
    looked: list[bytes] = []
    monkeypatch.setattr(detect.next_so.isolated, "is_order_file", lambda data, **kwargs: looked.append(data) or False)
    inspect_workbook(sample(path).read_bytes(), "x.xlsx", chosen)
    assert bool(looked) is checked


def test_busy(client, monkeypatch):
    """No process for Next's check or reading could be started in time: 503 BUSY, try again (not 'not Next')."""
    def busy(*args, **kwargs):
        raise next_so.isolated.Busy("'x.xlsx' is not read now: other files are being read. Upload it again in a minute.")

    monkeypatch.setattr(detect.next_so.isolated, "is_order_file", busy)
    body = error_of(upload(client, sample(NEXT_FILE), customer="auto"), 503, "BUSY")
    assert body["error"]["hint"] == "Other files are being read: upload it again in a minute."
    monkeypatch.setattr(detect.next_so.isolated, "extract_orders", busy)
    body = error_of(upload(client, sample(NEXT_FILE), customer="next"), 503, "BUSY")
    assert body["error"]["message"] == "'x.xlsx' is not read now: other files are being read. Upload it again in a minute."


def test_busy_names_the_file(client, monkeypatch):
    """Round 5: BUSY from Next's check named 'upload.xlsx', whatever file was uploaded."""
    monkeypatch.setattr(next_so.isolated, "WAIT_SECONDS", 0.1)
    taken = [next_so.isolated._slots.acquire(timeout=1) for _ in range(next_so.isolated.MAX_CHILDREN)]
    try:
        body = error_of(upload(client, sample(NEXT_FILE), name="My Next order.xlsx", customer="auto"), 503, "BUSY")
    finally:
        for _ in taken:
            next_so.isolated._slots.release()
    assert body["error"]["message"] == "'My Next order.xlsx' is not read now: other files are being read."


def test_nexts_checks_wait_in_the_event_loop():
    """Round 5: a check waiting for a process held a worker thread (40 crafted uploads starved /api/health). Now at most
    `size` checks run; the others wait in the event loop, at most `wait` seconds, then BUSY."""
    import anyio
    from so_portal.app import CheckLimit
    from so_portal.errors import PortalError

    async def main():
        limit = CheckLimit(1, 0.2)
        async with limit.slot("first.xlsx"):
            with pytest.raises(PortalError) as found:
                async with limit.slot("second.xlsx"):
                    pass
        async with limit.slot("third.xlsx"):                      # (the slot is free again)
            pass
        return found.value

    error = anyio.run(main)
    assert (error.code, error.status, error.message) == ("BUSY", 503,
                                                         "'second.xlsx' is not read now: other files are being read.")


def test_a_report_too_big_to_send(client, monkeypatch):
    def too_big(*args, **kwargs):
        raise next_so.isolated.ReaderStopped("'x.xlsx' is not read: its report would be 70 MB of data, more than the 64 MB "
                                             "of data that are taken (far too many order lines, or a text far too long).",
                                             "too_big: 73400320", "too_big")

    monkeypatch.setattr(next_so.isolated, "extract_orders", too_big)
    body = error_of(upload(client, sample(NEXT_FILE), customer="next"), 422, "INVALID_FILE")
    assert body["error"]["hint"].startswith("Check that no text in the file is far too long")


def test_a_fault_of_the_reader_process_is_an_internal_error(client, monkeypatch):
    """Round 4: a child that cannot be started (or cannot import next_so) is a fault of the server: INTERNAL_ERROR with
    an id, not INVALID_FILE with the advice to mend the file."""
    def fault(*args, **kwargs):
        raise next_so.isolated.ChildError("the reader process could not be started ([WinError 2])")

    monkeypatch.setattr(detect.next_so.isolated, "extract_orders", fault)
    body = error_of(upload(client, sample(NEXT_FILE), customer="next"), 500, "INTERNAL_ERROR")
    assert "the reader process could not be started" in body["error"]["message"] and body["error"]["id"]


def test_an_xlsb_or_ods_is_not_opened_to_look_for_nexts_headings(monkeypatch):
    """Next sends .xlsx (an old .xls is read too); the sheets of an .xlsb or .ods cannot be measured before they are read."""
    looked: list[bytes] = []
    monkeypatch.setattr(detect.next_so.isolated, "is_order_file", lambda data, **kwargs: looked.append(data) or True)
    monkeypatch.setattr(detect, "sheet_names", lambda data: ["D05273 NSL Bangladesh"])
    for kind in ("xlsb", "ods"):
        monkeypatch.setattr(detect, "check_workbook", lambda data, name, kind=kind: kind)
        assert inspect_workbook(b"...", "x.bin")[1].candidates == []
    assert looked == []
    monkeypatch.setattr(detect, "check_workbook", lambda data, name: "xls")
    assert inspect_workbook(b"...", "x.xls")[1].candidates == ["next"]


FAR_CHILD = """
import io, json
import openpyxl
from fastapi.testclient import TestClient
from so_portal.app import create_app
from so_portal.detect import inspect_workbook
book = openpyxl.Workbook()
book.active.title = "Data"
book.active["A1"], book.active["XFD1048576"] = "hello", "x"
buffer = io.BytesIO()
book.save(buffer)
data = buffer.getvalue()
# an OLE2 header in front of the ZIP: sniffed as an old .xls, but calamine finds the ZIP and reads it
files = {"far.xlsx": data, "ole2.xls": b"\\xd0\\xcf\\x11\\xe0\\xa1\\xb1\\x1a\\xe1" + bytes(504) + data}
# a tab after <c: the former measure did not see the cell (any customer: Next's check runs on every upload)
import zipfile
with zipfile.ZipFile(io.BytesIO(data)) as old:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            content = old.read(info)
            new.writestr(info.filename, content.replace(b"<c r=", b"<c\\tr=") if "worksheets/" in info.filename else content)
files["tab.xlsx"] = buffer.getvalue()
# round 3: a twin of the sheet's part, named so by an Info-ZIP Unicode Path field of version 2 that Python's zipfile
# leaves out: Python (the measure) reads A1:B1, calamine reads A1:XFD1048576. Only the reading in a process of its own
# (next_so.isolated) keeps the server alive
import struct, zlib
far = (b'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/'
       b'main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>1</v></c></row>'
       b'</sheetData></worksheet>')
near = openpyxl.Workbook()
near.active.title = "Data"
near.active["A1"], near.active["B1"] = "Item Number", 1
plain = io.BytesIO()
near.save(plain)
field = struct.pack("<BL", 2, zlib.crc32(b"xl/worksheets/twin.xml")) + b"xl/worksheets/sheet1.xml"
twin = zipfile.ZipInfo("xl/worksheets/twin.xml")
twin.compress_type = zipfile.ZIP_DEFLATED
twin.extra = struct.pack("<HH", 0x7075, len(field)) + field
with zipfile.ZipFile(plain) as old:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            new.writestr(info.filename, old.read(info))
        new.writestr(twin, far)
files["twin.xlsx"] = buffer.getvalue()
client = TestClient(create_app())
out = {}
for name, content in files.items():
    out[name] = {"candidates": inspect_workbook(content, name)[1].candidates}
    for customer in ("next", "auto", "walmart", "dunnes", "uniqlo"):
        response = client.post("/api/extract", data={"customer": customer}, files={"file": (name, content)})
        body = response.json()
        error = body.get("error") or {}
        out[name][customer] = [response.status_code, error.get("code") or body.get("status"), error.get("message"),
                               error.get("hint")]
out["health"] = client.get("/api/health").status_code
print(json.dumps(out))
"""


def test_a_value_far_out_does_not_kill_the_server():
    """One value in XFD1048576 of any upload made python-calamine allocate 550 GB in Next's check and abort the server
    process, whatever customer was chosen (also when the cell was written with a tab after '<c', or the ZIP had an OLE2
    header in front). Run in a process of its own, so that a failure cannot stop the tests."""
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(filter(None, [*map(str, SOURCES), os.environ.get("PYTHONPATH")]))}
    done = subprocess.run([sys.executable, "-c", FAR_CHILD], capture_output=True, text=True, env=env, timeout=300)
    assert done.returncode == 0, done.stderr[-2000:]
    got = json.loads(done.stdout.strip().splitlines()[-1])
    assert got.pop("health") == 200
    for name, found in got.items():
        assert found["candidates"] == [] and found["auto"][:2] == [422, "CUSTOMER_NOT_DETECTED"], name
        assert found["next"][:2] == [422, "INVALID_FILE"], name
        assert found["walmart"][0] in (415, 422), name                # (Walmart takes no .xls: 415)
    assert "Sheet 'Data' is not read, as it is too big" in got["far.xlsx"]["next"][2]
    assert "Sheet 'Data' is not read, as it is too big" in got["tab.xlsx"]["next"][2]
    assert "neither a plain .xlsx nor a plain .xls file" in got["ole2.xls"]["next"][2]
    twin = got["twin.xlsx"]
    assert twin["next"][2].startswith("'twin.xlsx' is not read: the reader stopped while reading it")
    assert twin["next"][3] == ("Open the file in Excel, delete any stray value far outside the table (Ctrl+End goes to the "
                               "last cell), save it as .xlsx (Excel Workbook) and upload the saved file.")
    assert twin["dunnes"][0] in (200, 422) and twin["uniqlo"][0] == 400    # as before Next (Uniqlo: its second file)


def test_a_crash_inside_the_check_only_means_not_next(monkeypatch):
    """A Rust panic inside python-calamine (pyo3's PanicException is a BaseException) is no Next file; Ctrl+C still stops."""
    class PanicException(BaseException):
        pass

    def panic(data, **kwargs):
        raise PanicException("calamine panicked")

    def interrupt(data, **kwargs):
        raise KeyboardInterrupt

    data = sample(NEXT_FILE).read_bytes()
    monkeypatch.setattr(detect.next_so.isolated, "is_order_file", panic)
    assert inspect_workbook(data, "x.xlsx")[1].candidates == []
    monkeypatch.setattr(detect.next_so.isolated, "is_order_file", interrupt)
    with pytest.raises(KeyboardInterrupt):
        inspect_workbook(data, "x.xlsx")


@pytest.mark.parametrize("customer", [c for c in CUSTOMERS if c != "next"])
def test_the_next_file_with_another_customer(client, customer):
    body = error_of(upload(client, sample(NEXT_FILE), customer=customer), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == (f"This file looks like a Next Contract Confirmation Report, but "
                                        f"{CUSTOMERS[customer].name} was chosen.")
    assert body["error"]["hint"] == "Choose Next and upload it again."
    assert body["customer"] == customer


def test_another_customers_file_with_next(client):
    body = error_of(upload(client, sample(KIABI_FSW26), customer="next"), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Kiabi Order Commit file, but Next was chosen."
    assert body["customer"] == "next"


def test_not_a_next_file(client):
    body = error_of(upload(client, workbook({"Sheet1": [["Style", "Units"]]}), customer="next"), 422, "INVALID_FILE")
    assert body["error"]["hint"] == "Check that this is a Next Contract Confirmation Report."
    assert (body["customer"], body["file"]) == ("next", "upload.xlsx")


# --- file numbers -------------------------------------------------------------------------------

def test_the_buyer_is_next():
    from so_portal.file_numbers import BUYERS
    assert BUYERS["next"] == "Next"


# --- send to Epicoms ----------------------------------------------------------------------------

def test_the_same_order_again_is_the_next_version(make_client, tmp_path):
    """Every field but the quantity tells a line apart: the same order uploaded again is version 2, all lines the same."""
    portal = make_client(epicoms_store=tmp_path / "store", amazon_master=tmp_path)
    report = upload(portal, sample(NEXT_FILE), customer="next").json()
    sent = portal.post("/api/epicoms/send", json={"so_id": None, "version": 1, "report": report})
    assert sent.status_code == 200 and sent.json()["so_id"] == "TEST-NEXT-0001", sent.text
    changed = [{**line, "quantity": line["quantity"] + 1} if line == report["orders"][0] else line
               for line in report["orders"]]
    again = portal.post("/api/epicoms/check", json={"customer": "next", "orders": changed}).json()
    assert (again["version"], again["summary"]["changed"], again["summary"]["unchanged"]) == (2, 1, 164)
    assert again["changes"][0]["key"] == {key: value for key, value in FIRST_LINE.items() if key != "quantity"}
