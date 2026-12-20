"""Sniffing the uploaded bytes, reading sheet names, and recognising the customer from them."""

from __future__ import annotations

import pytest

from conftest import (AMAZON_MASTER_FILE, AMAZON_ORDER, DUNNES_ORDER, OLE2, QUINCE_FILE, UNIQLO_FG, UNIQLO_RM,
                      WALMART_2517, WALMART_3250, WALMART_LOCK, amazon_commit, quince_forecast, sample, workbook,
                      zip_bytes)
from so_portal.detect import check_workbook, detect_customer, normalise, sheet_names, sniff
from so_portal.errors import PortalError

ENCRYPTED = OLE2 + b"\x00" * 504 + "EncryptedPackage".encode("utf-16-le") + b"\x00" * 64
WALMART_SHEETS = ["Store Summary", "Online Summary", "Pack Details - IS", "Pack Details - Store REPL",
                  "Pack Details - Online REPL", "Store List", "ShipperInfo", "Item Info"]
AMAZON_SHEETS = ["Intro", "Instructions for Vendors", "Vendor Central Excel Output", "Vendor Central Feedback"]
DUNNES_SHEETS = ["87804- GRP", "87808 ONL", "SKU"]
UNIQLO_RM_SHEETS = ["ExcelOut(Yarn)", "ExcelOut(Fabric)", "ExcelOut(Color)", "ExcelOut(Trim)"]
UNIQLO_FG_SHEETS = ["ExcelOut(PO)", "ExcelOut(DO)"]
QUINCE_SHEETS = ["Detail"]


# --- sniffing ----------------------------------------------------------------------------------

@pytest.mark.parametrize("data, expected", [
    (workbook({"Sheet": [["a"]]}), ("xlsx", None)),
    (zip_bytes({"[Content_Types].xml": "<x/>", "xl/workbook.bin": "binary"}), ("xlsb", None)),
    (zip_bytes({"mimetype": "application/vnd.oasis.opendocument.spreadsheet", "content.xml": "<x/>"}), ("ods", None)),
    (OLE2 + b"\x00" * 1000, ("xls", None)),
    (ENCRYPTED, ("encrypted", None)),
    (zip_bytes({"word/document.xml": "<w/>"}), (None, "a Word document")),
    (zip_bytes({"ppt/presentation.xml": "<p/>"}), (None, "a PowerPoint file")),
    (zip_bytes({"mimetype": "application/vnd.oasis.opendocument.text"}), (None, "a ZIP archive")),
    (zip_bytes({"readme.txt": "hello"}), (None, "a ZIP archive")),
    (b"PK\x03\x04" + b"\x00" * 200, (None, "a damaged ZIP/Excel file")),
    (b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n", (None, "a PDF")),
    (b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR", (None, "an image")),
    (b"\xff\xd8\xff\xe0\x00\x10JFIF", (None, "an image")),
    (b"GIF89a\x01\x00\x01\x00", (None, "an image")),
    (b"\xef\xbb\xbf  \r\n<html><body><table></table></body></html>", (None, "an HTML/XML page (some systems save "
                                                                         "these with an .xls name)")),
    ("<?xml version='1.0'?><Workbook/>".encode("utf-16"), (None, "an HTML/XML page (some systems save these "   # BOM
                                                                "with an .xls name)")),
    (b"style,colour,size,quantity\r\nST100,Black,M,10\r\n", (None, "a text/CSV file")),
    ("Style;Couleur\nRobe;Écru\n".encode("cp1252"), (None, "a text/CSV file")),
    (bytes(range(256)) * 4, (None, None)),
])
def test_sniff(data, expected):
    assert sniff(data) == expected


def test_not_excel_messages():
    with pytest.raises(PortalError) as error:
        check_workbook(b"%PDF-1.4 ...", "order.pdf")
    assert (error.value.code, error.value.status) == ("NOT_EXCEL", 415)
    assert error.value.message == "'order.pdf' is a PDF, not an Excel workbook."
    assert error.value.hint == "Upload the order file as .xlsx (Excel workbook)."

    with pytest.raises(PortalError) as error:
        check_workbook(bytes(range(256)), "blob.xlsx")
    assert error.value.message == "'blob.xlsx' is not an Excel workbook."


def test_lock_file_message():
    data = sample(WALMART_LOCK).read_bytes()
    with pytest.raises(PortalError) as error:
        check_workbook(data, "~$x.xlsx")
    assert error.value.code == "NOT_EXCEL"
    assert error.value.message == "'~$x.xlsx' is Excel's temporary lock file, not the workbook. Choose the file " \
                                  "without '~$'."


def test_encrypted_file():
    with pytest.raises(PortalError) as error:
        check_workbook(ENCRYPTED, "secret.xlsx")
    assert (error.value.code, error.value.status) == ("ENCRYPTED_FILE", 415)
    assert "Protect Workbook" in error.value.hint


def test_workbook_formats_pass():
    assert check_workbook(amazon_commit(), "commit.xlsx") == "xlsx"
    assert check_workbook(OLE2 + b"\x00" * 100, "old.xls") == "xls"


# --- sheet names -------------------------------------------------------------------------------

def test_sheet_names():
    assert sheet_names(workbook({"One": [[1]], "Two – x": [[2]]})) == ["One", "Two – x"]


@pytest.mark.parametrize("data", [zip_bytes({"xl/workbook.xml": "not xml at all"}), OLE2 + b"\x00" * 600])
def test_damaged_workbook(data):
    with pytest.raises(PortalError) as error:
        sheet_names(data)
    assert (error.value.code, error.value.status) == ("INVALID_FILE", 422)
    assert error.value.message.startswith("The workbook is damaged or cannot be opened: ")


# --- customer ----------------------------------------------------------------------------------

def test_normalise():
    assert normalise("  Pack   Details – IS ") == "pack details - is"
    assert normalise("Pack Details — Online REPL") == "pack details - online repl"


@pytest.mark.parametrize("sheets, customer", [
    (WALMART_SHEETS, "walmart"),
    (["STORE  SUMMARY"], "walmart"),
    (AMAZON_SHEETS, "amazon"),
    (["Vendor Central Feedback"], "amazon"),
    (["vendor central excel output"], "amazon"),
    (DUNNES_SHEETS, "dunnes"),
    (["SKU Details", "  12345"], "dunnes"),
    (["S.K.U", "1 GRP"], "dunnes"),
    (UNIQLO_RM_SHEETS, "uniqlo"),
    (UNIQLO_FG_SHEETS, "uniqlo"),
    (["excelout(color)"], "uniqlo"),
    (["ExcelOut (PO)"], "uniqlo"),
    (QUINCE_SHEETS, "quince"),
    (["  DETAIL "], "quince"),
    (["Notes", "detail"], "quince"),
])
def test_detect_customer(sheets, customer):
    detection = detect_customer(sheets)
    assert detection.customer == customer
    assert detection.candidates == [customer]
    assert detection.sheets == sheets
    assert detection.note is None


@pytest.mark.parametrize("sheets", [[], ["Sheet1"], ["SKU"], ["87804- GRP"], ["Summary", "Pack Details - IS"],
                                    ["Store Summary 2"], ["ExcelOut(DO)"], ["ExcelOut(Yarn)", "ExcelOut(Trim)"],
                                    ["Details"], ["Detail 2"]])
def test_detect_nothing(sheets):
    detection = detect_customer(sheets)
    assert (detection.customer, detection.candidates, detection.note) == (None, [], None)


def test_detect_master_data_note():
    detection = detect_customer(["Sheet1", "ASIN Data"])
    assert detection.customer is None and detection.candidates == []
    assert detection.note == "This looks like the Amazon ASIN master data, not an Order Commit file."


def test_detect_several_customers():
    detection = detect_customer(["Vendor Central Excel Output", *WALMART_SHEETS])
    assert detection.customer is None
    assert detection.candidates == ["walmart", "amazon"]   # the stronger signal first


def test_detect_quince_next_to_another_customer():
    """'Detail' is a common sheet name: it counts for Quince only when no other customer matches, so another
    customer's workbook with an extra 'Detail' sheet is still recognised as that customer's."""
    for sheets, customer in (([*WALMART_SHEETS, "Detail"], "walmart"), ([*DUNNES_SHEETS, "Detail"], "dunnes"),
                             ([*AMAZON_SHEETS, "detail"], "amazon"), (["Detail", *UNIQLO_FG_SHEETS], "uniqlo"),
                             (["Sheet1", "DETAIL"], "quince")):
        detection = detect_customer(sheets)
        assert (detection.customer, detection.candidates) == (customer, [customer])


@pytest.mark.parametrize("path, customer", [(AMAZON_ORDER, "amazon"), (DUNNES_ORDER, "dunnes"),
                                            (WALMART_3250, "walmart"), (WALMART_2517, "walmart"),
                                            (QUINCE_FILE, "quince"), (AMAZON_MASTER_FILE, None)])
def test_sample_files_detected(path, customer):
    data = sample(path).read_bytes()
    assert check_workbook(data, path.name) == "xlsx"
    assert detect_customer(sheet_names(data)).customer == customer


@pytest.mark.parametrize("path, kind", [(UNIQLO_RM, "xlsx"), (UNIQLO_FG, "xls")])
def test_uniqlo_sample_files_detected(path, kind):
    data = sample(path).read_bytes()
    assert check_workbook(data, path.name) == kind
    assert detect_customer(sheet_names(data)).customer == "uniqlo"


def test_quince_synthetic_file_detected():
    data = quince_forecast()
    assert check_workbook(data, "forecast.xlsx") == "xlsx"
    assert sheet_names(data) == ["Detail"]
    assert detect_customer(sheet_names(data)).customer == "quince"


@pytest.mark.parametrize("sheets", [["EPIC"], ["epic "], ["Epic"],
                                    ["Summary", "EPIC", "Pivot Emon", "EPIC (3)", "EPIC (2)"]])
def test_detect_dockers(sheets):
    detection = detect_customer(sheets)
    assert (detection.customer, detection.candidates) == ("dockers", ["dockers"])


def test_detect_dockers_old_copies_alone():
    assert detect_customer(["EPIC (2)"]).candidates == []


def test_detect_dockers_with_detail_and_with_walmart():
    both = detect_customer(["EPIC", "Detail"])
    assert both.customer is None and sorted(both.candidates) == ["dockers", "quince"]
    detection = detect_customer(["EPIC", *WALMART_SHEETS])
    assert (detection.customer, detection.candidates) == ("walmart", ["walmart"])


def test_dockers_sample_file_detected():
    from conftest import DOCKERS_FILE
    data = sample(DOCKERS_FILE).read_bytes()
    assert detect_customer(sheet_names(data)).customer == "dockers"
