"""What the uploaded bytes are (sniffed from the content, not the name), and whose file it is (from
the sheet names only, which is fast; Kiabi's sheet has no name of its own, so there its headings decide)."""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass

import kiabi_so
from python_calamine import CalamineWorkbook

from .errors import PortalError, is_error

ZIP_MAGIC = b"PK\x03\x04"
OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"   # old .xls, and password-protected workbooks
ENCRYPTED_MARK = "EncryptedPackage".encode("utf-16-le")
ODS_MIMETYPE = b"application/vnd.oasis.opendocument.spreadsheet"
IMAGE_MAGIC = (b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff", b"GIF87a", b"GIF89a")
BOMS = ((b"\xef\xbb\xbf", "utf-8"), (b"\xff\xfe", "utf-16-le"), (b"\xfe\xff", "utf-16-be"))

FORMAT_NAMES = {"xlsx": "an Excel workbook (.xlsx)", "xlsb": "an Excel binary workbook (.xlsb)",
                "xls": "an old Excel 97-2003 workbook (.xls)", "ods": "an OpenDocument spreadsheet (.ods)"}
NOT_EXCEL_HINT = "Upload the order file as .xlsx (Excel workbook)."


# --- the bytes ---------------------------------------------------------------------------------

def sniff(data: bytes) -> tuple[str | None, str | None]:
    """(format, looks_like) of the bytes.

    format: "xlsx" (also .xlsm), "xlsb", "xls", "ods", or "encrypted" (a password-protected workbook).
    None when it is not a spreadsheet; ``looks_like`` then says what it seems to be ("a PDF", ...),
    or None when it is unknown.
    """
    if data.startswith(ZIP_MAGIC):
        return _sniff_zip(data)
    if data.startswith(OLE2_MAGIC):
        return ("encrypted" if ENCRYPTED_MARK in data else "xls"), None
    if data.startswith(b"%PDF"):
        return None, "a PDF"
    if data.startswith(IMAGE_MAGIC):
        return None, "an image"
    text = _head_text(data)
    if text.lstrip().startswith("<"):
        return None, "an HTML/XML page (some systems save these with an .xls name)"
    if _is_text(text):
        return None, "a text/CSV file"
    return None, None


def _sniff_zip(data: bytes) -> tuple[str | None, str | None]:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            lower = {name.lower() for name in names}
            if "xl/workbook.xml" in lower:
                return "xlsx", None
            if "xl/workbook.bin" in lower:
                return "xlsb", None
            if ("mimetype" in names and archive.getinfo("mimetype").file_size < 200
                    and archive.read("mimetype").strip() == ODS_MIMETYPE):
                return "ods", None
    except Exception:  # zipfile raises several types for a damaged archive
        return None, "a damaged ZIP/Excel file"
    if any(name.startswith("word/") for name in lower):
        return None, "a Word document"
    if any(name.startswith("ppt/") for name in lower):
        return None, "a PowerPoint file"
    return None, "a ZIP archive"


def _head_text(data: bytes) -> str:
    """The first 4 KB as text: a BOM decides the encoding, else UTF-8 (unreadable bytes become U+FFFD)."""
    head = data[:4096]
    for bom, encoding in BOMS:
        if head.startswith(bom):
            return head[len(bom):].decode(encoding, errors="replace")
    return head.decode("utf-8", errors="replace")


def _is_text(text: str) -> bool:
    """Mostly printable: no NUL character, and at most 10% control characters or unreadable bytes."""
    if "\x00" in text:
        return False
    bad = sum(1 for ch in text if ch == "�" or (ch < " " and ch not in "\t\n\r\f\v"))
    return bad <= len(text) * 0.1


def check_workbook(data: bytes, file_name: str) -> str:
    """The spreadsheet format of the upload ("xlsx", "xlsb", "xls" or "ods").

    Raises NOT_EXCEL when the bytes are not a spreadsheet, ENCRYPTED_FILE for a password-protected one.
    """
    kind, looks_like = sniff(data)
    if kind == "encrypted":
        raise PortalError("ENCRYPTED_FILE", f"'{file_name}' is protected with a password, so it cannot be read.",
                          415, "Open it in Excel, remove the password (File > Info > Protect Workbook > Encrypt "
                               "with Password), save it and upload it again.")
    if kind is None:
        if file_name.startswith("~$"):
            raise PortalError("NOT_EXCEL", f"'{file_name}' is Excel's temporary lock file, not the workbook. "
                                           "Choose the file without '~$'.", 415,
                              "Excel makes this small file while the workbook is open; it holds no order.")
        what = f"is {looks_like}, not an Excel workbook" if looks_like else "is not an Excel workbook"
        raise PortalError("NOT_EXCEL", f"'{file_name}' {what}.", 415, NOT_EXCEL_HINT)
    return kind


def sheet_names(data: bytes) -> list[str]:
    """The workbook's sheet names (python-calamine, quick); INVALID_FILE when it cannot be opened."""
    try:
        workbook = CalamineWorkbook.from_filelike(io.BytesIO(data))
        try:
            return list(workbook.sheet_names)
        finally:
            workbook.close()
    except BaseException as exc:  # calamine raises several types (even a Rust panic) for a damaged file
        if not is_error(exc):
            raise
        text = " ".join(str(exc).split())[:300] or type(exc).__name__
        raise PortalError("INVALID_FILE", f"The workbook is damaged or cannot be opened: {text}", 422,
                          "Open it in Excel, save it again and upload the saved file.") from exc


# --- the customer ------------------------------------------------------------------------------

@dataclass(frozen=True)
class Detection:
    """Which customer the sheet names belong to.

    ``customer``: the only customer that matches, else None. ``candidates``: every customer that
    matches, strongest signal first. ``note``: a remark for the message when nothing matches.
    """

    customer: str | None
    candidates: list[str]
    sheets: list[str]
    note: str | None = None


WALMART_SHEET = "store summary"   # the Walmart extractor needs it
WALMART_MORE = ("pack details - is", "store list", "item info", "online summary")
AMAZON_SHEETS = ("vendor central excel output", "vendor central feedback")
# Uniqlo (GU) sends two exports: the Raw Material Order List Report ("ExcelOut(Color)", the sheet the
# extractor reads, next to Yarn / Fabric / Trim) and the Finished Goods Order List ("ExcelOut(PO)" + "ExcelOut(DO)")
UNIQLO_SHEETS = ("excelout(color)", "excelout(po)")
UNIQLO_MORE = ("excelout(yarn)", "excelout(fabric)", "excelout(trim)", "excelout(do)")
# the Quince forecast export ("Detail Export"): a sheet "Detail". The name is common, so it counts only when no other
# customer matches (another customer's file with an extra "Detail" sheet stays that customer's)
QUINCE_SHEET = "detail"
# the Dockers Liverpool Order Commit file: the data is in the sheet "EPIC" ("EPIC (2)" and "EPIC (3)" are old
# copies). Like "Detail" it counts only when no other customer matches
DOCKERS_SHEET = "epic"
# Kiabi's export has one sheet, named "Sheet" as in many exports: only its headings tell that it is Kiabi's
KIABI_SHEET = "sheet"
KIABI_MAX_BYTES = 5 * 1024 * 1024     # (they are some 30 KB) a bigger workbook is not opened to look for them


def normalise(name: str) -> str:
    """A sheet name for comparing: lower case, en / em dash as '-', single spaces."""
    return " ".join(name.replace("–", "-").replace("—", "-").lower().split())


def detect_customer(sheets: list[str]) -> Detection:
    """The customer from the sheet names (see the README for the rules)."""
    names = [normalise(sheet) for sheet in sheets]
    scores: dict[str, int] = {}
    if WALMART_SHEET in names:
        scores["walmart"] = 1 + sum(name in names for name in WALMART_MORE)
    if any(name in names for name in AMAZON_SHEETS):
        scores["amazon"] = sum(name in names for name in AMAZON_SHEETS)
    po_sheets = sum(name[:1].isdecimal() for name in names)        # "87804- GRP", "87808 ONL"
    if po_sheets and any(re.sub(r"[^a-z0-9]", "", name).startswith("sku") for name in names):
        scores["dunnes"] = 1 + po_sheets
    compact = [name.replace(" ", "") for name in names]             # "ExcelOut (PO)" too
    if any(name in compact for name in UNIQLO_SHEETS):
        scores["uniqlo"] = sum(name in compact for name in UNIQLO_SHEETS + UNIQLO_MORE)
    if not scores:                                                  # the weak signals: only when nobody else matches
        if QUINCE_SHEET in names:
            scores["quince"] = 1
        if DOCKERS_SHEET in names:
            scores["dockers"] = 1
    candidates = sorted(scores, key=lambda customer: -scores[customer])
    note = None
    if "asin data" in names and "amazon" not in scores:
        note = "This looks like the Amazon ASIN master data, not an Order Commit file."
    return Detection(candidates[0] if len(candidates) == 1 else None, candidates, list(sheets), note)


def inspect_workbook(data: bytes, file_name: str) -> tuple[str, Detection]:
    """Format check + sheet names + customer detection, in one go (run it in a worker thread). A workbook that no
    customer's sheet names match and that has a sheet "Sheet" is opened to look for Kiabi's headings (not a big one)."""
    kind = check_workbook(data, file_name)
    detection = detect_customer(sheet_names(data))
    if (not detection.candidates and KIABI_SHEET in map(normalise, detection.sheets) and len(data) <= KIABI_MAX_BYTES
            and _is_kiabi(data)):
        detection = Detection("kiabi", ["kiabi"], detection.sheets)
    return kind, detection


def _is_kiabi(data: bytes) -> bool:
    try:
        return kiabi_so.is_order_file(data)
    except BaseException as exc:         # (a Rust panic inside calamine is not an Exception)
        if not is_error(exc):
            raise
        return False
