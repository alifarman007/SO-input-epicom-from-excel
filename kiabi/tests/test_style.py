"""The style number: typed by the user, or taken from the file name."""

import pytest

from helpers import DAY, codes, colour, order_file
from kiabi_so import StyleError, StyleMissingError, clean_style, extract_orders, style_from_name

FILE = order_file([("005", DAY, [colour()])])


@pytest.mark.parametrize("name, style", [
    ("FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD"),             # the user's files
    ("FSW26PBAGGY.xlsx", "FSW26PBAGGY"),
    ("fks27sdbrod@ea1601.XLSX", "FKS27SDBROD"),
    ("FKS27SDBROD@EA1601 (1).xlsx", "FKS27SDBROD"),
    ("Kiabi FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD"),
    ("ABC123@EA1601.xlsx", "ABC123"),                       # before an @: one word of letters and digits
    ("Kiabi_FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD"), ("Copy_of_FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD"),
    ("FKS27SDBROD_R1@EA1601.xlsx", "FKS27SDBROD"), ("FKS27SDBROD V2@EA1601.xlsx", "FKS27SDBROD"),
    ("2026-12-21_FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD"),
    ("FSW26PBAGGY (1).xlsx", "FSW26PBAGGY"),
    ("FSW26PBAGGY - Copy.xlsx", "FSW26PBAGGY"),
    ("Kiabi_FSW26PBAGGY_rev2.xlsx", "FSW26PBAGGY"),
    ("FSW26PBAGGY FSW26PBAGGY.xlsx", "FSW26PBAGGY"),
    (r"C:\orders\FSW26PBAGGY.xlsx", "FSW26PBAGGY"),
    ("FSW26PBAGGY", "FSW26PBAGGY"),
    ("order commit.xlsx", None), ("Kiabi order 21-12-2026.xlsx", None), ("Book1.xlsx", None), ("report20261221.xlsx", None),
    ("order @ 21 Dec.xlsx", None), ("@EA1601.xlsx", None), ("", None), (None, None),
    ("FSW26PBAGGY and FKS27SDBROD.xlsx", None),             # two styles: the user says which
    ("FKS27SDBROD, FSW26PBAGGY@EA1601.xlsx", None), ("Kiabi ABC123@EA1601.xlsx", None), ("V2@EA1601.xlsx", None),
    ("SS27PLAN.xlsx", None), ("AW26ORDERS.xlsx", None),     # a season glued to a word is no style
])
def test_style_from_name(name, style):
    assert style_from_name(name) == style


@pytest.mark.parametrize("typed, style", [
    ("FKS27SDBROD", "FKS27SDBROD"), ("  fks27sdbrod ", "FKS27SDBROD"), ("FKS27SDBROD@EA1601", "FKS27SDBROD"),
    ("FKS27SDBROD @ EA1601", "FKS27SDBROD"), ("FKS27\u200bSDBROD\n", "FKS27SDBROD"), ("AB\t 12", "AB 12"), (12345, "12345"),
    ("", None), ("   ", None), ("@EA1601", None), (None, None),
])
def test_clean_style(typed, style):
    assert clean_style(typed) == style


@pytest.mark.parametrize("typed", ["-", "...", "X" * 41])
def test_not_a_style_number(typed):
    with pytest.raises(StyleError):
        clean_style(typed)
    with pytest.raises(StyleError):
        extract_orders(FILE, name="FSW26PBAGGY.xlsx", style=typed)


def test_no_style_anywhere():
    for style in (None, "", "  ", "@EA1601"):
        with pytest.raises(StyleMissingError, match="'order.xlsx' does not have it either"):
            extract_orders(FILE, name="order.xlsx", style=style)


def test_the_typed_style_wins_over_the_file_name():
    report = extract_orders(FILE, name="FSW26PBAGGY.xlsx", style="FKS27SDBROD")
    assert {o["style"] for o in report["orders"]} == {"FKS27SDBROD"}
    assert (report["status"], codes(report)) == ("PASS", ["STYLE_NOT_AS_FILE_NAME"])
    assert "the file name has FSW26PBAGGY" in report["warnings"][0]["message"]
    assert codes(extract_orders(FILE, name="FSW26PBAGGY.xlsx", style="fsw26pbaggy@EA1601")) == []
