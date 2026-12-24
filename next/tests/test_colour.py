"""The colour of an item, taken from its Item Description."""

import pytest

from helpers import Delivery, Item, codes, report_file
from next_so import colour_from_description, extract_orders
from next_so.colour import colour_phrases, title_case


@pytest.mark.parametrize("description, colour", [
    ("PULL ON BROWN BG", "Brown"), ("PULL ON KHAKI BG", "Khaki"), ("PULL ON STONE BG", "Stone"),    # the user's file
    ("PULL ON BLACK BG", "Black"), ("PULL ON BLACK RX", "Black"), ("PULL ON STONE RX", "Stone"),
    ("PULL ON BROWN RX", "Brown"),
    ("pull on brown bg", "Brown"), ("Pull On  Brown  BG", "Brown"),               # any case, any spaces
    ("SLIM JEANS LIGHT BLUE", "Light Blue"), ("TEE DARK GREY RX", "Dark Grey"),     # a modifier right before the colour
    ("TOP OFF WHITE", "Off White"), ("TOP OFF-WHITE", "Off-White"), ("TOP OFF - WHITE", "Off-White"),
    ("JOGGERS NAVY BLUE", "Navy Blue"), ("DRESS ROSE GOLD", "Rose Gold"),           # colour words side by side
    ("HOODIE GREY MARL", "Grey Marl"), ("JEANS BLUE WASH BG", "Blue Wash"),         # an ending right after it
    ("TEE BLACK/WHITE", "Black/White"), ("TEE BLACK / WHITE", "Black/White"),       # one phrase of two colours
    ("STRIPE NAVY & WHITE", "Navy & White"), ("STRIPE NAVY&WHITE", "Navy & White"),
    ("SOCKS BLACK AND WHITE", "Black & White"), ("SET PINK + LILAC", "Pink + Lilac"),    # AND is written '&'
    ("SHORTS DARK NAVY BLUE", "Dark Navy Blue"), ("TEE LT BLUE", "Lt Blue"),
    ("BLACK TEE BLACK", "Black"),                                                   # the same phrase twice is one
    ("HOODIE HEATHER GREY", "Heather Grey"),
])
def test_found(description, colour):
    assert colour_from_description(description) == (colour, "found")


@pytest.mark.parametrize("description, colour", [
    ("STRAIGHT JEAN MID WASH", "Mid Wash"), ("BOOTCUT JEAN DARK WASH BG", "Dark Wash"),
    ("RELAXED JEAN LIGHT WASH", "Light Wash"), ("JEAN ACID WASH", "Acid Wash"), ("JEAN VINTAGE WASH RX", "Vintage Wash"),
    ("JEAN GREY ACID WASH", "Grey Acid Wash"), ("SHORTS STONE WASH", "Stone Wash"), ("JEAN MID BLUE WASH", "Mid Blue Wash"),
])
def test_denim_washes(description, colour):
    """A wash right after a modifier is a colour (WASH alone is no colour: 'WASH BAG' has none)."""
    assert colour_from_description(description) == (colour, "found")
    assert colour_from_description("WASH BAG") == ("Bag", "guessed")


@pytest.mark.parametrize("description, colour", [
    ("TAPERED JEAN INK", "Ink"), ("PULL ON INK BG 2PK", "Ink"), ("TEE ASH MARL", "Ash Marl"), ("JOGGER OAT", "Oat"),
])
def test_short_colour_words(description, colour):
    assert colour_from_description(description) == (colour, "found")


def test_accents():
    """ÉCRU is ECRU (it was split into 'É' and 'CRU' before): the colour is written as the file has it."""
    assert colour_from_description("TEE ÉCRU") == ("Écru", "found")
    assert colour_from_description("PULL ON CAFÉ BG") == ("Café", "guessed")
    assert title_case("ÉCRU/NAVY") == "Écru/Navy"


@pytest.mark.parametrize("description, colour, phrases", [
    ("RED TOP BLUE", "Blue", ["Red", "Blue"]),                                      # two colours: the last one
    ("BLACK PULL ON STONE BG", "Stone", ["Black", "Stone"]),
    ("TEE BLACK, WHITE", "White", ["Black", "White"]),                              # a comma is no joiner
])
def test_unclear(description, colour, phrases):
    assert colour_from_description(description) == (colour, "unclear")
    assert colour_phrases(description) == phrases


@pytest.mark.parametrize("description, colour", [
    # a metal or pearl right before a trim word is the trim's colour: the colour before it is the garment's
    ("CARDIGAN NAVY PEARL BUTTON", "Navy"), ("BLAZER NAVY GOLD BUTTON", "Navy"), ("JEAN BLACK SILVER ZIP", "Black"),
    ("TEE WHITE GOLD FOIL LOGO", "White"), ("TEE NAVY GOLD-BUTTON", "Navy"), ("BAG BLACK ROSE GOLD ZIP", "Black"),
    ("DARK NAVY GOLD BUTTON BLAZER", "Dark Navy"), ("CARDIGAN LIGHT GREY PEARL BUTTON", "Light Grey"),
    ("BELT TAN GOLD BUCKLE", "Tan"), ("TEE WHITE ROSE GOLD FOIL", "White"),
    # ... and a metal trim elsewhere in the text leaves no doubt either
    ("GOLD BUTTON BLAZER NAVY", "Navy"), ("GOLD BUCKLE BELT TAN", "Tan"),
    # a colour right before a pattern or design word is the garment's when there is no other colour
    ("ROSE PRINT DRESS", "Rose"), ("TEE NAVY STRIPE", "Navy"), ("TEE NAVY/WHITE STRIPE", "Navy/White"),
    ("TEE NAVY/WHITE-STRIPE", "Navy/White"), ("NAVY-STRIPE TEE", "Navy"), ("WHITE LACE DRESS", "White"),
    ("BLACK POCKET TEE", "Black"), ("PINK BOW DRESS", "Pink"), ("NAVY WAISTBAND JOGGER", "Navy"),
    # two colours side by side before a trim word: one colour when a hue is shaded by the colour before it (round 2 cut
    # these to their first word)
    ("OLIVE GREEN POCKET SHORTS", "Olive Green"), ("SAGE GREEN STRIPE SHIRT", "Sage Green"),
    ("CHARCOAL GREY CHECK TROUSER", "Charcoal Grey"), ("COBALT BLUE PRINT DRESS", "Cobalt Blue"),
    ("NAVY BLUE CHECK SHIRT", "Navy Blue"), ("NAVY BLUE STRIPE SHIRT", "Navy Blue"), ("CHERRY RED STRIPE TEE", "Cherry Red"),
    ("TEAL GREEN LOGO TEE", "Teal Green"), ("PETROL BLUE STRIPE POLO", "Petrol Blue"), ("KHAKI GREEN POCKET CARGO", "Khaki Green"),
    ("DARK NAVY BLUE CHECK SHIRT", "Dark Navy Blue"), ("PULL ON OLIVE GREEN POCKET BG", "Olive Green"),
    ("SHIRT SLATE BLUE CHECK RX", "Slate Blue"),
    # joined by '/', '&' or AND, a colour stays in the phrase; side by side before no trim word too
    ("TEE NAVY & GOLD PRINT", "Navy & Gold"), ("JOGGERS NAVY BLUE", "Navy Blue"), ("JEAN STONE WASH BLUE", "Stone Wash Blue"),
    # round 4: a known pair (also with an ending), a denim finish, OXFORD; a wash with a metal is two colours
    ("TEE BURGUNDY RED STRIPE", "Burgundy Red"), ("PULL ON NAVY BLUE MARL BG", "Navy Blue Marl"),
    ("JEAN DARK BLUE RINSE", "Dark Blue Rinse"),
    ("JEAN MID WASH COPPER BUTTON", "Mid Wash"),
    # round 4: one colour before a fastening (not a metal), a part or a badge is the garment's, with no warning
    ("BLUE ZIP HOODIE", "Blue"), ("SLATE BLUE ZIP HOODIE", "Slate Blue"), ("HOODIE NAVY ZIP TAL", "Navy"),
    ("HOODIE GREY MARL ZIP THROUGH", "Grey Marl"), ("DRESS BLACK BUTTON THROUGH", "Black"), ("BLACK BUCKLE BELT", "Black"),
    ("JACKET KHAKI HOOD", "Khaki"), ("TROUSER NAVY CUFF", "Navy"), ("COAT CAMEL BELT", "Camel"),
    ("TEE KHAKI BADGE", "Khaki"),
    # round 5: OXFORD is a modifier before BLUE only; DENIM and CHAMBRAY next to a garment colour are the fabric; a wash
    # and a colour at the end are one colour; BLUE BLACK is a known pair
    ("SHIRT OXFORD WHITE", "White"), ("SHOE OXFORD BLACK LEATHER", "Black"), ("JACKET DENIM BLUE", "Blue"),
    ("JEAN BLACK DENIM", "Black"), ("BLACK DENIM JEAN", "Black"), ("DENIM JACKET BLACK", "Black"), ("JEAN DENIM", "Denim"),
    ("DENIM JACKET BLACK RX", "Black"), ("NAVY WASH BAG", "Navy"),
    ("JEAN DENIM MID WASH", "Mid Wash"), ("SHIRT BLUE CHAMBRAY", "Blue"), ("SLIM JEAN BLUE BLACK", "Blue Black"),
    ("JEAN STONE WASH BLUE RX", "Stone Wash Blue"),
])
def test_the_colour_of_a_trim(description, colour):
    assert colour_from_description(description) == (colour, "found")


@pytest.mark.parametrize("description, colour, named", [
    # two colours side by side before a trim word, the second a colour of its own: the garment's and the trim's
    ("NAVY WHITE STRIPE TEE", "Navy", ["Navy", "White"]), ("TEE WHITE ROSE PRINT", "White", ["White", "Rose"]),
    ("SHORTS NAVY MULTI POCKET", "Navy", ["Navy", "Multi"]), ("JUMPER CREAM MOSS STITCH", "Cream", ["Cream", "Moss"]),
    ("SHIRT BLUE CHALK STRIPE", "Blue", ["Blue", "Chalk"]), ("TEE BLACK LIGHT PINK LOGO", "Black", ["Black", "Light Pink"]),
    ("COAT CAMEL RED LINING", "Camel", ["Camel", "Red"]), ("BLACK GOLD SEQUIN DRESS", "Black", ["Black", "Gold"]),
    # a trim's colour elsewhere in the text: the garment's colour is used, with a warning
    ("NAVY TOP WITH LIGHT PINK TRIM", "Navy", ["Navy", "Light Pink"]), ("TEE ROSE PRINT NAVY", "Navy", ["Rose", "Navy"]),
    ("TEE PINK/WHITE STRIPE NAVY", "Navy", ["Pink/White", "Navy"]), ("WHITE SPOT DRESS NAVY", "Navy", ["White", "Navy"]),
    # the colour of a detail (collar, cuff, belt, piping) is not the garment's: the colour before a pattern word is
    ("BLUE CHECK SHIRT NAVY COLLAR", "Blue", ["Blue", "Navy"]), ("RED STRIPE TEE WHITE SLEEVE", "Red", ["Red", "White"]),
    ("PINK FLORAL DRESS BLACK BELT", "Pink", ["Pink", "Black"]), ("BLUE CHECK PYJAMA NAVY PIPING", "Blue", ["Blue", "Navy"]),
    # a metal fastening, or a colour right before a trimming, may be the trim's: used, with a warning
    ("BLAZER GOLD BUTTON", "Gold", ["Gold"]), ("SILVER ZIP JACKET", "Silver", ["Silver"]),
    ("ROSE GOLD FOIL TEE", "Rose Gold", ["Rose Gold"]), ("WHITE CONTRAST STITCH JEAN", "White", ["White"]),
    ("NAVY PIPING PYJAMA", "Navy", ["Navy"]), ("JEAN BLUE CONTRAST STITCH", "Blue", ["Blue"]),
    # round 4: two colours side by side that are no known pair are two colours: the first is the garment's (they were
    # joined: 'Mustard Black', 'Black White', 'Black Denim', with no warning)
    ("TEE MUSTARD BLACK STRIPE", "Mustard", ["Mustard", "Black"]), ("SHIRT KHAKI BLUE CHECK", "Khaki", ["Khaki", "Blue"]),
    ("TEE STONE BLACK STRIPE", "Stone", ["Stone", "Black"]), ("SHIRT SAND BLUE STRIPE", "Sand", ["Sand", "Blue"]),
    ("LEGGING BLACK WHITE SIDE STRIPE", "Black", ["Black", "White"]), ("PULL ON BLACK WHITE BG", "Black", ["Black", "White"]),
    ("DRESSING GOWN GREY CORAL FLEECE", "Grey", ["Grey", "Coral"]),
    ("BAG TAN GOLD CHAIN STRAP", "Tan", ["Tan", "Gold"]), ("TEE WHITE NAVY RAGLAN SLEEVE", "White", ["White", "Navy"]),
    # round 5: a wash and the colour of a trim are two colours; CONTRAST or TIPPED make the trim a trimming; a fabric
    # next to a trim's colour is the garment's; STONE BLUE is no known pair (stone with blue stripes?)
    ("JEAN MID WASH BLACK BUTTON", "Mid Wash", ["Mid Wash", "Black"]),
    ("JEAN MID WASH ORANGE STITCH", "Mid Wash", ["Mid Wash", "Orange"]),
    ("JEAN DARK WASH WHITE TOPSTITCH", "Dark Wash", ["Dark Wash", "White"]),
    ("POLO NAVY CONTRAST COLLAR", "Navy", ["Navy"]), ("POLO NAVY TIPPED COLLAR", "Navy", ["Navy"]),
    ("CARDIGAN NAVY CONTRAST TIPPED", "Navy", ["Navy"]), ("SHIRT DENIM WHITE CUFF", "Denim", ["Denim", "White"]),
    ("SHIRT STONE BLUE STRIPE BG", "Stone", ["Stone", "Blue"]),
    # round 6: the fabric stays named when the other colour is a trim's ('CREAM BORG'); CONTRAST followed by a colour
    # keeps the garment's colour; OXFORD BLUE: the shade, or a blue Oxford shirt?
    ("DENIM JACKET CREAM BORG", "Cream", ["Denim", "Cream"]), ("DENIM SHIRT GOLD STUD", "Gold", ["Denim", "Gold"]),
    ("POLO NAVY CONTRAST WHITE COLLAR", "Navy", ["Navy", "White"]),
    ("TEE WHITE CONTRAST NAVY SLEEVE", "White", ["White", "Navy"]), ("POLO NAVY TIPPED", "Navy", ["Navy"]),
    ("SHIRT OXFORD BLUE", "Oxford Blue", ["Oxford Blue", "Blue"]),
])
def test_the_colour_of_a_trim_unclear(description, colour, named):
    """Round 3: a colour that may be a trim's no longer passes without a word (GOLD BUTTON BLAZER is not a gold blazer)."""
    assert colour_from_description(description) == (colour, "unclear")
    assert colour_phrases(description) == named


@pytest.mark.parametrize("description, colour, trim, of", [
    ("PYJAMA NAVY PIPING RX", "Navy", "PIPING", "the piping"),
    ("JEAN WHITE CONTRAST STITCH", "White", "CONTRAST STITCH", "the contrast stitch"),
    ("BLAZER GOLD BUTTON RX", "Gold", "BUTTON", "the button"),
    ("POLO NAVY TIPPED", "Navy", "TIPPED", "the tipping or of a contrast part"),
])
def test_the_warning_for_a_colour_that_may_be_a_trims(description, colour, trim, of):
    report = extract_orders(report_file([Item(355889, description, [Delivery([1])])]), name="x.xlsx")
    assert {o["colour"] for o in report["orders"]} == {colour} and codes(report) == ["COLOUR_UNCLEAR"]
    assert report["warnings"][0]["message"] == (
        f"Item 355889: the description '{description}' names the colour {colour} right before '{trim}', so it may be the "
        f"colour of {of} rather than of the garment; it is taken as the colour of the garment. Check it.")


def test_the_warning_for_oxford_blue():
    report = extract_orders(report_file([Item(355889, "SHIRT OXFORD BLUE RX", [Delivery([1])])]), name="x.xlsx")
    assert report["warnings"][0]["message"] == (
        "Item 355889: the description 'SHIRT OXFORD BLUE RX' names Oxford Blue: the shade Oxford Blue, or Blue in Oxford "
        "cloth? Oxford Blue is taken as the colour of the garment. Check it.")


@pytest.mark.parametrize("description, colour", [
    ("PULL ON CLOUD BG", "Cloud"), ("PULL ON CLOUD", "Cloud"),                       # the last word, without a code
    ("BLACKOUT BLIND", "Blind"),                                                    # whole words only: no BLACK
    ("TEE IN DARK", "Dark"), ("BG", "Bg"),                                          # a modifier alone
    ("PULL ON CLOUD BG 2PK", "Cloud"), ("PULL ON CLOUD 3PK RX", "Cloud"),           # every code at the end
    ("PULL ON 2PK", "Pull"),                                                        # (ON: 2 letters, a code too)
    ("TEE BLK", "Blk"), ("TEE BLK RX", "Blk"),                                      # 3 letters are no code ...
    ("PULL ON CLOUD TAL", "Cloud"), ("PULL ON CLOUD REG", "Cloud"), ("PULL ON STORM XXL", "Storm"),   # ... but a fit
    ("PULL ON CLOUD PET BG", "Cloud"), ("PULL ON CLOUD TALL", "Cloud"),             # or size code is
])
def test_guessed(description, colour):
    assert colour_from_description(description) == (colour, "guessed")


@pytest.mark.parametrize("description", [None, "", "   ", "---", "/"])
def test_none(description):
    assert colour_from_description(description) == (None, "none")


def test_title_case():
    assert [title_case(t) for t in ("BROWN", "LIGHT BLUE", "BLACK/WHITE", "OFF-WHITE", "navy & white")] == [
        "Brown", "Light Blue", "Black/White", "Off-White", "Navy & White"]


@pytest.mark.parametrize("description, colour, warning", [
    ("PULL ON BROWN BG", "Brown", []), ("PULL ON CLOUD BG", "Cloud", ["COLOUR_GUESSED"]),
    ("BLACK PULL ON STONE BG", "Stone", ["COLOUR_UNCLEAR"]),
])
def test_the_colour_of_the_lines(description, colour, warning):
    report = extract_orders(report_file([Item(355889, description, [Delivery([10, 20])])]), name="x.xlsx")
    assert {o["colour"] for o in report["orders"]} == {colour} and codes(report) == warning
    assert {o["style"] for o in report["orders"]} == {f"355889-{description}"} and report["status"] == "PASS"
    if warning:
        found = report["warnings"][0]
        assert (found["row"], found["cell"]) == (11, "D11")
        assert f"Item 355889" in found["message"] and f"'{description}'" in found["message"] and colour in found["message"]


def test_warning_messages():
    report = extract_orders(report_file([Item(355889, "PULL ON CLOUD BG", [Delivery([1])]),
                                         Item(355909, "RED PULL ON BLUE BG", [Delivery([2], contract="KG2")]),
                                         Item(355955, "---", [Delivery([3], contract="KG3")])]))
    guessed, unclear, nothing = report["warnings"]
    assert guessed["message"] == ("Item 355889: no colour word in the description 'PULL ON CLOUD BG', so its last word, "
                                  "Cloud, is taken as the colour. Check it.")
    assert unclear["message"] == ("Item 355909: the description 'RED PULL ON BLUE BG' names more than one colour (Red, "
                                  "Blue); Blue is taken as the colour of the garment. Check it.")
    assert (nothing["code"], nothing["message"]) == ("COLOUR_GUESSED", "Item 355955: the description '---' has no word to "
                                                     "take a colour from, so its lines have no colour.")
    assert [o["colour"] for o in report["orders"]] == ["Cloud", "Blue", None]
