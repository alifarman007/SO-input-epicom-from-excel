"""The colour of a Next item, taken from its description: 'PULL ON BROWN BG' is Brown.

A Next Contract Confirmation Report has no colour column. The Item Description names the garment, its colour and
often a short code at the end ('PULL ON BLACK RX'). The colour is found by its words:

- a colour word (BROWN, KHAKI, STONE ...), with the words that go with it: modifiers right before it (LIGHT, DARK,
  MID, OFF: 'Light Blue', 'Off White'; OXFORD only before BLUE, with a warning: the shade, or Oxford cloth?), endings
  right after it (MARL, WASH, MIX: 'Grey Marl'), and a second
  colour joined by '/', '&', '+' or AND ('Black/White', 'Navy & White'). A denim wash is a colour too: WASH right after
  a modifier ('Mid Wash', 'Acid Wash'). Such a run of words is one colour phrase;
- two colour words side by side (only a space between them) are one colour only when they are a known pair ('Navy
  Blue', 'Olive Green', 'Slate Blue', 'Charcoal Grey', 'Rose Gold' ...), a colour and a denim finish ('Dark Blue
  Rinse'), a colour and its wash ('Grey Acid Wash'), or a wash and a colour at the end ('JEAN STONE WASH BLUE'). Else
  they are two colours, and the first is the garment's: 'NAVY WHITE STRIPE TEE' is navy with white stripes, 'CARDIGAN
  NAVY PEARL BUTTON' is navy with pearl buttons, 'JEAN MID WASH ORANGE STITCH' is mid wash with orange stitching;
- DENIM and CHAMBRAY are the fabric when a colour of the garment goes with them, side by side or at the end:
  'BLACK DENIM JEAN' is black, 'JACKET DENIM BLUE' and 'DENIM JACKET BLACK' too ('DENIM JACKET CREAM BORG': check it);
- a colour right before a trim word may be the colour of that trim:
  - a pattern or design (PRINT, STRIPE, CHECK, SPOT, FLORAL, LOGO, BADGE, PATCH, POCKET, LACE ...) or a fastening (ZIP,
    BUTTON, BUCKLE): the colour before it is mostly the garment's ('NAVY STRIPE TEE', 'BLUE ZIP HOODIE'), but a metal
    or pearl before a fastening is the fastening's ('GOLD BUTTON');
  - a part (COLLAR, CUFF, SLEEVE, HOOD, BELT, STRAP): the colour before it is the part's ('BLUE CHECK SHIRT NAVY
    COLLAR' is blue); when it is the only colour, it is taken as the garment's ('JACKET KHAKI HOOD');
  - a trimming (PIPING, TAPE, STITCH, TOPSTITCH, BINDING, TIPPING, TRIM, TAB, LINING, INSERT, DETAIL, FOIL ...): the
    colour before it is mostly the trimming's ('NAVY PIPING PYJAMA': the pyjama may not be navy);
  - CONTRAST, CONTRASTING or TIPPED right after the colour make the trim after them a trimming ('POLO NAVY CONTRAST
    COLLAR': the collar is navy, the polo may not be), and so are they with no trim word after them ('POLO NAVY TIPPED');
- the colour is the last colour phrase that is the garment's (no trim word after it, not the second of two colours
  side by side); when there is none, the last one before a pattern, design or fastening, then before a part, else the
  last one. It is "found" when the description leaves no doubt, and "unclear" (a warning: check it) when it names other
  colours too, or when the colour may be a trimming's or a metal fastening's ('NAVY PIPING PYJAMA', 'GOLD BUTTON
  BLAZER'). A metal or pearl fastening or trimming leaves no doubt about the other colours ('GOLD BUCKLE BELT TAN' is
  Tan, found);
- words are whole words: BLACKOUT is not BLACK; accents do not count (ÉCRU is ECRU, and stays 'Écru');
- no colour word: the last word, after the codes at the end are left out (a word of at most 2 characters, one with a
  digit, or a fit or size code such as TAL, REG, XXL: BG, RX, 2PK; 'PULL ON CLOUD BG 2PK' -> Cloud): "guessed".

The colour is written in title case, also after '/' or '-': 'Brown', 'Light Blue', 'Black/White', 'Off-White'; AND
between two colours as '&' ('Navy & White').
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, replace
from typing import NamedTuple

# colour words, in capitals
COLOURS = frozenset("""
    BLACK WHITE NAVY BLUE GREY GRAY STONE KHAKI BROWN TAN CREAM ECRU OATMEAL CHARCOAL GREEN OLIVE SAGE MINT TEAL RED
    BURGUNDY BERRY PINK ROSE PURPLE LILAC LAVENDER YELLOW MUSTARD ORANGE RUST CORAL GOLD SILVER MULTI NEUTRAL NATURAL
    SAND CAMEL CHOCOLATE MOCHA TAUPE MINK IVORY INDIGO DENIM BLEACH RINSE AQUA TURQUOISE COBALT CHAMBRAY MAROON WINE
    PLUM PEACH LEMON LIME BEIGE BISCUIT TOFFEE COPPER BRONZE PEWTER SLATE PETROL OCHRE TERRACOTTA CARAMEL FUCHSIA
    CERISE SCARLET
    AMBER APRICOT AUBERGINE AZURE BLUSH CHAMPAGNE CHERRY CHESTNUT CINNAMON CLARET COFFEE CRANBERRY CRIMSON
    CYAN EMERALD GRAPHITE GUNMETAL HONEY JADE LATTE MAGENTA MAUVE MULBERRY MUSHROOM NUDE OFFWHITE OYSTER
    PISTACHIO PUTTY RASPBERRY RUBY SAFFRON SALMON SAPPHIRE SIENNA STRAWBERRY TRUFFLE ULTRAMARINE VANILLA VIOLET WHEAT
    ORCHID PAPRIKA CHARTREUSE FAWN MULTICOLOUR MULTICOLOR
    INK ASH OAT ONYX PEARL SMOKE CHALK CLAY MOSS BONE EBONY ESPRESSO COGNAC CORNFLOWER BUTTERSCOTCH
""".split())
# words that count only right before a colour word (or before another of them): DARK BLUE, LIGHT STONE
MODIFIERS = frozenset("""
    LIGHT DARK MID MEDIUM PALE BRIGHT DEEP DUSTY WASHED VINTAGE NEON SOFT OFF BURNT ROYAL SKY BABY HOT ACID NAVY
    LT DK MED ICE ICY STEEL POWDER ELECTRIC BOTTLE FOREST MILITARY ARMY KELLY HUNTER PASTEL FADED DIRTY WARM COOL
    MIDNIGHT DOVE JET SMOKY SMOKEY HEATHER
""".split())
MODIFIER_PAIRS = {"OXFORD": frozenset({"BLUE"})}   # words that are a modifier only right before these colours
# words that count only right after a colour word: GREY MARL, BLUE WASH
SUFFIXES = frozenset("MARL WASH MIX MELANGE".split())
WASHES = frozenset({"WASH"})                     # also a colour right after a modifier: MID WASH, ACID WASH (denim)
# trim words: a colour right before one of them may be the colour of that trim (see the module docstring)
PATTERNS = frozenset("""
    PRINT PRINTS PRINTED STRIPE STRIPES STRIPED CHECK CHECKS SPOT SPOTS DOT DOTS FLORAL GRAPHIC SLOGAN MOTIF HEART
    HEARTS STAR STARS LOGO LOGOS BADGE BADGES PATCH PATCHES POCKET POCKETS WAIST WAISTBAND LACE SEQUIN SEQUINS BEAD
    BEADS BEADED BOW EMBROIDERY EMBROIDERED SKIN BRANCH
""".split())
FASTENINGS = frozenset("BUTTON BUTTONS ZIP ZIPS ZIPPER BUCKLE".split())
PARTS = frozenset("COLLAR CUFF CUFFS SLEEVE SLEEVES HOOD BELT STRAP STRAPS".split())
TRIMMINGS = frozenset("""
    STITCH STITCHING TOPSTITCH TOPSTITCHING TAPE PIPING BINDING TRIM TRIMS TIPPING TAB TABS LINING INSERT DETAIL FOIL
""".split())
TRIMS = PATTERNS | FASTENINGS | PARTS | TRIMMINGS
# between a colour and its trim (WHITE CONTRAST STITCH): the trim is then a trimming, whatever its kind
PASSED = frozenset("CONTRAST CONTRASTING TIPPED".split())
# a metal or pearl: right before a fastening or a trimming it is that trim's colour (GOLD BUTTON); ROSE GOLD is one
METALS = frozenset("GOLD SILVER PEARL COPPER BRONZE PEWTER GUNMETAL BRASS CHROME".split())
# two colour words side by side that are one colour: the first shades the second (else they are two colours)
ONE_COLOUR = frozenset(tuple(pair.split("-")) for pair in """
    NAVY-BLUE INK-BLUE SLATE-BLUE COBALT-BLUE PETROL-BLUE TEAL-BLUE INDIGO-BLUE CORNFLOWER-BLUE AQUA-BLUE
    TURQUOISE-BLUE SAPPHIRE-BLUE AZURE-BLUE OLIVE-GREEN SAGE-GREEN KHAKI-GREEN TEAL-GREEN MINT-GREEN LIME-GREEN
    EMERALD-GREEN JADE-GREEN MOSS-GREEN CHARCOAL-GREY SLATE-GREY ASH-GREY SMOKE-GREY GRAPHITE-GREY GUNMETAL-GREY
    SILVER-GREY STONE-GREY CHARCOAL-GRAY SLATE-GRAY SILVER-GRAY CHERRY-RED WINE-RED RUBY-RED BERRY-RED BURGUNDY-RED
    CLAY-RED ROSE-PINK BLUSH-PINK CORAL-PINK FUCHSIA-PINK SALMON-PINK ASH-PINK STONE-BEIGE SAND-BEIGE CHOCOLATE-BROWN
    COFFEE-BROWN MOCHA-BROWN CHESTNUT-BROWN CARAMEL-BROWN TOFFEE-BROWN TAUPE-BROWN MUSTARD-YELLOW LEMON-YELLOW
    LIME-YELLOW RUST-ORANGE PLUM-PURPLE PEARL-WHITE CHALK-WHITE ROSE-GOLD BLUE-BLACK
""".split())
# a denim finish right after a colour is part of it (DARK BLUE RINSE); a wash goes with a plain colour (STONE WASH BLUE)
FINISHES = frozenset("RINSE BLEACH".split())
FABRICS = frozenset("DENIM CHAMBRAY".split())    # colour words that are the fabric next to a colour of the garment
CODE_LENGTH = 2                                  # a last word of at most this many characters is a code ('BG', 'RX')
# fit and size codes at the end of a description: no colour ('PULL ON CLOUD TAL' is Cloud)
FIT_CODES = frozenset("TAL TALL REG PET PETITE LNG SHT XXS XXL XXXL XXXXL SML LGE LRG PLS".split())
_WORD = re.compile(r"[^\W_]+")                   # letters and digits, also with accents (ÉCRU)
_JOINER = re.compile(r"\s*[/&+\-]?\s*")          # what may stand between two words of one phrase


class ColourReading(NamedTuple):
    """What a description says about the colour (see the module docstring)."""

    colour: str | None              # the colour of the lines
    how: str                        # "found", "unclear", "guessed" or "none" (see colour_from_description)
    named: list[str]                # the colours it names that count, in the order of the text (for a message)
    trim: str | None                # the trim right after the colour ('PIPING', 'CONTRAST STITCH'), when the colour may
                                    # be that trim's


@dataclass(frozen=True)
class _Phrase:
    text: str                       # in title case
    trim: str | None                # the trim word right after it (BUTTON, PRINT ...), or None
    second: bool = False            # the second (third ...) of colours side by side: the colour of something else
    sure: bool = False              # a metal or pearl right before a fastening or a trimming: that trim's colour
    trim_text: str | None = None    # the words from the colour to its trim word ('CONTRAST STITCH'), for a message
    passed: bool = False            # CONTRAST or TIPPED stands before the trim word: the trim is a trimming
    key: str = ""                   # its words in capitals, without accents ('DENIM')
    run: int = 0                    # the run of colour words it comes from (colours side by side are one run)
    last: bool = False              # it ends the description (only codes after it)


def colour_from_description(description: object) -> tuple[str | None, str]:
    """(the colour, how it was found) of an Item Description. How: "found" (no doubt), "unclear" (it names other
    colours too, or the colour may be the colour of a trim: check it), "guessed" (no colour word: the last word that
    is not a code), "none" (a blank description, or one without any word)."""
    reading = read_colour(description)
    return reading.colour, reading.how


def read_colour(description: object) -> ColourReading:
    """The colour of an Item Description, how it was found, the colours it names and the trim word after the colour
    when the colour may be that trim's (see the module docstring)."""
    phrases = _without_fabrics(_phrases(description))
    if phrases:
        garment = [p for p in phrases if p.trim is None and not p.second]
        designs = [p for p in phrases if not p.sure and not p.passed and (p.trim in PATTERNS or p.trim in FASTENINGS)]
        parts = [p for p in phrases if p.trim in PARTS and not p.passed]
        chosen = (garment or designs or parts or phrases)[-1]
        named = list(dict.fromkeys(p.text for p in phrases if not p.sure or p is chosen))
        if chosen.key.startswith("OXFORD "):                # the shade Oxford Blue, or a blue shirt of Oxford cloth?
            named = list(dict.fromkeys([*named, title_case(chosen.key[len("OXFORD "):])]))
        trim = chosen.trim_text if chosen.sure or chosen.passed or chosen.trim in TRIMMINGS else None
        return ColourReading(chosen.text, "unclear" if len(named) > 1 or trim else "found", named, trim)
    words = _WORD.findall(str(description or "").upper())
    if not words:
        return ColourReading(None, "none", [], None)
    while len(words) > 1 and _is_code(words[-1]):
        words.pop()                              # PULL ON CHERRY BG 2PK: BG and 2PK are codes
    return ColourReading(title_case(words[-1]), "guessed", [], None)


def _without_fabrics(phrases: list[_Phrase]) -> list[_Phrase]:
    """The phrases without DENIM and CHAMBRAY when a colour of the garment goes with them: one with no trim word after
    it, side by side with the fabric ('BLACK DENIM JEAN', 'JACKET DENIM BLUE') or at the end of the description ('DENIM
    JACKET BLACK'); not 'SHIRT DENIM WHITE CUFF', 'DENIM JACKET CREAM BORG'. The colour after a fabric in its run is
    then the first of that run."""
    fabric_runs = {p.run for p in phrases if p.key in FABRICS}
    if not any(p.key not in FABRICS and p.trim is None and (p.run in fabric_runs or p.last) for p in phrases):
        return phrases
    kept: list[_Phrase] = []
    for p in phrases:
        if p.key in FABRICS:
            continue
        first = not any(k.run == p.run for k in kept)
        kept.append(replace(p, second=False) if first and p.second else p)
    return kept


def _is_code(word: str) -> bool:
    """A short code, a pack count or a fit or size code at the end of a description: BG, RX, 2PK, X3, TAL, XXL (BLK and
    INK are no codes)."""
    return len(word) <= CODE_LENGTH or any(ch.isdigit() for ch in word) or word in FIT_CODES


def colour_phrases(description: object) -> list[str]:
    """The colours a description names that count, in title case and in the order of the text: 'RED TOP BLUE' ->
    ['Red', 'Blue']; 'NAVY WHITE STRIPE TEE' -> ['Navy', 'White']. A metal or pearl fastening or trimming
    ('CARDIGAN NAVY PEARL BUTTON': Pearl) does not count, unless it is the colour."""
    return read_colour(description).named


def _phrases(description: object) -> list[_Phrase]:
    """Every colour phrase of a description, in the order of the text, with the trim word right after it."""
    upper = str(description or "").upper()
    matches = list(_WORD.finditer(upper))
    words = [_plain(match[0]) for match in matches]          # for looking up: without accents
    found: list[_Phrase] = []
    i = run = 0
    while i < len(words):
        end = _unit(upper, matches, words, i)
        if end is None:
            i += 1
            continue
        units = [(i, end)]                       # the colours of the phrase: (its first word, the word after it)
        side = [False]                           # ... side by side with the colour before it (only spaces between)
        while True:                              # what goes on with the phrase
            end = _suffixes(upper, matches, words, end)
            units[-1] = (units[-1][0], end)
            if end < len(words) and _joined(upper, matches[end - 1], matches[end]):
                start, more = end, _unit(upper, matches, words, end)
                if more is None and words[end] == "AND" and end + 1 < len(words) and _joined(upper, matches[end],
                                                                                              matches[end + 1]):
                    start, more = end + 1, _unit(upper, matches, words, end + 1)
                if more is not None:
                    side.append(start == end and _side_by_side(upper, matches[end - 1], matches[end]))
                    units.append((start, more))
                    end = more
                    continue
            break
        last = all(_is_code(word) for word in words[end:])      # only codes after the run (JEAN STONE WASH BLUE RX)
        found.extend(_split(upper, matches, words, units, side, *_trim(upper, matches, words, end), last=last, run=run))
        i, run = end, run + 1
    return found


def _split(text: str, matches: list[re.Match[str]], words: list[str], units: list[tuple[int, int]],
           side: list[bool], trim: str | None, trim_text: str | None, passed: bool, *, last: bool,
           run: int) -> list[_Phrase]:
    """A run of colours (``units``; ``side``: side by side with the one before) as phrases: colours side by side are cut
    apart unless they are one colour (see _one_colour); the trim word after the run belongs to its last phrase.
    ``last``: only codes follow the run."""
    cuts = [k for k in range(1, len(units)) if side[k] and not _one_colour(
        words, units[k - 1], units[k], at_end=last and trim is None and k == len(units) - 1)]
    found: list[_Phrase] = []
    for first, end in zip([0, *cuts], [*cuts, len(units)]):
        after = trim if end == len(units) else None
        span = text[matches[units[first][0]].start():matches[units[end - 1][1] - 1].end()]
        key = [words[k] for start, stop in units[first:end] for k in range(start, stop)]
        sure = (after in FASTENINGS or after in TRIMMINGS) and (key == ["ROSE", "GOLD"] or (
            len(key) == 1 and key[0] in METALS))
        found.append(_Phrase(_shown(span), after, first > 0, sure, trim_text if after else None,
                             passed and after is not None, " ".join(key), run, last and end == len(units) and trim is None))
    return found


def _one_colour(words: list[str], left: tuple[int, int], right: tuple[int, int], *, at_end: bool) -> bool:
    """True when two colours side by side are one colour: a known pair (NAVY BLUE, OLIVE GREEN, ROSE GOLD ...: the
    last word of the first and the first word of the second: NAVY BLUE MARL too, not BLACK LIGHT PINK), a colour and a
    denim finish (DARK BLUE RINSE), a colour and its wash (GREY ACID WASH), or a wash and a colour when they end the
    description (``at_end``: STONE WASH BLUE; not MID WASH BLACK BUTTON, MID WASH ORANGE STITCH); never a metal or a
    fabric with a wash. Else they are two colours (NAVY WHITE, MUSTARD BLACK, BLACK LIGHT PINK)."""
    first, second = [words[k] for k in range(*left)], [words[k] for k in range(*right)]
    if second == [second[-1]] and second[-1] in FINISHES:
        return True
    if first[-1] in WASHES or second[-1] in WASHES:
        if any(word in METALS or word in FABRICS for word in first + second):
            return False
        return second[-1] in WASHES or at_end
    return (first[-1], second[0]) in ONE_COLOUR


def _suffixes(text: str, matches: list[re.Match[str]], words: list[str], end: int) -> int:
    """Where a colour ends with the endings right after it (GREY MARL; not the WASH of a wash bag: NAVY WASH BAG)."""
    while (end < len(words) and words[end] in SUFFIXES and _joined(text, matches[end - 1], matches[end])
           and not (words[end] == "WASH" and end + 1 < len(words) and words[end + 1] in ("BAG", "BAGS"))):
        end += 1
    return end


def _trim(text: str, matches: list[re.Match[str]], words: list[str],
          end: int) -> tuple[str | None, str | None, bool]:
    """(the trim word, the words from the colour to it, whether CONTRAST or TIPPED stands before it) when a trim word
    comes right after a colour that ends at ``end`` (only spaces or a '-' between: 'WHITE CONTRAST STITCH'). CONTRAST or
    TIPPED with no trim word after them is a trim too ('NAVY CONTRAST TIPPED'). Else (None, None, False)."""
    k = end
    while k < len(words) and words[k] in PASSED and _close(text, matches[k - 1], matches[k]):
        k += 1
    if k < len(words) and words[k] in TRIMS and _close(text, matches[k - 1], matches[k]):
        return words[k], " ".join(text[matches[end].start():matches[k].end()].split()), k > end
    if k > end and (k == len(words) or _unit(text, matches, words, k) is None):   # (not POLO NAVY CONTRAST WHITE COLLAR)
        return words[k - 1], " ".join(text[matches[end].start():matches[k - 1].end()].split()), True
    return None, None, False


def _close(text: str, left: re.Match[str], right: re.Match[str]) -> bool:
    """True when only spaces or a '-' stand between two words."""
    return re.fullmatch(r"\s*-?\s*", text[left.end():right.start()]) is not None


def _side_by_side(text: str, left: re.Match[str], right: re.Match[str]) -> bool:
    """True when only spaces stand between two words (no '/', '&', '+' or '-' joins them)."""
    return not text[left.end():right.start()].strip()


def title_case(value: str) -> str:
    """Each word with a capital first letter, also after '/' or '-': 'BLACK/WHITE' -> 'Black/White', 'ÉCRU' -> 'Écru'."""
    return re.sub(r"[^\W\d_]+", lambda word: word[0].capitalize(), value)


def _plain(word: str) -> str:
    """A word without its accents, for looking it up: 'ÉCRU' -> 'ECRU'."""
    return "".join(ch for ch in unicodedata.normalize("NFKD", word) if not unicodedata.combining(ch))


def _unit(text: str, matches: list[re.Match[str]], words: list[str], i: int) -> int | None:
    """Where a colour word ends (the index of the next word) when one starts at ``i``, its modifiers first; else None.
    A wash after a modifier is a colour too (MID WASH)."""
    k = i
    while k + 1 < len(words) and words[k] not in COLOURS and (
            words[k] in MODIFIERS or words[k + 1] in MODIFIER_PAIRS.get(words[k], ())) and _joined(
            text, matches[k], matches[k + 1]):
        k += 1
    return k + 1 if words[k] in COLOURS or (k > i and words[k] in WASHES) else None


def _joined(text: str, left: re.Match[str], right: re.Match[str]) -> bool:
    """True when only spaces and at most one '/', '&', '+' or '-' stand between two words."""
    return _JOINER.fullmatch(text, left.end(), right.start()) is not None


def _shown(phrase: str) -> str:
    """A phrase as the colour is written: single spaces, '/' and '-' without spaces, '&' and '+' with spaces (AND
    between two colours is '&'), title case."""
    phrase = re.sub(r"\s*([/-])\s*", r"\1", " ".join(phrase.split()))
    phrase = re.sub(r"\s*([&+])\s*", r" \1 ", phrase)
    phrase = re.sub(r"(?<=\s)AND(?=\s)", "&", phrase)
    return title_case(phrase)
