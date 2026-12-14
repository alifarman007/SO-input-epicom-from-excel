"""The size ratio (% per size, from the buyer's mail): parse_ratios / parse_percent, and split(), the exact
largest-remainder split of a colour's units into whole units per size."""

import json
import math
import random
from fractions import Fraction

import pytest

from helpers import IMAGE_RATIO
from quince_so import ALL_STYLES, DEFAULT_SIZES, SizeRatioError, parse_ratios, split, unique_keys
from quince_so.ratio import parse_percent


def ratio(sizes):
    """The parsed ratio of every style ("*")."""
    return parse_ratios({"*": sizes})["*"]


def units(total, sizes):
    return [n for _, n in split(total, ratio(sizes))]


# --- percentages ----------------------------------------------------------------------------------

@pytest.mark.parametrize("value, expected", [
    (10, Fraction(10)), (0, Fraction(0)), (100, Fraction(100)), (100.0, Fraction(100)),
    (10.3, Fraction(103, 10)), (0.1, Fraction(1, 10)), (32.2, Fraction(161, 5)),     # as written, not binary
    ("10.3", Fraction(103, 10)), ("10.3%", Fraction(103, 10)), (" 10.3 % ", Fraction(103, 10)),
    ("10,3", Fraction(103, 10)), ("10,3%", Fraction(103, 10)), ("0", Fraction(0)), ("100", Fraction(100)),
    ("100.00", Fraction(100)), (".5", Fraction(1, 2)), ("99.99", Fraction(9999, 100)),
])
def test_percent_as_number_or_text(value, expected):
    assert parse_percent(value) == expected


@pytest.mark.parametrize("value", [
    True, False, float("nan"), float("inf"), float("-inf"), -1, -0.1, "-5", 100.01, 101, "101", "100.5%",
    "", "  ", "%", "abc", "ten", "1e2", "10..3", "1.2.3", "10,3,4", "10.3,5", "10 %%", None, [10], {"S": 10},
])
def test_not_a_percentage(value):
    assert parse_percent(value) is None


# --- parse_ratios ---------------------------------------------------------------------------------

def test_no_ratio():
    assert parse_ratios(None) == {} and parse_ratios({}) == {}


def test_styles_sizes_and_percentages_as_given():
    ratios = parse_ratios({" * ": {"XS": 10.3, "S": "29.5", "M": "32,2%", "L": 19.5, "XL": "8.5 %", "XXL": 0,
                                   "XXXL": "0"},
                           "  W-LKT  54 ": {" x  s ": 40, "M": 60}})
    assert list(ratios) == [ALL_STYLES, "w-lkt 54"]                 # style key: single spaces, case ignored
    star, style = ratios["*"], ratios["w-lkt 54"]
    assert (star.style, star.sizes) == ("*", ("XS", "S", "M", "L", "XL", "XXL", "XXXL"))
    assert star.percents[2] == Fraction(161, 5) and star.total == 100
    assert star.as_dict() == IMAGE_RATIO and isinstance(star.as_dict()["XXL"], int)
    assert (style.style, style.sizes, style.as_dict()) == ("W-LKT 54", ("x s", "M"), {"x s": 40, "M": 60})
    assert DEFAULT_SIZES == ("XS", "S", "M", "L", "XL", "XXL", "XXXL")


@pytest.mark.parametrize("sizes", [
    {"S": 49.5, "M": 50}, {"S": 50.5, "M": 50}, {"S": "49.5%", "M": "50"}, {"S": "50,5", "M": 50},
    {"A": 0.1, "B": 64.1, "C": 35.3},              # 99.5 exactly; as floats 0.1 + 64.1 + 35.3 = 99.49999999999999
    {"A": 0.2, "B": 84.4, "C": 15.9},              # 100.5 exactly; as floats 100.50000000000001
    {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.4},    # 99.9, a rounded mail
])
def test_percentages_may_add_up_to_100_give_or_take_half_a_percent(sizes):
    assert ratio(sizes).sizes == tuple(sizes)


@pytest.mark.parametrize("sizes, shown", [
    ({"S": 49.4, "M": 50}, "99.4%"), ({"S": 50.6, "M": 50}, "100.6%"), ({"S": "49.49", "M": 50}, "99.49%"),
    ({"S": 50.51, "M": 50}, "100.51%"), ({"S": 30, "M": 40}, "70%"), ({"S": 100, "M": 100}, "200%"),
])
def test_percentages_that_do_not_add_up_to_100_are_refused(sizes, shown):
    with pytest.raises(SizeRatioError, match=f"adds up to {shown}, not 100%"):
        ratio(sizes)


def test_all_sizes_0_is_refused():
    with pytest.raises(SizeRatioError, match="0% for every size"):
        ratio({"S": 0, "M": "0%", "L": 0.0})


@pytest.mark.parametrize("sizes", [{"S": 50, "s": 50}, {"XL": 50, " xl ": 50}, {"X L": 50, "x  l": 50}])
def test_a_size_given_twice_is_refused(sizes):
    with pytest.raises(SizeRatioError, match="twice"):
        ratio(sizes)


def test_a_style_given_twice_is_refused():
    with pytest.raises(SizeRatioError, match="W-LKT-54|w-lkt-54"):
        parse_ratios({"W-LKT-54": {"S": 100}, " w-lkt-54 ": {"M": 100}})
    with pytest.raises(SizeRatioError, match="twice"):
        parse_ratios({"*": {"S": 100}, " * ": {"M": 100}})


@pytest.mark.parametrize("value", [
    [{"S": 100}], "XS=10,S=90", 5,                                  # not {style: {size: percent}}
    {"": {"S": 100}}, {"  ": {"S": 100}}, {5: {"S": 100}},          # style without a name
    {"*": [10, 90]}, {"*": {}}, {"*": 100}, {"*": "S=100"}, {"*": None},
    {"*": {"": 100}}, {"*": {"  ": 100}}, {"*": {5: 100}},            # size without a name
    {"*": {"S" * 41: 100}},                                          # size name too long
    {"*": {f"S{i}": 2 for i in range(51)}},                          # too many sizes
    {"*": {"S": "abc", "M": 100}}, {"*": {"S": True, "M": 99}}, {"*": {"S": -10, "M": 110}},
    {"*": {"S": float("nan"), "M": 100}}, {"*": {"S": 101}},
])
def test_unusable_ratios_are_refused(value):
    with pytest.raises(SizeRatioError):
        parse_ratios(value)


def test_the_message_names_the_style_and_the_size():
    with pytest.raises(SizeRatioError, match=r"style W-LKT-54: M is 'abc', not a percentage from 0 to 100"):
        parse_ratios({"W-LKT-54": {"S": 50, "M": "abc"}})


def test_limits():
    assert len(ratio({f"S{i}": 2 for i in range(50)}).sizes) == 50
    assert ratio({"S" * 40: 100}).sizes == ("S" * 40,)
    with pytest.raises(SizeRatioError, match="10,001 styles"):
        parse_ratios({f"ST-{i}": {"M": 100} for i in range(10_001)})


# --- split ----------------------------------------------------------------------------------------

def test_split_of_the_mail_example():
    assert split(2157, ratio(IMAGE_RATIO)) == [("XS", 222), ("S", 636), ("M", 695), ("L", 421), ("XL", 183),
                                               ("XXL", 0), ("XXXL", 0)]
    assert units(1406, IMAGE_RATIO) == [145, 415, 453, 274, 119, 0, 0]
    assert units(100, IMAGE_RATIO) == [10, 30, 32, 20, 8, 0, 0]       # .5 ties: S (29.5%) and L (19.5%) before XL
    assert units(1, IMAGE_RATIO) == [0, 0, 1, 0, 0, 0, 0]             # the largest remainder: M
    assert units(0, IMAGE_RATIO) == [0] * 7


def test_split_is_exact_not_floating_point():
    # 0.45 / 1.45 / 8.1: A and B tie at .45 exactly, so the larger percentage (B) gets the unit; in floating
    # point A's remainder (0.45000000000000001) would beat B's (0.44999999999999996)
    assert split(10, ratio({"A": 4.5, "B": 14.5, "C": 81})) == [("A", 0), ("B", 2), ("C", 8)]


def test_ties_larger_remainder_then_larger_percentage_then_the_size_given_first():
    assert units(1, {"S": 50, "M": 50}) == [1, 0]
    assert split(1, ratio({"M": 50, "S": 50})) == [("M", 1), ("S", 0)]
    assert units(2, {"S": 25, "M": 25, "L": 25, "XL": 25}) == [1, 1, 0, 0]
    assert units(10, {"A": 4.5, "B": 4.5, "C": 91}) == [1, 0, 9]
    assert units(2, {"A": 25, "B": 75}) == [0, 2]                     # .5 / .5: the larger percentage
    assert units(3, {"A": 30, "B": 70}) == [1, 2]                     # .9 / .1: the larger remainder first


def test_percentages_are_taken_relative_to_their_own_sum():
    assert units(1000, {"S": 49.5, "M": 50}) == [497, 503]             # 99.5%: 497.49 / 502.51
    assert units(1000, {"S": 50.5, "M": 50}) == [502, 498]             # 100.5%
    assert units(999, {"S": 33.3, "M": 33.3, "L": 33.3}) == [333, 333, 333]
    assert units(200, {"S": 49.95, "M": 49.95}) == [100, 100]          # 99.9% counts as 100%


def test_sizes_with_0_percent_never_get_a_unit():
    sizes = {"XS": 0, "S": 33.3, "M": 0, "L": 66.7, "XL": 0, "XXL": "0%"}
    for total in range(300):
        got = dict(split(total, ratio(sizes)))
        assert got["XS"] == got["M"] == got["XL"] == got["XXL"] == 0 and got["S"] + got["L"] == total


def random_sizes(rng):
    """1-8 sizes whose percentages (0.1 steps, some 0, as numbers or texts) add up to 100 +/- 0.5."""
    names = rng.sample(["XS", "S", "M", "L", "XL", "XXL", "XXXL", "2XL"], rng.randint(1, 8))
    live = rng.sample(range(len(names)), rng.randint(1, len(names)))     # the others are 0%
    cuts = sorted(rng.randint(0, 1000) for _ in range(len(live) - 1))
    tenths = [0] * len(names)
    for i, part in zip(live, (b - a for a, b in zip([0, *cuts], [*cuts, 1000]))):
        tenths[i] = part
    big = max(range(len(tenths)), key=tenths.__getitem__)                 # 12.5% or more
    tenths[big] = min(1000, tenths[big] + rng.choice((0, 0, rng.randint(-5, 5))))   # rounded figures: 99.5..100.5
    shown = [rng.choice((lambda t: t / 10, lambda t: f"{t / 10}", lambda t: f"{t / 10}%",
                         lambda t: f"{t // 10},{t % 10}", lambda t: t // 10 if t % 10 == 0 else t / 10))(t)
             for t in tenths]
    return dict(zip(names, shown))


def test_split_keeps_the_total_for_many_random_totals_and_ratios():
    rng = random.Random(20261214)
    for _ in range(3000):
        sized = ratio(random_sizes(rng))
        total = rng.choice((rng.randint(0, 12), rng.randint(0, 5000), rng.randint(0, 10_000_000)))
        result = split(total, sized)
        assert [size for size, _ in result] == list(sized.sizes)
        got = [n for _, n in result]
        assert sum(got) == total and all(isinstance(n, int) and n >= 0 for n in got)
        shares = [Fraction(total) * p / sized.total for p in sized.percents]
        for n, share, percent in zip(got, shares, sized.percents):
            assert n in (math.floor(share), math.ceil(share))         # within one unit of the exact share
            assert percent or n == 0                                    # 0% never gets a unit
        # largest remainder: every size rounded up ranks above every size rounded down
        rank = [(s - math.floor(s), p, -i) for i, (s, p) in enumerate(zip(shares, sized.percents))]
        up = [i for i, (n, s) in enumerate(zip(got, shares)) if n > s]
        down = [i for i, (n, s) in enumerate(zip(got, shares)) if n < s]
        assert all(rank[i] > rank[j] for i in up for j in down)
        assert len(up) == total - sum(math.floor(s) for s in shares)
        for i, j in ((i, j) for i in range(len(got)) for j in range(len(got)) if i < j):
            pi, pj = sized.percents[i], sized.percents[j]
            assert (got[i] >= got[j]) if pi >= pj else (got[i] <= got[j])   # a larger percentage never gets less


# --- review fixes: keys twice in JSON, text that is not valid Unicode, exact sums in messages --------------------

def test_json_with_a_key_twice_is_refused():
    with pytest.raises(SizeRatioError, match='has "S" twice in the same object'):
        json.loads('{"*": {"S": 60, "M": 40, "S": 0}}', object_pairs_hook=unique_keys)
    with pytest.raises(SizeRatioError, match=r'has "\*" twice'):
        json.loads('{"*": {"S": 100}, "*": {"M": 100}}', object_pairs_hook=unique_keys)
    assert json.loads('{"*": {"S": 60, "M": 40}}', object_pairs_hook=unique_keys) == {"*": {"S": 60, "M": 40}}


@pytest.mark.parametrize("value", [{"*": {"\ud800": 50, "M": 50}}, {"W-\udc00": {"S": 100}}])
def test_names_that_are_not_valid_text_are_refused_and_the_message_can_be_shown(value):
    with pytest.raises(SizeRatioError, match="not valid text") as error:
        parse_ratios(value)
    str(error.value).encode("utf-8")                     # (a lone surrogate would make the error itself unprintable)


def test_a_sum_just_outside_the_tolerance_is_shown_exactly():
    with pytest.raises(SizeRatioError, match=r"adds up to 100\.5004%, not 100%"):
        parse_ratios({"*": {"S": 50.5004, "M": 50}})
    with pytest.raises(SizeRatioError, match=r"adds up to 99\.4996%, not 100%"):
        parse_ratios({"*": {"S": "49.4996", "M": 50}})
