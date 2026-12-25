"""Regional settings: resolved on entry, and a German Excel's results (captures ``german_*``)."""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
from pathlib import Path

import pytest
import xlformat

import xlrecalc
from tests import test_pivot as pivots
from xlrecalc import ErrorValue
from xlrecalc._regional import region
from xlrecalc.pivot import Field, Grouping, compute

CAPTURES = Path(__file__).parent / "captures"
GERMAN = xlformat.RegionalSettings("de-DE")
PLATFORMS = ("windows", "mac")
FILES = {
    "windows": CAPTURES / "windows" / "german_pivot.tsv",
    "mac": CAPTURES / "german_pivot_mac.tsv",
}


def _held(platform: str) -> Path:
    if not FILES[platform].exists():
        pytest.skip("not captured")
    return FILES[platform]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_bare_settings_are_the_platform_s_own(platform: str) -> None:
    """``RegionalSettings()`` states nothing: grouped dates take the platform's short date."""
    days = [dt.datetime(2024, 1, 5), dt.datetime(2024, 3, 9)]
    texts = [
        compute(
            {"D": days, "V": [1.0, 2.0]},
            rows=["M"],
            values=[("V", "sum")],
            fields={"M": Field(grouping=Grouping("D", "months"))},
            platform=platform,
            regional_settings=given,
        )
        .groups["M"]
        .items
        for given in (None, xlformat.RegionalSettings())
    ]
    assert texts[0] == texts[1]
    assert texts[0][0] == ("<1/5/2024" if platform == "windows" else "<1/5/24")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_every_entry_point_fills_the_settings_in(platform: str, tmp_path: Path) -> None:
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    wb.active["A1"] = '="1.234,5"*2'
    path, out = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    wb.save(path)
    book = xlrecalc.load(path, platform=platform, regional_settings=GERMAN)
    assert book.regional_settings == GERMAN.resolve(platform)
    book.recalculate()
    assert book.value("Sheet!A1") == 2469.0
    xlrecalc.recalculate(path, out, platform=platform, regional_settings=GERMAN)
    assert openpyxl.load_workbook(out, data_only=True).active["A1"].value == 2469
    told = xlrecalc.evaluate('"1.234,5"*2', platform=platform, regional_settings=GERMAN)
    assert told == 2469.0
    short = xlrecalc.evaluate(
        'TEXT(46086,"[$-F800]")&TEXT(46086,"@")',
        platform=platform,
        regional_settings=xlformat.RegionalSettings(),
    )
    assert short == xlrecalc.evaluate('TEXT(46086,"[$-F800]")&TEXT(46086,"@")', platform=platform)


def _groups(platform: str, case: str) -> dict[str, list[str]]:
    out = {}
    for line in _held(platform).read_text(encoding="utf-8").splitlines():
        if not line.startswith("#") and line.split("\t")[:2] == [case, "group"]:
            _, _, name, _, value = line.split("\t")
            out[name] = ast.literal_eval(value)[1]
    return out


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(
    "case", ["g_d", "g_d7", "h_d7_fix", "g_m", "g_q", "g_y", "g_my_range", "n10", "n_range"]
)
def test_groups_are_labelled_as_a_german_excel_labels_them(platform: str, case: str) -> None:
    from capture.pivot_groups_probe import RECORDS

    template = pivots._template(case)
    names = ("Date", "Short", "Num", "Amount")
    columns = dict(zip(names, map(list, zip(*RECORDS, strict=True)), strict=True))
    result = compute(
        columns,
        rows=[name for name, _, _, _ in template],
        values=[("Amount", "sum")],
        items={name: items for name, _, items, _ in template},
        shared_items={name: texts for name, _, _, texts in template},
        fields={name: Field(grouping=g) for name, g, _, _ in template},
        platform=platform,
        regional_settings=GERMAN,
    )
    assert {n: list(g.items) for n, g in result.groups.items()} == _groups(platform, case)


OWN_ORDER = {("windows", "mon_maer")}
"""The list with one name Excel for Windows' own lacks (``Mär``): Excel puts it among the listed
ones, in an order of no rule known (QUIRKS.md)."""


@pytest.mark.parametrize("platform", PLATFORMS)
def test_names_sort_by_the_german_and_the_english_lists(platform: str) -> None:
    pytest.importorskip("openpyxl")
    from capture.german_probe import NAMES

    held = [ln.split("\t") for ln in _held(platform).read_text(encoding="utf-8").splitlines()]
    for case, texts in NAMES.items():
        want = [
            ast.literal_eval(f[4])
            for f in held
            if f[:2] == [case, "cell"] and f[2][0] == "A" and f[2] != "A3"
        ][:-1]
        column = list(texts.split())
        result = compute(
            {"Name": column, "Amount": [1.0] * len(column)},
            rows=["Name"],
            values=[("Amount", "sum")],
            fields={"Name": Field(sort="ascending")},
            platform=platform,
            regional_settings=GERMAN,
        )
        got = [result.items["Name"][ln.members[0]].value for ln in result.row_lines if ln.members]
        assert (got == want) != ((platform, case) in OWN_ORDER), (case, got, want)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_cell_format_codes(platform: str, tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from capture.cell_format_probe import build, formulas
    from capture.german_probe import ROWS

    from tests.test_cell_format import _values

    held = CAPTURES / ("" if platform == "mac" else "windows") / "german_cells.tsv"
    if not held.exists():
        pytest.skip("not captured")
    want = _values(held)
    src = tmp_path / "cells.xlsx"
    build(src, ROWS, ())
    wb = xlrecalc.load(src, platform=platform, regional_settings=GERMAN)
    wb.recalculate()
    got = {(s, c): wb.value(f"{s}!{c}") for s, c, _ in formulas(ROWS, ())}
    assert {k: v for k, v in got.items() if v != want[k]} == {}


def test_single_settings_read_and_write_numbers() -> None:
    def told(formula: str, **fields: object) -> object:
        settings = xlformat.RegionalSettings(**fields)  # type: ignore[arg-type]
        return xlrecalc.evaluate(formula, regional_settings=settings)

    assert told('"1|5"+1', decimal_separator="|") == 2.5
    assert told('"1.5"+1', decimal_separator="|") == ErrorValue.VALUE
    assert told('VALUE("1_234")', thousands_separator="_") == 1234.0
    assert told('VALUE("13/1/2026")', short_date="d/m/yyyy") == 46035.0
    assert told('VALUE("Jan 5, 2026")', long_date="dddd, d. mmmm yyyy") == ErrorValue.VALUE
    assert told("DOLLAR(-1.5)", currency="CHF", negative_currency_pattern="$-n") == "CHF-1.50"
    assert told("_xlfn.ARRAYTOTEXT({1,2})", list_separator=";") == "1; 2"


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_region_without_a_preset_is_computed_by_its_fields(platform: str) -> None:
    fields = {f.name: getattr(GERMAN.resolve(platform), f.name) for f in dataclasses.fields(GERMAN)}
    months = "janvier février mars avril mai juin juillet août septembre octobre novembre décembre"
    short = "janv. févr. mars avr. mai juin juil. août sept. oct. nov. déc."
    french = xlformat.RegionalSettings(
        **fields
        | {
            "region": "fr-FR",
            "thousands_separator": "\u202f",
            "short_date": "dd/mm/yyyy",
            "long_date": "dddd d mmmm yyyy",
            "month_names": tuple(months.split()),
            "short_month_names": tuple(short.split()),
        }
    )
    for formula, want in (
        ('VALUE("1\u202f234,5")', 1234.5),
        ('VALUE("5/3/2026")', 46086.0),
        ('VALUE("5 février 2026")', 46058.0),
        ("FIXED(1234567.891,2)", "1\u202f234\u202f567,89"),
        ("DOLLAR(1234.5)", "1\u202f234,50 €"),
    ):
        found = xlrecalc.evaluate(formula, platform=platform, regional_settings=french)
        assert found == want, formula


def test_one_region_is_kept_for_equal_settings() -> None:
    assert region(GERMAN.resolve("mac")) is region(GERMAN.resolve("mac"))
    assert region(GERMAN.resolve("mac")) is not region(GERMAN.resolve("windows"))
