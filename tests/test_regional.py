"""Regional settings: resolved on entry, and the results of an Excel in Germany, Spain and Mexico
(captures ``german_*``, ``spanish_*`` and ``mexican_*``)."""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
import re
from pathlib import Path
from types import SimpleNamespace

import pytest
import xlformat

import xlrecalc
from tests import test_pivot as pivots
from xlrecalc import ErrorValue
from xlrecalc._functions._pivotdata import _same_item
from xlrecalc._regional import region
from xlrecalc.pivot import Field, Grouping, compute

CAPTURES = Path(__file__).parent / "captures"
GERMAN = xlformat.RegionalSettings("de-DE")
PLATFORMS = ("windows", "mac")
PIVOTS = {
    "de-DE": ("german_pivot", "german_pivot_mac"),
    "es-ES": ("spanish_pivot", "spanish_pivot_mac"),
    "es-MX": ("mexican_pivot", "mexican_pivot_mac"),
}
"""The captures of each region's pivot tables: Excel for Windows', Excel for Mac's."""


def _held(platform: str, tag: str) -> list[list[str]]:
    """The rows of a region's pivot tables."""
    windows, mac = PIVOTS[tag]
    path = CAPTURES / (f"windows/{windows}.tsv" if platform == "windows" else f"{mac}.tsv")
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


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


def _groups(platform: str, tag: str, case: str) -> dict[str, list[str]]:
    held = _held(platform, tag)
    return {f[2]: ast.literal_eval(f[4])[1] for f in held if f[:2] == [case, "group"]}


@pytest.mark.parametrize("tag", PIVOTS)
@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(
    "case", ["g_d", "g_d7", "h_d7_fix", "g_m", "g_q", "g_y", "g_my_range", "n10", "n_range"]
)
def test_groups_are_labelled_as_the_region_s_excel_labels_them(
    platform: str, case: str, tag: str
) -> None:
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
        regional_settings=xlformat.RegionalSettings(tag),
    )
    assert {n: list(g.items) for n, g in result.groups.items()} == _groups(platform, tag, case)


OWN_ORDER = {
    ("windows", "de-DE", "mon_maer"),
    *((platform, "es-ES", case) for platform in PLATFORMS for case in ("months", "day_en")),
    *(("mac", "es-ES", case) for case in ("mes_sep", "mes_sept", "dia_dos", "dia_tres")),
}
"""The lists Excel orders otherwise (QUIRKS.md). In German, the one with a name Excel for Windows'
own lacks (``Mär``), which it puts among the listed ones in an order of no rule known. In Spain, the
English names, which Excel there sorts as other texts; and on the Mac the short names, which it
lists as Excel for Windows writes them (``sep``, ``lu``), not as it shows them (``sept``,
``lun``)."""


@pytest.mark.parametrize("tag", PIVOTS)
@pytest.mark.parametrize("platform", PLATFORMS)
def test_names_sort_by_the_region_s_and_the_english_lists(platform: str, tag: str) -> None:
    pytest.importorskip("openpyxl")
    from capture import german_probe, spanish_probe

    held = _held(platform, tag)
    names = german_probe.NAMES if tag == "de-DE" else spanish_probe.NAMES
    for case, texts in names.items():
        want = [
            ast.literal_eval(f[4])
            for f in held
            if f[:2] == [case, "cell"] and f[2][0] == "A" and f[2] != "A3"
        ][:-1]
        column = list(texts.split())
        got: list[object] = []
        try:
            result = compute(
                {"Name": column, "Amount": [1.0] * len(column)},
                rows=["Name"],
                values=[("Amount", "sum")],
                fields={"Name": Field(sort="ascending")},
                platform=platform,
                regional_settings=xlformat.RegionalSettings(tag),
            )
            items = result.items["Name"]
            got = [items[line.members[0]].value for line in result.row_lines if line.members]
        except xlrecalc.UnsupportedError:  # names of two lists, by the Mac's names of Spain
            assert (platform, tag, case) == ("mac", "es-ES", "mes_sep")
        assert (got == want) != ((platform, tag, case) in OWN_ORDER), (case, got, want)


@pytest.mark.parametrize("tag", ["es-ES", "es-MX"])
@pytest.mark.parametrize("platform", PLATFORMS)
def test_getpivotdata_finds_an_item_by_the_region_s_label(platform: str, tag: str) -> None:
    """A value where the field shows an item of that label, ``#REF!`` elsewhere.

    Excel takes a number for a group of dates too (January's 1, the year 2023), which the package
    does not (QUIRKS.md).
    """
    pytest.importorskip("openpyxl")
    from capture import spanish_probe

    context = SimpleNamespace(platform=platform)
    found = 0
    for case, kind, formula, _, value in _held(platform, tag):
        if kind != "get":
            continue
        call = re.fullmatch(r'GETPIVOTDATA\("Amount",Pivot!\$A\$3,"([^"]+)",(.+)\)', formula)
        assert call is not None
        asked = ast.literal_eval(call[2])
        if isinstance(asked, int):
            assert ast.literal_eval(value) != "#REF!"
            assert not _same_item("ene", float(asked), context)  # type: ignore[arg-type]
            continue
        labels = _groups(platform, tag, case).get(call[1]) or spanish_probe.NAMES[case].split()
        shown = any(_same_item(label, asked, context) for label in labels)  # type: ignore[arg-type]
        assert shown == (ast.literal_eval(value) != "#REF!"), (case, formula)
        found += shown
    assert found > 60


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


@pytest.mark.parametrize(
    ("region_tag", "space"), [("es-AR", "\u202f"), ("es-CO", "\u00a0"), ("es-MX", " ")]
)
def test_windows_reads_a_half_day_with_its_own_space_alone(region_tag: str, space: str) -> None:
    """Captures ``argentine_spaces``, ``colombian_spaces``, ``mexican_spaces``."""
    preset = xlformat.RegionalSettings("es-MX").resolve("windows")
    settings = dataclasses.replace(
        preset, region=region_tag, am_pm=(f"a.{space}m.", f"p.{space}m.")
    )
    for other in (" ", "\u00a0", "\u202f"):
        formula = f'IFERROR(VALUE("2:30 p.{other}m."),"no")'
        found = xlrecalc.evaluate(formula, platform="windows", regional_settings=settings)
        assert found == (14.5 / 24 if other == space else "no"), ascii(other)
