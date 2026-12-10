"""Label filters on formatted fields and renamed items: ``compute`` against its capture.

Each case's workbook before the refresh gives ``compute``'s input, the pivot field's own number
format among it (``test_pivot_citem``'s reader); Excel's refreshed copy gives every line, value and
field item (capture ``pivot_number_format``, both platforms).
"""

from __future__ import annotations

import datetime as dt
import zipfile
from pathlib import Path

import pytest

from tests import test_pivot_citem as citem
from xlrecalc import UnsupportedError
from xlrecalc._pivot_filters import foreign_names
from xlrecalc.pivot import FILE_FILTER_KINDS, Field, Filter, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_number_format.tsv",
    "mac": CAPTURES / "pivot_number_format_mac.tsv",
}


# refused: xlformat names months in English alone (dde_mai); on the Mac, two symbols' order
MAC_SYMBOLS = {"t_gt_op", "t_gt_paren", "t_lt_paren"}


def _cases() -> list[str]:
    from capture.pivot_number_format_probe import CASES

    return list(CASES)


def _listed(path: Path) -> bool:
    """Whether the workbook holds its equals as a list of one text, matched as shown."""
    with zipfile.ZipFile(path) as z:
        return b"<filters><filter val=" in z.read("xl/pivotTables/pivotTable1.xml")


def _rule(case: str) -> Filter:
    """The filter Excel applies: ``customFilter@val``'s criterion where the file's two differ."""
    from capture.pivot_number_format_probe import CASES, MADE

    spec = CASES[case]
    if isinstance(spec, str):
        _, _, kind, *texts = MADE[spec.removeprefix("made:")]
        return Filter(FILE_FILTER_KINDS[f"caption{kind}"], *texts)
    _, kind, first, second, options = spec[3]
    return Filter(FILE_FILTER_KINDS[kind], options.get("val", first).rstrip("*")
                  if "val" in options else first, second)  # fmt: skip


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_number_format_probe import case_file, source_of

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    if _listed(path):
        pytest.skip("an equals held as a list of one text, which compute is not told")
    source = source_of(case)
    name = next(iter({"Item", "When"} & set(source)))
    return citem.compute_file(path, source, {name: (_rule(case),)}, platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_label_filters_test_the_text_shown(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    if case == "dde_mai" or (platform == "mac" and case in MAC_SYMBOLS):
        with pytest.raises(UnsupportedError):
            computed(case, tmp_path, platform)
        return
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    citem.compare(result, n, columns, *citem._excel(case, platform))


@pytest.mark.parametrize(
    ("code", "foreign"),
    [
        ("[$-407]d. mmmm yyyy", True), ("[$-de-DE]ddd", True), ("[$-407]dd.mm.yyyy", False),
        ("[$-409]d-mmm-yy", False), ("[$-809]mmmm", False), ("[$-F800]dddd, mmmm", False),
        ("[$-x-sysdate]dddd", False), ("[$-en-US]mmm", False), ("[$€-407]#,##0.00", False),
        ('[$-407]0" mmm"', False), ("mmmm", False),
    ],
)  # fmt: skip
def test_formats_naming_months_in_another_language(code: str, foreign: bool) -> None:
    assert foreign_names(code) is foreign


def test_a_foreign_format_is_refused_only_where_its_text_is_tested() -> None:
    day = dt.datetime(2024, 5, 1)
    source = {"D": [day, "x"], "V": [1.0, 2.0]}

    def total(rule: Filter) -> object:
        fields = {"D": Field(filters=(rule,), number_format="[$-407]mmmm")}
        result = compute(source, rows=["D"], values=[("V", "sum")], order="build", fields=fields)
        return result.values[(len(result.row_lines) - 1, 0, 0)]

    assert total(Filter("label_equals", "5/1/2024")) == 1.0
    assert total(Filter("label_greater_than", day - dt.timedelta(days=1))) == 1.0
    with pytest.raises(UnsupportedError):
        total(Filter("label_contains", "Mai"))
