"""Label filters of a pivot table under other regional settings: ``compute`` against its capture.

``german_labels`` (both platforms) has the table each filter leaves in a German Excel: a criterion
in a file is read as in en-US, and the text it is matched with is shown in the region's form.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from xlformat import RegionalSettings

from tests import test_pivot_citem as citem
from xlrecalc import UnsupportedError
from xlrecalc.pivot import FILE_FILTER_KINDS, Field, Filter, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "german_labels.tsv",
    "mac": CAPTURES / "german_labels_mac.tsv",
}


def _rows(platform: str) -> list[list[str]]:
    lines = FILES[platform].read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


def _kept(platform: str) -> dict[str, float]:
    """Each case's grand total, a sum of powers of two that names the items kept."""
    kept: dict[str, float] = {}
    for case, kind, where, _, value in _rows(platform):
        kept.setdefault(case, 0.0)
        if kind == "cell" and where.startswith("B") and where != "B3":  # the last one stays
            kept[case] = float(ast.literal_eval(value))
    return kept


def _total(rule: Filter, base: str, path: Path, platform: str) -> float:
    from capture.pivot_number_format_probe import SOURCES

    items = SOURCES[base]
    result, _, _ = citem.compute_file(
        path, {"Item": items, "Amount": [2**k for k in range(len(items))]}, {"Item": (rule,)},
        platform=platform, regional_settings=RegionalSettings("de-DE"),
    )  # fmt: skip
    return float(result.values.get((len(result.row_lines) - 1, 0, 0)) or 0)  # type: ignore[arg-type]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_german_excel_s_label_filters(platform: str, tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from capture.german_labels_probe import CASES
    from capture.pivot_number_format_probe import write

    kept = _kept(platform)
    for case, spec in CASES.items():
        path = tmp_path / f"{case}.xlsx"
        write(spec, path)
        _, kind, first, second, options = spec[3]
        rule = Filter(FILE_FILTER_KINDS[kind], options.get("val", first), second,
                      match_shown_text="listed" in options)  # fmt: skip
        assert _total(rule, spec[0], path, platform) == kept[case], case


def _spanish(platform: str, items: list[object], rule: Filter) -> list[object]:
    """The items a filter keeps under Spain's settings."""
    result = compute(
        {"Item": items, "Amount": [1.0] * len(items)}, rows=["Item"], values=[("Amount", "sum")],
        order="build", platform=platform, regional_settings=RegionalSettings("es-ES"),
        fields={"Item": Field(filters=(rule,))},
    )  # fmt: skip
    return [x for x, keep in zip(items, result.kept_records["Item"], strict=True) if keep]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_label_filters_in_spain(platform: str) -> None:
    """The items an Excel in Spain keeps on both platforms."""
    numbers: list[object] = [1.5, 2.5, 3.0, 7.0, 8.0, 9.0, 15.0, 1234.5]
    greater, equal = "label_greater_than", "label_equals"
    assert _spanish(platform, numbers, Filter(greater, "1.5")) == numbers[1:]
    assert _spanish(platform, numbers, Filter(greater, "1,5")) == numbers[1:]
    assert _spanish(platform, numbers, Filter(equal, "1,5", match_shown_text=True)) == [1.5]
    assert _spanish(platform, numbers, Filter(equal, "1.5", match_shown_text=True)) == []


def test_a_name_with_a_tilde_is_compared_on_windows_alone() -> None:
    names: list[object] = ["Nube", "Nuñez", "Oca", "Ñandú", "luz"]
    rule = Filter("label_greater_than", "nz")
    assert _spanish("windows", names, rule) == ["Oca", "Ñandú"]
    with pytest.raises(UnsupportedError):
        _spanish("mac", names, rule)
