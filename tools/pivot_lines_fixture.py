"""Write ``tests/captures/xlio_pivot_lines.json`` from xlio's pivot captures.

    cd ../xlio && PYTHONPATH=../xlrecalc/src uv run --with xlformat \\
        python ../xlrecalc/tools/pivot_lines_fixture.py \\
        ../xlrecalc/tests/captures/xlio_pivot_lines.json

xlio's captures ``pivot_totals``, ``pivot_tabular``, ``pivot_fields``, ``pivot_filters``,
``pivot_combos``, ``pivot_functions`` and ``pivot_pages`` (Excel for Mac and Excel for Windows
each) record a pivot table before Excel refreshed it and after. For each case and platform this
reads, with xlio's own test helpers (``tests/test_pivot_refresh.py``: ``_captured``, ``_refresh``,
``_lines``), and from its grouping captures (``pivot_group``; ``pivot_autogroup``, Excel for
Windows' automatic date grouping with collapsed items, Windows only), what
``xlrecalc.pivot.compute`` is given (the source Excel's refresh read, the
fields, their settings, items and shared items, the page fields, the grand totals) and what
Excel's refresh gives (items, shared items, row and column lines, values), and writes them as
JSON. A value is written as JSON, a date as ``{"d": ISO}``, an error as ``{"e": text}``.
"""

from __future__ import annotations

import datetime as dt
import io
import json
import subprocess
import sys
from pathlib import Path
from typing import Any

sys.path[:0] = [".", "tests"]

import xlio  # noqa: E402
from capture import (  # noqa: E402
    pivot_combos,
    pivot_fields,
    pivot_filters,
    pivot_functions,
    pivot_group,
    pivot_pages,
    pivot_tabular,
    pivot_totals,
)
from tests.test_pivot_refresh import CAPTURES, _captured, _refresh, _rows  # noqa: E402

MODULES = [
    pivot_totals, pivot_tabular, pivot_fields, pivot_filters, pivot_combos, pivot_functions,
    pivot_pages, pivot_group,
]  # fmt: skip
AUTOGROUP = ("pivot_autogroup", "auto")
"""Excel for Windows' automatic date grouping, some groups collapsed (Windows only)."""


def _value(v: Any) -> Any:
    if isinstance(v, xlio.ErrorCode):
        return {"e": str(v.text)}
    if isinstance(v, dt.datetime):
        return {"d": v.isoformat()}
    return v


def _before(mod: Any, case: str) -> Any:
    if mod is pivot_group:
        book = xlio.open(pivot_group.FILES / f"{case}.grouped.xlsx")
    elif hasattr(mod, "_base"):
        book = xlio.open(io.BytesIO(mod._base(case)))
    else:
        book = xlio.open(mod.FILES / f"{case}.before.xlsx")
    (table,) = book["Pivot"].pivot_tables
    return table


def _after(mod: Any, case: str, platform: str) -> Any:
    if mod is AUTOGROUP:
        return _captured(_rows(CAPTURES / "windows" / "pivot_autogroup.tsv", case))
    if hasattr(mod, "_base") or mod is pivot_group:
        folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
        return _captured(_rows(folder / f"{mod.SUITE}.tsv", case))
    return _refresh(mod.FILES / f"{case}.after.xlsx")


def _grouping(cache: Any, k: int) -> Any:
    group = cache.fields[k].group
    if group is None or group.range is None:
        return None
    r = group.range
    return {
        "base": cache.fields[k if group.base is None else group.base].name,
        "by": r.group_by,
        "start": None if r.auto_start else _value(r.start),
        "end": None if r.auto_end else _value(r.end),
        "interval": r.interval,
    }


def _case(mod: Any, case: str, platform: str) -> dict[str, Any]:
    if mod is AUTOGROUP:
        t = xlio.open(pivot_group.FILES / f"{case}.grouped.xlsx")["Pivot"].pivot_tables[0]
    else:
        t = _before(mod, case)
    after = _after(mod, case, platform)
    names = [f.name for f in t.cache.fields]
    pages = [p.field for p in t.page_fields]
    axis = [i for i in (*t.row_fields, *t.column_fields, *pages) if i >= 0]
    with_items = [
        i
        for i in range(len(names))
        if i in axis or (t.cache.fields[i].group is not None and t.fields[i].items)
    ]

    def shared(i: int) -> list[Any]:
        f = t.cache.fields[i]
        values = f.group.items if f.group is not None and f.group.range is not None else f.items
        return [_value(v) for v in values]

    def form(f: Any) -> str:
        return "tabular" if not f.outline else ("compact" if f.compact else "outline")

    given = {
        "source": {n: [_value(v) for v in col] for n, col in after.source.items()},
        "rows": [names[i] for i in t.row_fields if i >= 0],
        "columns": [names[i] for i in t.column_fields if i >= 0],
        "values": [[names[d.field], d.function] for d in t.data_fields],
        "items": {
            names[i]: [
                [_value(x.value), x.missing, x.index, x.hidden, x.show_details]
                for x in t.fields[i].items
                if x.type == "data"
            ]
            for i in with_items
        },
        "shared_items": {names[i]: shared(i) for i in axis},
        "fields": {
            names[i]: {
                "subtotals": "default" in t.fields[i].subtotals,
                "subtotal_top": t.fields[i].subtotal_top,
                "form": form(t.fields[i]),
                "sort": t.fields[i].sort_type,
                "grouping": _grouping(t.cache, i),
            }
            for i in axis
        },
        "pages": {names[p.field]: p.item for p in t.page_fields},
        "row_grand_totals": t.row_grand_totals,
        "column_grand_totals": t.column_grand_totals,
    }
    excel = {
        "items": {
            n: [[_value(x.value), x.missing, x.hidden, x.show_details] for x in items]
            for n, items in after.items.items()
        },
        "shared_items": {n: [_value(v) for v in s] for n, s in after.shared_items.items()},
        "row_lines": [[list(m), k] for m, k in after.row_lines],
        "column_lines": [[list(m), k] for m, k in after.column_lines],
        "values": [[*k, _value(v)] for k, v in sorted(after.values.items())],
        "groups": {
            n: {
                "items": list(g.items),
                "start": _value(g.range.start),
                "end": _value(g.range.end),
            }
            for n, g in (after.groups or {}).items()
        },
    }
    suite = AUTOGROUP[0] if mod is AUTOGROUP else mod.SUITE
    return {"suite": suite, "case": case, "platform": platform, "given": given, "excel": excel}


def main() -> None:
    commit = subprocess.run(
        ["git", "rev-parse", "--short=12", "HEAD"], capture_output=True, text=True, check=True
    ).stdout.strip()
    cases = [
        _case(mod, case, platform)
        for mod in MODULES
        for case in mod.CASES
        if case != "discrete"  # hand-made groups: not computed
        for platform in ("windows", "mac")
    ]
    cases.append(_case(AUTOGROUP, AUTOGROUP[1], "windows"))
    out = {"xlio": commit, "generator": "tools/pivot_lines_fixture.py", "cases": cases}
    Path(sys.argv[1]).write_text(json.dumps(out, indent=1, ensure_ascii=False) + "\n", "utf-8")
    print(f"{len(cases)} cases from xlio {commit}")


if __name__ == "__main__":
    main()
