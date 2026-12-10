"""How a pivot table takes empty text beside blank cells, as Excel builds and refreshes it.

Its Windows job (``capture/job.py write pivot_blank``) opens the workbook this writes, builds two
pivot tables on sheet ``Out`` through the job format's ``pivot_table`` operation and saves a copy
(``pivot_blank.built.xlsx``); then it changes source cells (``set_text``, ``clear``), refreshes
both pivots (``refresh_pivot``, a field of the job format's version after the one
``capture/job.py`` cites) and saves another (``pivot_blank.saved.xlsx``). ``rows`` reads, from
each copy, every cell of ``Out``, each cache field's shared items and each pivot field's items
in the pivot's order.

- ``Mixed`` (``Data!A1:B9``): keys ``x``, ``=""``, a blank cell, ``y``, an empty inline string,
  the text ``(blank)``, a space and ``x`` again, each with its own power of two in ``V``, so each
  sum tells which records an item took. Refreshed after ``A2`` becomes ``=""`` and ``A3`` ``w``.
- ``BlankFirst`` (``Data!D1:E5``): keys ``x``, a blank cell, ``=""``, ``y``: the blank seen before
  the empty text. Refreshed after ``D3`` becomes ``=""`` and ``D4`` is cleared.

Excel for Mac builds no pivot table through AppleScript (every form refused, capture
``pivot_values``), so the build is Excel for Windows'. Excel for Mac's capture (the ``mac``
action, ``capture/pivot_refresh.applescript``) opens the copy Excel for Windows built
(``tests/captures/windows/pivot_blank.built.xlsx``, stripped by ``capture/strip.py``), makes the
same edits, refreshes both pivots and saves a copy; its rows are the refreshed copy's.

    uv run python -m capture.job write pivot_blank JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read pivot_blank JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_blank_probe mac                    # drives Excel for Mac
"""

from __future__ import annotations

import datetime as dt
import io
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_probe import _sheet_part, _strings, _value

NAME = "pivot_blank"
HEADER = "# columns: copy, kind, where, type, value (Python repr)"
BUILT = f"{NAME}.built.xlsx"
EMPTY_INLINE = "\0empty"
"""A key written as an inline string holding no text (``<is><t/></is>``)."""
MIXED = ["x", '=""', None, "y", EMPTY_INLINE, "(blank)", " ", "x"]
BLANK_FIRST = ["x", None, '=""', "y"]
PIVOTS = [
    {"source": f"Data!A1:B{len(MIXED) + 1}", "destination": "Out!A1", "name": "Mixed",
     "rows": ["Key"], "values": [{"field": "V", "function": "sum"}]},
    {"source": f"Data!D1:E{len(BLANK_FIRST) + 1}", "destination": "Out!E1", "name": "BlankFirst",
     "rows": ["Key"], "values": [{"field": "V", "function": "sum"}]},
]  # fmt: skip
EDITS = [
    {"op": "set_text", "range": "Data!A2", "text": [['=""']]},
    {"op": "set_text", "range": "Data!A3", "text": [["w"]]},
    {"op": "set_text", "range": "Data!D3", "text": [['=""']]},
    {"op": "clear", "range": "Data!D4", "what": "contents"},
]


def build(path: Path) -> None:
    """The workbook: the two sources on ``Data`` and an empty ``Out`` for the pivots."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Key", "V", None, "Key", "V"])
    for r, key in enumerate(MIXED, 2):
        if key is not None and key != EMPTY_INLINE:
            data.cell(r, 1, key)
        data.cell(r, 2, float(2 ** (r - 2)))
    for r, key in enumerate(BLANK_FIRST, 2):
        if key is not None:
            data.cell(r, 4, key)
        data.cell(r, 5, float(2 ** (r - 2)))
    wb.create_sheet("Out")
    wb.calculation.fullCalcOnLoad = True
    buffer = io.BytesIO()
    wb.save(buffer)
    path.write_bytes(_with_empty_inline(buffer.getvalue()))


def _with_empty_inline(data: bytes) -> bytes:
    """The workbook with ``EMPTY_INLINE``'s cell written as an inline string holding no text."""
    row = MIXED.index(EMPTY_INLINE) + 2
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                text = body.decode("utf-8")
                cell = f'<c r="A{row}" t="inlineStr"><is><t></t></is></c>'
                text, n = re.subn(rf'(<row r="{row}"[^>]*>)', rf"\g<1>{cell}", text, count=1)
                assert n == 1
                body = text.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def job_steps() -> list[dict[str, object]]:
    """The job's steps: open, build each pivot, save a copy; edit, refresh each, save again."""
    return [
        {"op": "open"},
        *({"op": "pivot_table", **p} for p in PIVOTS),
        {"op": "save_as", "name": BUILT, "format": "xlsx"},
        *EDITS,
        *({"op": "refresh_pivot", "pivot": p["name"], "how": "table"} for p in PIVOTS),
        {"op": "save_as", "name": f"{NAME}.saved.xlsx", "format": "xlsx"},
    ]


_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def rows(copy: Path) -> list[str]:
    """The built copy's rows (``built``), then the refreshed copy's (``refreshed``)."""
    return [*_rows(copy.with_name(BUILT), "built"), *_rows(copy, "refreshed")]


def _rows(copy: Path, label: str) -> list[str]:
    """Every cell of ``Out``, each cache field's shared items and each pivot field's items."""
    out: list[str] = []
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Out")))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"{label}\tcell\t{c.get('r')}\t{kind}\t{value!r}")
        caches: dict[str, list[list[tuple[str, str | None]]]] = {}
        for name in sorted(_parts(z, "pivotCache/pivotCacheDefinition")):
            cache = ET.fromstring(z.read(name))
            fields = []
            for field in cache.iterfind(".//m:cacheField", _NS):
                shared = [
                    (item.tag.split("}")[1], item.get("v"))
                    for item in field.iterfind("m:sharedItems/*", _NS)
                ]
                for k, (tag, value) in enumerate(shared):
                    out.append(f"{label}\tshared\t{field.get('name')}[{k}]\t{tag}\t{value!r}")
                fields.append(shared)
            caches[name] = fields
        for name in sorted(_parts(z, "pivotTables/pivotTable")):
            table = ET.fromstring(z.read(name))
            fields = _cache_of(z, name, caches)
            for f, field in enumerate(table.iterfind(".//m:pivotFields/m:pivotField", _NS)):
                for item in field.iterfind("m:items/m:item", _NS):
                    x = item.get("x")
                    if x is None:
                        continue
                    tag, value = fields[f][int(x)]
                    missing = "missing" if item.get("m") == "1" else ""
                    where = f"{table.get('name')}.{f}"
                    flag = f" {missing}" if missing else ""
                    out.append(f"{label}\titem\t{where}\t{tag}\t{value!r}{flag}")
    return out


def _parts(z: zipfile.ZipFile, stem: str) -> list[str]:
    return [n for n in z.namelist() if re.fullmatch(rf"xl/{stem}\d+\.xml", n)]


def _cache_of(
    z: zipfile.ZipFile, table: str, caches: dict[str, list[list[tuple[str, str | None]]]]
) -> list[list[tuple[str, str | None]]]:
    """The cache fields of a pivot table's cache, through the table's relationship."""
    rels = table.replace("pivotTables/", "pivotTables/_rels/") + ".rels"
    root = ET.fromstring(z.read(rels))
    target = next(
        r.get("Target") or "" for r in root if "pivotCacheDefinition" in r.get("Type", "")
    )
    return caches["xl/" + target.replace("../", "")]


def _mac() -> None:
    """Excel for Mac's refresh of the copy Excel for Windows built: ``pivot_blank_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / "xlrecalc_pivot_blank.xlsx"
    copy = CONTAINER / "xlrecalc_pivot_blank_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    shutil.copyfile(CAPTURES / "windows" / BUILT, src)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh.applescript"  # EDITS, written out
    got = osascript(str(script), str(src), str(copy))
    if not got.startswith("ok"):
        raise SystemExit(f"Excel for Mac: {got}")
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_blank_probe.py (mac), capture/pivot_refresh.applescript",
        "# method: the copy Excel for Windows built (windows/pivot_blank.built.xlsx), the same",
        "#   edits as the Windows job makes them, each pivot refreshed, a copy saved:",
        f"#   {got}",
        HEADER,
    ]
    body = _rows(copy, "refreshed")
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_blank_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of the copy Excel for Windows built")
    parser.parse_args(argv)
    _mac()


if __name__ == "__main__":
    main()
