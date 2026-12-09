"""Slicers and timelines: pivot tables refreshed under a slicer's selection or a timeline's dates.

    uv run python -m capture.pivot_slicer_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_slicer_probe templates RESULT_DIR      # its copies, stripped
    uv run python -m capture.pivot_slicer_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_slicer_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_slicer_probe mac                       # drives Excel for Mac

The source (``Data!A1:E11``, ``RECORDS``) holds 10 records of Region (first seen West, East,
North, South), Product (texts in mixed case and a blank), Code (numbers), Date and Amount (each
record's a number of its own). Excel for Windows builds three pivot tables (``PT`` at
``Pivot!A3``, Sum of Amount by Region) through the job format's ``pivot_table`` operation and adds
slicers with its ``slicer`` operation (the ``bases`` job): ``one``, slicers on Region, Product,
Code and Date; ``page``, Product a page field and a slicer on it; ``t``, a slicer on Region;
``tt``, the same over ``RECORDS_T``, two of its dates with a time of day. Its
copies, stripped (``capture/strip.py``), are the templates in
``tests/captures/pivot_slicer_templates/``.

Each case of ``CASES`` changes a template in file form: a slicer cache's selection (its items'
``s``), a slicer's sort order, a timeline on Date (its cache with a selection or none, its view, the
drawing's anchor, the defined name and the pivot table's ``dateBetween`` filter), and records of
``Data`` rewritten (``EDITS``), which the cache does not hold yet. Excel opens each, refreshes its
pivot table (Windows: the job format's ``refresh_pivot``, a field of its version after the one
``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript``) and saves a copy, from
which ``rows`` reads every cell of ``Pivot``, each pivot field's items and flags, the data fields
and the row and column items.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any
from xml.sax.saxutils import unescape

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version

NAME = "pivot_slicer"
TEMPLATES = CAPTURES / "pivot_slicer_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
FIELDS = ("Region", "Product", "Code", "Date", "Amount")
D = dt.datetime
RECORDS: list[tuple[object, ...]] = [
    ("West", "pear", 10, D(2024, 3, 5), 11),
    ("East", "Apple", 3, D(2024, 1, 20), 12),
    ("North", "banana", 2, D(2024, 7, 1), 13),
    ("West", "Apple", 25, D(2025, 2, 14), 14),
    ("South", None, 3, D(2024, 11, 30), 15),
    ("East", "cherry", 10, D(2025, 6, 9), 16),
    ("North", "pear", 2, D(2024, 3, 5), 17),
    ("West", "banana", 3, D(2025, 9, 22), 18),
    ("South", "cherry", 10, D(2024, 1, 20), 19),
    ("East", "pear", 2, D(2025, 12, 31), 20),
]
_TIMES = {D(2024, 11, 30): D(2024, 11, 30, 18, 30), D(2025, 6, 9): D(2025, 6, 9, 7, 15)}
RECORDS_T = [(*r[:3], _TIMES.get(r[3], r[3]), r[4]) for r in RECORDS]  # type: ignore[call-overload]
"""``RECORDS`` with two dates given a time of day."""
SOURCES = {"tt": RECORDS_T}  # a base's records: RECORDS unless named here
SOURCE = f"Data!A1:E{len(RECORDS) + 1}"
SUM = [{"field": "Amount", "function": "sum"}]
# base: (pivot fields, slicer fields)
BASES: dict[str, tuple[dict[str, object], list[str]]] = {
    "one": ({"rows": ["Region"]}, ["Region", "Product", "Code", "Date"]),
    "page": ({"rows": ["Region"], "filters": ["Product"]}, ["Product"]),
    "t": ({"rows": ["Region"]}, ["Region"]),
    "tt": ({"rows": ["Region"]}, ["Region"]),
}
EDITS = {  # records rewritten before the refresh: (column, value) by record
    "north": {k: ("A", "Alpha") for k, r in enumerate(RECORDS) if r[0] == "North"},
    "banana": {k: ("B", "kiwi") for k, r in enumerate(RECORDS) if r[1] == "banana"},
}
# A case: (base, changes). ("select", field, values): the field's slicer selects those values
# (the others unselected); ("slicer", field, attribute, value): an attribute of its cache's
# ``tabular``; ("timeline", start, end or None): a timeline on Date selecting those days (None:
# no selection), its filter in the table; ("records", edit): EDITS[edit] written into Data.
CASES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "s_axis": ("one", [("select", "Region", ["East", "West"])]),
    "s_nonaxis": ("one", [("select", "Product", ["cherry"])]),
    "s_two": (
        "one",
        [("select", "Region", ["East", "South"]), ("select", "Product", ["pear", "cherry"])],
    ),
    "s_code": ("one", [("select", "Code", [2.0, 10.0])]),
    "s_date": ("one", [("select", "Date", [D(2024, 3, 5), D(2025, 6, 9)])]),
    "s_blank": ("one", [("select", "Product", [None, "Apple"])]),
    "s_new": ("one", [("select", "Region", ["East", "West"]), ("records", "north")]),
    "s_gone": ("one", [("select", "Region", ["North", "East"]), ("records", "north")]),
    "s_nonaxis_refresh": ("one", [("select", "Product", ["Apple", "pear"]), ("records", "banana")]),
    "s_all_refresh": ("one", [("records", "banana")]),
    "s_desc": (
        "one",
        [("select", "Product", ["cherry"]), ("slicer", "Region", "sortOrder", "descending")],
    ),
    "p_two": ("page", [("select", "Product", ["Apple", "pear"])]),
    "t_years": ("t", [("timeline", "2024-01-01", "2024-12-31")]),
    "t_days": ("t", [("timeline", "2024-03-05", "2024-07-01")]),
    "t_misaligned": ("t", [("timeline", "2024-03-10", "2024-11-15")]),
    "t_quarters": ("t", [("timeline", "2025-01-01", "2025-06-30")]),
    "t_none": ("t", [("timeline", "2026-01-01", "2026-03-31")]),
    "t_unknown": ("t", [("timeline", None, None)]),
    "t_slicer": (
        "t",
        [("timeline", "2024-03-01", "2025-06-30"), ("select", "Region", ["East", "West"])],
    ),
    "tt_end": ("tt", [("timeline", "2024-03-01", "2024-11-30")]),  # 2024-11-30 18:30, last day
    "tt_start": ("tt", [("timeline", "2025-06-09", "2025-12-31")]),  # 2025-06-09 07:15, first day
}


def build(path: Path, base: str = "one") -> None:
    """The source workbook: the base's records on ``Data`` (dates shown so), an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for record in SOURCES.get(base, RECORDS):
        data.append(list(record))
    for r in range(2, len(RECORDS) + 2):
        data.cell(r, 4).number_format = "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's pivot table (``only`` those named), adds its slicers
    and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for base, (spec, slicers) in BASES.items():
            if only and base not in only:
                continue
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], base)
            pivot = {"source": SOURCE, "destination": "Pivot!A3", "name": "PT", "values": SUM}
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "pivot_table", **pivot, **spec},
            ]
            for field in slicers:
                steps.append(
                    {
                        "op": "slicer",
                        "id": f"slicer_{field.lower()}",
                        "pivot": "PT",
                        "field": field,
                        "sheet": "Pivot",
                    }
                )
            steps += [
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: the bases built, slicers added", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, as the templates."""
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for base in BASES:
        if not (result / "artifacts" / f"{base}.built.xlsx").exists():
            continue  # a job of some bases only
        strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
        print(TEMPLATES / f"{base}.xlsx")


# The cases ----------------------------------------------------------------------------------

_NS14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_NS15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_TABLE = "xl/pivotTables/pivotTable1.xml"


class _Book:
    """A workbook's parts, changed by string edits each asserted to apply."""

    def __init__(self, path: Path) -> None:
        with zipfile.ZipFile(path) as z:
            self.order = z.namelist()
            self.parts = {n: z.read(n) for n in self.order}

    def get(self, n: str) -> str:
        return self.parts[n].decode("utf-8")

    def put(self, n: str, text: str) -> None:
        if n not in self.parts:
            self.order.append(n)
        self.parts[n] = text.encode("utf-8")

    def sub(self, n: str, pattern: str, repl: Any, count: int = 1) -> None:
        text, k = re.subn(pattern, repl, self.get(n), count=count, flags=re.S)
        assert k >= 1, (n, pattern)
        self.put(n, text)

    def save(self, path: Path) -> None:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n in self.order:
                z.writestr(n, self.parts[n])

    def slicer_cache(self, field: str) -> str:
        for n in self.order:
            if n.startswith("xl/slicerCaches/") and f'sourceName="{field}"' in self.get(n):
                return n
        raise KeyError(field)


def shared_values(cache_xml: str, field: str) -> list[object]:
    """A cache field's shared items as values (``d:`` dates as ``datetime``)."""
    m = re.search(
        rf'<cacheField name="{re.escape(field)}"[^>]*>(.*?)</cacheField>', cache_xml, re.S
    )
    assert m is not None, field
    out: list[object] = []
    for tag, attrs in re.findall(r"<(s|n|d|m|b|e)\b([^>]*?)/>", m[1]):
        v = re.search(r'\bv="([^"]*)"', attrs)
        text = unescape(v[1], {"&quot;": '"', "&apos;": "'"}) if v else ""
        out.append(
            None
            if tag == "m"
            else float(text)
            if tag == "n"
            else D.fromisoformat(text)
            if tag == "d"
            else text
        )
    return out


def _select(book: _Book, field: str, values: Sequence[object]) -> None:
    shared = shared_values(book.get(_CACHE), field)
    chosen = {shared.index(v) for v in values}

    def item(m: re.Match[str]) -> str:
        x = int(m[1])
        rest = re.sub(r'\s+s="1"', "", m[2])
        return f'<i x="{x}"' + (' s="1"' if x in chosen else "") + rest + "/>"

    book.sub(book.slicer_cache(field), r'<i x="(\d+)"([^/]*)/>', item, count=0)


def _pivot_cache_id(book: _Book) -> str:
    m = re.search(r'pivotCacheId="(\d+)"', book.get(_CACHE))
    assert m is not None
    return m[1]


def _timeline(book: _Book, start: str | None, end: str | None) -> None:
    """A timeline on Date (cache, view, anchor, defined name, rels, exts) and the table's filter."""
    pcid, name, view = _pivot_cache_id(book), "NativeTimeline_Date", "Date"
    dates = [r[3] for r in RECORDS if isinstance(r[3], dt.datetime)]
    last = max(dates) + dt.timedelta(days=1)  # the cache's maxDate: a whole last day's next
    bounds = (f"{min(dates).year}-01-01", f"{last.year + 1}-01-01")
    kind = "dateBetween" if start else "unknown"
    chosen = f'<selection startDate="{start}T00:00:00" endDate="{end}T00:00:00"/>' if start else ""
    book.put(
        "xl/timelineCaches/timelineCache1.xml",
        (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<timelineCacheDefinition'
            f' xmlns="{_NS15}" xmlns:x15="{_NS15}" name="{name}" sourceName="Date"><pivotTables>'
            f'<pivotTable tabId="2" name="PT"/></pivotTables><state minimalRefreshVersion="6"'
            f' lastRefreshVersion="6" pivotCacheId="{pcid}" filterType="{kind}">{chosen}<bounds'
            f' startDate="{bounds[0]}T00:00:00" endDate="{bounds[1]}T00:00:00"/></state>'
            "</timelineCacheDefinition>"
        ),
    )
    book.put(
        "xl/timelines/timeline1.xml",
        (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<timelines xmlns="{_NS15}"'
            ' xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><timeline'
            f' name="{view}" cache="{name}" caption="Date" level="2" selectionLevel="2"'
            f' scrollPosition="{start or bounds[0]}T00:00:00"/></timelines>'
        ),
    )
    book.sub(
        "[Content_Types].xml",
        "</Types>",
        (
            '<Override PartName="/xl/timelineCaches/timelineCache1.xml" ContentType="application/'
            'vnd.ms-excel.timelineCache+xml"/><Override PartName="/xl/timelines/timeline1.xml"'
            ' ContentType="application/vnd.ms-excel.timeline+xml"/></Types>'
        ),
    )
    book.sub(
        "xl/_rels/workbook.xml.rels",
        "</Relationships>",
        (
            '<Relationship Id="rId90" Type="http://schemas.microsoft.com/office/2011/relationships/'
            'timelineCache" Target="timelineCaches/timelineCache1.xml"/></Relationships>'
        ),
    )
    book.sub(
        "xl/workbook.xml",
        r"</extLst>",
        (
            f'<ext uri="{{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}}" xmlns:x15="{_NS15}">'
            '<x15:timelineCacheRefs><x15:timelineCacheRef r:id="rId90"/></x15:timelineCacheRefs>'
            "</ext></extLst>"
        ),
    )
    book.sub(
        "xl/workbook.xml", r"(<definedNames>)", rf'\1<definedName name="{name}">#N/A</definedName>'
    )
    rels = "xl/worksheets/_rels/sheet2.xml.rels"
    book.sub(
        rels,
        "</Relationships>",
        (
            '<Relationship Id="rId90" Type="http://schemas.microsoft.com/office/2011/relationships/'
            'timeline" Target="../timelines/timeline1.xml"/></Relationships>'
        ),
    )
    book.sub(
        "xl/worksheets/sheet2.xml",
        r"</extLst>",
        (
            f'<ext uri="{{7E03D99C-DC04-49d9-9315-930204A7B6E9}}" xmlns:x15="{_NS15}">'
            '<x15:timelineRefs><x15:timelineRef r:id="rId90"/></x15:timelineRefs></ext></extLst>'
        ),
    )
    anchor = (
        '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0'
        "</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to>"
        "<xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>23</xdr:row><xdr:rowOff>0"
        '</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/'
        'markup-compatibility/2006"><mc:Choice xmlns:tsle="http://schemas.microsoft.com/office/'
        'drawing/2012/timeslicer" Requires="tsle"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        f'<xdr:cNvPr id="90" name="{view}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
        '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
        '<a:graphicData uri="http://schemas.microsoft.com/office/drawing/2012/timeslicer">'
        f'<tsle:timeslicer name="{view}"/></a:graphicData></a:graphic></xdr:graphicFrame>'
        '</mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0"'
        ' name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr>'
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1300000"/></a:xfrm><a:prstGeom'
        ' prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback>'
        "</mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>"
    )
    book.sub("xl/drawings/drawing1.xml", r"</xdr:wsDr>", anchor + "</xdr:wsDr>")
    if start and end:

        def serial(day: str) -> int:
            return (dt.date.fromisoformat(day) - dt.date(1899, 12, 30)).days

        fld = FIELDS.index("Date")
        rule = (
            f'<filters count="1"><filter fld="{fld}" type="dateBetween" evalOrder="-1" id="1"'
            ' name="Date"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1">'
            f'<customFilter operator="greaterThanOrEqual" val="{serial(start)}"/><customFilter'
            f' operator="lessThanOrEqual" val="{serial(end)}"/></customFilters></filterColumn>'
            '</autoFilter><extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"'
            f' xmlns:x15="{_NS15}"><x15:pivotFilter useWholeDay="1"/></ext></extLst></filter>'
            "</filters>"
        )
        book.sub(_TABLE, r"(</pivotTableStyleInfo>|<pivotTableStyleInfo [^>]*/>)", r"\1" + rule)


def _records(book: _Book, edit: str) -> None:
    """``EDITS[edit]`` written into Data's cells: text as inline strings, keeping each style."""
    for k, (column, value) in EDITS[edit].items():
        ref = f"{column}{k + 2}"

        def cell(m: re.Match[str], ref: str = ref, value: object = value) -> str:
            attrs = re.sub(r'\s+t="[^"]*"', "", m[1])
            return f'<c r="{ref}"{attrs} t="inlineStr"><is><t>{value}</t></is></c>'

        book.sub("xl/worksheets/sheet1.xml", rf'<c r="{ref}"([^>]*?)(?:/>|>.*?</c>)', cell)


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its changes."""
    base, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    for change in changes:
        if change[0] == "select":
            _select(book, change[1], change[2])
        elif change[0] == "slicer":
            book.sub(
                book.slicer_cache(change[1]), r"<tabular ", f'<tabular {change[2]}="{change[3]}" '
            )
        elif change[0] == "timeline":
            _timeline(book, change[1], change[2])
        elif change[0] == "records":
            _records(book, change[1])
        else:
            raise ValueError(change[0])
    book.save(path)


def records(case: str) -> list[tuple[object, ...]]:
    """The records a case's refresh reads."""
    out = [list(r) for r in SOURCES.get(CASES[case][0], RECORDS)]
    for change in CASES[case][1]:
        if change[0] == "records":
            for k, (column, value) in EDITS[change[1]].items():
                out[k]["ABCDE".index(column)] = value
    return [tuple(r) for r in out]


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_options``' rows of a copy: cells, fields and flags, data fields, lines."""
    from capture.pivot_options_probe import rows as option_rows

    return option_rows(case, copy)


# Excel for Windows --------------------------------------------------------------------------


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook (``only`` those named) opened, refreshed, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case in CASES:
            if only and case not in only:
                continue
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            case_file(case, files[name])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicer.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_slicer_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = [r for case in CASES for r in rows(case, result / "artifacts" / f"{case}.saved.xlsx")]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_slicer_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_ps_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_ps_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_slicer_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_slicer_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
    templating = _cli.action(actions, "templates", "the bases job's copies as the templates")
    templating.add_argument("result", type=Path, metavar="RESULT")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    jobbing.add_argument("only", nargs="*", metavar="CASE")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "bases":
        print(bases_job(args.job, args.out, args.only))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
