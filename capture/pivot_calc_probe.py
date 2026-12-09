"""Calculated fields: pivot tables refreshed with fields whose values a formula computes.

    uv run python -m capture.pivot_calc_probe bases JOB_ID OUT_DIR       # Windows: bases
    uv run python -m capture.pivot_calc_probe templates RESULT_DIR       # its copies, stripped
    uv run python -m capture.pivot_calc_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_calc_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_calc_probe mac                        # drives Excel for Mac

The source (``Data!A1:J13``, ``RECORDS``) holds 12 records of Region, Item, Price, Qty, Sales,
Unit Price (a name with a space), QtyT (a text and a blank among numbers), QtyE (an error), Zero
(0 in one region) and Flag (logicals), chosen so that a formula over a cell's sums differs from
the sum of the formula over its records in every cell. Excel for Windows builds five pivot
tables (``PT`` at ``Pivot!A3``, Sum of Qty) through the job format's ``pivot_table`` operation
(the ``bases`` job): ``r``, rows Region; ``ri``, rows Region and Item; ``rc``, rows Region and
columns Item; ``rz``, rows Region and columns Zero; ``rp``, rows Region and Item a page field.
Its copies, stripped (``capture/strip.py``), are the templates in
``tests/captures/pivot_calc_templates/``.

Each case of ``CASES`` writes calculated fields into a template in file form (``case_file``: a
cache field with a ``formula`` and ``databaseField="0"`` after the source's fields, its pivot
field, and data fields over it, Σ Values last on the columns), optionally changes the table
(subtotals by function, a hidden item, a page item), the cache or the source (a column added, a
header renamed), and Excel opens it, refreshes its pivot table (Windows: the job format's
``refresh_pivot``, a field of its version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_refresh_only.applescript``) and saves a copy. ``rows`` reads from it every cell of
``Pivot``, each cache field's formula, each pivot field's items, the data fields, and the row and
column items.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version

NAME = "pivot_calc"
TEMPLATES = CAPTURES / "pivot_calc_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
FIELDS = ("Region", "Item", "Price", "Qty", "Sales", "Unit Price", "QtyT", "QtyE", "Zero", "Flag")
E = "#N/A"
RECORDS: list[tuple[object, ...]] = [
    ("East", "A", 3, 4, 50, 2.5, 4, 4, 1, True),
    ("East", "A", 5, 12, 70, 1.5, "x", 12, 2, False),
    ("East", "B", 2, 7, 30, 4, 7, 7, 3, True),
    ("East", "B", 8, 1, 90, 3, 1, 1, 4, False),
    ("North", "A", 4, 15, 60, 2, 15, 15, 0, True),
    ("North", "A", 6, 3, 25, 5, None, 3, 0, True),
    ("North", "B", 1, 9, 40, 6, 9, 9, 0, False),
    ("North", "B", 7, 11, 80, 1, 11, 11, 0, False),
    ("West", "A", 9, 2, 35, 3.5, 2, E, 5, True),
    ("West", "A", 2, 14, 55, 2, 14, 14, 6, False),
    ("West", "B", 6, 6, 45, 7, 6, 6, 7, True),
    ("West", "B", 3, 8, 65, 4.5, 8, 8, 8, False),
]
"""A text ``#N/A`` is the error (openpyxl writes it so)."""
SOURCE = f"Data!A1:J{len(RECORDS) + 1}"
SUM_QTY = [{"field": "Qty", "function": "sum"}]
BASES: dict[str, dict[str, object]] = {
    "r": {"rows": ["Region"]},
    "ri": {"rows": ["Region", "Item"]},
    "rc": {"rows": ["Region"], "columns": ["Item"]},
    "rz": {"rows": ["Region"], "columns": ["Zero"]},
    "rp": {"rows": ["Region"], "filters": ["Item"]},
}
EXTRA = [3, 1, 4, 1, 5, 9, 2, 6, 5, 3, 5, 8]  # h_addcol's new column K, Extra

# A case: (base, [(calculated field, formula)], data fields or None (Sum of each calculated field),
# changes). A data field: (its name, field, the file's function or None for sum, attributes).
# Changes: ("subtotals", functions) on the first row field; ("hide", k) an item of the first row
# field; ("page", k) the page field's item; ("add_column",) Data!K, Extra, in the source;
# ("headers", [(old, new)]) source headers renamed, ("cache_names", [(old, new)]) cache fields too.
R_CALCS = [
    ("PQ", "Price*Qty"),
    ("SQ", "Sales/Qty"),
    ("UQ", "'Unit Price'*Qty"),
    ("K", "Qty*2+1"),
    ("PQ2", "PQ*2"),
    ("TT", "QtyT*2"),
    ("FL", "Flag*2"),
    ("RD", "ROUND(Sales/Qty,2)"),
    ("MX", "MAX(Price,Qty)"),
    ("CN", "COUNT(Qty)"),
    ("AV", "AVERAGE(Price,Qty)"),
    ("PW", "Price^2"),
    ("LC", "price * qty"),
    ("IFQ", "IF(Qty>30,Sales*0.9,Sales)"),
]
PQ = [("PQ", "Price*Qty")]
NAMES = [("Unit Price", "Qty (kg)"), ("Zero", "Z-1"), ("Flag", "Bob's")]
CASES: dict[
    str,
    tuple[
        str,
        list[tuple[str, str]],
        list[tuple[str, str, str | None, str]] | None,
        list[tuple[Any, ...]],
    ],
] = {
    "w_r": ("r", R_CALCS, None, []),
    "w_err": ("r", [("EE", "QtyE*2"), ("DZ", "Sales/Zero"), ("ZZ", "1/0")], None, []),
    "w_txt": ("r", [("TX", 'Price&"x"'), ("BL", "Price>Qty")], None, []),
    "w_rg": ("r", [("RG", "Region*2"), ("RG2", "Region")], None, []),
    "w_ri": (
        "ri",
        [("PQ", "Price*Qty"), ("IFI", "IF(Qty>10,Sales*0.9,Sales)"), ("K", "Qty*2+1")],
        None,
        [],
    ),
    "w_ri_fn": ("ri", PQ, None, [("subtotals", ["avg", "count"])]),
    "w_rc": ("rc", PQ, None, []),
    "w_show": (
        "r",
        PQ,
        [
            ("Sum of PQ", "PQ", None, ""),
            ("Pct of PQ", "PQ", None, 'showDataAs="percentOfTotal"'),
            ("Run of PQ", "PQ", None, 'showDataAs="runTotal"'),
            ("PctE of PQ", "PQ", None, 'showDataAs="percent"'),
        ],
        [],
    ),
    "h_rz": ("rz", [("K", "Qty*2+1"), ("SQ", "Sales/Qty"), ("C5", "5")], None, []),
    "h_page": ("rp", [*PQ, ("K", "Qty*2+1")], None, [("page", 1)]),
    "h_hide": ("r", [*PQ, ("K", "Qty*2+1")], None, [("hide", 1)]),
    "h_fn2": (
        "r",
        [
            ("QP", "Qty>Price"),
            ("GE", "Qty>=24"),
            ("NE", "Qty<>24"),
            ("IE", "IFERROR(Sales/Zero,-1)"),
            ("SR", "SQRT(Qty)"),
            ("MD", "MOD(Qty,7)"),
            ("IT", "INT(Sales/Qty)"),
            ("AN", "AND(Qty>20,Price>17)"),
            ("NG", "-Qty+Price"),
        ],
        None,
        [],
    ),
    "h_chain": (
        "r",
        [("C1", "C3*2"), ("C2", "Price*Qty"), ("C3", "C2+Sales"), ("C4", "C3/Qty")],
        None,
        [],
    ),
    "h_rc": (
        "rc",
        PQ,
        [
            ("Count of PQ", "PQ", "count", ""),
            ("Average of PQ", "PQ", "average", ""),
            ("Row of PQ", "PQ", None, 'showDataAs="percentOfRow"'),
        ],
        [],
    ),
    "h_sum_sub": ("ri", PQ, None, [("subtotals", ["sum"])]),
    "h_max_sub": ("ri", PQ, None, [("subtotals", ["max"])]),
    "h_addcol": ("r", PQ, None, [("add_column",)]),
    "h_rename": ("r", PQ, None, [("headers", [("Price", "Cost")])]),
    "x_err2": ("r", [("E1", "Sales/(Zero*0)+QtyE"), ("E2", "QtyE+Sales/(Zero*0)")], None, []),
    "x_if": ("r", [("I1", "IF(Zero=0,0,Sales/Zero)"), ("I2", "IF(Zero=0,Sales/Zero,0)")], None, []),
    "x_rz2": (
        "rz",
        [("PQ", "Price*Qty"), ("QE", "QtyE*1")],
        [("Count of PQ", "PQ", "count", ""), ("Sum of QE", "QE", None, "")],
        [],
    ),
    "x_names": (
        "r",
        [("N1", "'Qty (kg)'*2"), ("N2", "'Z-1'*2"), ("N3", "'Bob''s'+1")],
        None,
        [("headers", NAMES), ("cache_names", NAMES)],
    ),
    "x_unq": ("r", [("U1", "Unit Price*2")], None, []),
    "c_fn": (
        "r",
        PQ,
        [
            ("Count of PQ", "PQ", "count", ""),
            ("Average of PQ", "PQ", "average", ""),
            ("Max of PQ", "PQ", "max", ""),
            ("Sum of PQ", "PQ", None, ""),
        ],
        [],
    ),
}


def data_fields(case: str) -> list[tuple[str, str, str | None, str]]:
    """A case's data fields over its calculated fields (Sum of each, unless it names them)."""
    _, calcs, data, _ = CASES[case]
    return data if data is not None else [(f"Sum of {n}", n, None, "") for n, _ in calcs]


def source(case: str) -> dict[str, list[object]]:
    """The source a case's refresh reads, by header: ``RECORDS`` with its changes."""
    _, _, _, changes = CASES[case]
    names = list(FIELDS)
    columns = [list(c) for c in zip(*RECORDS, strict=True)]
    for change in changes:
        if change[0] == "headers":
            for old, new in change[1]:
                names[names.index(old)] = new
        elif change[0] == "add_column":
            names.append("Extra")
            columns.append(list(EXTRA))
    return dict(zip(names, columns, strict=True))


def build(path: Path) -> None:
    """The source workbook: ``RECORDS`` on ``Data`` and an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for record in RECORDS:
        data.append(list(record))
    wb.create_sheet("Pivot")
    wb.save(path)


def bases_job(job_id: str, out: Path) -> Path:
    """Excel for Windows builds each base's pivot table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for base, spec in BASES.items():
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name])
            pivot = {"source": SOURCE, "destination": "Pivot!A3", "name": "PT", "values": SUM_QTY}
            steps = [
                {"op": "open"},
                {"op": "pivot_table", **pivot, **spec},
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: the bases built", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, as the templates."""
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for base in BASES:
        strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
        print(TEMPLATES / f"{base}.xlsx")


# The cases ----------------------------------------------------------------------------------

_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_TABLE = "xl/pivotTables/pivotTable1.xml"


def _append(xml: str, tag: str, items: Sequence[str]) -> str:
    """``items`` appended to ``<tag count="n">``, its count fixed."""
    m = re.search(rf'<{tag} count="(\d+)">(.*?)</{tag}>', xml, flags=re.S)
    assert m is not None, tag
    n = int(m[1]) + len(items)
    body = f'<{tag} count="{n}">{m[2]}{"".join(items)}</{tag}>'
    return xml[: m.start()] + body + xml[m.end() :]


def _attr(text: str) -> str:
    return escape(text, {'"': "&quot;"})


def _cache(xml: str, case: str) -> str:
    _, calcs, _, changes = CASES[case]
    xml = _append(
        xml,
        "cacheFields",
        [
            f'<cacheField name="{_attr(n)}" numFmtId="0" formula="{_attr(f)}" databaseField="0"/>'
            for n, f in calcs
        ],
    )
    for change in changes:
        if change[0] == "cache_names":
            for old, new in change[1]:
                xml, k = re.subn(
                    rf'<cacheField name="{re.escape(_attr(old))}"',
                    f'<cacheField name="{_attr(new)}"',
                    xml,
                )
                assert k == 1, old
        elif change[0] == "add_column":
            xml, k = re.subn(r'<worksheetSource ref="A1:J13"', '<worksheetSource ref="A1:K13"', xml)
            assert k == 1
    return xml


def _table(xml: str, case: str, names: list[str]) -> str:
    _, calcs, _, changes = CASES[case]
    data = data_fields(case)
    first = len(names) - len(calcs)
    used = {names.index(field) for _, field, _, _ in data}
    xml = _append(
        xml,
        "pivotFields",
        [
            f"<pivotField{' dataField=' + chr(34) + '1' + chr(34) if first + i in used else ''}"
            ' dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/>'
            for i in range(len(calcs))
        ],
    )
    fields = []
    for name, field, function, extra in data:
        s = f' subtotal="{function}"' if function else ""
        e = f" {extra}" if extra else ""
        fields.append(
            f'<dataField name="{_attr(name)}" fld="{names.index(field)}"{s}'
            f' baseField="0" baseItem="0"{e}/>'
        )
    xml = _append(xml, "dataFields", fields)
    if len(re.findall(r"<dataField\b", xml)) > 1:  # Σ Values last on the columns
        if "<colFields" in xml:
            xml = _append(xml, "colFields", ['<field x="-2"/>'])
        else:
            xml = xml.replace(
                "</rowItems>", '</rowItems><colFields count="1"><field x="-2"/></colFields>', 1
            )
    row_field = re.compile(r'<pivotField axis="axisRow" showAll="0"><items count="4">(.*?)</items>')
    for change in changes:
        if change[0] == "subtotals":
            m = row_field.search(xml)
            assert m is not None
            kinds = change[1]
            items = m[1].replace('<item t="default"/>', "")
            items += "".join(f'<item t="{k}"/>' for k in kinds)
            flags = "".join(f' {k}Subtotal="1"' for k in kinds)
            n = len(re.findall(r"<item\b", items))
            xml = (
                xml[: m.start()]
                + f'<pivotField axis="axisRow" showAll="0" defaultSubtotal="0"{flags}>'
                + f'<items count="{n}">{items}</items>'
                + xml[m.end() :]
            )
        elif change[0] == "hide":
            m = row_field.search(xml)
            assert m is not None
            k = change[1]
            items = m[1].replace(f'<item x="{k}"/>', f'<item x="{k}" h="1"/>', 1)
            xml = xml[: m.start()] + m[0].replace(m[1], items) + xml[m.end() :]
        elif change[0] == "page":
            xml, n = re.subn(
                r'<pageField fld="(\d+)" hier="-1"/>',
                rf'<pageField fld="\1" item="{change[1]}" hier="-1"/>',
                xml,
            )
            assert n == 1
    return xml


def _sheet(xml: str, case: str) -> str:
    """Data with h_addcol's column K: header Extra, then numbers."""
    xml = xml.replace('<dimension ref="A1:J13"/>', '<dimension ref="A1:K13"/>')
    xml = xml.replace('spans="1:10"', 'spans="1:11"')
    for r in range(1, 14):
        cell = (
            '<c r="K1" t="inlineStr"><is><t>Extra</t></is></c>'
            if r == 1
            else f'<c r="K{r}"><v>{EXTRA[r - 2]}</v></c>'
        )
        xml, k = re.subn(
            rf'(<row r="{r}"[^>]*>.*?)(</row>)',
            lambda m, cell=cell: m[1] + cell + m[2],
            xml,
            count=1,
            flags=re.S,
        )
        assert k == 1
    return xml


def _strings(xml: str, pairs: Sequence[tuple[str, str]]) -> str:
    for old, new in pairs:
        xml, k = re.subn(rf"<t>{re.escape(escape(old))}</t>", f"<t>{escape(new)}</t>", xml)
        assert k == 1, old
    return xml


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its calculated fields written and its changes."""
    base, _, _, changes = CASES[case]
    with zipfile.ZipFile(TEMPLATES / f"{base}.xlsx") as src:
        cache = _cache(src.read(_CACHE).decode("utf-8"), case)
        names = [
            re.sub("&apos;", "'", re.sub("&amp;", "&", n))
            for n in re.findall(r'<cacheField name="([^"]*)"', cache)
        ]
        table = _table(src.read(_TABLE).decode("utf-8"), case, names)
        headers = [p for c in changes if c[0] == "headers" for p in c[1]]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename == _CACHE:
                    body = cache.encode("utf-8")
                elif info.filename == _TABLE:
                    body = table.encode("utf-8")
                elif info.filename == "xl/worksheets/sheet1.xml" and ("add_column",) in changes:
                    body = _sheet(body.decode("utf-8"), case).encode("utf-8")
                elif info.filename == "xl/sharedStrings.xml" and headers:
                    body = _strings(body.decode("utf-8"), headers).encode("utf-8")
                out.writestr(info, body)


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_options``' rows of a copy (cells, fields, data fields, lines), each calculated
    field's formula as Excel stores it."""
    from capture.pivot_options_probe import rows as option_rows

    out = option_rows(case, copy)
    with zipfile.ZipFile(copy) as z:
        cache = ET.fromstring(z.read(_CACHE))
    for field in cache.iterfind(".//m:cacheField", _NS):
        formula = field.get("formula")
        if formula is not None:
            out.append(f"{case}\tformula\t{field.get('name')}\t\t{formula!r}")
    return out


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


def _all_rows(path: Callable[[str], Path]) -> list[str]:
    return [r for case in CASES for r in rows(case, path(case))]


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_calc.tsv`` and its manifest."""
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
        "# generator: capture/pivot_calc_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = _all_rows(lambda case: result / "artifacts" / f"{case}.saved.xlsx")
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_calc_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_pc_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pc_{case}_saved.xlsx"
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
        "# generator: capture/pivot_calc_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_calc_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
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
        print(bases_job(args.job, args.out))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
