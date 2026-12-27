"""Which group each value falls in: grouped pivot tables refreshed over chosen values.

    uv run python -m capture.pivot_groups_probe job JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_groups_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_groups_probe mac                     # drives Excel for Mac

Each template in ``tests/captures/pivot_group_templates/`` is a workbook Excel for Mac saved with a
pivot table (``PT`` on sheet ``Pivot``, Sum of Amount by one grouped field) over ``Data!A1:D25``
(Date, Short, Num, Amount): dates by days, by 7 days (automatic and fixed bounds), by months,
quarters and years, months and years with fixed bounds, numbers by 10 (automatic bounds) and by 25
from 0 to 60. ``build`` writes into each template's ``Data`` the same 24 records (``RECORDS``):
dates on the periods' edges, with times, the leap day and the fixed bounds' days; numbers on the
groups' edges, below the start and above a fixed end; each record's Amount a power of two of its
own, so a group's sum names the records it holds and its count. Excel opens each workbook, refreshes
its pivot table (Windows: the job format's ``refresh_pivot``, a field of its version
``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript``) and saves a copy, from
which ``rows`` reads every cell of ``Pivot`` and each grouped cache field's ``rangePr`` and
``groupItems``.
"""

from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_probe import _sheet_part, _strings, _value

NAME = "pivot_groups"
TEMPLATES = CAPTURES / "pivot_group_templates"
CASES = ("g_d", "g_d7", "h_d7_fix", "g_m", "g_q", "g_y", "g_my_range", "n10", "n_range")
HEADER = "# columns: case, kind, where, type or attributes, value (Python repr)"
D = dt.datetime
DATES = [
    D(2023, 1, 1), D(2023, 1, 7, 23, 59, 59), D(2023, 1, 8), D(2023, 2, 28),
    D(2023, 3, 31, 23, 59, 59), D(2023, 4, 1), D(2023, 11, 20), D(2023, 12, 31, 12),
    D(2024, 1, 1), D(2024, 2, 29), D(2024, 3, 1), D(2024, 6, 30, 23), D(2024, 7, 1),
    D(2024, 9, 30), D(2024, 9, 30, 0, 0, 1), D(2024, 10, 1), D(2024, 11, 20),
    D(2024, 12, 31, 23, 59, 59), D(2025, 1, 1), D(2025, 1, 7), D(2025, 1, 8), D(2025, 1, 14, 6),
    D(2025, 2, 14), D(2025, 2, 14, 9, 30),
]  # fmt: skip
NUMS = [
    -1.0, 0.0, 24.999, 25.0, 49.5, 50.0, 60.0, 60.5, 75.0, 100.0, 9.0, 19.0, 29.0001, 39.0,
    10.0, 20.0, 30.0, 40.0, 74.99, 50.0001, 0.5, 33.0, 61.0, 99.9999,
]  # fmt: skip
RECORDS = [(d, d, n, float(2**k)) for k, (d, n) in enumerate(zip(DATES, NUMS, strict=True))]
"""Date, Short, Num, Amount: 24 records, as ``Data!A2:D25``."""


def _serial(d: dt.datetime) -> str:
    return repr((d - dt.datetime(1899, 12, 30)) / dt.timedelta(days=1))


def build(case: str, path: Path, templates: Path = TEMPLATES) -> None:
    """The template of ``case`` with ``RECORDS`` written into ``Data!A2:D25``."""
    with zipfile.ZipFile(templates / f"{case}.xlsx") as src:
        part = _sheet_part(src, "Data")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename == part:
                    body = _data(body.decode("utf-8")).encode("utf-8")
                out.writestr(info, body)


def _data(xml: str) -> str:
    """The sheet with rows 2 to 25 rewritten, each cell keeping its column's style."""
    styles = {}
    for col in "ABCD":
        m = re.search(rf'<c r="{col}2"([^>]*?)/?>', xml)
        s = re.search(r'\bs="(\d+)"', m.group(1)) if m else None
        styles[col] = f' s="{s.group(1)}"' if s else ""
    rows = []
    for r, (date, short, num, amount) in enumerate(RECORDS, 2):
        texts = (_serial(date), _serial(short), repr(num), repr(amount))
        cells = list(zip("ABCD", texts, strict=True))
        body = "".join(f'<c r="{c}{r}"{styles[c]}><v>{v}</v></c>' for c, v in cells)
        rows.append(f'<row r="{r}">{body}</row>')
    head = re.search(r'<row r="1"[^>]*>.*?</row>', xml, re.S)
    assert head is not None
    data = f"<sheetData>{head.group(0)}{''.join(rows)}</sheetData>"
    return re.sub(r"<sheetData>.*?</sheetData>", lambda _: data, xml, count=1, flags=re.S)


_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def rows(case: str, copy: Path) -> list[str]:
    """Every cell of ``Pivot``, the row fields, and each grouped field's rangePr and items."""
    out: list[str] = []
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Pivot")))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"{case}\tcell\t{c.get('r')}\t{kind}\t{value!r}")
        cache_part = next(
            n
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        )
        cache = ET.fromstring(z.read(cache_part))
        names = [f.get("name") for f in cache.iterfind(".//m:cacheField", _NS)]
        table_part = next(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        table = ET.fromstring(z.read(table_part))
        for f in table.iterfind("m:rowFields/m:field", _NS):
            out.append(f"{case}\trow_field\t{names[int(f.get('x') or 0)]}\t\t")
        for field in cache.iterfind(".//m:cacheField", _NS):
            group = field.find("m:fieldGroup", _NS)
            pr = None if group is None else group.find("m:rangePr", _NS)
            if pr is None or group is None:
                continue
            attrs = json.dumps(dict(sorted(pr.attrib.items())), separators=(",", ":"))
            items = [x.get("v") for x in group.iterfind("m:groupItems/*", _NS)]
            base = names[int(group.get("base") or 0)]
            out.append(f"{case}\tgroup\t{field.get('name')}\t{attrs}\t{(base, items)!r}")
    return out


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """Each case's workbook opened, its pivot table refreshed, a copy saved."""
    import tempfile

    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case in CASES:
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            build(case, files[name])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: grouped pivots refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_groups.tsv`` and its manifest."""
    import hashlib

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
        "# generator: capture/pivot_groups_probe.py",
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


# Excel for Mac -------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_groups_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_pg_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pg_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        build(case, src)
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
        "# generator: capture/pivot_groups_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_groups_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    jobbing = _cli.action(actions, "job", "write the Windows job")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "job":
        print(job(args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
