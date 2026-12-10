"""Calculated items added to a pivot table just built: their places, the lines and the values.

    uv run python -m capture.pivot_citem_build_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_citem_build_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_citem_build_probe mac                 # drives Excel for Mac

Excel adds a calculated item only to a table that exists, so a build with calculated items is a
build and then each item added in turn. Each case of ``CASES`` is a table of ``BASES`` over
``capture/pivot_calc_probe.py``'s source, built by Excel for Windows (``pivot_table``, a sort set
through ``pivot_settings``), a copy saved, the items added through the Insert Calculated Item dialog
(``press_keys``, as ``capture/pivot_citem_probe.py`` does), a copy saved, the table refreshed
(``refresh_pivot``) and a last copy saved. The copies of the tables as built, stripped, are in
``tests/captures/pivot_citem_build_templates/``: Excel for Mac, which builds no pivot table through
AppleScript, adds the same items to them (``capture/pivot_citem_add.applescript``), saves, refreshes
and saves. ``rows`` reads what ``pivot_citem``'s does from the copy with the items added; a row
``again`` says the refreshed copy gives the same rows, or gives them.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_calc_probe import SOURCE, SUM_QTY, build
from capture.pivot_citem_probe import HEADER, _insert
from capture.pivot_citem_probe import rows as citem_rows

NAME = "pivot_citem_build"
TEMPLATES = CAPTURES / "pivot_citem_build_templates"
_TWO = [{"field": "Qty", "function": "sum"}, {"field": "Sales", "function": "sum"}]


def _sort(order: str, by: str) -> list[dict[str, object]]:
    return [{"field": "Region", "auto_sort": {"order": order, "by": by}}]


# base: (the table's fields, the settings made before the items are added)
BASES: dict[str, tuple[dict[str, object], list[dict[str, object]]]] = {
    "r": ({"rows": ["Region"]}, []),
    "ri": ({"rows": ["Region", "Item"]}, []),
    "rc": ({"rows": ["Region"], "columns": ["Item"]}, []),
    "rz": ({"rows": ["Region"], "columns": ["Zero"]}, []),
    "rp": ({"rows": ["Region"], "filters": ["Item"]}, []),
    "t": ({"rows": ["QtyT"]}, []),
    "two": ({"rows": ["Region"], "values": _TWO}, []),
    "asc": ({"rows": ["Region"]}, _sort("ascending", "Region")),
    "desc": ({"rows": ["Region"]}, _sort("descending", "Region")),
    "val": ({"rows": ["Region"]}, _sort("descending", "Sum of Qty")),
}
Added = tuple[str, str, str, str]  # a cell of the field, the field, the item's name, its formula
_EW: Added = ("A5", "Region", "EW", "=East+West")
CASES: dict[str, tuple[str, list[Added]]] = {
    "a_one": ("r", [_EW]),
    "a_two": ("r", [("A5", "Region", "ZW", "=West*2"), ("A5", "Region", "AA", "=East+North")]),
    "a_named": ("r", [_EW, ("A5", "Region", "DD", "=EW*2")]),
    "a_position": ("r", [("A5", "Region", "P", "=Region[1]+Region[-1]")]),
    "a_outer": ("ri", [("A4", "Region", "EW", "=East+West")]),
    "a_inner": ("ri", [("A5", "Item", "D", "=A-B")]),
    "a_both": ("ri", [("A4", "Region", "EW", "=East+West"), ("A5", "Item", "D", "=A*B")]),
    "a_both_rev": ("ri", [("A5", "Item", "D", "=A*B"), ("A4", "Region", "EW", "=East+West")]),
    "a_corner": ("rc", [_EW, ("B4", "Item", "D", "=A*B")]),
    "a_corner_rev": ("rc", [("B4", "Item", "D", "=A*B"), _EW]),
    "a_numbers": ("rz", [("B4", "Zero", "S", "='1'+'2'")]),
    "a_text": ("t", [("A4", "QtyT", "T", "='1'+'2'")]),
    "a_page": ("rp", [_EW]),
    "a_two_data": ("two", [_EW]),
    "a_asc": ("asc", [_EW]),
    "a_asc_two": (
        "asc",
        [("A5", "Region", "ZW", "=West*2"), ("A5", "Region", "AA", "=East+North")],
    ),
    "a_desc": ("desc", [_EW]),
    "a_val": ("val", [_EW]),
}


def rows(case: str, made: Path, again: Path) -> list[str]:
    """``pivot_citem``'s rows of the copy with the items added; whether a refresh keeps them."""
    out = citem_rows(case, made)
    second = citem_rows(case, again)
    out.append(f"{case}\tagain\t\t\t{'same' if second == out else second!r}")
    return out


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's table built, its items added, the table refreshed; a copy after each."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            base, added = CASES[case]
            spec, settings = BASES[base]
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file])
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": "PT",
                 "values": SUM_QTY, **spec},
                *([{"op": "pivot_settings", "pivot": "PT", "settings": settings}]
                  if settings else []),
                {"op": "save_as", "name": f"{case}.built.xlsx", "format": "xlsx"},
                *(
                    {**_insert(cell, name, formula), "id": f"add_{k}"}
                    for k, (cell, _, name, formula) in enumerate(added, 1)
                ),
                {"op": "save_as", "name": f"{case}.made.xlsx", "format": "xlsx"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.again.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: items added to tables just built", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_citem_build.tsv``, its manifest, and the tables as built."""
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    copies = result / "artifacts"
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    body = []
    for case, (base, _) in CASES.items():
        body += rows(case, copies / f"{case}.made.xlsx", copies / f"{case}.again.xlsx")
        if not (TEMPLATES / f"{base}.xlsx").exists():
            strip(copies / f"{case}.built.xlsx", TEMPLATES / f"{base}.xlsx")
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_citem_build_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) builds each case's pivot table,",
        "#   adds its calculated items through Excel's dialog and saves a copy, then refreshes the",
        "#   table and saves another",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def _mac() -> None:
    """Excel for Mac adds each case's items to the table as built: ``pivot_citem_build_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_citem_add.applescript"
    body = []
    for case, (base, added) in CASES.items():
        paths = [CONTAINER / f"xlrecalc_pb_{case}{end}.xlsx" for end in ("", "_made", "_again")]
        for p in paths:
            p.unlink(missing_ok=True)
        shutil.copyfile(TEMPLATES / f"{base}.xlsx", paths[0])
        items = [text for _, *named in added for text in named]
        got = osascript(str(script), *(str(p) for p in paths), *items)
        if got != "ok":
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, paths[1], paths[2])
        for p in paths:
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_citem_build_probe.py (mac),",
        "#   capture/pivot_citem_add.applescript",
        "# method: each case's table, as Excel for Windows built it, opened, its calculated items",
        "#   added, a copy saved, the table refreshed, another saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_citem_build_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac adds each case's items and refreshes")
    jobbing = _cli.action(actions, "job", "write the Windows job that builds and adds")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    jobbing.add_argument("only", nargs="*", metavar="CASE")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
