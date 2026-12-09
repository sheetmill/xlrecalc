"""Grand totals: what Excel's menu, dialog and object model each turn off, and what the file says.

    uv run python -m capture.pivot_grand_totals_probe job JOB_ID OUT_DIR   # Windows
    uv run python -m capture.pivot_grand_totals_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_grand_totals_probe mac                  # drives Excel for Mac

Each case opens ``capture/pivot_calc_probe.py``'s template ``rc`` (Sum of Qty by Region on the
rows and Item on the columns, built by Excel for Windows: a Grand Total column at the right,
totalling each row, and a Grand Total row at the bottom, totalling each column), changes its grand
totals one way and saves a copy. On Windows by real key presses (the job format's
``press_keys``): PivotTable Design > Grand Totals and each of its four choices, through the
ribbon's key tips; the PivotTable Options dialog's "Show grand totals for rows" and "Show grand
totals for columns" check boxes (Totals & Filters, opened from the context menu); and, as the
control, the object model's ``RowGrand`` and ``ColumnGrand`` (the job format's
``pivot_settings``). On the Mac, whose ribbon has no key tips, through its scripting dictionary's
``row grand`` and ``column grand`` of a pivot table (``capture/pivot_grand_set.applescript``).
``rows`` reads from each copy the table's ``rowGrandTotals`` and ``colGrandTotals`` and every cell
of ``Pivot!A3:E9``, which shows which Grand Total line remains.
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
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_calc_probe import TEMPLATES

NAME = "pivot_grand_totals"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
_TABLE = "xl/pivotTables/pivotTable1.xml"


def _menu(choice: str) -> list[Any]:
    """PivotTable Design (key tips J, Y) > Grand Totals (G) > a choice by its key tip."""
    return [{"key": "alt"}, {"wait": 1}, "JY", {"wait": 2}, "G", {"wait": 2}, choice, {"wait": 2}]


def _dialog(tabs: int) -> list[Any]:
    """The context menu's PivotTable Options (O), Totals & Filters (the next tab), the check box
    ``tabs`` Tab presses on, toggled, OK."""
    keys: list[Any] = [{"key": "shift_f10"}, {"wait": 2}, "O", {"wait": 3}]
    keys += [{"chord": ["ctrl", "tab"]}, {"wait": 1}]
    keys += [{"key": "tab"}] * tabs + [{"wait": 1}, {"key": "space"}, {"wait": 1}]
    return [*keys, {"key": "enter"}, {"wait": 2}]


def _keys(keys: list[Any]) -> dict[str, object]:
    return {"op": "press_keys", "sheet": "Pivot", "select": "A5", "keys": keys}


def _set(**settings: bool) -> dict[str, object]:
    return {"op": "pivot_settings", "pivot": "PT", "settings": [settings]}


_OFF = _set(row_grand=False, column_grand=False)
# A Windows case: its steps on the template.
CASES: dict[str, list[dict[str, object]]] = {
    "r_off": [_keys(_menu("F"))],
    "r_on": [_OFF, _keys(_menu("N"))],
    "r_rows": [_keys(_menu("R"))],
    "r_cols": [_keys(_menu("C"))],
    "d_rows": [_keys(_dialog(1))],
    "d_cols": [_keys(_dialog(2))],
    "o_row": [_set(row_grand=False)],
    "o_col": [_set(column_grand=False)],
}
MAC_CASES: dict[str, tuple[str, str]] = {  # (row grand, column grand): true, false or keep
    "m_row": ("false", "keep"),
    "m_col": ("keep", "false"),
}


def rows(case: str, copy: Path) -> list[str]:
    """The table's grand-total attributes and the cells of ``Pivot!A3:E9``."""
    from capture.pivot_options_probe import rows as option_rows

    with zipfile.ZipFile(copy) as z:
        table = z.read(_TABLE).decode("utf-8")
    head = re.search(r"<pivotTableDefinition\b[^>]*>", table)
    assert head is not None
    attrs = dict(re.findall(r'\b(rowGrandTotals|colGrandTotals)="([^"]*)"', head[0]))
    out = [f"{case}\tgrand\t\t{json.dumps(attrs, sort_keys=True)}\t"]
    for row in option_rows(case, copy):
        kind, where = row.split("\t")[1:3]
        if kind == "cell" and re.fullmatch(r"[A-E][3-9]", where):
            out.append(row)
    return out


def job(job_id: str, out: Path) -> Path:
    """Each case: the template opened, its steps, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case, steps in CASES.items():
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            shutil.copyfile(TEMPLATES / "rc.xlsx", files[name])
            numbered = [{**s, "id": f"{s['op']}_{k}"} for k, s in enumerate(steps, 1)]
            workbooks.append({
                "file": name,
                "steps": [
                    {"op": "open"},
                    *numbered,
                    {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                    {"op": "close", "save": False},
                ],
            })  # fmt: skip
        manifest = _manifest(
            job_id, f"probe {NAME}: grand totals by menu, dialog, object model", workbooks
        )
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_grand_totals.tsv`` and its manifest."""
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
        "# generator: capture/pivot_grand_totals_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens the template for each case,",
        "#   changes its grand totals by keys or the object model and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = [r for case in CASES for r in rows(case, result / "artifacts" / f"{case}.saved.xlsx")]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def _mac() -> None:
    """Excel for Mac: ``row grand`` or ``column grand`` set false, a copy saved."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_grand_set.applescript"
    body = []
    for case, (row, column) in MAC_CASES.items():
        src = CONTAINER / f"xlrecalc_pg_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pg_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        shutil.copyfile(TEMPLATES / "rc.xlsx", src)
        got = osascript(str(script), str(src), str(copy), row, column)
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
        "# generator: capture/pivot_grand_totals_probe.py (mac),"
        " capture/pivot_grand_set.applescript",
        "# method: the template opened, its pivot table's row grand or column grand set false",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_grand_totals_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac: row grand and column grand")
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
