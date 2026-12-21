"""What Excel does with files no Excel writes: a shared formula's huge index, a book with no sheet.

    uv run python -m capture.crafted_probe run                    # Excel for Mac
    uv run python -m capture.crafted_probe job OUT                # Excel for Windows: the job
    uv run python -m capture.crafted_probe read JOB RESULT        # Excel for Windows: the capture

Non-interactive. openpyxl writes a workbook (D1 = 1, D2 = 2, B1:B2 the shared formula ``D1*2``), and
each case of ``CASES`` rewrites its XML: the shared formula's index ``si`` set to 0 (a control),
65,535, 2^31-1, the schema's largest (2^32-1), past it (10^10) and to 2^64-1; or the workbook's
``<sheets>`` emptied. Excel opens each alone and saves a copy (Mac: ``save_copy.applescript``, a
file it would repair failing with -50; Windows: a job, a refused open its workbook's status). From
each copy: its sheet count, and B1 and B2's formula and value. Writes
``tests/captures/crafted_files.tsv`` and ``tests/captures/windows/crafted_files.tsv`` with its
manifest.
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

HERE = Path(__file__).resolve().parent
NAME = "crafted_files"
COLUMNS = (
    "# columns: case, opened, sheets, B1 formula, B1 value, B2 formula, B2 value (Python repr)"
)
CASES = {
    "si_zero": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="0"'),
    "si_65535": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="65535"'),
    "si_2_31": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="2147483647"'),
    "si_max": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="4294967295"'),
    "si_past": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="10000000000"'),
    "si_2_64": ("xl/worksheets/sheet1.xml", 'si="0"', 'si="18446744073709551615"'),
    "no_sheets": ("xl/workbook.xml", re.compile(r"<sheets>.*?</sheets>", re.S), "<sheets/>"),
}


def build(path: Path, case: str) -> None:
    """The case's workbook."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["D1"], ws["D2"] = 1.0, 2.0
    ws["B1"], ws["B2"] = "=D1*2", "=D2*2"
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        with zipfile.ZipFile(raw) as z:
            parts = {n: z.read(n) for n in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    sheet = re.sub(r"<f>D1\*2</f>", '<f t="shared" ref="B1:B2" si="0">D1*2</f>', sheet)
    sheet = re.sub(r"<f>D2\*2</f>", '<f t="shared" si="0"/>', sheet)
    parts["xl/worksheets/sheet1.xml"] = sheet.encode("utf-8")
    part, old, new = CASES[case]
    text = parts[part].decode("utf-8")
    text, n = old.subn(new, text) if isinstance(old, re.Pattern) else (text.replace(old, new), 1)
    assert n, case
    assert new in text, case
    parts[part] = text.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def row(case: str, copy: Path | None) -> str:
    """The case's line: whether it opened, and what the copy holds."""
    if copy is None:
        return "\t".join([case, "False", "", "", "", "", ""])
    with zipfile.ZipFile(copy) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
        sheets = len(re.findall(r"<sheet ", book))
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8") if sheets else ""
    out = [case, "True", str(sheets)]
    for ref in ("B1", "B2"):
        m = re.search(rf'<c r="{ref}"[^>]*>(.*?)</c>', xml)
        f = re.search(r"<f[^>]*>([^<]*)</f>|<f[^>]*/>", m[1]) if m else None
        v = re.search(r"<v>([^<]*)</v>", m[1]) if m else None
        out += [repr(f[0] if f else None), repr(float(v[1]) if v else None)]
    return "\t".join(out)


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import osascript_or_exit
    from capture.pipeline import CAPTURES, CONTAINER, excel_version

    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    lines = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_{NAME}_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_{NAME}_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        build(src, case)
        result = osascript_or_exit(
            str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=90
        )
        if result.returncode and "-50" not in result.stderr:
            sys.exit(f"Excel failed otherwise on {case}: {result.stderr.strip()}")
        lines.append(row(case, None if result.returncode else copy))
        print(lines[-1], flush=True)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/crafted_probe.py (CASES, each file alone)",
        "# method: Excel opens each file and saves a copy; a file it would repair fails with -50",
        COLUMNS,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


def job(out: Path) -> Path:
    """The Windows job folder under ``out``: each case's file opened and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    job_id = f"xlrecalc-{dt.datetime.now().strftime('%Y%m%d-%H%M%S')}-crafted-files"
    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in CASES:
            path = Path(tmp) / f"crafted_{case}.xlsx"
            build(path, case)
            files[path.name] = path
            steps = [
                {"op": "open"},
                {"op": "save_as", "name": f"crafted_{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": path.name, "steps": steps})
        purpose = "probe crafted_files: files no Excel writes, each opened and saved"
        return _write_job(out / job_id, _manifest(job_id, purpose, workbooks), files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/crafted_files.tsv`` and its manifest, from the job's result."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    sent = (job_dir / "job.json").read_bytes()
    if outcome["header"]["manifest_sha256"] != hashlib.sha256(sent).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for case, book in zip(CASES, outcome["workbooks"], strict=True):
        if book["status"] not in ("ok", "refused"):
            sys.exit(f"{case}: the workbook ended {book['status']!r}")
        copy = result / "artifacts" / f"crafted_{case}.saved.xlsx"
        lines.append(row(case, copy if book["status"] == "ok" else None))
    text = json.dumps(outcome["header"], indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        "# generator: capture/crafted_probe.py (CASES, each file alone)",
        f"# method: the job beside this file ({NAME}.job.json) opens each file and saves a copy;",
        "#   a file Excel would repair is refused at open (its workbook's status)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        COLUMNS,
    ]
    windows = CAPTURES / "windows"
    path = windows / f"{NAME}.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", windows / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    from capture import _cli

    parser, actions = _cli.command("capture.crafted_probe", __doc__)
    _cli.action(actions, "run", "capture with Excel for Mac")
    making = _cli.action(actions, "job", "write the Windows job under OUT")
    making.add_argument("out", type=Path)
    reading = _cli.action(actions, "read", "write the Windows capture")
    reading.add_argument("job", type=Path)
    reading.add_argument("result", type=Path)
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "job":
        print(job(args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
