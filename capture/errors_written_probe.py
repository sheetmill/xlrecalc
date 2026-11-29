"""What Excel shows on opening a trusted file xlrecalc wrote with newer errors: ``errors_written``.

    uv run python -m capture.errors_written_probe run                 # Excel for Mac
    uv run python -m capture.errors_written_probe base-job JOB OUT    # Windows, phase 1: the base
    uv run python -m capture.errors_written_probe job BASE JOB OUT    # Windows, phase 2: variants
    uv run python -m capture.errors_written_probe read JOB RESULT     # Windows: the capture

Non-interactive. The base is ``capture/errors_trusted_probe.py``'s (A1 ``SEQUENCE(3)`` blocked by
5 in A3, B1 ``FILTER(1,FALSE)``, D1:G1 reading them), saved by Excel. Its ``noca`` variant (the
rich values and every ``ca``/``aca`` mark removed, D1:G1 uncached) is what xlrecalc reads, so that
no mark or rich value in the result is Excel's:

- ``written``: ``xlrecalc.recalculate(..., full_calc_on_load=False)`` of it: the errors written as
  rich values, the blocked anchor A1 marked ``ca="1" aca="1"`` and the cells reading it, D1 and F1,
  ``ca="1"``;
- ``written_unmarked``: the same file with those marks removed.

Excel opens each with alerts off and shows A1:A3, B1 and D1:G1, then A3 is cleared and they are
shown again; the file is closed without saving (Mac: ``edit_steps.applescript``; Windows: a job of
two phases, the base saved by Excel for Windows, then the variants made from that copy). Writes
``tests/captures/errors_written.tsv`` and ``tests/captures/windows/errors_written.tsv``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import sys
import tempfile
import zipfile
from pathlib import Path

from capture import _cli
from capture import errors_trusted_probe as trusted

NAME = "errors_written"
CELLS = trusted.CELLS
VARIANTS = ("written", "written_unmarked")
HEADER = "# columns: variant, cell, shown on opening, shown after A3 is cleared"


def variant(base: Path, name: str, out: Path) -> list[str]:
    """One variant made from Excel's copy of the base; the marks its sheet holds, as text."""
    import xlrecalc

    with tempfile.TemporaryDirectory() as tmp:
        bare = Path(tmp) / "noca.xlsx"
        trusted.variant(base, "noca", bare)
        written = out if name == "written" else Path(tmp) / "written.xlsx"
        xlrecalc.recalculate(bare, written, recalc_on_load="always", full_calc_on_load=False)
        if name == "written_unmarked":
            with zipfile.ZipFile(written) as z:
                parts = {i.filename: z.read(i.filename) for i in z.infolist()}
            sheet = parts[trusted.SHEET].decode("utf-8")
            sheet = re.sub(r'(<f\b[^>]*?) a?ca="1"', r"\1", sheet)
            sheet = re.sub(r'(<f\b[^>]*?) a?ca="1"', r"\1", sheet)
            parts[trusted.SHEET] = sheet.encode("utf-8")
            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
                for filename, data in parts.items():
                    z.writestr(filename, data)
    return marks(out)


def marks(path: Path) -> list[str]:
    """Each formula cell of the sheet with its ``ca``/``aca`` marks and ``vm``, as text."""
    with zipfile.ZipFile(path) as z:
        sheet = z.read(trusted.SHEET).decode("utf-8")
    out = []
    for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*)>(<f\b[^>]*>)', sheet):
        found = re.findall(r'\b(a?ca|vm)="([^"]*)"', m.group(2) + m.group(3))
        out.append(m.group(1) + ":" + (",".join(f"{k}={v}" for k, v in found) or "-"))
    return out


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, base = CONTAINER / f"xlrecalc_{NAME}_src.xlsx", CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    rows: list[str] = []
    notes: list[str] = []
    made = [src, base]
    try:
        trusted.build(src)
        osascript("save_copy.applescript", str(src), str(base))
        refs = [f"probe!{c}" for c in CELLS]
        for name in VARIANTS:
            path = CONTAINER / f"xlrecalc_{NAME}_{name}.xlsx"
            made.append(path)
            notes.append(f"{name}: " + " ".join(variant(base, name, path)))
            got = osascript("edit_steps.applescript", str(path), "clear:probe!A3", *refs).split(
                "\x1f"
            )
            if got[0] != "open":
                rows += [f"{name}\t{c}\trefused {got[1:3]}\t" for c in CELLS]
                continue
            k = len(CELLS)
            opened, cleared = got[1 : 1 + k], got[2 + k : 2 + 2 * k]
            rows += [
                f"{name}\t{c}\t{a}\t{b}" for c, a, b in zip(CELLS, opened, cleared, strict=True)
            ]
    finally:
        for p in made:
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/errors_written_probe.py",
        "# method: Excel saves a copy of the base; xlrecalc writes its noca variant, trusted; each",
        "#   variant is opened (alerts off), its cells shown, A3 cleared, shown again; not saved",
        *(f"# marks, {n}" for n in notes),
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *rows]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def base_job(job_id: str, out: Path) -> Path:
    """Phase 1: Excel for Windows saves a copy of the base."""
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / f"{NAME}_src.xlsx"
        trusted.build(src)
        steps = [{"op": "open"}, {"op": "save_as", "name": f"{NAME}_base.xlsx", "format": "xlsx"}]
        manifest = trusted._manifest(
            job_id, f"probe {NAME}: the base saved by Excel", [{"file": src.name, "steps": steps}]
        )
        return trusted._write_job(out / job_id, manifest, {src.name: src})


def variants_job(base: Path, job_id: str, out: Path) -> Path:
    """Phase 2: each variant of Excel for Windows' copy opened, read, A3 cleared, read."""
    read = {"op": "read", "range": "A1:G3", "props": ["text", "value2"]}
    steps = [
        {"op": "open"},
        read,
        {"op": "write", "range": "A3", "values": [[None]]},
        read,
        {"op": "close", "save": False},
    ]
    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        notes = []
        for name in VARIANTS:
            path = Path(tmp) / f"{NAME}_{name}.xlsx"
            notes.append(f"{name}: " + " ".join(variant(base, name, path)))
            files[path.name] = path
        books = [{"file": f, "steps": steps} for f in files]
        manifest = trusted._manifest(
            job_id, f"probe {NAME}: each variant opened, read, A3 cleared, read", books
        )
        folder = trusted._write_job(out / job_id, manifest, files)
        marks_file = out / f"{job_id}.marks.txt"  # beside the job: a job folder holds the job only
        marks_file.write_text("\n".join(notes) + "\n", encoding="utf-8")
        return folder


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/errors_written.tsv`` and its manifest."""
    import shutil

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    rows = []
    where = {c: (int(c[1:]) - 1, ord(c[0]) - ord("A")) for c in CELLS}
    for name, wb in zip(VARIANTS, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            rows += [f"{name}\t{c}\trefused {str(steps[0].get('result'))[:80]}\t" for c in CELLS]
            continue
        opened, cleared = steps[1]["result"]["text"], steps[3]["result"]["text"]
        for c in CELLS:
            r, k = where[c]
            rows.append(f"{name}\t{c}\t{opened[r][k]}\t{cleared[r][k]}")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    notes = (job.parent / f"{job.name}.marks.txt").read_text(encoding="utf-8").splitlines()
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/errors_written_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each variant xlrecalc wrote",
        "#   from Excel for Windows' copy of the base (phase 1), shows its cells, clears A3, shows",
        "#   them again",
        *(f"# marks, {n}" for n in notes),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *rows]) + "\n", encoding="utf-8")
    shutil.copyfile(job / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.errors_written_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    based = _cli.action(actions, "base-job", "Windows, phase 1: the base")
    based.add_argument("job", metavar="JOB")
    based.add_argument("out", type=Path, metavar="OUT")
    varied = _cli.action(actions, "job", "Windows, phase 2: the variants")
    varied.add_argument("base", type=Path, metavar="BASE")
    varied.add_argument("job", metavar="JOB")
    varied.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "Windows: the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "base-job":
        print(base_job(args.job, args.out))
    elif args.action == "job":
        print(variants_job(args.base, args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
