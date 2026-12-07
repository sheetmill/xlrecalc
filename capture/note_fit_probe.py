"""Notes' boxes when rows are inserted below a row fitted to its text (Excel for Windows).

    uv run python -m capture.note_fit_probe job BASE JOB OUT         # write the job
    uv run python -m capture.note_fit_probe read JOB_DIR RESULT      # the capture

Non-interactive; Windows only. The base (``BASE``, not committed: its notes name their authors) is a
workbook Excel for Windows saved: sheet ``Data`` with row 1 105 points tall, fitted to its text (no
height of its own), row 2 of a height of its own, and notes Excel made at cells on rows 2, 3, 5, 8
and 9. The job saves it unedited (``none``) and with rows 2:3 inserted (``ins_rows``); each copy is
recorded as ``capture/structure_notes_probe.py`` records its own: row records and each note's box.
Writes ``tests/captures/windows/note_fit.tsv`` and the job beside it.
"""

from __future__ import annotations

import shutil
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_notes_probe import note_items
from capture.structure_probe import Edit

NAME = "note_fit"
COLUMNS = "# columns: as tests/captures/structure_notes.tsv (recorded as structure_notes records)"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "Data", "-", "the base as Excel saves it, unedited"),
    Edit("ins_rows", "insert_down", "Data", "2:3", "rows inserted below the fitted row 1"),
)


def _items(path: Path) -> list[tuple[str, str, str, str]]:
    return note_items(path, "Data")


def job(base: Path, job_id: str, out: Path) -> Path:
    """The job: each edit on a copy of the base, then saved."""
    import json

    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    for edit in EDITS:
        file = f"{NAME}_{edit.id}.xlsx"
        shutil.copyfile(base, folder / "files" / file)
        step = structure._step(edit)
        steps: list[dict[str, object]] = [{"op": "open"}, *([step] if step else [])]
        steps += [
            {"op": "save_as", "name": f"{edit.id}.saved.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": "probe: note boxes when rows are inserted below a row fitted to its text",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1200, "step_seconds": 300},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.note_fit_probe", __doc__)
    jobs = _cli.action(actions, "job", "write the job")
    jobs.add_argument("base", type=Path, metavar="BASE")
    jobs.add_argument("job_id", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "the capture from the job's result")
    reading.add_argument("job_dir", type=Path, metavar="JOB_DIR")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "job":
        print(job(args.base, args.job_id, args.out))
    else:
        path = structure.read(
            args.job_dir,
            args.result,
            name=NAME,
            edits=EDITS,
            recorders=(_items,),
            generator=f"capture/{NAME}_probe.py",
        )
        # no Mac twin: the records are structure_notes' own
        text = path.read_text(encoding="utf-8").replace(
            f"# columns: as tests/captures/{NAME}.tsv", COLUMNS
        )
        path.write_text(text, encoding="utf-8")
        print(path)


if __name__ == "__main__":
    main()
