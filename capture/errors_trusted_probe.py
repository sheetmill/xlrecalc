"""What Excel shows on opening a file it trusts that holds newer errors plainly or as rich values.

    uv run python -m capture.errors_trusted_probe run                 # Excel for Mac
    uv run python -m capture.errors_trusted_probe base-job JOB OUT    # Windows, phase 1: the base
    uv run python -m capture.errors_trusted_probe job BASE JOB OUT    # Windows, phase 2: variants
    uv run python -m capture.errors_trusted_probe read JOB RESULT BASE  # Windows: the capture

Non-interactive. openpyxl writes the base (sheet ``probe``): A1 ``SEQUENCE(3)`` as a dynamic
array, blocked by the number 5 in A3 (``#SPILL!``); B1 ``FILTER(1,FALSE)`` as a dynamic array
(``#CALC!``); D1 ``=ERROR.TYPE(A1)``, E1 ``=ERROR.TYPE(B1)``, F1 ``=A1``, G1 ``=VALUETOTEXT(B1)``.
Excel saves a copy of it, a file it trusts on opening (its own ``calcId`` and ``<fileVersion>``),
holding A1 and B1 as ``#VALUE!`` with rich values (``vm``). Each variant is that copy with D1:G1's
cached values removed (so Excel computes them on opening) and one more change:

- ``rich``: nothing else (Excel's own form);
- ``plain``: A1's and B1's ``vm`` removed, a plain ``#VALUE!`` (what a writer without rich values
  leaves);
- ``sub0``: the rich values rewritten as ``_error`` with ``errorType`` and ``subType`` 0 only (no
  ``rwOffset``/``colOffset``);
- ``offset``: the spill's ``rwOffset`` set to 1, where the cell in the way is 2 rows down;
- ``full``: as ``plain``, with ``fullCalcOnLoad="1"`` (Excel recalculates every formula);
- ``noca``: as ``plain``, with every formula's ``ca`` and ``aca`` marks removed (Excel writes them
  on the blocked anchor and the cells depending on it; a writer that does not set them leaves them
  off).

Excel opens each variant with alerts off and shows A1:A3, B1 and D1:G1, then A3 is cleared and
they are shown again; the file is closed without saving. On the Mac this is
``edit_steps.applescript``; on Windows a job of two phases (the base saved by Excel for Windows,
then the variants made from that copy, each opened, read, A3 cleared, read). Writes
``tests/captures/errors_trusted.tsv`` and ``tests/captures/windows/errors_trusted.tsv``.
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

from capture import _cli

HERE = Path(__file__).resolve().parent
NAME = "errors_trusted"
CELLS = ("A1", "A2", "A3", "B1", "D1", "E1", "F1", "G1")
VARIANTS = ("rich", "plain", "sub0", "offset", "full", "noca")
DEPENDENTS = {
    "D1": "ERROR.TYPE(A1)",
    "E1": "ERROR.TYPE(B1)",
    "F1": "A1",
    "G1": "_xlfn.VALUETOTEXT(B1)",
}
SHEET = "xl/worksheets/sheet1.xml"
VALUES = "xl/richData/rdrichvalue.xml"
STRUCTURES = "xl/richData/rdrichvaluestructure.xml"
HEADER = "# columns: variant, cell, shown on opening, shown after A3 is cleared"


def build(path: Path) -> None:
    """The base workbook, before Excel saves it."""
    import openpyxl

    from capture.array_probe import add_dynamic

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    ws["A1"] = "=0"  # placeholders, replaced by the dynamic-array formulas
    ws["B1"] = "=0"
    ws["A3"] = 5.0
    for ref, formula in DEPENDENTS.items():
        ws[ref] = "=" + formula
    wb.save(path)
    add_dynamic(
        path,
        [("dynamic", "A1", "_xlfn.SEQUENCE(3)"), ("dynamic", "B1", "_xlfn._xlws.FILTER(1,FALSE)")],
    )


def variant(base: Path, name: str, out: Path) -> None:
    """One variant of Excel's copy of the base."""
    with zipfile.ZipFile(base) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    sheet = parts[SHEET].decode("utf-8")
    for (
        ref
    ) in DEPENDENTS:  # uncached, a bare formula cell (no t, vm): Excel computes them on opening
        sheet, n = re.subn(
            rf'<c r="{ref}"([^>]*)>(<f[^>]*>[^<]*</f>)(?:<v>[^<]*</v>)?</c>',
            lambda m, ref=ref: f'<c r="{ref}"{_kept(m.group(1))}>{m.group(2)}</c>',
            sheet,
        )
        assert n == 1, (ref, n)
    if name in ("plain", "full", "noca"):
        for ref in ("A1", "B1"):
            sheet, n = re.subn(rf'(<c r="{ref}"[^>]*?) vm="\d+"', r"\1", sheet)
            assert n == 1, (ref, n)
    if (
        name == "noca"
    ):  # no ca/aca marks either, as a writer that does not set them leaves the cells
        sheet = re.sub(r'(<f\b[^>]*?) a?ca="1"', r"\1", sheet)
        sheet = re.sub(r'(<f\b[^>]*?) a?ca="1"', r"\1", sheet)
    parts[SHEET] = sheet.encode("utf-8")
    if name in ("sub0", "offset"):
        parts[STRUCTURES], parts[VALUES] = _rewritten(parts[STRUCTURES], parts[VALUES], name)
    if name == "full":
        book = parts["xl/workbook.xml"].decode("utf-8")
        book, n = re.subn(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', book)
        assert n == 1
        parts["xl/workbook.xml"] = book.encode("utf-8")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for filename, data in parts.items():
            z.writestr(filename, data)


def _kept(attributes: str) -> str:
    """A cell's attributes but its type and value metadata (``t``, ``vm``)."""
    return re.sub(r'\s+(?:t|vm)="[^"]*"', "", attributes)


def _records(structures: bytes, values: bytes) -> list[dict[str, str]]:
    """Each rich value as its keys and values, in the file's order."""
    shapes = [
        re.findall(r'<k n="([^"]+)"', s)
        for s in re.findall(r"<s [^>]*>(.*?)</s>", structures.decode())
    ]
    out = []
    for s, body in re.findall(r'<rv s="(\d+)">(.*?)</rv>', values.decode()):
        out.append(dict(zip(shapes[int(s)], re.findall(r"<v>([^<]*)</v>", body), strict=True)))
    return out


def _rewritten(structures: bytes, values: bytes, name: str) -> tuple[bytes, bytes]:
    records = _records(structures, values)
    ns = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
    if name == "sub0":
        shape = ["errorType", "subType"]
        records = [{"errorType": r["errorType"], "subType": "0"} for r in records]
    else:  # offset: the spill's row offset off by one
        shape = sorted({k for r in records for k in r})
        assert any("rwOffset" in r for r in records), records
        records = [{**r, "rwOffset": "1"} if "rwOffset" in r else r for r in records]
        if any(set(r) != set(shape) for r in records):  # keep each record's own keys
            return _rewritten_shapes(structures, values, records, ns)
    keys = "".join(f'<k n="{k}" t="i"/>' for k in shape)
    s = f'<rvStructures xmlns="{ns}" count="1"><s t="_error">{keys}</s></rvStructures>'
    rvs = "".join(
        '<rv s="0">' + "".join(f"<v>{r[k]}</v>" for k in shape) + "</rv>" for r in records
    )
    v = f'<rvData xmlns="{ns}" count="{len(records)}">{rvs}</rvData>'
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    return (head + s).encode(), (head + v).encode()


def _rewritten_shapes(
    structures: bytes, values: bytes, records: list[dict[str, str]], ns: str
) -> tuple[bytes, bytes]:
    """The records with their own structures kept, values replaced in place."""
    text = values.decode()
    rvs = list(re.finditer(r'<rv s="(\d+)">(.*?)</rv>', text))
    shapes = [
        re.findall(r'<k n="([^"]+)"', s)
        for s in re.findall(r"<s [^>]*>(.*?)</s>", structures.decode())
    ]
    out, last = [], 0
    for m, r in zip(rvs, records, strict=True):
        shape = shapes[int(m.group(1))]
        out.append(text[last : m.start()])
        out.append(f'<rv s="{m.group(1)}">' + "".join(f"<v>{r[k]}</v>" for k in shape) + "</rv>")
        last = m.end()
    out.append(text[last:])
    return structures, "".join(out).encode()


def describe(base: Path) -> list[str]:
    """Excel's own rich values in the base copy, for the header."""
    with zipfile.ZipFile(base) as z:
        records = _records(z.read(STRUCTURES), z.read(VALUES))
    return [" ".join(f"{k}={v}" for k, v in r.items()) for r in records]


# Excel for Mac -------------------------------------------------------------------------------


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, base = CONTAINER / f"xlrecalc_{NAME}_src.xlsx", CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    rows: list[str] = []
    made = [src, base]
    try:
        build(src)
        osascript("save_copy.applescript", str(src), str(base))
        records = describe(base)
        refs = [f"probe!{c}" for c in CELLS]
        for name in VARIANTS:
            path = CONTAINER / f"xlrecalc_{NAME}_{name}.xlsx"
            made.append(path)
            variant(base, name, path)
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
        "# generator: capture/errors_trusted_probe.py",
        "# method: Excel saves a copy of the base; each variant of it is opened (alerts off),",
        "#   its cells shown, A3 cleared, its cells shown again; closed without saving",
        "# rich values in Excel's copy: " + "; ".join(records),
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *rows]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def _manifest(
    job_id: str, purpose: str, workbooks: list[dict[str, object]], region: str | None = None
) -> dict[str, object]:
    from capture.job import REQUIRES

    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": purpose,
        "requires": REQUIRES,
        **({"region": region} if region else {}),
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": workbooks,
    }


def _write_job(folder: Path, manifest: dict[str, object], files: dict[str, Path]) -> Path:
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    for name, path in files.items():
        shutil.copyfile(path, folder / "files" / name)
    return folder


def base_job(job_id: str, out: Path) -> Path:
    """Phase 1: Excel for Windows saves a copy of the base."""
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / f"{NAME}_src.xlsx"
        build(src)
        steps = [{"op": "open"}, {"op": "save_as", "name": f"{NAME}_base.xlsx", "format": "xlsx"}]
        manifest = _manifest(
            job_id, f"probe {NAME}: the base saved by Excel", [{"file": src.name, "steps": steps}]
        )
        return _write_job(out / job_id, manifest, {src.name: src})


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
        for name in VARIANTS:
            path = Path(tmp) / f"{NAME}_{name}.xlsx"
            variant(base, name, path)
            files[path.name] = path
        books = [{"file": f, "steps": steps} for f in files]
        manifest = _manifest(
            job_id, f"probe {NAME}: each variant opened, read, A3 cleared, read", books
        )
        return _write_job(out / job_id, manifest, files)


def read(job: Path, result: Path, base: Path) -> Path:
    """``tests/captures/windows/errors_trusted.tsv`` and its manifest."""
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
        opened, cleared = steps[1]["result"]["text"], steps[3]["result"]["text"]  # rows of cells
        for c in CELLS:
            r, k = where[c]
            rows.append(f"{name}\t{c}\t{opened[r][k]}\t{cleared[r][k]}")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/errors_trusted_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each variant of Excel for",
        "#   Windows' copy of the base (phase 1), shows its cells, clears A3, shows them again",
        "# rich values in Excel's copy: " + "; ".join(describe(base)),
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
    parser, actions = _cli.command("capture.errors_trusted_probe", __doc__)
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
    reading.add_argument("base", type=Path, metavar="BASE")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "base-job":
        print(base_job(args.job, args.out))
    elif args.action == "job":
        print(variants_job(args.base, args.job, args.out))
    else:
        print(read(args.job, args.result, args.base))


if __name__ == "__main__":
    main()
