"""Tables converted to a range and renamed, columns renamed, formulas filled down a table column.

    uv run python -m capture.structure_table_names_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_table_names_probe base OUT    # write the base only
    uv run python -m capture.structure_table_names_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_table_names_probe read JOB_DIR RESULT  # the capture

Non-interactive. The base (``build``): on sheet ``S`` the table ``Tb`` at B2:G6 (headers Item,
Amount, Rate, Total, Extra and Note; three data rows; a total row whose cells hold ``SUBTOTAL``
formulas; Total a calculated column; Extra empty; Note holding one text), with formulas in
column I reading it in every form a file stores; on sheet ``O`` the table ``Other`` and formulas
reading ``Tb``; defined names reading it (``Amt``, ``AmtAll``, ``Hdr`` local to ``O``) and one
that does not (``Taken``). Each edit is made on a fresh open of the base, then saved:

- Convert to Range; the table renamed, to a free name and to names Excel refuses; a column
  renamed by its header cell, to a free name, a name needing escapes, another column's name, an
  empty cell, a number; a formula entered in a cell of a column (an empty one, one holding
  values, the calculated column, one holding a text), and a constant in the calculated column;
- the edits whose references follow a table already (a sheet column inserted and deleted through
  the table, a row inserted inside it, the sheet renamed and deleted).

On the Mac each is made through the object model (``capture/table_names.applescript``,
``capture/structure_edit.applescript`` for the sheet's rows, columns and names). On Windows as a
person makes them, by keys (the ribbon's Table Design key tips; a header or a formula typed into
its cell, the job's ``type_keys``), and some also through the object model (``convert_to_range``;
``set_text``, ``Range.Formula2``): the edits in ``EDITS`` whose ``route`` names one platform are
that platform's only. Each saved copy is recorded by ``items``. Writes
``tests/captures/structure_table_names.tsv``.
"""

from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, NamedTuple

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import _attrs, _cell_text, _rels, _unescape
from capture.structured_refs_probe import items as formula_items

NAME = "structure_table_names"


class Edit(NamedTuple):
    id: str
    op: str
    sheet: str
    target: str
    value: str
    route: str  # "both", "mac" or "windows": the platforms making it
    question: str


EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "-", "both", "the base as Excel saves it, unedited"),
    Edit("convert", "convert", "S", "Tb", "-", "both", "Convert to Range (ListObject.Unlist)"),
    Edit("convert_keys", "convert", "S", "Tb", "keys", "windows", "Convert to Range, by keys"),
    Edit("rename", "rename_table", "S", "Tb", "Sales_2", "both", "the table renamed"),
    Edit("rename_case", "rename_table", "S", "Tb", "TB", "both", "renamed to its name's case"),
    Edit("rename_table", "rename_table", "S", "Tb", "OTHER", "both", "another table's name"),
    Edit("rename_name", "rename_table", "S", "Tb", "TAKEN", "both", "a workbook name's name"),
    Edit("rename_local", "rename_table", "S", "Tb", "Hdr", "both", "a sheet's local name"),
    Edit("rename_cell", "rename_table", "S", "Tb", "A1", "both", "a cell reference"),
    Edit("rename_rc", "rename_table", "S", "Tb", "R1C1", "both", "an R1C1 reference"),
    Edit("rename_tb2", "rename_table", "S", "Tb", "Tb2", "both", "a name read as a cell"),
    Edit("rename_c", "rename_table", "S", "Tb", "c", "both", "the letter c"),
    Edit("rename_space", "rename_table", "S", "Tb", "a b", "both", "a name with a space"),
    Edit("rename_digit", "rename_table", "S", "Tb", "1x", "both", "a name starting with a digit"),
    Edit("rename_dot", "rename_table", "S", "Tb", "a.b_c\\d", "both", "dots, backslash"),
    Edit("rename_long", "rename_table", "S", "Tb", "x" * 256, "both", "256 characters"),
    Edit("rename_255", "rename_table", "S", "Tb", "y" * 255, "both", "255 characters"),
    Edit("column", "set_value", "S", "C2", "Qty", "both", "a column renamed by its header"),
    Edit("column_om", "set_value", "S", "C2", "Qty", "windows", "the same, Range.Formula2"),
    Edit("column_escape", "set_value", "S", "C2", "a'[b]#", "both", "a name needing escapes"),
    Edit("column_taken", "set_value", "S", "C2", "Rate", "both", "another column's name"),
    Edit("column_taken_case", "set_value", "S", "C2", "RATE", "both", "another's, other case"),
    Edit("column_case", "set_value", "S", "C2", "AMOUNT", "both", "its own name, other case"),
    Edit("column_empty", "clear", "S", "C2", "-", "both", "the header cell cleared"),
    Edit("column_number", "set_value", "S", "C2", "5", "both", "a number typed as header"),
    Edit("fill_empty", "set_formula", "S", "F4", "=[@Amount]*3", "both", "into an empty column"),
    Edit("fill_empty_om", "set_formula", "S", "F4", "=[@Amount]*3", "windows", "Formula2"),
    Edit("fill_a1", "set_formula", "S", "F4", "=C4*3", "both", "an A1 formula, empty column"),
    Edit("fill_values", "set_formula", "S", "D4", "=[@Amount]/10", "both", "over values"),
    Edit("fill_calc", "set_formula", "S", "E4", "=[@Amount]+1", "both", "calculated column"),
    Edit("fill_calc_om", "set_formula", "S", "E4", "=[@Amount]+1", "windows", "Formula2"),
    Edit("fill_constant", "set_value", "S", "E4", "7", "both", "a constant, calculated column"),
    Edit("fill_partly", "set_formula", "S", "G5", "=[@Rate]*2", "both", "a column with a text"),
    Edit("fill_outside", "set_formula", "S", "F8", "=Tb[[#Totals],[Amount]]", "both", "below"),
    Edit("insert_column", "insert_right", "S", "E:E", "-", "both", "a sheet column inserted"),
    Edit("delete_column", "delete_left", "S", "C:C", "-", "both", "a sheet column deleted"),
    Edit("insert_row", "insert_down", "S", "4:4", "-", "both", "a sheet row inside the table"),
    Edit("rename_sheet", "rename", "S", "Data 2", "-", "both", "the table's sheet renamed"),
    Edit("delete_sheet", "delete_sheet", "S", "-", "-", "both", "the table's sheet deleted"),
)
STRUCTURAL = {"insert_right", "delete_left", "insert_down", "rename", "delete_sheet"}

# formulas on S, column I, from row 2 (rows 3 to 5 are the table's data rows), as the file stores
FORMULAS_S: tuple[str, ...] = (
    "COUNTA(Tb[#Headers])",
    "Tb[[#This Row],[Amount]]",
    "SUM(Tb[[#This Row],[Amount]:[Rate]])",
    "COUNTA(Tb[[#This Row],[Item]:[Note]])",
    "SUM(Tb[Amount])",
    "SUM(Tb[[#All],[Amount]])",
    "SUM(Tb[#Totals])",
    "SUM(Tb[#Data])",
    "COUNTA(Tb)",
    "SUM(Tb[[Amount]:[Rate]])",
    "Tb[[#Headers],[Rate]]",
    "SUM(Tb[[#Data],[#Totals],[Amount]])",
    "COUNTA(Tb[])",
    "ROWS(Tb[#All])",
    "SUM(Tb[[#Totals],[Amount]:[Rate]])",
    "Tb[[#This Row],[Amount]]",
    'SUM(INDIRECT("Tb[Amount]"))',
    "SUM(Amt)",
    "COUNTA(Tb[[#Headers],[#Data],[Amount]])",
    "SUM(Tb[Total])",
    "COUNTA(Tb[#All])",
)
FORMULAS_O: tuple[str, ...] = (
    "SUM(Tb[Amount])",
    "Tb[[#Totals],[Amount]]",
    "COUNTA(Tb[#All])",
    "SUM(Amt)",
    "SUM(Tb[[Amount]:[Rate]])",
    "Tb[[#Headers],[Total]]",
    "COUNTA(Hdr)",
    "SUM(Other[X])",
)
CALC = "Tb[[#This Row],[Amount]]*Tb[[#This Row],[Rate]]"


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.table import Table, TableColumn, TableFormula

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    o = wb.create_sheet("O")
    heads = ("Item", "Amount", "Rate", "Total", "Extra", "Note")
    for k, h in enumerate(heads):
        s.cell(2, 2 + k, h)
    for k in range(3):
        r = 3 + k
        s.cell(r, 2, f"i{k + 1}")
        s.cell(r, 3, float(10 * (k + 1)))
        s.cell(r, 4, 1.5 + 0.5 * k)
        s.cell(r, 5, f"={CALC}")
    s["G3"] = "kept"
    s["B6"] = "Total"
    s["C6"] = "=SUBTOTAL(109,Tb[Amount])"
    s["D6"] = "=SUBTOTAL(101,Tb[Rate])"
    s["E6"] = "=SUBTOTAL(109,Tb[Total])"
    tb = Table(displayName="Tb", name="Tb", ref="B2:G6", totalsRowCount=1)
    tb.tableColumns = [
        TableColumn(id=1, name="Item", totalsRowLabel="Total"),
        TableColumn(id=2, name="Amount", totalsRowFunction="sum"),
        TableColumn(id=3, name="Rate", totalsRowFunction="average"),
        TableColumn(id=4, name="Total", totalsRowFunction="sum"),
        TableColumn(id=5, name="Extra"),
        TableColumn(id=6, name="Note"),
    ]
    tb.tableColumns[3].calculatedColumnFormula = TableFormula(attr_text=CALC)
    s.add_table(tb)
    for k, text in enumerate(FORMULAS_S):
        s.cell(2 + k, 9, f"={text}")
    o["D1"], o["E1"] = "X", "Y"
    for r in (2, 3):
        o.cell(r, 4, float(r))
        o.cell(r, 5, float(r * 2))
    o.add_table(Table(displayName="Other", name="Other", ref="D1:E3"))
    for k, text in enumerate(FORMULAS_O):
        o.cell(1 + k, 1, f"={text}")
    wb.defined_names["Amt"] = DefinedName("Amt", attr_text="Tb[Amount]")
    wb.defined_names["AmtAll"] = DefinedName("AmtAll", attr_text="Tb[[#All],[Amount]]")
    wb.defined_names["Taken"] = DefinedName("Taken", attr_text="1")
    o.defined_names["Hdr"] = DefinedName("Hdr", attr_text="Tb[#Headers]")
    wb.save(path)


_CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every formula cell, table and name of a saved copy, the tables' names and header texts.

    ``structured_refs``' records (formulas with values, tables with each column's name, totals
    function, calculated column formula and totals formula), then: ``scope`` (each defined name
    with its scope), ``table_name`` (a table part's ``name`` beside its ``displayName``) and
    ``cell`` (every constant of sheet ``S`` or its renamed self: shared strings resolved).
    """
    out = formula_items(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    strings: list[str] = []
    if "xl/sharedStrings.xml" in parts:
        for si in re.findall(r"<si>(.*?)</si>", parts["xl/sharedStrings.xml"].decode(), re.S):
            strings.append(_unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
    sheets = [_attrs(m.group(1)) for m in re.finditer(r"<sheet\b([^>]*)/>", book)]
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", book, re.S):
        a = _attrs(m.group(1))
        scope = a.get("localSheetId")
        where = "book" if scope is None else sheets[int(scope)]["name"]
        out.append(("scope", where, a.get("name", ""), _unescape(m.group(2))))
    for a in sheets:
        part = rels[a["id"]]
        xml = parts[part].decode()
        for t in re.findall(r'<tablePart\b[^>]*\br:id="([^"]*)"', xml):
            table = parts[_rels(parts, part)[t]].decode()
            ta = _attrs(re.search(r"<table\b([^>]*)>", table).group(1))  # type: ignore[union-attr]
            out.append(("table_name", a["name"], ta.get("displayName", ""), ta.get("name", "")))
        if a["name"] == "O":
            continue
        for cell in _CELL.finditer(xml):
            body = cell.group(3) or ""
            if "<f" in body:
                continue
            ca = _attrs(cell.group(2))
            v = re.search(r"<v>(.*?)</v>", body, re.S)
            inline = re.search(r"<is>.*?<t[^>]*>(.*?)</t>", body, re.S)
            value = _unescape(v.group(1)) if v else (_unescape(inline.group(1)) if inline else "")
            if ca.get("t") == "s" and value:
                value = strings[int(value)]
            out.append(("cell", a["name"], cell.group(1), f"t={ca.get('t', 'n')}|{value}"))
    return out


HEADER_TAIL = (
    "# columns: copy, kind, sheet, key, value; kind result: saved, or refused with Excel's",
    "#   message; name, formula, table: as tests/captures/structured_refs.tsv; scope (a defined",
    "#   name's scope, book or a sheet); table_name (displayName; name); cell (a constant of",
    "#   the table's sheet: t=type|value, shared strings resolved)",
)


def _edit_line(e: Edit) -> str:
    value = e.value if len(e.value) < 40 else f"{e.value[0]}*{len(e.value)}"
    return f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{value}\t{e.route}\t{e.question}"


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    base.unlink(missing_ok=True)
    build(base)
    version = excel_version()
    body: list[str] = []
    edits = [e for e in EDITS if e.route != "windows"]
    try:
        for edit in edits:
            copy = CONTAINER / f"xlrecalc_{NAME}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            if edit.op in STRUCTURAL:
                target = edit.target if edit.op != "delete_sheet" else "-"
                op = edit.op
                out = osascript(
                    "structure_edit.applescript", str(base), str(copy), op, edit.sheet, target
                )
            else:
                out = osascript(
                    "table_names.applescript",
                    str(base),
                    str(copy),
                    edit.op,
                    edit.sheet,
                    edit.target,
                    edit.value,
                )
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: capture/{NAME}_probe.py (base: build; edits: EDITS but the Windows",
        "#   ones; each made by capture/table_names.applescript, or the sheet's rows, columns",
        "#   and names by capture/structure_edit.applescript, on a fresh open of the base, saved)",
        *(_edit_line(e) for e in edits),
        *HEADER_TAIL,
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


# Windows key tips: Table Design (J, T), then Convert to Range (G) or Table Name (A)
_CONVERT_KEYS: list[object] = [{"key": "alt"}, "j", "t", "g", {"wait": 1}, {"key": "enter"}]
_NAME_KEYS: list[object] = [{"key": "alt"}, "j", "t", "a", {"wait": 1}, {"chord": ["ctrl", "a"]}]


def _steps(edit: Edit) -> list[dict[str, object]]:
    """The job's steps making ``edit`` on Windows (none for the unedited save)."""
    cell = f"{edit.sheet}!{edit.target}"
    om = edit.id.endswith("_om")
    if edit.op == "none":
        return []
    if edit.op in STRUCTURAL:
        if edit.op == "rename":
            return [{"op": "rename_sheet", "sheet": edit.sheet, "name": edit.target}]
        made = structure.Edit(edit.id, edit.op, edit.sheet, edit.target, edit.question)
        step = structure._step(made)
        return [] if step is None else [step]
    if edit.op == "convert":
        if edit.value == "keys":
            keys = [*_CONVERT_KEYS, {"wait": 1}]
            return [{"op": "press_keys", "sheet": edit.sheet, "select": "C3", "keys": keys}]
        return [{"op": "convert_to_range", "table": edit.target}]
    if edit.op == "rename_table":
        keys = [*_NAME_KEYS, {"paste": edit.value}, {"key": "enter"}, {"wait": 1}]
        return [{"op": "press_keys", "sheet": edit.sheet, "select": "C3", "keys": keys}]
    if edit.op == "clear":
        keys = [{"key": "delete"}, {"wait": 1}]
        return [{"op": "press_keys", "sheet": edit.sheet, "select": edit.target, "keys": keys}]
    if om:
        return [{"op": "set_text", "range": cell, "text": [[edit.value]]}]
    if edit.op == "set_formula":
        text: list[object] = ["=", {"paste": edit.value[1:]}, {"key": "enter"}]
    else:
        text = [{"paste": edit.value}, {"key": "enter"}]
    return [{"op": "type_keys", "range": cell, "text": text}]


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, then saved as a copy."""
    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        build(base)
        for edit in (e for e in EDITS if e.route != "mac"):
            file = f"{NAME}_{edit.id}.xlsx"
            shutil.copyfile(base, folder / "files" / file)
            steps: list[dict[str, object]] = [{"op": "open"}, *_steps(edit)]
            steps += [
                {"op": "save_as", "name": f"{edit.id}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": f"probe {NAME}: each table edit made on a copy of one base, then saved",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def _outcome(steps: list[dict[str, Any]]) -> str:
    """``saved``, or ``refused`` with what Excel said, from a book's steps (open first)."""
    words: list[str] = []
    for step in steps[1:-2]:
        for box in step.get("dialogs") or []:  # type_keys: a box Excel opened after Enter
            words.append("dialog " + " ".join(map(str, box.get("texts") or [])))
        left = step.get("press_keys_left_open")
        if left:
            texts = left.get("texts") if isinstance(left, dict) else left
            words.append(f"left_open {json.dumps(texts, ensure_ascii=False)}")
        if step["status"] != "ok":
            error = step.get("error") or {}
            text = error.get("description") or error.get("message") or ""
            return " ".join(["refused", str(step["status"]), str(text), *words]).strip()
    if any(st["status"] != "ok" for st in steps[-2:-1]):
        sys.exit(f"the copy was not saved: {steps[-2]}")
    return " ".join(["saved", *words])


def read(job_dir: Path, result: Path) -> Path:
    """Windows: ``tests/captures/windows/structure_table_names.tsv`` and the job beside it."""
    import hashlib

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    edits = [e for e in EDITS if e.route != "mac"]
    body: list[str] = []
    for edit, wb in zip(edits, outcome["workbooks"], strict=True):
        text = _outcome(wb["steps"])
        body.append("\t".join([edit.id, "result", "-", "-", text]))
        if text.startswith("saved"):
            saved = result / "artifacts" / f"{edit.id}.saved.xlsx"
            body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in items(saved)]
    dumped = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        f"# generator: capture/{NAME}_probe.py (job: each edit on a copy of the base, saved)",
        f"# method: the job beside this file ({NAME}.job.json)",
        *(_edit_line(e) for e in edits),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in dumped.splitlines()),
        *HEADER_TAIL,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command(f"capture.{NAME}_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    based = _cli.action(actions, "base", "write the base workbook only")
    based.add_argument("out", type=Path, metavar="OUT")
    jobs = _cli.action(actions, "job", "Windows: write the job")
    jobs.add_argument("job_id", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "Windows: the capture from the job's result")
    reading.add_argument("job_dir", type=Path, metavar="JOB_DIR")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "job":
        print(job(args.job_id, args.out))
    elif args.action == "read":
        print(read(args.job_dir, args.result))
    else:
        build(args.out)


if __name__ == "__main__":
    main()
