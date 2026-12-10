"""Items by kind and name: what a refresh keeps, how Excel orders and names them in formulas.

    uv run python -m capture.pivot_keys_probe bases JOB_ID OUT_DIR       # Windows
    uv run python -m capture.pivot_keys_probe templates RESULT_DIR       # its copies, stripped
    uv run python -m capture.pivot_keys_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_keys_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_keys_probe mac                        # drives Excel for Mac

Excel for Windows builds each table of ``TABLES`` (``PT`` at ``Pivot!A3``, Sum of Qty, each
record's Qty a number of its own; the ``bases`` job), its items in a build's order; the stripped
copies are in ``tests/captures/pivot_keys_templates/``. Each case of ``CASES`` writes calculated
items into one (as ``capture/pivot_citem_probe.py`` does), rewrites records of the source, sorts
or filters Key or hides items of it, in file form; Excel opens it, refreshes the table and saves a
copy. The cases:

- ``f_*``: a calculated item's formula in another spelling than Excel's own, and the text Excel
  keeps: names bare, quoted and in brackets, holding spaces, quotes, brackets and signs, or
  reading as a number, a cell, a logical, a function or another field; spaces, case and numbers.
- ``p_*``: positions (``Key[1]``, ``Key[-1]``) where an item is gone from the source or hidden.
- ``g_*``: an item gone from a field of texts, of texts beside another kind, or of other kinds.
- ``i_*``: an item whose formula names itself, or another that names it.
- ``c_*``: names of months and days, built, sorted either way, and sorted without custom lists.

A case Excel does not open or refresh is a row of kind ``error``.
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
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_slicer_probe import _Book

NAME = "pivot_keys"
TEMPLATES = CAPTURES / "pivot_keys_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_TABLE = "xl/pivotTables/pivotTable1.xml"
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
D = dt.datetime


class Error(str):
    """An error value of the source."""


_NAMES = ["East", "West", "New York", "O'Brien", "Qty", "Item", "Q1", "2024", "R1C1", "a-b", "A]B",
          "TRUE", "SUM", 'x"y', "café", "1st", "A.B", "A_B", "Key"]  # fmt: skip
_QTY = [3, 5, 7, 11, 13, 17, 19, 23, 29, 31, 37, 41, 43, 47, 53, 59, 61, 67, 71]
_NAMED = [
    (key, ("A", "B", "East")[k % 3], ("Ann", "Bob")[k % 2], _QTY[k]) for k, key in enumerate(_NAMES)
]
_WIDE = ("Key", "Item", "Sales Rep", "Qty")
_CALENDAR = ["Wednesday", "Tue", "Zoo", "Ant", "May", "January", "Feb", "sunday", "Mon", "Aug",
             "August", 3, "December", "Sat", "Friday", "Jan", "Sept"]  # fmt: skip


_SIGNS = [
    "a&b", "a.b.c", "x?", "\\z", "a\\b", "ß", "日本", "a$b", "a#b", "#x", "@x", "a:b", "a/b", "a,b",
    "(a)", "a%", "_x", "AB12C", "XFD1", "R", "C", "false", "RC", "é1", "a\u2019b", ".a", "?x",
    "a!b", "a{b", "a~b", "a|b", "π",
]  # fmt: skip


def _quoted(*names: str) -> str:
    return "+".join("'" + n.replace("'", "''") + "'" for n in names)


def _keyed(*keys: object) -> tuple[tuple[str, ...], list[tuple[Any, ...]], dict[str, object]]:
    return ("Key", "Qty"), [(k, 2 * i + 3) for i, k in enumerate(keys)], {"rows": ["Key"]}


# table: (its fields, its records, the pivot's fields)
TABLES: dict[str, tuple[tuple[str, ...], list[tuple[Any, ...]], dict[str, object]]] = {
    "names": (_WIDE, _NAMED, {"rows": ["Key"]}),
    "names_two": (_WIDE, _NAMED, {"rows": ["Key"], "columns": ["Item"]}),
    "names_rep": (_WIDE, _NAMED, {"rows": ["Sales Rep"]}),
    "texts": _keyed("b", "a", "d", "c"),
    "numbers": _keyed(0.5, 3, 7, 9),
    "text_number": _keyed("b", 3, "a", 1),
    "text_bool": _keyed("b", True, "a"),
    "text_error": _keyed("b", Error("#N/A"), "a"),
    "text_date": _keyed("b", D(2024, 3, 5), "a"),
    "text_blank": _keyed("b", None, "a"),
    "number_bool": _keyed(3, True, 1),
    "number_blank": _keyed(3, None, 1),
    "calendar": _keyed(*_CALENDAR),
    "signs": _keyed(*_SIGNS),
    "number_error": _keyed(3, Error("#N/A"), 1),
    "days": _keyed("Tue", "Zoo", "Ant", "sun", "Sat", "Mon"),
    "months": _keyed("March", "August", "Zoo", "May", "January", "Ant"),
    "may": _keyed("Zoo", "Bob", "May", "Ant"),
}


def _f(formula: str, base: str = "names") -> tuple[str, list[tuple[Any, ...]]]:
    field = "Sales Rep" if base == "names_rep" else "Key"
    return base, [("item", field, "Z", formula)]


_SPACED = [
    "East + West", "East +West", "East+ West", "East  +   West", "East + 2", "2 + East", "2 +  3",
    "East * (West)", "East * ( West )", "(  East  ) * 2", "East % + 1", "East% + 1", "- East",
    "1 + - East", "1 + -East", "East + West + 1", "1 + East + West", "SUM( East ) + West",
    "SUM (East)", "SUM( 1 , 2 )", "SUM( 1 , East , 3 )", "SUM(East , 2)", "East + West%",
    "East +  West * 2", "East > West", "MAX( East , West ) - 1", "East + Key[ West ]",
    "Key [East] + 1", "Key[East] + Key[2]", "East + SUM(West)", "1 + West ^ 2", "East ",
    "IF(East > 1, West, - West)",
]  # fmt: skip


def _gone(base: str, **cells: object) -> tuple[str, list[tuple[Any, ...]]]:
    return base, [("cells", dict(cells))]


# case: (table, changes). Changes: ("item", field, name, formula); ("cells", {cell: value});
# ("sort", direction); ("no_lists",): customListSort="0"; ("hide", value); ("label", text):
# a label filter, Key begins with it.
CASES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "f_bare": _f("East+West"),
    "f_case": _f("east+WEST"),
    "f_equals": _f("=East+West"),
    "f_key": _f("Key[East]+Key[West]"),
    "f_key_case": _f("key[east]*2"),
    "f_key_quoted": _f("'Key'[East]*2"),
    "f_space": _f("New York*2"),
    "f_space_quoted": _f("'New York'*2"),
    "f_space_in": _f("Key[New York]*2"),
    "f_space_in_quoted": _f("Key['New York']*2"),
    "f_quote_quoted": _f("'O''Brien'*2"),
    "f_quote_in": _f("Key[O'Brien]*2"),
    "f_quote_in_quoted": _f("Key['O''Brien']*2"),
    "f_field": _f("Item*2"),
    "f_field_quoted": _f("'Item'*2"),
    "f_field_in": _f("Key[Item]*2"),
    "f_data_field": _f("Qty*2"),
    "f_own_field": _f("Key*2"),
    "f_cell": _f("Q1*2"),
    "f_cell_quoted": _f("'Q1'*2"),
    "f_cell_in": _f("Key[Q1]*2"),
    "f_cell_in_quoted": _f("Key['Q1']*2"),
    "f_r1c1": _f("R1C1*2"),
    "f_r1c1_quoted": _f("'R1C1'*2"),
    "f_number_quoted": _f("'2024'*2"),
    "f_number_in": _f("Key[2024]*2"),
    "f_number_in_quoted": _f("Key['2024']*2"),
    "f_digit": _f("1st*2"),
    "f_digit_quoted": _f("'1st'*2"),
    "f_digit_in": _f("Key[1st]*2"),
    "f_hyphen": _f("a-b"),
    "f_hyphen_quoted": _f("'a-b'*2"),
    "f_hyphen_in": _f("Key[a-b]*2"),
    "f_bracket_quoted": _f("'A]B'*2"),
    "f_bracket_in": _f("Key[A]B]*2"),
    "f_bracket_in_quoted": _f("Key['A]B']*2"),
    "f_true": _f("East*TRUE"),
    "f_true_quoted": _f("'TRUE'*2"),
    "f_true_in": _f("Key[TRUE]*2"),
    "f_sum": _f("SUM*2"),
    "f_sum_quoted": _f("'SUM'*2"),
    "f_double_quoted": _f("'x\"y'*2"),
    "f_double_in": _f('Key[x"y]*2'),
    "f_accent": _f("café*2"),
    "f_dot": _f("A.B+A_B"),
    "f_spaces": _f("  East  *  2 + ( West )  "),
    "f_function": _f("sum( East , West )"),
    "f_if": _f("if( East > 1 , 2 , 1 )"),
    "f_string": _f('IF(East>1,LEN("a  b\'c"),1)'),
    "f_numbers": _f("East*2.50+1e3+.5+007+1E-3"),
    "f_signs": _f("- East + West% ^ 2"),
    "f_position": _f("Key[ 1 ]*2+key[2]"),
    "f_unknown": _f("Nope*2"),
    "f_other_item": _f("A*2"),
    "f_rep": _f("Ann+Bob", "names_rep"),
    "f_rep_quoted": _f("'Sales Rep'[Ann]*2", "names_rep"),
    "f_rep_bare": _f("Sales Rep[Ann]*2", "names_rep"),
    "f_two_fields": _f("East*2", "names_two"),
    "f_two_other": _f("B*2", "names_two"),
    "f_two_other_in": _f("Item[B]*2", "names_two"),
    "f_named": ("names", [("item", "Key", "E W", "East+West"), ("item", "Key", "Z", "'E W'*2")]),
    # positions
    "p_first": ("numbers", [("item", "Key", "Z", "Key[1]+Key[2]"), ("cells", {"A2": 4})]),
    "p_middle": ("numbers", [("item", "Key", "Z", "Key[2]*2"), ("cells", {"A3": 4})]),
    "p_after": ("numbers", [("item", "Key", "Z", "Key[5]*2"), ("cells", {"A2": 4})]),
    "p_past": ("numbers", [("item", "Key", "Z", "Key[6]*2"), ("cells", {"A2": 4})]),
    "p_back": ("numbers", [("item", "Key", "Z", "Key[-1]*2"), ("cells", {"A5": 4})]),
    "p_back_two": ("numbers", [("item", "Key", "Z", "Key[-2]*2"), ("cells", {"A4": 4})]),
    "p_back_past": ("numbers", [("item", "Key", "Z", "Key[-4]*2"), ("cells", {"A2": 4})]),
    "p_next": ("numbers", [("item", "Key", "Z", "Key[+1]*2"), ("cells", {"A2": 4})]),
    "p_hidden": ("numbers", [("item", "Key", "Z", "Key[2]*2"), ("hide", "3")]),
    "p_hidden_back": ("numbers", [("item", "Key", "Z", "Key[-2]*2"), ("hide", "7")]),
    "p_texts": ("texts", [("item", "Key", "Z", "Key[1]*2"), ("cells", {"A3": "e"})]),
    # items gone
    "g_texts": _gone("texts", A2="e"),
    "g_texts_label": ("texts", [("label", "a"), ("cells", {"A2": "ab"})]),
    "g_texts_hidden": ("texts", [("hide", "a"), ("cells", {"A2": "e"})]),
    "g_texts_to_number": _gone("texts", A2=5),
    "g_texts_to_blank": _gone("texts", A2=None),
    "g_number_text": _gone("text_number", A2="e"),
    "g_number_text_hidden": ("text_number", [("hide", "b"), ("cells", {"A2": "e"})]),
    "g_number_text_label": ("text_number", [("label", "a"), ("cells", {"A2": "ab"})]),
    "g_number_number": _gone("text_number", A3=5),
    "g_number_both": _gone("text_number", A2="e", A3=5),
    "g_number_no_text": _gone("text_number", A2=5, A4=6),
    "g_number_no_number": _gone("text_number", A2="e", A3="f", A5="g"),
    "g_bool_text": _gone("text_bool", A2="e"),
    "g_bool_bool": _gone("text_bool", A3="e"),
    "g_error_text": _gone("text_error", A2="e"),
    "g_error_error": _gone("text_error", A3="e"),
    "g_date_text": _gone("text_date", A2="e"),
    "g_date_date": _gone("text_date", A3="e"),
    "g_blank_text": _gone("text_blank", A2="e"),
    "g_blank_blank": _gone("text_blank", A3="e"),
    "g_numbers_bool": _gone("number_bool", A2=5),
    "g_numbers_bool_bool": _gone("number_bool", A3=5),
    "g_numbers_blank": _gone("number_blank", A2=5),
    "g_numbers_to_text": _gone("numbers", A2="e"),
    # months and days
    "c_built": ("calendar", []),
    "c_new": _gone("calendar", A4="Monday", A5="Mar"),
    "c_up": ("calendar", [("sort", "ascending"), ("cells", {"A4": "Monday", "A5": "Mar"})]),
    "c_down": ("calendar", [("sort", "descending"), ("cells", {"A4": "Monday", "A5": "Mar"})]),
    "c_up_no_lists": ("calendar", [("sort", "ascending"), ("no_lists",)]),
    "c_down_no_lists": ("calendar", [("sort", "descending"), ("no_lists",)]),
    "c_days": ("days", []),
    "c_days_up": ("days", [("sort", "ascending"), ("cells", {"A3": "Fri"})]),
    "c_days_down": ("days", [("sort", "descending"), ("cells", {"A3": "Fri"})]),
    "c_months": ("months", []),
    "c_months_up": ("months", [("sort", "ascending"), ("cells", {"A3": "June"})]),
    "c_months_down": ("months", [("sort", "descending"), ("cells", {"A3": "June"})]),
    "c_may": ("may", []),
    "c_may_down": ("may", [("sort", "descending")]),
    "g_numbers_error": _gone("number_error", A2=5),
    "g_numbers_error_error": _gone("number_error", A3=5),
    "g_numbers_blank_blank": _gone("number_blank", A3=5),
    # which names Excel quotes in the brackets
    "q_signs_1": ("signs", [("item", "Key", "Z", _quoted(*_SIGNS[:11]))]),
    "q_signs_2": ("signs", [("item", "Key", "Z", _quoted(*_SIGNS[11:22]))]),
    "q_signs_3": ("signs", [("item", "Key", "Z", _quoted(*_SIGNS[22:]))]),
    # the spaces Excel keeps
    **{f"s_{k:02}": _f(formula) for k, formula in enumerate(_SPACED)},
    # an item naming itself
    "i_itself": _f("Key[Z]+1"),
    "i_with_item": _f("East+Z"),
    "i_untaken": _f("IF(East>0,East,Z)"),
    "i_taken": _f("IF(East<0,East,Z)"),
    "i_caught": _f("IFERROR(Z,7)"),
    "i_counted": _f("COUNT(East,Z)"),
    "i_column": _f("Key[Z]+1", "names_two"),
    "i_mutual": ("names", [("item", "Key", "Y", "Key[Z]+1"), ("item", "Key", "Z", "Key[Y]+1")]),
}


def build(path: Path, base: str) -> None:
    """The source workbook: the table's records on ``Data``, an empty ``Pivot``."""
    import openpyxl

    fields, records, _ = TABLES[base]
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(fields))
    for r, record in enumerate(records, 2):
        for c, value in enumerate(record, 1):
            cell = data.cell(r, c)
            cell.value = str(value) if isinstance(value, str) else value
            if isinstance(value, str):
                cell.data_type = "e" if isinstance(value, Error) else "s"
            if isinstance(value, dt.datetime):
                cell.number_format = "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


def bases_job(job_id: str, out: Path) -> Path:
    """Excel for Windows builds each table's pivot table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for base, (fields, records, spec) in TABLES.items():
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], base)
            last = "ABCDEF"[len(fields) - 1]
            pivot = {
                "source": f"Data!A1:{last}{len(records) + 1}", "destination": "Pivot!A3",
                "name": "PT", **spec, "values": [{"field": "Qty", "function": "sum"}],
            }  # fmt: skip
            steps = [
                {"op": "open"},
                {"op": "pivot_table", **pivot},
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
    for base in TABLES:
        strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
        print(TEMPLATES / f"{base}.xlsx")


def _cells(book: _Book, cells: dict[str, object]) -> None:
    """Data's cells rewritten, each keeping its style."""
    for ref, value in cells.items():

        def cell(m: re.Match[str], ref: str = ref, value: object = value) -> str:
            attrs = re.sub(r'\s+t="[^"]*"', "", m[1])
            if value is None:
                return f'<c r="{ref}"{attrs}/>'
            if isinstance(value, str):
                return f'<c r="{ref}"{attrs} t="inlineStr"><is><t>{value}</t></is></c>'
            return f'<c r="{ref}"{attrs}><v>{value!r}</v></c>'

        sheet = "xl/worksheets/sheet1.xml"
        if f'<c r="{ref}"' not in book.get(sheet):  # a blank in column A
            book.sub(sheet, rf'(<row r="{ref[1:]}"[^>]*>)', rf'\1<c r="{ref}"/>')
        book.sub(sheet, rf'<c r="{ref}"([^>]*?)(?:/>|>.*?</c>)', cell)


def _key_field(book: _Book, edit: Any) -> None:
    """Key's pivot field (the first) changed by ``edit``."""
    text = book.get(_TABLE)
    m = re.search(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S)
    assert m is not None
    element = edit(m[0])
    assert element != m[0]
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s table with its changes."""
    from capture.pivot_citem_probe import _calculated, _shared
    from capture.pivot_filter_probe import F, _add_filters, filter_xml

    base, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    if base == "numbers" and any(c[0] == "item" for c in changes):  # as Excel flags a text item
        numeric = r'<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1"'
        book.sub(_CACHE, numeric, '<sharedItems containsMixedTypes="1" containsNumber="1"')
    for change in changes:
        if change[0] == "hide":
            x = _shared(book.get(_CACHE), 0).index(change[1])
            _key_field(book, lambda e, x=x: e.replace(f'<item x="{x}"/>', f'<item h="1" x="{x}"/>'))
        elif change[0] == "sort":
            tag = f'<pivotField sortType="{change[1]}" '
            _key_field(book, lambda e, tag=tag: e.replace("<pivotField ", tag, 1))
        elif change[0] == "no_lists":
            book.sub(_TABLE, "<pivotTableDefinition ", '<pivotTableDefinition customListSort="0" ')
        elif change[0] == "label":  # Key is field 0 here, as Cat is in filter_xml's own table
            xml = filter_xml("names", F("Cat", "captionBeginsWith", change[1]), 1)
            _add_filters(book, _TABLE, [xml], None)
        elif change[0] == "cells":
            _cells(book, change[1])
    items = [(c[1], c[2], c[3]) for c in changes if c[0] == "item"]
    cache, table = _calculated(book.get(_CACHE), book.get(_TABLE), items, TABLES[base][0])
    book.put(_CACHE, cache)
    book.put(_TABLE, table)
    book.save(path)


def records(case: str) -> list[tuple[Any, ...]]:
    """The records a case's refresh reads."""
    base, changes = CASES[case]
    out = [list(r) for r in TABLES[base][1]]
    for change in changes:
        if change[0] == "cells":
            for ref, value in change[1].items():
                out[int(ref[1:]) - 2]["ABCD".index(ref[0])] = value
    return [tuple(r) for r in out]


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_citem``'s rows of a copy, and each axis field's shared items with their types."""
    from capture.pivot_citem_probe import rows as item_rows

    out = item_rows(case, copy)
    with zipfile.ZipFile(copy) as z:
        cache = ET.fromstring(z.read(_CACHE))
    for field in cache.iterfind(".//m:cacheField", _NS):
        shared = [
            (x.tag.split("}")[1], x.get("v"), {k: v for k, v in x.attrib.items() if k in "fu"})
            for x in field.iterfind("m:sharedItems/*", _NS)
        ]
        if shared:
            out.append(f"{case}\tshared\t{field.get('name')}\t\t{shared!r}")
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
                {"op": "refresh_pivot", "id": "refresh", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def _refusals(outcome: dict[str, Any]) -> dict[str, str]:
    """The cases Excel did not open or refresh, with the step that failed."""
    out = {}
    for workbook in outcome["workbooks"]:
        for step in workbook["steps"]:
            if step["op"] in ("open", "refresh_pivot") and step.get("status") != "ok":
                out[workbook["file"].removesuffix(".xlsx")] = step["op"].split("_")[0]
                break
    return out


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_keys.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    failed = _refusals(outcome)
    body = []
    for case in CASES:
        if case in failed:
            body.append(f"{case}\terror\t{failed[case]}\t\t")
        else:
            body += rows(case, result / "artifacts" / f"{case}.saved.xlsx")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_keys_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_keys_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_pk_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pk_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        m = re.match(r"error at (open|refresh): -50\b", got)
        if got.startswith("ok"):
            body += rows(case, copy)
        elif m:
            body.append(f"{case}\terror\t{m[1]}\t\t")
        else:
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_keys_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_keys_probe", __doc__)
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
