"""Parts that name their elements with other prefixes than Excel's, under ``xlrecalc.structure``.

XML lets a file bind any prefix to a namespace: some programs write ``<x:row>`` where Excel writes
``<row>``. Every public function of :mod:`xlrecalc.structure` must give such a part the result it
gives the part Excel would write, or raise. Each captured edit is made through the public functions
on a base and on a copy whose every part is spelled with other prefixes (``prefixed``), and the two
results are compared part by part as XML, whatever their prefixes.
"""

from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any

import pytest

from xlrecalc import _structure, structure
from xlrecalc._grammar._mover import Edit as Made
from xlrecalc._prefixes import DRAWING, PART, VML, plain
from xlrecalc.structure import Edit

pytestmark = pytest.mark.filterwarnings(
    "ignore:structure.edit_chart is deprecated:DeprecationWarning"
)  # its results are still tested here

CAPTURES = Path(__file__).with_name("captures")
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_ECMA = "http://schemas.openxmlformats.org/"
_MS = "http://schemas.microsoft.com/office/"
RENAMED = {
    _ECMA + "spreadsheetml/2006/main": "x",
    _MS + "spreadsheetml/2009/9/main": "y14",
    _MS + "spreadsheetml/2009/9/ac": "ac",
    _MS + "excel/2006/main": "m",
    _ECMA + "officeDocument/2006/relationships": "rel",
    _ECMA + "drawingml/2006/spreadsheetDrawing": "d-r",
    _ECMA + "drawingml/2006/main": "dml",
    _ECMA + "drawingml/2006/chart": "ch.art",
    _MS + "spreadsheetml/2018/threadedcomments": "tc",
    "urn:schemas-microsoft-com:vml": "vv",
    "urn:schemas-microsoft-com:office:office": "oo",
    "urn:schemas-microsoft-com:office:excel": "xx",
    _MC: "compat",
}
"""The prefix each namespace takes in the copy: none of them Excel's."""
RENAMED_BACK = {v: k for k, v in RENAMED.items()}

_PARTS = re.compile(
    r"xl/(workbook|styles|worksheets/sheet\d+|tables/table\d+|pivotTables/pivotTable\d+|"
    r"pivotCache/pivotCacheDefinition\d+|comments\d+|comments/comment\d+|threadedComments/\w+|"
    r"drawings/drawing\d+|charts/chart\d+|drawings/\w+\.vml)(\.xml)?"
)
_NOTES = re.compile(r"/comments\d+\.xml$|/comments/comment\d+\.xml$")
_TAG = re.compile(r"<(/?)([A-Za-z_][\w.-]*)(?=[\s/>])")


def prefixed(xml: bytes) -> bytes:
    """``xml`` with every namespace of ``RENAMED`` under its prefix there, the default one too."""
    text = xml.decode("utf-8")
    declared: dict[str, str] = {}
    for prefix, uri in re.findall(r'xmlns(?::([\w.-]+))?="([^"]*)"', text):
        assert declared.setdefault(prefix, uri) == uri, "a prefix bound twice"
    names = {p: RENAMED.get(u, p) for p, u in declared.items()}
    assert len(set(names.values())) == len(names), names

    def declaration(m: re.Match[str]) -> str:
        return f'xmlns:{names[m[1] or ""]}="{m[2]}"' if names[m[1] or ""] else m[0]

    def listed(m: re.Match[str]) -> str:
        words = " ".join(names.get(w, w) for w in m[2].split())
        return f'{m[1]}"{words}"'

    for old, new in names.items():
        if old and old != new:
            text = re.sub(rf"<(/?){re.escape(old)}:", rf"<\1{new}:", text)
            text = re.sub(rf"(\s){re.escape(old)}:(?=[\w.-]+\s*=)", rf"\1{new}:", text)
    default = names.get("")
    if default:
        text = _TAG.sub(lambda m: f"<{m[1]}{default}:{m[2]}", text)
    text = re.sub(r'xmlns(?::([\w.-]+))?="([^"]*)"', declaration, text)
    text = re.sub(r"(\b(?:Ignorable|Requires)=)\"([^\"]*)\"", listed, text)
    out = text.encode("utf-8")
    assert out != xml
    return out


_TAG_ATTRIBUTES = re.compile(rb"<[^!?/][^>]*>")


def quoted(xml: bytes) -> bytes:
    """``xml`` with every attribute in single quotes and spaces around its ``=``."""

    def tag(m: re.Match[bytes]) -> bytes:
        return re.sub(
            rb'(\s[^\s=/]+)="([^"]*)"',
            lambda a: a[1] + b" = '" + a[2].replace(b"'", b"&apos;") + b"'",
            m[0],
        )

    out = _TAG_ATTRIBUTES.sub(tag, xml)
    assert out != xml
    return out


def _tree(xml: bytes) -> Any:
    """An element as its namespaces and names say, its prefixes left out, in nested tuples."""
    declared = {
        m[1]: m[2] or m[3]
        for m in re.finditer(rb"""xmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""", xml)
    }

    def listed(value: str) -> str:
        return " ".join(declared.get(w.encode(), w.encode()).decode() for w in value.split())

    def one(e: ET.Element) -> Any:
        attrs = {
            k: listed(v) if k in (f"{{{_MC}}}Ignorable", "Requires") else v
            for k, v in e.attrib.items()
        }
        return (e.tag, sorted(attrs.items()), e.text, e.tail, [one(c) for c in e])

    return one(ET.fromstring(xml))


def _rels(parts: dict[str, bytes], part: str) -> dict[str, str]:
    folder, _, name = part.rpartition("/")
    data = parts.get(f"{folder}/_rels/{name}.rels", b"")
    out = {}
    for rel in re.findall(rb"<Relationship\b[^>]*>", data):
        rid = re.search(rb'\sId="([^"]*)"', rel)[1]  # type: ignore[index]
        target = re.search(rb'\sTarget="([^"]*)"', rel)[1]  # type: ignore[index]
        if b"TargetMode" in rel:
            continue
        whole = target.decode()
        path = (whole[1:] if whole.startswith("/") else folder + "/" + whole).split("/")
        made: list[str] = []
        for piece in path:
            if piece == "..":
                made.pop()
            else:
                made.append(piece)
        out[rid.decode()] = "/".join(made)
    return out


def _sheets(parts: dict[str, bytes]) -> dict[str, str]:
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    return {
        re.search(r'name="([^"]*)"', m[0])[1].replace("&amp;", "&"): rels[m[1]]  # type: ignore[index]
        for m in re.finditer(r'<(?:[\w.-]+:)?sheet\b[^>]*?:id="([^"]*)"[^>]*/>', book)
    }


def _outcome(call: Callable[..., Any], *args: Any, **kwargs: Any) -> Any:
    try:
        return call(*args, **kwargs)
    except ValueError as e:  # the same exception for both
        return ("raised", type(e).__name__, str(e))


def apply(
    parts: dict[str, bytes], edit: Edit, layout: dict[str, bytes] | None = None
) -> dict[str, Any]:
    """Every public function's result for ``edit``, by part and by name, as the module says;
    the sheets and their parts found in ``layout``, the parts as Excel spells them."""
    made_ = edit._edit
    sheets = _sheets(layout or parts)
    edited = sheets.get(made_.sheet)
    related = {n: list(_rels(layout or parts, p).values()) for n, p in sheets.items()}
    mine = related.get(made_.sheet, [])
    tables = [parts[p] for p in mine if "/tables/" in p]
    pivots = [parts[p] for p in mine if "/pivotTables/" in p]
    out: dict[str, Any] = {}
    if edited is not None:
        drawing = next((parts[p] for p in mine if "/drawings/drawing" in p), None)
        threads = next((parts[p] for p in mine if "/threadedComments/" in p), None)
        destination = None
        if made_.kind in ("copy", "move") and made_.to_sheet in sheets:
            destination = parts[sheets[made_.to_sheet]]
        out["refusal"] = _outcome(
            structure.refusal, edit, parts[edited], tables, pivots, destination=destination,
            threaded_comments=threads, drawing=drawing, workbook=parts["xl/workbook.xml"],
        )  # fmt: skip
        out["sizes"] = structure.sheet_sizes(parts[edited], parts.get("xl/styles.xml"))._sizes
    made, cells = structure.effective_edit(edit, tables)
    out["effective"] = (made, cells)
    every_table = [(n, parts[p]) for n, ps in related.items() for p in ps if "/tables/" in p]
    for name, part in sheets.items():
        here = name == made_.sheet
        notes = next((parts[p] for p in related[name] if _NOTES.search(p)), None)
        source = parts[edited] if edited and made_.kind in ("copy", "move") else None
        out[part] = _outcome(
            structure.edit_sheet, parts[part], made, sheet=name, edited=here,
            cells=cells if here else None, source=source, notes=notes if here else None,
        )  # fmt: skip
        for p in related[name]:
            data = parts[p]
            if "/tables/" in p:
                out[p] = structure.edit_table(data, made)
            elif _NOTES.search(p):
                out[p] = _outcome(structure.edit_notes, data, made)
            elif p.endswith(".vml"):
                out[p] = _outcome(structure.edit_note_shapes, data, made, sheet=name)
            elif "/threadedComments/" in p:
                out[p] = _outcome(structure.edit_threaded_comments, data, made)
            elif "/drawings/drawing" in p:
                out[p] = structure.edit_drawing(data, made)
            elif "/pivotTables/" in p:
                out[p] = structure.edit_pivot_table(data, made)
    if every_table:
        sheet, table = every_table[0]
        out["qualify"] = _outcome(
            structure.qualify, "[@[Qty]]*2", every_table, sheet=sheet, cell="A1"
        )
        place = _structure._table(
            plain(
                dict(every_table)[sheet]
                if layout is None
                else layout[next(p for p in related[sheet] if "/tables/" in p)]
            ).decode()
        )
        cell = f"{_structure._letters(place.c1)}{place.r1 + 1}"
        out["fill"] = _outcome(
            structure.fill_table_column, parts[sheets[sheet]], table, cell, "1+1", sheet=sheet
        )
    for p, data in parts.items():
        if re.fullmatch(r"xl/charts/chart\d+\.xml", p):
            out[p] = structure.edit_chart(data, made)
        elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", p):
            out[p] = structure.edit_pivot_cache(data, made)
    out["xl/workbook.xml"] = _outcome(
        structure.edit_workbook, parts["xl/workbook.xml"], made, relationship="rIdNew"
    )
    return out


def _same(a: Any, b: Any) -> bool:
    if isinstance(a, bytes) and isinstance(b, bytes):
        return a == b or _tree(a) == _tree(b)
    if isinstance(a, tuple) and isinstance(b, tuple) and len(a) == len(b):
        return all(_same(x, y) for x, y in zip(a, b, strict=True))
    return bool(a == b)


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def _built(name: str) -> Callable[[Path], dict[str, bytes]]:
    def make(tmp: Path) -> dict[str, bytes]:
        pytest.importorskip("openpyxl")  # the probes build these bases with it
        import importlib

        probe = importlib.import_module(f"capture.{name}_probe")
        path = tmp / f"{name}.xlsx"
        probe.build(path)
        if name == "structure":
            from tests.test_structure import _as_excel_writes

            _as_excel_writes(path)
        return _parts(path)

    return make


def _saved(name: str) -> Callable[[Path], dict[str, bytes]]:
    return lambda _: _parts(CAPTURES / f"{name}_base.xlsx")


def _edits(name: str) -> list[Edit]:
    import importlib

    from tests.test_mover import to_edit as edit_of
    from tests.test_structure_paste import to_edit as paste_edit_of

    probe = importlib.import_module(f"capture.{name}_probe")
    out: list[Edit] = []
    for e in probe.EDITS:
        if e.op in ("none", "copy_sheet"):
            continue
        if e.op == "delete_sheet":
            made = Made("delete_sheet", e.sheet, sheets=(e.sheet,))
        elif hasattr(e, "target"):
            made = edit_of(e.op, e.sheet, e.target)
        elif e.op == "rename":
            made = Made("rename", e.sheet, name=e.source)
        else:
            made = paste_edit_of(e)
        if made is not None:
            out.append(Edit._of(made))
    return out


BASES: dict[str, Callable[[Path], dict[str, bytes]]] = {
    "structure": _built("structure"),  # tables, notes, charts, drawings, x14 rules
    "structure_more": _built("structure_more"),  # a pivot table, threaded comments
    "structure_paste": _saved("structure_paste"),  # Excel's save: charts, drawings
    "structure_rules": _saved("structure_rules"),  # Excel's save: a pivot table and its cache
    "structure_sparklines": _saved("structure_sparklines"),
    "structure_controls": _saved("structure_controls"),  # controls, a legacy drawing
}


def _cases() -> Iterator[Any]:
    for name in BASES:
        for k, edit in enumerate(_edits(name)):
            yield pytest.param(name, edit, id=f"{name}-{k}")


@pytest.fixture(scope="module")
def bases(tmp_path_factory: pytest.TempPathFactory) -> dict[str, dict[str, bytes]]:
    return {}


def _base(bases: dict[str, dict[str, bytes]], name: str, tmp: Path) -> dict[str, bytes]:
    if name not in bases:
        parts = BASES[name](tmp)
        order = list(_sheets(parts))
        bases[name] = parts
        bases[name + ":order"] = order  # type: ignore[assignment]
    return bases[name]


def _sheet_order(edit: Edit, order: list[str]) -> Edit:
    made = edit._edit
    if made.kind == "delete_sheet":
        return Edit.delete_sheet(made.sheet, order)
    return edit


SPELLINGS = {"prefixed": prefixed, "quoted": lambda xml: quoted(prefixed(xml))}
"""Other spellings of a part: other prefixes, and attributes in single quotes besides."""


@pytest.mark.parametrize("spelling", SPELLINGS)
@pytest.mark.parametrize(("name", "edit"), list(_cases()))
def test_a_prefixed_part_is_edited_as_the_plain_one(
    name: str, edit: Edit, spelling: str, bases: dict[str, Any], tmp_path: Path
) -> None:
    parts = _base(bases, name, tmp_path)
    edit = _sheet_order(edit, bases[name + ":order"])
    respell = SPELLINGS[spelling]
    other = {p: respell(d) if _PARTS.fullmatch(p) else d for p, d in parts.items()}
    want, got = apply(parts, edit), apply(other, edit, parts)
    assert want.keys() == got.keys()
    for key in want:
        assert _same(want[key], got[key]), key


def _extra_edits(parts: dict[str, bytes]) -> list[Edit]:
    """Edits no capture above makes: of tables, a sort, a sheet's copy."""
    sheets = _sheets(parts)
    out: list[Edit] = []
    for name, part in sheets.items():
        for p in _rels(parts, part).values():
            if "/tables/" in p:
                t = _structure._table(parts[p].decode())
                out += [
                    Edit.rename_table(name, t.name, t.name + "New"),
                    Edit.rename_table_column(name, t.name, t.columns[0], "Renamed"),
                    Edit.convert_to_range(name, t.name),
                ]
    first = next(iter(sheets))
    out.append(Edit.sort(first, (2, 1, 9, 4), [0, 3, 2, 1, 4, 5, 7, 6]))
    out.append(Edit.copy_sheet(first, "Copied", [first, "Copied", *list(sheets)[1:]]))
    return out


@pytest.mark.parametrize("spelling", SPELLINGS)
@pytest.mark.parametrize("name", ["structure", "structure_more"])
def test_edits_of_tables_sorts_and_copies_too(
    name: str, spelling: str, bases: dict[str, Any], tmp_path: Path
) -> None:
    parts = _base(bases, name, tmp_path)
    respell = SPELLINGS[spelling]
    other = {p: respell(d) if _PARTS.fullmatch(p) else d for p, d in parts.items()}
    edits = _extra_edits(parts)
    assert len(edits) > 2 if name == "structure" else edits
    for edit in edits:
        want, got = apply(parts, edit), apply(other, edit, parts)
        for key in want:
            assert _same(want[key], got[key]), (edit, key)


def test_a_part_with_excels_prefixes_is_returned_as_it_is() -> None:
    xml = (CAPTURES / "structure_rules_base.xlsx").read_bytes()
    with zipfile.ZipFile(io.BytesIO(xml)) as z:
        for n in z.namelist():
            if _PARTS.fullmatch(n):
                data = z.read(n)
                kind = VML if n.endswith(".vml") else DRAWING if "/drawings/" in n else PART
                assert plain(data, kind) is data


# The rewriting itself, case by case

_MAIN = 'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"


@pytest.mark.parametrize(
    ("given", "made"),
    [
        (
            f'<x:worksheet {_MAIN}><x:sheetData><x:row r="1"/></x:sheetData></x:worksheet>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="1"/></sheetData></worksheet>',
        ),
        (  # an extension in a default namespace of its own
            f'<x:worksheet {_MAIN}><x:extLst><x:ext><sparklineGroups xmlns="{_X14}">'
            "<sparklineGroup/></sparklineGroups></x:ext></x:extLst></x:worksheet>",
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<extLst><ext><x14:sparklineGroups xmlns:x14="{_X14}"><x14:sparklineGroup/>'
            "</x14:sparklineGroups></ext></extLst></worksheet>",
        ),
        (  # text, comments and character data untouched
            f"<x:sst {_MAIN}><!-- <x:si> --><x:si><x:t>&lt;x:t&gt;<![CDATA[<x:t>]]></x:t></x:si>"
            "</x:sst>",
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><!-- <x:si> -->'
            "<si><t>&lt;x:t&gt;<![CDATA[<x:t>]]></t></si></sst>",
        ),
        (  # the lists of prefixes in markup compatibility's attributes
            f'<x:worksheet {_MAIN} xmlns:mc="{_MC}" xmlns:a="{RENAMED_BACK["ac"]}" '
            'mc:Ignorable="a"><x:row a:dyDescent="0.2"/>'
            '<mc:AlternateContent><mc:Choice Requires="a"/></mc:AlternateContent></x:worksheet>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'xmlns:mc="{_MC}" xmlns:x14ac="{RENAMED_BACK["ac"]}" mc:Ignorable="x14ac">'
            '<row x14ac:dyDescent="0.2"/><mc:AlternateContent><mc:Choice Requires="x14ac"/>'
            "</mc:AlternateContent></worksheet>",
        ),
        (  # the main namespace both default and named
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f"{_MAIN}><x:sheetData/><sheetData/></worksheet>",
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<sheetData/><sheetData/></worksheet>",
        ),
    ],
)
def test_the_parts_prefixes_are_excels(given: str, made: str) -> None:
    assert plain(given.encode()) == made.encode()


@pytest.mark.parametrize(
    ("given", "why"),
    [
        ("<x:worksheet><x:row/></x:worksheet>", "bound to no namespace"),
        # an element in no namespace, which would join the main one
        (f"<x:worksheet {_MAIN}><row/></x:worksheet>", "cannot be rewritten"),
        # Excel's prefix for x14 bound to another namespace where x14 is needed
        (
            f'<x:worksheet {_MAIN} xmlns:x14="urn:other" xmlns:y="{_X14}"><y:a/><x14:b/>'
            "</x:worksheet>",
            "one element|cannot be rewritten",
        ),
        (f"<x:worksheet {_MAIN}><x:row></x:worksheet>", "do not close"),
    ],
)
def test_a_part_that_cannot_be_rewritten_raises(given: str, why: str) -> None:
    with pytest.raises(ValueError, match=why):
        plain(given.encode())


def test_every_public_function_raises_for_such_a_part() -> None:
    bad = b"<x:worksheet><x:row/></x:worksheet>"
    edit = Edit.insert_rows("S", 2)
    calls: list[Callable[[], object]] = [
        lambda: structure.edit_sheet(bad, edit, sheet="S", edited=True),
        lambda: structure.refusal(edit, bad),
        lambda: structure.effective_edit(edit, [bad]),
        lambda: structure.sheet_sizes(bad),
        lambda: structure.edit_workbook(bad, edit),
        lambda: structure.edit_table(bad, edit),
        lambda: structure.edit_notes(bad, edit),
        lambda: structure.edit_threaded_comments(bad, edit),
        lambda: structure.edit_pivot_table(bad, edit),
        lambda: structure.edit_pivot_cache(bad, edit),
        lambda: structure.qualify("1", [("S", bad)], sheet="S", cell="A1"),
        lambda: structure.fill_table_column(bad, bad, "A1", "1", sheet="S"),
    ]
    for call in calls:
        with pytest.raises(ValueError, match="bound to no namespace"):
            call()


@pytest.mark.parametrize(
    ("given", "why"),
    [
        ('<worksheet><sheetData><row r="2"><c><v>1</v></c></row></sheetData></worksheet>', "(r)"),
        ('<worksheet><sheetData><row><c r="A1"/></row></sheetData></worksheet>', "number"),
        ('<worksheet><sheetData><row r="2"><c r="2B"/></row></sheetData></worksheet>', "address"),
    ],
)
def test_a_sheet_the_rules_cannot_read_raises_a_value_error(given: str, why: str) -> None:
    with pytest.raises(ValueError, match=re.escape(why)):
        structure.edit_sheet(given.encode(), Edit.insert_rows("S", 1), sheet="S", edited=True)


def test_single_quotes_and_spaces_in_a_tag_only_are_rewritten() -> None:
    text = b"<worksheet><sheetData><row r = '1'><c r=\"A1\" t=\"str\"><f>A2 = 'x'</f></c></row>"
    made = plain(text + b"</sheetData></worksheet>")
    assert made == (
        b'<worksheet><sheetData><row r="1"><c r="A1" t="str"><f>A2 = \'x\'</f></c></row>'
        b"</sheetData></worksheet>"
    )
    plain_text = b'<worksheet><sheetData><row r="1"><c r="A1"><f>A2 = \'x\'</f></c></row>'
    assert plain(plain_text) is plain_text  # the text alone writes '=' and quotes
