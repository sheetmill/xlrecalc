"""OLE objects and form controls under structural edits as Excel moves them: ``structure_controls``.

    uv run python -m capture.structure_controls_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_controls_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_controls_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_controls_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The base (``build``): on sheet ``S``, numbers in A1:D10 and B12:D16 under an
embedded workbook (an OLE object, ``Excel.Sheet.12``, its picture a PNG) anchored over B12:D16;
a check box over F3:G4 linked to ``$H$3``; a list box over F8:G12 listing ``T!$A$1:$A$4`` and
linked to ``$H$8``. Sheet ``T`` holds the list's items. The objects' parts are written by hand
(openpyxl writes none): the sheet's ``<oleObjects>`` and ``<controls>``, each with its anchor,
the legacy drawing holding their shapes, the embedded workbook, the picture and the controls'
properties parts. Each edit (``EDITS``) is made as ``capture/structure_paste_probe.py`` makes
its own; each saved copy is recorded by ``items``: every object's and control's anchor in the
sheet, its shape's anchor and links in the legacy drawing, its properties' links, and the anchors
of the drawing part Excel adds for the controls. The
unedited save is kept, stripped, as ``tests/captures/structure_controls_base.xlsx`` (Windows:
``tests/captures/windows/``). Writes ``tests/captures/structure_controls.tsv``.
"""

from __future__ import annotations

import re
import struct
import zipfile
import zlib
from pathlib import Path

from capture import structure_paste_probe as paste
from capture.structure_paste_probe import Edit, Probe
from capture.structure_probe import _ANCHOR, _attrs, _rels, _unescape

NAME = "structure_controls"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_rows_above", "insert_down", "S", "1:1", "S", "-", "a row above everything"),
    Edit("ins_row_ole", "insert_down", "S", "14:14", "S", "-", "a row inside the object's rows"),
    Edit("del_row_ole", "delete_up", "S", "14:14", "S", "-", "a row inside the object deleted"),
    Edit("del_rows_ole", "delete_up", "S", "11:18", "S", "-", "every row of the object deleted"),
    Edit("ins_col_before", "insert_right", "S", "A:A", "S", "-", "a column before everything"),
    Edit("del_col_ctrl", "delete_left", "S", "F:F", "S", "-", "the controls' first column"),
    Edit("ins_col_ctrl", "insert_right", "S", "G:G", "S", "-", "a column inside the controls"),
    Edit("ins_cells_down", "insert_down", "S", "F2:G2", "S", "-", "cells above controls shifted"),
    Edit("del_link_row", "delete_up", "S", "3:3", "S", "-", "the check box's link's row"),
    Edit("del_link_col", "delete_left", "S", "H:H", "S", "-", "the controls' links' column"),
    Edit("ins_list_rows", "insert_down", "T", "2:2", "T", "-", "a row inside the list's items"),
    Edit("rename_t", "rename", "T", "Items", "T", "-", "the list's sheet renamed"),
    Edit("delete_t", "delete_sheet", "T", "-", "T", "-", "the list's sheet deleted"),
)

_X = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_EMU = 9525  # a pixel


def _png() -> bytes:
    """A small picture shown for the embedded object."""
    w, h = 48, 24
    raw = b"".join(b"\x00" + b"\xcc\xdd\xff" * w for _ in range(h))

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    head = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", head)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _anchor(c1: int, r1: int, c2: int, r2: int, off: int = 0) -> str:
    """An object's or control's anchor in the sheet (zero-based columns and rows)."""

    def mark(tag: str, c: int, r: int, o: int) -> str:
        return (
            f"<{tag}><xdr:col>{c}</xdr:col><xdr:colOff>{o * _EMU}</xdr:colOff>"
            f"<xdr:row>{r}</xdr:row><xdr:rowOff>{o * _EMU}</xdr:rowOff></{tag}>"
        )

    return f'<anchor moveWithCells="1">{mark("from", c1, r1, off)}{mark("to", c2, r2, 0)}</anchor>'


def _vml_anchor(c1: int, r1: int, c2: int, r2: int, off: int = 0) -> str:
    return f"<x:Anchor>{c1}, {off}, {r1}, {off}, {c2}, 0, {r2}, 0</x:Anchor>"


_SHAPETYPES = (
    '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
    'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
    '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
    '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,'
    'l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" '
    'strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/>'
    "</v:shapetype>"
)


def _vml() -> str:
    ole = (
        '<v:shape id="_x0000_s1025" type="#_x0000_t75" style="position:absolute;'
        'margin-left:64pt;margin-top:165pt;width:192pt;height:75pt;z-index:1" filled="t" '
        'fillcolor="window [65]" stroked="t" strokecolor="windowText [64]" o:insetmode="auto">'
        '<v:fill color2="window [65]"/><v:imagedata o:relid="rId1" o:title=""/>'
        '<x:ClientData ObjectType="Pict"><x:SizeWithCells/>'
        f"{_vml_anchor(1, 11, 4, 16)}<x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape>"
    )

    def control(sid: int, kind: str, anchor: str, extra: str, z: int) -> str:
        return (
            f'<v:shape id="_x0000_s{sid}" type="#_x0000_t201" style="position:absolute;'
            f"margin-left:320pt;margin-top:30pt;width:96pt;height:30pt;z-index:{z};"
            'mso-wrap-style:tight" filled="f" fillcolor="window [65]" stroked="f" '
            'strokecolor="windowText [64]" o:insetmode="auto"><v:textbox '
            'style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left">'
            '<font face="Segoe UI" size="160" color="auto">Item</font></div></v:textbox>'
            f'<x:ClientData ObjectType="{kind}">{anchor}<x:AutoFill>False</x:AutoFill>'
            f"<x:AutoLine>False</x:AutoLine>{extra}</x:ClientData></v:shape>"
        )

    check = control(
        1026, "Checkbox", _vml_anchor(5, 2, 7, 4, 2),
        "<x:TextVAlign>Center</x:TextVAlign><x:FmlaLink>$H$3</x:FmlaLink><x:NoThreeD/>", 2,
    )  # fmt: skip
    listing = control(
        1027, "List", _vml_anchor(5, 7, 7, 12),
        "<x:FmlaLink>$H$8</x:FmlaLink><x:FmlaRange>T!$A$1:$A$4</x:FmlaRange><x:Sel>0</x:Sel>"
        "<x:NoThreeD/><x:SelType>Single</x:SelType>", 3,
    )  # fmt: skip
    return (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:'
        'office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit">'
        '<o:idmap v:ext="edit" data="1"/></o:shapelayout>'
        f"{_SHAPETYPES}{ole}{check}{listing}</xml>"
    )


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import io

    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for r in range(1, 11):
        for c in range(1, 5):
            s.cell(r, c, float(r * 10 + c))
    for r in range(12, 17):
        for c in range(2, 5):
            s.cell(r, c, float(r * 100 + c))
    for r, item in enumerate(("one", "two", "three", "four"), 1):
        t.cell(r, 1, item)
    wb.save(path)
    inner = openpyxl.Workbook()
    inner.active["A1"] = 1.0
    embedded = io.BytesIO()
    inner.save(embedded)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    sheet = sheet.replace(
        f'<worksheet xmlns="{_MAIN}"',
        f'<worksheet xmlns="{_MAIN}" xmlns:r="{_X}" xmlns:mc="{_MC}" xmlns:x14="{_X14}" '
        f'xmlns:xdr="{_XDR}"',
        1,
    )
    ole = (
        '<oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject '
        'progId="Excel.Sheet.12" shapeId="1025" r:id="rIdOle"><objectPr defaultSize="0" '
        f'autoPict="0" r:id="rIdPic">{_anchor(1, 11, 4, 16)}</objectPr></oleObject></mc:Choice>'
        '<mc:Fallback><oleObject progId="Excel.Sheet.12" shapeId="1025" r:id="rIdOle"/>'
        "</mc:Fallback></mc:AlternateContent></oleObjects>"
    )

    def control(sid: int, rid: str, name: str, anchor: str) -> str:
        return (
            f'<mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="{sid}" '
            f'r:id="{rid}" name="{name}"><controlPr defaultSize="0" autoFill="0" autoLine="0" '
            f'autoPict="0">{anchor}</controlPr></control></mc:Choice></mc:AlternateContent>'
        )

    controls = (
        "<controls>"
        + control(1026, "rIdC1", "Check Box 1", _anchor(5, 2, 7, 4, 2))
        + control(1027, "rIdC2", "List Box 1", _anchor(5, 7, 7, 12))
        + "</controls>"
    )
    tail = f'<legacyDrawing r:id="rIdVml"/>{ole}{controls}'
    sheet = sheet.replace("</worksheet>", f"{tail}</worksheet>")
    parts["xl/worksheets/sheet1.xml"] = sheet.encode("utf-8")
    t_rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel = f"{t_rels}/"
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://'
        'schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rIdVml" Type="{rel}vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>'
        f'<Relationship Id="rIdOle" Type="{rel}package" '
        'Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/>'
        f'<Relationship Id="rIdPic" Type="{rel}image" Target="../media/image1.png"/>'
        f'<Relationship Id="rIdC1" Type="{rel}ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>'
        f'<Relationship Id="rIdC2" Type="{rel}ctrlProp" Target="../ctrlProps/ctrlProp2.xml"/>'
        "</Relationships>"
    ).encode()
    parts["xl/drawings/vmlDrawing1.vml"] = _vml().encode("utf-8")
    parts["xl/drawings/_rels/vmlDrawing1.vml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://'
        'schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{rel}image" Target="../media/image1.png"/>'
        "</Relationships>"
    ).encode()
    parts["xl/embeddings/Microsoft_Excel_Worksheet.xlsx"] = embedded.getvalue()
    parts["xl/media/image1.png"] = _png()
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<formControlPr xmlns="'
    parts["xl/ctrlProps/ctrlProp1.xml"] = (
        f'{head}{_X14}" objectType="CheckBox" fmlaLink="$H$3" lockText="1" noThreeD="1"/>'
    ).encode()
    parts["xl/ctrlProps/ctrlProp2.xml"] = (
        f'{head}{_X14}" objectType="List" dx="16" fmlaLink="$H$8" fmlaRange="T!$A$1:$A$4" '
        'noThreeD="1" sel="0"/>'
    ).encode()
    types = parts["[Content_Types].xml"].decode("utf-8")
    extra = (
        '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.'
        'vmlDrawing"/><Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.'
        'spreadsheetml.sheet"/>'
        '<Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.'
        'controlproperties+xml"/><Override PartName="/xl/ctrlProps/ctrlProp2.xml" '
        'ContentType="application/vnd.ms-excel.controlproperties+xml"/>'
    )
    types = re.sub(r"(<Types\b[^>]*>)", lambda m: m.group(1) + extra, types, count=1)
    parts["[Content_Types].xml"] = types.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


_MARK = re.compile(
    r"<(?:\w+:)?(from|to)>\s*<(?:\w+:)?col>(\d+)</(?:\w+:)?col>\s*<(?:\w+:)?colOff>(-?\d+)<"
    r".*?<(?:\w+:)?row>(\d+)</(?:\w+:)?row>\s*<(?:\w+:)?rowOff>(-?\d+)<",
    re.S,
)


def _marks(text: str) -> str:
    return " ".join(f"{m[1]}:{m[2]},{m[3]},{m[4]},{m[5]}" for m in _MARK.finditer(text))


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every object's and control's places: (kind, sheet, key, value) in file order."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    sheets = [_attrs(m.group(1)) for m in re.finditer(r"<sheet\b([^>]*)/>", book)]
    out.append(("sheets", "-", "order", ",".join(a["name"] for a in sheets)))
    for a in sheets:
        name, part = a["name"], rels[a["id"]]
        xml = parts[part].decode()
        sheet_rels = _rels(parts, part)
        for m in re.finditer(r"<(?:\w+:)?oleObject\b([^>]*)>(.*?)</(?:\w+:)?oleObject>", xml, re.S):
            oa = _attrs(m.group(1))
            anchor = re.search(r"<(?:\w+:)?anchor\b([^>]*)>", m.group(2))
            mode = ",".join(
                f"{k}={v}" for k, v in _attrs(anchor.group(1) if anchor else "").items()
            )
            out.append(("ole", name, oa.get("progId", ""), f"{mode}|{_marks(m.group(2))}"))
        for m in re.finditer(r"<(?:\w+:)?control\b([^>]*)>(.*?)</(?:\w+:)?control>", xml, re.S):
            ca = _attrs(m.group(1))
            anchor = re.search(r"<(?:\w+:)?anchor\b([^>]*)>", m.group(2))
            mode = ",".join(
                f"{k}={v}" for k, v in _attrs(anchor.group(1) if anchor else "").items()
            )
            out.append(("control", name, ca.get("name", ""), f"{mode}|{_marks(m.group(2))}"))
            target = sheet_rels.get(ca.get("id", ""))
            if target in parts:
                pa = _attrs(
                    re.search(r"<formControlPr\b([^>]*)/?>", parts[target].decode()).group(1)
                )  # type: ignore[union-attr]
                links = ",".join(f"{k}={pa[k]}" for k in ("fmlaLink", "fmlaRange") if k in pa)
                out.append(("control_pr", name, ca.get("name", ""), links))
        for m in re.finditer(r'<(?:\w+:)?drawing\b[^>]*\br:id="([^"]*)"', xml):
            drawing = parts[sheet_rels[m.group(1)]].decode("utf-8")
            for k, a in enumerate(re.finditer(_ANCHOR, drawing, re.S), 1):
                mode = _attrs(a.group(2)).get("editAs", "")
                out.append(("anchor", name, f"{k}:{a.group(1)}:{mode}", _marks(a.group(3))))
        for m in re.finditer(r'<(?:\w+:)?legacyDrawing\b[^>]*\br:id="([^"]*)"', xml):
            vml = parts[sheet_rels[m.group(1)]].decode("utf-8")
            for shape in re.finditer(r"<v:shape\b.*?</v:shape>", vml, re.S):
                kind = re.search(r'ObjectType="(\w+)"', shape.group(0))
                anchor = re.search(r"<x:Anchor>\s*(.*?)\s*</x:Anchor>", shape.group(0), re.S)
                links = [
                    f"{k}={_unescape(v.group(1))}"
                    for k in ("FmlaLink", "FmlaRange")
                    if (v := re.search(rf"<x:{k}>(.*?)</x:{k}>", shape.group(0), re.S))
                ]
                out.append(
                    ("shape", name, kind.group(1) if kind else "?",
                     f"{anchor.group(1) if anchor else ''}|{','.join(links)}")
                )  # fmt: skip
    return out


COLUMNS = [
    "# columns: edit, kind, sheet, key, value; kind result: saved, or refused with Excel's error",
    "#   number and message; the other kinds in the order the file lists them: sheets, ole",
    "#   (progId; its anchor's attributes|from and to as col,colOff,row,rowOff), control (name;",
    "#   the same), control_pr (name; its properties' fmlaLink and fmlaRange), shape (the legacy",
    "#   drawing's ObjectType; its Anchor|FmlaLink and FmlaRange), anchor (the drawing part's:",
    "#   number:kind:editAs; from and to as col,colOff,row,rowOff)",
]
CONTROLS = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_controls_probe.py",
    f"probe {NAME}: each structural edit made on a copy of one base with OLE objects and controls",
    COLUMNS,
)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    paste.main(argv, probe=CONTROLS, doc=__doc__)


if __name__ == "__main__":
    main()
