"""A pivot table's items and sums as Excel builds them: which texts are one item, and how it adds.

Its Windows job (``capture/job.py write pivot_values``) opens the workbook this writes, builds
three pivot tables on sheet ``Out`` through the job format's ``pivot_table`` operation and saves
a copy; ``rows`` reads every cell of ``Out`` and each pivot cache's shared items from the copy.

- ``Keys``: rows ``K``, sum of ``V`` (1 for each record), over texts that differ only in case,
  in Unicode's special cases (``ß``/``ẞ``/``SS``, the three sigmas, dotted and dotless ``i``,
  titlecase digraphs, the Kelvin and ohm signs, fullwidth letters, a ligature) and in accents: the
  items show which are one item, and each sum how many records it took.
- ``Sums``: rows ``G``, sum of ``N``, over records whose sums depend on the order and the method
  of adding (1E16 beside 1, 0.1 + 0.2 + 0.3, 0.3 - 0.1 - 0.2), the groups' records interleaved, so
  that the grand total tells record order from the groups' order and from compensated adding.
- ``SumsCols``: the same with a column field ``C``, so each cell adds a part of a group.

Excel for Mac builds no pivot table through AppleScript (every form refused), so this capture is
Excel for Windows'.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

NAME = "pivot_values"
HEADER = "# columns: kind, where, type, value (Python repr)"
KEYS = [  # non-ASCII as escapes: several look like ASCII letters
    "a", "A", "\u00e9", "\u00c9", "e", "\u00df", "\u1e9e", "SS", "ss", "\u03c3", "\u03a3",
    "\u03c2", "i", "I", "\u0130", "\u0131", "\u01c5", "\u01c4", "\u01c6", "\uff41", "\uff21",
    "\u00e6", "\u00c6", "ae", "\ufb01", "FI", "fi", "\u03a9", "\u03c9", "\u2126", "\u212a", "k",
    "K", "Stra\u00dfe", "STRASSE", "stra\u00dfe",
]  # fmt: skip
SUMS = [
    ("x", "p", 1e16), ("y", "p", 1.0), ("x", "q", 1.0), ("y", "q", 1e16), ("x", "p", -1e16),
    ("y", "p", -1e16), ("z", "q", 0.1), ("z", "p", 0.2), ("z", "q", 0.3), ("w", "p", 0.3),
    ("w", "q", -0.1), ("w", "p", -0.2), ("v", "q", 0.1), ("v", "q", 0.7), ("v", "p", -0.8),
]  # fmt: skip
PIVOTS = [
    {"source": f"Data!A1:B{len(KEYS) + 1}", "destination": "Out!A1", "name": "Keys",
     "rows": ["K"], "values": [{"field": "V", "function": "sum"}]},
    {"source": f"Data!D1:F{len(SUMS) + 1}", "destination": "Out!E1", "name": "Sums",
     "rows": ["G"], "values": [{"field": "N", "function": "sum"}]},
    {"source": f"Data!D1:F{len(SUMS) + 1}", "destination": "Out!I1", "name": "SumsCols",
     "rows": ["G"], "columns": ["C"], "values": [{"field": "N", "function": "sum"}]},
]  # fmt: skip


def build(path: Path) -> None:
    """The workbook: the two tables on ``Data`` and an empty ``Out`` for the pivots."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["K", "V", None, "G", "C", "N"])
    for r, key in enumerate(KEYS, 2):
        data.cell(r, 1, key)
        data.cell(r, 2, 1.0)
    for r, (g, c, n) in enumerate(SUMS, 2):
        data.cell(r, 4, g)
        data.cell(r, 5, c)
        data.cell(r, 6, n)
    wb.create_sheet("Out")
    wb.save(path)


def job_steps() -> list[dict[str, object]]:
    """The job's steps: open, build each pivot, save a copy."""
    return [
        {"op": "open"},
        *({"op": "pivot_table", **p} for p in PIVOTS),
        {"op": "save_as", "name": f"{NAME}.saved.xlsx", "format": "xlsx"},
    ]


_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def rows(copy: Path) -> list[str]:
    """Every cell of ``Out`` (``cell``) and each cache field's shared items (``item``)."""
    out: list[str] = []
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        sheet = _sheet_part(z, "Out")
        root = ET.fromstring(z.read(sheet))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"cell\t{c.get('r')}\t{kind}\t{value!r}")
        for name in sorted(
            n
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        ):
            cache = ET.fromstring(z.read(name))
            for field in cache.iterfind(".//m:cacheField", _NS):
                for k, item in enumerate(field.iterfind("m:sharedItems/*", _NS)):
                    tag = item.tag.split("}")[1]
                    value = item.get("v")
                    out.append(f"item\t{field.get('name')}[{k}]\t{tag}\t{value!r}")
    return out


def _strings(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return [
        "".join(t.text or "" for t in si.iterfind(".//m:t", _NS))
        for si in root.iterfind("m:si", _NS)
    ]


def _sheet_part(z: zipfile.ZipFile, title: str) -> str:
    book = ET.fromstring(z.read("xl/workbook.xml"))
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    rid = next(s.get(rel_ns) for s in book.iterfind(".//m:sheet", _NS) if s.get("name") == title)
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    return "xl/" + target.lstrip("/").removeprefix("xl/")


def _value(c: ET.Element, strings: list[str]) -> tuple[str, object]:
    v = c.find("m:v", _NS)
    t = c.get("t", "n")
    if t == "inlineStr":
        return "s", "".join(x.text or "" for x in c.iterfind(".//m:t", _NS))
    if v is None or v.text is None:
        return "", None
    if t == "s":
        return "s", strings[int(v.text)]
    if t in ("str", "e"):
        return t, v.text
    if t == "b":
        return "b", v.text == "1"
    return "n", float(v.text)
