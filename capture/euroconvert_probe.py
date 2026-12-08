"""``EUROCONVERT`` entered with Excel for Windows' Euro Currency Tools add-in loaded.

Its Windows job (``capture/job.py write euroconvert_typed``) names the add-in (the manifest's
``addins``, a field of the job format's version after the one ``capture/job.py`` cites), opens the
empty workbook this writes, sets each case of ``capture/suites.py``'s ``euroconvert_family`` in
column A through ``Range.Formula2`` (as the formula bar enters it, so that Excel binds the call to
the add-in and stores it as ``[1]!EUROCONVERT(...)``), calculates and saves a copy. ``rows`` reads
each cell's stored formula, type and value from the copy, and the external link's target.
Written in a file without the add-in's workbook, the same calls are ``#NAME?``
(``windows/euroconvert_family``). Excel for Mac has no such add-in.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl

NAME = "euroconvert_typed"
HEADER = "# columns: kind, where, stored formula or target, type, value (Python repr)"
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def formulas() -> list[str]:
    """The cases, in the formula bar's form."""
    from capture.suites import euroconvert_family

    return ["=" + case.formula for case in euroconvert_family()]


def build(path: Path) -> None:
    """An empty workbook: the job enters the formulas."""
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.save(path)


def job_steps() -> list[dict[str, object]]:
    """Open, set every formula from A1 down, calculate, save a copy."""
    return [
        {"op": "open"},
        {"op": "set_text", "range": "Sheet1!A1", "text": [[f] for f in formulas()]},
        {"op": "calculate", "kind": "full"},
        {"op": "save_as", "name": f"{NAME}.saved.xlsx", "format": "xlsx"},
    ]


def rows(copy: Path) -> list[str]:
    """Each formula cell (``cell``), then each external link's target (``link``)."""
    out: list[str] = []
    with zipfile.ZipFile(copy) as z:
        root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            f = c.find("m:f", _NS)
            v = c.find("m:v", _NS)
            if f is None:
                continue
            t = c.get("t", "n")
            text = v.text if v is not None and v.text is not None else ""
            value: object = float(text) if t == "n" else text == "1" if t == "b" else text
            out.append(f"cell\t{c.get('r')}\t{f.text!r}\t{t}\t{value!r}")
        for name in sorted(
            n for n in z.namelist() if re.fullmatch(r"xl/externalLinks/_rels/.*\.rels", n)
        ):
            rels = ET.fromstring(z.read(name))
            for rel in rels:
                target = rel.get("Target", "")
                out.append(f"link\t{name.rsplit('/', 1)[1]}\t{target.rsplit(chr(92), 1)[-1]!r}\t\t")
    return out
