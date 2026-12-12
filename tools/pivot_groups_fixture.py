"""Write ``tests/captures/pivot_groups.json`` from workbooks Excel saved with grouped pivot fields.

    uv run python tools/pivot_groups_fixture.py OUT --mac DIR [DIR ...] --windows DIR [DIR ...]

The workbooks are pivot tables Excel for Mac and Excel for Windows grouped through their own
commands and refreshed, saved by scripts kept outside this repository; they are not committed, and
the fixture is what they record. Capture ``pivot_groups`` (``capture/pivot_groups_probe.py``,
committed) checks the same rules on chosen values. ``--mac`` folders hold Excel for Mac's saves
(``*.g*.xlsx``); ``--windows`` folders hold Windows jobs' result folders, each workbook under
``artifacts`` (a Windows save of a file the Mac grouped, ``*.wg.xlsx``, keeps the Mac's texts and
is left out). For every cache field Excel grouped by ranges or periods it records the base
field's values (from the cache's records), the grouping (``rangePr``: by, bounds, step, whether
each bound is automatic), the platform whose regional preset wrote the short date, and the texts
Excel wrote (``groupItems``). A date is written as ``{"d": ISO}``.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _value(c: ET.Element) -> Any:
    tag = c.tag.replace(M, "")
    v = c.get("v")
    if tag == "n":
        return float(v or 0)
    if tag == "d":
        return {"d": v}
    return None


def _base_values(z: zipfile.ZipFile, cd: ET.Element, base: int) -> list[Any]:
    fields = cd.findall(f"{M}cacheFields/{M}cacheField")
    shared = list(fields[base].find(f"{M}sharedItems") or [])
    records = ET.fromstring(z.read("xl/pivotCache/pivotCacheRecords1.xml"))
    out = []
    for r in records:
        c = list(r)[base]
        if c.tag.replace(M, "") == "x":
            c = shared[int(c.get("v") or 0)]
        out.append(_value(c))
    return out


def _fields(path: Path, platform: str) -> list[dict[str, Any]]:
    z = zipfile.ZipFile(path)
    cd = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
    out = []
    for cf in cd.findall(f"{M}cacheFields/{M}cacheField"):
        fg = cf.find(f"{M}fieldGroup")
        if fg is None or fg.find(f"{M}rangePr") is None:
            continue
        rp = fg.find(f"{M}rangePr").attrib  # type: ignore[union-attr]
        dates = "groupBy" in rp
        out.append(
            {
                "file": path.name,
                "field": cf.get("name"),
                "platform": platform,
                "values": _base_values(z, cd, int(fg.get("base") or 0)),
                "by": rp.get("groupBy", "range"),
                "start": {"d": rp["startDate"]} if dates else float(rp["startNum"]),
                "end": {"d": rp["endDate"]} if dates else float(rp["endNum"]),
                "auto_start": rp.get("autoStart", "1") != "0",
                "auto_end": rp.get("autoEnd", "1") != "0",
                "interval": float(rp.get("groupInterval", 1)),
                "excel": [x.get("v") for x in fg.find(f"{M}groupItems") or []],
            }
        )
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("out", type=Path)
    parser.add_argument("--mac", type=Path, nargs="+", required=True)
    parser.add_argument("--windows", type=Path, nargs="+", required=True)
    args = parser.parse_args()
    out = args.out
    files = [(p, "mac") for d in args.mac for p in sorted(d.glob("*.g*.xlsx"))]
    files += [
        (p, "windows")
        for d in args.windows
        for p in sorted(d.glob("*/artifacts/*.xlsx"))
        if not p.name.endswith(".wg.xlsx")
    ]
    fields = [f for p, platform in files for f in _fields(p, platform)]
    text = json.dumps({"generator": "tools/pivot_groups_fixture.py", "fields": fields}, indent=1)
    out.write_text(text + "\n", encoding="utf-8")
    print(f"{len(fields)} grouped fields, {dt.date.today()}")


if __name__ == "__main__":
    main()
