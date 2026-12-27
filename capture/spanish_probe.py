"""Pivot tables in a Spanish and in a Mexican Excel: their labels, the order of names, GETPIVOTDATA.

    uv run python -m capture.spanish_probe bases JOB_ID OUT_DIR           # Windows, en-US: names
    uv run python -m capture.spanish_probe templates RESULT_DIR           # its copies, stripped
    uv run python -m capture.spanish_probe pivots REGION JOB_ID OUT_DIR   # Windows: refreshed
    uv run python -m capture.spanish_probe read REGION JOB_DIR RESULT_DIR # that job's capture
    uv run python -m capture.spanish_probe mac REGION                     # drives Excel for Mac

``REGION`` is ``es-ES`` or ``es-MX``. As ``capture/german_probe.py``: the workbooks of
``capture/pivot_groups_probe.py`` refreshed in an Excel of the region, and a table for each list of
``NAMES``, its field sorted ascending. Each workbook also holds ``GETPIVOTDATA`` formulas beside
its data (``_asked``: the grouped or listed field's item by a label, Spanish and English), which
Excel computes from the refreshed table; the capture's ``get`` rows are their values.
"""

from __future__ import annotations

import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import xlio

from capture import _cli, german_probe
from capture.pipeline import CAPTURES
from capture.pivot_probe import _sheet_part, _strings, _value

NAMES = {
    "meses": "mayo zebra enero marzo abeja diciembre",
    "mes": "may zebra ene mar dic oct",
    "mes_sep": "sep zebra ene dic",
    "mes_sept": "sept zebra ene dic",
    "dias": "domingo zebra miércoles lunes abeja sábado",
    "dia_dos": "do zebra mi lu sá vi",
    "dia_tres": "dom zebra mié lun sáb vie",
    "months": "May zebra January March apple December",
    "day_en": "Sun zebra Wed Mon Sat Fri",
    "enes": "nube ñandú nzz oso ola nandú",
    "letras": "calle chico czar cosa llama luz lobo mano",
    "acentos": "papá papa más mas masa él el",
}
_MONTHS = ("ene", "Ene", "ene.", "enero", "Jan", "January", "feb", "sep", "sept", "dic", 1.0)
_DAYS = (
    "01-ene", "1-ene", "01 ene", "1 ene", "01-Jan", "1-Jan", "ene-01", "28-feb", "28-Feb", "1/1",
)  # fmt: skip
_GROUPS: dict[str, tuple[str | float, ...]] = {
    "g_d": _DAYS,
    "g_m": _MONTHS,
    "g_q": ("Trim.1", "Trim1", "T1", "Qtr1", "Trim 1", "Trimestre1", "1T", 1.0),
    "g_y": ("2023", 2023.0),
}
_FIELDS = {
    "g_d": "Days (Date)",
    "g_m": "Months (Date)",
    "g_q": "Quarters (Date)",
    "g_y": "Years (Date)",
}
_COLUMN = 8  # H, right of the records


def _asked(case: str) -> list[str]:
    """``case``'s formulas, from ``Data!H2`` down."""
    asked: list[str | float]
    if case in NAMES:
        names = NAMES[case].split()
        field, asked = "Name", [*names, names[0].upper()]
    else:
        field, asked = _FIELDS.get(case, ""), list(_GROUPS.get(case, ()))
    texts = [f'"{x}"' if isinstance(x, str) else repr(int(x)) for x in asked]
    return [f'GETPIVOTDATA("Amount",Pivot!$A$3,"{field}",{x})' for x in texts]


def _file(case: str, path: Path) -> None:
    """The workbook with ``case``'s formulas beside its data."""
    ask(path, _asked(case))


def ask(path: Path, asked: list[str]) -> None:
    """Write formulas into the workbook's ``Data!H``, from row 2 down."""
    if not asked:
        return
    edits = {(k, _COLUMN): xlio.CellEdit(text, None) for k, text in enumerate(asked, 2)}
    made = path.with_suffix(".asked.xlsx")
    xlio.patch(path, made, cells={"Data": edits})
    shutil.move(made, path)


def _extra(case: str, copy: Path) -> list[str]:
    return answers(case, copy, _asked(case))


def answers(case: str, copy: Path, asked: list[str]) -> list[str]:
    """What each formula gives in the saved copy."""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Data")))
    held = {c.get("r"): c for c in root.iterfind(".//m:sheetData/m:row/m:c", ns)}
    out = []
    for k, text in enumerate(asked, 2):
        kind, value = _value(held[f"H{k}"], strings)
        out.append(f"{case}\tget\t{text}\t{kind}\t{value!r}")
    return out


REGIONS = {
    tag: german_probe.Region(
        tag,
        language,
        f"{language.lower()}_pivot",
        NAMES,
        "capture/spanish_probe.py",
        CAPTURES / "spanish_pivot_templates",
        _file,
        _extra,
    )
    for tag, language in (("es-ES", "Spanish"), ("es-MX", "Mexican"))
}


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.spanish_probe", __doc__)
    mac = _cli.action(actions, "mac", "Excel for Mac's captures, in the region's Excel")
    mac.add_argument("region", choices=REGIONS)
    base = _cli.action(actions, "bases", "write the en-US job that builds the name tables")
    base.add_argument("job", metavar="JOB")
    base.add_argument("out", type=Path, metavar="OUT")
    making = _cli.action(actions, "templates", "the bases job's copies as the templates")
    making.add_argument("result", type=Path, metavar="RESULT")
    jobs = _cli.action(actions, "pivots", "write the region's job that refreshes the tables")
    jobs.add_argument("region", choices=REGIONS)
    jobs.add_argument("job", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "a region's job's result as its capture")
    reading.add_argument("region", choices=REGIONS)
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        german_probe.mac_pivots(REGIONS[args.region])
    elif args.action == "bases":
        print(german_probe.bases(args.job, args.out, REGIONS["es-ES"]))
    elif args.action == "templates":
        german_probe.templates(args.result, REGIONS["es-ES"])
    elif args.action == "pivots":
        print(german_probe.pivots(args.job, args.out, REGIONS[args.region]))
    else:
        print(german_probe.read(args.job, args.result, REGIONS[args.region]))


if __name__ == "__main__":
    main()
