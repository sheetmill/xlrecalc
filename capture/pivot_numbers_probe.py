"""``GETPIVOTDATA`` with a number for a group of dates or for a date.

    uv run python -m capture.pivot_numbers_probe job REGION JOB_ID OUT_DIR   # the Windows job
    uv run python -m capture.pivot_numbers_probe read REGION JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_numbers_probe mac REGION                  # drives Excel for Mac

``REGION`` is ``en-US`` or ``de-DE``. The workbooks are those of ``capture/pivot_groups_probe.py``
(dates by days, 7 days, months, quarters and years) and four that Excel for Mac saved for xlio's
capture ``binary_pivots`` (hours, minutes, seconds, and a field of dates not grouped), in
``tests/captures/pivot_number_templates``. ``_file`` writes ``_asked``'s formulas into ``Data!H``,
on Windows a person's keys also point at cells of the table (``=``, then the arrows), and Excel
refreshes the table and saves a copy: the capture has every cell of ``Pivot``, the groups, each
formula's value and the formulas Excel wrote for the cells pointed at.
"""

from __future__ import annotations

import shutil
from pathlib import Path

import xlio

from capture import _cli, german_probe, spanish_probe
from capture import pivot_groups_probe as groups
from capture.pipeline import CAPTURES

TEMPLATES = CAPTURES / "pivot_number_templates"
FIELDS = {
    "g_d": "Days (Date)",
    "g_d7": "Days (Date)",
    "h_d7_fix": "Days (Date)",
    "g_m": "Months (Date)",
    "g_q": "Quarters (Date)",
    "g_y": "Years (Date)",
    "by_hours": "Days (Date)",  # the names the fields had before their files were changed
    "by_minutes": "Days (Date)",
    "by_seconds": "Days (Date)",
    "regroup-dates": "Date",
}
_YEARS = (0, 1, 2, 3, 4, 2022, 2023, 2024, 2025, 2026, 45000)
_DATES = ("DATE(2024,1,1)", "DATE(2024,8,2)", 45292, 45293, '"1/1/2024"', '"2024-01-01"', '"45292"')
_NUMBERS: dict[str, tuple[int | float | str, ...]] = {
    "g_d": (0, 1, 2, 7, 8, 14, 31, 32, 45, 59, 60, 61, 62, 335, 336, 366, 367, 368, *_DATES),
    "g_d7": (0, 1, 2, 7, 8, 46, 47, 48, 112, 113, 44927, 44928, 44934, "DATE(2023,1,1)", *_DATES),
    "h_d7_fix": (0, 1, 2, 3, 13, 14, 15, 16, 17, 45300, 45301, 45307, "DATE(2024,1,9)"),
    "g_m": (0, 1, 2, 3, 6, 11, 12, 13, 14, *_DATES),
    "g_q": (0, 1, 2, 3, 4, 5, 6),
    "g_y": _YEARS,
    "by_hours": (0, 1, 2, 6, 9, 10, 12, 18, 23, 24, 25, 26, 0.5),
    "by_minutes": (0, 1, 2, 30, 31, 59, 60, 61, 62, 0.5),
    "by_seconds": (0, 1, 2, 30, 31, 59, 60, 61, 62, 0.5),
    "regroup-dates": (0, 1, 2, *_DATES),
}
_MORE = (-1, 1.5, 1.9, '"1"', '"01"', '" 1"', "TRUE")
"""Asked of every field: below 0, not whole, a number as text, a logical."""


def _asked(case: str) -> list[str]:
    """``case``'s formulas, from ``Data!H2`` down."""
    field = FIELDS[case]
    asked = [*_NUMBERS[case], *_MORE]
    ends = () if case == "regroup-dates" else ('"<"&Pivot!$F$1', "LEFT(Pivot!$A$4,99)")
    return [f'GETPIVOTDATA("Amount",Pivot!$A$3,"{field}",{x})' for x in (*asked, *ends)]


def _file(case: str, path: Path) -> None:
    if case.startswith("by_"):
        groups.build(case, path, TEMPLATES)  # over the records, which have times
    elif case not in groups.CASES:
        shutil.copyfile(TEMPLATES / f"{case}.xlsx", path)
    spanish_probe.ask(path, _asked(case))


def _extra(case: str, copy: Path) -> list[str]:
    return spanish_probe.answers(case, copy, _asked(case)) + _pointed(case, copy)


def _pointed(case: str, copy: Path) -> list[str]:
    """The formulas Excel wrote in ``Pivot!D`` when keys pointed at the table's cells."""
    with xlio.open(copy) as book:
        cells = [c for c in book["Pivot"].cells() if c.column == 4 and c.formula is not None]
        return [
            f"{case}\tpointed\tD{c.row}\t{c.formula.text}\t{c.value!r}"  # type: ignore[union-attr]
            for c in cells
        ]


def _steps(case: str) -> list[dict[str, object]]:
    """Keys that point at the values of the table's first, second and third lines and its total."""
    left: list[object] = ["=", {"key": "left"}, {"key": "left"}, {"key": "enter"}]
    return [{"op": "press_keys", "select": f"Pivot!D{row}", "keys": left} for row in (4, 5, 6)]


REGIONS = {
    tag: german_probe.Region(
        tag,
        language,
        name,
        {},
        "capture/pivot_numbers_probe.py",
        TEMPLATES,
        _file,
        _extra,
        tuple(FIELDS),
        _steps,
    )
    for tag, language, name in (
        (None, "US English", "pivot_numbers"),
        ("de-DE", "German", "german_pivot_numbers"),
    )
}


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_numbers_probe", __doc__)
    tags = {"en-US": None, "de-DE": "de-DE"}
    mac = _cli.action(actions, "mac", "Excel for Mac's capture, in the region's Excel")
    mac.add_argument("region", choices=tags)
    jobs = _cli.action(actions, "job", "write the region's job")
    jobs.add_argument("region", choices=tags)
    jobs.add_argument("job", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "a job's result as its capture")
    reading.add_argument("region", choices=tags)
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    region = REGIONS[tags[args.region]]
    if args.action == "mac":
        german_probe.mac_pivots(region)
    elif args.action == "job":
        print(german_probe.pivots(args.job, args.out, region))
    else:
        print(german_probe.read(args.job, args.result, region))


if __name__ == "__main__":
    main()
