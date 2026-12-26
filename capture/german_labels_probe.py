"""Label filters of a pivot table in a German Excel: how a criterion is read, which text is tested.

    uv run python -m capture.german_labels_probe job JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.german_labels_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.german_labels_probe mac                   # drives Excel for Mac

The tables are ``capture/pivot_number_format_probe.py``'s: ``num`` (numbers), ``mix`` (numbers,
dates, texts) and ``txt`` (texts that read as numbers), rows Item, each Amount a power of two, so
that the total names the items kept. ``CASES`` puts a label filter into each file; Excel refreshes
the table and saves a copy. In ``MENU`` a person's keys type the criterion into the filter's dialog
instead, on Windows alone. The ``filter`` rows are the criterion as the copy holds it:
``stringValue1`` and ``2``, and the ``val`` of what the filter tests.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

from capture import _cli, german_probe
from capture import pivot_number_format_probe as labels
from capture.pivot_filter_probe import _TABLE, F
from capture.pivot_slicer_probe import _Book

NAME = "german_labels"


def _put(base: str, *asked: tuple[str, ...], **formats: str) -> dict[str, labels.Spec]:
    """Cases ``base_n`` in order: a kind and its one or two texts each."""
    return {
        f"{base}{''.join(formats)}_{k}": (
            base, formats, {}, F("Name", "caption" + kind, *texts, *[None] * (2 - len(texts)))
        )
        for k, (kind, *texts) in enumerate(asked, 1)
    }  # fmt: skip


CASES: dict[str, labels.Spec] = {
    **_put(
        "num",
        ("Equal", "1234,5"), ("Equal", "1.234,5"), ("Equal", "1234.5"), ("Equal", "0,5"),
        ("Equal", "0.5"), ("Equal", "50%"), ("Equal", "12,34%"), ("Equal", "12.34%"),
        ("Equal", "5 €"), ("Equal", "$5"), ("Equal", "1/2"), ("Equal", "1E+6"),
        ("Equal", "*,5"), ("NotEqual", "0,5"), ("NotEqual", "0.5"),
        ("GreaterThan", "0,3"), ("GreaterThan", "0.3"), ("GreaterThan", "1.5"),
        ("GreaterThan", "1.000"), ("GreaterThan", "1,000"), ("LessThan", "0,3"),
        ("LessThanOrEqual", "0,25"), ("Between", "0,2", "0,6"), ("Between", "0.2", "0.6"),
        ("NotBetween", "0,2", "0,6"), ("BeginsWith", "0,"), ("BeginsWith", "0."),
        ("Contains", ","), ("Contains", "."), ("EndsWith", ",5"), ("NotContains", ","),
        ("Contains", "0,333333333333333"),
    ),
    **_put("num", ("Contains", "1.234,50"), ("BeginsWith", "0,5"), ("Equal", "1234,5"),
           pivot="#,##0.00"),
    **_put(
        "mix",
        ("BeginsWith", "01.05"), ("BeginsWith", "5/1"), ("Contains", "."), ("Contains", ","),
        ("Contains", "10:05"), ("EndsWith", "2024"), ("Equal", "1.5.2024"),
        ("Equal", "01.05.2024"), ("Equal", "5/1/2024"), ("Equal", "1/5/2024"),
        ("Equal", "2024-05-01"), ("Equal", "1. Mai 2024"), ("Equal", "45700,25"),
        ("NotEqual", "1.5.2024"), ("GreaterThan", "1.6.2024"), ("GreaterThan", "6/1/2024"),
        ("LessThan", "20.11.2024"), ("Between", "1.1.2024", "31.12.2024"),
        ("Between", "1/1/2024", "12/31/2024"), ("Equal", "9.12.2026 10:05"),
        ("Equal", "TRUE"), ("Equal", "WAHR"), ("Contains", "RU"), ("Contains", "AH"),
    ),
    **_put(
        "txt",
        ("Equal", "7"), ("Equal", "7,0"), ("Equal", "7.0"), ("Equal", "183"), ("Equal", "1.7.1900"),
        ("Equal", "700%"), ("GreaterThan", "0,5"), ("GreaterThan", "0.5"), ("NotEqual", "7,0"),
    ),
    "num_val_comma": ("num", {}, {}, F("Name", "captionGreaterThan", "0,3", None, val="0.3")),
    "num_val_point": ("num", {}, {}, F("Name", "captionGreaterThan", "0.3", None, val="0,3")),
    "num_listed_comma": ("num", {}, {}, F("Name", "captionEqual", "0,5", listed=True)),
    "num_listed_point": ("num", {}, {}, F("Name", "captionEqual", "0.5", listed=True)),
}  # fmt: skip
MENU: dict[str, tuple[str, ...]] = {
    "menu_gt": ("num", "GreaterThan", "0,3"),
    "menu_gt_point": ("num", "GreaterThan", "0.3"),
    "menu_eq": ("num", "Equal", "1.234,5"),
    "menu_between": ("num", "Between", "0,2", "0,6"),
    "menu_date": ("mix", "GreaterThan", "1.6.2024"),
}
_KEYS = {"Equal": "E", "GreaterThan": "G", "Between": "W"}


def _file(case: str, path: Path) -> None:
    if case in MENU:
        shutil.copyfile(labels.TEMPLATES / f"{MENU[case][0]}.xlsx", path)
    else:
        labels.write(CASES[case], path)


def _extra(case: str, copy: Path) -> list[str]:
    """The filter the copy holds."""
    text = _Book(copy).get(_TABLE)
    found = re.search(r"<filters.*?</filters>", text[text.index("pivotTableStyleInfo") :], re.S)
    held = found[0] if found else ""
    strings = re.findall(r'stringValue[12]="([^"]*)"', held)
    tested = re.findall(r'<(?:customFilter|filter)\b[^>]*\bval="([^"]*)"', held)
    return [f"{case}\tfilter\t\t\t{(strings, tested)!r}"]


def _steps(case: str) -> list[dict[str, object]]:
    """The keys that open the Row Labels cell's menu, Label Filters and the kind's dialog."""
    if case not in MENU:
        return []
    _, kind, *texts = MENU[case]
    wait = {"wait": 1}
    keys = [{"chord": ["alt", "down"]}, wait, "L", wait, _KEYS[kind], wait, wait, texts[0]]
    if len(texts) > 1:
        keys += [{"key": "tab"}, texts[1]]
    return [{"op": "press_keys", "id": case, "sheet": "Pivot", "select": "A3",
             "keys": [*keys, wait, {"key": "enter"}, wait]}]  # fmt: skip


def _region(cases: tuple[str, ...]) -> german_probe.Region:
    generator = "capture/german_labels_probe.py"
    return german_probe.Region(
        "de-DE", "German", NAME, {}, generator, labels.TEMPLATES, _file, _extra, cases, _steps
    )


WINDOWS = _region((*CASES, *MENU))
MAC = _region(tuple(CASES))


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.german_labels_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's capture, in a German Excel")
    jobs = _cli.action(actions, "job", "write the Windows job")
    jobs.add_argument("job", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "the job's result as its capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        german_probe.mac_pivots(MAC)
    elif args.action == "job":
        print(german_probe.pivots(args.job, args.out, WINDOWS))
    else:
        print(german_probe.read(args.job, args.result, WINDOWS))


if __name__ == "__main__":
    main()
