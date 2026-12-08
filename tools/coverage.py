"""The coverage matrix: every Excel worksheet function, its status here, and its evidence.

Joins the function registry, Excel's function list (``capture/functions_list.py``) and the
capture suites (``tests/captures``): for each function its category, status (implemented,
partial, absent), the note on what a partial one lacks, how many captured rows call it, how
many of those match Excel (exactly or within the function's declared tolerance) or are listed
deviations, and its tolerance. A row counts for every function its formula calls. The page is
the same on every platform: whether a matching row is exact or within its tolerance depends on
the platform's math library, so the page does not split them.

    uv run python tools/coverage.py            # print the matrix
    uv run python tools/coverage.py --write    # write docs/coverage.md

``tests/test_coverage.py`` fails when ``docs/coverage.md`` is out of date. Run from the
repository root: the matrix needs the captures and the capture tests, which are not in the
package.
"""

from __future__ import annotations

import collections
import sys
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from capture.functions_list import FUNCTIONS  # noqa: E402
from tests.captures import load  # noqa: E402
from tests.test_captures import (  # noqa: E402
    _CALL,
    KNOWN_DEVIATIONS,
    SUITES,
    compared,
    computed,
    relative,
    same,
    tolerance,
    within,
    within_relative,
)

from xlrecalc._functions import SPECS  # noqa: E402

OUTPUT = ROOT / "docs" / "coverage.md"
_PREFIXES = ("_XLFN._XLWS.", "_XLFN.")


def display(name: str) -> str:
    """A registry name as the formula bar shows it: no ``_xlfn.`` prefix."""
    upper = name.upper()
    for prefix in _PREFIXES:
        if upper.startswith(prefix):
            return upper[len(prefix) :]
    return upper


@dataclass
class Evidence:
    rows: int = 0
    match: int = 0
    listed: int = 0


def evidence() -> dict[str, Evidence]:
    """Per function (formula-bar name), the captured rows that call it and how they fare."""
    found: dict[str, Evidence] = collections.defaultdict(Evidence)
    registered = {display(n) for n in SPECS}
    for name in SUITES:
        suite = load(name)
        for row, (_, got) in zip(suite.rows, computed(name), strict=True):
            if not compared(name, row):
                continue
            called = {display(n) for n in _CALL.findall(row.formula)} & registered
            if not called:
                continue
            if (name, row.case) in KNOWN_DEVIATIONS:  # first: a random row may match by chance
                outcome = "listed"
            elif (
                same(got, row.expected)
                or within(got, row.expected, tolerance(row.formula))
                or within_relative(got, row.expected, relative(row.formula))
            ):
                outcome = "match"
            else:
                outcome = ""
            for fn in called:
                e = found[fn]
                e.rows += 1
                if outcome:
                    setattr(e, outcome, getattr(e, outcome) + 1)
    _dynamic_evidence(found)
    _lambda_evidence(found)
    return found


def _lambda_evidence(found: dict[str, Evidence]) -> None:
    """``LAMBDA`` and its helpers (captures ``lambda_*``): a typed formula is a row, exact when
    every cell of its result matches Excel."""
    from tests.test_lambda import formula_outcomes

    for _suite, text, outcome in formula_outcomes():
        for fn in {display(n) for n in _CALL.findall(text) if n.upper() in SPECS}:
            ev = found[fn]
            ev.rows += 1
            if outcome in ("match", "listed"):
                setattr(ev, outcome, getattr(ev, outcome) + 1)


def _dynamic_evidence(found: dict[str, Evidence]) -> None:
    """The functions that make arrays (captures ``dyn_*``): a case is a row, exact when every
    cell of its result and its readers matches Excel."""
    from tests import test_dynamic_arrays as dyn

    for suite in dyn.SUITES:
        e = dyn.engine_for(suite)
        rich = dyn._rich_errors(suite)
        rows = dyn._rows(suite)
        cells = {r[1]: r for r in rows if r[0] == "cell"}
        for _, kind, where, text in (r for r in rows if r[0] == "input"):
            if kind not in ("dynamic", "legacy") or dyn._cell(where)[1] != 2:
                continue
            case = dyn._case(where)
            names = {n for n in _CALL.findall(text) if n.upper() in SPECS}  # not a bare new name
            called = {display(n) for n in names}
            if not called:
                continue
            mine = [a for a in cells if dyn._cell(a)[1] < 27 and dyn._case(a) == case]
            # a random draw is tested by its properties, as a _RANDOM row is, not by its value: it
            # counts as listed, so a draw that equals Excel's by chance cannot change the page
            if (suite, case) in dyn.RANDOM_CASES or any((suite, a) in dyn.KNOWN for a in mine):
                outcome = "listed"
            else:
                ok = True
                for a in mine:
                    r, c = dyn._cell(a)
                    want = dyn.expected(cells[a], rich)
                    got = e.get(0, r - 1, c - 1)
                    ok = ok and (got is dyn.BLANK if want is None else same(got, want))
                outcome = "match" if ok else ""
            for fn in called:
                ev = found[fn]
                ev.rows += 1
                if outcome:
                    setattr(ev, outcome, getattr(ev, outcome) + 1)


def _declared(spec: object) -> str:
    """The tolerances a function declares: units in the last place, relative, or both."""
    ulps, rel = getattr(spec, "ulps", 0), getattr(spec, "rel", 0.0)
    relative = f"{rel:g} relative" + (ITERATIVE if rel >= 1e-10 else "")
    parts = ([f"{ulps} ulps"] if ulps else []) + ([relative] if rel else [])
    return ", ".join(parts)


ITERATIVE = " (iterative: Excel's own stopping tolerance)"
RANDOM = frozenset({"RAND", "RANDBETWEEN", "RANDARRAY"})
CLASSES = (
    ("exact", "every captured row bit for bit"),
    ("last bits", "within the few units in the last place the row states"),
    ("relative tolerance", "within the relative tolerance the row states, and why"),
    ("non-deterministic", "random draws, tested by their properties"),
    ("partial", "the cases the note names are reported, not computed"),
    (
        "needs an override",
        "computed only through `Functions.override`: it needs something outside the workbook",
    ),
    ("not implemented", "reported, not computed; `Functions.override` can supply it"),
)


_ETS = (
    "how Excel chooses the smoothing parameters is not known, and every result rests on them; "
    "`Functions.override` can supply it"
)
ABSENT_NOTES = {
    "FORECAST.ETS": _ETS,
    "FORECAST.ETS.CONFINT": _ETS,
    "FORECAST.ETS.SEASONALITY": "how Excel detects a season is not known; `Functions.override` "
    "can supply it",
    "FORECAST.ETS.STAT": _ETS,
}
"""Why a function without an implementation has none, where that is more than not yet."""


def fidelity(name: str, spec: object | None) -> str:
    """The function's fidelity class (``CLASSES``)."""
    from xlrecalc._custom import PROVIDERS

    if spec is None:
        return "needs an override" if name in PROVIDERS else "not implemented"
    if getattr(spec, "status", "") != "implemented":
        return "partial"
    if name in RANDOM:
        return "non-deterministic"
    if getattr(spec, "rel", 0.0):
        return "relative tolerance"
    if getattr(spec, "ulps", 0):
        return "last bits"
    return "exact"


def matrix() -> str:
    """The matrix as a Markdown page."""
    specs = {display(n): s for n, s in SPECS.items()}
    names = sorted(set(FUNCTIONS) | set(specs))
    found = evidence()
    counts = collections.Counter(specs[n].status if n in specs else "absent" for n in names)
    lines = [
        "# Function coverage",
        "",
        "Every worksheet function Excel has, whether this package computes it, and the",
        "evidence: captured rows that call the function (a row counts for every function in",
        "its formula), how many match Excel, exactly or within the function's declared",
        "tolerance (in units in the last place, or relative for the iterative functions, the",
        "regression functions `LINEST`, `LOGEST`, `TREND` and `GROWTH`, and the beta, gamma,",
        "chi-squared, F and t distributions), and how many are listed",
        "deviations with their reasons (`QUIRKS.md`, `tests/test_captures.py`,",
        "`tests/test_dynamic_arrays.py`). A random draw counts as listed: it is tested by its",
        "properties, not its value, so a draw that equals Excel's by chance is never counted",
        "as matching. Whether a matching row is exact or within its tolerance depends on the",
        "platform's math library, so the page counts them together and is the same on every",
        "platform.",
        "",
        f"{counts['implemented']} implemented, {counts['partial']} partial, "
        f"{counts['absent']} absent.",
        "",
        "Each function's fidelity class:",
        "",
        "| class | functions | what it means |",
        "|---|---:|---|",
    ]
    classes = collections.Counter(fidelity(n, specs.get(n)) for n in names)
    lines += [f"| {c} | {classes[c]} | {meaning} |" for c, meaning in CLASSES]
    lines += [
        "",
        "| function | category | status | class | rows | match | listed | tolerance | note |",
        "|---|---|---|---|---:|---:|---:|---|---|",
    ]
    for n in names:
        spec = specs.get(n)
        e = found.get(n, Evidence())
        if spec is None:
            note = ABSENT_NOTES.get(n, "")
            lines.append(f"| `{n}` | | absent | {fidelity(n, None)} | | | | | {note} |")
            continue
        lines.append(
            f"| `{n}` | {spec.category} | {spec.status} | {fidelity(n, spec)} | {e.rows} | "
            f"{e.match} | {e.listed} | {_declared(spec)} | {spec.note} |"
        )
    return "\n".join(lines) + "\n"


def main() -> None:
    text = matrix()
    if "--write" in sys.argv[1:]:
        OUTPUT.write_text(text, encoding="utf-8")
    else:
        sys.stdout.write(text)


if __name__ == "__main__":
    main()
