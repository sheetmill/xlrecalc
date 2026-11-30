"""Timings of single costs on generated workbooks, best of R rounds.

    uv run python bench/speed_items.py countif N [--rounds R]
    uv run python bench/speed_items.py tall N [--rounds R]
    uv run python bench/speed_items.py applies N [--rounds R]

Runs in the package's own environment from the repository root; the workbooks are built in a
temporary folder with openpyxl (``tall`` and ``applies`` through the API only).

- ``countif``: column A holds N numbers, column B ``=COUNTIF($A$1:$A$N,Ai)`` on each row: loaded
  with every formula computed (``recalc_on_load="always"``) and recalculated in full. Each formula
  compares the whole column, so the time grows with N squared; what a change to the comparison of
  two numbers shows is the cost of each.
- ``tall``: ``=SEQUENCE(2N)`` set in B1 and computed, then N ``=SEQUENCE(1,3)`` set below it in
  column B, every other row, and computed: each cell set below the tall array looks for the
  dynamic arrays whose range holds it.
- ``applies``: a conditional format ``COUNTIF($B$1:$B$N,B1)>1`` over B1:BN, asked for every
  cell, cell by cell (``applies``) and at once (``applies_many``), the column's values given by
  a resolver.

To compare two commits, run each with the other's ``src`` on ``PYTHONPATH``, alternating, so
that the machine's load weighs on both alike.
"""

from __future__ import annotations

import argparse
import tempfile
import time
from collections.abc import Callable
from pathlib import Path

import xlrecalc


def best(run: Callable[[], object], rounds: int) -> float:
    """The shortest wall-clock time of ``rounds`` runs."""
    times = []
    for _ in range(rounds):
        start = time.perf_counter()
        run()
        times.append(time.perf_counter() - start)
    return min(times)


Runs = dict[str, Callable[[], object]]


def countif(n: int, folder: Path) -> Runs:
    """N numbers and a COUNTIF of each against the column."""
    import openpyxl

    path = folder / "countif.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    for i in range(1, n + 1):
        ws.cell(i, 1, (i * 7919) % 97 + 0.5 * (i % 3))
        ws.cell(i, 2, f"=COUNTIF($A$1:$A${n},A{i})")
    wb.save(path)

    def run() -> object:
        book = xlrecalc.load(path, recalc_on_load="always")
        book.recalculate(full=True)
        return book.value(f"Sheet!B{n}")

    return {"load and recalculate": run}


def tall(n: int, folder: Path) -> Runs:
    """One array 2N rows tall, then N short ones set below it in its column."""
    import openpyxl

    path = folder / "base.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(path)

    def run() -> object:
        book = xlrecalc.load(path)
        book.set_formula("Sheet!B1", f"=SEQUENCE({2 * n})")
        book.recalculate()
        for i in range(n):
            book.set_formula(f"Sheet!B{2 * n + 2 * i + 2}", "=SEQUENCE(1,3)")
        book.recalculate()
        return book.value(f"Sheet!B{2 * n}")

    return {"set and recalculate": run}


def applies(n: int, folder: Path) -> Runs:
    """A duplicates-style rule over N cells, cell by cell and at once."""
    del folder
    rule = xlrecalc.ConditionalFormula.parse(f"=COUNTIF($B$1:$B${n},B1)>1", sqref=f"B1:B{n}")
    column = [[float(i % (n // 2 or 1))] for i in range(n)]
    cells = [f"B{i}" for i in range(1, n + 1)]

    def resolve(ref: xlrecalc.Reference) -> object:
        return [row[:1] for row in column[ref.first_row - 1 : ref.last_row]]

    assert [rule.applies(c, resolver=resolve) for c in cells[:50]] == rule.applies_many(
        cells[:50], resolver=resolve
    )
    return {
        "applies, cell by cell": lambda: [rule.applies(c, resolver=resolve) for c in cells],
        "applies_many": lambda: rule.applies_many(cells, resolver=resolve),
    }


SHAPES = {"countif": countif, "tall": tall, "applies": applies}


def main() -> None:
    """Time the shape asked for."""
    parser = argparse.ArgumentParser(
        prog="bench/speed_items.py", description=__doc__.split("\n")[0]
    )
    parser.add_argument("shape", choices=sorted(SHAPES))
    parser.add_argument("n", type=int)
    parser.add_argument("--rounds", type=int, default=3)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        for label, run in SHAPES[args.shape](args.n, Path(tmp)).items():
            seconds = best(run, args.rounds)
            print(f"{args.shape} n={args.n}, {label}: best of {args.rounds} {seconds:.3f} s")


if __name__ == "__main__":
    main()
