"""Memory the engine's reverse lookups keep, on generated workbooks that need much of it.

    uv run python bench/index_memory.py shapes N
    uv run python bench/index_memory.py arrays N

Runs in the package's own environment from the repository root; the workbooks are built in a
temporary folder with openpyxl. Prints one JSON line: the bytes kept (``sys.getsizeof`` of every
object reached, each counted once) and, to set them against, what Python holds in all for the
loaded and recalculated workbook (``tracemalloc``).

- ``shapes``: N formulas of N different shapes, ``=SUM($A$1:$CV$2)``, ``=SUM($A$1:$CV$3)`` and so
  on, all reading the same 100 columns; one cell of each column is then set and the workbook
  recalculated, so the list of what a change can reach (ARCHITECTURE.md §6.1) is made for every
  column, each with all N formulas in it. Workbooks whose formulas repeat down a column, or read a
  few columns each, keep far less.
- ``arrays``: N one-cell array formulas in column B and N formulas reading a range over each, so
  that the array ranges are put in column buckets (ARCHITECTURE.md §7.1).
"""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
import tracemalloc
from collections.abc import Iterable
from pathlib import Path

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

import xlrecalc

COLUMNS = 100


def build(kind: str, n: int, path: Path) -> None:
    """The workbook of ``kind`` with N formulas (N arrays and their readers)."""
    book = openpyxl.Workbook()
    sheet = book.active
    if kind == "shapes":
        for column in range(1, COLUMNS + 1):
            sheet.cell(1, column, column)
        for i in range(n):
            sheet.cell(i + 1, COLUMNS + 2, f"=SUM($A$1:$CV${i + 2})")
    else:
        for row in range(1, n + 1):
            sheet.cell(row, 1, row)
            sheet.cell(row, 2).value = ArrayFormula(f"B{row}", f"=A{row}*2")
            sheet.cell(row, 3, f"=SUM(A{row}:B{row})")
    book.save(path)


def size(roots: Iterable[object], known: set[int]) -> int:
    """Bytes of the objects reached from ``roots``, each once, those in ``known`` left out."""
    seen, total, todo = set(known), 0, list(roots)
    while todo:
        item = todo.pop()
        if id(item) in seen:
            continue
        seen.add(id(item))
        total += sys.getsizeof(item)
        if isinstance(item, dict):
            todo += [*item.keys(), *item.values()]
        elif isinstance(item, (list, tuple, set)):
            todo += item
    return total


def main() -> None:
    """Build the workbook, recalculate it, and print what the lookups keep."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("kind", choices=["shapes", "arrays"])
    parser.add_argument("n", type=int)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "book.xlsx"
        build(args.kind, args.n, path)
        tracemalloc.start()
        book = xlrecalc.load(path)
        book.recalculate()
        before = tracemalloc.get_traced_memory()[0]
        for column in range(1, COLUMNS + 1 if args.kind == "shapes" else 2):
            letters = openpyxl.utils.get_column_letter(column)
            book.set(f"Sheet!{letters}1", 0.5)
            book.recalculate()
        after = tracemalloc.get_traced_memory()[0]
    engine = book._engine
    index = engine.index()
    known = {id(edge) for edge in index.edges}
    lists = size([index.offset_columns, index.edge_columns, index._reached], known)
    buckets = size(engine._anchor_grid.values(), set())
    out = {
        "kind": args.kind,
        "n": args.n,
        "version": xlrecalc.__version__,
        "python": sys.version.split()[0],
        "columns_listed": len(index._reached),
        "entries": sum(len(offsets) + len(ranges) for offsets, ranges in index._reached.values()),
        "lists_mb": round(lists / 1e6, 2),
        "buckets_mb": round(buckets / 1e6, 2),
        "held_before_edits_mb": round(before / 1e6, 2),
        "held_after_edits_mb": round(after / 1e6, 2),
    }
    print(json.dumps(out))


if __name__ == "__main__":
    main()
