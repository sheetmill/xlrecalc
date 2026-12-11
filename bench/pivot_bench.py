"""``xlrecalc.pivot.compute`` on a wide table, most of whose cells are empty.

    uv run python bench/pivot_bench.py ROWS COLUMNS RECORDS [FUNCTION ...]   # default: sum

Builds a table of ROWS items by COLUMNS items over RECORDS random records (every item has one, so
RECORDS is at least ROWS) and prints the time ``compute`` takes, the process's peak resident
memory, and how many values the result holds.
"""

import random
import resource
import sys
import time

from xlrecalc import pivot


def main() -> None:
    """One table, timed once."""
    rows, columns, records = map(int, sys.argv[1:4])
    records, pick = max(rows, records), random.Random(1)
    source = {
        "R": [f"r{k % rows:05}" for k in range(records)],
        "C": [f"c{k if k < columns else pick.randrange(columns):05}" for k in range(records)],
        "V": [pick.randrange(1000) / 10 for _ in range(records)],
    }
    values = [pivot.DataField("V", f) for f in sys.argv[4:] or ["sum"]]  # type: ignore[arg-type]
    start = time.perf_counter()
    result = pivot.compute(source, rows=["R"], columns=["C"], values=values, order="build")
    seconds = time.perf_counter() - start
    peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / (
        1 << 20 if sys.platform == "darwin" else 1 << 10
    )
    print(
        f"{len(result.row_lines):,} x {len(result.column_lines):,} lines, {records:,} records: "
        f"{seconds:.2f} s, {peak:.0f} MB, {len(result.values):,} values"
    )


if __name__ == "__main__":
    main()
