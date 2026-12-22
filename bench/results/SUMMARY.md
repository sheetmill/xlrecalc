# Benchmark summary

Machine: Apple M4 Pro, 24 GB. Every row in the tables below ran on CPython 3.11.18, the
package's own Python, each in a fresh process: the package's runners in its environment, the
compact prototype with the standard library alone, and the other engines (pycel 1.0b30, formulas
1.3.4, xlcalculator 0.5.0) in a temporary environment holding only them and openpyxl 3.1.5. Raw
output: `current_py311.jsonl` (the package's rows) and `baseline_py311.jsonl` (the prototype, the
other engines, and the package before the store changes of "Memory and speed of the store"
below).

Workbook: N data rows, 3N+3 formulas. Columns: A constants; B `=A*2`; C running total `=C(r-1)+B(r)`;
D `=SUM(A r:A r+9)` sliding window; F1..F3 `=SUM(...)` over whole columns.

```bash
cd bench && uv sync
uv run python gen.py 1000 10000 100000 1000000   # data/bench_<N>.xlsx and .pkl
cd ..                                            # the package's runners, from the repository root
uv run python bench/engine_bench.py 10000 [--xlsx]
uv run python bench/memory_breakdown.py 1000000 [--xlsx]
cd bench                                         # the prototype and the other engines, on 3.11
uv run --no-project --python 3.11 python proto_compact.py 10000
uv run --no-project --python 3.11 --with pycel==1.0b30 --with formulas==1.3.4 \
    --with xlcalculator==0.5.0 --with openpyxl==3.1.5 python run_other_engine.py pycel 10000
```

Each runner prints one JSON line with timings and the process's memory (`rss.py`: on macOS
the physical footprint, what Activity Monitor shows, as resident memory alone drops whenever the
system compresses pages) at the same points: at the start, after reading the pickled table (for the runners that start from
it), after loading, and the peak. The compact prototype is an upper bound, not a forecast: a
restricted grammar (references, ranges, `+ - * /`, `SUM`), one sheet, no errors or coercion. The
engine, the prototype and pycel compute the same values, Excel's plain left-to-right sums;
formulas sums with compensation (996035.662 against 996035.6619999994).

"Full" = load + evaluate everything. "A1" = change A1 (dirties the whole C chain + summaries).
"Alast" = change A in the last row (15 dependents). Peak = the process's largest footprint.
The engine reads either the pickled table (as the prototype) or openpyxl's xlsx file (as the
other engines). The engine's rows in these tables were measured with xlrecalc 0.2.0, whose xlsx
reader was then its own; xlio now holds it (see "Reading workbooks").

## 10k rows (30,003 formulas)

| engine | full | re-eval A1 | re-eval Alast | peak |
|---|---|---|---|---|
| pycel, xlsx | 4.61 s | 0.06 s | – | 437 MB |
| formulas, xlsx | 24.2 s | 8.0 s | – | 1,855 MB |
| xlcalculator, xlsx (1k rows) | 11.8 s | 11.7 s | – | 1,743 MB |
| compact prototype, pickle | 0.10 s | 0.09 s | 0.01 s | 23 MB |
| xlrecalc, pickle | 0.18 s | 0.04 s | 0.01 s | 31 MB |
| xlrecalc, xlsx | 0.26 s | 0.04 s | 0.01 s | 31 MB |

## 100k rows (300,003 formulas)

| engine | full | re-eval A1 | re-eval Alast | peak |
|---|---|---|---|---|
| pycel, xlsx | 45.4 s | 0.75 s | – | 3,920 MB |
| compact prototype, pickle | 1.22 s | 1.02 s | 0.06 s | 139 MB |
| xlrecalc, pickle | 1.99 s | 0.42 s | 0.07 s | 138 MB |
| xlrecalc, xlsx | 2.69 s | 0.42 s | 0.07 s | 128 MB |

formulas and xlcalculator were not run at this size (their memory extrapolates to more than
15 GB).

## 1M rows (3,000,003 formulas)

| engine | load | eval | re-eval A1 | re-eval Alast | memory the load adds | peak |
|---|---|---|---|---|---|---|
| compact prototype, pickle | 5.65 s | 8.23 s | 11.3 s | 0.92 s | 513 MB | 1,297 MB |
| xlrecalc, pickle | 7.83 s | 13.6 s | 4.99 s | 0.95 s | 486 MB | 1,400 MB |
| xlrecalc, xlsx | 17.2 s | 13.8 s | 5.09 s | 1.01 s | 608 MB | 1,278 MB |

"Memory the load adds" is the footprint after loading less the footprint before it:
after reading the pickled table for the pickle rows (the table, 420 MB, is still held at both
points), at the start for the xlsx row. Peak includes the table for the pickle rows. Computing
the dirty set of "change A1" takes 0.14 ms (1,000,005 cells as 4 runs) against the compact
prototype's 7.58 s; building the dependency index once takes 0.4 s. The engine evaluates
Excel's semantics (coercion, errors, references, snapping), which the prototype does not.

**Where the memory goes** (`memory_breakdown.py 1000000`, traced by `tracemalloc`; each
structure with every object inside it, each object counted once; Python's own
allocations, so below the footprint, which also holds memory freed but not returned to the
system):

| structure | after load | after the full recalculation |
|---|---|---|
| cell values (`Sheet.values`) | 98 MB | 391 MB |
| template id per formula cell (`Sheet.templates`, typed arrays per column) | 12 MB | 12 MB |
| occupied rows per column (`Sheet.columns`, typed arrays) | 16 MB | 16 MB |
| formula rows per column (`Sheet.formula_columns`, typed arrays) | 12 MB | 12 MB |
| stale formulas (`stale`, with the cells' integers) | 229 MB | 0 MB |
| stale formulas whose dependents may not be stale yet (`_unclosed`, a list) | 24 MB | 0 MB |
| templates, template keys, the report, the dependency index | < 1 MB | < 1 MB |

Traced in all: 397 MB after load (both sources, the table dropped), 448 MB after the full
recalculation, 682 MB at the recalculation's peak. The cell values are a dict of float
objects; typed value blocks are on the Roadmap (ARCHITECTURE.md §13; the store, §7.5).

## Memory and speed of the store

The store, scheduler and aggregate changes measured against the baseline, 1M rows, the same
runners and Python (`baseline_py311.jsonl` before, `current_py311.jsonl` after). The changes,
in order: one stale set (formulas without a cached value recognized by an absent value, the not
yet closed ones in a list, the emptied set cleared after a recalculation); the per-column row
lists as 32-bit typed arrays; the template ids per column in typed arrays; float fast paths in
the arithmetic operators; the scheduler taking its targets one at a time, from the store when
most formulas are stale; aggregates reading a reference's values as one list, the registry
passing uncoerced arguments straight through, and `SUM` of one reference in a single loop.
Every computed value and every written file is unchanged, bit for bit (`bench/golden.py
--large`).

| 1M rows | before | after |
|---|---|---|
| pickle: load / eval / re-eval A1 / re-eval Alast | 8.59 / 18.8 / 7.02 / 2.01 s | 7.83 / 13.6 / 4.99 / 0.95 s |
| xlsx: load / eval / re-eval A1 / re-eval Alast | 25.1 / 19.0 / 7.28 / 2.26 s | 17.2 / 13.8 / 5.09 / 1.01 s |
| footprint the load adds, pickle / xlsx | 1,429 / 1,313 MB | 486 / 608 MB |
| peak footprint, pickle / xlsx | 1,946 / 1,843 MB | 1,400 / 1,278 MB |
| traced after load (table dropped), pickle / xlsx | 962 / 1,062 MB | 397 / 397 MB |
| traced after the full recalculation, pickle / xlsx | 1,037 / 1,137 MB | 448 / 448 MB |
| traced peak of the full recalculation, pickle / xlsx | 1,472 / 1,572 MB | 682 / 682 MB |
| `recalculate(path)`: load / eval / write / total | 24.8 / 18.6 / 21.0 / 64.3 s | 17.2 / 13.2 / 20.2 / 50.6 s |
| `recalculate(path)`: peak footprint | 2,156 MB | 1,163 MB |

The compact prototype's load adds 513 MB with the same measurement and evaluates in 8.2 s; the
engine computes Excel's semantics where the prototype adds floats. Before these changes, a
profile at 100k rows put about 35% of the full recalculation in the scheduler (`_evaluate`,
`precedents`) and about 37% in the sliding `SUM`'s walk through `Ref`, `Sheet.box` and
`positions`, the operators a few percent. What remains of the recalculation's transient memory
(234 MB traced over the 448 MB held after it) is the stale set itself and the growth of the
values dict.

## Earlier designs (not re-run)

Measured on Python 3.13 before the package existed. The rows of the other engines and of the
compact prototype were measured then too; the tables above, on Python 3.11, replace those.

| engine, 10k rows | full | re-eval A1 | re-eval Alast | peak |
|---|---|---|---|---|
| SQLite, phased | 106.9 s | 287.5 s | n/a | 78 MB |
| proto: pure python dicts | 0.37 s | 0.018 s | 0.007 s | 79 MB |
| proto: + sqlite R-tree index | 0.44 s | 0.283 s | 0.006 s | 82 MB |
| proto: values in sqlite | 0.43 s | 0.036 s | 0.009 s | 78 MB |

The "SQLite, phased" design evaluated formulas from SQL in level-synchronous phases, with
operands marshalled through JSON; its code is not included here. At 1k rows: full 1.7 s, A1
re-eval 2.8 s; a 15-cell change costs 27 ms flagging + 20 ms eval (both scale with total formula
count, not with the size of the change). The pure-dicts prototype at 1M rows: load 40.4 s, eval
10.2 s, peak 4,990 MB. Raw output: `proto_10k_100k.jsonl`, `proto_1m.jsonl`,
`other_engines_10000.jsonl`, `proto_compact.jsonl`, `engine_10k_100k.jsonl`, `engine_1m.jsonl`,
and `sqlite_phased_and_pycel_100k.txt` (the SQLite, phased design at 10k rows and pycel at 100k
rows, the runs these tables first came from).

## Structural micro-benchmarks

| measurement                                        | result                                  |
|----------------------------------------------------|-----------------------------------------|
| 4M cell values: dict / sqlite table / dense array  | 148 / 20 / 8.5 bytes per cell           |
| JSON operand marshalling (json+str<->type), 10 operands | 2.1 µs per cell (direct python: 0.05 µs) |
| sqlite -> python UDF call round trip               | 0.06 µs                                 |
| range reverse lookup, 100k ranges: R-tree / python buckets | 8.4 / 5.4 µs per lookup; build 289 / 17 ms |
| floats stored as text `f'{v:1.15}'`                | lossy (0.1+0.2 round-trips to 0.3)      |

## Reading workbooks

`uv run python bench/read_bench.py FILE_OR_DIRECTORY ... [--sample N]`, run from the repository
root in the package's environment: every cell of every worksheet, each reader in a fresh process,
one run each, Apple M4 Pro, Python 3.11.18, xlio 0.3.0 (the reader xlrecalc uses), openpyxl 3.1.5.
The real-world sample is 300 workbooks drawn with seed 1 from a local corpus (`CAPTURING.md` §4).
`bench/read_compare.py` compares what the two readers read, cell by cell.

| files | xlio (formulas and values) | openpyxl read-only (formulas) | openpyxl read-only (values) | openpyxl normal |
|---|---|---|---|---|
| bench_10000.xlsx | 0.11 s, 33 MB | 0.12 s, 34 MB | 0.09 s, 34 MB | 0.15 s, 59 MB |
| bench_100000.xlsx | 0.76 s, 34 MB | 0.78 s, 42 MB | 0.72 s, 42 MB | 1.61 s, 281 MB |
| 300 real-world workbooks, 35 MB | 7.82 s, 43 MB | 10.67 s, 118 MB | 9.71 s, 120 MB | 144.7 s, 1,797 MB |

Measured the same way, xlio 0.2.0 took 0.12 s, 0.79 s and 9.42 s, and xlrecalc 0.2.0's own
reader, before it moved into xlio, 0.07 s, 0.59 s and 5.9 s (25 to 28 MB).

## Recalculating a file and writing the values back

`uv run python bench/recalc_bench.py N`, run from the repository root in the package's
environment (Python 3.11, Apple M4 Pro): openpyxl's `bench_<N>.xlsx` (no cached values, so every
formula is evaluated) is loaded (through xlio), evaluated, and written in place by xlio's
surgical writer, which patches every formula cell; then written once more, now holding its
values, which patches nothing. One run each, xlio 0.3.0 (the README states the latest release's
figures, below);
`engine_bench.py 1000000 --xlsx` then changes A1 and recomputes in 5.26 s and 5.35 s (two runs):

| rows | formulas | load | evaluate | write | total | write, nothing changed | file before / after | peak |
|---|---|---|---|---|---|---|---|---|
| 1,000 | 3,003 | 0.02 s | 0.01 s | 0.02 s | 0.05 s | 0.01 s | 0.04 / 0.05 MB | 38 MB |
| 10,000 | 30,003 | 0.15 s | 0.10 s | 0.20 s | 0.45 s | 0.13 s | 0.3 / 0.5 MB | 48 MB |
| 100,000 | 300,003 | 1.54 s | 1.09 s | 1.98 s | 4.62 s | 1.35 s | 3.3 / 5.1 MB | 137 MB |
| 1,000,000 | 3,000,003 | 17.71 s | 12.09 s | 20.68 s | 50.49 s | 14.05 s | 33.7 / 50.7 MB | 887 MB |

At 1,000,000 rows again, xlrecalc 0.11.0 against 0.10.1 from PyPI (both on xlio 0.4.0 and xlformat
0.8.0, Python 3.11.18), three rounds alternating, best of three (raw output in
`release_0_11_0.jsonl`, with each run's physical footprint): 0.11.0 loads in 15.18 s, evaluates
in 12.23 s, writes in 21.23 s, 48.64 s in all, writes again with nothing changed in 14.26 s, and
peaks at 1,216 MB (`ru_maxrss`, as in the table; 1,149 MB footprint); 0.10.1 takes 48.13 s and
peaks at 1,215 MB. `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.11 s (0.10.1:
5.13 s). The two versions write the same bytes and compute the same values. The peak was 887 MB
in the table above, on xlrecalc and xlio 0.3.0. Python's allocation peak (`tracemalloc`) while
recalculating the 1M-row file is the same, 651 MiB, for xlrecalc 0.3.0 on xlio 0.3.0 and for
0.11.0, so that resident figure was most likely measured under memory pressure, which keeps part
of a process's memory out of its resident set.

At 1,000,000 rows, xlrecalc 0.14.0 on xlio 0.6.0 and xlformat 0.12.0 (Python 3.11.18), three
rounds on a quiet machine before the other release checks, best of three (raw output in
`release_0_14_0.jsonl`): it loads in 15.11 s, evaluates in 12.56 s, writes in 21.01 s, 48.68 s in
all, writes again with nothing changed in 14.13 s, and peaks at 1,227 MB (`ru_maxrss`; the other
two rounds 1,217 and 1,216 MB). `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in
5.17 s.

At 1,000,000 rows, xlrecalc 0.15.0 on xlio 0.7.0 and xlformat 0.14.0 (Python 3.11.18), three
rounds before the other release checks, best of three (raw output in `release_0_15_0.jsonl`): it
loads in 15.84 s, evaluates in 12.93 s, writes in 20.34 s, 49.12 s in all, writes again with
nothing changed in 12.24 s, and peaks at 869 MB (`ru_maxrss`; the other two rounds 815 and
850 MB). `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.45 s.

At 1,000,000 rows, xlrecalc 0.16.0 on xlio 0.8.0 and xlformat 0.15.0 (Python 3.11.18), three
rounds before the other release checks, best of three (raw output in `release_0_16_0.jsonl`): it
loads in 15.63 s, evaluates in 12.67 s, writes in 20.72 s, 49.02 s in all, writes again with
nothing changed in 12.73 s, and peaks at 884 MB (`ru_maxrss`; the other two rounds 876 and
848 MB). `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.23 s.

At 1,000,000 rows, xlrecalc 0.17.0 on xlio 0.9.0 and xlformat 0.16.0 (Python 3.11.18), three
rounds before the other release checks, best of three (raw output in `release_0_17_0.jsonl`): it
loads in 15.72 s, evaluates in 12.60 s, writes in 20.60 s, 48.92 s in all, writes again with
nothing changed in 12.82 s, and peaks at 1,225 MB (`ru_maxrss`; the other two rounds 1,259 and
1,225 MB). `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.20 s.

At 1,000,000 rows, xlrecalc 0.18.0 on xlio 0.10.0 and xlformat 0.16.0 (Python 3.11.18), three
rounds alternating with 0.17.0 in one session, before the other release checks (raw output in
`release_0_18_0.jsonl`, every run, each labeled with its side and its commit: `v0.18.0` for the
release commit, measured before its figures were added, the only change): best of three, it loads in
15.89 s, evaluates in 12.89 s, writes in 20.80 s, 49.58 s in all, writes again with nothing changed
in 12.85 s, and peaks at 889 MB (`ru_maxrss`; the other two rounds 856 and 867 MB);
`engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.22 s. 0.17.0 in the same rounds:
49.54 s, 863 MB (857 and 888), 5.28 s.

At 1,000,000 rows, xlrecalc 0.18.1 on xlio 0.10.1 and xlformat 0.17.1 (Python 3.11.18), three
rounds alternating with 0.18.0 in one session, before the other release checks (raw output in
`release_0_18_1.jsonl`, every run, each labeled with its side and its commit: `v0.18.1` for the
release commit, measured before its figures were added, the only change): best of three, it loads in
16.19 s, evaluates in 13.19 s, writes in 21.30 s, 50.68 s in all, writes again with nothing changed
in 13.23 s, and peaks at 857 MB (`ru_maxrss`; the other two rounds 956 and 871 MB);
`engine_bench.py 1000000 --xlsx` changes A1 and recomputes in 5.58 s. 0.18.0 in the same rounds:
50.58 s, 950 MB (807 and 822), 5.49 s. Round by round, the two sides' ranges overlap for the whole
`recalculate` (50.68-51.02 s against 50.58-51.13 s), for each of its steps, and for its peak
(857-956 MB against 807-950 MB). In `engine_bench.py`, 0.18.1 is slower in every round to change
A1 and recompute (5.58-5.72 s against 5.49-5.52 s, 1.5% best against best) and to evaluate every
formula (13.89-14.00 s against 13.67-13.87 s, 1.7%), and faster in every round to find what a
change dirties: 0.10-0.12 ms against 0.14-0.15 ms from A1, 0.05-0.06 ms against 0.11-0.12 ms from
the last cell.

At 1,000,000 rows, xlrecalc 0.19.0 on xlio 0.11.0 and xlformat 0.17.1 (Python 3.11.18), three rounds
alternating with 0.18.1 on xlio 0.10.1 in one session, before the other release checks (raw output
in `release_0_19_0.jsonl`, every run, each labeled with its side and its commit: 0.19.0's is the
last before the release commit, which changes no code but the version): best of three, it loads in
16.27 s, evaluates in 13.36 s, writes in 21.21 s, 50.84 s in all, writes again with nothing changed
in 13.07 s, and peaks at 790 MB (`ru_maxrss`; the other two rounds 868 and 818 MB); `engine_bench.py
1000000 --xlsx` changes A1 and recomputes in 5.63 s. 0.18.1 in the same rounds: 50.61 s, 851 MB (816
and 968), 5.58 s. Round by round, the two sides' ranges overlap for the whole `recalculate`
(50.84-50.92 s against 50.61-50.91 s), its peak, and changing A1 (5.63-5.68 s against 5.58-5.69 s).
0.19.0 is slower in every round to evaluate (13.30-13.36 s against 13.17-13.25 s in `recalculate`,
1.0% best against best; 13.99-14.11 s against 13.88-13.97 s in `engine_bench.py`, 0.8%) and, in
`engine_bench.py` alone, to load (16.40-16.49 s against 16.10-16.32 s, 1.9%).

At 1,000,000 rows, xlrecalc 0.20.0 on xlio 0.12.0 and xlformat 0.17.1 (Python 3.11.18), three rounds
alternating with 0.19.0 on xlio 0.11.0 in one session, alone (raw output in `release_0_20_0.jsonl`,
every run, each labeled with its side and its commit: 0.20.0's is 0c311a4, and the commits after it
up to the release change documentation, docstrings, tests, capture tooling and the version, not the
engine's code). In its fastest round it loads in 16.01 s, evaluates in 12.85 s, writes in 20.85 s,
49.72 s in all, writes again with nothing changed in 13.00 s, and peaks at 941 MB (`ru_maxrss`; 871
and 889 MB in the other two rounds); `engine_bench.py 1000000 --xlsx` changes A1 and recomputes in
5.32 s at its fastest. 0.19.0 in the same session, at its fastest: 48.67 s, peaking at 900 MB in
that round (888 and 894 MB in the others), and 5.21 s. Round by round, the two sides' ranges overlap
in every measure: the whole `recalculate` (49.72-50.58 s against 48.67-50.09 s), its load
(16.01-16.30 s against 15.70-16.04 s), evaluation (12.85-13.06 s against 12.46-12.97 s), write
(20.85-21.24 s against 20.50-21.09 s) and unchanged rewrite (12.83-13.03 s against 12.63-12.91 s),
its peak (871-941 MB against 888-900 MB), and changing A1 (5.32-5.42 s against 5.21-5.56 s). Best
against best, the whole `recalculate` takes 2.2% longer, within the spread of either side's rounds
(2.9% for 0.19.0, 1.7% for 0.20.0).

The same runs with xlrecalc 0.2.0, whose reader and writer were then its own (raw output in
`current_py311.jsonl`), below. Its write took about 7% longer than when the writer was first
measured (18.9 s at 1M rows in alternating runs on the same machine; the writer's first
measurement is in `recalc.jsonl`), the cost of the edits it applies while streaming.

| rows | formulas | load | evaluate | write | total | write, nothing changed | file before / after | peak |
|---|---|---|---|---|---|---|---|---|
| 1,000 | 3,003 | 0.02 s | 0.01 s | 0.02 s | 0.05 s | 0.01 s | 0.04 / 0.06 MB | 29 MB |
| 10,000 | 30,003 | 0.15 s | 0.11 s | 0.19 s | 0.46 s | 0.13 s | 0.3 / 0.5 MB | 39 MB |
| 100,000 | 300,003 | 1.48 s | 1.20 s | 1.96 s | 4.64 s | 1.34 s | 3.3 / 5.1 MB | 129 MB |
| 1,000,000 | 3,000,003 | 17.2 s | 13.2 s | 20.2 s | 50.6 s | 13.8 s | 33.7 / 50.7 MB | 1,163 MB |

`bench/readers_check.py`, run in the bench environment, reads each written file with
`pandas.read_excel` and with openpyxl's data-only mode and compares every formula cell with
values computed independently from column A (plain left-to-right sums, as Excel sums): all
3,003, 30,003, 300,003 and 3,000,003 cells equal, with both readers. Excel opens the written
files without a repair, and its own recalculation of them agrees with every written value
(`tests/test_excel_live.py`, up to 100,000 rows; the million-row file was opened by hand with
`capture/open_read.applescript`).

## Reading values: 0.7.0 against 0.6.0

`uv run python bench/values_bench.py gen 1000000`, then `uv run python bench/values_bench.py run
--src 0.6.0=<checkout of v0.6.0>/src`, run from the repository root in the package's environment
(Python 3.11.18, xlio 0.4.0, Apple M4 Pro): each case in a fresh process per version, the
versions alternating, two rounds; peak memory as `bench/rss.py` measures it, the interpreter
included. `excel_form_1000000.xlsx` is `bench_1000000.xlsx`'s table written in the form Excel
saves (shared formulas, every cached value, `<fileVersion appName="xl">`, `calcId` 191029), by
the script, not by Excel; xlrecalc's opening rule answers `"none"` for it and `"all"` for
openpyxl's `bench_1000000.xlsx`. Every case reads every value of `A1:F1000000`; both versions
read the same values.

| case | xlrecalc 0.7.0 | 0.6.0 | templates compiled |
|---|---|---|---|
| `load`, `bench_1000000.xlsx` | 30.3, 30.9 s; 1,311 MB | 32.5, 32.9 s; 1,231, 1,235 MB | 16, 16 |
| `Loader`, `bench_1000000.xlsx` | 31.1, 31.2 s; 1,263 MB | 33.1, 32.9 s; 1,235, 1,230 MB | 16, 16 |
| `load`, `excel_form_1000000.xlsx` | 17.1, 17.2 s; 948, 945 MB | 17.0, 16.7 s; 1,155, 1,171 MB | 16, 16 |
| `Loader`, `excel_form_1000000.xlsx` | 12.6, 12.7 s; 832, 824 MB | 16.8, 16.8 s; 1,287, 1,284 MB | 0, 16 |

`whole_columns.xlsx` holds 1,000 rows and 22 array formulas over whole columns (the script's
`COLUMN_FORMS`); reading one formula's value took 0 to 116 ms in 0.7.0, where 0.6.0 took 1.04 to
3.73 s and 155 to 433 MB at peak (27 to 38 MB in 0.7.0). `engine_bench.py 1000000` changes A1
and recomputes 1,000,005 cells in 5.11 and 5.16 s, where 0.6.0 took 5.23 and 5.25 s.

Recording what a reader streams (cases `xlio:` and `feed:`, every cell with its runs, the `Loader` answering
`opening`, `"none"` for both files), two rounds against 0.7.0, the same machine:

| file | `xlio` alone | `Loader` fed, 0.8.0 | 0.7.0 |
|---|---|---|---|
| `unshared_form_100000.xlsx` | 0.83 s | 1.32, 1.33 s | 1.48, 1.49 s |
| `excel_form_100000.xlsx` (shared) | 0.87 s | 1.092, 1.103 s | 1.105, 1.115 s |
| `unshared_form_1000000.xlsx` | 8.20, 8.23 s | 13.43, 13.48 s (746, 753 MB) | 15.21, 15.30 s |
| `excel_form_1000000.xlsx` (shared) | 8.57, 8.73 s | 11.10, 11.16 s (696 MB) | 11.17, 11.17 s |

## Reading sheet by sheet when most formulas keep their value: 0.10.1 against 0.10.0

`uv run python bench/kept_bench.py gen`, then `uv run python bench/kept_bench.py run --rounds 3
--src 0.10.0=<checkout of v0.10.0>/src`, from the repository root in the package's environment
(Python 3.11.18, xlio 0.4.0, Apple M4 Pro): each round a fresh process per version, the
versions alternating. `kept_sheets_1000_26.xlsx` holds six sheets, 78,000 formulas reading a
linked workbook (they keep the file's value) and 35,341 others; it is read as a reader showing one
sheet at a time reads it: a `Loader` fed each worksheet, then every formula's value, then every
formula's status. Both versions give the same statuses (1,207 computed, 112,134 kept). Best of
three; peak memory as `bench/rss.py` measures it, the interpreter included. The table leaves out
the sixth sheet, `Rates`, which holds one constant.

| sheet | 0.10.1 | 0.10.0 |
|---|---|---|
| `Linked1` (reaches every sheet) | 1.22 s | 38.82 s |
| `Linked2` | 0.48 s | 14.14 s |
| `Numbers` | 0.33 s | 14.10 s |
| `Linked3` | 0.39 s | 14.04 s |
| `Total` | 0.60 s | 14.42 s |
| the whole read | 3.04 s, 120 MB | 95.53 s, 111 MB |

Python's own allocations at their peak (`tracemalloc`) are 72.1 MB against 71.3 MB. In the same
slot, `engine_bench.py`, `recalc_bench.py` and `memory_breakdown.py` at 100,000 rows are within 2%
of 0.10.0 in time and peak.

## What the reverse lookups keep in memory: 0.18.1

`uv run python bench/index_memory.py shapes 1000`, `shapes 4000` and `arrays 12000`, from the
repository root in the package's environment (Python 3.11.18; raw output in `index_memory.jsonl`).
`shapes N`: N formulas of N shapes reading the same 100 columns, measured after an edit in each
column. `arrays N`: N one-cell array formulas and N formulas reading a range over each. "Held" is
what Python holds in all for the workbook (`tracemalloc`); the lists and the buckets are counted
object by object (`sys.getsizeof`).

| workbook | held before the edits | held after | lists, by column changed | column buckets of array ranges |
|---|---|---|---|---|
| `shapes 1000` | 3.49 MB | 32.86 MB | 28.42 MB | 0.00 MB |
| `shapes 4000` | 13.54 MB | 130.68 MB | 113.39 MB | 0.00 MB |
| `arrays 12000` | 15.51 MB | 15.52 MB | 0.00 MB | 2.51 MB |
