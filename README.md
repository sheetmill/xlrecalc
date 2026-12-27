# xlrecalc

xlrecalc recalculates Excel workbooks in pure Python. It evaluates a workbook's formulas with
the results Excel computes and writes them back into the file as the cached values Excel stores,
so that openpyxl's data-only mode, pandas and other readers see values where a workbook written
by a program has only formulas. The results are Excel for Windows' by default, and Excel for
Mac's with `platform="mac"`. They are tested against values captured from Excel: function
results (the suites of `capture/suites.py`) and error values (captures `error_text`,
`error_pairs`) on Excel for Mac 16.115 and on Excel for Windows 16.0.20527 (both Microsoft 365).
Captures of Excel's behavior (structural edits, structured references, dynamic arrays,
iteration and more) are listed, with the platforms each covers, in
[CAPTURING.md](https://github.com/sheetmill/xlrecalc/blob/main/CAPTURING.md). The viewer's
regional settings are en-US's by default; `regional_settings=xlformat.RegionalSettings("de-DE")`
computes as Excel does for a viewer in Germany (captured for Germany, Spain and Mexico). Excel with
another display language is not supported.

Documentation: <https://xlrecalc.readthedocs.io>.

```bash
pip install xlrecalc
```

Python 3.11 or later. The two dependencies are [xlformat](https://github.com/sheetmill/xlformat),
which applies Excel's number formats for `TEXT`, and [xlio](https://github.com/sheetmill/xlio),
which reads and writes the xlsx files. The examples below make their workbooks with openpyxl,
installed separately (`pip install openpyxl`); xlrecalc itself does not need it.

It reads `.xlsx`, `.xlsm`, `.xltx` and `.xltm` files and writes each back as its own type, macros
kept as they are and never run. A binary workbook (`.xlsb`) is read and not written: `load` gives
its values and computes them, while `recalculate` and `Workbook.save` refuse it with
`xlrecalc.PackageError`; Excel can save it as `.xlsx`. A legacy workbook (`.xls`) is refused with the
same error.

<!-- usage-start -->
## Recalculating a file

openpyxl writes formulas without their values, so a reader of the file finds nothing in those
cells. `recalculate` computes them and writes the values into the file:

```python
>>> import pathlib, tempfile, openpyxl, xlrecalc
>>> path = pathlib.Path(tempfile.mkdtemp()) / "model.xlsx"
>>> wb = openpyxl.Workbook()
>>> ws = wb.active
>>> ws.append(["Units", "Price", "Revenue"])
>>> ws.append([120, 9.5, "=A2*B2"])
>>> ws.append([80, 12.25, "=A3*B3"])
>>> ws["C4"] = "=SUM(C2:C3)"
>>> wb.save(path)
>>> print(openpyxl.load_workbook(path, data_only=True).active["C4"].value)
None
>>> report = xlrecalc.recalculate(path)  # in place; or recalculate(source, destination)
>>> openpyxl.load_workbook(path, data_only=True).active["C4"].value
2120
>>> report.uncomputed  # cells it could not compute, left as they were
set()
```

A cell xlrecalc cannot compute keeps the value the file holds for it; a file openpyxl wrote holds
none, so such a cell, and every cell depending on it, is written with no value. Nothing is
raised: check `report.uncomputed` after each `recalculate`. It is not the only place a cell left
as it was can be: the report also names cells that keep the file's value because they rely on a
function or feature xlrecalc does not implement (`from_kept`), cells on a circular reference
with iteration off (`circular`), and formulas Excel itself refuses in a file (`refused`);
`unsupported` counts what was missing, and `exceptions` names cells where an internal error was
caught, each written as `#VALUE!`. `workbook.status(cell)` gives one cell's entry (a
`CellStatus`: its state, the cell's own reason, and whether the state comes from a precedent),
reading only the sheets that cell needs, where `workbook.report` reads every sheet. The report
describes what evaluation has found so far: `status` evaluates the cell it is asked about, and a
report read after the statuses, or after `recalculate()`, is the complete one.

Only the cached values and the request to recalculate change: every other part of the file is
copied as it was, byte for byte. By default the file asks Excel to recalculate when it opens it,
so a value xlrecalc got wrong never persists in what Excel shows (`full_calc_on_load=False`
saves the file without that request, as Excel saves it).

Which formulas it computes follows what Excel does on opening the file (`recalc_on_load="excel"`,
the default). It computes every formula when Excel would recalculate the file in full: a file
openpyxl wrote, one an older Excel saved, one asking for a full calculation, or one with a
volatile function in a cell Excel did not mark `ca="1"`. Otherwise, in a file Excel saved, it
computes the cells Excel marked `ca="1"` (every volatile cell and every cell depending on one) and
keeps the cached values of the rest.
In manual calculation Excel keeps every cached value on opening and recalculates when it saves:
`load` keeps a manual-calculation file's cached values, and `recalculate`, which saves, computes
what Excel recalculates when it saves one. `recalc_on_load="full"` computes every
formula; `"off"` keeps every cached value but the volatile formulas'. In every mode a formula
without a cached value is computed, and so is what depends on a cell whose value changes.
`RecalcCheck` says whether a load would compute any formula, from the formulas a caller reads,
without building an engine.

### Functions newer than Excel 2007, written with openpyxl

In a file, Excel writes a function added since Excel 2007 with a prefix, and openpyxl writes a
formula as it is given. Without the prefix, Excel does not know the name: `=UNIQUE(A1:A9)`
shows `#NAME?`, and `=SORT(A1:A9)` or `=FILTER(...)` make Excel refuse the file, as does a `LET`
whose names lack their own prefix, `_xlpm.`. Write the prefixes with openpyxl:

```
ws["B1"] = "=_xlfn.XLOOKUP(5,A1:A9,C1:C9)"
ws["D1"] = "=_xlfn.UNIQUE(A1:A9)"
ws["E1"] = "=_xlfn._xlws.SORT(A1:A9)"      # SORT and FILTER take _xlfn._xlws.
ws["F1"] = "=_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)"  # LET's names take _xlpm.
```

xlrecalc reads such a file as Excel does and names the cause in the report: the bare `UNIQUE` is
`#NAME?`, and `Report.unsupported` holds `UNIQUE written without the _xlfn. prefix Excel requires;
Excel shows #NAME?`; a bare `SORT` or `FILTER`, or a `LET` name without `_xlpm.`, is in
`Report.refused`. openpyxl writes no dynamic-array marker either, so its formulas are legacy
ones, computed with implicit intersection: `D1` above gets one value and does not spill.
`Workbook.set_formula` takes the names as typed in Excel and writes the prefixes itself, and for
a function that makes an array, the marker that lets the result spill. A program that writes cells
itself gets the same text from `xlrecalc.file_formula("=ifna(a1,0)")`: `"_xlfn.IFNA(A1,0)"`.

## Working with a workbook

`load` reads a workbook into memory. Reading a value computes what it needs; changing a cell
makes its dependents stale; `save` writes the changed cells and the new values.

```python
>>> book = xlrecalc.load(path)
>>> book.value("Sheet!C4")
2120.0
>>> book.set("B2", 10)  # a constant
>>> book.value("C4")
2180.0
>>> book.set_formula("D4", '=TEXT(C4,"#,##0.00")')
>>> book.value("D4")
'2,180.00'
>>> book.values("C2:C4")
[[1200.0], [980.0], [2180.0]]
>>> book.save(path.with_name("scenario.xlsx"))
```

`set` always stores a constant, unlike openpyxl, where assigning `"=A1"` makes a formula:
`book.set("A2", "=A1")` stores the text `=A1`. Use `set_formula` for formulas. Numbers come back
as floats, as Excel holds them; errors as `xlrecalc.ErrorValue`, which carries the text Excel
shows and its `ERROR.TYPE` (`ErrorValue.NA` is `#N/A`, 7; `ErrorValue("#CALC!", 15)` is a
`#CALC!` a file can hold). An error never equals text: `ErrorValue.NA == "#N/A"` is false, as
Excel keeps the error `#N/A` and the text `"#N/A"` apart; test for an error with `isinstance(v,
xlrecalc.ErrorValue)`, and `str(v)` gives its text.

`NOW` and `TODAY` read the system's local time, once a calculation; `now=` (a `datetime`, on
`load`, `Loader`, `recalculate` and `evaluate`) fixes the clock, so that a recalculation repeats.

`load` takes a path or a binary stream; `save` and `recalculate` take paths, writing a temporary
file beside the target and moving it into place. One workbook is used from one thread at a time.
Every file is read as untrusted: nothing it names is run or fetched, and
`limits=xlrecalc.ReadLimits(...)` bounds what one file may cost. The defaults admit any workbook
Excel opens, so a service that takes files from others should lower them, for instance to
`xlrecalc.ReadLimits.UNTRUSTED`.

A program that already reads a workbook's cells with `xlio` hands them to xlrecalc as they pass,
so the file is read once:

```python
>>> import xlio
>>> with xlio.open(path) as book:
...     loader = xlrecalc.Loader(book)
...     for sheet in book.sheets:
...         for cell in loader.cells(sheet):
...             pass  # the program's own use of the cell
...     workbook = loader.finish()  # the Workbook load would give
>>> workbook.value("Sheet!C4")
2120.0
```

`loader.cells(sheet, rich=True)` gives each cell as `sheet.cells(rich=True)` does, with its text's
runs and phonetic guides. Sheets are fed in any order. `loader.finish()` reads every sheet not fed,
or left part-way, so the book may be closed after it. `loader.workbook()` gives the workbook at any
moment and may leave such sheets to be read when a value needs them: the book must then stay open
while the workbook is used, and once it is closed, a read of a sheet not read yet raises
`ValueError`. A sheet fed after `workbook()` or `finish()` is recorded as it passes, unless the
loader has read it already: then its cells pass through unrecorded.
`loader.opening` is what the load computes on opening (`"all"`, `"some"` or `"none"`), as
`RecalcCheck` answers it. A workbook made this way computes and changes as any other, but has no
file to save over.

## Evaluating one formula

`evaluate` computes one formula without a workbook, from cell values given as a mapping or
by a callback; a cell given no value is blank, as in Excel. A formula starting with `=` is
read as typed in Excel's formula bar; without `=`, in the file form a file stores.

```python
>>> xlrecalc.evaluate("=SUM(A1:A3)*Rate", {"A1:A3": [[1], [2], [3]]}, names={"Rate": 2})
12.0
>>> xlrecalc.evaluate("=SEQUENCE(2,2)")  # a dynamic array: its rows
((1.0, 2.0), (3.0, 4.0))
>>> rule = xlrecalc.Formula.parse("=A1>5", origin="A1")  # compiled once
>>> [rule.evaluate({"A1:A3": [[3], [9], [6]]}, at=f"A{r}") for r in (1, 2, 3)]
[False, True, True]
>>> rule.references
(Reference(sheet=None, first_row=1, first_col=1, last_row=1, last_col=1),)
>>> xlrecalc.evaluate("=SUM(Data!B:B)", resolver=lambda ref: [[10], [20]])
30.0
```

Relative references move from `origin` to the cell `at`, as a conditional format's formula does
over its range. Errors are values (`#DIV/0!`, and `#NAME?` for a name Excel does not know); a
function or form Excel computes and xlrecalc does not (a table reference, `CELL("format")`, a
union or an array of references given to a function no capture shows reading one) raises
`UnsupportedError`, and `Formula.unsupported` names those the formula's text shows before
evaluating.

## Your own functions

A workbook may call a function Excel does not have, a macro's or an add-in's, or one that reaches
outside the workbook (`WEBSERVICE`). `Functions` supplies both: `custom` gives a function a name of
its own, `override` replaces one of Excel's. `functions=` takes it on `load`, `recalculate`,
`evaluate` and the rest, for that workbook or formula alone:

```python
>>> functions = xlrecalc.Functions()
>>> _ = functions.custom("MARGIN", lambda price, cost: (price - cost) / price)
>>> _ = functions.override("WEBSERVICE", lambda url: "offline")
>>> xlrecalc.evaluate("=MARGIN(A1,B1)", {"A1": 20, "B1": 15}, functions=functions)
0.25
>>> xlrecalc.evaluate('=WEBSERVICE("https://example.com")', functions=functions)
'offline'
```

A custom function receives a range as rows of values and a blank as `None`, and returns a value or
rows of values. An override receives what Excel's function works on, and may return
`xlrecalc.BUILTIN` to leave a call to xlrecalc. `Functions`' reference says the rest: arguments left
empty, references, errors.

## Conditional formats and SORT's order

`ConditionalFormula` tells which cells a conditional format marks, from its rule as the file stores
it. `parse` takes an expression rule's formula, `from_rule` a rule of any type a formula or a date
decides, and `cfvo` a color scale's, data bar's or icon set's stop given by a formula:

```python
>>> import datetime as dt
>>> rule = xlrecalc.ConditionalFormula.parse("=A1>100", sqref="A1:A3")
>>> rule.applies_many(["A1", "A2", "A3"], {"A1": 50, "A2": 150, "A3": 101})
[False, True, True]
>>> text = xlrecalc.ConditionalFormula.from_rule(
...     "containsText", ['NOT(ISERROR(SEARCH("ok",B1)))'], sqref="B1:B2", text="ok",
...     operator="containsText")
>>> text.applies_many(["B1", "B2"], {"B1": "all ok", "B2": "no"})
[True, False]
>>> today = xlrecalc.ConditionalFormula.from_rule(
...     "timePeriod", ["FLOOR(C1,1)=TODAY()"], sqref="C1", time_period="today")
>>> today.applies("C1", {"C1": 46355.5}, now=dt.datetime(2026, 11, 29, 9))
True
>>> xlrecalc.ConditionalFormula.cfvo("AVERAGE($B$1:$B$3)", sqref="C1:C3").value(
...     {"B1": 1, "B2": 2, "B3": 6})
3.0
```

A rule's formula reads the cells as `Formula` does, from values given as a mapping or a resolver.
`sort_key` orders values as `SORT` does (numbers, then text by Excel's collation, then logicals,
then errors), `equal` is `=`'s equality, or with `rule="duplicates"` the one the duplicate
values rule follows, `duplicate_counts` counts it over a whole range without comparing every pair
(a cell above 1 is a duplicate), and `criterion` is the test `COUNTIF` makes of each cell:

```python
>>> sorted([3.0, "b", True, "A", 1.0], key=xlrecalc.sort_key)
[1.0, 3.0, 'A', 'b', True]
>>> xlrecalc.equal("ss", "ß"), xlrecalc.equal(0.1 + 0.2, 0.3)
(True, True)
>>> xlrecalc.duplicate_counts(["a*", "ab", 1.0, "1", None])
[2, 1, 2, 2, 0]
>>> [v for v in ["apple", "Apricot", 3.0, " 3", "pear"] if xlrecalc.criterion("a*")(v)]
['apple', 'Apricot']
```

## What it computes, and what not yet

- **Functions**: 501 of Excel's functions (18 of them partly): math, statistics,
  logic, text, dates, lookup (`VLOOKUP`, `INDEX`, `MATCH`, `OFFSET`, `INDIRECT`...), grouping
  (`GROUPBY`, `PIVOTBY`, with a function given by its name, as `SUM`), regular
  expressions (`REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`), information (`CELL`, with its
  formatting kinds read from the file's styles, `FORMULATEXT`), the financial and bond
  functions, the database functions, complex numbers, Bessel functions, unit conversion.
  The [coverage matrix](https://xlrecalc.readthedocs.io/en/latest/coverage.html) lists every
  Excel function, whether it is computed, and the captured evidence for it. Any of Excel's
  functions can be overridden, and a workbook's macro or add-in functions supplied, per workbook
  (`xlrecalc.Functions`): `WEBSERVICE`, `RTD` and the `CUBE` functions are computed only that way.
- **Pivot tables**: `xlrecalc.pivot.compute` gives what Excel shows in a pivot table, refreshed or
  new, from its source and its fields
  ([Pivot tables](https://xlrecalc.readthedocs.io/en/latest/pivot.html)). `recalculate` and `load`
  leave a workbook's pivot tables as they are.
- **Evidence**: 188,182 formulas computed by Excel and compared with xlrecalc's results: 187,234
  match, bit for bit or within a small tolerance declared per function (a few units in the last
  place, or a relative one: 1E-9 for `IRR`, `RATE`, `YIELD` and `ODDFYIELD`, 5E-14 for `LINEST`,
  `LOGEST`, `TREND` and `GROWTH`, 1E-15 to 1E-12 for the beta, gamma, chi-squared, F and t
  distributions), 938 known deviations, each listed with its reason in
  [QUIRKS.md](https://github.com/sheetmill/xlrecalc/blob/main/QUIRKS.md), and 10 not evaluated
  (calls of functions xlrecalc does not compute). Each listed deviation is still computed and
  compared with Excel on every test run, and one that starts to match fails the run, except a few
  that can match by chance (a random result, a result Excel varies between runs, a row that depends
  on the platform's math library). The largest group of deviations is `BINOM.DIST`,
  `BINOM.DIST.RANGE`, `NEGBINOM.DIST`, `POISSON.DIST` and `POISSON` past their tolerance, most at
  1,000 trials and more, where Excel's terms match none of the methods tried (121 rows). Among the
  others, `CUMIPMT` and `CUMPRINC` at tiny rates and in tiny principals carry Excel's noise, and
  from some starting guesses Excel's `IRR` reaches another root than xlrecalc, or a rate where
  xlrecalc gives `#NUM!`; 31 of the 352 captured rows of `IRR`, `XIRR` and `RATE` in `iterative` are
  listed, 30 of them `IRR`'s and one `XIRR`'s.
- **Excel's behavior**: coercion between kinds, error values, the 15-digit rules, the 1900
  leap-year bug and the 1904 date system, arrays, dynamic arrays and spill, implicit
  intersection, structured references to tables (`Sales[Amount]`, `[@Amount]`), circular
  references and iterative calculation, as Excel computes them
  ([circular references](https://xlrecalc.readthedocs.io/en/latest/iteration.html)).
  Six quirks can be turned off (`Quirks`).
- **Regular expressions**: Excel's are PCRE2's; xlrecalc runs them in Python's `re` after
  translating PCRE2's syntax. A construct `re` cannot run faithfully is reported (the coverage
  page lists them), and Excel's step limit is estimated, not counted. A caller can supply another
  engine (`Functions(regex=)`).
- **Not yet**: the functions the
  [coverage matrix](https://xlrecalc.readthedocs.io/en/latest/coverage.html) lists as absent; an array
  of references (`MAX(OFFSET(A1,{0;1},0))`) or a union of ranges given to a function no capture shows
  reading one; a regular-expression search whose estimated worst
  case passes Excel's match limit (Excel gives `#VALUE!` past about 1,000,000 PCRE2 steps; the
  estimate is not that count, so such a cell is reported); `CELL`'s formatting kinds where the capture does not
  decide (a date format with a locale tag, a formula's prefix, a width under a Normal font xlformat
  does not measure); a computed criterion in the database functions that calls a defined name;
  inserting or deleting rows and columns in a
  loaded workbook (`xlrecalc.structure` makes such edits, and tables' conversions and renames, on a
  workbook's parts, for a program that writes the parts itself). A formula xlrecalc cannot
  compute keeps the value the file holds, or is written with none
  where the file holds none, and the report lists it.

<!-- usage-end -->
## Speed and memory

On a workbook of 1,000,000 rows and 3,000,003 formulas written by openpyxl (so no formula has a
cached value), `recalculate` reads the file, computes every formula and writes the values back in
49.7 s in the fastest of three rounds; its peak resident set (`ru_maxrss`) was 871 to 941 MB over
the three, against 888 to 900 MB for xlrecalc 0.19.0 in the same session. Changing the first cell of
a dependency chain a million cells long and computing again takes 5.3 s, the fastest of three.
Measured with xlrecalc 0.20.0 and xlio 0.12.0 on an Apple M4 Pro with 24 GB, CPython 3.11.18.
Formulas of the same relative shape share one compiled function, and dependents come from their
geometry rather than per-cell links, so most of the memory holds the cells' values.

To reproduce, in a clone of the repository:

```bash
cd bench && uv run python gen.py 1000000 && cd ..   # the workbook (openpyxl)
uv run python bench/recalc_bench.py 1000000         # read, compute, write back
uv run python bench/engine_bench.py 1000000 --xlsx  # compute, then change A1
```

## Security

To report a security problem, see
[SECURITY.md](https://github.com/sheetmill/xlrecalc/blob/main/SECURITY.md).

## Part of sheetmill

xlrecalc is part of the [sheetmill](https://github.com/sheetmill) project, with
[xlformat](https://github.com/sheetmill/xlformat), which applies Excel number formats,
[xlio](https://github.com/sheetmill/xlio), which reads and surgically writes xlsx files,
[xlcraft](https://github.com/sheetmill/xlcraft), which edits workbooks as Excel edits them, and
[sheetmosaic](https://github.com/sheetmill/sheetmosaic), which shows workbooks as Excel does.

## Development

`uv sync --group docs` then `uv run pytest`; [`CONTRIBUTING.md`](https://github.com/sheetmill/xlrecalc/blob/main/CONTRIBUTING.md) has the pip
route, the full set of checks and the commit conventions.
[`ARCHITECTURE.md`](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) describes the design and the measurements behind it,
[`CAPTURING.md`](https://github.com/sheetmill/xlrecalc/blob/main/CAPTURING.md) how results are captured from Excel,
[`bench/`](https://github.com/sheetmill/xlrecalc/tree/main/bench) reruns the measurements.

Most of the code is written with Claude Code, reviewed before each commit and tested against
results captured from Excel; see [`CONTRIBUTING.md`](https://github.com/sheetmill/xlrecalc/blob/main/CONTRIBUTING.md).

## License

MIT.
