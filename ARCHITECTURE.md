# Architecture

xlrecalc evaluates the formulas of an Excel workbook from Python with the results Excel
computes, and writes those results back into the file as the cached values Excel stores. This
document describes the design: what the engine is for, the evidence behind its shape, the value
model, how formulas become compiled templates, how dependencies and scheduling work, the
function library, the xlsx reader and surgical writer, how it works with openpyxl, and how
Excel's results are captured for the tests. Measured numbers are in `bench/results/SUMMARY.md`.

## 1. Goals and non-goals

### 1.1 Goals

1. **Excel's results.** Excel's type coercion, error values, date serials, array semantics and
   precision quirks (§4.4), with Excel 16 for Windows (the default) and Excel 16 for Mac as the
   references.
2. **Recalculate and write back.** Fill in the cached values of a workbook written by openpyxl
   or another generator, so pandas, openpyxl's data-only mode and other readers see values.
   The writer changes only what it must (§9.2).
3. **Fast on large workbooks.** Targets, on the benchmark workbook in `bench/` on a laptop:
   - full recalculation of 1M simple formulas in under 15 s, excluding file parsing;
   - at least 100k simple formulas per second sustained;
   - a change with a small fan-out re-evaluated in under 1 ms plus the cost of the affected
     formulas;
   - a change with a large fan-out never slower than a full recalculation (§6.4);
   - no quadratic behavior on long chains (running totals), wide fan-outs (one cell feeding
     100k formulas) or large ranges.
4. **Low memory.** Under 200 bytes per formula cell and under 50 bytes per value cell in the
   default store, with a path to much less.
5. **Pure Python.** No office suite, no compiled extension. The two required dependencies,
   both pure Python with no dependencies of their own, are xlformat, which formats values for
   `TEXT`, and xlio, which reads and writes xlsx files (§9). There are no optional extras; any
   added later (§13) are never needed for correctness.
6. **Complete function coverage** as the long-term goal (Excel has about 500 worksheet
   functions), with a coverage matrix generated from the function registry (§8.4).

### 1.2 Non-goals

- Rendering or formatting cells; the companion packages do that.
- VBA, macros, charts, pivot tables in a workbook being recalculated (`xlrecalc.pivot` computes one
  for a caller, §8.6), data tables (`t="dataTable"`), what-if analysis, Power Query, cube functions
  (they keep their cached values).
- Reaching outside the workbook. `WEBSERVICE`, `STOCKHISTORY`, `TRANSLATE`, `IMAGE`, `RTD` and the
  `CUBE` functions need a provider: the engine never reaches out by itself, by default or from
  anything a workbook says, and they keep their cached values and are reported, as an absent
  function does, unless the caller supplies one (`Functions.override`, §8.5).
- `CALL` and `REGISTER.ID` stay unsupported: a workbook must not be able to name native code for the
  package to run. This can be revisited if a legitimate use and a safe way appear, and someone's own
  extension, running on their own system, may implement them.
- Evaluating links to external workbooks: their cached values in the file are constants.
- Localized function names or separators in formulas: English names, `,` between arguments, `.` as
  the decimal point, as a file stores them whatever the region.
- Structural editing of a loaded `Workbook` (inserting rows or columns, moving ranges). The
  package computes structural edits on a workbook's parts, as Excel makes them, for a program
  that writes the parts itself (`xlrecalc.structure`, over `_grammar/_mover.py` and
  `_structure.py`); the model keeps change tracking (§9.2) and formulas that print back to their
  exact text (§5.2), so references can be rewritten.
- Concurrent mutation of one workbook from several threads.

## 2. Evidence that shaped the design

Measured with prototypes in `bench/` (`proto.py`, `proto_compact.py`) on a workbook of N rows
and 3N+3 formulas: a `=A*2` column, a running-total chain, a sliding-window `SUM` column and
three `SUM` cells over whole columns. Full tables in `bench/results/SUMMARY.md`.

| finding | number | consequence |
|---|---|---|
| Existing pure-Python engines take longer and use more memory on the same workbooks | an order of magnitude or more longer to evaluate and more memory; the measurements and scripts are in `bench/` | 10x to 50x is available |
| A plain Python evaluation loop is fast enough | about 400k trivial formulas per second | CPython is not the bottleneck; structure is |
| Per-cell Python objects are the memory problem | a dict of floats costs 148 B per cell; a per-cell dependency graph about 1.5 KB per formula | no per-cell objects, no per-cell edge lists |
| Formulas are massively repetitive | 16 distinct templates for 3M formulas | compile once per template, store a template id per cell |
| Template deduplication | load 7x faster and memory 9x lower than compiling per cell; 1M rows load in 5.65 s, evaluate in 8.23 s, 1.3 GB peak (`bench/results/SUMMARY.md`) | the core idea |
| Unindexed reverse lookup | changing A1 on 1M rows re-evaluates in 11.3 s, slower than the full recalculation (8.23 s); computing the dirty set alone takes 7.58 s (the same run) | the reverse probe must be indexed (§6.4) |
| Evaluation driven from SQL in phases | 107 s for 30k formulas, quadratic in chain depth | evaluation is Python-driven, in dependency order |
| SQLite as a value store | about 40% throughput cost; 20 B per cell against 148 | a possible optional backend, not the default |
| SQLite R-tree for range reverse lookup | 8.4 µs per lookup against 5.4 µs for a bucketed interval index in Python; 17x slower to build | a Python interval index suffices |
| Numbers stored as 15-digit text | lossy (`0.1+0.2` comes back as `0.3`) | values are stored natively typed |

## 3. Design principles

1. **Templates, not cells.** A formula is normalized into a position-independent template
   (relative references as offsets, absolute references kept absolute), parsed and compiled
   once. A formula cell is a value slot plus a template id.
2. **Dependencies are geometry.** A cell's precedents are derived from its template and its
   position, never stored per cell. Reverse lookups probe the few positions that could
   reference a changed cell, through an index keyed by reference offset (§6).
3. **Python drives evaluation**, iteratively, in dependency order, over the dirty set. No
   recursion: Excel chains are deeper than any recursion limit.
4. **Values are native and typed.** Floats stay floats. Errors are values, not exceptions.
5. **Storage behind an interface.** The evaluator talks to a small cell-store API (§7.5).
6. **Functions are data-described.** Each function declares its arguments and coercion; the
   dispatcher handles coercion, error propagation and array broadcasting (§8.1).
7. **Workbook text never becomes code.** Literals reach compiled templates only through a
   constants table (§5.4).
8. **Excel is the reference.** Correctness is what Excel computes, tested against captures (§10).

## 4. Values

### 4.1 Types

| Excel type | Python representation | notes |
|---|---|---|
| number | `float` | IEEE doubles. Dates and times are serials (1900 system, or 1904 from the workbook). The public API returns `float` for every number: an integral constant read from a file comes back as `2.0`, where openpyxl returns `2` |
| text | `str` | at most 32,767 characters, as in Excel: `&` and `CONCATENATE` cut a longer one there, `CONCAT`, `TEXTJOIN`, `VALUETOTEXT` and `ARRAYTOTEXT` give `#CALC!`, other functions `#VALUE!` (capture `long_texts`) |
| logical | `bool` | distinct from numbers in comparison and coercion |
| error | `ErrorValue` (§4.2) | not a `str` |
| blank | `BLANK` internally, `None` in the public API | distinct from `""` and `0`; coerces by context |
| array | a tuple of rows, each a tuple of values (§7.7) | array constants, array arithmetic, functions returning arrays |
| reference | `Ref` (a sheet and a box), or `Areas` (several: a 3-D reference or a union, §7.3) | exists only during evaluation |

Type tests in the hot path use `type(v) is float` and friends; because `bool` is a subclass of
`int` and Excel's logicals are not numbers, no test uses `isinstance(v, int | float)`.

### 4.2 Error values

Each package has its own error type (`xlformat.ExcelError`, `xlio.ErrorCode`, xlrecalc's
`ErrorValue`), the same in shape and never equal to one another: an error crossing a package
boundary is converted with the constructor. Errors are not `str`: with a `str` subclass, every text
test in the hot path would have to exclude errors first, and a forgotten exclusion would turn `#N/A`
into text silently.

- `ErrorValue`, a small immutable class with `__slots__ = ("error_type", "text")`: the text Excel
  shows and the number `ERROR.TYPE` gives. One text can stand for more than one error: a file's rich
  value can hold `#CALC!` with `ERROR.TYPE` 15, where a computed `#CALC!` is 14, and `#UNKNOWN!` 19
  beside 12, `#VALUE!` 1 and 17 beside 3 (xlio's capture `error_kinds`). The usual pair of each of
  the 17 texts (`#NULL!` 1 to `#N/A` 7, `#GETTING_DATA` 8, `#SPILL!` 9, `#CONNECT!` 10, `#BLOCKED!`
  11, `#UNKNOWN!` 12, `#FIELD!` 13, `#CALC!` 14, `#BUSY!` 16, `#PYTHON!` 19, `#TIMEOUT!` 20) is a
  constant (`ErrorValue.NA`, ...); every pair is interned. A text not in the list (`#EXTERNAL!`
  among them: no form of it in xlio's capture `error_kinds` is an error) or an `ERROR.TYPE` that is
  not a non-negative `int` is a `ValueError`, and a formula's error literal outside the list does
  not tokenize.
- Equality by the pair, never with text or another package's error; the hash is
  `hash((text, error_type))`. `repr()` names the constant or shows the pair.
- Identity in functions (captures `error_text`, `error_pairs`): `ERROR.TYPE` gives the pair's
  number. `UNIQUE` keeps one error of each text, the first, so its key is the text; the exact
  lookups' cache keys follow the same rule by analogy, not by a capture. A criterion that is an
  error counts the cells holding the usual pair of its text only. A criterion's text that is a
  legacy code (`#NULL!` to `#N/A`) is that error; `"#EXTERNAL!"` is text; the text of any other
  newer code matches nothing (over its own error, shown for `#CALC!` only).
- Conversion: from xlio on load (`ErrorValue(e.text, e.error_type)`), to xlio on save (§9.2: a
  legacy error is written as its text, a newer one as `#VALUE!` with a rich value that reads back
  as the same pair, `#GETTING_DATA` as `#N/A`), and from and to xlformat (`from_xlformat`,
  `err.to_xlformat()`) by the pair. A value passed in (`wb.set(ref, value)`) that is an xlformat
  error becomes `ErrorValue`; a plain `str` stays text, as in Excel, where the text `"#N/A"` is
  not an error.
- Diagnostics (which exception, which function was unsupported) are not stored on the value;
  they go into the recalculation report, keyed by cell (§7.6).

In Excel the text `"#N/A"` and the error `#N/A` are different values, and the engine never compares
values of different kinds with Python's `==` nor mixes kinds in one dictionary's keys: comparison
operators, `MATCH`, `COUNTIF`, the lookup functions and every lookup cache dispatch on the type
first. Tests check that the text and the error stay distinct through each of these. Callers who need
the distinction check the type (`isinstance(value, ErrorValue)`); the API documentation says so.

### 4.3 Coercion and comparison

Conversions and comparisons live in a few small modules, each tested against captures
(`tests/captures/*.tsv`, §10); everything stated here is captured from Excel 16.115 for Mac under
Microsoft 365, where every capture made on 16.114 (Office Home & Business 2021) was rerun.

**Number to text** (`_numtext.py`; `&`, the text functions, text comparisons) is Excel's text
form of a number, not a cell format: up to 15 significant digits, rounded with ties down (as
xlformat's 15-digit rule), written out in full when that takes at most 20 characters without
the sign, and in scientific notation otherwise with at least two exponent digits:
`=1/3&""` is `0.333333333333333`, `=1234567890123456&""` is `1234567890123450`, `1E-18` and
`1E+19` are written out, `1E-19`, `1E+20` and `1.23456789012345E-05` are not. The largest double
gives `1.7976931348623E+308` (rounding up would leave the doubles). `TEXT(x,"General")` is
different: it is the `General` cell format (`0.333333333`, `1E-18`), which xlformat computes
(§8.3); suite `number_text` holds both.

**Regional settings** (`_regional.py`; captures `german_text`, `german_text_number`,
`german_currency`, `german_pivot`, `german_cells`, both platforms). What the conversions read of the
viewer's settings is worked out once for each, a `Region`, kept by the settings with every field
filled in: the separators, the order of a date's numbers (the short date's), whether a month's name
may come before the day (the long date's), the months' names, the currency and its place. The rules
below are en-US's; another region changes those parts of them and no other: under German ones
`"1.234,5"` is 1234.5, `"1.5"` is May 1, `=1.5&""` is `1,5`. `DOLLAR` writes the currency by its
patterns, `NUMBERVALUE`'s defaults are the region's separators, `FORMULATEXT` and `ARRAYTOTEXT` write
its list separator (between an array's columns `\` where the decimal separator is a comma), a
criterion's text and a complex number's parts are read as `VALUE` reads them, `CELL("format")` is `D1`
for a short date that begins with the day, and `TEXT` reads its code by the region in xlformat.
One mark may close a half of the day, the decimal separator at the text's end or the point a short
date is written with: `2 PM.` is a time in en-US and German, `2 PM,` in German alone, and `2:30 p.` is
none in Spain. Inside a half of the day such as `p. m.` Excel for Mac takes an ordinary, a no-break or
a narrow no-break space, Excel for Windows only the one its own has: ordinary in Mexico, U+202F in
Argentina, U+00A0 in Colombia (captures `mexican_spaces`, `argentine_spaces`, `colombian_spaces`).
`DATEVALUE` and `VALUE` turn two-digit years at 2029 whatever `two_digit_year_max` says. The order of
text moves in Spanish alone (**Text**, below); `WEEKDAY`, `WEEKNUM`, `CHAR` and `CODE` do not move. A
file's cached texts stay until something computes them again.

**Text to number** (`VALUE`, `+0` and every implicit conversion; suite `text_number`, 516 rows)
accepts surrounding spaces (not tabs or line breaks); a sign; `$` before the number, `€` before or
after it (`5 €`, `-5€`, `(5 €)`; not `5€-`), no other currency sign or name (suite `currency_text`:
27 of them, in 17 forms; a criterion's number takes only `$`); `%` after or before it; parentheses
for a negative (but not `(-5)`); grouping commas when every group after the first has at least three
digits (`1,2345` is 12345, `12,34` is refused); an exponent; mixed fractions (`1 1/2`); Arabic-Indic
digits (not fullwidth ones); dates (`3/4/2025`, `3/4/25`, `2025-03-04`, `4-Mar-2025`, `Mar 4, 2025`,
`4 March 2025`, `Mar 2025`, and `3/4` or `1-2` in the current year, `1/0` as January 2000), times
(`10:30`, `10:30 PM`, `2 PM`, `2:30 p`, `10:30:15.5`, hours past 24 and minutes past 59; with a half
of the day hours 0 to 12, `0 PM` being noon, and minutes to 59; suites `date_marks`, `hour_marks`), `/`, `-` or spaces beside a month's name (`5/Mar/2026`), and a date with a time in
either order. Two-digit years below 30 are 20xx. It keeps the first 15 significant digits and drops
the rest, refuses magnitudes from 1E308 up, and gives 0 below the smallest normal double. `VALUE`
and `+0` agree on every text and differ on logicals: `VALUE(TRUE)` is `#VALUE!`, `TRUE+0` is 1.
`DATEVALUE` and `TIMEVALUE` accept only dates and times, taking the whole and the fractional day.
Texts without a year depend on the date of evaluation; the capture header records the date.

**Comparison** (`_compare.py`; suite `compare`, 1,045 rows): numbers < text < logicals; text
without case (`"straße"="STRASSE"` is TRUE); a blank is 0, `""` or FALSE by what it meets, while an
empty text is only `""`; an error operand gives that error. Values of different kinds are never
compared with Python's `==` (§4.2).

**Text** is folded and ordered by tables a platform has (`_letters.py`, made from the captures by
`tools/letter_tables.py`; Python's `casefold` agrees with neither platform, nor does Excel's own
`LOWER`), all read in `_compare.py`. `FOLDINGS` gives a text its equals' one form: each character by
the table, some a longer spelling (`ß` is `ss`), composed (NFC). `COLLATIONS` gives a folded text's
key: its letters' primaries; then their marks, each with its letter's place; then, on Windows, `'`
and `-`. A region's language adds the letters it has of its own (`text_order`): in Spanish `ñ`,
after `n` (captures `spanish_order`, `mexican_order`, `argentine_order`); a Mac in English with Spain
as its region, `en_ES`, orders as en-US (`english_spain_order`). Spanish is the one captured; every
other language, German too, keeps en-US's order. `text_key` is the two together: equal keys are `=`, and every order of text reads it.
`characters` folds character for character, for `MATCH`, `VLOOKUP`, `SEARCH` and patterns, and
`lower` is `LOWER`, for `TEXTBEFORE` (capture `fold_functions`). A text that is all ASCII needs none
of the tables: its fold is `str.lower`, and letters and digits compare as Python's strings do. The
names of sheets, tables, columns and fields are not cell texts, and stay with `casefold`.

**Lookups and criteria** differ from the operators. An exact lookup (`MATCH` type 0,
`VLOOKUP` FALSE, `HLOOKUP`, `XLOOKUP`) compares numbers exactly, without `comparison_rounding`
(`MATCH(0.1+0.2,{0.3},0)` is `#N/A`), never matches a blank cell, and finds the text `"#N/A"`,
never the error. A `COUNTIF`-family criterion applies `comparison_rounding`, and a criterion
text spelled like an error code (`"#N/A"`, `"#n/a"`) matches that error and never the text;
`"="` matches blank cells only, `""` blank cells and empty texts, `"<>"` everything not blank,
errors included. Lookup caches key values by kind first (`lookup_key`), so the text and the
error can never share a key. A sorted search (`MATCH` 1 and -1, `VLOOKUP` and `HLOOKUP` TRUE,
`LOOKUP`) bisects the cells of the key's kind and stops at one equal to the key, then moves through
that run of equal cells to its end, to its start when descending; equal is the comparison's own
(`ss` and `ß` on Windows). Among equal values and in unsorted data that is not the last cell `<=`
the key (capture `argument_forms`).

**Arithmetic** (`_arith.py`): any result smaller in magnitude than the smallest normal double
is 0; Excel has no subnormal numbers, and reads a subnormal constant from a file as 0. Sums are
taken left to right in plain double arithmetic, no compensated summation, in `SUM` over a range
or over arguments and in a chain of `+` (suite `sums`). Every sum of doubles in the package goes
through `plain_sum`, never Python's `sum`, which compensates its additions from Python 3.12, so
results do not depend on the Python version (`tests/test_sums.py`). `MOD(n,d)` is `n - d·⌊n/d⌋` computed
exactly and rounded once (`MOD(-8,1/3)` is 0.33333333333333287); a negative number to a
fractional power is its odd root when `1/y` is an odd integer (`(-8)^(1/3)` is
-1.9999999999999998, `-exp(y·ln|x|)`), `#NUM!` otherwise. `ROUND` and `ROUNDDOWN`
work on the 15-digit decimal value (`ROUND(2.675,2)` is 2.68); `ROUNDUP` is `ROUNDDOWN` plus
one unit at the last kept place, added in doubles, when digits are dropped
(`ROUNDUP(2.675,2)` is `2.67 + 0.01`, 2.6799999999999997). Capture `rounding` (ties,
near-ties, 15- to 17-digit values, magnitudes from 1E-300 to 1E21, both signs, digits -2 to
10) matches on every row.

**Criteria and dates in functions**: a `COUNTIF`-family criterion equal to a number (3, a cell
holding 3, `"3"`, `"=3"`, `"3.0"`) also matches a text cell whose `VALUE` is that number (`" 3"`,
`"03"`, `"3E0"`, `"$3"`, `"300%"`, `"1/3/1900"`; a date criterion its date's text), while
`"<>3"` matches every cell but the number 3, the text `"3"` included, and `">2"` only numbers
(capture `criteria`, Mac and Windows, every function of the family). The database functions'
conditions follow the same rule, a text that reads as a number being no prefix (capture
`database_family`).
`EOMONTH`
and `EDATE` use the real calendar for month lengths: the end of February 1900 is serial 59, not
the fictitious 60. `TEXT` of a value its date format cannot show (a negative date) is `#VALUE!`
where a cell shows a run of `#`.

**Dates** (`_dates.py`; suites `dates` and `dates_1904`): a year from 0 to 1899 given to `DATE`
has 1900 added (`DATE(1899,12,31)` is December 31, 3799); a month or day out of range moves into
the next or previous one; the last day is December 31, 9999 in both systems; serial 0 is
"January 0, 1900" in the 1900 system (`DAY(0)` is 0).

### 4.4 Quirks

Settings object `xlrecalc.Quirks`, shaped like xlformat's: a frozen dataclass of booleans, all on
by default, with presets `Quirks.EXCEL` (all on; what `quirks=None` means) and `Quirks.STRICT`
(all off). Every quirk has a `QUIRKS.md` entry with the Excel evidence. Names shared with
xlformat mean the same thing in both packages, and when xlrecalc calls xlformat it passes the
shared fields through (`Quirks.to_xlformat`).

| quirk | Excel | strict | shared |
|---|---|---|---|
| `leap_year_1900` | serial 60 is February 29, 1900; `DATE(1900,2,29)` is 60; `WEEKDAY(1)` is 1 (Sunday); date parsing and `YEAR`, `MONTH`, `DAY` before March 1900 follow it | serial `d` is `1899-12-30 + d`; no February 29, 1900 | xlformat |
| `fifteen_digit_precision` | number to text uses at most 15 significant digits (`=0.1+0.2&""` is `0.3`); text to number keeps the first 15 significant digits, truncating (`VALUE("0.12345678901234567")` is 0.123456789012345) | number to text is the shortest text that round-trips the double (`0.30000000000000004`); text to number is correctly rounded | xlformat |
| `comparison_rounding` | the comparison operators and the `COUNTIF`-family criteria treat numbers that agree to 15 significant digits (ties rounded down) as equal (`=0.1+0.2=0.3` is TRUE, `<>` and `>` FALSE); exact lookups do not | IEEE comparison | — |
| `cancellation_snapping` | a formula whose last operation, outside any parentheses, is an addition or subtraction gives 0 when the result is less than 8 units in the last place of its left operand: `=0.1+0.2-0.3` and `=(0.1+0.2)-0.3` are 0; `=(0.1+0.2-0.3)`, `=0.1+0.2-0.3+0`, `=(0.1+0.2-0.3)*1` and `=IF(TRUE,0.1+0.2-0.3)` are 5.55E-17, and `=(0.1+0.2-0.3)=0` is FALSE. `SUM` does the same over its own additions (`=SUM(0.1,0.2,-0.3)` is 0), over an array too; `SUMPRODUCT` does not. An array result follows the rule element by element, in a dynamic array and a legacy array formula alike | IEEE result | — |
| `pivot_wrong_subtotals` | in a pivot table with two data fields or more, a field's subtotals by function under the values field are 0 or `#DIV/0!` in the totals across the other axis, unless a data field keeps the statistic they need | the function over the records | — |
| `pivot_incomplete_totals` | in a pivot table holding a max, a min or a product, a data field's totals across both axes leave out the innermost rows where it holds no number, so a count of texts beside a max has an empty grand total | every record counts, as beside a sum | — |

Matched unconditionally as Excel semantics: `ROUND` and friends rounding the decimal value
(`ROUND(2.675,2)` is 2.68), `=0^0` and `POWER(0,0)` being `#NUM!`, no subnormal numbers,
case-insensitive text comparison, blank as 0, `""` or FALSE by context, truncation of
non-integer arguments where Excel truncates.

The date system is a workbook property (`<workbookPr date1904>`), not a quirk.

## 5. Formulas

### 5.1 Pipeline

Source text → tokens → syntax tree → normalized template → compiled callable.

### 5.2 Parsing and printing

The tokenizer keeps every token's leading whitespace, so joining the tokens gives the source
back exactly, and every node of the syntax tree keeps its tokens, so printing the tree is
joining them: `parse(text).text() == text` for every formula (tests over a corpus written for
this project, over formulas as Excel saved them, and over every formula of the benchmark
workbooks). A reference rewrite changes only the reference token and leaves the rest of the
text as it was, which the reference mover relies on: a structural edit (`xlrecalc.structure`)
rewrites only the references it moves.

The parser is a precedence climber with Excel's precedence, tightest first: the spill operator
`#`, range `:`, `@`, intersection (a space between two references), negation, `%`, `^`, `*` and
`/`, `+` and `-`, `&`, comparisons. Binary operators are left-associative (`=2^3^2` is 64);
negation binds tighter than `^` (`=-2^2` is 4); `,` inside parentheses that are not a call's is
union. Long operator chains are parsed and compiled without recursion; nesting (parentheses,
calls, prefix operators) is limited to 200 levels, well above the 64 levels of nested
functions Excel allows, and deeper text is a syntax error rather than a `RecursionError`.

The grammar covers numbers, strings, logicals, error literals and array constants; A1
references with `$`, ranges, whole columns and rows, sheet-qualified, quoted and 3-D references
(`Sheet1:Sheet3!A1`), external references (`[1]Sheet1!A1`, `[1]!Name`, constants at run time)
and `Sheet1!#REF!`; defined names, including names with `.`, `?` and `\`; structured
references (`Table1[[#This Row],[Price]]`, `[@Price]`); function names with their prefixes
(`_xlfn.`, `_xlfn._xlws.`, `_xludf.`, `_xlpm.` for `LET` and `LAMBDA` parameters, and
`_xleta.` for a function given as a value, §8.2); calls of
a call's result (`_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)`); union, intersection, range, `@` and
`#`. A name is a cell reference only when its column is at most `XFD` and its row at most
1,048,576 (`XFE1` and `A1048577` are names); a name directly followed by `(` is a function
(`LOG10(` is a call, `LOG10` a cell).

**The file form is Excel's own.** Formulas in a file have no leading `=` and carry the prefixes
above. Capture `formula_forms` (`capture/formula_forms.py`, `tests/captures/formula_forms.tsv`)
wrote the corpus (external references left out) into a workbook and had Excel save it. Excel
opened 241 of 249 formulas and wrote 208 back unchanged, among them 64 levels of nested
functions, 255 arguments and an 8,000-character formula. It rewrites number literals in its own
form, keeping the first 15 significant digits and dropping the rest (`.5` as `0.5`, `1E3` as
`1000`, `1.5E-10` as `0.00000000015`, `0.123456789012345678` as `0.123456789012345`, a 30-digit
number as `1.23456789012345E+29`), and computes them from those digits too (capture
`literals`: `=0.30000000000000004` is 0.3 in any context, so the compiled formula holds the
truncated value under `fifteen_digit_precision`), drops a leading `+`, whitespace before and after the
formula and before a comma, turns CR LF into LF, upper-cases cell references, function names
and logicals, drops quotes a sheet name does not need (`'Résumé'!A1` as `Résumé!A1`), and
drops `@` and `_xlfn.SINGLE` in a formula that is not a dynamic array (implicit intersection is
already the rule there). It refuses a file holding the spill operator (its file form is
`_xlfn.ANCHORARRAY(A1)`), the error literals `#SPILL!` and `#CALC!`, a tab, `SUM( )`,
`OFFSET` with a constant as its reference (`OFFSET(5,0,0)`, capture `dynrefs`), `IF` with one
argument or `ACCRINTM` with three (capture `argument_counts`, Excel for Mac and for Windows alike),
and, where a criteria function (`SUMIF`, `COUNTIFS`, `MAXIFS`...), `COUNTBLANK` or `SUBTOTAL` takes a
range, anything but a reference, `#REF!` or a call of a function that can give a reference (`INDEX`,
`IF`, `OFFSET`, `XLOOKUP`...): a constant, an array, another error, an operator's value, or a call
such as `SUM(A1)` or `IFERROR(A1,A1)` (capture `reference_args`).
**Strictness follows the input path, as in Excel.**
- *Reading a file*: a formula Excel refuses in a file is treated the way Excel's repair treats
  it (§9.5): the formula is dropped and the cell keeps its cached value as a constant. Each one
  is listed in the recalculation report.
- *Formulas set through the API* (`set_formula`): what Excel's formula bar takes, in its form
  (`=`, `@`, `A1#`, no `_xlfn.` prefixes). Capture `formula_bar` (`capture/formula_bar.py`)
  typed every corpus formula, in that form, into a cell through AppleScript and had Excel save
  the file. The formula bar refuses what a file may not hold, the error literals `#SPILL!`
  and `#CALC!`, a tab between tokens, `SUM( )`, and a call with a number of arguments its
  function does not take (`ABS(1,1)`, `IFS` with an odd count), so `set_formula` refuses them
  too (`FormulaError`); it keeps leading whitespace, a tab inside a string literal, and the
  rest. It makes no correction, one departure from the formula bar: a formula Excel would complete
  or offer to correct is refused, including `=SUM(A1:A3`, whose closing parenthesis Excel's
  formula bar adds without asking (capture `typed_completion`, Excel for Windows: of 62 inputs, 28
  stored with a closing parenthesis added, 2 controls stored as typed, 32 answered with a box). A
  caller would not see a correction unless reading the formula back, and Excel's rules for them
  would have to be reproduced. The counts are the registry's, but for four functions whose formula
  bar takes other counts than a file's formula is evaluated with (`IF` and `ACCRINTM` need one
  more, `BYCOL` and `BYROW` take one fewer). An argument where a criteria function, `COUNTBLANK`
  or `SUBTOTAL` takes a range is refused as a file refuses it (a number where `COUNTIF` wants a
  range); other arguments the formula bar refuses for their kind, and calls of functions the
  registry lacks, are not refused here.
  (AppleScript sets the legacy formula and at most 255 characters of it, and that path does not
  know `LAMBDA` calls; a file holding `_xlfn.LAMBDA(_xlpm.x,...)` opens and is kept.) Excel for
  Windows, given the same formulas through `Formula2` (the Windows twins of `formula_bar` and
  `formula_bar_ranges`),
  refuses and takes the same ones, and takes the longer ones too.
- *Writing*: always Excel's file form. The **file-form printer** (`_grammar/_fileform.py`)
  turns the formula bar's form into the text Excel writes: function names in upper case with
  the prefix their file form needs (`_xlfn.IFNA`, `_xlfn._xlws.SORT`), `_xlpm.` on `LET` and
  `LAMBDA` parameters, `_xleta.` on a function's name given as a whole argument where a function
  value belongs (`BYROW(A1:B9,SUM)`; a name anywhere else stays a name), `A1#` as `_xlfn.ANCHORARRAY(A1)`, `@x` as `_xlfn.SINGLE(x)` in a
  dynamic-array formula and dropped in a legacy one (where implicit intersection is already
  the rule, §7.7),
  `Table1[@Price]` as `Table1[[#This Row],[Price]]` (Excel refuses the short form in a file),
  number literals in Excel's form (the first 15 significant digits: `.5` as `0.5`, `1E3` as
  `1000`), a leading `+` and the whitespace in array constants and before commas dropped,
  sheet names unquoted where Excel does not need the quotes, trailing whitespace dropped and
  line breaks as LF. The prefixes come from the captures, through `tools/prefix_table.py`:
  `formula_bar` (calls of about 500 function names with 0 to 6 arguments, and with range
  arguments where the formula bar wants them) and `prefixes` (`capture/prefix_probe.py`: a
  call written with and without `_xlfn.`, the form Excel computes being the file form), so 156
  functions. On the corpus the printer gives Excel's own file form for 233 of the 237 formulas
  the formula bar takes: 2 differ where `tests/test_fileform.py` lists why, and 2 are longer
  than the 255 characters AppleScript enters and are not compared; Excel opens a file holding all 245 the API takes
  (`tests/test_excel_live.py`). `display_form`, the inverse, shows a file's formula in the
  formula bar's form (`Workbook.formula`). Formulas that came from the file and were not
  changed are written back byte for byte.

### 5.3 Templates

Normalization rewrites each reference relative to the formula's own cell: a relative row or
column becomes an offset, an absolute one stays absolute, sheet-qualified references keep the
sheet. The canonical template text (R1C1-like) is the deduplication key. xlsx shared formulas
(`<f t="shared" si="0" ref="B2:B100">`) map onto one template directly; array formulas
(`t="array"`) carry their range. Formulas that differ only in spacing share the canonical key and
the compiled code, but each spelling has a template id of its own, whose origin is a cell spelled
so: a cell's text (`Workbook.formula`, `FORMULATEXT`) is rebuilt from its template's origin, and
Excel keeps spaces as written (capture `formula_bar`).

**Load path.** Parsing costs about 9 µs per formula (5.6 µs of it tokenizing) and a template
key 3.6 µs more, measured on the 300,003 formulas of the 100k-row benchmark. A file Excel saved
stores a filled-down range as one shared formula, so it is parsed once. openpyxl writes every
formula as its own text, so the loader derives a template key straight from the raw text
(`_formula/_fastkey.py`, about 1 µs per formula): every reference the tokenizer reads as one is
rewritten relative to the cell (`R[-1]C[0]`, `R$5C$2`), and strings, quoted sheet names and
items, and bracketed parts are left alone. It parses a formula only when its raw key is new.
Because the raw key can be inverted at the cell, two formulas with the same key are the same
formula moved and share the parsed template; a reference the tokenizer reads as a name (a
column past `XFD`, a row past 1,048,576) stays text, so it cannot collide with a reference.
`tests/test_fastkey.py` moves every corpus formula to other cells and checks that equal raw keys
always mean equal parsed keys. Whether Excel refuses a formula in a file (§9.5) depends only on
its text outside the references, so it is decided once per raw key too. When the raw key
was measured, loading openpyxl's 1M-row benchmark file (3M formulas, 4M cells) took 23.6 s with
it and 58.8 s parsing every formula, and 8.5 s from the prototypes' pickled table, which skips the
xlsx reader; the current load times are in `bench/results/SUMMARY.md`.

A sheet is loaded in two stages. As its cells are read, every value goes into the store, a
formula's cached value too, and each formula cell is queued with what the opening rule needs
taken from its text (§7.4); a cell repeating a raw key queued before it on the sheet, whose text
parses, is queued as its position and the key alone, about 16 bytes. The queued formulas are
then compiled sheet by sheet, in the workbook's order whatever order the sheets were read in,
with the same steps in the order read, so the templates, the report and its order are the same
however a `Loader` was fed.

Where the file alone makes every formula computed (`Rule.everything`) and iteration is off, a
`Loader`'s workbook leaves the sheets not fed unread: every reference that names a sheet resolves
it through `Engine.sheet_index`, which loads a sheet not loaded yet (`Engine.need`: read, recorded
and compiled), and `CELL` without a reference loads the active sheet. No cell of a sheet read later
changes how the others load, since every formula is stale. Where the rule answers `"none"` the
same holds, since no formula is stale: no formula lacks a cached value, none is marked, and
volatile ones keep their values; there a sheet is loaded without its formulas, read for its
cached values, and compiled only when its formulas are needed (`Engine.need_formulas`: a cell's
text, the D-functions' criteria, and the whole-workbook operations, which edits join). The
answer comes from the cells fed, or else from `xlio`'s `Sheet.formulas` over the sheets not fed,
through the same code as recording (`_formula_facts`). For `"some"` every sheet is read first, as
the stale cells' dependents may be anywhere. The dependency index is built again if a sheet loaded
while it was being built; the report and a full recalculation load every sheet first.

A template records its canonical text, the compiled callable, its constants table, its reference
list (offsets, anchors, sheets, cell or range), whether it is volatile (§6.3), whether it has
dynamic references, whether it can spill, and which functions it uses (for the
unsupported-function report). Templates are interned per workbook.

### 5.4 Code generation

A template compiles to a Python function `fn(ctx, r, c)` through generated source and
`compile()`: simple, and fast enough (about 400k evaluations per second measured). Nothing else
depends on it; a different backend can replace it per template. The function is straight-line
code, one statement per operation assigning a temporary (`t3 = ops.add(t1, t2)`), so the source
nests at most two levels however deep or long the formula: CPython refuses source nested more
than 200 parentheses deep, and `=A1+A2+...+A300`, compiled as one nested expression, would
already exceed that. Lazy functions (`IF`, `IFERROR`, `IFNA`, `CHOOSE`) compile each later argument as a
function of its own in the same form (`b0(ctx, r, c)`), which `ops.lazy_if` and its siblings
call only for the branch taken (§6.3).

**`LET`** (capture `dyn_let`) is compiled, not called. Its names are resolved at compile time,
innermost first, into a depth and an index, so a name costs a lookup in a small environment, and
only `_xlpm.` names are `LET`'s: a name written without it is a defined name, as Excel reads it.
Each binding compiles to a function of the environment (`b0(ctx, r, c, E)`), evaluated when first
read and kept (`ops.scope`, `ops.force`), so a binding nothing reads is never evaluated, as in
Excel, where one reading the formula's own cell is no circular reference, and one read twice is
evaluated once. A lazy branch inside `LET` takes the environment too (`ops.bind`). A bound range
stays a reference; a legacy formula intersects it where it would intersect the range. With no
calculation after the bindings, the last name is the calculation, as Excel writes it back. A
name bound twice or written without `_xlpm.`, or a number where a name goes, makes Excel refuse
the file. Formulas without `LET` compile as described above.

**`LAMBDA`** (captures `lambda_calls`, `lambda_names`, `lambda_depth`) is compiled as `LET` is:
its parameters are a scope resolved at compile time (`_xlpm.` names, optional ones `_xlop.` in
the list, typed `[y]`), and its body a function of their environment (`b0(ctx, r, c, E)`).
Evaluating `LAMBDA` makes a function value (`ops.closure`) over the environment it is evaluated
in, so a body reads the names around it, `LET`'s and an outer `LAMBDA`'s. Calls of one, as
`LAMBDA(x,x+1)(2)`, through a `LET` name or a parameter, or through a defined name holding one
(`ADDONE(1)`), check the argument count (`#VALUE!` otherwise) and pass arguments as they are,
references and errors included; an argument not given, or given empty, reads as a blank and
makes `ISOMITTED` TRUE. A function value is no cell's value: a cell or spilled element holding
one is `#CALC!`, an operator or function given one `#VALUE!` (except that the `IS` functions
give FALSE, `ISNONTEXT` TRUE, `TYPE` 128, and `IF`'s and `CHOOSE`'s results pass it on to be
called), checked where the registry receives every function's arguments. A call of any other
value is `#VALUE!` (a name holding 5 called); a call of the result of a function that never
gives a function value (`SUM(1)(2)`, which Excel refuses in a file) is reported, not computed. A
parenthesized callee is one too (`(LAMBDA(x,x))(2)` is 2).

Recursion runs on an explicit stack, never Python's: a body that calls a function value is a
generator that yields each call (`ops.request`), and `ops.call`'s loop runs it and sends its
result back; lazy branches and `LET` bindings that call one are generators too, run through the
generator forms of the lazy helpers (`ops.glazy_if`...). Excel stops recursion at a budget,
which the stack charges: each call in progress costs 8 plus 4 a parameter (declared ones,
optional ones included, given or not) and 4 a `LET` name its body binds, and a call that would
bring the total to 65,536 is `#NUM!` (5,461 calls of one parameter, 4,095 of two or of one and
a `LET` name, 3,276 of three). A function that calls a function value itself (`MAP`) starts a
stack of its own, so Python's stack grows only with such functions nested through function
values; Excel takes 20 such calls one inside another and gives `#VALUE!` for the next, and so
does the package (capture `lambda_more`).

The helpers (capture `lambda_helpers`) take a function value as an argument of kind `function`.
`MAP` passes a range's elements as references to their cells and an array's as values, padding a
smaller argument with `#N/A`, one of a single element too; `REDUCE` and `SCAN` go row by row
from their initial value (an empty one a blank) and pass a range's elements as references too;
`BYROW` and `BYCOL` pass each row or column, of a range as a reference; an empty array argument
is `#VALUE!` (capture `empty_args`); `MAKEARRAY` takes positive whole sizes only (2.7 is
`#VALUE!`; an empty size is 1, capture `lambda_more`) and checks its size against the array limit
before any call. A call whose result is not one value (a range, an array of several)
makes the whole result `#CALC!`, except for `REDUCE`, whose last result may be a range that
spills.

**Workbook text never enters generated source.** Strings, numbers, error literals, sheet names,
defined names and array constants from the formula go into the template's constants table `K`;
functions are looked up in the registry table `F` by index, never by the name in the file. The
generated source therefore contains only names chosen by the generator (`ctx`, `r`, `c`, `K`,
`F` and helper names), integer literals the generator formats from Python `int`s, operators and
punctuation. Example: `=A1*2&" units"` at B1 becomes

```python
def _formula(ctx, r, c):
    t0 = ctx.cell(None, r, (c - 1))
    t1 = ops.mul(t0, K[0])
    t2 = ops.concat(t1, K[1])
    return t2
```

with `K = (2.0, " units")`; generated code runs with no builtins.

The test: generated source for every formula of the corpus, including hostile ones (quotes,
`__import__`, `exec`, newlines, `\N{...}` escapes, sheet names such as `'); import os; ('`), is
run through Python's `tokenize`; it must contain no string tokens, only names from the
generator's allowlist and its temporaries, only plain integers, and no nesting deeper than two
levels; string literals and sheet names must reach the compiled function unchanged.

### 5.5 Structured references

`_grammar/_structured.py` (parsing and placing) and `_formula/_tables.py` (resolving, storing
and showing). A structured reference names cells of a table by its parts; given the
table's place it is a box on the table's sheet, fixed but for the this-row forms, whose row is the
formula's own. So the code generator resolves each one into an ordinary reference when it
compiles a template, and the dependency index (§6.1), evaluation, spilling and a legacy formula's
implicit intersection (§7.7) treat it as an A1 box:

- `Sales[Amount]`, `Sales[[#Data],[Amount]]` and `Sales[]` are data rows; `#All` every row,
  header and total included; `#Headers` and `#Totals` that row, `#REF!` where the table has none;
  `[#Headers],[#Data]` and `[#Data],[#Totals]` the rows they join; `[[A]:[B]]` the columns
  between, in either order; no column, every column. Table and column names match without case,
  and `'` escapes the next character of a column name (`Odd'''['#']` is `Odd'[#]`).
- `Sales[[#This Row],[Amount]]` (typed `Sales[@Amount]`) is the column's cell in the formula's
  row, on any sheet, and `#VALUE!` outside the table's data rows; its dependency is a box at
  offset 0 in the row, absolute in the columns.
- A table's bare name in a file (`SUM(Sales)` as stored) is a name, `#NAME?` in Excel; a typed bare
  name is stored as `Sales[]` and shown bare (capture `structured_refs`). `INDIRECT` reads a
  structured reference's text as a formula does, at run time (§6.3).
- Typed formulas (`Workbook.set_formula`) are stored as Excel stores them: every reference names
  its table (an unqualified one, inside the table holding the cell; outside every table it is
  refused), with the table's own spelling of its name, columns and row parts.
  `Workbook.formula` shows them as the formula bar does: `Sales[@Amount]`, `Sales[@[Unit Price]]`,
  and without the table's name for the table holding the cell (`[@Amount]*2`).
- Edits of a table (`xlrecalc.structure`: Convert to Range, a table or a column renamed) rewrite
  the references to it through the same parsing (capture `structure_table_names`, both
  platforms): converted, each becomes its box, its sheet named and every part absolute but a
  this-row reference's row (`S!$C3`); renamed, the table's or column's name follows, escaped. A
  bare name and text are left as they are.
- A formula typed into a table's data row (`Workbook.set_formula`) fills the column, each cell
  reading its own row, when the column's other data cells are empty or it is a calculated column,
  as Excel's "Fill formulas in tables to create calculated columns" does (capture
  `structure_table_names`); `fill_table_column=False` sets the one cell.
- An unqualified reference (`[@Amount]`, `SUBTOTAL(109,[Amount])`), which Excel never stores but
  another writer may, reads the table holding the cell; the template's key then names that table.
  Outside every table, and for a table the workbook lacks, a reference is `#REF!`, as Excel
  takes it on opening, rewriting the formula so (capture `unqualified`, both platforms);
  `evaluate` outside a workbook has no tables, and reports one (§7.6).

The loader reads every sheet's tables before any formula compiles (only on sheets whose
relationships hold a table part, since a sheet's table list takes a pass over its part). A
template's key is its text, so the compiled template holds the tables' places as they were; edits
that change a table recompile the templates that name it.

## 6. Dependencies

No per-cell dependency lists.

### 6.1 The reverse-dependency index

`_deps.py`. A template's reference covers, for a formula at `(row, col)`, a box whose corners are
offsets from `(row, col)` or absolute. For a changed cell `(r, c)`, the formula positions whose
box contains it form a rectangle, found per axis:

- both ends relative (offsets `d1 <= d2`): positions `[r - d2, r - d1]`;
- both ends absolute (`a <= b`): every position when `a <= r <= b`, none otherwise;
- one end absolute `a`, one relative `d` (`$A$1:A5`, a range that grows down a column):
  `[r - d, MAX]` when `r > a`, `[0, r - d]` when `r < a`, every position when `r = a`.

A changed run `[r1, r2]` in one column works the same way with interval ends. The dependents are
the template's formula cells inside the rectangle; each template's cells are kept as row runs per
column, so a rectangle yields runs, found by bisection, not cells. Single-cell references with
both axes relative, the common case, are grouped by offset, and each offset's templates by the
columns their cells are in. What a changed run can reach depends on its column alone, apart from
its rows: the offsets with templates in the column they point to, and the range references whose
template has cells in the columns they reach. That list is made once per column looked up, in the
order the offsets and references are kept, with the rows of each template's cells there, so a
lookup walks only it and skips at once what its rows cannot reach. The lists stay with the index,
an entry for each offset or range reference a column reaches: 113.4 MB where 4,000 different
formulas read the same 100 columns and each column has changed (`bench/index_memory.py`).
References to another sheet apply on the sheets that use the template; a defined name contributes
its own references and those of the names it refers to or calls, each name once, so a recursive
`LAMBDA` name ends. The index is built from the templates and the cells' runs (0.5 s for the 3M
formulas of the 1M-row benchmark) and rebuilt when formulas change, not when values do.

### 6.2 Ranges

Ranges need no index of their own: the rectangle rule of §6.1 covers relative, absolute, mixed,
whole-column and whole-row ranges alike, and the template runs replace the per-instance interval
index the prototypes measured. `tests/test_deps.py` builds random workbooks mixing every shape
(relative cells and boxes, running totals, absolute cells, growing ranges, whole columns and
rows, other sheets, defined names) and checks the index's dependents against brute force.

### 6.3 Dynamic references

`OFFSET`, `INDIRECT` and `INDEX` make references while a formula is evaluated, so their
precedents are not in the template's reference list. Capture `dynrefs`
(`capture/dynref_probe.py`, `tests/test_dynrefs.py`) settles their behavior: `OFFSET`
truncates its offsets, takes an omitted size from the reference, extends up or left for a
negative size, and is `#REF!` for a size of 0 or off the sheet (Excel refuses a file holding
`OFFSET(5,0,0)`, a constant where the reference goes); `INDIRECT` reads A1 text in any case, with
a sheet prefix (quoted where the sheet needs it, though a name beginning with a digit is taken
unquoted, and `TRUE!` unquoted is `#REF!`, capture `lookup_kinds`), a name, or R1C1 text with
relative parts taken from the formula's cell, and is `#REF!` for a leading space, another
workbook or anything else;
`CELL("address")` of another sheet names the book (`[book.xlsx]Sheet2!$A$1`), and
`CELL("filename")` is the file's directory, `/[`, its name, `]` and the sheet. Without a
reference `CELL` reads the active cell of the sheet the workbook opens on (`workbookView
activeTab`, that sheet's `selection activeCell`), from every sheet, as Excel does when it
recalculates a file it opens (capture `cell_noref`, `capture/cell_probe.py`). `INDEX` into a
range returns a reference, so `Z1:INDEX(Z1:Z5,3)` is a range.

**Dependencies found during evaluation.** The scheduler orders by the static precedents
(§7.1); a formula that then reads a formula cell not evaluated yet stops (`_NotEvaluatedError`):
when that cell is on the current path, it is a circular reference (§7.2); otherwise it is
evaluated first and the formula again. Reads are checked only where the static order cannot be
trusted: through references `OFFSET` and `INDIRECT` make (`Engine.dynamic_ref`), and, while a
formula on a static cycle is evaluated, every read. So `INDIRECT("C8")+1` waits for C8,
`INDIRECT("C1")` in C1 is circular, and `IF(FALSE,C5,5)` in C5, a static cycle that evaluation
does not follow, is 5, as in Excel. `IF`, `IFERROR`, `IFNA` and `CHOOSE` evaluate an argument
only when they take it (§5.4).

**Volatility.** The functions the registry marks volatile, as in Excel, are `CELL`, `INDIRECT`,
`INFO`, `NOW`, `OFFSET`, `RAND`, `RANDARRAY`, `RANDBETWEEN` and `TODAY` (`tests/test_volatile.py`
holds this list and the glossary's to the registry). A formula is volatile when it calls one in its own
text or refers to or calls a defined name that does, through other names too (`_opening.py`'s
`Volatility`, the one detector `load` and `RecalcCheck` read; a function name in a string literal
is not a call; capture `volatile_names`). After any change, and at every `recalculate()`, volatile
formulas are evaluated again with their dependents, so a reference that moves follows. A volatile
cell whose cached value a trusting load kept is dormant (`Engine.dormant`) until it is first
computed, as Excel leaves one without the `ca="1"` mark (capture `volatile_edit`): a change does
not make it stale as volatile, and its dependency edges are those of its own text and the plain
names in it, never a volatile name's references, plain ones included. An edit of a cell those
edges reach computes it, the name evaluated as usual; an edit of a cell only the name reads
leaves it, and reaches none of its dependents through it; a dependent computed for another reason
reads its cached value. Once computed (that edit, `Workbook.recalculate(full=True)`, a save,
`xlrecalc.recalculate`), it is volatile as any other, toward a change of a cell it does not read
too. The index keeps a volatile name's edges, flagged, and leaves the dormant cells out of what
they reach when queried, so a cell that stops being dormant needs no rebuild, and dirtying and
the report see the same dependencies. `INDEX` is not volatile; its references stay within its
static range.

### 6.4 Dirty sets as runs, and the acceptance test

A change to a cell high up a long chain dirties a million cells, and the prototype spent 7.58 s
just finding them, cell by cell. A dirty set travels as row runs per `(sheet, column)`, and a
template that refers to its own column above (`C2 = C1 + B2`, a running total) makes every later
cell of its run depend on any earlier one, so a dirty cell of it dirties the rest of its run in
one step. Changing A1 in the 1M-row benchmark dirties 1,000,005 cells as 4 runs.

The walk (`DependencyIndex.spread`) goes a step at a time: the cells it starts from, and the runs
each step finds, are merged into the fewest runs per column before their dependents are looked
up. A lookup walks its column's list of what can be reached (§6.1), whether it starts from a cell
or a run, and a run's dependents are those of its cells together, so many starting cells (the
formulas keeping their value, the formulas a lazy load made stale) cost about one lookup per
column of them, not one per cell.

**Acceptance test** (`bench/engine_bench.py`, 1M rows, 3,000,003 formulas, one process; full
table in `bench/results/SUMMARY.md`): changing A1 must re-evaluate faster than a full
recalculation, and computing what it dirties must take under 1 s.

| | full recalculation | change A1, re-evaluated | its dirty set | change last A |
|---|---|---|---|---|
| prototype, unindexed | 8.23 s | 11.3 s | 7.58 s | 0.92 s |
| the engine | 13.6 s | 5.0 s | 0.14 ms | 0.95 s |

Both conditions hold (both rows on Python 3.11). The engine's full recalculation runs at about
60% of the prototype's speed (220,000 formulas a second): it carries Excel's coercion, error
values, references and snapping where the prototype added floats. Changing the last row re-evaluates its 15 dependents, among
them three `SUM`s over a million cells each, which is where the 0.95 s goes; incremental
aggregates are a later optimization.

## 7. Scheduling and evaluation

### 7.1 Ordering

Two levels, of which the second is built. **Template-level order** when possible: a graph over templates (`T2` depends on `T1`
if a reference of `T2` can land on a cell of `T1`); if it is acyclic, whole template columns
evaluate in order, and a self-referencing template (a running total) in row order. This enables
block and later vectorized evaluation. **Cell-level order** as the fallback: an iterative
depth-first post-order over the dirty set with an explicit stack, as in `bench/proto_compact.py`;
correct for any graph, and what `_engine.py` does. A cell's precedents are the formula cells its
references' boxes hold and the array formulas whose ranges meet those boxes; a sheet's array
ranges are put in column buckets once they have been scanned a few times unchanged, so a sheet
of thousands of array formulas is not scanned in full for every box a formula reads.

### 7.2 Circular references

Detected during evaluation: a chain of cells, each stopped by reading the next, that closes on
itself (capture `static_cycle`). A loop of references through a branch not taken is not a cycle,
wherever its cells sit: Excel finds cycles through the references a formula evaluates, so `=IF(FALSE,A13,5)`
in A13 is 5, and so does the engine. A static cycle is a suspect, evaluated with every read checked,
and only a read of a cell on the current path is circular (§6.3).

With iterative calculation off, as Excel's default, Excel calculates no cell on a cycle and no cell
depending on one. It keeps the value the file holds, on opening, with `fullCalcOnLoad`, after a full
recalculation and after saving (capture `circular_cached`), and a cell with no value is the empty text
(`t="str"` with an empty `<v/>`; captures `circular` and `circular_alerts`). So does the engine, and
the report lists them as circular. After an edit, Excel keeps the values of a loop when a constant
it reads changes, and calculates its cells when the loop is broken; a formula entered on a loop or
reading one is 0, not the empty text (capture `circular_cached`).

When a cycle closes, its cells and every cell depending on them leave the stale set at once, so
evaluation replaces none of their values and `Workbook.value` and the written file agree. They share
one walk (`DependencyIndex.spread`), so that many cycles reading into one chain visit it once. A full
evaluation holds a file's cached values in the store for this. After a change, these cells are
evaluated again, since an edit may have broken the loop. A run that trusts cached values evaluates
nothing, so it changes nothing and reports nothing, whether or not the workbook holds a cycle.

**Iterative calculation** (`<calcPr iterate="1" iterateCount iterateDelta>`; captures `iterate_open`,
`iterate_calc`, `calc_chain`, checked cell by cell in `tests/test_iteration.py`). With iteration on,
the cells kept when a cycle closes (the cycle's and every cell depending on it) are iterated once the
evaluation pass ends, as Excel does:

- A **run** is up to `iterateCount` iterations (100 by default, at most 32,767) and at least one. It
  starts from the values the cells held before the recalculation. A cell with none holds the empty
  text, as an uncalculated circular cell does in Excel: arithmetic on it is `#VALUE!`, and
  `IFERROR` and `ISERROR` see no error in it, while `ISNUMBER` says FALSE (capture `iterate_opening`).
  So `A1+1` alone ends at `#VALUE!`, and a loop whose first cell is `IFERROR(A2,0)+1` ends its first
  iteration with every cell `#VALUE!`, unchanged, and stops there.
- Each iteration computes every one of those cells **in place**, in Excel's order: sheets by name in
  Excel's text order (`a` before `B`, `10` before `9`, `é` before `f`; not tab order or sheet id),
  then by row, then by column. A cell reads what the others hold at that moment, the ones before it
  already updated. Excel's `calcChain.xml` does not change this order (capture `calc_chain`), so the
  engine does not read it, and the writer may drop it. A precedent outside the cycle is computed
  before the run; a cell depending on the cycle is one of the iterated cells, and its change counts.
- A run **stops** after the first iteration in which no number changed by `iterateDelta` (0.001 by
  default) or more: the largest absolute change, over every iterated cell of the workbook, strictly
  below it. A cell's change is `|new - old|`, where an old value that is not a number (an error,
  text, the empty text) counts as 0, and a new value that is not a number is no change: so
  `IFERROR(A1,0)+3` from an error stops after one iteration at a delta of 10 and goes on at 0.001.
- **When a run happens.** Excel runs a loop once on opening (it marks a loop's formulas "calculate
  always", `<f ca="1">`), once for every edit, whether or not the loop reads the edited cell, once
  for every `calculate`, and once on saving (captures `iterate_calc`, `iterate_cached`). The engine
  runs where Excel does, with one departure: a trusting load runs nothing, so the file's values are
  the ones Excel saved, though Excel would run once more on opening it. An evaluating load (a file
  Excel recalculates on opening, `recalc_on_load="full"`, or a loop without cached values) runs
  once, as an opening: the first read that meets a loop evaluates every stale cell first, then runs
  every loop together, so the values read are that run's whatever is read first (capture
  `iterate_reads`: loops apart, of different lengths and read by another, with one stopping test for
  all of them); each edit runs once (the file's `ca="1"` formulas become stale, so a loop a trusting
  load never met runs too); each recalculation runs once; and `Workbook.save` runs once more once a
  loop has run, so saving changes the values in memory as well as the file's, as Excel's saving
  changes what it shows. `recalculate(path)` is a load and a save: for a file it evaluates, two
  runs, which is Excel's saved copy after opening the file, what pandas and openpyxl readers then
  see (checked end to end in `tests/test_iteration.py`, from openpyxl files and from a file Excel
  saved). A limitation: after a trusting load, an edit finds a loop only through the file's `ca="1"`
  marking. A file with cached loop values but no marking, as another tool might write it, does not
  run its loop on an edit unless the edit reaches a cell the loop reads, or until a full
  recalculation (a test pins this, named for the limitation). openpyxl writes no cached values, so
  its files are always evaluated and are not affected.
- A run may make at most `ReadLimits.max_iteration_evaluations` cell evaluations (100,000,000 by
  default; the corpora's largest need is 8,256 cells at 1,000 iterations). Past it, the cells keep
  the values they held and are reported as uncomputed under a label naming the limit. A run starts
  only after its pass has evaluated every stale cell; a run that still read a formula not
  evaluated would be undone the same way, under a label saying so.

What matches Excel exactly: each cell's arithmetic is the engine's, so a run gives Excel's doubles
wherever every function on the loop does; where a function in it is within a declared tolerance,
the result is within that tolerance, and for a loop that converges the stopping iteration can move
when a change lands within a few units in the last place of `iterateDelta`.

Excel recalculates a workbook with iteration on every time it opens it, whatever
`fullCalcOnLoad` says, starting from the cached values (capture `iterate_open`): a cell adding 1
to itself goes from 10 to 110 at the default 100 iterations, a copy saved after that holds 210, and
reopening that copy shows 310. A file the writer has passed through gives the same numbers as the
file it came from, so the writer's `fullCalcOnLoad` changes nothing there. A loop whose cells
have no cached value (`<v />`, as openpyxl writes) ends at `#VALUE!` in Excel, where a loop with
cached values converges.

**Set precision as displayed** (`<calcPr fullPrecision="0">`; capture `precision`, Excel for Mac
and Excel for Windows, which store the same values; checked cell by cell in
`tests/test_precision.py`). With the flag, a formula's numeric result is stored as its cell shows
it, and formulas read the stored value: `1/3` under `0.00` is stored `0.33`, and a cell
multiplying it by 3 holds `0.99`. A number entered through `Workbook.set` is stored the same
way; constants the file holds are not rounded on loading, as Excel does not round them on
opening. The number shown is xlformat's (`NumberFormat.displayed_number`): the section the value
takes, by its sign or a condition, rounds it to its digits half away from zero from the
15-digit decimal, a percent, thousands and a fraction as shown; General, a date, a time and text
keep 15 significant digits. A value a lone condition does not take (`1/3` under `[>100]0.00`)
is stored to that section's digits (`0.33`), as Excel stores it. The loader reads each cell's
style index only in such a workbook, and each style's format is parsed once. Every captured
value matches. An array formula's cells are stored unrounded; whether Excel rounds them is not
captured.

### 7.3 Evaluation context

The engine (`_engine.py`) is itself the context the generated code calls (§5.4): `cell` gives a
cell's value, `cref` and `box` a `Ref` (a single cell passed as a function argument is a
reference, so `ROW(A1)` and `SUMIF(A1,...)` see one, in parentheses too, capture
`argument_forms`; in operators it is the value), `columns` and `rows` whole-column and whole-row
references, `name` a defined name (compiled once, with its sheet scope first; a name for one cell
is a reference, as a name for a range is, capture `names`; its relative parts, stored as from A1,
count from the cell using it and go round past the grid's edge, so `$B1048576` is the row above,
capture `relative_names`),
and `unsupported` the `#NAME?` of a function or feature not implemented,
recorded in the report. It also holds the quirks, the date system, the date that texts without a
year take, and the cell being evaluated, for implicit intersection, `ROW()` and `COLUMN()`. The
operators are one `Ops` object per engine (`_ops.py`). A `Ref` reads through the store without
evaluating anything: the scheduler has already computed what a formula reads. Its non-blank
cells come row-major (the order sums are taken in), and only those are visited, so a
whole-column reference costs what the column holds, not a million positions.

A 3-D reference (`Jan:Mar!A1:A3`) is every sheet from one end of its span to the other by
position, the ends in either order (`Engine.span`); a missing sheet is `#REF!`. Its dependencies
are its box on each sheet of the span, so an edit on any of them reaches it (`RefSpec.sheet`
keeps the span's text; `_spec_boxes` and the dependency index give a box per sheet). As an
argument it is an `Areas`, one `Ref` per sheet, which the registry's `_AREAS` table hands to each
function as capture `three_d` shows Excel reading it (both platforms): the lists of values (`SUM`,
the statistics, `CONCAT`, `TEXTJOIN`) read each sheet as an argument of its own; `LARGE`,
`SMALL`, `PERCENTILE` and `QUARTILE` read every sheet's cells as one array, and `RANK` counts
over them; `IF` returns it as it is; `SHEETS` counts its sheets and `SHEET` gives the first's
position; `MODE` and `SUMPRODUCT` give `#REF!`, `ISREF` and `ISBLANK` FALSE, and the lookup,
criteria and reference functions `#VALUE!`. A function not captured with one is reported as not
computed (`a 3-D reference in RANK.EQ`) and keeps the file's value. As a value, in an operator, in
an array or as a formula's result, a 3-D reference is `#REF!`.

A union (`(A1:A3,C1:C3)`) is an `Areas` too, its areas as written, a nested union's flattened,
an overlapped cell read once for each area holding it (`ops.union`; its dependencies are the
RefSpecs of its areas). Areas on two sheets are `#VALUE!`, and a 3-D reference among them
`#NAME?`, as Excel reads them in a file. The registry's `_UNION_AREAS` table, from captures
`unions` and `union_args` (both platforms) and the union rows of `modern` and `info_family`,
differs from the 3-D one, and may depend on the argument the union is given at (`_ByArg`):
`SUBTOTAL`, `AND`, `OR`, `XOR`, `NPV`, `HSTACK` and `VSTACK` read each area, the order statistics
(`PERCENTRANK`, `TRIMMEAN`, `ZTEST`, `IRR`, `MIRR`), `FREQUENCY`, `TOCOL` and `TOROW` every cell as
one array; `CELL` the first area's first cell, its `"address"` that cell's then each other area's; `CONCAT`, `TEXTJOIN`, `MODE`,
`SUMPRODUCT` and the paired-array, database, date-list, matrix and dynamic-array functions are
`#VALUE!`, the regressions (`LINEST`, `LOGEST`, `TREND`, `GROWTH`) and the array `FILTER`,
`CHOOSECOLS` and `CHOOSEROWS` take `#REF!`, a lookup's table `#N/A`, `ROWS`, `COLUMNS`, `ROW` and
`COLUMN` `#REF!`; a pad or fallback (`XLOOKUP`'s if-not-found, `FILTER`'s if-empty, `EXPAND`'s,
`WRAPCOLS`' and `TEXTSPLIT`'s pad) is the value `#VALUE!`, which a result that does not use it
never shows; `WORKDAY.INTL`'s weekend `#NUM!`; `AREAS` counts the areas, `INDEX`
reads the area its area number names (truncated; below 1 `#VALUE!`, past the last `#REF!`), `N`,
`T`, `FORMULATEXT` and `ISFORMULA` the first area's first cell, and `CHOOSE` passes a union on
as `IF` does. The functions of a value (`TYPE`, `ERROR.TYPE`, `ISERROR`, `ISNONTEXT`, `ISEVEN`)
read `#VALUE!`, which a union is as a value, in an operator, in an array or as a formula's
result. An intersection with a union is the union of the areas that meet, and a range from one
is the range around its areas. `ISREF`, `ROW` and `COLUMN` of a union written in the formula are
known when it is compiled. A function or argument the table does not name is reported as not
computed (`a union of ranges in CELL`).

### 7.4 When cached values are trusted

A workbook loaded from a file starts with the cached values the file holds. The rule:

1. A formula cell's cached value is **trusted** when the cell has one (a `<v>` with content, or
   `t="str"` with an empty `<v/>`, which is the empty string) and the workbook is not one Excel
   recalculates on opening (below: `fullCalcOnLoad`, no `calcPr`, an older `calcId`, no
   `<fileVersion appName="xl">`, a volatile function without `ca="1"`; `recalc_on_load`) and
   the cell is not one Excel recalculates on opening (its formula marked `ca="1"`).
2. Otherwise the cell is **stale**: no cached value (what openpyxl writes, `<v />`), or the
   workbook is one Excel recalculates on opening (openpyxl sets `fullCalcOnLoad` on every file it
   saves), or the cell is marked `ca="1"`, or (under `"off"`) the template is volatile.
3. A cell that depends on a stale cell is stale.
4. A change made through the API makes the changed cell's dependents stale.

`_load.py` applies the rule when it reads a file: shared formulas' dependent cells take
their master's template without parsing, array formulas become anchors whose ranges' cells are
their members (§7.7), data tables keep their cached values (reported), and a formula Excel
refuses in a file becomes a constant (§9.5). Reading a
value evaluates only what is stale among its precedents.

Which cached values a load trusts is Excel's rule on opening a file (capture `open_calc`,
`capture/open_calc_probe.py`: each variant a copy Excel saved, its cached values planted wrong;
what Excel showed on opening was what it saved after): Excel recalculates every formula when the
file has no `calcPr`, has `fullCalcOnLoad`, has a `calcId` below 191028 (Excel 16.115's own is
191029; 191028 and anything higher, 999999 included, is trusted), has no `<fileVersion>` with
`appName="xl"` (the element missing, as openpyxl writes it, its `appName` missing or another name;
its other attributes do not matter). Otherwise the formulas decide (capture `volatile_names`,
`capture/volatile_name_probe.py`, the same method with a defined name or a `ca` mark changed):
Excel recalculates the cells whose formula carries `ca="1"`, the mark it writes on every volatile
cell and every cell depending on one (in 12,719 Enron workbooks every such cell had it), and keeps
the cached values of the rest, a volatile cell without the mark included; a cell calling a
volatile function in its own text without the mark, which only another program writes, makes it
recalculate every formula (decided from the text, also where the parser cannot read the rest of
it). Under iterative calculation the mark is on a loop's cells too, which a trusting load keeps
(captures `iterate_open`, `iterate_cached`), so it is not followed there. `load` and
`recalculate(path)` follow these rules by default (`recalc_on_load="excel"`; `_opening.py`: the
file-level rule in `recalculates_on_opening`, the threshold in `VERIFIED_CALC_ID`, which the
capture sets and is rerun after every Excel update, and the rest in `Rule`, which `RecalcCheck`
reads too); `recalc_on_load="full"` treats every formula as stale and `"off"` trusts every
cached value the file holds but the volatile formulas'. A formula with no cached value is
evaluated in every mode. A `calcPr` without `calcId` counts as none, as in Excel. In manual
calculation Excel shows the cached values on opening whatever the reason, and saves them
recalculated as above (captures `open_calc`, `manual_volatile`; `volatile_names`,
`manual_rand_in_cell`), so a load trusts them and `recalculate(path)`, an opening and a save,
recalculates. Following Excel rather than always recalculating loses nothing: a file openpyxl
writes asks for a full calculation anyway, and where the rules trust a value it is the value Excel
computed. A file xlrecalc wrote with `fullCalcOnLoad` set (the default, §9.2) is therefore loaded
with every formula stale: reading it again costs a full recalculation, never a wrong value;
`full_calc_on_load=False` writes a file whose values a later load trusts.

### 7.5 Cell store

`_store.py`, per sheet: values in a dict keyed `row * 16384 + col`; template ids per column in a
32-bit typed array over the span of the column's formula rows (a dict of row to id for a column
whose formulas are sparse); and per column the sorted rows holding anything and the sorted rows
holding a formula, as 32-bit typed arrays, so a box yields its non-blank cells and its formula
cells by bisection. A cell of the workbook is one integer,
`sheet << 34 | key`, in the scheduler's sets. Array-backed column blocks (typed arrays for
numbers and template ids, side dicts for text and errors) are on the Roadmap (§13), and an SQLite
backend for workbooks larger than memory after that.

### 7.6 Errors and the report

Errors propagate through operators and most functions; `IFERROR`, `ISERROR`, `IFNA`
and the `IS` functions inspect them. An internal exception in a function is caught per cell,
becomes `#VALUE!`, and is recorded in the report with the exception, so one bug never aborts a
recalculation. An unsupported function is listed in the report. A cell using one keeps its cached value when the file
holds one, since Excel computed it, in a full load too, and what depends on it is computed from that. So does a cell
whose formula uses a reference form not implemented, found when the formula is compiled: a reference into another
workbook (`[1]Sheet1!A1`, `[1]!Rate`); `[0]!Rate` is the workbook's own name. A 3-D reference is computed (§7.3).
A lazy read, a full recalculation and the written file then agree on its value.
`Report.from_kept` names them all, so "which values rest on something not computed here?" has one
answer. A change upstream of the formula puts its kept value out of date: it and what depends on it
are not evaluated, keep the values they hold, and move to `uncomputed`. A function not implemented whose
formula reads through `OFFSET` or `INDIRECT` is never evaluated, so what it reads is not known, and any
change counts as upstream of it. A dependent that reads through them is evaluated, and its reads are recorded.
The report describes what evaluation has found so far: `from_kept` names the cells evaluated from a kept value, and
the reads through `OFFSET` and `INDIRECT` are known only once their formulas are evaluated, so a report read before
the cells are evaluated is partial. `Workbook.status` evaluates the cell it is asked about, and a report read after the
statuses of the cells that matter, or after `recalculate()`, is the complete one.
A change that removes the reliance (the formula replaced) takes the cells out of both. A read through
`OFFSET` or `INDIRECT` of such a cell has no static edge, so each evaluation records its boxes, in a
workbook holding such a formula only. A run that trusts cached values and evaluates nothing names
nothing; one that evaluates a cell names it and the formula it rests on. A data table, or an
array formula's range with no formula text, keeps its cached values: `from_kept` names its cells always, and the
cells evaluated from them. `unsupported` counts each cell once for each label it carries.

A formula set through `set_formula` is taken as the formula bar takes it: without its `_xlfn.` prefix it computes and is written with
it. The same text read from a file another program wrote is what Excel reads there, a name it does not know:
`#NAME?`, whatever value the file caches, on both platforms (capture `bare_names`: every name Excel writes with a
prefix but `LET`, called bare), and the report counts the cell under a label that names the prefix (`XLOOKUP written
without the _xlfn. prefix Excel requires; Excel shows #NAME?`). Excel never writes its own names bare, so in a file it
saved (`<fileVersion appName="xl">`), or one holding a VBA project, such a name is a macro's or an add-in's function
that Excel computed: the cell keeps its cached value and is reported, as an unsupported function is. `SORT` and `FILTER` written so make Excel refuse the file (captures `dyn_*`); a bare
`LET`, not captured, keeps its cached value and is reported. A dotted name no Excel has (a
user-defined one, written with Excel's `_xludf.` prefix or another program's, or one Excel's list
lacks, `NONEXISTENT.FUNCTION`) is `#NAME?` in a file Excel did not save, as Excel computes it, so
the form another program writes for a function it cannot export,
`IFERROR(__xludf.DUMMYFUNCTION("..."),x)`, is x (capture `unknown_names`, both platforms); the cell
is reported under a label naming it, and in a file Excel saved the name keeps its cached value.

Cells without a computable value (an unsupported function and no cached value, a caught exception),
and every cell depending on them, are **uncomputed**: the report lists them, and the writer
leaves their cached values as they were (§9.2). The report (`Report`) also lists circular
references, formulas Excel refuses in a file, and unsupported features by name and count.

`Workbook.report` covers every sheet, so it reads every sheet a lazy `Loader` left.
`Workbook.status(cell)` gives one cell's entry in it (`CellStatus`: refused, uncomputed, circular,
kept, computed or constant, in that order, with the cell's own labels, internal error or refusal,
and whether an uncomputed or kept state comes from a precedent) from the sheets read so far: the
cell's own and those its evaluation reaches, since evaluating a formula reads every sheet its
references name, through defined names and in branches not taken, where a static precedent can
lie. The report's passes run over those sheets, as they would over all of them, so the entry
equals the whole report's for that cell; `tests/test_status.py` checks it against an eagerly
loaded twin, and that no sheet is read that neither feeding nor the static references of the
cells read reach. A cell an array formula fills answers with that formula's entry, as the report
names it.

### 7.7 Arrays, spill and implicit intersection

Capture `arrays` (`capture/array_probe.py`, `tests/test_arrays.py`) had Excel compute three
kinds of formula over a block of data: legacy formulas (as openpyxl writes them), each inside the
data's rows and outside them; legacy array formulas (`t="array"` over a declared range, entered
with Ctrl+Shift+Enter); and dynamic-array formulas (`cm` pointing at the dynamic-array cell
metadata, `XLDAPR`), as Excel 365 writes a typed formula. The package computes every one of the
310 captured cells as Excel does.

An array is a tuple of rows (`_arrays.py`). An operation between arrays takes the larger size in
each dimension; a dimension of 1 repeats, and a position past the end of the other operand is
`#N/A` (`{1,2,3}+{1;2}` is 2 by 3, `{1,2,3}+{1,2}` is `{2,4,#N/A}`). A function taking one value
is applied to each element of an array (`SUM(ABS({-1,-2}))` is 3). A cell shows an array's
first element.

**Legacy formulas.** An operator given a range, or a function argument that takes one value,
takes the range's *implicit intersection*: the cell in the formula's row (for a column range)
or column (for a row range), `#VALUE!` outside it. This holds inside the arguments of `SUM`,
`MAX`, `AND`, `IF`, `CONCATENATE` alike: `=SUM(Z1:Z5*2)` in row 3 is `Z3*2`, and `#VALUE!` in row
20. An argument Excel takes as an array is evaluated as one, ranges included: `SUMPRODUCT`'s
arguments, `INDEX`'s array, `ROWS` and `COLUMNS` (registry kind `array`, §8.1), so
`=SUMPRODUCT(--(Z1:Z5>2))` counts. A reference argument given a value instead is `#N/A`
(`MATCH(6,Z1:Z5*2,0)` is `#N/A` in row 3, and `#VALUE!`, the intersection's error, in row 20).
Array constants are arrays everywhere. The code generator compiles these rules: in an array
context (an `array` argument, or an array formula) it turns ranges into arrays (`ctx.arr`); and it
records whether a legacy formula intersects anywhere (`Template.intersects`).

**Functions of a reference.** In an array context `ROW` of a range is one column, a number for
each row, and `COLUMN` one row (capture `array_refs`): `ROW(Z1:AA3)` is `{1;2;3}`, and
`ROW(1:1048576)` a million numbers, not a whole sheet. Outside one each gives its first number:
`=SUM(ROW(Z1:Z4))` is 1 in a legacy formula and 10 in an array formula, and
`=SUMPRODUCT(ROW(Z1:Z4))` is 10 in both. The registry gives such a function another core for an
array context (`in_array`). `CELL` and `N` take a range's top-left cell in every form. A criterion
of the `SUMIF` family and `MATCH`'s key are one-value arguments, intersected in a legacy formula
and taken element by element in an array context, so `=SUMPRODUCT(1/COUNTIF(Z1:Z4,Z1:Z4))` counts
distinct values; `VLOOKUP`'s and `HLOOKUP`'s key are one value in a legacy formula, inside
`SUMPRODUCT` too, and element by element only in an array formula (registry kind `key`, §8.1).
`OFFSET`, `INDIRECT` and `INDEX` given an array make an array of references. As a whole formula
it gives Excel's value (the first reference's cell in a legacy formula; in an array formula
`#VALUE!` from `OFFSET` and `INDIRECT`, the cells from `INDEX`). Passed to another function it is
read by the registry's `_REFERENCE_ARRAYS` table, from capture `array_refs` (both platforms):
"each" applies the function to each reference (`N`, `ROW`, `SUBTOTAL`, `COUNTIF`), "values" reads
the references' values as one array (`SUMPRODUCT`), and `SUM` takes the one in a legacy formula,
the other in a dynamic-array formula (`Engine.formula_form`). In a legacy formula that is not an
array formula, `INDEX` given an array of row or column numbers gives the first one's reference.
Each array of references a formula makes is recorded (`Engine.reference_arrays`); one that a
function outside the table or an operator reads leaves the formula not implemented: it keeps its
cached value and is reported.

After a full recalculation every formula cell either has a newly computed value or is reported:
`tests/test_invariant.py` plants a sentinel in the cached value of every captured formula.

**Legacy array formulas** are evaluated as arrays and fill their declared range: an array of one
row or column repeats across the range, a position past the end of the result is `#N/A`. Their
cells cannot be changed one by one.

**Dynamic arrays** are evaluated as arrays and spill: a result of `r` by `c` fills the `r` by `c`
range from the formula's cell, and the file records it as the formula's `ref`. A non-empty cell in
that range (a constant or a formula) blocks the spill: the formula is `#SPILL!` and fills nothing,
and clearing the cell lets it spill again. So does a range that meets a merged range (the formula's
own included) or a table, and any spill of a formula inside a table (capture `spill_blocks`): a
sheet's merges are read while the file is open where a dynamic array is among its cells (xlio reads
them in a pass of its own over the sheet's part, so not for every sheet), and otherwise when a
dynamic array there first spills, from the file `Workbook` keeps; a path whose file has changed
since loading, or a `Loader`'s closed file, gives none, and such a spill is reported uncomputed
rather than judged without them. A cell set by hand or read from a file makes the dynamic arrays
whose range, or wanted range, holds it stale; they are found through an index of those ranges per
column, kept up to date as the arrays move, so a file of many dynamic arrays is read in time in
proportion to them (a blocked array a trusting load reads from a file is evaluated on loading, to
the same `#SPILL!`, to learn the range it wants). `A1#` (`_xlfn.ANCHORARRAY(A1)`) is the range the
dynamic array at A1 spills into; `@x` (`_xlfn.SINGLE(x)`) is the implicit intersection of `x`. Excel
caches `#SPILL!` in a file as `#VALUE!` with a rich value behind it (`vm`, error type 8); the reader
decodes it, and the writer writes every newer error the same way (xlio's writer). The writer also
marks each blocked dynamic array's anchor `ca="1" aca="1"` and every formula cell reading it
`ca="1"`, as Excel does (capture `clock_marks`), so that Excel, opening a file it trusts,
recalculates them: when the cell in the way is cleared the anchor spills and its readers follow
(capture `errors_written`, a base Excel saved, written with `full_calc_on_load=False`, on the Mac
and on Windows; without the marks the anchor spills but its readers keep their stale values). A cell
given a new value loses its `vm`, which Excel would show over the new `<v>` (`capture/vm_probe.py`);
one still holding the error its rich value stands for keeps it. The other error types decoded are
those xlio's capture
[`errors`](https://github.com/sheetmill/xlio/blob/main/tests/captures/errors.tsv) records (Excel
16.115): 9 `#CONNECT!`, 10 `#BLOCKED!`, 11 `#UNKNOWN!`, 12 `#FIELD!`, 13 `#CALC!`, 15 `#BUSY!`, 19
`#TIMEOUT!`, each the usual pair of its text; a type that names another pair reads as that pair (14
`#CALC!` 15, 16 `#VALUE!` 17, 18 with sub-type 0 `#UNKNOWN!` 19; xlio's capture `error_kinds`).
`ERROR.TYPE` gives the pair's number (capture `error_pairs`), and `#GETTING_DATA` is written as
`#N/A`, as Excel writes it back.

**Functions that make arrays** (`_functions/_dynamic.py`, `_functions/_reshape.py`; captures
`dyn_*`) take their array arguments whole in every formula. A count or other one-value argument
given an array is taken element by element, as an operator is, each element giving the first
value of its result; a range there is lifted too in an array context and intersected in a legacy
formula. `TAKE` and `DROP` of a range give a range, as `INDEX` does, so a legacy formula's cell
intersects it (`=TAKE(Z1:Z4,2)` is Z2's value in row 2 and `#VALUE!` in row 3) and taken element by element they make
an array of references (`#VALUE!` in each element); the others give arrays.

**In the engine** a formula that fills more than its cell is an *anchor* (`Engine.anchors`) with its
range; the cells it fills are *members*, found from the anchors' ranges (an index of row spans per
column, `Engine.member_of`, updated for one anchor when its range changes) rather than stored per
cell. A formula reading a member orders after the anchor, and a member's dependents become stale
with the anchor. A spill that changes size makes the dependents of the cells it reached or left
stale, and evaluation repeats until nothing moves (at most 100 rounds). A read evaluates the stale
dynamic arrays before anything else: a blank cell an array would now spill into, or a formula
reading one, has no edge to it until the array is evaluated, and after an edit Excel shows such
cells with the array's new range whichever is read first (capture `spill_edit`: a spill growing,
shrinking, blocked and free again, a spill reference, a reader on another sheet). An anchor writes
its result into the store element by element, and the writer generates the cells of its range as it
writes them (xlio's `ArrayFill`), so a legacy array over ten full columns (10,485,760 cells) is
computed and written in about 1.8 GiB.

**Size.** Every array a formula makes is checked against `ReadLimits.max_array_cells` (default
10,485,760, ten full columns) before anything is allocated: a range an array formula fills, a
reference taken as an array, the result of an operation between arrays (a column times a row makes
every pair), and the ranges `SUMPRODUCT` walks position by position. A formula that would pass it
keeps its cached value and is reported (§7.6). Excel itself refuses a file declaring an array over
the whole sheet, opens one over ten full columns at a cost of about 3 GB of its own memory, and
computes `SUMPRODUCT` over whole columns without making the array (capture `array_size`).

**Padded arrays.** A range taller than 4,096 rows whose data stops in its upper half, made into an
array where only operators, element-wise functions (`ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`,
`ISNA`, `ISLOGICAL`, `LEN`, `ABS`) and `IF` lie between it and a function that reads padded arrays
(`SUMPRODUCT`, `INDEX`, `LOOKUP`, `XMATCH`, `ROWS` and `COLUMNS`, the dynamic-array functions
`SORT`, `SORTBY`, `UNIQUE`, `FILTER`, `TAKE` and `DROP`, and `SUM`, `COUNT`, `COUNTA`, `MIN`,
`MAX`, `AND`, `OR` and `MATCH` in an array context), is a `Padded` array: the rows down to
the last one holding anything, and one fill value for every cell below. An operator, an
element-wise function or `IF` applies to each element of the rows and once to the fill (over
several padded arrays of one size, to the tallest of their rows), so `D!A:A="x"` is the comparison
of the cells that hold data and one `FALSE`. `SUMPRODUCT` sums the rows, then adds the fill rows'
product as many times as there are fill rows (multiplied when every partial sum is an exact
integer, so the result is the one cell-by-cell summation gives); the others take the fill as many
times as there are fill cells, or once where repetition cannot change the result (`AND`, `OR`). An
exact search tests the fill once, at its first position (`XMATCH` searching back, at its last; a
blank key or a bisection makes `XMATCH`'s array dense); a bisection (`MATCH` with match type 1 or
-1, `LOOKUP`) indexes into the fill's run as if it were there; `INDEX` reads one element where it
is, and makes the array dense when it returns a whole row or column. The dynamic-array functions
take the fill rows as one line: `UNIQUE` counts it as many times as there are fill rows, `SORT` and
`SORTBY` sort it among the rows with data and put the fill rows back in its place, `FILTER` keeps
all or none of them as the fill's flag says, and `TAKE` and `DROP` slice the rows and the fill;
their result is dense, as a spill writes each cell, and stops at the limit on an array's cells
where the dense computation would, and an array read as a list or a result (an index, a count,
`if_empty`) is dense too. The limit counts the rows it
makes, not the range's height. The compiler decides where a padded array may appear: it marks the
`array` and `raw` arguments of a function that reads them and keeps the mark only through operators
and the calls of element-wise functions, so no other function, nor `IF`, `LET` or a spill, ever
receives one. `tests/test_padded.py` computes random formulas twice, padded and dense, and requires
the same value bit for bit.

`SUMIF`, `SUMIFS` and `COUNTIFS` make no array and need no limit: they walk non-blank cells, as
`COUNTIF` does, and so do `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` and `MINIFS`. A blank adds nothing
to a sum. In a count, a criterion that rejects a blank limits the matches to that range's
non-blank cells; otherwise a position fails only where a non-blank cell fails its criterion, and
every other position counts. Their cost follows the cells a sheet holds, over a whole sheet too.
Capture `array_functions` holds Excel's value for 31 formulas of `SUMIF`, `SUMIFS`, `COUNTIF` and
`COUNTIFS` over one column, ten and every column, 10 of them over a whole sheet, and each matches.
Excel takes about two minutes to open `SUMIF(D!A:XFD,"<>5")` and two more to calculate it; the
capture holds no value for `SUMIFS(D!A:XFD,D!A:XFD,"<>5")`, which is as slow and was not run. The
other four functions are captured over smaller ranges only.
`MATCH`, `VLOOKUP`, `HLOOKUP` and `LOOKUP` read a range's non-blank cells likewise, since neither an
exact match nor the bisection of cells of the key's type can land on a blank.
`XLOOKUP` and `XMATCH` do too; a blank key, which finds a blank cell, looks for the first gap.
An exact search reads only as far as its match, so it is circular only if it reaches its own cell
(capture `index_range`); an approximate one reads the whole line. Where a read cannot stop at a
cell not evaluated yet (the store read without checks), the exact `MATCH`, `VLOOKUP` and
`HLOOKUP` compare the cells in one loop over the store, in the order the walk reaches them, and
find the same first match; elsewhere they walk. The loop folds only a text of the key's length
whose last character is one `characters` takes as the key's (`spellings`): `characters` gives one
character for each, so no other text can match. `INDEX` reads nothing, so
`INDEX(C:C,1):INDEX(C:C,3)` in column C is circular only if the range it makes holds the formula.
`tests/test_function_sweep.py`, generated from the registry, runs every function over a whole
sheet of two cells under the memory watchdog, so one that walks a range by position fails there.

**Formulas set through the API** are dynamic arrays, as Excel 365 takes a typed formula:
`=A1:A5*2` spills. Capture `marker_typed` (75 formulas typed by hand into Excel's formula bar
and saved; `capture/marker_probe.py typed`) shows when Excel marks one in the file: when it
spills, or when its legacy reading would take an implicit intersection (`=SUM(Z1:Z3*2)`, a
single value, is marked), or when its text may give an array, whatever the size of its result;
not otherwise (`=SUM(Z1:Z3)`, `=INDEX(Z1:Z3,2)`, `=OFFSET(Z1,0,0)`), and not for an explicit
`@`, which is the legacy meaning: `=@Z1:Z3` is saved as the plain formula `Z1:Z3`. A text may
give an array when it holds an array constant (`={1}`) or calls a function that makes one
(`=SEQUENCE(1)`, `=TRANSPOSE(Z1)`, `=INDIRECT("Z1")`) where the array is carried to the result:
through operators and arguments taken element by element (`=-SEQUENCE(1)`,
`=IF(TRUE,SEQUENCE(1))`, `=ABS(SEQUENCE(1))`, `=OFFSET(Z1,{0},0)`), `N`'s argument, `INDEX`'s
array (`=INDEX(SEQUENCE(3),1)`) and defined names, not through a function that takes an array
(`=SUM(SEQUENCE(3))`, `=ROWS(SEQUENCE(1))`); and when `INDEX` has an index that is not a number
other than 0, or `OFFSET` a height or width that is not a number, so that the size is not in the
text (`=INDEX(Z1:Z1,0)`, `=OFFSET(Z1,0,0,Z1,1)`; not `=OFFSET(Z1,0,0,1,1)`). A call of a
function value may give anything, so it is marked (`=LAMBDA(x,x)(Z1)`, `=ADDONE(1)` through a
defined name, `=ROW(LAMBDA(x,x)(Z2))`, `ROW` and `COLUMN` carrying their reference), and so is
an uncalled `LAMBDA` as the formula's result (`=LAMBDA(x,x+1)`), but not one an operation or a
function takes (`=LAMBDA(x,x)+1`, `=IF(TRUE,LAMBDA(x,x))`, `=ISREF(ADDONE)`); `ROWS` and
`COLUMNS` of a function that calls a function value are marked (`=ROWS(MAKEARRAY(,2,...))`),
unlike `=ROWS(SEQUENCE(1))`: every typed formula of the `lambda_*` captures is marked as Excel
marked it. The registry flags the functions that make arrays (`makes_array`), and a test holds
the flags to the captures: set exactly for the functions a dynamic array spilled from or a typed
call on literals and references marked although it neither spills nor intersects. The writer
does the same: the intersection test reads the dynamic-array text (where `@x` is
`_xlfn.SINGLE(x)`) as a legacy formula, and an unmarked formula is written in its legacy form,
`@` dropped. AppleScript cannot enter such a formula itself: a cell's `formula`, `formula local`
and `value` all enter legacy formulas (capture `marker_value`).

## 8. Functions

### 8.1 Registry

`@function("ROUND", "number", "number")` (`_functions/_registry.py`) registers a function under
its file-form name (`_XLFN.IFNA` for functions newer than Excel 2007) with the kinds of its
arguments: `number`, `text` and `logical` convert one value (§4.3), `value` takes one value as
it is, `raw` passes references and arrays untouched, `array` too and has its argument evaluated
as an array even in a legacy formula, and `branch` (the results of `IF`, `IFERROR`, `CHOOSE`)
passes it untouched but element by element when the call is; the last kind repeats for
variadic functions. When an argument of a one-value kind is an array, the function is applied
to each element (§7.7). The wrapper checks the argument count, converts, returns the first error among
converted arguments unless the function inspects errors itself, and calls the core function,
which contains only its own logic. One module per Excel category. The first functions were chosen
from `tools/function_frequency.tsv` (§10), whose counts come from workbooks of about 2001: it says
nothing about how much functions newer than that are used.

Results are compared with Excel's bit for bit. A function that stays a few units in the last place
from Excel after a fixed time spent fitting its last bits declares a tolerance (`ulps=4,
ulps_reason=...`): the capture tests accept a row within it, count it apart from the exact matches,
and use the largest tolerance among the functions a formula calls, except in a formula that also
rounds, compares or formats (`ROUND`, a comparison, `&`, `TEXT`, a lookup or criterion), where a few
units can change a visible digit and the row must match exactly or be a listed deviation. A
tolerance is a test concept only; the engine computes one value. `QUIRKS.md` lists each one as a
known deviation, and the coverage page (`docs/coverage.md`) gives each function's declared
tolerance, from the registry. The iterative functions `IRR`, `RATE` and `YIELD` declare a
relative tolerance instead (`rel=1e-9`), since Excel itself guarantees their results only to its
documented stopping tolerance; rows within it are counted apart from exact and ulp matches, under
the same guard. So do the beta, gamma, chi-squared, F and t distributions, their inverses and tests,
from 1E-15 to 1E-12, each its largest difference from Excel on the capture rounded up to a power of
ten: they rest on the incomplete beta and gamma functions, continued fractions, series and
asymptotic expansions whose results differ from Excel's by more than a few units in the last place
where a tail is small or an inverse is a search, which neither side computes to the last bit. Where
either side is exactly 0 no relative tolerance applies, and a row past a function's tolerance is a
listed deviation, never a reason to raise it.

### 8.2 Status and behavior

`docs/coverage.md` lists every function Excel has and its status, with the captured evidence for
each, generated from the registry and the captures (`tools/coverage.py`). Each registered function
declares a status: `implemented`, or `partial` with a note on what is missing; a function Excel
has that is not registered is absent. Excel's function list (`capture/functions_list.py`, the
names the `formula_bar` capture typed) lets the matrix list the absent ones too.

Behavior that is not the obvious reading, each from its capture:

- The financial functions (capture `finance`): Excel computes the growth factor
  `(1+rate)^nper` by repeated squaring for a whole number of periods and as
  `exp(nper*ln(1+rate))` otherwise, takes any nonzero type as payments at the start, and gives
  `PPMT` from the closed form `-rate*(pv+fv)*(1+rate)^(per-1)/((1+rate)^nper-1)` rather than as
  `PMT` minus `IPMT`, so late periods at high rates keep their precision. `VDB` depreciates the
  asset left at the start period by period from there.
- `IRR` (captures `iterative`, `iteration_steps`): Newton's method from the guess (0.1 by default)
  on `1+rate`, halving rather than stepping to `1+rate <= 0`, until a step is below 1E-7 (29
  iterations), `#NUM!` otherwise. `RATE` (captures `iterative`,
  `iteration_steps`, `rate_method`) has its own method, given in its docstring: Newton's method on
  the future-value form of the annuity equation, `#NUM!` where a step reaches a rate of -100% or
  below or multiplies the equation's value by more than 45,000, 140 iterations. Excel's iterates
  rest on its own NPV and are not reproduced bit for bit: these functions and `YIELD` declare a
  relative tolerance of 1E-9 (§8.1), and the rows beyond it are listed with their reasons.
- `XIRR` (captures `iterative`, `iteration`, `xirr_method`, `xirr_nan`, `xirr_sign_rules`): not
  Newton's method but bisection, reproduced bit for bit with no tolerance. XNPV over dates truncated
  to whole days is evaluated in increasing order at -1 and -h (when -h > -1), 0, h, 2h, 4h, ... to h
  × 2^70, where h is the guess's size (1E-5 for 0) and a negative guess stops at 0; at -1, where
  XNPV is -inf + inf, the point takes the sign of the latest flows (the limit). The first sign
  change toward the first flow's sign is bisected; one the other way is passed over at or below 0
  and gives `#NUM!` above it; bisection returns the midpoint once the bracket is narrower than 1E-8
  × (1 + |a| + |b|). Flows with a root at 0, and the negative brackets of some roots, are not
  reproduced (`QUIRKS.md`). `XIRR` reads text dates and dates in any order after the first, unlike
  `XNPV`.
- Regression over several x columns (captures `linest_multi`, `linest_ill` and `linest_shift`, Mac
  and Windows alike): `LINEST`, `LOGEST`, `TREND` and `GROWTH` fit by a Householder QR
  decomposition with column pivoting, as LAPACK's `dgeqp3` computes it
  (`_functions/_regression.py`). With a constant, the x columns and y lose their means first, and
  the constant is the mean of y, plus the fitted coefficient of a column of ones, less each slope
  times its column's mean; Excel's slopes are the same to the bit with a column shifted to 1E6 or
  1E8, and with the columns permuted. The column of ones comes last in the design and is swapped
  to the front, so `[x1, x2, x3, 1]` is factored from `[1, x2, x3, x1]`; each step then takes the
  column with the largest remaining norm, the first in that order on a tie, at every step up to
  the last row. Columns are kept up to the first whose diagonal entry is at most 1E-6 of its own
  norm: that column is collinear with those before it, and it and every column factored after it
  (an independent column at 1E-8 of the others' scale included) have coefficient and standard
  error 0, each adding one to the residual degrees of freedom. An all-zero column, or one holding a
  single value beside the constant, has coefficient 0 but keeps its place: the degrees of freedom
  stay, and the residual sum of squares is read after every column's place, as Excel reads it
  (QUIRKS.md). With as many rows as kept columns, the standard errors and sey are 0, r2 is 1 and
  F `#NUM!`. A blank, text or logical among the inputs is `#VALUE!`; x is given in columns beside
  a y column, or in rows beside a y row. `LOGEST` and `GROWTH` fit the logarithms of y. One x
  column keeps `LINEST`'s own sums about the means (capture `statistics`), and `LOGEST` and
  `GROWTH` take the same sums over the logarithms (capture `empty_args`: with x omitted or given
  as one column, their results are Excel's to the bit this way, and not by the QR decomposition).
- Day counts and coupons (capture `bonds`): `DAYS360`'s US method and `YEARFRAC` basis 0 differ at
  the end of February; actual/actual takes year lengths from the calendar (1900 has 365 days
  there); coupon dates step back from maturity keeping its day (the month's last day when maturity
  is one); basis-1 `COUPDAYS` is `EDATE` from the previous coupon date; `PRICE` and the durations
  take the days to the next coupon as `COUPDAYS - COUPDAYBS` in every basis; and `YIELD` with one
  period left uses Excel's closed form with A as `COUPDAYBS`, E as the actual period in bases 1 to
  3, and the days to redemption in the basis's own count. A logical settlement or maturity is
  `#VALUE!` in these functions, as in the other Analysis ToolPak functions; a coupon period that
  would begin before the calendar's first year is `#NUM!`, except in `COUPDAYS` outside basis 1,
  which needs no coupon date and gives the period's length. The odd-period functions and
  `ACCRINT` (capture `bonds_more`) sum quasi-coupon periods by Excel's own steps: `ACCRINT` steps
  from the first interest date and walks back from settlement's period to issue; `ODDFPRICE`
  steps back from the first coupon, and `ODDLPRICE` forward from the last interest date, each
  period from the one before without the end-of-month rule; `ODDLPRICE` and `ODDLYIELD` count
  basis 0 as the securities industry's 30/360; QUIRKS.md lists where these depart from the
  documented formulas.
- `WORKDAY`, `NETWORKDAYS` and their `.INTL` forms (capture `workdays`): weekend codes 1 to 7 and
  11 to 17 or a seven-character mask, holidays as a range or array, logical arguments `#VALUE!`, a
  day count floored; Excel also computes `_xlfn.WORKDAY.INTL`, so both spellings are registered,
  while the file form has no prefix. `HOUR`, `MINUTE` and `SECOND` round to the nearest second.
- The A forms of the statistics (`AVERAGEA`, `MINA`, `MAXA`, `STDEVA`, `STDEVPA`, `VARA`, `VARPA`;
  capture `statistics`) count text in references as 0 and logicals as 1 or 0; in an array
  constant only `AVERAGEA` counts them.
- `TRANSPOSE` (registry kind `matrix`): a range in a legacy formula is intersected first, even
  inside `INDEX` or `SUMPRODUCT`, as in Excel.
- `CHAR` and `CODE` use the platform's set with en-US regional settings: Mac OS Roman on the Mac,
  Windows-1252 on Windows (captures `codepage` and `windows/codepage`). `RAND` and `RANDBETWEEN` are
  volatile, and `RANDBETWEEN` rounds both bounds up.
- The database functions (captures `misc`, `database_family`): a text condition matches by prefix;
  a computed criterion is evaluated for each record in the criteria cell's place, the template
  called with the record's row so that references with a relative row move. On the database's
  sheet such a reference reaches only the records: while a record that moves one outside them is
  evaluated, the engine's `cell`, `cref` and `box` are wrapped on the instance to clip it (a
  range to its cells among the records, a reference with none `#VALUE!`), so the hot path pays
  nothing. References with absolute rows, and those to another sheet, are read where they
  are written; the call's dependencies are its arguments and the criteria cells' own. The result is TRUE, a number other than 0, or the
  text "TRUE"; anything else, an error included, does not match.
- `INDEX` with a 0 index gives a whole row or column, and into a range returns a reference; its
  area number picks an area of a union (§7.3), and of one range is 1 (below 1 `#VALUE!`, above
  `#REF!`).
- `SUBTOTAL` reads the rows the file marks hidden, and a row of zero custom height (`ht="0"
  customHeight="1"`), which Excel takes as hidden: codes 101 to 111 leave out every hidden row,
  and 1 to 11 do too when a filter is hiding rows on a sheet the call names (captures
  `hidden_rows` and `row_heights`).
- `CELL`'s kinds that read the cell's formatting (`format`, `width`, `prefix`, `protect`,
  `color`, `parentheses`; captures `cell_format` and `cell_width`, Excel for Mac and Excel for
  Windows, which agree but for widths) read the file's styles. The loader reads each sheet's
  style indexes and column widths in one more pass over the file, only where some formula calls
  `CELL`; a sheet read later gets them when first needed, while the file is open (`_cellinfo`).
  `format` classifies the number format's first section: `G` for General, a fraction, text, `@`,
  or a date or time it does not name; `F` and the decimals, `,` and the decimals where digits
  are grouped (a currency symbol as itself changes nothing: `$#,##0` is `,0`), `C` and the
  decimals where the first section holds the quoted text `"$"` or the format is a built-in
  currency, ids 5 to 8 (capture `cell_currency`), `P` for a percent, `S` for scientific notation; dates `D1` (day, month, year), `D2` (day, month), `D3` (month, year),
  `D4` (month, day, year), `D5` (month, day), times `D6` to `D9` (`h:mm:ss AM/PM`, `h:mm AM/PM`,
  `h:mm:ss`, `h:mm`), by the order of the parts from the first, a weekday counting as a day
  (`dddd, mmmm d, yyyy` is `D2`), elapsed time `G`; `H` for `;;;`. A color in the negative
  section appends `-` and makes `color` 1; a parenthesis in the first section, plain or escaped,
  appends `()` and makes `parentheses` 1. `prefix` is a text constant's alignment mark (`'`, `"`
  right, `^` centered, `\` fill), empty for a number or a blank; `protect` the locked flag;
  `width` the column's width in whole characters of the workbook's Normal font, the Column Width
  dialog's width as xlformat's column model gives it for that font on the platform (the file's
  width snapped to whole pixels on Windows, whole points on the Mac), rounded half up, 0 for a
  hidden column, and whether the column has no width of its own, a `defaultColWidth` included
  (capture `cell_width`: eight Normal fonts on both platforms, 42 of 1,152 widths differing
  between them). Reported rather than guessed: a date format with a locale tag other than the
  three captured (`[$-409]mmmm d, yyyy` is `D2`, where `mmmm d, yyyy` is `D4`), a color and a
  parenthesis together, a formula's or a logical's prefix, a width under a Normal font xlformat
  does not measure, and a workbook made through the API, which has no styles.
- `N` takes a range's top-left cell and an array element by element; `LOOKUP` has its vector and
  array forms and extends a result range past its end (capture `n_lookup`).
- Regular expressions (capture `regex_family`): Excel's are PCRE2's with Unicode classes on
  (`\d` takes `٣`, `\w` `é`, `\s` a no-break space), which Python's `re` gives for text patterns.
  `_regex.translate` rewrites, in one pass, the syntax `re` spells differently (`\h`, `\v`,
  `\R`, `\N`, `\z`, `\Z`, `\Q...\E`, `\x{...}`, POSIX classes, PCRE2's group names, a leading
  `(?-i)`) and refuses what it has no faithful rewriting for (`\K`, `\p{...}`, `\X`, branch
  reset, recursion, a look-behind of varying length, flags set inside the pattern): such a call
  is reported, never guessed. A pattern nested deeper than 250 parentheses is `#VALUE!`, as
  PCRE2 refuses it.
- The match limit (capture `regex_limit`): Excel gives `#VALUE!` past about 1,000,000 PCRE2
  steps, in exponential and polynomial searches alike (`^a*a*a*a*a*$` is FALSE at 67 characters
  and `#VALUE!` at 68). `re` runs in this process and has no limit, so before each search
  `_regex_screen` estimates its worst case from the pattern's shape (read by the stdlib's own
  parser) and the text's length; a search whose estimate passes 1,000,000 is not run, and the
  cell is reported and keeps its value. A repetition that can split its text more than one way
  (a nested quantifier, branches that can start alike or match nothing, a backreference) counts
  `(1 + depth) ** n` from each start, unless its body has a fixed width or is closed by a
  character nothing else in it matches; otherwise `k` unbounded quantifiers in a row that can
  take each other's characters, closed by something after them that can fail, count `n ** k`; a
  quantifier with nothing after it that can fail counts nothing; an unanchored search starts at
  each of `n + 1` positions. The bound is an estimate, not PCRE2's step count: it errs toward
  reporting, and PCRE2's own optimizations (its check for a required character, its possessive
  rewriting) let Excel answer some searches it reports.
- The newer and criteria functions (capture `modern`): `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` and
  `MINIFS` walk non-blank cells (§7.7); `LARGE` rounds `k` up and `SMALL` rounds it down; `IFS`
  and `SWITCH` evaluate only what they take; `XLOOKUP` and `XMATCH` take every search mode and
  match mode, regular expressions (mode 3) searched case-sensitively in each cell's text with a
  linear search only (capture `regex_family`). `XLOOKUP`'s result is a reference, so
  `XLOOKUP(...):A9` is a range. Their next-smaller and next-larger searches order numbers, text,
  logicals and a blank key last; a blank key finds a blank cell.

- `GROUPBY` and `PIVOTBY` (captures `dyn_groupby`, `dyn_pivotby`, `empty_args`, Mac and Windows
  alike; `_functions/_groupby.py`): rows are grouped by their keys as `UNIQUE` compares them,
  the first spelling met shown, a blank key a group of its own shown as 0 and sorted last in
  either direction; groups are ordered field by field, and a sort by a value column keeps equal
  values in key order. The function receives each group's values as a column of values, and a
  function of two parameters (`PERCENTOF`, a `LAMBDA` of two) the values it is relative to as
  well: in `GROUPBY` the whole column, in `PIVOTBY` those `relative_to` names (the column's,
  the row's, all, or the same row's or column's under the parent group). A total applies the
  function to every value it covers; a result that is an array is `#VALUE!`. A function is
  given by its name (`SUM`), which a file writes `_xleta.SUM` without the function's own prefix
  (`_xleta.STDEV.S`): it compiles to a function value that calls the registered function
  (`_formula/_codegen.py`, `eta_function`), anywhere a function value belongs (`BYROW`, `MAP`,
  `REDUCE`), and `HSTACK` of function values alone is a row of them, so `GROUPBY` can take
  several functions. `QUIRKS.md` lists what no capture shows, which is reported.

- `INFO` (capture `info_types`, Mac and Windows): its type text in any case, nothing else
  (`" system"` is `#VALUE!`). `system`, `release` and `osversion` are the platform preset's
  (`INFO_PRESETS` in `_functions/_reference.py`: the Excel the preset is, `release` being the
  build on the Mac); `recalc`, `origin` and `numfile` the workbook's (`Engine.info_state`, read by
  the loader: its calculation mode, `$A:` and the top-left cell its active sheet's view shows,
  its worksheets, as when it is the only workbook open; a workbook made through the API is a new
  one); the memory types `#N/A`. `directory`, the machine's current folder, a calculation mode
  other than automatic and a view with panes are reported, as is any of the workbook's kinds
  outside a workbook (`evaluate`); an override of `INFO` returning `BUILTIN` for the rest supplies
  them (§8.5).

- `EUROCONVERT` (capture `windows/euroconvert_typed`): the Euro Currency Tools add-in's function,
  which a file holds as `[1]!EUROCONVERT(...)`; the name alone is `#NAME?` on both platforms
  (`windows/euroconvert_family`). Each currency's fixed rate and decimals (`EURO_RATES` in
  `_functions/_bonds.py`); an amount in euros reached by division is cut to 15 significant
  digits, a product kept as computed; the result rounded to the target's decimals unless at
  full precision; between two national currencies through the euro, rounded first to the
  triangulation precision (a whole number of 3 or more, as VBA's `CInt` rounds it). Its
  arguments convert as VBA converts them (TRUE is -1, an error `#VALUE!`).

Structured references are resolved when a formula compiles (§5.5).

### 8.3 The xlformat seam

xlformat is a required dependency, imported normally.

| function | how |
|---|---|
| `TEXT(value, format)` | `xlformat.text_function` with the shared quirks and the workbook's date system; the `ExcelError` it returns (a format Excel refuses, a value the format cannot show) becomes the `ErrorValue` of its pair |
| `DOLLAR`, `FIXED` | built in |
| `&`, text coercion of numbers | built in: Excel's text form of a number is not a cell format (§4.3) |
| `VALUE`, `DATEVALUE`, `TIMEVALUE`, implicit text to number | built in: parsing is not formatting, and xlformat has no parser (§4.3) |

`DOLLAR` and `FIXED` round the 15-significant-digit decimal a number shows, half away from
zero as `ROUND` does, and write it with grouping (unless `FIXED`'s third argument says not),
up to 127 decimals, digits past the fifteenth as zeros (`FIXED(1.5E20)` is
`150,000,000,000,000,000,000.00`); `DOLLAR` puts a negative in parentheses, and keeps them on
a negative that rounds to zero when its decimals are 0 or more (`DOLLAR(-0.004)` is
`($0.00)`), while `FIXED` drops the sign; an empty decimals argument means 0 in `DOLLAR` and
2 in `FIXED` (capture `textfmt`). `TEXT` differs from cell display: `TEXT(1234.5,"*-0")` is
`1235` (the fill is dropped), `TEXT(1234.5,"0_)")` is `1235 ` (the `_x` space is a real
space), and a format Excel refuses in a file (`0.00e+00`) gives `#VALUE!`; text that reads as
a number or a date is formatted as that number (`TEXT("12","0.00")` is `12.00`), an empty
format gives the empty text for a number (`-` for a negative one) and leaves text and logicals
as text, a logical format is `#VALUE!`, and a format of a quoted `#` alone is that text
(`TEXT(1,"""#""")` is `#`, `-#` for -1). The seam converts text that reads as a number
and refuses a logical format; xlformat's `text_function` does the rest as `TEXT` does it.
Capture `textfmt` (24 values in 39 formats and argument kinds) covers them, every row
matching, `b` as the Buddhist-era year included (`TEXT(12.5,"abc")` is `a43c`); and
`TEXT(x,"General")` matches Excel's `General` on every row of `number_text`, a three-digit
exponent included (`2.2251E-308`).

### 8.4 Coverage matrix

`tools/coverage.py` joins the registry, Excel's function list and the capture suites: per
function its category, status, note, the captured rows that call it (a row counts for every
function in its formula), how many match exactly, are within its declared tolerance or are
listed deviations, the tolerance, and its fidelity class, with a count per class at the top:
exact; last bits (a tolerance in units in the last place, the bound in its row); relative
tolerance (the bound in its row, the iterative functions' marked as Excel's own stopping
tolerance); non-deterministic (`RAND`, `RANDBETWEEN`, `RANDARRAY`); partial; needs an override
(the functions that need something outside the workbook, §8.5); not implemented. It writes
`docs/coverage.md`, a page of the
documentation; `tests/test_coverage.py` fails when the committed page is out of date. The
tool runs in the repository, since it needs the captures and the capture tests.

### 8.5 Overrides and custom functions

A caller's `Functions` object (`_custom.py`) holds overrides of Excel's functions and custom
functions. It belongs to the workbooks and formulas it is given to (`functions=`), never to the
process: each engine copies it and compiles against `ChainMap(its entries, the platform's names,
REGISTRY)` (§8.1), so templates need no recompiling and a later change reaches no engine already
made. Registration raises `ValueError` for a name that is not one of Excel's (an override) or is
(a custom function), and for the forms compiled specially (`IF`, `IFS`, `LET`, ...).

An override is called where the built-in's core would be, through the same wrapper
(`rewrap`): the argument count checked, each argument converted by its kind, one-value
arguments applied element by element, the first error returned; only the types become public
(`None` for a blank, `OMITTED`, rows of values, a `Reference` whose `values()` reads it, a
callable for a function value). A function Excel has and the package does not compute
(`WEBSERVICE`) takes its arguments as given. The result is converted back, `#VALUE!` for a type
no cell holds; `BUILTIN` falls back to the package's own computation, and `UnsupportedError`
declines the call, which is then reported and keeps its value. An exception is, inside a
workbook, the cell's `#VALUE!` and an entry of `Report.exceptions`, as any function's; from
`evaluate` it propagates.

A custom function serves a name Excel does not have, in each form a file gives it: a bare name (a
workbook's VBA function), `_xll.NAME`, `_xludf.NAME`, and `[n]!NAME`, a call into another workbook,
as a file holds an add-in workbook's function (`BookCalls` in `_functions/__init__.py`; `[n]!EUROCONVERT` is the
Euro Currency Tools add-in's own, computed, §8.2). Excel's own names are refused, so one never
shadows a built-in: a file writes a built-in of Excel 2007 and later with its `_xlfn.` prefix and a
macro's function of the same name without it (`_engine.bare_label`), and an older built-in's name is
the built-in. It receives every argument evaluated (one cell as its value, a range as rows, as
VBA's `Range.Value`), never element by element. A workbook's own `LAMBDA` name is a defined name
and wins.

Overrides and volatility: an override keeps the built-in's volatility unless it says otherwise; a
formula calling one made volatile is volatile, and one whose only volatile calls are overrides
made not volatile is not. A formula calling an overridden function is evaluated on load, its
cached value having come from Excel's own function, whatever the opening rule (§7.4) trusts,
except with `recalc_on_load="off"`, which still evaluates nothing the file has a value for.
`Report.notes` says which. `Report.reasons` classes each label of `Report.unsupported`: a function
needing an override (`WEBSERVICE`, `RTD`, the `CUBE` functions...), another not implemented, a
custom function not supplied, a call an override or a custom function declined, a limit, or a
partial case.

The regular-expression engine is one of the object's parts (`Functions(regex=)`): a
`RegexEngine` whose `compile` gives a `CompiledPattern` (`groups`, `groupindex`, `search`,
`finditer`) of `Match`es, the shape of `re.Pattern` and `re.Match`. `REGEXTEST`, `REGEXEXTRACT`,
`REGEXREPLACE` and the lookups' match mode 3 keep Excel's argument rules (modes, occurrences,
groups as arrays, the replacement's references) and only search through it, unless one of them is
overridden. `ValueError` from it is `#VALUE!`, `UnsupportedError` a reported cell. The package's
own engine is `re` after `_regex.translate` (§8.2), whose match-limit estimate applies to it
alone: another engine keeps its own limit.

### 8.6 Pivot tables

`xlrecalc.pivot.compute` gives what Excel's refresh of a pivot table made from one range of a
workbook gives, or with `order="build"` what Excel first builds: row, column and page fields;
Excel's eleven summary functions, shown as they are or as another value (Show Values As); compact,
outline and tabular form; subtotals at the top, the bottom, off or by function, and grand totals;
sorts by name, by Excel's lists or by a data field's values; hidden, collapsed and renamed items;
label, value, Top 10 and date filters, slicers and timelines; groups by ranges, by periods or by
hand; calculated fields and items (`Field` for each field's settings, `Grouping` for its groups,
`DataField` for a data field, `Filter`, `CalculatedItem`). It computes each axis field's items and
shared items (a grouped base field's too), the row and column lines (`subtotal` for a line holding a
parent's totals, `item` for the others), and every value, as numbers and orders; where Excel's
result is not known, it raises `UnsupportedError`. The parts and the cells are xlio's, and the
refresh operation is xlcraft's. Its rules are in the module's docstring, from Excel's own refreshes
on both platforms, xlio's pivot captures (`tests/captures/xlio_pivot_lines.json`, every case of both
platforms) and capture `pivot_values` (Windows, as Excel for Mac builds no pivot table through
AppleScript): one item per type and text equal letter by letter after each letter's simple upper
case (unlike `=` and `UNIQUE`: `ß` and `ẞ` are two items, `æ` and `ae` two on Windows too); no
sorting on refresh, new items appended in first-seen order; a cell's sum added in record order as
`SUM` adds a range, with cancellation snapping, and a total from the innermost cells below it in
display order, or from their records cell after cell where a data field is no sum (capture
`pivot_moved`, which tells the two apart by their last bits); the first error in record order;
Count's totals the first error when a data field of the pivot is no count. A build (`order="build"`,
for a new pivot) sorts each field's items as Excel's ascending sort does (types in turn, text in
`sort_key`'s order for the platform, case ignored, the blank last) and keeps the shared items in
first-seen order; a refresh sorts a field that has no items the same way (capture `pivot_moved`).
Empty text is an item of its own, first among the text in a build, apart from the blank (capture
`pivot_blank`).

Capture `pivot_options` (165 cases, the same on both platforms) gives the rest. A sort by a data
field's values orders the lines in each group by the quicksort of Kernighan and Ritchie's C book
(middle item as the pivot; less than it ascending, not less than it descending; an empty value as
0), which fixes the order of ties; the items stay in place and totals add in item order. A subtotal
by function applies its function to the data field's source values, whatever the data field's own;
one function stands where the automatic subtotal would, two or more go below the group, and the
innermost field's are lines after every group, per item, their outer members `ALL_ITEMS`. Values
shown as another value are computed from the lines' values, with Excel's empty cells, `#NULL!`,
`#N/A` and `#DIV/0!` where it gives them; the names are those of Excel's menus in snake case
(`percent_of_grand_total`, `running_total_in`, `count_numbers`, `stdev`). A base field off the rows
and the columns makes every such value `#N/A` (capture `pivot_moved`). The data fields take Excel's
eleven functions. A sort by values uses the values before they are shown, puts errors last, and is
dropped by Excel where the data field is shown relative to a previous or next item. Where Σ Values
sits (`values_axis`, `values_position`) decides whether the innermost field has its subtotals by
function and whether a row field's subtotals go below its group. A refresh drops an item no record has any more from a field
holding dates alone, where it keeps one of any other field as missing. `compute` refuses two shapes
rather than be wrong: a value shown relative to a column field with subtotals beside two data fields
or more, where Excel's own subtotal columns mix the data fields, and percent of the parent row or
column total on the innermost field's subtotals by function, which Excel divides by the next item's
total. `FILE_SHOW_AS`, `FILE_SUBTOTALS` and `FILE_DATA_FUNCTIONS` give the file's names of the forms
and functions. A page field's chosen item that no record has after a refresh gives way to the next
item with records, wrapping (xlio's capture `pivot_page_formats`).

Capture `pivot_count_totals` (151 cases, the same on both platforms) settles the totals of data
fields over different fields. Where a max, a min or a product is kept, by a data field or a row
field's subtotal by function, a total across both axes leaves out, data field by data field, the
innermost rows whose own values hold no number, date or error: a count of texts beside a max has an
empty grand total, beside a sum a full one. Value filters and sorts use those totals, an empty one
as 0. `compute` cuts the records (`solid`) only where that holds (`cutting`), and
not with `Quirks.pivot_incomplete_totals` off.

Capture `pivot_shapes` (61 cases, the same on both platforms) tells the order sums are added in once
a record is left out: Excel fills its place with the last record of its list (`_compacted`), so a
report filter over several items changes the last bits of cells it takes nothing from. Beside
calculated items with items hidden on an axis the order is another, not known: a last bit can differ
there.

Capture `pivot_discrete` (30 cases, the same on both platforms) settles groups made by hand
(`Grouping(by="discrete")`, the file's `discretePr` and `groupItems`). Each record goes to the group
its base value's shared item has, by item identity; a value new to the base is a group of its own,
appended; no group is ever dropped, and a group keeps its text when the base's spelling changes. The
base is an ordinary field (a value gone stays, missing), and the group field orders its items as any
field does on a refresh, or by its groups' values when sorted. A renamed group keeps its text and
takes the name as the item's caption (`Item.caption`), by which a sorted field orders it, as it
orders any item renamed. Groups hold logicals, errors and dates as typed values. A base of dates
alone drops a vanished date with its own group; a vanished grouped date makes Excel remove the
grouping, as a value of another kind does in a field grouped by ranges or periods, and `compute`
gives the table without it (`PivotResult.ungrouped`). It refuses a group by hand over a field
grouped by ranges, which Excel's Group regroups instead. Excel's placing of a new group (where the
first selected item was) belongs to the act of grouping, so `compute` refuses a build with a field
grouped by hand.

Calculated fields (`calculated_fields`, capture `pivot_calc`: 24 cases, the same on both
platforms) are evaluated by the engine: each value cell, totals included, is the formula once over
the Sums of the cell's own records, never a sum of cells, and a cell without records evaluates over
zeros. `xlrecalc._pivot_calc` finds the field names in the formula (any case, quoted as sheet names
are, or unquoted with spaces), puts generated names in their place so that the engine's parser
reads the rest as any formula, compiles it once and binds the sums on each evaluation. A data
field's function is ignored over a calculated field, a subtotal by function leaves its cell empty,
and values shown as another are computed from the calculated values.

Slicers and timelines (capture `pivot_slicer`: 21 cases, the same on both platforms) are filters
`compute` already has. A slicer is a manual filter on its field, so its unselected items are hidden
items, whose records are left out whether the field is on an axis or not; the caller maps the
slicer's selection to them and back. A timeline is `Filter("date_between", first, last,
whole_day=True)` on its field (`Field.filters`), both ends included. A field on no axis given items comes back
with them sorted, as Excel writes a slicer's or a timeline's field.

On grouped fields (capture `pivot_group_slicers`, 159 cases) the same holds wherever the field is: the groups of a field on
no axis go through what an axis's do, so that their hidden items leave records out. Where a refresh takes away every
item a field showed, `_refiltered` shows them all for a slicer and the first alone for items hidden by hand
(`Field.hidden_by_slicer`); off the table only the former filter. Positions given in the old items (a page field's
item, a base item) are carried to the new ones through `moves`. What it is
given and cannot apply is refused (`_check_given`): items or settings of a field that is neither a source column nor
given its grouping would change the table unseen.

Field filters (`Field.filters`, capture `pivot_filter`: 124 cases over ten pivot tables built by
Excel for Windows) are tests on a field's items, applied as `compute` builds its lines:
`xlrecalc._pivot_filters` holds the tests, `compute` turns them into the records it keeps. Label and
date filters decide per item (a date filter per record, which is the same where the item is the
date), so they apply first, as one pass over the records; value filters need totals over what is
left, so each one groups the records kept so far by the outer fields' items and the field's own,
totals each group with the data field's function, keeps the groups it passes and goes on to the
next: in the order of `fields`, each field's in the order of its `filters`, which a caller reading a
file sets to the file's order (Excel ignores `evalOrder`). The lines of each axis come from the
records its own value filters leave, the values from those both axes' leave (capture
`pivot_filter_axes`): Excel keeps a row that a column field's value filter empties. Beside
calculated items the totals are taken from the cells, and a label filter tests each item instead of
each record, so a filtered item's records stay in the pool the formulas read. A date filter that
compares with given dates compares moments, or with `Filter.whole_day` (Excel's "Whole Days",
capture `pivot_whole_day`) the record's day against the given moment; before and on or after compare
moments either way. A filtered item is never hidden: only its records leave the lines, so the item
list, the shared items and every rule above about items stay as they were. The label and date
filters' flags stay apart by field (`PivotResult.kept_records`), each field's its own, so a caller
can leave one field's out (a slicer's items with no data) or put them all together (the records Show
Details lists); value filters, which neither of those counts, are not among them. One `now` serves
the relative date filters and the `TODAY` and `NOW` of calculated fields and items, so a refresh
reads one clock. A label filter tests what the table shows: `shown_text` gives an item's new name,
or a number or a date in the pivot field's own format (`Field.number_format`, through
`xlformat.format_value`; a date in General by the short date), and `operand` reads the criterion as
`COUNTIF` does (`_compare.criterion_value`), so equals and the ordered kinds compare values where it
reads as one (capture `pivot_number_format`). The shown text, and an item's text read as a number,
follow the regional settings; the criterion is read as in en-US under any, since a file holds it so
(capture `german_labels`). The text is made only when a test needs it, which is
where a format naming months or days in a language other than English is refused. Label comparisons
use the Windows order of text (`COLLATIONS["windows"]`, which the captured symbol order matches) on
both platforms, and refuse on the Mac what its own comparison of symbols would decide. Where a
capture shows Excel's result but not its reason (a percent over a negative total), `compute` refuses
the shape rather than fit one case.

"Show items with no data" (`Field.show_items_with_no_data`, capture `pivot_show_all`) adds lines and
no records: `_axis` lays out, under each parent, the items with records and, for such a field, every
other item `compute`'s `admits` lets in (not hidden, passing the field's label filters, kept by its
value filter in that group). Those lines hold no records, so their values are empty and every total
stays the records' own.

Calculated items (`calculated_items`, capture `pivot_citem`: 64 cases, the same on both platforms)
are items whose cells a formula computes from other items' cells, in three passes: plain cells from
records; a calculated item's cell, its formula over the cells at the items it names (the later
calculated item's where two meet); then every total from the visible leaf cells, calculated ones
included. `xlrecalc._pivot_citems` finds the references (`Field[Item]`, a bare or quoted name, a
position) and puts generated names in their place for the engine's parser, so the `Field[Item]` form
never reaches a cell formula. A calculated item's lines come from copies of the records of the items
it names on its own field, laid out by `_axis` like any others and never added up. A calculated
field beside them is evaluated last, over Sum cells: `_Cells` computes each source field's Sum at a
cell by the same three passes (a calculated item's Sum its formula over the other items' Sums), adds
them for a total and applies the field's formula to the result. A field grouped by hand over a field
with calculated items follows it: a copied record takes the calculated item's group, and a reference
moving to another item moves the group coordinate to that item's group. A build lays its items out
sorted and then adds the calculated ones as Excel's dialog does, last or by name in a sorted field
(capture `pivot_citem_build`).

The pass over a calculated item's formula that puts in the generated names also writes the formula
as Excel stores it (`Items.text`, returned in `PivotResult.calculated_items`; capture `pivot_keys`),
token by token: names are resolved first and spelled from the field and the item, so a formula with
a name that resolves to nothing has no text. Excel writes the spaces that stood before an item after
it; the pass carries them over to the next token.

`GETPIVOTDATA` reads a pivot table's body, not computing it (`_functions/_pivotdata.py`). The
loader reads every sheet's pivot tables (xlio's `Sheet.pivot_tables`) while the file is open,
only where some formula calls the function. The table is the one whose range holds the
reference's top-left cell; each axis's lines are expanded into paths of item indexes, the
requested items picked out (fields and text items matched without case, a number by its value or
its text), a field not given taking the grand total or the subtotal line of its path, and the
cell where the row and column lines meet read through `dynamic_ref`. The data field is named as
the table names it or by its source field; one of several data fields across the columns picks
its own line. xlio's capture `pivot_read` (Excel's copy of four pivot tables, the same values on
both platforms) is the evidence; what it does not show is reported.

## 9. Workbook I/O

### 9.1 Reader

xlrecalc reads xlsx files with xlio, the sheetmill package that reads and surgically writes them
(standard library only). xlrecalc uses only xlio's public names (a test enforces it).
`xlio.open` opens a package and reads:
- the package: relationships, and the workbook part found through the package's own
  relationships;
- the workbook: sheets with their names, states and kinds (worksheet, chartsheet, dialog or
  macro sheet; only worksheets have cells), defined names with their scope, `<workbookPr
  date1904>`, `<calcPr>` (calculation id, `fullCalcOnLoad`, mode, iteration settings, `fullPrecision`), and the
  external-link parts;
- shared strings, once, with phonetic runs (`<rPh>`) left out, as Excel shows text;
- each worksheet in one streaming pass: every `<c>` with its position (from `r`, or following
  the previous cell or row when `r` is absent), its cached value by type (`n`, `s`, `str`,
  `inlineStr`, `b`, `e`, `d`, or none for an uncached formula), its formula with the shared and
  array metadata (`t`, `ref`, `si`, all attributes as written), and its `cm` and `vm` (the
  dynamic-array and value-metadata markers), with the workbook's metadata part read so that a
  `cm` marking a dynamic array is known (§7.7) and a cell whose `vm` holds a rich-value error
  reads as that error (`#SPILL!`), and a subnormal number as 0, as Excel reads them; a value
  stored as an ISO 8601 date (`d`) is its serial from 1900-01-01 on (Excel's February 29, 1900
  its day 60, a time alone its fraction of a day) and `#VALUE!` before 1900 (capture
  `iso_dates`);
- hidden rows, with the cells, and from what precedes the cells in the part, read apart from
  them: the filter mode (for `SUBTOTAL`, read only on a sheet with hidden rows, where alone it
  matters) and the active sheet's views, for the active cell (for `CELL` without a reference);
- the tables on a worksheet (name, display name, range, columns, header and totals rows), for
  structured references.

Element names are matched by their local part, so files that prefix the namespace and Strict
OOXML files read like the usual ones. Numbers stay the doubles in the file; nothing converts
dates, so serial 60 and fractional seconds survive. Text, cached text results and formula text
are decoded from OOXML's `_xHHHH_` escapes, as Excel decodes them (`capture/escape_probe.py`:
`a_x000D_b` is three characters with a carriage return, `_x005F_x0041_` is the text `_x0041_`,
an incomplete `a_x000Db` stays as written, and the formula `="_x0041_"` written into a file
reads as `="A"`). openpyxl is not used at run time.

xlio streams each part. Measured (`bench/read_bench.py`, reading every cell of every worksheet
in a fresh process, Apple M4 Pro; versions in `bench/results/SUMMARY.md`):

| files | xlio, one pass (formulas and values) | openpyxl read-only, one pass | openpyxl normal |
|---|---|---|---|
| benchmark, 10k rows | 0.11 s, 33 MB | 0.12 s (values 0.09 s), 34 MB | 0.15 s, 59 MB |
| benchmark, 100k rows | 0.76 s, 34 MB | 0.78 s (values 0.72 s), 42 MB | 1.61 s, 281 MB |
| 300 real-world workbooks, 35 MB | 7.8 s, 43 MB | 10.7 s (values 9.7 s), 118 MB | 145 s, 1,797 MB |

openpyxl gives formulas or cached values in a pass, never both, so loading a workbook for the
engine costs it two passes: xlio's one pass takes 1.9 to 2.6 times less than that. Against a
single openpyxl pass it ranges from about 20% slower (the 10k-row file's values) to about a
third faster (the real-world sample's formulas). Its memory stays flat (33 to 43 MB here, the
interpreter included); openpyxl's read-only mode used 118 MB on the real-world sample.

**What the reader reads differently from openpyxl** (`bench/read_compare.py` on 300 real-world
workbooks, 5.2 million cells, 363,000 formulas; every number, logical and error agreed):
- a formula whose cached result is the empty text (`<c t="str"><f>…</f><v/></c>`, as Excel
  writes `=""`) is the empty text; openpyxl reads an empty cell (11,131 cells). The reader
  matches Excel;
- a `<v>` holding a formula's text result, and each `<t>` of a shared or inline string (each
  run of a rich text separately), loses its leading and trailing whitespace when it is not
  marked `xml:space="preserve"`, as Excel reads it: `<t> </t>` is the empty text, the runs
  `a ` and ` b` read as `ab`, and an escaped `_x000D_` survives, as Excel strips before
  decoding (capture `whitespace`, `capture/space_probe.py`; §9.4); openpyxl keeps it;
- `_xHHHH_` escapes are decoded; openpyxl keeps them as text (`a_x000D_b`). The reader matches
  Excel (above);
- an array formula is a formula with its range; openpyxl returns an `ArrayFormula` object;
- a shared formula's dependent cells hold no text in the file, and the reader reports them so,
  with the master's index; openpyxl translates the master's text for each;
- an integral number is a float; openpyxl returns `int` (840,845 cells).

**Every file is untrusted.** The reader reads parts and evaluates formulas; it never runs or
fetches anything a file names:
- *Archive limits*, protection against zip bombs: at most 100,000 parts, 16 GiB decompressed
  per part and 64 GiB in total by default, above anything Excel can practically open, so the
  defaults never refuse a workbook Excel opens; parts are streamed, so memory does not grow with
  them. The real protection is streaming and the DTD refusal below; the limits bound time.
  `load` and `recalculate` take `limits=ReadLimits(...)` (`max_parts`, `max_part_bytes`,
  `max_total_bytes`, and three that bound computing: `max_array_cells`, §7.7,
  `max_iteration_evaluations`, §7.2, and `max_function_steps`, the iterations of loops inside
  functions such as the Bessel recurrences, an allowance for a recalculation shared by its
  cells, 1,000,000,000 by default); a service that accepts files from untrusted users should
  lower them to what it is willing to spend on one file. Sizes
  are counted while decompressing, and a part must inflate to exactly the size and CRC the
  archive states, or it is refused (`zipfile` stopped at the stated size, so bytes past it were
  dropped silently). A compression ratio is not a usable test: real sheet parts
  compress about 5:1, but a legitimately repetitive one reaches 400:1, close to deflate's
  limit. Duplicate part names, encrypted parts and compression methods other than stored and
  deflated are refused, as Excel refuses them (sheetmosaic's capture [`package`](https://github.com/sheetmill/sheetmosaic/blob/main/tests/captures/package.tsv)).
- *Content Excel refuses*: a number in `<v>` that Excel does not read (`nan`, `INF`, `1_000`,
  `+5`, `0x10`; a value too large for a double is `#NULL!`, as Excel reads it), a row off the
  grid, more cells in a row than columns, a shared string or shared-formula index that is not
  one, are refused (capture `value_forms`), and so are a shared formula's `si` from 2^32-1 up
  and a workbook with no sheet, which Excel refuses too (capture `crafted_files`: it opens an
  `si` of 2^31-1); a column reference off the grid places the cell by
  position, as Excel does. Calculation settings, styles and metadata indexes that lead nowhere
  are ignored.
- *Array sizes*: no formula makes an array past `ReadLimits.max_array_cells`, and the functions
  that walk a range over a whole sheet visit only its non-blank cells (§7.7), so a small file
  cannot ask for an array, or a list of positions, of 17 billion cells.
- *No DTDs*, protection against XML entity attacks: Open Packaging Conventions parts never
  declare a DTD, so a part that declares one is refused before it is parsed. The check is expat
  reading the part's prolog, with a handler that refuses a doctype declaration and stops at the
  first element, so no encoding (UTF-16 included), comment or processing instruction hides one,
  and it applies to every part read, whatever its name; a prolog longer than 1 MiB is refused.
  This makes entity expansion impossible whatever expat the Python build links. A part that is
  not well-formed is a `PackageError`. The bundled expat (2.7 and 2.9 in Python 3.11 to 3.14) already
  refuses the billion-laughs and quadratic-blowup documents ("limit on input amplification
  factor") and undefined external entities, but ignores an external parameter entity rather
  than refusing it, and distribution builds may link an older system expat. Tests feed each of
  these documents to the reader.
- *No external content.* External links, DDE formulas (`=app|'topic'!item`) and OLE links are
  constants (their cached values); `INDIRECT` into another workbook is `#REF!`; functions that
  would do I/O (`WEBSERVICE`, `RTD`, `CALL`, `REGISTER.ID`) are unsupported and never perform it.
  A macro-enabled workbook (`.xlsm`) is read as any other, but its VBA project (`vbaProject.bin`)
  is never read or run. The corpora the developer tools analyze are read as `.xlsx` only, never
  `.xlsm` (CAPTURING.md §4).

- *Binary workbooks.* `xlio.open` gives the parts of an `.xlsb` as those of the xlsx file of the same
  workbook, converted as they are read, so everything above and the engine see no difference: values,
  formulas, names, tables, pivot tables, the opening rule and the report are the same for 180
  workbooks Excel for Mac saved in both formats and 179 Excel for Windows did (`tests/test_binary_workbooks.py`). What a part becomes
  counts against `ReadLimits`, not only what the file holds: a formula's 5 bytes can stand for a name
  of 255 letters. Such a file is not written: `recalculate` and `Workbook.save` raise
  `PackageError` before they compute (`refuse_unwritable` in `_load.py`), whatever the file is called, and so for any
  format but `.xlsx`'s that xlio may come to read.

### 9.2 Surgical writer

`xlio.patch` produces a new package from the source package and new cached values, given per
sheet as a lookup from a formula cell to its value as a Python value (`float`, `str`, `bool`,
`xlio.ErrorCode`, or `None` to keep the cell); `_save.py` builds the lookups from the engine,
and gives an error the file format has no code for (`#FIELD!`, `#BLOCKED!`) as `#VALUE!` with a
rich value behind `vm` that reads back as the same error (§4.2, §7.7):
- every part it does not change is copied byte for byte, compressed data included: the zip
  writer in xlio copies an entry's local header, data and data descriptor as stored and writes
  the central directory, with Zip64 records where needed;
- a sheet part is rewritten by a streaming scan of its bytes: expat reports where each `<c>`
  starts and ends, and for a formula cell whose new value differs from the one the file holds
  only the `t` attribute and the `<v>` element are replaced; everything else, the `<f>`
  element and its attributes included, is copied as written, so namespace prefixes, comments
  and extension elements survive. A sheet in which nothing changed is copied raw;
- whether a value changed is decided while streaming, against the value as Excel reads it
  (numbers by value, so `0.33333333333333331` and `0.3333333333333333` are the same), so no
  change set is kept in memory;
- a formula result is written as `<v>` plus `t` (absent for numbers, `str`, `b`, `e`): numbers
  as the shortest exact text (integral values without `.0`, `1E+16`), text XML-escaped, with
  `_xHHHH_` for a carriage return and the characters XML cannot hold, `_x005F_` before a
  literal `_xHHHH_`, and `xml:space="preserve"` on a `<v>` or `<t>` that starts or ends with
  whitespace (Excel drops it otherwise, §9.1, §9.4);
- `<calcPr fullCalcOnLoad="1">` is kept where present and set where absent (inserted where the
  schema puts `calcPr`), so Excel recalculates when it opens the file and a value xlrecalc got
  wrong never persists in what Excel shows; `full_calc_on_load=False` removes a request the
  file holds, as Excel does when it saves (the copies Excel 16.115 saves in
  `capture/open_calc_probe.py` hold none), for files Excel should show as written. A file with
  the setting makes a later load treat every formula as stale (§7.4): a full recalculation, a
  cost and never an error;
- cells on or after a circular reference are written as Excel saves them (§7.2): with iteration
  off, each keeps the value the file holds, and one with no value is the empty text (0 for a
  formula set through the API); with iteration on, each has the value the save's run gives.
  Uncomputed cells (§7.6) keep the cached value they had; refused formulas (§9.5) are left as
  written and reported: Excel's repair turns each into its cached value, the value the engine
  already used for the cells depending on it;
- cells changed through the API are written in Excel's forms: a number as `<v>`, a text as an
  inline string (`t="inlineStr"`, `<is><t>`, with `xml:space="preserve"` where it needs it),
  which Excel reads and turns into a shared string when it saves, so the shared-strings part is
  never rewritten; a logical or an error with its `t`; a formula as `<f>` in file form with its
  value. A cleared cell keeps its style (`<c r="A3" s="1"/>`) or goes. A cell or row the sheet
  does not hold is inserted in order, and a row that gains cells loses its `spans` hint. The
  cell keeps its `r` and `s`, and loses `t`, `cm` and `vm`;
- an array formula evaluated here is written with its range: the formula (`<f t="array"
  ref="B1:B5">`, with `cm` for a dynamic array), the cells it fills, and the cells a smaller
  spill no longer reaches, cleared (§7.7). A dynamic array needs the dynamic-array cell
  metadata: the file's own when it has it, else a metadata part is added (with its
  relationship and content type); a file whose metadata lacks it gets a legacy array formula
  over the same range. `#SPILL!` and the other newer errors are written as Excel caches them,
  `#VALUE!` with a rich value behind `vm`, and a blocked anchor and its readers are marked for
  Excel to recalculate (`ca`, `aca`; `_save.recalc_marks`);
- when the master of a shared formula is changed, every other cell of it gets its own formula,
  the master's text moved to it (`_grammar/_translate.py` `translate`: relative parts shift, a
  reference moved off the sheet is `#REF!`). Cells of an array formula or data table cannot be
  changed one by one (`ValueError`), as in Excel;
- `calcChain.xml` is kept while no formula is removed: a new or changed formula is fine with
  the chain Excel saved (§9.4). When a formula cell is made a constant or cleared, the chain is
  removed with its relationship and content-type entry, as Excel needs (§9.4);
- the output is written to a temporary file next to the target, synced, given the target's
  permissions (the source's for a new file) and moved into place, so a failure leaves the
  target as it was. Only UTF-8 parts are rewritten.

On the 1M-row benchmark (3,000,003 formulas, openpyxl's file) the write takes 20.7 s, the load
17.7 s and the evaluation 12.1 s; a write that changes nothing, 14.1 s (`bench/recalc_bench.py`,
`bench/results/SUMMARY.md`).

Changes made through the API (constants, formulas) are recorded per sheet in a change set the
writer consumes; formula results need none, as above. A file Excel saved, with shared formulas
and a calculation chain, given edits of every kind, opens in Excel and recalculates to the
values written (`tests/test_excel_live.py`). Inserting or deleting rows and columns is not done
through this API (structural edits are computed on a workbook's parts, `xlrecalc.structure`, for
a caller to write); styles are not in scope.

### 9.3 Working with openpyxl

openpyxl cannot hold a cached value for a formula cell in memory (`cell.value` is the formula),
and its load and save drop every cached value (§9.4). xlrecalc works with it on files: save with
openpyxl, then `xlrecalc.recalculate(path)` loads the file with the reader, evaluates everything
stale (with openpyxl's files, every formula) and writes the values back with the surgical
writer. An adapter that evaluates an in-memory openpyxl workbook is planned (§13).

### 9.4 How Excel treats a written-back file

Probe `capture/writeback_probe.py` (Excel 16.114.3 for Mac, openpyxl 3.1.5). A workbook with
formulas returning a number, text, a logical, an error and a sum was written by openpyxl; Excel
saved a copy; variants of both had their cached values replaced by deliberately wrong values
and were opened with alerts off, where a file Excel would offer to repair fails to open
(error -50).

| file | Excel opens it | Excel shows |
|---|---|---|
| openpyxl's file, values patched (`calcId="124519" fullCalcOnLoad="1"`) | yes | its own results |
| the same without `fullCalcOnLoad` | yes | its own results (the older `calcId` makes it recalculate) |
| Excel's file, values patched, `calcChain.xml` kept | yes | **the patched values** |
| Excel's file, values patched, `calcChain.xml` removed (part, relationship, content type) | yes | the patched values |
| Excel's file, values patched, only the part removed (relationship left) | yes | the patched values |
| Excel's file, values patched, `fullCalcOnLoad="1"` (chain kept or removed) | yes | its own results |
| Excel's file, a formula cell made a constant, chain kept | **no: repair** | — |
| Excel's file, a formula cell added, chain kept | yes | the patched value of the new cell |
| control: a number cell holding `abc` | no: repair | — |

When Excel saves, it writes `calcChain.xml` again: it rebuilds one that was removed, adds a new
formula cell to a kept one, and drops `fullCalcOnLoad`. It keeps patched values it trusted
(saving the file with the wrong values patched writes them again). openpyxl writes a formula
without a cached value as `<c r="A2"><f>A1*3</f><v /></c>` (no `t`), writes no `calcChain.xml`,
and sets `<calcPr calcId="124519" fullCalcOnLoad="1"/>`; loading an Excel file and saving it with
openpyxl drops every cached value and `calcChain.xml` and adds `fullCalcOnLoad="1"`.

Written by xlio's writer for this package (`tests/test_excel_live.py`, run with `--tier excel`):
Excel opens every written file without a repair (each capture suite's workbook, the benchmark
workbooks up to a million rows), and a file Excel saved, given cached values of every kind with
`fullCalcOnLoad` left off, shows and saves again exactly the values written: 17-digit numbers,
line breaks, tabs, carriage returns, `_xHHHH_` escapes, control characters, every error code.
Leading and trailing whitespace of a `<v>` survives only with `xml:space="preserve"`: without
it Excel drops it (`" leading"` reads as `leading`, `"  "` as the empty text), and the reader
does the same.

Consequences: values written into a file Excel saved are what Excel users see until something
recalculates, so they must be right or the file must ask for a recalculation; a removed formula
needs the calculation chain removed; patching values alone needs nothing else.

### 9.5 What Excel's repair does to a refused formula

Capture `repair` (`capture/repair_probe.py`, `tests/captures/repair.tsv`; Excel 16.114.3 for
Mac, the same on 16.115). One workbook held each formula Excel refuses in a file (§5.2: the error literals `#SPILL!`
and `#CALC!`, the spill operator `A1#` and `Sheet2!A1#`, `Table1[@[Unit Price]]` and
`[@[Unit Price]]*2` outside the table, a tab, `SUM( )`) between valid control formulas, every
formula cell with a deliberately wrong cached value and the calculation settings of a file
Excel saved, so that Excel trusts cached values. Opened with alerts on, Excel offered to recover
the content; after the repair was accepted:

- every refused formula was gone, and its cell held its cached value as a constant (the cell
  of `#SPILL!`, cached 102, became the number 102, saved as `<c r="A2"><v>102</v></c>`);
- every control formula was kept and recalculated (cached 101, it showed and saved 2): after a
  repair, Excel computes the remaining formulas.

A refused formula without a cached value (openpyxl's `<v />`) leaves a blank cell: the
repaired file holds no `<c>` for it and `ISBLANK` of it is TRUE (capture `repair_uncached`,
`repair_probe.py run --uncached`).

The reader does the same by default: a refused formula becomes a constant holding the cell's
cached value (a blank cell when the file has none), it is listed in the report, and the cells
that depend on it are computed from that constant.

## 10. Captures and tests

**Function results** (`capture/pipeline.py`, `capture/suites.py`; method and Excel facts in
`CAPTURING.md`). A suite lists cases, each a formula with placeholders for its input cells and
the input values; openpyxl writes a workbook with one case per row (the formula in column A,
inputs after it, floats as `repr` text); Excel opens it, calculates, and saves a copy; the
cached values are read from the copy's XML, which gives exact doubles, error codes and types
(AppleScript returns `missing value` for an error). Each suite is a TSV under
`tests/captures/` with a header recording the Excel build, date system, locale, capture date,
generator and method; columns `suite`, `tag`, `case`, `formula`, `inputs`, `expected_type`,
`expected_repr`. Comparison is exact: same kind, same value, numbers bit for bit, except for a function that declares a tolerance (§8.1). `tests/test_captures.py` computes
every row it can, reports per suite how many match, are within a declared tolerance, differ, are known deviations (each with its
reason) or are not evaluated yet, and fails on any difference.

**Whole-model behavior.** Workbooks built for a behavior (coercion, implicit intersection, spill,
circular references, the write-back rules of §9.4) captured the same way.

**Formula corpus.** The parser's round trip and the order in which functions are implemented
need real formulas. Expected values always come from Excel recomputing formulas put into
workbooks this project generates, never from a third party's cached values. Real-world
collections of workbooks hold personal data: they are used locally, for formula text and
function frequencies, and never committed. Formula text from openly licensed test suites is
committed only where the license allows, with attribution. Downloaded workbooks are untrusted:
they are opened only by xlio (the reader this package uses) or openpyxl, in a directory of their
own, never in Excel, and only `.xlsx` files are read. To capture Excel's result for a formula
found in one, the capture tooling writes a fresh workbook with openpyxl holding only that
formula and the constant inputs it refers to; before writing, `capture/corpus_filter.py` drops
and counts DDE formulas (`app|'topic'!item`), references to other workbooks, and calls of
functions with side effects or file or network access (`WEBSERVICE`, `FILTERXML`, `RTD`, `CALL`,
`REGISTER.ID`, `INFO`, `CELL`) or `HYPERLINK` (harmless, but not worth capturing from such a
formula). The exclusion covers formulas taken from those workbooks. Capture suites written for
this package call `CELL`, `HYPERLINK`, `FILTERXML` and the like directly, with fixed local
input.

**Other tests.** Tokenizer and printer round trip over the formula corpus; normalizer (template
keys, anchors, sheets); code generation safety (§5.4); dependency index (property tests: reverse
lookup agrees with brute force); scheduler (chains, fan-out, cycles, volatility); reader and writer
(in xlio; here, `recalculate` end to end and crafted files through the engine,
`tests/test_write.py`, `tests/test_crafted.py`); Excel opening what the writer wrote, with `--tier
excel` (§9.4). The default `pytest` run needs neither Excel nor openpyxl. `bench/` reruns the
measurements of §2 and the acceptance test of §6.4.

## 11. Package layout and API

### 11.1 Layout

```
src/xlrecalc/
  __init__.py      public names
  _values.py       ErrorValue, BLANK, Ref
  _quirks.py       Quirks
  _regional.py     what the conversions read of the regional settings (Region)
  _platform.py     platform= and regional_settings=: the name and the regional settings a call means
  _numtext.py      number to text, text to number, dates and times in text (§4.3)
  _coerce.py       conversions shared by operators and functions (§4.3)
  _compare.py      operators, exact lookups, criteria, lookup keys (§4.3)
  _arith.py        no subnormals, cancellation snapping (§4.3, §4.4)
  _dates.py        the 1900 and 1904 calendars
  _arrays.py       arrays: broadcasting, filling a declared range (§7.7)
  _ops.py          the operators compiled formulas call (§5.4)
  _grammar/        tokenizer, parser, exact printer, the file-form printer and its prefix
                   table (§5.2); imports only the standard library and itself, the engine's
                   function names and number text given as arguments; a formula moved from
                   one cell to another, as Excel fills it (`translate`); and the reference
                   mover: a formula's references moved by a structural edit as Excel moves
                   them (captures `structure_edits`, `structure_objects`, `structure_more`,
                   `structure_places`, `structure_table_names`); structured references parsed
                   and placed on their table (§5.5)
  structure.py     the public structural edits: `Edit` and its constructors, the refusal, the
                   edit as made on a sheet with tables, a formula, sheet, workbook, table,
                   notes, drawing, chart and pivot part moved; imports only the standard
                   library, the grammar, _structure, _prefixes and, for a sheet's sizes,
                   _sheet_sizes
  _structure.py    a structural edit applied to a workbook's parts, for a caller to write:
                   renumbering (cells shifted across a span too), shared and array formulas,
                   names, rules, tables, drawing anchors, chart series, notes and threaded
                   comments, pivot caches' sources and pivot tables' places, refusals;
                   imports only the standard library and the grammar
  _prefixes.py     a part's elements under Excel's prefixes, for the structural rules
  _sheet_sizes.py  a sheet's row heights and column widths as one platform's Excel lays them
                   out (`platform=`), from xlformat in the Normal font, for the anchors
  _formula/        template keys, the raw-text key, code generator, and the file-form printer
                   with the engine's inputs (§5.2, §5.3, §5.4)
  _store.py        cell store, with per-column row indexes (§7.5)
  _engine.py       templates, scheduling, evaluation context, report (§7)
  _deps.py         the reverse-dependency index and dirty runs (§6)
  _load.py         an engine from an xlsx file: the trust rule, refused formulas (§7.4, §9.5)
  _opening.py      what opening computes: volatility, the file-level rule, the ca marks (§7.4)
  _check.py        RecalcCheck: load's answer without an engine (§7.4)
  _report.py       Report, CellRef (§7.6)
  _workbook.py     load(), Workbook: values, changes, saving (§11.2)
  _save.py         the engine's values as xlio's writer takes them (§9.2)
  _limits.py       ReadLimits, and the archive limits as xlio takes them (§9.1)
  _recalc.py       recalculate() (§9.2)
  _evaluate.py     evaluate(), Formula: one formula outside a workbook (§11.2)
  _conditional.py  ConditionalFormula: a conditional format's rule over its range (§11.2)
  _ordering.py     sort_key(), equal(), criterion(): Excel's order, equality and criteria (§11.2)
  _cellinfo.py     what CELL reads of a cell's formatting: number format kinds, alignment,
                   protection, column width (captures cell_format, cell_width)
  _displayed.py    Set precision as displayed: a number stored as its cell shows it
  _regex.py        Excel's regular expressions (PCRE2) as Python re patterns, for REGEXTEST,
                   REGEXEXTRACT, REGEXREPLACE and the lookups' match mode 3
  _regex_screen.py a regular expression's worst-case search estimated before re runs it, for
                   Excel's match limit
  _xpath.py        XPath 1.0 over a parsed XML text, as FILTERXML needs it
  _custom.py       Functions: overrides of built-in functions and custom functions (§8.5)
  pivot.py         compute(): a pivot table's items, lines and values, as Excel refreshes or
                   builds it, and its public settings (§8.6)
  _pivot_calc.py   a pivot table's calculated fields, each formula over a cell's sums
  _pivot_citems.py a pivot table's calculated items: their references to items, their values
  _pivot_filters.py a pivot field's label, value and date filters: which items each keeps
  _pivot_groups.py a pivot field's groups by ranges, periods or by hand: texts and order
  _functions/      registry and one module per category (§8)
capture/           capture tooling (not in the wheel)
tools/             developer tools: the formula round trip over a set of workbooks, the
                   prefix table from the captures, the coverage matrix
bench/             benchmarks, a separate uv project with the other engines it measures
```

### 11.2 Public API

```python
import xlrecalc

report = xlrecalc.recalculate("model.xlsx")              # in place, atomically (§9.2)
report = xlrecalc.recalculate("model.xlsx", "out.xlsx", recalc_on_load="full")
# recalculate(source, destination=None, *, recalc_on_load="excel", full_calc_on_load=True,
#             limits=None, quirks=None, full=None, platform=None,
#             regional_settings=None, functions=None, now=None) -> Report
report.uncomputed                      # {CellRef("Sheet 1", 7, 2), ...}; str(): 'Sheet 1'!B7

wb = xlrecalc.load("model.xlsx")       # cached values trusted per §7.4; or a binary file
wb.sheet_names                         # ["Sheet1", ...]
wb.value("Sheet1!B7")                  # stale precedents evaluated; float|str|bool|ErrorValue|None
wb.values("Sheet1!A1:D100")            # list of rows
wb.formula("Sheet1!B8")                # "=B7*2", the formula bar's form; None for a constant
wb.set("Sheet1!A1", 42)                # a constant (text stays text); None clears
wb.set_formula("Sheet1!B8", "=B7*2")   # as typed in the formula bar; FormulaError if refused
wb.set_formula("Data!F4", "=[@Amount]*3")  # in a table: fills the column (fill_table_column=True)
xlrecalc.file_formula("=ifna(a1,0)")   # "_xlfn.IFNA(A1,0)": the text set_formula stores
wb.mark_changed(["Sheet1!A1"])         # cells another writer changed: dependents stale
updates = wb.cached_updates()          # CachedUpdates: what save writes, for another writer
wb.recalculate()                       # everything stale; full=True for everything -> Report
wb.save("out.xlsx")                    # surgical write (§9.2); in place by default
wb.report                              # unsupported functions, uncomputed cells, cycles
wb.status("Sheet1!B7")                 # CellStatus: the report's entry for one cell

check = xlrecalc.RecalcCheck("model.xlsx")   # reads the workbook part only (§7.4)
if check.result is None:                     # undecided by the file: feed the formula cells read
    for text, has_value, ca in formula_cells:
        check.add(text, cached=has_value, ca=ca)
check.finish()                               # "all" | "some" | "none": what load would compute

with xlio.open("model.xlsx") as book:        # a caller reading the cells itself, read once
    loader = xlrecalc.Loader(book)
    for cell in loader.cells(book.sheets[1]): ...  # any sheet, in any order, recorded as passed
    loader.opening                           # RecalcCheck's answer; None if closed undecided
    wb = loader.workbook()                   # not fed: read on need; fed later: recorded if unread

fns = xlrecalc.Functions().override("WEBSERVICE", fetch).custom("EURO", euro)   # §8.5
wb = xlrecalc.load("model.xlsx", functions=fns)  # also recalculate, Loader, evaluate, Formula.parse
wb.report.notes, wb.report.reasons     # what the overrides changed; each unsupported label's class

xlrecalc.evaluate("=SUM(A1:A3)", {"A1:A3": [[1], [2], [3]]})          # 6.0, no workbook
f = xlrecalc.Formula.parse("=A1>5", origin="A1")  # compiled once; also sheet=, legacy=
f.evaluate(values, resolver=None, at="A2", names=None)  # relative references move to A2
f.references, f.names, f.functions, f.unsupported, f.volatile

rule = xlrecalc.ConditionalFormula.parse("A2>2", sqref="D2:D3 B4:C5", sheet="Data")
rule.anchor                                  # "B2": the corner of the box around the areas
rule.applies("D3", resolver=cells)           # True where Excel shows the rule's format
rule.applies_many(["D2", "D3"], resolver=cells)  # [False, True]: the same, loaded once
xlrecalc.ConditionalFormula.cell_is("between", ["$Z$1", "10"], sqref="A1:A5")
xlrecalc.ConditionalFormula.from_rule("timePeriod", sqref="A1:A9", time_period="lastWeek")
xlrecalc.ConditionalFormula.cfvo("$A$1", sqref="B2:K2").value(values)  # a scale's stop: 500.0
sorted(values, key=lambda v: xlrecalc.sort_key(v, platform="mac"))       # SORT's order
xlrecalc.equal("1", 1.0)                                  # False: = keeps text and numbers apart
xlrecalc.equal("1", 1.0, rule="duplicates")               # True: the duplicate rule does not
xlrecalc.duplicate_counts(["a*", "ab", 1.0, "1", None])   # [2, 1, 2, 2, 0]: > 1 a duplicate
xlrecalc.criterion("<>5")("5")                            # True: COUNTIF's test, made once
```

`xlrecalc.structure` makes structural edits on a workbook's parts, bytes in and bytes out, for a
program that writes the parts itself (`docs/structure.md`). Its rules find elements by the names
Excel writes; a part named with other prefixes is given Excel's first (`_prefixes.py`: a search for
its namespace declarations decides, so a part that has Excel's already is passed on as it is), and
one that cannot be rewritten so raises `ValueError`:

```python
from xlrecalc import structure
from xlrecalc.structure import Edit

edit = Edit.insert_rows("Data", 8, count=2)     # also delete_rows, insert_columns, delete_columns,
                                                # copy_range, move_range, rename_sheet,
                                                # delete_sheet, copy_sheet, convert_to_range,
                                                # rename_table, rename_table_column, sort
reason = structure.refusal(edit, sheet_xml, tables)   # a Refusal (code, message) or None
made, cells = structure.effective_edit(edit, tables)  # the edit as Excel makes it
new_sheet = structure.edit_sheet(sheet_xml, made, sheet="Data", edited=True, cells=cells)
# edit_table, edit_workbook, edit_drawing, edit_notes, ... : each part's new XML
structure.move("SUM(Data!A1:A9)", made, host="Other", cell="B2")   # one formula's references,
                                                # as each of a chart's references
text = structure.qualify("[[#This Row],[Amount]]*3", tables_by_sheet, sheet="Data", cell="F4")
structure.fill_table_column(sheet_xml, table_xml, "F4", text, sheet="Data")  # or None
```

One workbook is used from one thread at a time, and so is one `Formula`.

**Platform and regional settings.** Every entry point above (`load`, `Loader`, `recalculate`,
`evaluate`, `Formula.parse`, `ConditionalFormula`'s constructors) takes `platform=` (`"mac"`,
`"windows"`, or an `xlformat.Platform`, which counts by its name) and `regional_settings=` (an
`xlformat.RegionalSettings`, resolved for the platform on entry, so that settings are read, compared
and kept with every field filled in); `None` is Windows (`DEFAULT_PLATFORM`, which every
internal default follows too) and the platform's en-US preset, and `Workbook.platform` and
`Workbook.regional_settings` say what a workbook was loaded with. The two `parse` methods take them
when the formula is compiled, as they take `quirks`. `TEXT` passes both on to
`xlformat.text_function`; what the conversions read of them is §4.3's `Region`. What else depends on
them (the code page of `CHAR` and `CODE` in
`_functions/_text.py`, the order of text in `_compare.py`, the names Excel knows in
`_functions/__init__.py`'s `registry_for`, which formulas compile against) is decided from the two
together inside the package.

**One formula outside a workbook** (`_evaluate.py`). The formula is compiled as a cell's formula
would be, at `origin`, and its template is run at `at` on an engine that holds no formula cells: it
is not placed in a cell, since a conditional format's formula may read the cell it applies to. Text
starting with `=` is the formula bar's form (the file-form printer adds prefixes, §5.2); text
without it is the file form, as a file stores it, used as it is. Cell values come from the mapping,
then from the resolver, asked once for each box the evaluation reads (`OFFSET` and `INDIRECT`
included); a cell neither gives is blank, as in Excel. The formula is a dynamic array unless
`legacy=True`; a dynamic result comes back as rows. A name Excel does not know evaluates to
`#NAME?`; a function Excel has (`EXCEL_NAMES`, from the `formula_bar` capture's function list) that
the package does not compute raises `UnsupportedError`, as does a form it does not compute (a
structured or external reference, a 3-D reference, which has no sheets outside a workbook,
`CELL`'s formatting kinds, which need a file's styles). `Formula.unsupported` names what
the text shows, the code generator recording the forms it meets (`Compiled.forms`); a case that
depends on the values or on the function reached (`CELL` given its kind in a cell, a union given
to a function no capture shows reading one) raises while evaluating. The template is run by the engine that compiled it, since the operators
read that engine's position; each call clears its cells and names first. Tests:
`tests/test_evaluate.py`, where a captured formula evaluated alone gives the engine's value in the
capture's sheet, in every suite whose inputs are values (not formulas or fixed cells), unsupported
and volatile formulas left out: every 25th row by default, every row in the slow tier.

**A conditional format's rule** (`_conditional.py`, `ConditionalFormula`; capture `cf_rules`,
`capture/cf_probe.py`: 76 cases read through `display format` against a control rule). A rule's
relative references are measured from the top-left corner of the box around every area of its range
as stored (`sqref`), whatever the areas' order: for `D2:D3 B4:C5` and `B4:C5 D2:D3` alike that is
B2, not the first area's corner. A data validation's custom rule measures them from the same corner
(xlcraft's capture
[`enter_validation_areas`](https://github.com/sheetmill/xlcraft/blob/1eb276f31037616afe1af642220c4205916cfd40/tests/captures/windows/enter_validation_areas.tsv),
Excel for Mac and Windows). The formula is evaluated as a formula is today (a dynamic array), not as
a legacy one, and a range or array result counts by its top-left element: `$D$1:$D$3>0` does not
take the cell's own row, `@$D$1:$D$3>0` does. The format applies where `IF` would take its true
branch on that element (`to_bool`: TRUE, a nonzero number, the text `"TRUE"` in any case); an error,
FALSE, 0, other text and a blank show no format, so `applies` is False for them, while a function
the package does not compute raises `UnsupportedError`, as `evaluate` does. A rule holding an array
constant or a structured reference makes Excel offer to repair the file, so `parse` refuses it with
`FormulaError`. A `cellIs` rule compares the cell's value with its bounds, each evaluated at the
cell, by Excel's comparison (§4.3), for every operator and for text, logicals and blanks against
number and text bounds; `between` and `notBetween` take their bounds in either order. A reference to
another sheet works, directly, through a name and in Excel 2010's extension, and a volatile function
in a rule recalculates no cell on opening, so `RecalcCheck` reads no rule. `applies_many` gives
`applies`'s answers over many cells at the cost of one load: the values once, each box asked of the
resolver once for the call (single cells kept in a set, so the check stays linear), the clock read
once. Tests: `tests/test_cf_rules.py` replays every case through the class,
`tests/test_applies_many.py` every rule both ways.

**The rule types, a scale's stops, and Excel's order and equality** (`ConditionalFormula.from_rule`,
`ConditionalFormula.cfvo`, `_ordering.py`; captures `cf_rule_types`, `cf_cfvo`, `cf_duplicates`,
`cf_duplicate_ranges`, `capture/cf_display_probe.py`, on the Mac and on Windows, which agree but
for Windows' own text folding: one sheet, a case a row, each cell's displayed fill read against a
control row). The text
types (`containsText`, `notContainsText`, `beginsWith`, `endsWith`) and the blank and error types
follow the formula the file stores, not their `text` attribute: a stored `TRUE` marks every cell.
An error result shows no format, except under `notContainsBlanks`, where it shows it (the formula
Excel writes there gives an error on an error cell, and Excel marks the cell). `timePeriod` follows
its period alone, by the clock, whatever its formula (`TRUE`, `FALSE` and `NA()` mark the same
cells): a number whose integer part is in the period, weeks from Sunday; `from_rule` evaluates the
period's own formula at the cell. A stop given by a formula (`cfvo` of type `formula`, or a
`num`, `percent` or `percentile` whose value is one) is evaluated once a rule, at A1, its relative
references measured from the rule's anchor and wrapping at the sheet's edges (`translate(...,
wrap=True)`): over `B5:K5`, `B5` reads A1 and `C5` B1; over `D5:K5`, `B5` reads XFC1. A text or an
error draws no scale; a blank reads 0. A `percentile` stop whose value is a formula with an operator
(`25+25`) is drawn as the lowest value, while a reference alone (`$A$5`) gives its value.
`sort_key` is `SORT`'s order as one key: the order of text is a key per platform (`COLLATIONS`),
numbers compare exactly, errors by their text's usual `ERROR.TYPE`, one text's pairs tying (capture
`sort_errors`). `equal` is `=`, or with `rule="duplicates"` the duplicate rule, which differs: a
text `VALUE` reads as a number is that number, a text spelling a legacy error code in its own case
is that error, a text holding a wildcard counts what its pattern matches (so the rule is not
symmetric: `"a*"` counts `"ab"`, not the other way), errors are one by their text, and a blank is
never a duplicate. Excel marks each cell of a rule's range by its own count over the whole range,
itself included: a duplicate above 1, unique at 1 or below (capture `cf_duplicate_ranges`).
`duplicate_counts` gives those counts without comparing every pair: numbers by their 15-digit
decimal (`_compare.fifteen_digits`, the key `numbers_equal` agrees with), text by the platform's key
(`text_key`), errors by text, logicals by value, each a bucket, so the cost is linear; each
distinct text holding a wildcard is matched against each distinct text, the one quadratic case,
bounded by `limit` (`LimitError`). `criterion` is the internal `_compare.criterion` `COUNTIF` uses,
its criterion and each cell taken in public form. Tests: `tests/test_cf_display.py` replays every
cell of the four captures on both platforms; `tests/test_duplicate_counts.py` checks
`duplicate_counts` against both duplicate captures and against `equal` over every pair of random
ranges.

## 12. Open decisions

| question | leaning |
|---|---|
| numpy | optional extra, never required |

## 13. Roadmap

In this order: an order, not a promise or a date.

1. A `Loader` that also reads sheets lazily where the opening rule answers `"some"`: the static
   dependents of the `ca="1"` cells found from the formulas-only reading, so that only the
   sheets holding them or their precedents are read, if the corpus shows enough such files.
2. Padded results of the dynamic-array functions (§7.7), if profiling shows the need: a
   `FILTER` whose fill passes, `SORT` of a whole column, which the compiler's containment, the
   spill and the writer would have to carry.
3. The functions still absent, by family, each family's captures first, one by one; those with large questions of their
   own (`FORECAST.ETS`, the regular-expression constructs `re` lacks) only if tractable; the cases of
   `GETPIVOTDATA` its first capture leaves open (page fields showing one item, data fields down the rows,
   hidden items), each after a capture of its own.
   `docs/coverage.md` lists what exists.
4. A live openpyxl adapter: `xlrecalc.from_openpyxl(workbook)` would build an engine from an
   in-memory openpyxl `Workbook` through its public API only (`iter_rows`, `cell.value` and
   `cell.data_type`, `ArrayFormula`, `wb.defined_names`, `ws.tables`, `wb.epoch`), evaluate
   values on demand, and after the caller edits the workbook rebuild only the cells whose value
   or formula changed (`engine.refresh()`, or `engine.changed("Sheet1!A1", ...)` naming them).
   It would answer code, not persist values: saving with values stays `recalculate`. openpyxl
   would be an optional extra, imported when the adapter is used.
5. Excel's iteration for `IRR`, `RATE` and `YIELD` (its starting step, update rule, safeguards
   and stopping test), and for `XIRR` the brackets of the roots QUIRKS.md lists (a root at 0,
   some negative roots, a guess halved down to the tolerance), studied apart from this list from
   the capture sweeps and adopted when it reproduces each captured outcome without losing a row
   that matches.
6. For one formula outside a workbook: the statistic rule types (top 10, above average) as a
   whole rule, if a caller's use of `sort_key` and `equal` shows quirks they cannot carry,
   structured references given table definitions (Excel refuses them in a rule, but not
   elsewhere), and `Workbook.evaluate`.
7. A strict option for `recalculate` and `Workbook.save` that raises where a cell cannot be
   computed (`Report.uncomputed`), rather than writing it with the file's value or none; and
   streams as well as paths for `save` and `recalculate`, as `load` takes one.
8. Then: the array-backed store and vectorized templates (numpy as an optional extra), the SQLite
   backend, parallel evaluation of independent template columns on free-threaded Python, and a
   compiled core only if profiling demands it.