# Quirks

Excel behaviors that xlrecalc reproduces on purpose and that a caller may switch off through
`Quirks` (see [ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §4.4). Every entry names the switch, states what Excel does,
what `strict` does instead, and the evidence: rows captured from Excel for Mac and
Excel for Windows under `tests/captures/`, with the method in `CAPTURING.md`. `leap_year_1900` and
`fifteen_digit_precision` are shared with xlformat and mean the same there.

Evidence is cited by capture suite and row: a suite (`text_family`, `empty_args`) is a file of
formulas Excel computed and the values it saved (`tests/captures/<suite>.tsv`), and a row is one
formula of it. Most of this page lists the known deviations, the rows where the package and Excel
still differ, each with its reason; the [glossary](https://xlrecalc.readthedocs.io/en/latest/glossary.html)
explains the terms.

## `leap_year_1900`

**Excel**: in the 1900 date system, serial 60 is February 29, 1900, a day that did not exist.
`DATE(1900,2,29)` is 60, `DATEVALUE("2/29/1900")` is 60, `YEAR`, `MONTH`, `DAY` of 60 give
1900, 2, 29, and weekdays before March 1900 count the false day: `WEEKDAY(1)` is 1 (Sunday)
although January 1, 1900 was a Monday. Serial 0 is "January 0, 1900" (`DAY(0)` is 0,
`WEEKDAY(0)` is 7).

**Strict**: serial `d` is `1899-12-30 + d`, there is no February 29, 1900, and weekdays are the
true ones. Dates in January and February 1900 differ from Excel by one day.

**Evidence**: suites `dates` (57 rows) and `text_number` (`2/28/1900`, `2/29/1900`,
`3/1/1900`); suite `dates_1904` shows the 1904 system has no such day.

## `fifteen_digit_precision`

**Excel**: number to text keeps at most 15 significant digits, rounded with ties down
(`=0.1+0.2&""` is `0.3`, `=999999999999999.5&""` is `999999999999999`); text to number keeps
the first 15 significant digits and drops the rest (`VALUE("0.12345678901234567")` is
0.123456789012345, `VALUE("12345678901234.567")` is 12345678901234.5). A number literal in a
formula is read the same way when Excel computes it: `=0.30000000000000004` is 0.3,
`=9007199254740993` is 9007199254740990, in any context (an operand, a function argument, an
array constant). A text form longer than 20 characters is written in scientific form, and
with a three-digit exponent the mantissa loses digits to keep to 20, rounded half up
(`=1.2345678901234567E-300&""` is `1.2345678901235E-300`).

**Strict**: number to text is the shortest text that gives the double back
(`0.30000000000000004`); text to number and number literals are correctly rounded.

**Evidence**: suites `number_text` (324 rows), `text_number` (516 rows) and `literals` (126
rows: 18 literals of 15 to 22 significant digits in seven contexts).

## `comparison_rounding`

**Excel**: the comparison operators and the `COUNTIF`-family criteria treat two numbers as
equal when they agree after rounding to 15 significant digits with ties down: `=0.1+0.2=0.3` is
TRUE and `=0.1+0.2>0.3` FALSE; `COUNTIF` counts `0.1+0.2` as 0.3. Exact lookups do not:
`MATCH(0.1+0.2,{0.3},0)` and `VLOOKUP(0.1+0.2,…,FALSE)` give `#N/A`.

**Strict**: numbers compare as doubles.

**Evidence**: suite `compare`, tags `rounding=`, `rounding<`, `rounding>` (seven bases, each
against values 1 to 15 parts in 1E16 away, 1 to 8 units in the last place either way, and its
14-, 15- and 16-digit roundings) and `rounding_formula`, `rounding_match`, `rounding_countif`,
`rounding_vlookup`.

## `cancellation_snapping`

**Excel**: when the last operation of a formula, outside any parentheses, is an addition or a
subtraction, and its result is less than 8 units in the last place of its left operand, the formula
gives 0. `=0.1+0.2-0.3`, `=(0.1+0.2)-0.3` and `=-0.3+0.1+0.2` are 0. Anywhere else the IEEE result
stands: `=(0.1+0.2-0.3)`, `=0.1+0.2-0.3+0`, `=(0.1+0.2-0.3)*1`, `=IF(TRUE,0.1+0.2-0.3)` and
`=SUM(0.1+0.2-0.3)` are 5.55E-17, and `=0.1+0.2-0.3=0` is FALSE. `SUM` applies the same rule to its
own additions: `=SUM(0.1,0.2,-0.3)` is 0, and so is `SUM` of an array expression holding them;
`SUMPRODUCT` does not, and gives 5.55E-17. An array result follows the rule element by element: in
`=A1:A7-B1:B7`, a dynamic array or a legacy array formula, each element is 0 where its result is
less than 8 units in the last place of its own left operand, and only there; nested
(`=(A1:A7-B1:B7)*1`, `IF`, `LET`, `TRANSPOSE`) no element snaps.

**Strict**: the IEEE result.

**Evidence**: suite `cancellation` (703 rows): nine bases from 5E-300 to 1E15, each minus a value 0
to 4,096 units in the last place away, as the last operation and inside `(…)*1`; then 5 to 10 units
either way, in both operand orders, for bases at both ends of a binade. Measured in units of the
left operand's last place, every result below 7.5 units snapped and every result from 8 units on did
not; measured relative to either operand's magnitude, or in units of the larger or the smaller
operand, the snapped and kept cases overlap. Suite `dyn_cancel` (21 formulas, captured from Excel
for Mac and for Windows, which agree): arrays of pairs 1, 4, 7, 8 and 16 units in the last place
apart, as the last operation and nested, in dynamic and legacy array formulas, and `SUM` and
`SUMPRODUCT` of array expressions.

## `pivot_wrong_subtotals`

**Excel**: in a pivot table, the subtotals by function of a field (Field Settings, "Custom") show wrong
figures in the totals across the other axis when the values field (Σ Values) stands outside that field on
its axis. All of these must hold: two data fields or more, Σ Values on the rows above the field, another
row field inside it, and a column field; the wrong figures are then in the Grand Total column and in the
column fields' subtotals, while each column's own are right. With Σ Values on the columns, the total rows
go wrong the same way. A subtotal there is right only when the data fields, together and whatever column
they summarize, keep the statistic it needs, or a subtotal by function of the axis's innermost field or
of a field outside Σ Values needs it too:

| Subtotal | Right when one of those is | Otherwise |
|---|---|---|
| Count | always | |
| Sum | Sum, Average, StdDev, StdDevp, Var or Varp | 0 |
| Max, Min, Product | the same function | 0 |
| Count Numbers | Count Numbers, Average, StdDev, StdDevp, Var or Varp | 0 |
| Average | Average, StdDev, StdDevp, Var or Varp, or Sum beside Count Numbers | 0 beside Count Numbers, else `#DIV/0!` |
| StdDev, StdDevp, Var, Varp | StdDev, StdDevp, Var or Varp | 0 beside Average or Count Numbers, else `#DIV/0!` |

A table of Sum of Amount and Max of Qty, its values first on the rows and the years on the columns, shows
an Average subtotal of `#DIV/0!` and a Min of 0 in its Grand Total column, beside right ones for each year.
This is a bug in Excel, its reason not known: the figures are as if the subtotals were made from running
statistics that only the data fields had asked for.

**Strict** (`xlrecalc.pivot.compute(..., quirks=xlrecalc.Quirks(pivot_wrong_subtotals=False))`): the
function over the records, as everywhere else in the table; a calculated field's subtotals by function are
empty, as elsewhere. Figures written to a file this way last until Excel next refreshes the table: it puts
its own back.

**Evidence**: capture `pivot_values_first` (Excel for Windows and Excel for Mac, which lay each table out
themselves and agree on every figure; a refresh changes none): each function kept alone against every
subtotal, data fields over two columns, three row fields, one and two column fields, blanks, texts,
errors, hidden items, a calculated field, values shown as others, and the positions where Excel is right.

## `pivot_incomplete_totals`

**Excel**: where a pivot table holds a Max, a Min or a Product, some of its totals leave out rows whose
values are not numbers. Take the count of customers and the largest sale, by region and year:

| | 2025: customers | largest | 2026: customers | largest | Total customers | Total largest |
|---|---|---|---|---|---|---|
| East | 2 | 120 | 1 | 200 | 3 | 200 |
| West | 1 | 50 | 1 | 90 | 2 | 90 |
| Grand Total | 3 | 120 | 2 | 200 | *(empty)* | 200 |

There are five customers, and the cell that should say so is empty. With Sum in the place of Max it says 5.
The Max, Min or Product may be any value field's, a calculated field's, or a row field's subtotal by
function (Field Settings, "Custom"). Then each value field, whatever its function, leaves out the innermost
rows where it holds no number, date or error (texts, logicals and blanks alone), in the totals that stand in
both a total row and a total column: a parent row's or the Grand Total row's, in the Grand Total column or a
column parent's total. A row's own total and a column's are right, as is a table without row fields or
without column fields. Value filters and sorts by values go by the totals as shown. This looks like a bug in
Excel, its reason not known.

**Strict** (`xlrecalc.pivot.compute(..., quirks=xlrecalc.Quirks(pivot_incomplete_totals=False))`): a value
field's totals take in every record, as they do beside a Sum. Figures written to a file this way last until
Excel next refreshes the table: it puts its own back.

**Evidence**: capture `pivot_count_totals` (Excel for Windows and Excel for Mac, which agree on every
figure): counts, sums, averages, deviations and extremes side by side over fields of numbers, texts, blanks
and both mixed, logicals, dates and errors, one and two row and column fields, subtotals by function, hidden
and collapsed items, filters, sorts, values shown as others, calculated fields and calculated items.

## Excel semantics, not quirks

`CHAR` and `CODE` number characters in the platform's set, with en-US regional settings: Excel
for Mac's is Mac OS Roman, and `CODE` of a character outside it is 95 (capture `codepage`); Excel
for Windows' is Windows-1252, its five undefined codes (129, 141, 143, 144, 157) giving the C1
controls of those codes, and `CODE` of a character outside it is 63 (capture `windows/codepage`).
On both, `CODE` of a C1 control (U+0080 to U+009F) is its own code.

On opening a file whose calculation properties let it keep the cached values, Excel recalculates
the cells whose formula carries `ca="1"`, the mark it writes on every volatile cell and every cell
depending on one, and keeps the rest; a volatile function in a cell's own text without the mark,
as another program may write it, makes it recalculate every formula (capture `volatile_names`;
`open_calc`'s `volatile` row is that unmarked case).

Matched unconditionally, because no caller would want otherwise or there is no meaningful
alternative: no subnormal numbers (a result or a constant below 2.2250738585072014E-308 in
magnitude is 0); `=0^0` and `POWER(0,0)` are `#NUM!`; text compares without case; a blank is 0,
`""` or FALSE by context; `DATE` adds 1900 to a year from 0 to 1899; `ROUND` and `ROUNDDOWN` work on the 15-digit
decimal value, and `ROUNDUP` is `ROUNDDOWN` plus one unit at the last kept place, added in
doubles (`ROUNDUP(2.675,2)` is 2.6799999999999997; capture `rounding`); `IMCOT` of a real number is 0 from
2^27, where `IMTAN` and `SIN` are `#NUM!`, and `IMLOG2` divides by the double just below ln 2, so `IMLOG2(1E20)` is
66.4385618977473, a unit above the true value's 15th digit (capture `complex_family`).

`BESSELI`, `BESSELJ`, `BESSELK` and `BESSELY` give Excel's values, not the exact functions': Excel
computes them with the approximations of Numerical Recipes in C (2nd edition, sections 6.5 and 6.6),
accurate to about 1E-8 relative, and the package evaluates the same approximations, with their
published coefficients, in its own code in doubles, which match every captured row bit for bit on
macOS (capture `bessel_family`, 4,359 rows); where the platform's sine and cosine differ in the last
bits, `BESSELJ` and `BESSELY` from x = 8 may differ by a few units in the last place (up to 4 on
Linux x86_64; 8 are allowed). Excel's results differ from the printed approximations in four places,
and the package follows Excel:

- J0 from x = 8: the coefficient printed as -0.1098628627E-2 is -0.1098628267E-2 (two digits
  transposed).
- J1 from x = 8: the coefficient -0.3516396496E-4 appears twice, which raises the degree of the
  polynomial by one; `BESSELJ(8,1)` is 0.2346283865070744 where the function is 0.234636346853915,
  and the error reaches about 3E-5 relative at x = 8, less beyond.
- Y0 below x = 8: the logarithmic term is `0.636619772 * (J0(x) * ln x)`, not
  `(0.636619772 * J0(x)) * ln x`.
- Y0 and Y1 from x = 8: the second term is `z * (cos(xx) * a2)`, not `(z * cos(xx)) * a2`.

The order n is refused below 0 before it is truncated (`BESSELJ(2.5,-0.5)` is `#NUM!`) and above
1E7 (10,000,001 is `#NUM!`); a result that is not finite is `#NUM!` (`BESSELI(1E-10,50)`, where the
downward recurrence ends in 0 / 0, and K and Y from n = 180 at x = 2.5, where the upward one
overflows); one that underflows is 0. J and Y are `#NUM!` once the angle of the asymptotic form,
x less 0.785398164 for order 0 or 2.356194491 for order 1, reaches 2^27 - 1, one below the angle
`SIN` refuses; I is `#NUM!` past x = 709.7, before `exp` overflows (709.7 is computed, 709.71 is
not). An empty argument is `#N/A`.

## Known deviations

### Note boxes under rows inserted below a fitted row

When rows are inserted below a row fitted to its text, Excel for Windows moves the boxes of the
notes below them inconsistently: some as far as the rows inserted, others as if each new row had
the fitted row's height, though it saves the new rows at the default height.
`structure.edit_note_shapes` moves every box by the rows inserted, as their stored sizes give
(capture `windows/note_fit`: 3 of 5 boxes differ, pinned in `tests/test_structure_ranges.py`). A
note's box shows only while the note is displayed.

### A chart series that loses its references

A chart series whose references an edit loses: `structure.edit_chart` (deprecated) writes `#REF!` in
each reference, its form and caches kept. Excel rewrites the caches, writes categories that read a
deleted sheet as a multi-level reference (capture `structure_paste`, both platforms, pinned in
`tests/test_structure_paste.py`), and in a chart left with no series that reads cells moves the
series' title and categories into the chart's extensions. The series reads `#REF!` either way.

### A sheet's copy keeps its formulas' form

A sheet's copy (`structure.Edit.copy_sheet`) keeps the sheet's formulas in the form the sheet
writes them, where Excel's copy may write a run of formulas alike in R1C1 form, written one by
one on the sheet, as one shared formula. Excel's own save writes such runs shared (capture
`structure_paste`: the unedited save shares B21:B26, C30:H30 and J21:K23 and keeps the pairs,
the run of three absolute references and the lone formula as written). The formulas read the same.

### Typed formulas are not corrected

`Workbook.set_formula` and `xlrecalc.file_formula` make no correction to a typed formula: one
Excel's formula bar would complete or offer to correct raises `FormulaError`. Excel adds the
closing parenthesis without asking to some formulas left open (`=SUM(A1:A3` is stored as
`=SUM(A1:A3)`): those that begin with a function call, after minus signs if any, whose opening
parenthesis is the only one outside strings, with something after it, and that are well
formed once closed. Every other slip typed was answered with a box (capture
`typed_completion`, Excel for Windows; `tests/test_file_formula.py` checks the rule against
every row). The package refuses both, so a formula never changes without the caller seeing it.

### GROUPBY and PIVOTBY

`GROUPBY` and `PIVOTBY` (captures `dyn_groupby`, `dyn_pivotby`, Excel for Mac and for Windows alike): `GROUPBY`
with `STDEV.P` gives one group a result one unit in the last place from Excel's (20.548046676563256 for
20.548046676563253; 1 listed cell on each platform), though `STDEV.P` of the same values matches elsewhere and
Excel's total row matches the package's. What no capture shows is reported, not computed: an empty fields or values
argument (`empty_args` shows only the first cell, 5 listed rows), field relationship 1 with subtotals, a sort by a
value column with several fields, generated headers for several fields or values (and any in `PIVOTBY`), a filter
with a header row, a `LAMBDA` among several functions, and several functions over several value columns.

### ERROR.TYPE of an uncalled LAMBDA

`ERROR.TYPE` of a `LAMBDA` left uncalled is `#N/A` in Excel, as for a value that is not an error; the package gives
`#VALUE!` (capture `error_text`, 2 listed rows).

### Arrays past the array limit

An array past `ReadLimits.max_array_cells` (ten full columns by default) is not made: the formula keeps the value
the file holds and is reported. Over a whole sheet this stops `CORREL`, `LINEST`, `XIRR` and `XNPV`; given `CORREL`
over the whole sheet Excel too keeps the value the file holds, though it computes `CORREL` over ten columns
(captures `array_size`, `array_functions`). `LINEST`, `XIRR` and `XNPV` were not captured at that size. `SUMPRODUCT`
over whole columns reads each column down to its last value (a padded array, ARCHITECTURE.md §7.7) and computes over
the whole sheet, as Excel does; a whole column times a whole row, every pair, still passes the limit. The database
functions walk their non-blank cells, and are computed at any size.

### Recursion through LAMBDA

Recursion through `LAMBDA` (captures `lambda_depth`, 99 formulas, and `lambda_more`): Excel stops it
with `#NUM!` at a budget of 65,536, each call in progress costing 8 plus 4 a parameter (optional
ones too, given or not) and 4 a `LET` name its body binds, which the package follows exactly
for plain bodies. Excel counts what a body evaluates at its deepest call too: a body that calls
`SUM` with four or eight arguments stops one or two calls earlier (3 rows). It also runs a call
in tail position, with nothing after it in the body, past the budget, to between 8,000 and
10,000 calls (2 rows). The package charges both as any other call. A `LET` name is charged
whether or not the branch holding it runs, as in Excel (capture `lambda_more`).

### Arrays of references

A function given an array of references (`N(OFFSET(Z1,{0;1;2;3},0))`, `SUBTOTAL(9,OFFSET(...))`,
`COUNTIF(INDIRECT({"Z1";"Z2"}),">0")`) is read as capture `array_refs` shows Excel reading it
(both platforms, every cell matched): `N`, `ROW`, `SUBTOTAL` and `COUNTIF` apply to each
reference, `SUMPRODUCT` reads their values, and `SUM` applies to each reference in a legacy
formula (an array formula or not) and reads their values in a dynamic-array formula
(`SUM(OFFSET(Z1,{0;1;2;3},0))` is `{1;2;2;3}` in an array formula, 8 in a dynamic one). In a
legacy formula that is not an array formula, `INDEX` given an array of row numbers gives the
first one's reference (`SUMPRODUCT(INDEX(Z1:Z4,ROW(Z1:Z2)))` is 1 there, 3 in an array formula).
Another function given one, or an operator, is not computed: the formula keeps the value the file
holds and is reported (`an array of references read by MAX`).

### Volatile only through a defined name

A cell volatile only through a defined name, whose formula lacks Excel's `ca="1"` mark (Excel writes it on every such
cell; another program may not), in a file whose cached values are trusted. Excel keeps its cached value on opening and
does not count it volatile until the formula is entered again, so a save keeps it too (capture `volatile_names`,
`offset_name_no_ca`). Until Excel computes the cell, an edit recomputes it neither as volatile nor through the name's
references, whatever the volatile function in the name and also where the name names the edited cell (in `OFFSET` or
outside it); an edit of a cell its own text names, or a plain name in it, does, and from then on every edit does, one
touching no cell it reads too. Until then an edit reaches none of its dependents through it, and a dependent
recomputed for another reason reads its cached value. A full calculation, or an opening that computes it
(`fullCalcOnLoad`), computes it too (capture `volatile_edit`). xlrecalc does the same, and differs in one way: a save
computes it (`Workbook.save`, and the module's `xlrecalc.recalculate`). A marked cell, and one calling a volatile
function in its own text, are computed after an edit (`volatile_edit`). Excel's own files mark every volatile cell, so
these cases arise in files another tool wrote. A cell marked `ca="1"` without being volatile is recomputed on opening
as in Excel, and its dependents follow when its value changes, where Excel keeps an unmarked dependent's cached value
(`plain_add_ca`); in a file Excel saved the two agree.

### A formula set through the API that reads a cycle

A formula set through the API that reads a cycle in a workbook whose cached values are trusted, before
any evaluation has reached the cycle, is computed from the cycle's cached value; Excel gives 0 (capture
`circular_cached`). Once evaluation has met the cycle, the formula is 0, as in Excel.

### Regular expressions: PCRE2 constructs

Regular expressions (capture `regex_family`): a pattern using a PCRE2 construct Python's `re`
has no faithful rewriting for (`\K`, a look-behind of varying length, branch reset `(?|`,
recursion `(?R)`, a Unicode property `\p{...}`, `\X`, flags set inside the pattern) is not
computed, and the cell is reported (14 rows).

### Regular expressions past Excel's match limit

Regular expressions past Excel's match limit (capture `regex_limit`): Excel gives `#VALUE!`
past about 1,000,000 PCRE2 steps. A search whose worst case, estimated from the pattern's shape
and the text's length, passes that limit is not run, and the cell is reported and keeps its
value (50 rows). The estimate is not PCRE2's step count and errs toward reporting: Excel gives
`#VALUE!` on 36 of those rows and answers 14, where PCRE2's own optimizations leave it fewer
steps (`(x+x+)+y` is FALSE at every length, by its check for the required `y`).

### Unions of ranges

A union of ranges (`SUM((A1:A3,C1:C3))`) is read as captures `unions`, `union_args` and
`union_spills` (both platforms), `modern` and `info_family` show Excel reading it, function by
function and argument by argument; a function given a union that no capture shows is not
computed, and the cell keeps the file's value and is reported (`a union of ranges in
AVERAGEIFS`). `CELL` given a union reads its first area's first cell, but its
`"address"` is that cell's address, then each other area's (`$AA$1,$AA$4` for
`($AA$1:$AA$2,$AA$4)`, `$X$1,$Z$1:$Z$3` for `(X1:X3,Z1:Z3)`).

### Sorted searches through cells of mixed kinds

A sorted search (`MATCH` 1 and -1, `LOOKUP`, `VLOOKUP` and `HLOOKUP` sorted) bisects only the cells
of the key's kind. Excel's search is moved by every position, blank cells included, by a rule the
capture does not settle: over text followed by blank cells the two stop at different cells (capture
`lookup_kinds`, both platforms, where a column of text ending in two blank cells finds the cell
Excel finds only for some keys), and a descending search through ascending cells of mixed kinds, or
with blank cells between, is `#N/A` in Excel. Where the kinds alternate, ascending, the captured
searches agree.

### FORMULATEXT's @

`FORMULATEXT` of a legacy formula shows the `@` Excel shows (captures `formulatext_at`, `formulatext_names` and
`info_family`, every row matched on both platforms). Excel shows `@` before a reference to more than one cell or an
array constant where one value is taken: the whole formula, an operator's operand, and an argument of a value
parameter (`=@A1:A3`, `=LEN(@A1:A3)`, `=COUNTIF(A1:A3,@A1:A3)`, `=TRANSPOSE(@A1:A3)`); a parameter that takes a
reference takes a range as it is (`=SUM(A1:A3)`), though an operator inside it takes values (`=SUM(@A1:A3*@B1:B3)`),
and one that takes an array keeps arrays (`=SUMPRODUCT(A1:A3*2)`). It shows `@` before a call that may give more
than one cell: a function that makes arrays, `INDIRECT`, a spill reference, and calls whose arguments decide their
shape (`=@INDEX(A1:A3,0)` but `=INDEX(A1:A3,1)`, `=@OFFSET(A1,0,0,2)` but `=OFFSET(A1,0,0,1)`,
`=@XLOOKUP(1,A1:A3,B1:C3)` but `=XLOOKUP(1,A1:A3,B1:B3)`, `=@LET(x,A1:A3,x)` but `=LET(x,A1:A3,SUM(x))`), and always
before `CELL`, `TRIMRANGE` and `REGEXEXTRACT`. A defined name shows it as what it names would (`=@Many`, `=One`,
`=SUM(Many)`); a table's column taken as a value is shown as one row's cell (`=T[@A]+1`, in the table's rows or
not), and the table's other parts by their shape (`=@T[#Headers]`, `=@T`, `=T[[#Headers],[A]]`). `IF` and `IFNA`
take their branches as they are and show `@` before the call when a branch is a range (`=@IF(B1>0,A1:A3,0)`), where
`IFERROR` shows it before the branch; a parenthesized range shows it inside the parentheses (`=(@A1:A3)+1`); a union
never shows it (`=(A1,B1)`); a `LAMBDA` called in place shows it before the call and before each use of a parameter
taken as a value (`=@LAMBDA(x,@x+1)(A1)`). Each parameter's class is the registry's argument kind. A formula the
captures do not decide (a shape its arguments leave open, a name scoped to a sheet, a `LET` name taken as a value, a
branch of `IFS` or `SWITCH`, a table's column of one data row) is not computed, and the cell is reported. Every
dynamic-array formula is given as the formula bar shows it.

### WEEKNUM with an undocumented type, and a DATEDIF row

`WEEKNUM` with a type the documentation lacks gives `#NUM!` here. Excel's result for such a type can change between runs, and even between two cells holding the same formula in one calculation, `#NUM!` or a week number, so no result can be expected to repeat it; every such row of capture `dates_family` is listed, whatever it gives. `DATEDIF` from December 31, 1900 to March
1, 2000 in `YD` is 60 here and 61 in Excel, where every neighbor fits the rule (one row).

### The B functions

`FINDB`, `SEARCHB`, `LEFTB`, `RIGHTB`, `MIDB`, `LENB` and `REPLACEB` behave as this English Excel for Mac computes
them, counting no text double (capture `text_family`). With a double-byte language as the default, Excel documents
them counting such text as two; that belongs to localization, which the package does not do (ARCHITECTURE.md §1.2).

### Characters outside the first plane

A character outside the first plane (an emoji, written as two UTF-16 units) counts as one in `LEN`, `MID`, `REPLACE`,
`FIND`, `SEARCH`, `LEFT` and `RIGHT`, and as two in `LENB`, `MIDB` and `REPLACEB`, which can cut it in two; a
wildcard's `?` matches one unit, so it takes `??` in `SEARCH` and in criteria (`COUNTIF`, `MATCH`), and a match
starts only where a character starts; the limit of a text, 32,767, counts units (capture `text_family`, Excel 16.115;
16.114 counted units in `LEN`, `MID`, `REPLACE`, `FIND` and `SEARCH` too). Where `&` cuts a longer text in the
middle of one, Excel's `LEN` leaves its half out of the count, and here it counts (6 rows of `long_texts`).

### The group before the first date in GETPIVOTDATA

Excel writes `"<"` for the group before the first date of a field that groups dates. Where no date lies before
it, `"<"` is `#REF!` for months, hours, minutes, seconds and groups of several days, as here, but in Excel finds the first
group of a field of single days, quarters or years (3 rows of `pivot_numbers`).

### ENCODEURL, FILTERXML and EUROCONVERT by platform

`ENCODEURL`, `FILTERXML` and `EUROCONVERT` give `#NAME?` in Excel 16 for Mac in every file form and with any
arguments (captures `mac_gaps`, `function_names`, `encodeurl`), and so they do under `platform="mac"`: a cell using
one computes to `#NAME?` where Excel for Mac computes it. Excel for Windows, the default, knows `ENCODEURL` and
`FILTERXML` written with `_xlfn.` only (without it, `#NAME?`, and so under `platform="windows"`): there `ENCODEURL`
is computed (capture `windows/encodeurl`; a result of 32,767 characters or more is `#VALUE!`, whatever the
argument's length), and so is `FILTERXML` (capture `windows/filterxml_family`, every row; an XPath construct its
evaluator does not cover, such as a variable, the `namespace` axis or `processing-instruction()`, is reported).
`EUROCONVERT` is `#NAME?` on Windows too in either form (captures `windows/function_names`, `windows/bonds_more`):
Excel for Windows computes it only with its Euro Currency Tools add-in loaded, and a file then holds the call as one
to the add-in's workbook (`[1]!EUROCONVERT(...)`, through an external link), which the package computes as the
add-in does (capture `windows/euroconvert_typed`, every row), on either platform. The link's target is not read: a
call `[n]!EUROCONVERT` is taken as the add-in's whatever workbook it names. Any other name the package does not compute (an add-in's
function, a name no Excel knows) keeps its cached value and is reported, since what Excel shows depends on add-ins
the file does not record.

### Declared tolerances: statistics_family

Within declared tolerances: the sums of powers and regressions (`AVEDEV`, `DEVSQ`, `GEOMEAN`, `HARMEAN`,
`KURT`, `SKEW`, `SKEW.P`, `TRIMMEAN`, `FISHER`, `FISHERINV`, the regression family, `PHI`, `GAUSS`, `CONFIDENCE`) within
4 units in the last place; `GEOMEAN` near 1E150 and `KURT` and `FORECAST` on a few rows are further, and listed.

### Declared tolerances: finance_family

Within declared tolerances: `CUMIPMT`, `CUMPRINC`, `DB`, `DDB`, `MIRR` within 8 units in the last place,
`EFFECT`, `NOMINAL`, `ISPMT`, `PDURATION`, `RRI`, the discounted securities and Treasury bills within 4. 84 rows of `CUMIPMT`
and `CUMPRINC` are further, at tiny rates and in tiny principals, where Excel's result carries noise that neither a sum
of periods nor a difference of balances reproduces (with one more in `empty_args`, 85 rows in all); one row of `TBILLEQ` too.

### Declared tolerances: distributions_family

Within declared tolerances: the discrete distributions (`BINOM.DIST`, `BINOMDIST`,
`BINOM.DIST.RANGE`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `POISSON.DIST`, `POISSON`, `HYPGEOM.DIST`, `HYPGEOMDIST`)
within 8 units in the last place; `GAMMA`, `GAMMALN`, `ERF`, `ERFC` and their `.PRECISE` forms, `EXPON.DIST`,
`WEIBULL.DIST`, `LOGNORM.DIST` and `LOGNORM.INV` within 4 (`EXPON.DIST` matches bit for bit on the reference
platform, but about ten of its rows lie within 0.15 units of a rounding midpoint, where another platform's `exp` can
round the other way). 121 rows of the discrete ones are further, most at 1,000 trials and more, where Excel's terms
are none of the exact count of ways times the powers, `lgamma` or Catherine Loader's saddle-point algorithm (the
largest group of known deviations in en-US), and 48 of the others, for Excel's own `exp`, `pow`, `erf` and `gamma`; both
groups rest on the platform's math library. `BINOM.INV` and `CRITBINOM` where alpha equals the
probability of no success give 1 in Excel with 1, 2 or 4 trials and 0 with 3, where the documented rule gives 0; at
a tie past 0 they follow the rule (capture `ties_tiny`, 15 rows, and one of `distributions_family`). No computation of
the cumulative probability tried, as a sum of exact terms, of `lgamma` terms or of logarithms, with either
comparison, fits every tie.

### Declared tolerances: continuous_family

Within declared tolerances, on its 5,059 rows: the beta, gamma, chi-squared, F and t distributions, their
inverses and tests declare a relative tolerance ([ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md)
§8.1), each its largest difference from Excel on the capture (in parentheses, on the reference platform,
`REFERENCE_PLATFORM` in `tests/test_captures.py`) rounded up to a power of ten. 1E-12: `CHISQ.DIST` (3.1E-13), `F.DIST` (7.5E-13), `F.DIST.RT` (6.9E-13),
`F.INV` (9.4E-13), `T.DIST` (1.4E-13), `T.INV` (7.8E-13), `Z.TEST` (1.6E-13), `ZTEST` (1.6E-13). 1E-13: `BETA.DIST`
(4.7E-14), `BETA.INV` (2.8E-14), `CHISQ.DIST.RT` (6.2E-14), `CHISQ.INV` (3.3E-14), `CHISQ.INV.RT` (1.1E-14),
`F.INV.RT` (2.8E-14), `GAMMA.DIST` (9.6E-14), `GAMMA.INV` (1.4E-14), `T.DIST.2T` (1.2E-14), `T.DIST.RT` (1.2E-14),
`T.INV.2T` (3.7E-14), `TINV` (1.2E-14). 1E-14: `BETADIST` (1.5E-15), `BETAINV` (1.2E-15), `CHIDIST` (8.1E-15),
`CHIINV` (1.0E-15), `CONFIDENCE.T` (5.4E-15), `F.TEST` (2.5E-15), `FDIST` (1.7E-15), `FINV` (4.0E-15), `FTEST`
(2.5E-15), `GAMMADIST` (1.3E-15), `T.TEST` (2.7E-15), `TDIST` (6.0E-15), `TTEST` (2.7E-15). 1E-15: `CHISQ.TEST`
(6.1E-16), `CHITEST` (6.1E-16), `GAMMAINV` (9.2E-16).
110 rows are listed. In 97 of them Excel's result is the further from the true value (each group checked against
40-digit arithmetic, a closed form or a limit): an inverse at a probability of 1E-300, where Excel's search stops
short or gives `#NUM!` (19 rows); `T.INV`, `T.INV.2T`, `CHISQ.INV`, `CHISQ.INV.RT` and `CONFIDENCE.T` at 1E10 degrees
of freedom, about 2E-7 from the root or `#NUM!` (22 rows); `T.INV`, `T.INV.2T` and `CONFIDENCE.T` at 1E6 degrees of
freedom, 1E-12 to 3E-9 from it (19 rows); `T.INV.2T` near 1 at one degree of freedom, 6E-12 to 3E-5 from
tan(π(1 − p)/2) (4 rows); the t distribution at 1E-10, exactly 0.5 in Excel, 1 for two tails, where it is 0.5 and
the density times 1E-10 (21 rows); at an extreme shape or value, `#NUM!` where the result exists, 0, a quantile that
underflows to 0 or a tail of 2.5E-154 (8 rows), or a search that stops short, 0.999999 or 0.5 for 1 (4 rows).
`CHISQ.INV.RT` and `CHIINV` at one degree of freedom invert the left tail at 1 − p, as Excel does, so that a p of
at most 2^-54 (about 5.55E-17) is `#NUM!`; Excel's p is a unit of 1.1E-16 from 1 − (1 − p) on some rows, which
shows where p is small (12 rows). One row is ours: `BETA.DIST` with both shapes 1E300 is `#NUM!` here, where the
continued fraction does not converge within its terms, and 0.5 in Excel (1 row).
Seven formulas at a shape of 1.7E308 (`BETA.DIST` and `GAMMA.DIST` cumulative, `BETA.INV`) keep Excel calculating
past 90 seconds, alone in a workbook, where the other 55 timed, densities at 1.7E308 among them, take at most 5
seconds with the open (`tests/captures/slow_cases.tsv`);
they are not captured, and here they give their limits, 0 or 1, or `#NUM!`. Every function here does bounded work on
any input: each series and continued fraction stops at 20,000 terms, `#NUM!` past them, and each inverse is a
bisection over the doubles' bit patterns, at most 64 evaluations.

### The platform's math library

The platform's math library: three rows match Excel on the reference platform (`REFERENCE_PLATFORM` in `tests/test_captures.py`) (bit for bit, or within the
function's declared tolerance) and differ on another, where a last-bit difference in `erfc`, `exp`, `log1p` or `expm1` survives a cancellation: `GAUSS(1E-5)`, which
subtracts 0.5 from the normal distribution (as Excel's own result shows), and two rows of `IPMT` with payments due in
advance (`empty_args`). They are listed on every platform, so the published counts do not depend on it.

### The platform's math library, in text

The platform's math library, in text: 67 rows of `complex_family` match Excel here and may differ elsewhere. A complex
result is text, each part rounded to 15 significant digits, so a declared tolerance in units in the last place cannot
apply; where a part computed through `sin`, `cos`, `exp`, `log`, `sinh`, `cosh` or `atan2` lies within one unit in the
last place of a midpoint between two 15-digit decimals (63 rows), or an imaginary part is exactly 1, written `i`
where the double below it is written `1i` (9 rows, 5 of them among the 63), another platform's last bit can round
the text the other way: on Linux, `IMSEC("-2.5-1.5j")` gives `-0.364130793588459+...` where Excel gives
`-0.36413079358846+...`. `tests/test_complex_boundary.py` derives the rows. They are listed on every platform.

### Excel for Windows' math library

Excel for Windows' math library: under `platform="windows"` every suite of `capture/suites.py` is compared with
Excel for Windows' capture (`windows/<suite>`) as with the Mac's. Its last digits differ from Excel for Mac's in 113
rows (`ATAN`, `ATAN2`, `TAN`, `COT`, `ACOT`, `LOG`, `LOG10`, the t distribution, `GAMMA.DIST`, `CONFIDENCE.T`,
`BESSELJ`, `BESSELY`, and `BETA.INV` and `F.INV` near 1E-150), all within the functions' declared tolerances or
among the rows the Mac lists already, but one: `IMCOSH("3+4i")`, whose imaginary part Excel for Windows writes
`-7.58155274274654` and Excel for Mac `-7.58155274274655`, which the package gives on both platforms. It is listed
for Windows.

### VDB from a fractional start

`VDB` from a fractional start, or late in a schedule, differs in its last bits on 75 of the 317 rows of `finance` that
sweep fractional periods (5 to 1,131 units in the last place, Excel's rule otherwise reproduced): the book value carried
period by period rounds differently from Excel's, and a straight-line amount computed once or a closed-form book value
fit no more rows. Listed in `tests/test_captures.py`.

### Empty arguments

`VDB` with an empty `factor` is `#DIV/0!` in Excel and 0 here (two rows of `empty_args`). Two others there carry the known noise of `MULTINOMIAL` and `CUMIPMT`.

### Text order

Each platform has its own order of text, captured for printable ASCII, the signs and letters of
Latin-1 that Excel's own captures hold, every letter of Latin Extended-A, -B and Additional, Greek
and basic Cyrillic (captures `collate_chars`, `collate_latin`, `collate_pairs`, on Excel 16.115 for
Mac and Excel 16.0.20527 for Windows, locale and sort locale en-US), and checked on words of some
twenty languages (`collate_words`, `collate_texts`). Case is ignored; an accented letter sorts with
its base and an accent counts only between texts otherwise equal (`lodz` < `łódź` < `z`); Greek
sorts after Latin, Cyrillic after Greek, each in its alphabet's order.

- On the Mac: marks before digits before letters, none ignored; `æ` and `œ` sort as `ae` and `oe`
  with a mark, without equalling them; `ª`, `º`, `µ` and `ſ` equal `a`, `o`, `μ` and `s`.
- On Windows, the default: `'` and `-` count only between texts otherwise equal; other marks follow
  code order, then `+ < = >`, `« » § µ ¶`, digits and letters; `æ`, `œ` and `þ` equal `ae`, `oe` and
  `th`; `ª` and `º` sort right after their letter without equalling it.
- On both, `ß` equals `ss`, and `ǆ`, `ǉ`, `ǌ`, `ĳ` and the ligatures (`ﬁ`) their letters.

- Signs beyond ASCII (dashes, curly quotes, currency, spaces of other widths, common mathematical
  ones; capture `collate_signs`) sort among the marks. On Windows every dash counts as `-` does, and a
  soft hyphen, the zero-width joiners and `₽` not at all. No curly quote
  or dash equals its plain twin on either platform: `don’t` is not `don't`, `2020–21` not `2020-21`. On
  the Mac alone a no-break space, and every space of another width, is a space, `²` is `2`, `…` is
  `...` and `™` is `tm`.

A character outside these captures (another script, a letter of another block) sorts after all of these by code point, and a control character before them: our
choice, so it may not sort as Excel sorts it. The case of a letter outside the first plane (Deseret,
Osage) is not ignored, uncaptured too.

What a function takes as the same text (captures `fold_functions`, `fold_more`,
`pivot_same_items`):

- `=`, criteria (`COUNTIF(r,"ß")` counts `ss`), `SWITCH`, `UNIQUE`, `GROUPBY`, `XMATCH`, `XLOOKUP`, the
  database functions' headers and the names of a pivot table's fields in `GETPIVOTDATA`:
  what the platform's order holds equal, an `é` typed as a letter and an accent included.
- `MATCH`, `VLOOKUP`, `HLOOKUP`, `SEARCH` and every pattern with `*` or `?`: character for character,
  so `MATCH("ß",r,0)` finds `ẞ` and passes over `ss`.
- `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` without case: as `LOWER` gives them.
- A pivot table's item, in `GETPIVOTDATA`: on Windows as `UPPER` gives it, on the Mac character for
  character. There the Roman numeral `Ⅰ` is also `i` (2 of 232 cells, not followed).

These rows differ from Excel, and are listed in `tests/test_captures.py`:

- On the Mac, a text that begins with `ß` or a ligature against one with its letters spelled out
  (18 rows): the letters are equal, and Excel decides a later difference another way there than
  inside a word (`ßa` sorts after `ssb`, while `maßen` sorts before `masses`).
- On the Mac, 9 rows of `ẛ`: `=` takes it as `ṡ`, and `SORT` places it apart, after `ș`; and the iota
  below, alone, which equals `ι` (one row).
- On the Mac, `¼`, `¾` and `″` beside `1`, `3` and `′` (5 rows): it takes them as `1⁄4`, `3⁄4` and `′′`.
- On the Mac, `άνθρωπος` sorts before `ΑΝΘΟΣ`, against the order of their letters (5 rows).
- An accent Unicode does not compose with its letter (`x` and an acute) sorts after the letter's
  other forms (3 rows on both platforms); on Windows a letter with two accents typed out of order
  equals the usual one (7 rows).

### Regional settings

`regional_settings=xlformat.RegionalSettings("de-DE")` computes as Excel does for a viewer in Germany
(captures `german_text`, `german_text_number`, `german_currency`, `german_cells`, `german_pivot`). These
differ from Excel, or are not captured:

- A date in numbers followed by a time with a fraction after a point (`5.3.2026 14:30:15.5`) is read
  by Excel, where the fraction alone is not (4 rows of `german_text`); `NUMBERVALUE("14:30:15.5")`,
  whose point goes as a group separator, is a time of 155 seconds in Excel (one row, and one of
  `text_forms`: `14:30:15,5`).
- In Excel for Windows, a sorted pivot field of German months holding `Mär`, whose own March there is
  `Mrz`, has it among the listed names, in an order of no rule known: here, as on the Mac with `Mrz`,
  that name sorts with the other texts, after the listed ones.
- On the Mac, a pivot table's label filter that compares by order (greater than, between) a text with a
  character beyond ASCII, such as `ñ`, is refused (`UnsupportedError`), as are most pairs of symbols:
  how Excel for Mac orders them there is not captured.
- `es-ES` and `es-MX` take the same rules by their fields (captures `spanish_text`, `mexican_text`,
  `spanish_pivot`, `mexican_pivot`), and the order of texts by their language, as `es-AR` does (capture
  `argentine_order`). `NUMBERVALUE` differs in
  two rows of each, times run together with what stands beside them (`14:30 5/3/2026`).
- A point after the half of the day and a date after it, `2 PM. 3/5/2026`, is in en-US a number of no rule known
  (95853.27), and here `#VALUE!` (8 rows of `hour_marks`); in German settings it is the date and the time, here too.
- In Spain (`es-ES`), a sorted pivot field takes Excel's own lists of names, which here are the ones of the
  settings and the English ones: Excel there orders English names of months and days as other texts,
  though in Mexico and Germany by the calendar, and Excel for Mac lists the short names Excel for Windows
  writes (`sep`, `lu`) where it shows `sept` and `lun` (captures `spanish_pivot`, `mexican_pivot`).
- Other regions take the same rules by their fields, uncaptured: settings with
  every field stated, such as `xlformat.RegionalSettings.from_system()` gives for this computer. The hours a
  pivot table groups by take the form of the time pattern's hour, captured for four patterns (`h:mm:ss AM/PM`,
  `hh:mm:ss AM/PM`, `hh:mm:ss`, `h:mm:ss`); a pattern with the half of the day first, or with letters beside
  the hour, is not captured, nor is the order of a sorted field of hours outside en-US. A
  month's short name written with a point, as in France (`5 févr. 2026`), is not read as a date.

### A row off the grid

A row off Excel's grid in a file (`r="99999999999"`): Excel opens the file and drops the cell
(capture `value_forms`), though it refuses rows 0 and 1048577; the reader refuses every row
off the grid with a `PackageError`.

### VDB's last period

`VDB` (`finance`) within 4 units in the last place but five rows: the last period of a
long schedule (7 to 48 units), and two edge cases Excel answers oddly (`#DIV/0!` for start
= end = life at a rate of 1 per period; cost - salvage when salvage exceeds cost).

### Database functions

Database functions (`misc`, `database_family`): a computed criterion (a formula under a name the database lacks) is
evaluated for each record in the criteria cell's place, a reference with a relative row moved to the record's row
(`ROW()` is the criteria cell's); a reference whose rows are absolute, or to another sheet, is read where it is. On
the database's sheet a moved reference reaches only the records: a range keeps its cells among them
(`COUNTA(A$1:A2)` is 1 for the first record), and a reference with none makes the record fail, beside the database,
in its header row or below it. A record matches where the result is TRUE, a number other than 0 or the text "TRUE"
in any case; an error does not match, and is not the call's result. A criterion calling a defined name, in a
criteria range on a sheet other than the database's, with a relative reference, or testing which error a reference
outside the records gives, is not computed, and the cell is reported and keeps the file's value (no captured row
does any). `DVAR`, `DVARP`, `DSTDEV` and `DSTDEVP` declare 4 units in the last place for Excel's sum of squares; two
rows are 6 and 10 units away. Blank records are counted up to the sheet's last row holding a value, where Excel's
used range also counts formatted rows.

### GETPIVOTDATA

`GETPIVOTDATA` (xlio's capture `pivot_read`, both platforms): read from the pivot table's cells, which a file holds as
Excel last refreshed them, never computed from the records; an edit of the table's source changes nothing until the
pivot is refreshed, as in Excel. A page field showing one item or named in the call, data fields down the rows or
beside other column fields, a source field two data fields summarize, hidden items, a field given below one not
given, and a blank cell are reported.

### Random numbers

Random numbers: two rows of `misc` draw them (`RANDBETWEEN(1.5,2.5)`, and two draws compared), and four of
`empty_args` (`RANDARRAY` with bounds that leave a range), so no result can be expected to repeat Excel's; those six
rows are listed whatever the draw. So are the drawn cells of `RANDARRAY`'s six dynamic-array cases (capture
`dyn_randarray`), which plain formulas check instead: they count the elements within the bounds, and the whole ones
with the integer flag.

### Declared tolerances: statistics

Within the tolerances [ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §8.1 declares: the variances and standard
deviations (five formulas tried), `CORREL`, `LINEST` and the normal distribution within 4
units in the last place on every captured row of `statistics` but 16: five `LINEST`
statistics within 5E-14 relative (26 to 41 units), the tolerance its fit over several
columns declares; `LINEST` near cancellation (an intercept of -0.02 from means of 7.05 and
3.5, 512 units away; R squared of values near 1E9, 25,087 units away), listed; and the normal
distribution's lower tail (z of -2.3 and below), 5 to 80 units away, where Excel is closer to
the true value than `math.erfc` and does not use Cody's algorithm either.

### Declared tolerances: regression over several x columns

Within declared tolerances (captures `linest_multi`, `linest_ill`
and `linest_shift`): `LINEST`, `LOGEST`, `TREND` and `GROWTH` within 5E-14 relative. The QR
steps are Excel's in their order (pivots, layout, centering), not in their last bits: the
coefficients within 65 units in the last place, the statistics within 203, and up to 312 beside
a zero or constant column or with as many rows as unknowns; the ill-conditioned fit within 226.
Listed: a column exactly the sum of two others, with the constant, where the remaining norms
tie and rounding in Excel's steps drops another column than the package's (6 rows; r2, F and
the sums of squares agree), and `TREND` of that fit at new x values (2 rows); F and `ssresid`
of a five-column fit, 5.5E-14 from Excel's (2 rows); `LOGEST` of a nearly exact fit, whose
residuals are rounding noise (7 rows; no centering variant and not the column of ones first
brings them closer); and one coefficient of an ill-conditioned fit (capture
`linest_ill`: 14 columns, a date serial beside the constant), 9.9E-14 from Excel's, the same
with the date moved to 1E6 or 1E8 and with the columns permuted (4 rows), where Excel's
coefficients are within 6.2E-14 of the exact least-squares solution and the package's within
3.7E-14 (solved in rational arithmetic by `tools/exact_regression.py`).

### LINEST and LOGEST with a constant x column

`LINEST` and `LOGEST` with an all-zero x column, or with a column holding one value beside the
constant: the column's coefficient and standard error are 0, as for a collinear column, but
the residual degrees of freedom do not grow, and `ssresid` is too small and `ssreg` too large by
the same amount, as Excel gives them (capture `linest_multi`: `ssresid` 2.28 where the residual
of the fit is 7.51, with the zero column and the constant). The package gives Excel's values.

### Declared tolerances: bonds

Within the tolerances [ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §8.1 declares: `PRICE` within 8 units in the last
place (7 at quarterly coupons; two summation orders tried), `DURATION` and `MDURATION`
within 4, on every captured row of `bonds` but those the entries on odd periods and on `YIELD` with
one coupon period left describe; `ODDFPRICE` within 5 (no
tried order of its discounted coupons fits every row) and `ODDFYIELD`, Excel's iteration on
it, within 1E-9 relative, on every row of `bonds_more`.

### AGGREGATE

`AGGREGATE` (capture `aggregate_family`): its sample variance and deviation (functions 7 and
10) are `(sum of squares - square of sum / n) / (n - 1)`, whose last bits differ from
`VAR.S`'s and `STDEV.S`'s (6.333333333333336 for 3, 5 and 8, where `VAR.S` gives
6.333333333333333); the package computes them that way. COUNT and COUNTA count past errors
the option keeps, COUNTA counting them.

### Odd periods and accrued interest

Odd periods and accrued interest as Excel computes them (capture `bonds_more`; every row of
`ACCRINT`, `ODDLPRICE` and `ODDLYIELD` matches bit for bit). `ODDFPRICE` discounts a long
first period's coupons over one quasi-coupon period more than lies between settlement and
the first coupon when the first coupon is the last day of its month; a first period exactly
as long as settlement's coupon period, and a first coupon off maturity's coupon dates, are
`#NUM!`. `ACCRINT` with `calc_method` FALSE accrues from the quasi-coupon date before the
first interest date, even when settlement precedes it (a negative interest), and still adds
the part of the period issue falls in. `ODDLPRICE` and `ODDLYIELD` step their quasi-coupon
periods from the last interest date without the end-of-month rule, and count basis 0 as the
securities industry's 30/360 (the end of February is 30 at both ends).

### YIELD with one coupon period left

`YIELD` (`bonds`): with one coupon period left Excel's closed form takes A as `COUPDAYBS`,
E as the actual period in bases 1 to 3 (360/frequency in 0 and 4) and the days to
redemption in the basis's own count; every such row matches. With more periods its
iteration on `PRICE` is within the relative tolerance (1E-9); one zero-coupon row is 1.3E-9
away. A bond maturing on February 29 gets a 366-day basis-1 `COUPDAYS` from
Excel (four rows), and `PRICE` at a 1000% yield is 64 units away (one row).

### Declared tolerances: payments and NPV

Within the tolerances [ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §8.1 declares: `PMT`, `IPMT` and `PPMT` work with `exp`,
`log1p` and `expm1`, whose last bits differ between Excel and the platform's math library,
and `NPV`'s summation of discounted flows could not be reproduced in the last bits by any
tried order, power or compensated sum; each is within 4 units in the last place of Excel on
every captured row of `finance`, except six `IPMT` rows at a fractional
period or late in a long term, 13 to 109 units away, listed in `tests/test_captures.py`.

### Declared tolerances: math_trig and math_integers

Within the tolerances [ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §8.1 declares: trigonometry, hyperbolics,
logarithms and `SERIESSUM` within 4 units in the last place, for Excel's own math library; `FACT` and `FACTDOUBLE`
within 8 and `COMBIN`, `COMBINA` and `PERMUT` within 4, for the order Excel multiplies in, which a few tried orders
did not reproduce. `MULTINOMIAL` is exact, where Excel's result carries noise from its logarithm of the gamma
function (279.99999999999966 for 280); 12 rows of `math_integers` listed in `tests/test_captures.py`, with one of
`statistics_family` and one of `empty_args`, 14 in all.

### IRR, RATE and YIELD

`IRR`, `RATE`, `YIELD`
([ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md) §8.1, §8.2):
a relative tolerance of 1E-9, declared per function, since Excel's Newton iterates rest on its
own NPV, whose last bits are not reproduced, and Excel guarantees its result only to its
documented stopping tolerance. Of the 402 rows of `iterative`, 371 match, exactly or within a
tolerance, and 31 are listed, all among its 352 rows of `IRR`, `XIRR` and `RATE` (the other 50
are `NPV` and `MIRR`), none of them `RATE`'s: from some guesses Excel's `IRR` reaches another
root, a rate where the package gives `#NUM!`, or the reverse; three `IRR` results at a rate of 0
differ by less than 1E-14, where a relative tolerance cannot apply; and one is `XIRR`'s (below). Capture
`iteration_steps` settles `IRR`'s limit of 29 steps (`IRR` of -1 and X is X - 1 up to 9E6 and
`#NUM!` from 1E7, where this method needs 29 and 30 steps); its 22 `RATE` rows match, `RATE`
being Newton's method on the equation's future-value form with its own limits (its docstring).
Capture `rate_method` (88 rows) settles `RATE`'s limit of 140 steps and the stop at a rate of
-100%; its bound on how much one step may multiply the equation's value (45,000) is a declared
fit: it gives every outcome of `RATE(4,0,-1000,1100)`, which Excel solves up to a growth of
36,869 and refuses from 57,488, but `RATE(12,0,-1000,2000)` from -0.19 is `#NUM!` in Excel at a
growth of 22,620, which no single bound explains, and is listed. Excel's actual safeguard is not
known. Two more rows are listed for their last digits, about 1.07E-9 relative from Excel's, just
past the tolerance; `RATE`'s other rows agree within it. Iteration methods compared with the
capture for `IRR`, each in at most five variants of its parameters: Newton on the rate, on 1 +
rate and on 1 / (1 + rate), analytic and numerical derivatives, stops on the step or on the NPV,
20 to 100 iterations, damping. Excel's iteration is on the Roadmap (ARCHITECTURE.md §13). Each
row is listed in `tests/test_captures.py`.

### XIRR

`XIRR` (captures `iterative`, `iteration`, `xirr_method`, `xirr_nan`, `xirr_sign_rules`, `empty_args`): no
tolerance. Excel brackets a root on points built from the guess and bisects it, and the package does the same: with
h the guess's size (1E-5 for a guess of 0), the points are -1 and -h (when -h > -1), 0, then h, 2h, 4h, ... to
h × 2^70, and a negative guess stops at 0, so a positive root is `#NUM!` from it, as a negative root is from a guess
of 1 or more. A zero counts as negative. At -1, where later flows of both signs make the sum -inf + inf, the point
takes the sign of the latest flows' sum, the limit there (capture `xirr_nan`: Excel finds these roots from every
guess); other points where the sum is not a number are skipped. Going up from -1, the first sign change that runs
toward the first flow's sign is bisected; one that runs the other way is passed over when it ends at or below 0,
and is `#NUM!` above 0, as no change is (capture `xirr_sign_rules`: of its 22 rows, written to separate these rules
before Excel computed them, 21 match bit for bit). Bisection returns the midpoint once the bracket is narrower than
1E-8 × (1 + |a| + |b|), so a result stops up to about 1E-8 short of the root. Dates are truncated to whole days. A
guess of -1 or below is `#NUM!`; an empty guess argument is the default 0.1 and a blank cell 0.
- The top of the scan is a declared choice: capture `xirr_method` finds roots up to 1.7E15 from the guess 0, 1.1E20
  from 0.1, 4.5E23 from 1000 and 7.6E30 from 1E10, and `#NUM!` from 2.7E16, 1.8E21, 7.3E24 and 1.2E32. A last
  point of h × 2^70 or h × 2^71 gives every one of its 182 rows, and no fixed top rate gives all four guesses;
  h × 2^70 is the one taken.
- Listed, 40 rows. Flows with roots 0 and 0.5: Excel bisects 0.5 where the change met at the scan point 0 gives
  `#NUM!` or another bracket (14 rows of `iteration`, 4 of `xirr_method`). For some negative roots the bracket Excel
  bisects is not known (17 rows): one of `iterative` (a root near -0.9993 from the guess 0.1), four of `xirr_method`
  (the root -0.9 from negative guesses; from -0.5 it matches), 11 of `xirr_nan` (from the guess 0.5, the root -0.9,
  and a root on the scan point -0.5, where a sign read rests on powers at a rounding midpoint and may differ by
  platform), each a rate within about 1E-8 of Excel's, and one of `xirr_sign_rules` (two negative roots between the
  scan points -1 and -0.1, where Excel gives -0.3 and the package `#NUM!`). For flows with roots 0.13 and 23, Excel
  returns the guess halved down to the width tolerance (0.02/2^22, 0.1/2^25), not a root, where the package gives
  `#NUM!` (two rows of `xirr_method`). Three rows match here but are listed for other platforms (one of `iteration`,
  two of `xirr_method`): a sign the bisection reads rests on a power within 0.05 units in the last place of a
  rounding midpoint, which another platform's `pow` may round the other way.
