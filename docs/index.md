# xlrecalc

xlrecalc recalculates Excel workbooks in pure Python. It evaluates a workbook's formulas with
the results Excel computes and writes them back into the file as the cached values Excel stores,
so that openpyxl's data-only mode, pandas and other readers see values where a workbook written
by a program has only formulas. The results are Excel for Windows' by default, and Excel for
Mac's with `platform="mac"`. They are tested against values captured from Excel: function
results (the suites of `capture/suites.py`) and error values (captures `error_text`,
`error_pairs`) on Excel for Mac 16.115 and on Excel for Windows 16.0.20527 (both Microsoft 365).
Of the captures of behavior, those of conditional formats (but `cf_rules`), the errors a written
file holds (`errors_trusted`, `errors_written`, `clock_marks`), Set precision as displayed,
`CELL`'s formatting kinds, the regular expressions' match limit and `dyn_cancel` cover both
platforms; the rest (dynamic arrays, `LAMBDA`, iteration, circular references, `cf_rules`) are
Excel for Mac's. Excel in other languages and locales is not yet supported.

```bash
pip install xlrecalc
```

Python 3.11 or later. The source is at <https://github.com/sheetmill/xlrecalc>. The design,
which the Quirks and Capturing pages cite by section (§), is described in
[ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md).

xlrecalc is part of the [sheetmill](https://github.com/sheetmill) project, with
[xlformat](https://github.com/sheetmill/xlformat), which applies Excel number formats,
[xlio](https://github.com/sheetmill/xlio), which reads and surgically writes xlsx files, and
[sheetpeek](https://github.com/sheetmill/sheetpeek), which shows workbooks as Excel does.

```{toctree}
:maxdepth: 2

usage
iteration
coverage
quirks
glossary
capturing
api
structure
changelog
```
