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

```bash
pip install xlrecalc
```

Python 3.11 or later. The source is at <https://github.com/sheetmill/xlrecalc>. The design,
which the Quirks and Capturing pages cite by section (§), is described in
[ARCHITECTURE.md](https://github.com/sheetmill/xlrecalc/blob/main/ARCHITECTURE.md).

xlrecalc is part of the [sheetmill](https://github.com/sheetmill) project, with
[xlformat](https://github.com/sheetmill/xlformat), which applies Excel number formats,
[xlio](https://github.com/sheetmill/xlio), which reads and surgically writes xlsx files,
[xlcraft](https://github.com/sheetmill/xlcraft), which edits workbooks as Excel edits them, and
[sheetmosaic](https://github.com/sheetmill/sheetmosaic), which shows workbooks as Excel does.

```{toctree}
:maxdepth: 2

usage
iteration
pivot
coverage
quirks
glossary
capturing
api
structure
changelog
```
