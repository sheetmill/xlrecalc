# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- `xlrecalc.pivot.compute(..., fields=, pages=, grand_totals_for_rows=True, grand_totals_for_columns=True, regional_settings=)`
  and `xlrecalc.pivot.Field(subtotals=True, subtotal_top=True, form="compact", sort="manual", grouping=None)`:
  subtotals at the bottom or off, grand totals off, outline and tabular form, fields sorted ascending or descending,
  page fields showing all items or one, hidden items (`Item.hidden`; a refresh hides a filtered field's new items),
  and data fields summarized by `average`, `max` and `min`. A `subtotal` line holds a parent's totals; a row
  parent's line without them is `item`; column lines leave the values field out. Checked against xlio's pivot
  captures, every case on both platforms (70 cases of `tests/captures/xlio_pivot_lines.json`, written by
  `tools/pivot_lines_fixture.py`).
- `compute`'s grand-total flags are named as Excel's UI and object model name them: `grand_totals_for_rows` is the Grand
  Total column at the right, which totals each row ("On for Rows Only", "Show grand totals for rows",
  `PivotTable.RowGrand`, the file's `colGrandTotals`), `grand_totals_for_columns` the Grand Total row at the bottom (the
  file's `rowGrandTotals`); the file format, and xlio after it, name them the other way round. Capture
  `pivot_grand_totals` (`capture/pivot_grand_totals_probe.py`: Excel for Windows' Grand Totals menu choices and
  PivotTable Options check boxes by real key presses, and `RowGrand` and `ColumnGrand`; Excel for Mac's `row grand` and
  `column grand`) shows each one's meaning (`tests/test_pivot_grand_totals.py`).
- `xlrecalc.pivot.Grouping(base, by, start=None, end=None, interval=None, discrete=(), items=())` (a field's
  `Field.grouping`) and `PivotResult.groups` (`GroupResult(items, start, end, discrete=())`): fields grouped by ranges
  of numbers or by periods of dates (seconds to years, days in steps): bounds (automatic: the smallest value, the
  largest or the cache's `maxDate`), the groups' texts (`<` and `>` with the short date of `regional_settings`, whose
  default follows the platform's en-US preset), which group each value falls in, and the item order of a build and a
  refresh (surviving texts keep their places; a months field keeps calendar order). Every field Excel grouped in the
  grouping captures, 95 on both platforms: its texts and its automatic bounds (`tests/captures/pivot_groups.json`,
  written by `tools/pivot_groups_fixture.py`). Capture `pivot_groups` (both platforms: nine grouped pivots refreshed
  over records on the groups' edges, each Amount a power of two) checks which group each value falls in, the lines'
  order and every sum; it also shows a date field's automatic end to be its whole-day dates' next day where one is later
  than its latest time (2025-02-14 beside 2025-02-14 09:30 ends at 2025-02-15). A source column a grouping reads has the
  source's values anew as its shared items (a column grouped by itself too; its items stay the group texts), and a base
  field's own items, given or on an axis, keep their places, lost ones dropped and new ones after them: `compute`
  returns them in `items` and `shared_items`. `Item.show_details` (`sd`) collapses an outer item to one `subtotal` line
  of its group's totals; a refresh keeps it, new items come expanded, and a months field's positions keep their states.
  xlio's captures `pivot_group` (both platforms) and `pivot_autogroup` (Excel for Windows' automatic date grouping, some
  groups collapsed) are in `tests/captures/xlio_pivot_lines.json` (81 cases).
- Fields grouped by hand in `xlrecalc.pivot.compute` (`Grouping(base, "discrete", discrete=..., items=...)`, the
  file's `discretePr` and `groupItems`): each record in its base value's group, a value new to the base appended as a
  group of its own (`GroupResult.discrete` maps the base's new shared items), no group dropped, the base an ordinary
  field, the group field's items kept in place or sorted by the groups' values; a build with such a field raises
  `UnsupportedError`. Groups hold logicals, errors and dates as typed values; a base of dates alone drops a vanished
  date with its own group, and a refresh dropping a grouped date (where Excel removes the grouping) or a group by hand
  over a field grouped by ranges (which Excel's Group regroups instead) raises `UnsupportedError`. Capture
  `pivot_discrete` (`capture/pivot_discrete_probe.py`, both platforms, identical: seven pivot tables built by Excel
  for Windows over texts, numbers, dates alone and every kind of value, items grouped by hand through each platform's
  own command, refreshed over new records; seventeen grouped copies changed in file form and refreshed) checks every
  item, shared item, group, line and sum of its 30 cases (`tests/test_pivot_discrete.py`).
- `xlrecalc.pivot.Item.caption` (default `None`): the name a renamed item is shown by (the file's `n`), kept by a
  refresh; a sorted field orders a captioned item by its caption, as a text, a group or not (capture `pivot_discrete`,
  both platforms).
- Calculated fields in `xlrecalc.pivot.compute` (`calculated_fields=`, each calculated field's formula by its name, with
  or without `=`, as xlio's `CacheField.formula` gives it): each value cell, totals included, is the formula evaluated
  once over the Sums of the cell's own records (numbers only, the first error in record order), a cell without records
  over zeros; Count, Average and Max over one give that value; a subtotal by function leaves the cell empty; values
  shown as another follow. The engine evaluates the formula, field names bound to the sums (any case, quoted or with
  a space unquoted, another calculated field's over the same sums; a cycle raises `UnsupportedError`). Capture
  `pivot_calc` (`capture/pivot_calc_probe.py`, both platforms, identical: 24 cases on five pivot tables built by Excel
  for Windows, calculated fields written in file form and refreshed) checks every line and value
  (`tests/test_pivot_calc.py`).
- `xlrecalc.pivot.Filter(kind, value1=None, value2=None)` and `Field.filters` (default `()`): a field's filters;
  `"date_between"` keeps the records whose date falls on a day from `value1`'s to `value2`'s, both included, whatever
  the time, on an axis or not (a timeline's filter); a date filter on a field holding anything but dates raises
  `UnsupportedError`. The other kinds: field filters, below.
- `compute`'s hidden items filter records whatever their field's place: `items` may name a field on no axis (a
  slicer's or a timeline's, with no items yet for a new one), whose items come back sorted, missing ones in their
  place. Capture `pivot_slicer` (`capture/pivot_slicer_probe.py`, both platforms, identical: 21 cases on four pivot
  tables built by Excel for Windows with slicers added by Excel, selections, a timeline and records changed in file
  form) checks every line, value and field item (`tests/test_pivot_slicer.py`).
- Field filters in `xlrecalc.pivot.compute`: `Filter(kind, value1=None, value2=None, data_field=None)` takes every
  label, value, Top 10 and date filter of Excel's menus (`label_equals` ... `label_not_between`, `value_equals` ...
  `value_not_between`, `value_top_items`, `value_bottom_items`, `value_top_percent`, `value_bottom_percent`,
  `value_top_sum`, `value_bottom_sum`, `date_equals` ... `date_december`), `data_field` naming a value filter's data
  field by its position in `values`; `compute(now=)` is the refresh's moment, for the relative date filters and for
  `TODAY` and `NOW` in calculated fields and items (`None`: the system's local time, read once);
  `xlrecalc.pivot.FILE_FILTER_KINDS` maps the file's filter types to the kinds. Label and date filters apply first, then
  value filters in the order of `fields` and, on each field, of `Field.filters` (the file's order; `evalOrder` is
  ignored, as Excel ignores it); the records of the items a filter leaves out leave every line and total, and the items
  are not hidden. Excel's dropped filters (a label filter on dates, a date filter without dates, a data field past the
  data fields) and filters on a field on no axis are ignored, as Excel ignores them, but a timeline's `date_between` and
  the date filters on the base of a field grouped by months alone. Shapes no capture settles raise `UnsupportedError`
  (`pivot`'s module docstring, "Field filters"). Capture `pivot_filter` (`capture/pivot_filter_probe.py`, both
  platforms: 124 cases over ten pivot tables built by Excel for Windows, filters written in file form and applied by a
  refresh) checks every line, value and field item (`tests/test_pivot_filter.py`).
- In `xlrecalc.pivot.compute`, a field grouped by periods or ranges over a column with blanks keeps its grouping, the
  blanks in the first group (`(blank)`), as Excel keeps it while the column's values are of the class the cache holds;
  any blank removed it. Capture `pivot_group_kinds` (`capture/pivot_group_kinds_probe.py`, both platforms, 46 cases;
  `tests/test_pivot_group_kinds.py`).
- In `xlrecalc.pivot.compute`, whether a refresh drops an item gone as one of a field of dates alone goes by what the
  field held, not by the new values: a text in place of a date drops the date, and the grouping by hand it was in, and
  texts gone from among dates stay as missing items.
- `Quirks.pivot_wrong_subtotals`, on by default, and `xlrecalc.pivot.compute(..., quirks=)`: a pivot table's
  subtotals by function under the values field show Excel's wrong figures, 0 or `#DIV/0!`, in the totals across the
  other axis (`QUIRKS.md`), where `compute` gave the right ones; off, the right ones. `compute` takes the other quirks
  too. Without a data field that needs more than counts, count and count numbers totals over errors count them.
  Capture `pivot_values_first` (`capture/pivot_values_first_probe.py`, both platforms, 58 cases;
  `tests/test_pivot_values_first.py`).
- A calculated item that names itself, or two that name each other, is `#REF!` in `xlrecalc.pivot.compute`, as in Excel
  (it raised `UnsupportedError`). Capture `pivot_keys`, 8 cases more on both platforms.
- `xlrecalc.pivot.Field.number_format`: the pivot field's number format code (`None`: General), in whose text a label
  filter tests numbers and dates. A caller reading a file passes the one `pivotField@numFmtId` names (not the cache
  field's, nor the source cells'); left out on a formatted field, the filter keeps the wrong rows. Label filters over
  dates beside other values or a calculated item, which raised `UnsupportedError`, now compute, in General by the
  short date; so do a not between over every kind of value and bounds of two kinds. One whose text names months or days
  in a language other than English raises it. Label filters also read their criterion as Excel does, where they took
  `30%`, `1,000`, `$5`, `1/1/2025`, `TRUE` and `#N/A` for texts: equals and does not equal compare values with those (a
  half shown as `50%` equals `0.5`, 0.1234 shown as `0.12` does not equal `0.12`), the ordered kinds compare items of
  the criterion's type, and a text criterion compares a number by the text shown; a renamed item is its new name in
  all of them. An equals filter the file holds as a list of one text (`<filters><filter val>`) matches the text shown
  whole: `xlrecalc.pivot.Filter.match_shown_text`. Capture `pivot_number_format` (`capture/pivot_number_format_probe.py`,
  both platforms, 293 cases; `tests/test_pivot_number_format.py`).
- In `xlrecalc.pivot.compute`, a page field showing an item the refresh drops (a field of dates alone loses the dates no
  record has) shows all, and values shown relative to one are shown as they are, as in Excel; one dropped before it
  leaves both on their own item (`compute` took the position in the items left, the wrong one for dates, and raised
  `UnsupportedError` for numbers); a sort at an item (`Field.sort_at`) keeps its position. Count subtotals beside a max
  one over errors, without a sum. Capture `pivot_gone` (`capture/pivot_gone_probe.py`, both platforms, 22 cases;
  `tests/test_pivot_gone.py`).
- `xlrecalc.pivot.PivotResult.ungrouped`: the fields whose grouping a refresh removes, as Excel does where a field grouped
  by periods or ranges holds a blank, a text, a logical, an error or numbers beside dates, or a date grouped by hand has left the source;
  `compute` gives the table without the groups (it raised `UnsupportedError`). Captures `pivot_group_breaks`
  (`capture/pivot_group_breaks_probe.py`, both platforms, 22 cases) and `pivot_discrete`
  (`tests/test_pivot_group_breaks.py`, `tests/test_pivot_discrete.py`).
- In `xlrecalc.pivot.compute`, fields grouped by periods or ranges sorted either way, by their groups' texts; value and
  Top 10 filters over a calculated field, or over values shown as another (tested before they are shown); date filters
  on dates with blanks, and ignored, as Excel's refresh drops them, on fields of mixed kinds; label filters over
  logicals and errors, and over dates. Capture `pivot_rest`
  (`capture/pivot_rest_probe.py`, both platforms, 56 cases) checks them (`tests/test_pivot_rest.py`).
- Filters on grouped fields in `xlrecalc.pivot.compute`, the Years, Quarters and Months fields Excel adds by itself among
  them: a value or Top 10 filter on any field of groups, and date filters on the dates they group, on an axis or not,
  record by record (they raised `UnsupportedError` but for months alone). A label filter on a field of periods, and a
  date filter on the field of groups itself, which Excel makes neither of, are ignored, as Excel ignores them. Capture
  `pivot_group_filters` (`capture/pivot_group_filters_probe.py`, both platforms: 70 filters tried by Excel for Windows on
  six grouped tables, and 64 cases refreshed) checks every line and value (`tests/test_pivot_group_filters.py`).
- Value and Top 10 filters on a column field in `xlrecalc.pivot.compute`, and label, value and date filters beside
  calculated items. A value filter takes lines off its own axis alone: a line of the other axis it leaves empty stays,
  and an item there has a total of 0 for the value filters after it. A calculated item is filtered as any item, by its
  name or its total, and an item filtered out can still be named by a formula. A value filter after the values field on
  its axis raises `UnsupportedError` (Excel filters that data field's lines alone), as does a filter on a page field,
  which Excel gives no way to make. A date filter on a calculated item's own field is ignored, as Excel's refresh drops
  it (the item is a text), and a label filter there raises `UnsupportedError`. Capture `pivot_filter_axes`
  (`capture/pivot_filter_axes_probe.py`) and capture `pivot_citem_dates` (`capture/pivot_citem_dates_probe.py`: date
  filters on a calculated item's own field and on another), each on both platforms, check every line and value
  (`tests/test_pivot_filter_axes.py`, `tests/test_pivot_citem_dates.py`).
- `xlrecalc.pivot.compute(order="build", calculated_items=...)`: a new pivot table with calculated items, as Excel gives it
  when each is added in turn to the table just built: after all its field's items, in the order given, or placed by its
  name in a sorted field. Capture `pivot_citem_build` (`capture/pivot_citem_build_probe.py`, both platforms: 18 tables,
  the items added through Excel for Windows' dialog and through Excel for Mac's object model, then refreshed) checks
  every line, value, item and formula, and that a refresh changes nothing (`tests/test_pivot_citem_build.py`).
- `xlrecalc.pivot.Filter.whole_day`: Excel's "Whole Days" for the date filters that compare with given dates (the object
  model's `WholeDayFilter`, the file's `x15:pivotFilter useWholeDay`). Without it the dates are compared with their
  times: equals 2026-12-09 keeps midnight alone, and a between ends at its last day's midnight. With it a record's time
  is dropped, never the given date's (`value1` and `value2` keep theirs), and before and on or after compare the
  moments either way; the relative filters test whole days with or without it. Capture `pivot_whole_day`
  (`capture/pivot_whole_day_probe.py`, both platforms, 135 cases refreshed twice: the eight comparisons over midnights
  and times, the relative filters, a field grouped by months; 52 of them filters Excel for Windows made through its
  menus and its object model, which mark whole days only where they are chosen) checks every value and `kept_records`
  (`tests/test_pivot_whole_day.py`).
- `xlrecalc.pivot.PivotResult.kept_records`: for each field with label or date filters, one flag per source record, in the
  source's order, saying whether those filters keep it, whatever the other fields' choices; a date filter decides record
  by record, on a grouped field too. Value and Top 10 filters do not count, and a field with only those, or only filters
  Excel drops or ignores, has no entry. In capture `pivot_filter`, on both platforms, the flagged records without the
  hidden items' add up to every leaf cell Excel shows, and to its totals where no value filter takes items out
  (`tests/test_pivot_filter.py`).
- `xlrecalc.pivot.Field(show_items_with_no_data=False)`, Excel's "Show items with no data" (the file's `showAll`): under
  each item of the fields outside it, every item of the field not hidden has a line, empty where no record has it,
  missing items and empty groups included, but those a label filter leaves out and, with a value filter, those it does
  not keep there; totals unchanged. Capture `pivot_show_all` (`capture/pivot_show_all_probe.py`, both platforms: 22
  cases on nine pivot tables built by Excel for Windows, inner and outer fields on rows and columns, subtotals at the
  top, the bottom or off, hidden items, label and Top 10 filters, a vanished item, months and ranges) and two cases of
  `pivot_citem` beside calculated items check it (`tests/test_pivot_show_all.py`).
- `xlrecalc.pivot.PivotResult.calculated_items`: the calculated items given to `compute`, each formula as Excel stores
  it (`East + 'West'` as `Region[East]+Region[West]`, `'New York'*2` as `Region['New York']*2`), names quoted where
  Excel quotes them and spaces kept where it keeps them. A bare name may be any field's item, if one field's alone; a
  formula Excel does not open raises `UnsupportedError`. Capture `pivot_keys` (`capture/pivot_keys_probe.py`, both
  platforms, identical: 149 cases on 18 pivot tables built by Excel for Windows: spellings of formulas, positions, items
  gone from fields of each kind, names of months and days) checks them (`tests/test_pivot_keys.py`).
- `xlrecalc.pivot.compute(sort_using_custom_lists=True)`: Excel's "Use Custom Lists when sorting"
  (`PivotTable.SortUsingCustomLists`, the file's `customListSort`). A build and a sorted field order names of months and
  days by the calendar, before other texts; names of two lists together raise `UnsupportedError` (capture `pivot_keys`).
- Calculated items in `xlrecalc.pivot.compute` (`calculated_items=`, a list of `CalculatedItem(field, name, formula)` in
  the file's order, which decides where two meet): a cell at a calculated item is its formula over the cells at the
  items it names (`Field[Item]`, a bare or quoted name, an absolute or relative position), the later item's where two
  meet; every total combines the visible leaf cells, calculated ones included; hidden items stay referable, an item no
  record has counts as 0, errors carry through. Min, product and count_numbers data fields; a calculated field beside
  them (its formula last, over each field's Sum, a calculated item's Sum its formula over the other items' Sums); a
  field grouped by hand over a field with calculated items; a position off the list giving `#REF!`. Excel's refusals
  beside calculated items (average, stdev, var, two data fields over one source field, the field on the page axis,
  subtotals by function) and what no capture settles (grouping by ranges or periods) raise `UnsupportedError`; values
  shown as another, sorts by values, the values field on the rows and collapsed items are computed beside them. Capture
  `pivot_citem` (`capture/pivot_citem_probe.py`, both platforms, identical: 62 cases on `pivot_calc`'s templates: 56
  written in Excel's own form, 6 made by Excel for Windows through its dialogs, items added in either order, the Solve
  Order dialog's Move Up, two items grouped before or after an item is added; six refused by Excel) checks every line,
  value and field item (`tests/test_pivot_citem.py`); it also shows Excel dropping the items of a field on no axis that
  no slicer, timeline or grouping uses.
- `xlrecalc.pivot.DataField(field, function="sum", show_as="no_calculation", base_field=None, base_item=None)`, taken
  by `compute`'s `values` beside `(field, function)`: values shown as Excel's Show Values As menu names them
  (`percent_of_grand_total`, `percent_of_column_total`, `percent_of_row_total`, `percent_of`,
  `percent_of_parent_row_total`, `percent_of_parent_column_total`, `percent_of_parent_total`, `difference_from`,
  `percent_difference_from`, `running_total_in`, `percent_running_total_in`, `rank_smallest_to_largest`,
  `rank_largest_to_smallest`, `index`), the base item a position or `"previous"` or `"next"`.
  `Field.subtotals` takes subtotals by function besides `True` and `False` (`"sum"`, `"count"`, `"average"`,
  `"max"`, `"min"`, `"product"`, `"count_numbers"`, `"stdev"`, `"stdevp"`, `"var"`, `"varp"`), each line's in
  `Line.function`, the innermost field's lines after every group with outer members `xlrecalc.pivot.ALL_ITEMS`.
  `Field.sort_by` and `Field.sort_at` sort a field's items in each group by a data field's values, over all of the
  other axis or at its chosen items, in Excel's order for ties, empty values and errors (by the values before they
  are shown; Excel drops the sort where the data field is shown relative to a previous or next item). `DataField`
  and `values` take every function of Excel's Value Field Settings: `"product"`, `"count_numbers"`, `"stdev"`,
  `"stdevp"`, `"var"` and `"varp"` besides the five. `compute(..., values_axis="columns", values_position=None)`
  says where Σ Values is with two data fields or more: it decides whether the innermost field has its subtotals by
  function and whether a row field's subtotals go below its group. `xlrecalc.pivot.FILE_SHOW_AS`,
  `FILE_SUBTOTALS` and `FILE_DATA_FUNCTIONS` map the file's names to these. Capture `pivot_options`: eighteen pivot
  tables built by Excel for Windows (over records with ties, text, logicals, blanks and errors, fields of dates,
  numbers, logicals and mixed kinds, and two column fields), 165 cases each changing one table's definition or its
  source, refreshed by Excel for Windows 16.0.20527 and Excel for Mac 16.115, the same 24,938 rows on both; `compute`
  gives every item, line and value of 153 bit for bit, and refuses the other 12: a value shown relative to a column
  field with subtotals beside two data fields (Excel's subtotal columns then mix the data fields), and percent of the
  parent row or column total on the innermost field's subtotals by function (Excel divides by the next item's
  total). Where a row's and a column's subtotals by function cross, the cell holds the function's value when the two
  are the same and is empty otherwise; a `count` subtotal by function over an error beside a sum is the error;
  percent of the parent total is empty on a subtotal by function. The capture also shows that
  where a data field counting (`count`, `count_numbers`) stands beside one that does not, a parent row's grand total
  leaves out its leaf rows holding no number and no error, which `compute` now does. A page field's chosen item that no record has
  after a refresh gives way to the next item with records, wrapping, as xlio's capture `pivot_page_formats` shows.
- `xlrecalc.pivot.compute(..., order="build", platform=None)`: a new pivot's items in the order Excel builds them,
  each axis field sorted as an ascending sort does: numbers, text in `sort_key`'s order for the platform (case
  ignored), FALSE, TRUE, errors by `ERROR.TYPE`, dates, the blank last; the shared items in first-seen order. Checked
  against Excel for Windows' builds of two fields and Excel for Mac's ascending sort of one. `order="refresh"`, the
  default, is the refresh as before.
  Capture `pivot_blank` (built on Windows, refreshed on both platforms) shows empty text (`=""`, an empty inline
  string) as a text item of its own, apart from the blank, first among the text in a build, kept as any item by a
  refresh: as `compute` takes it.
- `structure.Edit.copy_range(..., tables=)` and `Edit.copy_sheet(..., tables=)`: each table copied whole, mapped to
  the name the caller gives its copy; formulas copied that name it name the copy, as Excel writes a copied table's
  calculated column and totals (xlio's capture `copies`, both platforms). `structure.refusal(..., handled=())`: the
  `copy.` codes whose parts the caller makes itself (`copy.table`, `copy.threaded_comments`, `copy.drawing`, ...),
  which then refuse nothing while every other check still applies.
- `structure.Edit.sort(sheet, box, order, *, by_columns=False)`: Data > Sort's rearrangement of a range's rows (or
  columns), `order[i]` the line landing at `i`, for a caller that works the order out with `sort_key`. Each cell goes
  with its line, its formula re-anchored as a copy; formulas outside the range, references into it and defined names
  do not change; a shared formula the range touches is written plainly (capture `sort_order`, both platforms).
  Notes, their boxes and threaded comments on cells of the range go with their lines (`edit_notes`,
  `edit_note_shapes`, `edit_threaded_comments`), and so does a hyperlink over cells of one line of it (`edit_sheet`);
  a link over lines the sort parts, or reaching outside the range, stays, as do conditional formats and validations
  (xlcraft's captures `sort_moves` and `sort_more`, both platforms). `refusal` refuses a merge meeting the range
  (`sort.merged`) and an array formula in it (`sort.array`); the other part editors leave their parts as they are.
- `sort_key(..., case_sensitive=False, custom_list=None)`: Data > Sort's "case sensitive" (lowercase first, letter by
  letter from the left) and a custom list's order (its items first, without case, the rest after), as Excel for Mac
  and Excel for Windows sort (capture `sort_order`). Its docstring says what a caller does for Data > Sort beyond
  `SORT`'s order: every error ties, and a descending sort keeps ties in their first order and blanks last.
- `xlrecalc.criterion(criteria, *, platform=None, date1904=False, now=None)`: the test `COUNTIF` applies to each
  cell for a criterion (an operator and value, a wildcard pattern, or a plain value), made once and applied to
  public cell values, as the engine's `COUNTIF` gives it on both platforms.
- `EUROCONVERT`, as Excel for Windows computes it with its Euro Currency Tools add-in (capture
  `windows/euroconvert_typed`, every row): a file holds the add-in's calls as `[1]!EUROCONVERT(...)`, which is
  computed on either platform; a call `[n]!NAME` of a custom function is supplied by `Functions.custom` too.
- `xlrecalc.pivot.compute`: what Excel's refresh of a pivot table computes in the core subset (row and column
  fields, sum and count, compact layout), as items, lines and values for xlio to write: items identified by type and
  by each letter's simple upper case, kept in place and appended in first-seen order, sums in record order with
  cancellation snapping and totals over the values below them (capture `pivot_values`, Windows), the first error in
  record order, and Count's totals as Excel gives them beside a Sum field.
- `GROUPBY` and `PIVOTBY`, as Excel for Mac and Excel for Windows compute them (captures `dyn_groupby`, 57
  cases, and `dyn_pivotby`, 26 cases, the same cells on both platforms): headers, total depths, sorts by key and by
  value, filters, several fields, `PERCENTOF` relative to each of `PIVOTBY`'s totals, and several functions through
  `HSTACK`. The combinations no capture shows are reported, not computed (`QUIRKS.md`).
- `INFO`, as Excel for Mac and Excel for Windows answer it (capture `info_types`): the platform's `system`, `release`
  and `osversion`, the workbook's `recalc`, `origin` and `numfile`, `#N/A` for the memory types. The machine's
  `directory` is reported; an override of `INFO` supplies it.
- Overrides of Excel's functions and custom functions: `xlrecalc.Functions`, with `override(name, fn,
  volatile=None)` and `custom(name, fn, volatile=False)`, taken by `load`, `Loader`, `recalculate`, `evaluate`,
  `Formula.parse` and `ConditionalFormula`'s constructors as `functions=`, and copied there. An override receives the
  arguments the built-in's own code receives, in public form (`xlrecalc.OMITTED` for one not given, a `Reference`,
  whose new `values()` reads it, where the function takes a reference), and may return `xlrecalc.BUILTIN` to fall
  back or raise `UnsupportedError` to decline. A custom function serves a name Excel does not have, bare, `_xll.` or
  `_xludf.`; Excel's names are refused, so one never shadows a built-in. A formula calling an overridden function is
  evaluated on load, except with `recalc_on_load="off"`.
- A regular-expression engine of the caller's (`Functions(regex=)`, a `RegexEngine` compiling to a
  `CompiledPattern` of `Match`es, as `re` does) for `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE` and the lookups'
  match mode 3, which keep Excel's argument rules and search through it.
- The coverage page gives each function's fidelity class (exact, last bits, relative tolerance, non-deterministic,
  partial, needs an override, not implemented) and counts them.
- `Report.notes` (what the overrides changed) and `Report.reasons` (each unsupported label's class: needs an
  override, not implemented, custom function, declined by an override, limit, partial).
- A function given by its name where a function value belongs (`BYROW(A1:B9,SUM)`, `GROUPBY(...,SUM)`), written
  `_xleta.SUM` in a file: computed, and written so by `set_formula` and `file_formula`, which keep a name anywhere
  else (a defined name such as `Rate`) as a name. `Workbook.formula` shows it without the prefix.

### Changed
- `xlrecalc.pivot.PivotResult.unverified` no longer holds a Count total over records holding an error beside a sum
  against a column field's items, the grand total column or a column parent's subtotal: capture `pivot_options` checks it in 16 cases (base
  `fe`: row parents, leaf rows and the grand total) and against a column parent's subtotal (base `e4`), each
  matching Excel on both platforms. It holds a `count` subtotal by function over an error without a sum data field,
  which no capture checks, and nothing else.
- A structured reference without its table's name outside every table, or naming a table the workbook lacks, is
  `#REF!`, as Excel for Mac and Excel for Windows take it on opening (capture `unqualified`). Before, the cell kept
  its cached value and was reported.
- A union of ranges given to a function is computed as capture `union_args` shows Excel reading it on both platforms
  (each registered function given `($AA$1:$AA$2,$AA$4)` at each argument taking a range or an array, 279 rows): 272
  rows match, and a function's rule may depend on the argument the union is given at. Most are `#VALUE!` (the
  database, paired-array, date-list, matrix and dynamic-array functions); the regressions are `#REF!`; `AND`, `OR`,
  `XOR` and `NPV` read each area, `PERCENTRANK`, `TRIMMEAN`, `ZTEST`, `IRR` and `MIRR` every cell as one array; a pad
  or fallback a result does not use leaves it as it is. Before, those cells kept their cached values and were
  reported. Capture `union_spills` (both platforms, 123 rows) reads the rest whole: `HSTACK` and `VSTACK` take each
  area as an argument, `TOCOL`, `TOROW` and `FREQUENCY` read the cells as one array, and `CELL` reads the first
  area's first cell, its `"address"` giving that cell's address then each other area's (`$AA$1,$AA$4`); `ABS` of a union is `#VALUE!` (two rows, both platforms), as `evaluate` already gave it.
- A function given an array of references (`N(OFFSET(Z1,{0;1;2;3},0))`, `SUM(INDEX(Z1:Z4,ROW(Z1:Z2)))`,
  `COUNTIF(INDIRECT({"Z1";"Z2"}),">0")`) is computed as capture `array_refs` shows Excel computing it, now with its
  Windows twin (the same 8,602 cells): `N`, `ROW`, `SUBTOTAL` and `COUNTIF` apply to each reference, `SUMPRODUCT`
  reads their values, and `SUM` applies to each in a legacy formula and reads their values in a dynamic-array
  formula; in a legacy formula that is not an array formula, `INDEX` given an array of row numbers gives the first
  one's reference. Every cell of the capture matches on both platforms (16 formulas were listed before). Another
  function given one, or an operator, is still reported, and `evaluate` now reports it too, where it returned a
  value no capture checked.
- The database functions compute a computed criterion that reads outside the database and criteria ranges or gives
  something other than a logical, as capture `database_family` shows on both platforms (52 more criteria): it is
  evaluated in the criteria cell's place (`ROW()` is that cell's), references with absolute rows are read where they
  are, and on the database's sheet a reference with a relative row reaches only the records, a range keeping its
  cells among them and a reference with none failing the record; a reference to another sheet is read where it is
  written, unmoved. TRUE, a number other than 0 and the text "TRUE" in any case match; an error matches nothing and is not the
  call's result. Before, such a criterion was reported. A criterion calling a defined name is still reported.
- `FORMULATEXT` of a legacy formula computes the `@` forms capture `formulatext_names` shows on both platforms, which
  were reported: a defined name shows `@` as what it names would (`=@Many`, `=One`); a table's column taken as a value
  is shown as one row's cell (`=T[@A]`), the table's other parts by their shape; `IF` and `IFNA` show it before the
  call when a branch is a range; a parenthesized range inside the parentheses (`=(@A1:A3)`); a union never; `CELL`,
  `TRIMRANGE` and `REGEXEXTRACT` always; a `LAMBDA` called in place before the call and before each use of a
  parameter taken as a value. Structured references are shown as the formula bar shows them.
- `CELL("width")` under any Normal font xlformat measures, through xlformat's column model for the platform, rounded
  half up, and with a `defaultColWidth` or a `baseColWidth` other than 8 (capture `cell_width`: eight fonts, 1,152
  rows on each platform, 42 widths differing between them); the second element is TRUE for a column at a
  `defaultColWidth` too. Before, only Calibri 11 was computed.
- The coverage page says why `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY` and
  `FORECAST.ETS.STAT` are not implemented: how Excel chooses the smoothing parameters, and detects a season, is not
  known. `Functions.override` can supply them.
- `EUROCONVERT` written in a file without the add-in's workbook (`EUROCONVERT(...)`, `_xlfn.EUROCONVERT(...)`) is
  `#NAME?` under `platform="windows"` as under `"mac"`, as Excel for Windows gives it: the add-in's calls are held as
  `[1]!EUROCONVERT(...)`. Before, the cell kept its cached value and was reported.
- `ENCODEURL` counts as implemented on the coverage page: under `platform="mac"` it is `#NAME?` because Excel for Mac
  gives `#NAME?`, which is no missing case.
- The documentation names the renderer [sheetmosaic](https://pypi.org/project/sheetmosaic/), the
  name sheetpeek now goes by.

### Fixed
- `xlrecalc.pivot.compute` kept every item gone from the source as missing; Excel drops a text, logical, error or blank
  gone from a field that held numbers and no dates. A position in a calculated item's formula (`Region[1]`) counted
  hidden and missing items, which Excel skips (capture `pivot_keys`, both platforms).
- `xlrecalc.pivot.compute` ignored a descending sort on a field grouped by ranges or by months; Excel orders ranges by
  their texts in the platform's order of text and reverses the months (capture `pivot_show_all`, both platforms). An
  ascending sort of such a field, other periods sorted and a sorted field showing its `<` or `>` group raise
  `UnsupportedError`.
- A workbook in which one formula holding a structured reference without its table's name sits in two tables (a
  totals row's `SUBTOTAL(109,[Qty])` as XlsxWriter writes it, in two tables of a sheet) loads: each reads the table
  holding it. Before, the second raised `FormulaSyntaxError`.
- `xlrecalc.pivot.compute`: a refresh drops an item no record has any more from a field holding dates alone, from
  its items and its shared items, as Excel does; it had kept it as a missing item, as Excel does for text, numbers,
  logicals and a date among other kinds (capture `pivot_options`, both platforms).

## [0.16.0] - 2026-12-07

### Added
- **Structured references are computed**: a formula reading a table (`Sales[Amount]`,
  `Sales[[#Headers],[Amount]]`, `#All`, `#Data`, `#Totals`, joined rows, column ranges
  `Sales[[A]:[B]]`, escaped column names, `Sales[[#This Row],[Amount]]` and
  `INDIRECT("Sales[Amount]")`) resolves to the box it names when it compiles, and is evaluated,
  recalculated and intersected as an A1 reference (ARCHITECTURE.md §5.5); a table the workbook
  lacks keeps the formula's value, reported. Before, every structured reference was reported and
  kept its value. `Workbook.set_formula` stores a typed structured reference as Excel does (its
  table named, the table's spelling, a bare table name as `Table[]`) and `Workbook.formula` shows
  it as the formula bar does (`[@Amount]`); capture `structured_refs`, both platforms. An
  unqualified reference stored by another writer (`SUBTOTAL(109,[Amount])`) reads the table
  holding the cell; a typed formula whose structured references each name one cell
  (`[@Amount]*2`) is written without the dynamic-array mark, as Excel writes it.
- **`xlrecalc.structure`**: structural edits as Excel makes them, on a workbook's parts, bytes in
  and bytes out, for a program that writes the parts itself. An `Edit` is made by
  `Edit.insert_rows(sheet, at, count=1, span=None)`, `delete_rows`, `insert_columns`,
  `delete_columns` (`span` for cells shifted across part of the sheet), `Edit.rename_sheet(sheet,
  new)` and `Edit.delete_sheet(sheet, order)`; `refusal` says why Excel makes no such edit on a
  sheet, as a `Refusal` with a `code` (`rows.legacy_array`, `cells.off_grid`...) and a message,
  `effective_edit` gives the edit as made on a sheet with tables and the cells it sets, and
  `edit_sheet`, `edit_workbook`, `edit_table` and `move` give each part's or formula's new text;
  `edit_notes`, `edit_note_shapes` and `edit_threaded_comments` move the edited sheet's notes, their
  boxes and its threaded comments; `edit_drawing` (with `sheet_sizes`, which gives a `Sizes`
  measured as `xlformat.SheetGrid` walks a sheet to place a drawing, rows cut to whole device units
  and hidden lines taking no space, for the platform viewing the file; xlformat's captures of
  pictures Excel inserts, [CAPTURING items 112 and 113](https://github.com/sheetmill/xlformat/blob/d9de6cb3d7447fbdbfd036ee9080848f6c1b68e4/CAPTURING.md)), `edit_chart`,
  `edit_pivot_table` and `edit_pivot_cache` move drawings' anchors, charts' series, pivot tables'
  places and pivot caches' sources.
- **`structure.Edit.copy_range(sheet, box, to, *, to_sheet=None, repeat=(1, 1))`** and
  **`Edit.move_range(sheet, box, to, *, to_sheet=None)`**: a range copied as Excel pastes it
  (relative parts of formulas shifted, past the grid `#REF!`, no other reference moved) and moved as
  Excel cuts it (every reference to the moved cells follows them, on every sheet and in names; a
  range whose whole edge band moves follows with that edge, or gives the band up when the cells go
  to another sheet; references to cells written over become `#REF!`). `edit_sheet` writes the
  block's cells, merges, hyperlinks, conditional formats and validation over the target, shared
  formulas kept shared where their cells read alike; `edit_drawing`, `edit_table`, `edit_notes`,
  `edit_note_shapes` and `edit_threaded_comments` move what lies in a moved block. Keywords:
  `edit_sheet(..., source=)` and `edit_notes`/`edit_note_shapes`/`edit_threaded_comments(...,
  source=)` for the destination of a copy or move to another sheet, and `refusal(..., destination=,
  destination_tables=)`, whose codes for a copy or move are `range.merged`, `range.legacy_array` and
  `range.off_grid`. Capture `structure_copy`, on both platforms: 27 copies and moves through the
  object model, four of them through the keyboard too, with the same result; a move of part of a
  legacy array is refused on Windows and makes no change on the Mac. Capture `structure_paste`, on
  both platforms, on Excel's own save of its base: a copied part of a legacy array becomes one array
  over its new cells (its formula the array's, from its first cell to the part's), a copied part of
  a merge is merged again, a row a move empties loses its record, a move of part of a merge is
  refused (`range.merged`), and a note's shape copied or moved to another sheet takes an id of the
  block its drawing declares. A known deviation (`QUIRKS.md`): `edit_chart` writes `#REF!` in each
  reference a series loses, where Excel rewrites some in other forms. Not reproduced yet: a copied
  note's new box, the table a whole table copied makes, a table grown by a paste beside it, the x14
  form of a conditional format left naming another sheet.
- **`structure.Edit.copy_sheet(sheet, new, order)`** and **`edit_workbook(..., relationship=)`**: a
  sheet copied as Excel's `Worksheet.Copy` copies it. `edit_workbook` enters the copy where `order`
  puts it, with the next free `sheetId`, keeps names local to later sheets and the active tab on
  their sheets, and gives the copy the sheet's own names and the workbook's names that read the
  sheet, each reading the copy (a 3-D reference with the sheet at an end becomes `#REF!`, one with
  the sheet inside its span is kept); the copy's part and its charts are the sheet's with
  `Edit.rename_sheet(sheet, new)` applied (capture `structure_copy`, four sheet copies). The
  copy's part is `edit_sheet(source_xml, edit, sheet=new, edited=False)`: the sheet's with its
  formulas reading the copy, no ignored errors and its merges listed row by row, as Excel's copy
  writes it (capture `structure_paste`). A sheet with threaded comments is refused
  (`copy.threaded_comments`). Not reproduced yet: the names Excel gives a copied sheet's tables.
  A known deviation (`QUIRKS.md`): the copy keeps the sheet's formulas in the sheet's form, where
  Excel's copy may write a run of like formulas as one shared formula.
- **`structure.edit_sheet`** moves a sheet's sparklines (their data on every sheet; on the edited
  sheet their cells, a sparkline whose cell or data is deleted going, and the new cells after a
  sparkline's given one each), ignored errors (split where the edit cuts them, never grown, the
  pieces in Excel's order: capture `structure_paste`) and protected ranges (as references; cell by
  cell where shifted cells cut them), and gives rows inserted the custom height
  of the row above (captures `structure_ranges` and `structure_notes`, both platforms). With
  `notes=` (the sheet's comments part), a row that holds a note after a shift keeps, or gets, an
  empty record, as Excel saves it. The order Excel lists a protected range's pieces in is not
  reproduced. A shared formula's member whose references cells shifted across part of the sheet
  change is written plainly, even when every member changes alike (capture `structure_paste`).
  Capture `structure_notes` (notes Excel makes, over rows and columns of other sizes): every note's
  box equals `edit_note_shapes`' on both platforms.
- **`structure.edit_sheet`** moves the anchors of a sheet's OLE objects and form controls
  (`<oleObjects>`, `<controls>`) as `edit_drawing` moves a drawing's of the same mode, and
  `edit_note_shapes` their shapes in the legacy drawing (rows and columns counted alike);
  `edit_drawing` moves an anchor whose columns lie within cells shifted across part of the sheet, as
  whole rows would (capture `structure_controls`, both platforms: an embedded workbook, a check box
  and a list box written into the base by hand). The keywords `edit_sheet(..., sizes=)` and
  `edit_note_shapes(..., sizes=, sheet=)` place them through the sheet's sizes; with `sheet=`,
  `edit_note_shapes` moves the controls' links on any sheet, and
  **`structure.edit_control_properties(xml, edit, /, *, sheet)`** moves them in each control's
  properties part (a deleted cell's or sheet's to `#REF!`).
- **`structure.edit_sheet`** moves a sheet's cell watches (a watch on a deleted cell stays where it
  was), scenarios' input cells (a deleted one leaves its scenario) and web publish items' source
  ranges (as references); the scenarios' result cells and the data consolidation's references stay,
  as Excel leaves them (capture `structure_extras`, both platforms).
- **`structure.edit_sheet`** moves a sheet's own sort state: its range and its conditions as
  references, and deleting a sorted column removes it (capture `structure_sort`, a sort Excel makes,
  both platforms).
- **`structure.refusal(..., threaded_comments=, drawing=)`**: a copy or move Excel makes whose new
  parts `structure` does not write is refused with a `copy.` code, the caller's to make:
  `copy.table` (a copied block holding a table, or a copied sheet with tables), `copy.table_growth`
  (a paste onto or beside a table, which Excel grows), `copy.pivot_table`, `copy.threaded_comments`,
  `copy.hyperlink` and `copy.drawing` (a thread copied, or a thread, linked hyperlink or drawing
  going to another sheet) and `copy.conditional_format` (a rule left reading another sheet, which
  Excel writes in its x14 form).
- **Cells shifted inside a table** (`structure`) follow Excel's table commands, the range giving the
  count: an `Edit.insert_rows`/`delete_rows` with a `span` inside a table's columns inserts or
  deletes whole table rows (Insert Table Rows Above, Delete Table Rows), an
  `insert_columns`/`delete_columns` with a span inside its rows inserts or deletes table columns
  (Insert Table Columns to the Left, named after the column before them; Delete Table Columns); a
  range from inside the table past its last column inserts as many table columns, and one at its
  first column grows the table from there; a span otherwise partly outside the table gives
  `cells.table` (captures `structure_tables` and `structure_table_commands`, both platforms).
- **`structure.Edit.convert_to_range(sheet, table)`**, **`Edit.rename_table(sheet, table, new)`**
  and **`Edit.rename_table_column(sheet, table, column, new)`**, with the keywords `refusal(...,
  workbook=, table_names=)` and `move(..., cell=)` (the formula's cell, which a this-row reference
  converted reads; without it, the table's data rows, as Excel converts one on a row outside the
  table). Converted, every structured reference to the table, in cells, in defined names and in
  other tables' formulas, becomes the cells it names, the table's sheet named and every part
  absolute but a this-row reference's row (`S!$C3`), and `edit_table` drops the table's part;
  renamed, the table's or the column's name follows, escaped, and a column's header cell holds the
  new name. A bare table name and text (`INDIRECT`'s) stay. Refused: a table name Excel does not
  take (`table.name_invalid`: a cell or R1C1 reference, a space, a leading digit, over 255
  characters) or that a table or a defined name of any scope has, a rename of only its case included
  (`table.name_taken`); another column's name (`table.column_taken`) or an empty one
  (`table.column_empty`), which Excel changes into `Rate2` or `Column1`. For an edit of a table,
  `edit_table` takes every table part of the workbook. Capture `structure_table_names`, both
  platforms, through the object model and as a person makes them (Table Design's key tips, a header
  typed).
- **A formula entered in a table fills its column, as Excel's calculated columns**:
  `Workbook.set_formula(ref, formula, *, fill_table_column=True)` (Excel's "Fill formulas in tables
  to create calculated columns", on by default; `False` is Excel with it off) fills every data cell
  of the column, each reading its own row, when the column's other data cells are empty or it is a
  calculated column, and sets the one cell in a column holding values or a text, a header or a
  total row; the saved table part marks the column as a calculated column, its data format the
  typed cell's number format, and each filled cell without a number format of its own takes the
  typed cell's, as Excel does (xlio's captures [`table_calc`](https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/table_calc.tsv) and
  [`table_dxf`](https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/table_dxf.tsv), both platforms).
  `structure.fill_table_column(sheet_xml, table_xml, cell, formula, /, *, sheet)` does the same on
  the parts, the column's calculated column formula included (an A1 formula shared over the
  column, as Excel writes it). Capture `structure_table_names`, both platforms, typed and through
  the object model: every cell, formula and value as Excel saved them.
- **`structure.qualify(formula, tables, /, *, sheet, cell)`**: a formula's file form completed as
  Excel stores it when entered in a cell: every structured reference names its table, in the
  table's own spelling (`[@Amount]*2` in the table `Tb` is `Tb[[#This Row],[Amount]]*2`), a typed
  bare table name is `Tb[]`; a reference naming no table outside every table is refused. Captures
  `structured_refs` (typed and through the object model) and `structure_table_names`.
- **Rows inserted into a table take its calculated columns' formulas**, and a table part's
  calculated column and total row formulas move with an edit as cells' formulas do (a deleted
  column's reference becomes `#REF!` there too); capture `structure_table_names`, both platforms.
- **`structure.edit_sheet`** moves a frozen pane's split with rows or columns inserted or deleted
  before its first unfrozen line; a view's cells and selections and the custom views stay, as Excel
  keeps them, and a custom view's own page breaks stay as they are (capture `structure_views`, both
  platforms).
- **`xlrecalc.file_formula(text, *, dynamic=True)`**: the text a file stores for a formula typed
  in Excel's formula bar (`"=ifna(a1,0)"` gives `"_xlfn.IFNA(A1,0)"`), the text
  `Workbook.set_formula` stores; `dynamic=False` gives a legacy formula's, which Excel stores for a
  typed formula it does not mark as a dynamic array. Raises `FormulaError` for what
  `set_formula` refuses (captures `formula_bar`, `formula_bar_ranges`, `marker_typed`).
- **`Workbook.mark_changed(cells)`**: cells another writer changed in the file read, addressed
  as `Workbook.set` addresses them: their dependents' cached values are recomputed, and a formula
  among them is evaluated rather than trusted, when next read, recalculated or saved.
- **`Workbook.cached_updates()`** and **`CachedUpdates`**: what `Workbook.save` would write
  besides the parts it copies (the cells to write, each formula cell's cached value, the cells
  array formulas fill, the cells to mark for Excel's recalculation), in `xlio`'s public types,
  for a program that writes the file itself. Written through `xlio.patch` they give the file
  `save` gives, part by part; where a cell written is a shared formula's master whose group
  keeps other members, `xlio.patch` also needs a `translate` function, which is not public yet.
- Windows twins of the `formula_bar` and `formula_bar_ranges` captures (3,758 and 408 rows,
  `capture/formula_bar_probe.py`): the same typed formulas set through `Range.Formula2` on Excel for
  Windows. Every formula is refused or taken as on the Mac, so the argument-count refusal holds on
  both platforms; the 11 formulas longer than 255 characters, which the Mac capture could not
  set, are taken, with the text `file_formula` gives.
- The `structure_edits` capture (3,981 rows, Excel for Mac): how Excel moves references when rows,
  columns and cells are inserted or deleted and sheets are renamed or deleted, in formulas, shared
  and array formulas, defined names, conditional formats, validation, tables, chart series,
  hyperlinks and drawing anchors, with the edits it refuses or silently skips. Structural edits
  are computed from it, references and a workbook's parts moved as Excel moves them
  (`xlrecalc.structure`, `tests/test_structure_edits.py`, `tests/test_structure.py`).
- The `structure_sheet` capture (47 rows, Excel for Mac, with its Windows twin): a sheet's own
  auto filter and page breaks under structural edits. `edit_sheet` moves them as Excel does: the
  filter's range as a reference, a filtered column's place in it, and each break with the line it
  falls before (a deleted line's break goes); `refusal` refuses cells shifted through the filter
  (`cells.auto_filter`), as Excel refuses them.
- The `structure_rows` capture (161 rows, Excel for Mac, with its Windows twin): which rows and cell
  records a saved copy holds after a structural edit, and its dimension. `edit_sheet` saves as
  Excel does there: a row the edit empties goes unless it has a height or style of its own, the
  dimension is the box of the cells left, a row cells are shifted into takes the sheet's default
  descent, and a merge cut by shifted cells keeps no record of its empty covered cells.
- The `structure_formats` capture (94 rows, Excel for Mac): conditional formats and validation
  under structural edits, in the forms `structure_edits` leaves out: rules over several ranges,
  x14 halves on the edited sheet, mixed references, a rule on another sheet reading the edited one
  (`tests/test_structure_formats.py`).
- The `structure_objects` capture (1,474 rows, Excel for Mac): tables, drawings, charts and notes
  under structural edits, in the forms `structure_edits` leaves out: a table's totals row,
  autoFilter and column names, a table's every data row deleted, columns inserted and deleted
  through a table, structured references to a deleted table column, anchors with offsets, charts
  on another sheet and on a chart sheet, and notes whose boxes lie away from their cells
  (`tests/test_structure_objects.py`).
- The `structure_more` capture (1,165 rows, Excel for Mac): cells shifted across part of a sheet
  (formulas, shared formulas, merges, hyperlinks), table columns inserted two at a time, a table's
  data and totals rows deleted together, pivot caches' sources and threaded comments under
  structural edits (`tests/test_structure_more.py`).
- The `structure_places` capture (170 rows, Excel for Mac) and its Windows twin: drawing anchors
  over rows and columns of different sizes, and a pivot table's place, under structural edits
  (`tests/test_structure_places.py`).
- The Windows twins of `structure_objects` and `structure_more`: every item as on the Mac but a
  table's header and data rows deleted together, which Excel for Windows refuses, and a note's
  default box; the package gives every item.
- The Windows twin of `structure_edits` (`tests/captures/windows/structure_edits.tsv`, Excel
  16.0.20527.20196, with its job): every item as on the Mac but the notes' default boxes, and two
  edits Excel for Mac silently skips, which Excel for Windows refuses; the package gives every item
  (`tests/test_structure.py`).

### Changed
- **Requires `xlio==0.8.*` and `xlformat>=0.15`.** A text a save writes goes to the shared strings,
  as Excel writes text (xlio 0.8).
- **`Workbook.set_formula` refuses a call with a number of arguments its function does not take**
  (`=ABS(1,1)`, `=SUM()`, `=IFS(A1,1,A2)`), raising `FormulaError` as Excel's formula bar refuses
  them (as does the new `xlrecalc.file_formula`); it took such formulas before. Checked against
  captures `formula_bar` and `formula_bar_ranges`: every formula the formula bar took is still
  taken, and of the 2,955 it refused (formulas AppleScript could set), 2,794 are refused. The other
  161 are refused there for an argument's kind (a number where a range is wanted), a `LAMBDA`
  parameter that is not a name, a function the registry lacks, a structured reference outside a
  table or a CR LF line break, and are taken here as before.
- **A file holding `IF` with one argument or `ACCRINTM` with three is treated as Excel refuses
  it**: the formula is in `Report.refused` ("IF with 1 argument") and its cell keeps its cached
  value, as for the other formulas Excel refuses in a file; such a formula was evaluated before.
  Excel for Mac and Excel for Windows both refuse to open such a file (capture `argument_counts`,
  with its Windows twin); `BYCOL` and `BYROW` with one argument open, giving `#VALUE!`, as
  xlrecalc gives.
- **`recalc_on_load` takes `"excel"`, `"full"` and `"off"`** (`load`, `recalculate`, `Loader`,
  `RecalcCheck`): `"full"` evaluates every formula, trusting no cached value; `"off"` trusts every
  cached value but the volatile formulas'; `"excel"`, the default, is unchanged. The
  deprecated `trust_cached=False` and `full=True` now name `recalc_on_load="full"` in their
  warnings.

### Deprecated
- `ConditionalFormula.cell_is`'s operators in the file's spelling (`notEqual`, `greaterThan`,
  `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`, `notBetween`): it now takes
  `"not_equal"`, `"greater_than"`, `"greater_than_or_equal"`, `"less_than"`,
  `"less_than_or_equal"` and `"not_between"` (with `"equal"` and `"between"`). The file's
  spellings still work, with a `DeprecationWarning` naming the new one, and will be removed in
  1.0. `ConditionalFormula.from_rule`, which takes a rule's attributes as the file stores them,
  keeps the file's spellings without a warning, and a rule's `operator` reads as the file spells
  it.
- `recalc_on_load="always"` and `recalc_on_load="never"`, the earlier words for `"full"` and
  `"off"`: they still work, with a `DeprecationWarning` naming the new word, and will be removed
  in 1.0.

### Fixed
- **`SUBTOTAL` with a counting code over a range holding an error**: codes 2 and 102 (`COUNT`)
  pass the error over and 3 and 103 (`COUNTA`) count it, where every code gave the range's first
  error; the other codes still give it (capture `functions`, both platforms).

## [0.15.0] - 2026-11-30

Requires `xlio==0.7.*` and `xlformat>=0.14`: a package installed beside it that pins `xlio` needs
`xlio==0.7.*` too.

### Added
- **`ConditionalFormula.from_rule`**: a conditional format's rule of any type a formula or a date
  decides, from its type and attributes as stored. The text, blank and error types follow the
  stored formula (not their `text`), an error result showing no format but under
  `notContainsBlanks`, which shows it; `timePeriod` follows its period alone, by the clock
  `applies` is given (capture `cf_rule_types`).
- **`ConditionalFormula.applies_many(cells, ...)`**: `applies` for many cells, one `bool` each,
  in order, loading the values and asking the resolver for each range once for the whole call,
  with one clock reading. A rule reading a 2,000-cell range over 2,000 cells asks the resolver
  twice instead of 4,000 times.
- **`ConditionalFormula.cfvo(text, sqref=...).value(...)`**: a color scale's, data bar's or icon
  set's stop given by a formula, evaluated once a rule at A1, its relative references measured
  from the rule's anchor and wrapping at the sheet's edges (capture `cf_cfvo`).
- **`xlrecalc.sort_key(value, *, platform=None)`**: `SORT`'s order of values as one key (numbers
  exactly, text in the platform's order without case, logicals, errors by `ERROR.TYPE`, blanks
  last). **`xlrecalc.equal(a, b, *, rule="=")`**: `=`'s equality, or with `rule="duplicates"` the
  rule of the `duplicateValues` and `uniqueValues` formats, which differs from it: a text that
  reads as a number is the number, a legacy error's text in its own case is the error, a text
  holding a wildcard counts what its pattern matches, errors are one by their text (capture
  `cf_duplicates`). Both take an error as `ErrorValue` or as xlformat's `ExcelError`.
- **`ACCRINTM`, `PRICEMAT`, `YIELDMAT`, `AMORLINC` and `AMORDEGRC`**, matching Excel bit for bit
  on every row of the new `bonds_more` capture (637 rows, Excel for Mac and Excel for Windows,
  which agree). Its `EUROCONVERT` rows are `#NAME?`, Excel's answer without the Euro Currency
  Tools add-in; as before, `EUROCONVERT` is `#NAME?` under `platform="mac"` and reported under
  `platform="windows"` (QUIRKS.md).
- **`ACCRINT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE` and `ODDLYIELD`**, on `bonds_more`:
  `ACCRINT`, `ODDLPRICE` and `ODDLYIELD` match Excel bit for bit on every row, `ODDFPRICE` within
  5 units in the last place and `ODDFYIELD` within 1E-9 relative. Excel's own rules are followed
  where they depart from the documented formulas (QUIRKS.md). An empty required argument is
  `#N/A`, as in the other Analysis ToolPak functions, but `ACCRINT`'s par, which is 1000
  (`empty_args`, 48 rows more).
- **`AGGREGATE`, `PERCENTOF` and `TRIMRANGE`**, matching Excel bit for bit on every row of the new
  `aggregate_family` capture (821 rows, Excel for Mac and Excel for Windows, which agree) and on
  the `AGGREGATE` rows of `row_heights`, `unions` and `three_d`. `TRIMRANGE` gives a reference,
  as `ROWS`, `INDEX` and `ISREF` read it; its file form `_xlfn.TRIMRANGE` only, not the trim
  operators.
- **`REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE`, and `XLOOKUP` and `XMATCH`'s regular-expression
  match mode (3)**, on the new `regex_family` capture (386 rows, Excel for Mac and Excel for
  Windows, which agree): Excel's patterns are PCRE2's with Unicode classes on, rewritten for
  Python's `re`, and every row matches but 14 whose patterns use a construct `re` has no
  faithful rewriting for (`\K`, branch reset, recursion, `\p{...}`, `\X`, a look-behind of
  varying length): those cells are reported, not computed. The lookups' two rows of `modern`
  in that mode now match.
- **`FILTERXML`**, as Excel for Windows computes it (Excel for Mac does not know it: `#NAME?`), on
  the new `filterxml_family` capture (253 rows; every row matches on both platforms): an XPath
  1.0 evaluator over the standard library's XML parser, values read as typed entries, and the
  first value only in a legacy formula outside an argument that takes an array, as Excel gives
  it there.
- **Computed criteria in the database functions**: a formula under a name the database lacks is
  evaluated for each record, its relative references moved to the record's row, and the record
  matches where it gives TRUE. The 54 rows of `database_family` and `misc` that were listed as
  known deviations for it now match Excel on both platforms. A criterion that reads a cell
  outside the database and criteria ranges is reported, so that a call's dependencies stay its
  arguments, and so is one that gives anything but a logical.
- The `formulatext_at` capture (67 rows, Excel for Mac and Excel for Windows, which agree):
  where `FORMULATEXT` of a legacy formula shows `@`.
- **`BAHTTEXT`**, matching Excel on every row of the new `bahttext_family` capture (75 rows,
  Excel for Mac and Excel for Windows, which agree).
- **The regular expressions' match limit.** Excel stops a search past about 1,000,000 PCRE2 steps
  with `#VALUE!` (the new `regex_limit` capture, 88 rows, Excel for Mac and Excel for Windows,
  which agree). Before each search, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE` and the lookups'
  regular-expression mode estimate its worst case from the pattern's shape and the text's
  length; a search whose estimate passes that limit is not run in `re`, and the cell is reported
  and keeps its value. The estimate is static and is not PCRE2's step count: it errs toward
  reporting (Excel answers 14 of the 50 captured rows it reports), and a search estimated within
  the limit runs in `re` as it is, with nothing limiting its time. A pattern nested deeper than
  250 parentheses is `#VALUE!`, as in Excel.
- **`CELL`'s formatting kinds** (`format`, `color`, `parentheses`, `prefix`, `protect`,
  `width`) in a workbook read from a file, from its styles, matching every row of the new
  `cell_format` capture (682 rows, Excel for Mac and Excel for Windows, which agree): the number
  format's code (`$#,##0` is `,0`, dates `D1` to `D9` by the order of their parts), a text's
  alignment mark, the locked flag, and the column's width in characters with whether it is the
  default. The styles are read only where some formula calls `CELL`. A date format with a locale
  tag other than the captured ones, a formula's prefix and a width under a default font other
  than Calibri 11 are reported rather than guessed.
- **Set precision as displayed** (`<calcPr fullPrecision="0">`): in a workbook with the flag, a
  formula's numeric result, and a number `Workbook.set` enters, is stored as its cell's number
  format shows it (xlformat's `NumberFormat.displayed_number`), and formulas read the stored
  value; constants in the file are not rounded on loading. The new `precision` capture (528 rows,
  Excel for Mac and Excel for Windows, which store the same) shows what Excel rounds and when; the
  package matches every row, a value a lone condition such as `[>100]` does not take included,
  which Excel rounds to the section's digits. An array formula's cells are not rounded.
- The `errors_written` capture (16 rows, Excel for Mac and Excel for Windows, which agree): a
  base Excel saved, written by xlrecalc with `full_calc_on_load=False`, opened, and the cell in
  the way of a blocked spill cleared; marked as Excel marks it, and with the marks removed, where
  the anchor spills but the cells reading it keep their stale values.
- The `sort_errors` capture (92 rows, Excel for Mac and Excel for Windows, which agree): `SORT`
  and `SORTBY` over every error a cell can hold, newer errors as rich values. Errors follow
  logicals by the usual `ERROR.TYPE` of their text, and errors of one text tie, whatever their
  pairs, in either direction.
- The `cf_duplicates` (132 rows), `cf_rule_types` (820) and `cf_cfvo` (340) captures, read from
  what Excel for Mac and Excel for Windows display, which agree but for Windows' own folding of
  `"æ"` and `"ae"`.
- **One clock, `now=`,** on `load`, `Loader`, `recalculate`, `evaluate`, `Formula.evaluate` and
  `ConditionalFormula.applies`, and the read-only `Workbook.now`: a `datetime` in local time, as
  Excel reads it. `NOW()` is that moment, `TODAY()` its date, and a date text without a year
  (`"3/4"`) takes its year. By default (`None`) the system's local time, now read once a
  calculation, so every `NOW()` in one calculation holds one moment, as in Excel (capture
  `clock_marks`); it was read at each call. A `date` is refused (`TypeError`): `NOW()` needs a time.
- The `clock_marks` capture (8 rows, Excel for Mac and Excel for Windows, which agree): Excel marks
  a blocked dynamic array's anchor `ca="1" aca="1"` and a cell depending on it `ca="1"`, and no
  other cell around the arrays; and every `NOW()` in one calculation holds one moment.
- The `errors_trusted` capture (48 rows, Excel for Mac and Excel for Windows): what Excel shows on
  opening a file it trusts whose newer errors are cached as a plain `#VALUE!` or as rich values. A
  plain `#VALUE!` for a `#CALC!` stays `#VALUE!`, and a blocked spill without Excel's `ca` mark
  stays `#VALUE!` and does not spill again when cleared; the rich value's `subType` and offsets
  change nothing Excel shows.
- The `criteria` capture grows by 330 rows (Excel for Mac and Excel for Windows, which agree): a
  criterion that is or reads as a number against every text that spells it, one cell at a time
  and across `COUNTIF`, `SUMIF`, `AVERAGEIF`, `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `MAXIFS` and
  `MINIFS`.

### Changed
- Faster: a comparison of two numbers (`=`, `COUNTIF` and the other criteria functions) skips the
  15-digit decimal rounding where the numbers are too far apart to share 15 digits, every result
  unchanged; a cell set below a dynamic array 64 rows tall or more looks only at its own rows, not
  back through the array's height. Measured on generated workbooks (`bench/speed_items.py`) without
  and with the change, alternating in one run, best of 3: `COUNTIF($A$1:$A$N,A1)` down N rows, 1,000
  rows 0.905 s to 0.340 s, 2,000 rows 3.567 s to 1.324 s; one `SEQUENCE(2N)` and N arrays set below
  it in its column, N = 2,500 0.379 s to 0.288 s, 5,000 0.929 s to 0.581 s, 10,000 2.611 s to
  1.196 s.
- `FORMULATEXT` of a legacy formula shows the `@` Excel shows (implicit intersection), matching
  every row of the `formulatext_at` capture: before a reference to more than one cell or an array
  constant where a value is taken (the whole formula, an operator's operand, a function's value
  parameter), and before a call that may give more than one cell (a function that makes arrays,
  `INDIRECT`, a spill reference, and `INDEX`, `OFFSET`, `ROW`, `COLUMN`, `CHOOSE`, `XLOOKUP`,
  `LET` and `CELL` by their arguments' shapes). A formula the capture does not decide (a defined
  name or structured reference taken as a value, a branch of `IF`, a shape its arguments leave
  open) is reported rather than given without the `@` (which differed from Excel); every other
  formula's text is unchanged.
- **The newer errors are written as Excel writes them**: `#SPILL!`, `#CALC!`, `#FIELD!` and the
  others as `#VALUE!` with a rich value behind `vm`, which Excel, xlrecalc's trusting load and
  other readers of the rich value read as the error; they were written as a plain `#VALUE!`. A
  blocked dynamic array's anchor is marked `ca="1" aca="1"` and every formula cell reading it
  `ca="1"`, as Excel marks them. A file written with `full_calc_on_load=False` opens in Excel
  with those errors, and the anchor spills, its readers following, once the cell in its way is
  cleared (capture `errors_written`, on the Mac and on Windows): Excel for Windows' rows show
  `#SPILL!` and `#CALC!`, Excel for Mac's that the cells hold errors, whose `ERROR.TYPE`s are 9
  and 14. xlio 0.7's writer.

### Fixed
- `SORT` and `SORTBY` order `#PYTHON!` by its usual `ERROR.TYPE`, 19, between `#BUSY!` and
  `#TIMEOUT!`, as Excel does (capture `sort_errors`); it sorted after every error.
- **A `COUNTIF`-family criterion equal to a number also matches a text whose `VALUE` is that
  number**, as Excel matches it: `COUNTIF(r,3)` counts the texts `"3"`, `" 3"`, `"3.0"`,
  `"03"`, `"3E0"`, `"$3"`, `"300%"` and `"1/3/1900"`, where it counted only the number, and
  `COUNTIF(r,"3")` counts them too, where it counted the text `"3"` alone. `"<>3"` counts every
  cell but the number 3, the text `"3"` included, where it left that text out. The database
  functions' conditions follow the same rule (capture `database_family`, 112 rows more, Mac and
  Windows): a condition `"3"` was the prefix `3*`, which matched `"3.0"` and `"300%"` but not
  the number 3.
- A criterion's date text (`"1/1/2026"`, `"3/4"`) is read in the workbook's date system and by
  the clock (`now=`), as `VALUE` reads it; it was read in the 1900 system and by the system's date.

## [0.14.0] - 2026-11-28

### Changed
- **An error is the pair Excel holds, its text and its `ERROR.TYPE`, and is no longer equal to
  text.** `ErrorValue.NA == "#N/A"` is now false, and a set or a dict holds the error and the text
  as two keys, as Excel keeps them apart (capture `error_text`). One text can be two errors:
  `ErrorValue("#CALC!", 15)` is a `#CALC!` a file can hold beside the computed `ErrorValue.CALC`
  (14), and they are not equal. In place of what changed:
  - `error.code` is gone: use `error.text` (or `str(error)`, as before); `error.error_type` is new.
  - In place of comparing with text (`v == "#N/A"`), compare with a constant by attribute:
    `v == ErrorValue.NA`. Every text has one for its usual pair (`ErrorValue.CALC`,
    `ErrorValue.SPILL`, ...); `repr()` names it.
  - To check whether a text is an error's, call `ErrorValue(text)`: the text's usual pair, or a
    `ValueError` for a text outside the constants' (`#EXTERNAL!` among them: no form of it in
    xlio's capture `error_kinds` is an error). An `error_type` that is not a non-negative `int` is
    a `ValueError` too.
  - To test for an error, `isinstance(v, ErrorValue)`.
  - Errors of xlio and xlformat are converted, never compared. xlio's `ErrorCode` is the pair:
    `ErrorValue(e.text, e.error_type)`. xlformat's `ExcelError` has one of two shapes, by the
    xlformat installed: an enum of texts (xlformat 0.12.0 and earlier), converted by its text,
    `ErrorValue(str(e))`; or a pair with `text` and `error_type`, converted by its pair.
    `Workbook.set` takes either shape and converts it so, and `error.to_xlformat()` gives the shape
    the installed xlformat has (by its text alone for the enum).

  An error literal outside the list in a formula (`=#FOO!`) does not parse: the cell is reported
  as refused and keeps its cached value.
- Requires `xlio==0.6.*`, which reads each error as its pair.

### Added
- The `row_heights` capture (30 formulas, Excel for Mac and Excel for Windows, which agree on every
  row): a row of zero custom height is hidden for `SUBTOTAL` 101 to 111 and `AGGREGATE` options 5
  and 7, as for a row marked hidden, so `SUBTOTAL` leaving such a row out, as since 0.13.0, is
  Excel's result. `AGGREGATE` is not computed yet.
- The `error_text` capture (390 formulas, Excel for Mac and Excel for Windows, which agree on every
  row): the texts `"#N/A"`, `"#DIV/0!"` and `"#CALC!"` against the errors of the same codes, under
  the comparisons, lookups, criteria, sorting and type functions, and the text of every code as a
  criterion. The package gives Excel's value on every row but `ERROR.TYPE` of a `LAMBDA` left
  uncalled (listed in QUIRKS.md).
- The `error_pairs` capture (46 formulas, Excel for Mac and Excel for Windows, which agree on every
  row): errors of one text and two `ERROR.TYPE` numbers, as a file holds them in rich values.
  `UNIQUE` keeps one error of each text, the first; an error criterion counts a cell holding the
  usual pair of its text only. The package gives Excel's value on every row.

### Fixed
- `ERROR.TYPE` of an error a file holds with another number than its text's usual one gives that
  number, read through xlio: 15 for a rich value of `errorType` 14 (shown `#CALC!`), 19 for
  `errorType` 18 with sub-type 0 (shown `#UNKNOWN!`), 17 for `errorType` 16 (shown `#VALUE!`),
  where it gave the text's usual 14, 12 and 3; `ERROR.TYPE` of `#PYTHON!` is 19, where it was
  `#N/A` (capture `error_pairs`, xlio's captures `errors` and `error_kinds`).
- A `COUNTIF`-family criterion that is an error counts the cells holding the usual pair of its
  text only, as Excel does: a cell holding `#CALC!` 15 is not counted, even with itself as the
  criterion (capture `error_pairs`).
- A `COUNTIF`-family criterion's text that is a newer code (`"#CALC!"`, `"#SPILL!"`, ...) matches
  nothing, neither the text nor the error, as in Excel, and `"#EXTERNAL!"` is text and counts the
  text; only the seven legacy codes (`"#NULL!"` to `"#N/A"`) are errors (capture `error_text`;
  over the error itself shown for `#CALC!` only). The criterion `"#CALC!"` counted the error
  `#CALC!`, and `"#EXTERNAL!"` counted nothing.

## [0.13.0] - 2026-11-27

### Changed
- **The default platform is Excel for Windows.** `platform=None` (`load`, `Loader`, `recalculate`,
  `evaluate`, `Formula.parse`, `ConditionalFormula.parse` and `cell_is`) now means `"windows"`
  (`DEFAULT_PLATFORM`), and `regional_settings=None` means
  `xlformat.RegionalSettings.EN_US_WINDOWS`. Pass `platform="mac"` to keep Excel for Mac: with it
  every result is the same as before. A caller passing nothing now sees:
  - `CHAR` and `CODE` in Windows-1252: `CHAR(233)` is `é` (the Mac's `È`), `CODE("é")` 233
    (142), and `CLEAN` of `CHAR(129)&"x"` is `x` (`Åx`).
  - Text ordered and compared as Excel for Windows orders it, in the operators, criteria,
    sorting, lookups and `UNIQUE`: `"ae"="æ"` is `TRUE` (`FALSE`), `"co-op"<"coop"` `FALSE`
    (`TRUE`).
  - The names Excel for Windows knows: `_xlfn.ENCODEURL("a b")` is `a%20b` (`#NAME?`).
  - `TEXT` is passed `platform="windows"` and the Windows regional settings; Excel gives the same
    text on both for every row of capture `textfmt`.
- Requires xlio 0.5 (`xlio==0.5.*`), which reads a workbook's cells as Excel shows them while the
  file is open. An error a file holds as a rich value with `errorType` 14 reads as `#CALC!`, where
  it read as 0, so `=A1` over it is `#CALC!`; `errorType` 18 with sub-type 1 reads as `#PYTHON!`.
  `ERROR.TYPE` of such a cell is that of the error's text, not Excel's (QUIRKS.md). A row of zero
  custom height reads as hidden, so `SUBTOTAL` 101 to 111 leave it out.

### Added
- `LINEST` with several x columns, and `LOGEST`, `TREND` and `GROWTH`, computed as captures
  `linest_multi`, `linest_ill` and `linest_shift` show Excel for Mac and for Windows computing them,
  which agree on every row. Such a `LINEST` kept the value the file caches and was reported under
  `LINEST with several regressors`; the other three were not computed. The fit is a QR decomposition
  with column pivoting, as LAPACK's `dgeqp3` computes it: with a constant, the columns and y are
  centered first and a column of ones is factored first; then each step takes the column with the
  largest remaining norm. Columns are kept up to the first whose diagonal entry is within 1E-6 of
  its own norm; it and those after it are collinear: coefficient and standard error 0, and one more
  residual degree of freedom each. A zero column, or a constant one beside the constant, gets
  coefficient 0 without the extra degree of freedom, with Excel's `ssresid` and `ssreg` (QUIRKS.md).
  With one x column, `LOGEST` and `GROWTH` fit the logarithms by `LINEST`'s own one-column sums
  instead. Results are within a declared relative tolerance of 5E-14; where a column is exactly the
  sum of two others, Excel may drop another of them than the package does (listed rows).
- The `linest_multi` capture (864 formulas), `linest_ill` (an ill-conditioned fit, 42 formulas),
  `linest_shift` (shifted, permuted, repeated, wide and mixed-scale columns, 412 formulas), and
  `empty_args` with `LOGEST`, `TREND` and `GROWTH`, from Excel for Mac and Excel for Windows.

### Fixed
- On Python 3.12 and later, `BINOM.DIST`, `BINOM.DIST.RANGE`, `NEGBINOM.DIST`, `POISSON.DIST`,
  `POISSON` and `F.TEST` (`FTEST`) could differ in their last bits from their results on Python
  3.11, which the captures check against Excel: Python's `sum` compensates its additions from
  3.12. Every sum of doubles now adds left to right, as on 3.11, on every version.

## [0.12.0] - 2026-11-25

### Added
- 3-D references (`SUM(Jan:Mar!A1:A3)`) are computed, as capture `three_d` shows Excel for Mac and
  for Windows reading them. A formula holding one kept the value the file caches and was reported
  under `external or 3-D reference` (uncomputed where the file cached nothing). The lists of values
  and the statistics read every sheet of the span, `LARGE`, `SMALL`, `RANK`, `PERCENTILE`,
  `QUARTILE`, `CONCAT` and `TEXTJOIN` too, and `SHEETS` and `SHEET` take one; the lookup, criteria
  and reference functions give `#VALUE!`, `MODE` and `SUMPRODUCT` `#REF!`, and a 3-D reference used
  as a value `#REF!`. An edit on any sheet of the span reaches the formula.
- Unions of references (`SUM((A1:A3,C1:C3))`) are computed, as capture `unions` shows Excel for Mac
  and for Windows reading them, with the union rows of `modern` and `info_family`. A formula
  holding one kept the file's value and was reported under `a union of ranges`. The lists of
  values, the statistics and `SUBTOTAL` read every area, an overlapped cell once for each area
  holding it; `LARGE`, `SMALL`, `RANK`, `PERCENTILE` and `QUARTILE` read the areas as one list;
  `INDEX` takes its area number and `AREAS` counts the areas, nested unions flattened; `N`, `T`,
  `FORMULATEXT` and `ISFORMULA` read the first cell; `IF` and `CHOOSE` pass a union on, and an
  intersection with a union or a range from one is a reference. A union is `#VALUE!` as a value,
  in an operator or an array, in `CONCAT`, `TEXTJOIN`, `MODE`, `SUMPRODUCT` and the criteria
  functions, and when its areas are on two sheets; the lookups give `#N/A`, `ROWS` and `COLUMNS`
  `#REF!`, and a union holding a 3-D reference `#NAME?`. An edit in any area reaches the formula.
- A 3-D reference or a union given to a function no capture shows reading one still keeps the
  file's value and is reported, now under a label naming the function (`a 3-D reference in
  RANK.EQ`, `a union of ranges in CELL`).
- `SECURITY.md`, linked from the README: what the package does with untrusted workbooks, how to
  report a security problem privately, through GitHub's private vulnerability reporting, where a
  problem of xlio, xlformat or sheetpeek goes, and which releases receive fixes (the latest).
- Captures from Excel for Mac and Excel for Windows, which agree on every row: `three_d` and
  `unions` (above); `bare_names` (each of 153 names Excel writes with a file prefix, called without
  it in a file with no cached values, is `#NAME?`); `ties_tiny` (`BINOM.INV` and `CRITBINOM` where
  alpha equals a cumulative probability exactly, complex-number texts below the smallest normal
  number); `dyn_cancel`: cancellation snapping applies to an array result element by element,
  in a dynamic array and a legacy array formula, and `SUM` snaps its additions over an array while
  `SUMPRODUCT` does not; and `three_d_snap`: a `SUM` over a 3-D reference snaps cancellation as
  one over a range does. `dyn_cancel` and `three_d_snap` show what the package already computed
  (no change in results).

### Changed
- A name Excel writes with a file prefix, read without it (`=XLOOKUP(...)` as openpyxl writes
  it), depends on who wrote the file. In a file another program wrote, it computes to `#NAME?`, as
  Excel shows it, where the formula kept the value the file caches (uncomputed without one);
  `Report.unsupported` counts such cells under `XLOOKUP written without the _xlfn. prefix Excel
  requires; Excel shows #NAME?`, and they are computed, not in `from_kept` or `uncomputed`. In a
  file Excel saved (`<fileVersion appName="xl">`) or one holding a VBA project, where Excel never
  writes its own names bare, such a name is a macro's or an add-in's function: the cell keeps the
  file's value and is reported, as for any function the package does not compute, under a label
  saying so. A bare `SORT` or `FILTER` stays refused, and a bare `LET`, not captured, keeps its
  value.
- `xlrecalc.evaluate` and `Formula.evaluate` compute a union of ranges, where they raised
  `UnsupportedError`; a union given to a function no capture shows reading one still raises, while
  evaluating, and `Formula.unsupported` no longer names `a union of ranges`.

### Fixed
- The complex-number functions read a part of a text below 1E-309 as Excel does, as `#NUM!`, and
  one from there to the smallest normal number as 0: `IMREAL("5E-324")` is `#NUM!` where it was 0,
  and `IMLN("2.2250738585072E-308")` `#NUM!` where it was -708.396418532264.
- `NUMBERVALUE` reads a group separator after the decimal one as a digit when it is a digit, as
  Excel does: `NUMBERVALUE(" 1 2 ",1,2)` is 0.2, where it was `#VALUE!`.
- Computing many dynamic arrays whose ranges change took time growing with the square of their
  number: each range that changed rebuilt the index of every array's range on the sheet. Each
  now updates the index for its own array, and doubling their number about doubles the time.
- The API reference links xlformat's `Platform`, `RegionalSettings` and `Quirks` to xlformat's
  documentation, which lists them by their public names.

## [0.11.0] - 2026-11-24

### Added
- `platform=` and `regional_settings=` on `load`, `Loader`, `recalculate`, `evaluate`, `Formula.parse`,
  `ConditionalFormula.parse` and `ConditionalFormula.cell_is`, and `Workbook.platform` and
  `Workbook.regional_settings`, in the shape xlformat and sheetpeek take them: `platform` is `"mac"`, `"windows"` or an
  `xlformat.Platform` (by its name), `regional_settings` an `xlformat.RegionalSettings`; `None` is the Mac and the
  platform's en-US preset. `TEXT` passes both on to xlformat.
- Excel for Windows (`platform="windows"`): `CHAR` and `CODE` in Windows-1252, text ordered and compared as Excel for
  Windows orders it (operators, criteria, sorting, lookups, `UNIQUE`), the names it knows (`ENCODEURL` and `FILTERXML`
  without `_xlfn.` are `#NAME?`), and `ENCODEURL`, each from captures of Excel for Windows (CAPTURING.md §5). Every
  suite of `capture/suites.py` is captured on Excel for Windows too and compared with the package under `"windows"` on
  every test run (the captures of behavior, such as dynamic arrays, `LAMBDA`, iteration and conditional formats, are
  Excel for Mac's only); the one row past a tolerance there, a digit of `IMCOSH`'s text that the math library decides,
  is listed in QUIRKS.md.

### Changed
- Requires xlformat 0.8 or later (`platform` and `regional_settings` in `xlformat.text_function`).
- `ENCODEURL`, `FILTERXML` and `EUROCONVERT` compute to `#NAME?`, with any arguments, as Excel for Mac gives them
  (captures `function_names` and `encodeurl`); a cell using one kept its cached value and was reported as not
  computed, and `evaluate` raised `UnsupportedError`.
- `JIS` is a name Excel does not know in the two `function_names` captures (Excel 16.115 for Mac and 16.0.20527 for
  Windows, Microsoft 365, en-US): `evaluate` gives `#NAME?` for it, where it raised `UnsupportedError`; in a workbook
  it keeps its cached value and is reported, as before.

### Fixed
- Reading a workbook of many dynamic arrays took time growing with the square of their number: every formula read
  went through every dynamic array read before it. It now takes time in proportion to them.

## [0.10.1] - 2026-11-23

### Fixed
- Reading a workbook of many legacy array formulas took time growing with the square of their number: every formula
  read went through every array formula read before it. It now takes time in proportion to them.
- After an edit that makes a dynamic array spill further, a cell it now spills into, and a formula reading one, read
  the spilled value whichever is read first; they read empty, or the formula's earlier value, until the array's own
  cell had been read. The same holds for `Workbook.values`, `Workbook.values_at`, a lazy `Loader` and
  `Workbook.status`.

### Changed
- Finding what depends on many cells at once looks the dependents up about once per column of those cells, where it
  looked them up once per cell: the report's passes over a workbook whose formulas mostly keep the file's value, and a
  read through a lazy `Loader` that loads sheets whose formulas are all to be computed, spent most of their time there.
  Values, statuses and the report are unchanged. With the two changes below, `bench/kept_bench.py`'s workbook (six
  sheets, 78,000 formulas keeping their value), read sheet by sheet, each sheet's values and then its statuses, takes
  3.0 s where 0.10.0 took 95.5 s: the first sheet 1.2 s against 38.8 s, each other sheet 0.3 to 0.6 s against 14.0
  to 14.4 s (best of three). Its peak footprint is 120 MB against 111 MB; the memory Python holds at its peak, 72 MB
  against 71 MB. The package's own benchmarks on 100,000 rows (load, full evaluation, a change, `recalculate` with
  its write) are within 2% of 0.10.0 in time and peak.
- Reading cells one by one costs about what reading them in one pass costs: each read's evaluation no longer works out
  again which of a formula's references can reach another formula; that is kept from one read to the next until a
  formula or a defined name changes.
- `Workbook.status` answers at once where the report names no cell, and works out a cell's labels only for the states
  that carry them.

## [0.10.0] - 2026-11-23

### Changed
- `XIRR` finds its rate as Excel does, by bisection on brackets built from the guess, in place of Newton's method, and
  is compared with Excel bit for bit, with no tolerance. A caller sees Excel's own digits where the rate differed in
  the last places before, and Excel's result where it gave `#NUM!` or another root: the 33 `XIRR` rows of capture
  `iterative` listed before now match, as do 280 of the 294 `XIRR` rows of capture `iteration`, now compared, and
  negative roots behind flows of both signs, which gave `#NUM!`, are found. One captured row moves away from Excel:
  a root near -0.9993 from the guess 0.1 is now 4E-10 from Excel's value, where it was within the old tolerance.
  QUIRKS.md gives the rules and lists the 40 `XIRR` rows not reproduced.

### Fixed
- `Workbook.status` read after `Workbook.values_at` or `Workbook.values` over cells read through a lazy `Loader` ran
  the report's whole-workbook passes again and again: on one sheet of 27,151 formulas, the first 1,750 statuses took
  10 minutes. They now cost what they cost after reading the cells one by one (10 s for all 27,151 there), with the
  same values and statuses.
- `XIRR` with a negative guess finds a negative root, where it gave `#NUM!` for every negative guess; a guess of -1 or
  below stays `#NUM!`, and so does a positive root from a negative guess, as in Excel.
- `XIRR` takes an empty guess argument (`XIRR(values,dates,)`) as the default 0.1, as Excel does, where it took 0.

## [0.9.0] - 2026-11-22

### Added
- `Workbook.values_at(refs)`: the values of cells on any sheets, in the order given (a cell given twice included), each
  the one `Workbook.value` gives reading the cells in turn in that order, the draws of random functions included,
  with their stale precedents evaluated in one pass. A bad reference raises what `Workbook.value` raises.
- The first capture made on Windows, by an Excel capture job in sheetmill's format: `tests/captures/windows/
  collate_words.tsv`, the suite `collate_words` as Excel 16.0.20527.20196 on Windows computes it, with the job's
  manifest beside it and the machine's record in its header (`capture/job.py`, CAPTURING.md §5). The package's text
  comparisons still follow Excel for Mac.

### Changed
- `Report`, `Workbook.report`, the README and ARCHITECTURE.md say plainly that the report describes what evaluation has
  found so far: `Workbook.status` evaluates the cell it is asked about, and a report read after the statuses, or after
  `Workbook.recalculate()`, is the complete one.
- `SORT`, `SORTBY`, `UNIQUE`, `FILTER`, `TAKE` and `DROP` read a whole-column argument as its rows with data and one
  fill value for the rows below, as `SUMPRODUCT` does, and give the same result as before: `UNIQUE` and a `FILTER` whose
  fill fails no longer make a million-row array, and `SORT` sorts one line for the fill rows. The whole-column capture
  of the dynamic-array functions is compared in 4.4 s, where it took 10.8 s.
- `Workbook.values` evaluates a range's stale cells in one pass, giving every value and status that reading each cell
  with `Workbook.value` in turn gives: the same order of evaluation, each read's own allowance of function steps, a
  moved spill settled where that read would settle it. On a sheet of 400,001 formulas, values take 1.9 s where reading
  them one by one takes 2.5 s.

### Fixed
- A cell volatile only through a defined name, whose cached value a trusting load kept (unmarked `ca="1"`, not computed
  since), depends on what its own text and the plain names in it refer to, not on a volatile name's references, as in
  Excel (capture `volatile_edit`, now 30 files). An edit of a cell only such a name reads no longer computes it, nor its
  dependents through it, and a dependent computed for another reason reads its cached value; an edit of a cell its own
  text names computes it, and from then on every change does. Every volatile function in a name (`NOW`, `TODAY`,
  `RAND`, `RANDBETWEEN`, `RANDARRAY`, `CELL`, `OFFSET`, `INDIRECT`) and a name volatile through another name behave
  alike. The report's dependencies are the same ones.
- `CONVERT` gives Excel's result bit for bit, where it differed in the last bit or two for about a fifth of the
  conversions between two units neither of which is its category's base, and for some of a unit to itself: each
  category has an internal unit (the ångström for distance, its square for area, the liter for volume, the dyne for
  force, the erg for energy, the gauss for magnetism, the base unit elsewhere), each unit one constant in it, and a
  conversion always goes through it, the prefixes applied last as one power of ten (captures `convert_pairs`, now
  compared, `convert_family` and `convert_odd`). Fahrenheit to Réaumur multiplies by 0.8 before dividing by 1.8, and
  Réaumur to the other scales divides by 0.8, as Excel does. The declared tolerance of 2 units in the last place is
  gone.
- `IRR` takes up to 29 Newton steps, where it took 20: from five more of the captured guesses (`iterative`) it reaches
  the root Excel gives, where it gave `#NUM!` or another root.
- `RATE` is Newton's method on the future-value form of the equation, with `#NUM!` where a step reaches a rate of -100%
  or below or multiplies the equation's value by more than 45,000, and up to 140 steps, where it halved toward -100% on
  the present-value form in 20 steps. It gives Excel's outcome on every captured row of `iterative` and
  `iteration_steps`, and on 87 of the 88 rows of the new capture `rate_method`; the growth bound is a declared fit, and
  the row it leaves (`RATE(12,0,-1000,2000)` from -0.19) is listed. Two rows are listed for last digits about 1.07E-9
  relative from Excel's.

## [0.8.1] - 2026-11-21

### Fixed
- A cell an array formula fills that holds an empty `<f/>` of its own is that array's cell. Its value was the array's
  in 0.8.0 too (or the file's, where the load trusts cached values, as for any array), but 0.8.0's `Report.from_kept`
  named it as a kept origin, under the label "data table", and every cell computed from it as kept, and
  `Workbook.status` gave those cells as kept, although they depend on no data table, while it gave the filled cell
  itself the array formula's state.

## [0.8.0] - 2026-11-21

### Added
- `Workbook.status(cell)`: what `Workbook.report` says of one cell, as a `CellStatus` (`state`: `"refused"`,
  `"uncomputed"`, `"circular"`, `"kept"`, `"computed"` or `"constant"`; the cell's own `labels`, `error` or
  `refusal`; `inherited`, when an uncomputed or kept state comes from a precedent; `anchor`, for a cell an array
  formula fills). It reads only the sheets that cell needs (its own, and those its evaluation reaches, through every
  reference of the formulas evaluated, branches not taken included), where `report` reads every sheet a lazy `Loader`
  left, and it equals the report's entry for the cell. Reading a range's values first and then each cell's status
  runs the report's passes once.

### Changed
- Reading formulas filled down a column without being shared (each cell holding its own text, as some programs
  write them) computes their template keys about twice as fast: a formula whose text differs from one met before
  in the same column only by rows moved with it takes that formula's key without scanning its text. A `Loader` fed
  every cell of a sheet of such formulas (`bench/values_bench.py`, `unshared_form_N.xlsx`, three formulas a row) takes
  1.32 to 1.33 s for 100,000 rows, from 1.48 to 1.49 s, and 13.4 to 13.5 s for 1,000,000, from 15.2 to 15.3 s; reading
  the same cells through `xlio` alone takes 0.83 s and 8.2 s. Shared formulas were already read once a formula.

### Fixed
- A cell depending on a circular reference keeps the value the file holds, as Excel keeps it (capture
  `circular_cached`), when a `Loader` reads its sheet only after the cycle was evaluated. In 0.7.0, a workbook with
  iterative calculation off and a cycle on a sheet the caller fed, read through `Loader.workbook()` with the dependent's
  sheet not fed, computed that cell from the cycle's kept value: `one!A1 = two!A1+1`, read after `two`'s cycle
  (cached 7), gave 8. `load()`, `finish()` and a `Loader` fed every sheet first gave 7.
- With a `Loader`, a sheet read while a cycle is evaluated keeps the cells the cycle keeps on it: an array formula
  depending on the cycle there was evaluated again on the next read, and the report listed it and the cells it read
  as uncomputed where `load()` lists them as circular. The values were the same.
- `Report.unsupported` counts each cell once for each function or feature it uses that is not implemented, as its
  docstring says: a count grew with every recalculation that evaluated the cell, and a cell an edit held back, or one
  uncomputed through a precedent, was not counted unless it was evaluated.
- A data table, or an array formula's range with no formula text, keeps its cached values and is now in
  `Report.from_kept`, with the cells computed from it, as `from_kept`'s docstring says; it was in none of the report's
  sets, and `Workbook.status` gave it as `"constant"`.

## [0.7.0] - 2026-11-21

### Added
- `Loader.workbook()`: the workbook at any moment, also before every sheet is fed; a sheet not fed, or left part-way,
  is read from the book then or when a value needs it (below), so once the book is closed, a read of a sheet not read
  yet raises `ValueError`. `Loader.finish()` returns the same object after reading every sheet not read yet, so the
  book may be closed after it.
- A `Loader` whose file makes every formula computed (an older Excel's file, one another program wrote,
  `fullCalcOnLoad`, `recalc_on_load="always"`; not with iterative calculation) reads a sheet not fed only when a value
  needs it: through a reference, a range, a defined name, `INDIRECT`, `OFFSET` or `CELL`'s active cell. A sheet no
  value reaches is never read. `Workbook.report` and `Workbook.recalculate` read every sheet first.
- A `Loader` whose opening rule answers "none" (every cached value stands: no formula without one, none marked
  `ca="1"`, no volatile function unmarked in a formula's own text) reads a sheet not fed only when a value needs it, and
  compiles a sheet's formulas only when they are needed (`Workbook.formula`, `FORMULATEXT`, the report, a
  recalculation, an edit), fed sheets included: a file Excel saved, read for its values, compiles nothing. Reading
  every value of the 1M-row benchmark in the form Excel saves (`bench/values_bench.py`) through a `Loader` takes 12.6
  to 12.7 s and 824 to 832 MB at peak, from 16.8 s and 1,284 to 1,287 MB.
- `Loader.opening` and `Loader.workbook()` decide the opening rule from `xlio`'s formulas-only reading
  (`Sheet.formulas`) of the sheets not fed, before any of their values is read.
- `Loader.opening`: what the load computes on opening, `"all"`, `"some"` or `"none"`, from the same rule and facts as
  `RecalcCheck` (`None` while cells not read yet decide it), so a caller using a `Loader` needs no `RecalcCheck`.

### Changed
- `Loader.cells` takes the sheets in any order and at any time, also after `workbook()` or `finish()`: a sheet the
  loader has read already passes its cells through unrecorded instead of raising, and a loop the caller is still
  running when the loader reads its sheet hands on the rest of its cells, unrecorded, where it stopped before.
- Requires `xlio` 0.4 (`xlio==0.4.*`): the `Loader` asks `Workbook.closed` whether it can still read a sheet, and
  reads formulas alone through `Sheet.formulas`.
- Stale cells are evaluated in an order set by which cells are stale (store order past an eighth of the formulas, else
  sheet, row and column), not by the order they became stale, so step limits and `RAND`'s draws do not depend on it.
  Re-evaluating 1,000,005 cells after an edit on the 1M-row benchmark takes 5.1 to 5.2 s, from 5.2 to 5.3 s.
- `Report.refused` and `Report.exceptions` list their cells in sheet, row and column order, and `Report.unsupported`
  its labels in text order, whatever order the cells were compiled and evaluated in; they followed that order.
- Loading records a sheet's values as they are read and compiles its formulas afterwards, every sheet in the
  workbook's order, whatever order the sheets were fed in. `xlrecalc.load` of the 1M-row benchmark, then reading every
  value (`bench/values_bench.py`), takes 30.3 to 30.9 s, from 32.5 to 32.9 s, and 1,311 MB at peak, from 1,231 to
  1,235 MB; of the same table in the form Excel saves, 17.1 to 17.2 s, from 16.7 to 17.0 s, and 945 to 948 MB, from
  1,155 to 1,171 MB.
- `SUMPRODUCT` over whole columns, alone or under operators (`SUMPRODUCT((A:A="x")*B:B)`), reads each column down to
  its last value instead of a million cells: 3 ms where it took 2.6 to 3.3 s on a sheet of 1,000 rows, and 27 MB at
  peak where it took 366 to 368 MB (`bench/values_bench.py`, which times every form below).
  Results are the same; `SUMPRODUCT` over every column of a sheet is now computed, as Excel computes it (capture
  `array_size`), where it passed the array limit and kept the file's value.
- `SUM`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `AND` and `OR` over whole columns under operators in an array formula
  (`{=SUM(--(A:A<>""))}`, a dynamic array) read each column the same way: 1 to 116 ms where they took 1.0 to 2.6 s on
  a sheet of 1,000 rows, with the same results.
- `INDEX`, `LOOKUP`, `XMATCH`, `ROWS`, `COLUMNS` and, in an array formula, `MATCH` over whole columns under operators
  (`LOOKUP(2,1/(A:A<>""),A:A)` for the last value of a column, `MATCH(TRUE,A:A="",0)`) read each column the same way:
  at most 2 ms where they took 1.2 to 2.4 s on a sheet of 1,000 rows, with the same results.
- `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISNA`, `ISLOGICAL`, `LEN` and `ABS` over whole columns, read by one of
  these functions (`SUMPRODUCT(--ISBLANK(A:A))`, `MATCH(TRUE,ISBLANK(A:A),0)`), apply to each column's rows with data and
  once to the rest: 2 to 115 ms where they took 1.7 to 2.9 s on a sheet of 1,000 rows, with the same results.
- `IF` over whole columns in an array formula read by one of these functions (`{=SUM(IF(A:A="k",B:B))}`,
  `{=MAX(IF(A:A<>"",B:B))}`) does the same: 3 to 116 ms where it took 2.9 to 3.7 s on a sheet of 1,000 rows.

### Fixed
- An edit leaves a volatile cell whose cached value a trusting load kept, until the cell is computed, as Excel leaves
  one volatile through a defined name without `ca="1"` (capture `volatile_edit`); a marked cell, and one Excel has
  computed since opening, are computed after every edit. Whether an edit computed such a cell depended on whether a
  value had been read before it.
- Two formulas that differ only in spacing (`A1+1` in one cell, `A2 + 1` below it) each show their own text in
  `Workbook.formula` and `FORMULATEXT`, as Excel keeps spaces as written (capture `formula_bar`); both showed the spelling
  of whichever was compiled first.
- With iterative calculation, reading a value that needs a loop gives the run Excel makes on opening (captures
  `iterate_calc`, `iterate_reads`): every stale cell is evaluated first, then every loop runs once, together, with one
  stopping test for all of them. A read that met one loop ran
  it alone, and a later read meeting another loop ran the first again, so values depended on the order they were read
  (`B1=B1+1` and `C1=C1+1` from 0 at 100 iterations: 100 and 100 read together, `B1` 200 after reading `C1`).
- A volatile function in a cell's own text without `ca="1"` makes a load compute every formula (capture `volatile_names`)
  also where xlrecalc's parser cannot read the rest of the formula (`RAND()+`): such a formula was left out, so the
  load kept cached values that `RecalcCheck` answered would be computed. Both now decide from the text alone.

## [0.6.0] - 2026-11-20

### Added
- `Loader.cells(sheet, rich=True)`: each cell as `xlio`'s `Sheet.cells(rich=True)` gives it, with its text's runs and
  phonetic guides, for a caller that renders them; what the loader records is the same either way.

### Fixed
- `MATCH` given one value as its lookup array, not a reference or an array, converts it to a number as Excel does:
  `#VALUE!` for a text that is not one (`MATCH("a","a",0)`, or `MATCH("",A:A&"",0)` in a plain formula, which reads
  its own row of `A`), where it gave `#N/A`; a number, a logical or a numeric text still gives `#N/A` (capture
  `whole_columns`).

## [0.5.0] - 2026-11-19

### Added
- `ConditionalFormula`: where Excel shows a conditional format's rule, cell by cell. `parse(formula, sqref=, sheet=)`
  takes an expression rule's formula and `cell_is(operator, formulas, sqref=, sheet=)` a `cellIs` rule's operator and
  bounds, as a file stores them; `applies(cell, values, resolver=, names=)` evaluates the rule there. Excel's rules
  from capture `cf_rules` (Excel 16.115 for Mac, 76 cases, every readable cell matched): relative references are
  measured from the top-left corner of the box around all the range's areas, whatever their order; the formula is a
  dynamic array whose top-left element counts; the format applies where `IF` takes its true branch (TRUE, a nonzero
  number, the text `"TRUE"`), not for an error or other text; `between` and `notBetween` take their bounds in either order. A formula
  holding an array constant or a structured reference, which make Excel offer to repair the file, is refused with
  `FormulaError`.
- `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, with Excel's values: the approximations Excel uses, those of Numerical
  Recipes in C (2nd edition, sections 6.5 and 6.6), evaluated with their published coefficients in the package's own
  code, with the four places where Excel's results differ from the printed approximations (QUIRKS.md). Capture `bessel_family` (Excel
  16.115 for Mac, 4,359 rows: x from 0 to 1E308, n from 0 to 2^32, coercion, errors and the limits of x and n): every row matches bit for bit
  on macOS; `BESSELJ` and `BESSELY` allow 8 units in the last place for the platform's sine and cosine.
- `CONVERT`, every unit Excel documents with its aliases, decimal and binary prefixes, and temperatures by Excel's
  formula for each pair of scales. Capture `convert_family` (Excel 16.115 for Mac, 2,558 rows): every conversion to
  or from a category's base unit, every prefix and every temperature matches bit for bit; between two other units,
  839 of 1,056 do and the rest are within 2 units in the last place, as declared (QUIRKS.md).
- `ReadLimits.max_function_steps` (1,000,000,000 by default): the iterations that loops inside functions may take in
  one recalculation, an allowance shared by its cells and charged before each loop runs. A cell whose function would
  pass it keeps the value the file holds and is reported (`Report.uncomputed`; `Report.unsupported` names the limit).
  Its first users are the Bessel recurrences, about 20 million steps (0.7 to 1 s) for a cell at the largest order
  Excel computes, so a crafted file of such cells stops at the allowance instead of running for hours.
- `Loader`: a workbook read from cells the caller already streams through `xlio`, so the file is read once.
  `Loader(book, recalc_on_load=, limits=)` takes an open `xlio` workbook; `cells(sheet)` passes each cell through
  while recording it, as `csv.reader` leaves the loop to its caller; `finish()` gives the `Workbook` that `load` gives,
  reading again any sheet not fed or left part-way. `load` is a `Loader` with every sheet fed in order. Such a
  workbook has no file to copy, so `save` raises.
- `ReadLimits.UNTRUSTED`, a preset for files from strangers, stricter than the defaults on every field: `xlio`'s
  archive limits (10,000 parts, 256 MiB a part, 1 GiB in all), arrays of one full column (1,048,576 cells),
  1,000,000 iteration evaluations and 20,000,000 function steps, about a second each.

### Fixed
- Reading cells one by one with `Workbook.value` was quadratic when formulas rest on a value the package keeps (a
  function it does not compute): each read of a cell that needed computing finished the report again, walking every
  cell resting on the kept value (8,000 such cells took 21 s; a corpus workbook over an hour). The report's
  whole-workbook passes now run once, when `Workbook.report` is read or the workbook is saved; the reads cost what
  one recalculation costs (8,000 cells: 0.05 s). The report is the same either way, and `recalc_on_load` is unchanged.
- The README and the glossary said that in manual calculation every cached value is kept, for `load` and
  `recalculate` alike. That holds for `load`; `recalculate`, which saves, computes what Excel recalculates when it
  saves such a file (the cells marked `ca="1"`, or every formula), as the 0.4.0 entry says. They now state the two
  cases apart, and a test pins what `recalculate` writes for a manual-calculation workbook with marked cells.

## [0.4.0] - 2026-11-18

### Added
- `RecalcCheck`: whether `load` would compute any formula of a workbook, `"all"`, `"some"` or `"none"`, without
  building an engine, for a program that reads the cells itself. Created from the file (`source`, with
  `recalc_on_load`, `saving` and `limits` as `load` takes them), it reads only the workbook part, which alone decides
  most files (14,067 of 15,871 workbooks of the Enron spreadsheet corpus, by an older `calcId` or `fullCalcOnLoad`);
  it is then fed the formula cells the caller reads (`add(formula, cached=, ca=)`, then `finish()`), as `hashlib`'s
  objects are fed, and `result` is `"all"` as soon as that is certain. Its answer comes from the same rule as
  `load`'s.

### Changed
- `recalc_on_load="excel"` (the default of `load` and `recalculate`) on a file Excel saved with a volatile function
  computes what Excel recalculates on opening, the cells whose formula Excel marked `ca="1"` (every volatile cell and
  every cell depending on one), and keeps every other cached value; it computed every formula. A volatile function in
  a cell without the mark, as another program may write it, still computes every formula, as in Excel; in manual
  calculation the same holds for the copy a save writes. Capture `volatile_names` (18 variants, Excel 16.115 for
  Mac); the earlier rule came from capture `open_calc`, whose volatile cell had lost Excel's mark when its value was
  planted.
- `recalc_on_load="never"` computes a formula volatile through a defined name, as it computes `=OFFSET(...)`.

### Fixed
- A formula volatile only through a defined name (`N` = `OFFSET(...)`, a chain of names, a `LAMBDA` name calling
  `NOW()`) counts as volatile: it is computed again after a change and at every `recalculate()`, with its dependents;
  it kept its cached value. A function name inside a string literal is not a call, and a volatile name no formula uses
  changes nothing.
- `CODE` of a C1 control character (U+0080 to U+009F) is its code, 128 to 159, as in Excel; it was 95, the code of
  a character outside Mac OS Roman. `CLEAN` removes those characters as well as the codes below 32, as Excel does; it
  kept them (captures `codepage`, `clean_controls`).
- Text compares, sorts and looks up in Excel for Mac's order for Latin-1 signs and letters and `œ` as well as ASCII:
  `¡ ¿ « » § ¶` among the marks, `æ`, `ð`, `ø`, `œ`, `þ` and `µ` as letters of their own, `ª` and `º` equal to `a` and
  `o`; they were ordered by code point after the letters (captures `collate_chars`, `collate_words`: 23,375 and 2,380
  rows, where 1,918 and 84 differed).
- A criterion's text equality is the `=` operator's, as in Excel: `COUNTIF(r,"ß")` counts `ss`; it counted only `ß`.
  An exact `MATCH`, `VLOOKUP` or `XLOOKUP` scan ignores case only, as in Excel: `MATCH("ß",r,0)` passes over `ss`;
  it found it. `XMATCH` and `XLOOKUP`'s binary search finds the first of a run of equal entries and compares as `=`
  does, as in Excel; it could find a later one (capture `collate_functions`: 169 rows, where 5 differed).

## [0.3.0] - 2026-11-17

### Added
- `xlrecalc.evaluate(formula, values, *, resolver=..., at=..., names=...)` and `xlrecalc.Formula.parse(...)`:
  one formula evaluated outside a workbook, compiled once and evaluated at any cell, relative references moving with
  it (as a conditional format's formula does over its range). Cell values come from a mapping (cells, ranges,
  sheet-qualified) and then a callback given a `Reference`; a cell neither gives is blank, as in Excel. A formula
  starting with `=` is read as typed, one without it in file form. Dynamic-array evaluation by default, `legacy=True`
  for implicit intersection; a dynamic result comes back as rows. A name Excel does not know gives `#NAME?`; a
  function or form Excel computes and the package does not (a union of ranges, a structured, 3-D or external
  reference, `CELL`'s formatting kinds) raises `UnsupportedError` (a `FormulaError`); `Formula.unsupported` names
  beforehand what the text shows. A captured formula evaluated alone gives the engine's value, in every
  suite whose inputs are values (not formulas or fixed cells), the unsupported and volatile ones left out.
- `LAMBDA` and `ISOMITTED`, captured from Excel (captures `lambda_calls`, `lambda_names`, `lambda_depth`,
  `lambda_more`): a function value called where it is made (`LAMBDA(x,x+1)(2)`, `(LAMBDA(x,x))(2)`), through a `LET`
  name or a parameter, or through a defined name that holds one (`ADDONE(1)`), recursion and mutual recursion
  included. It closes over the names around it; optional parameters (`[y]`) and arguments given empty read as a
  blank, and `ISOMITTED` tells them apart; a wrong argument count is `#VALUE!`; a call returns references as they are,
  and a call of anything but a function value is `#VALUE!`. A function value as a cell's value is `#CALC!`, given to an
  operator or a function `#VALUE!` (the `IS` functions FALSE, `ISNONTEXT` TRUE, `TYPE` 128). Recursion runs on an
  explicit stack and stops with `#NUM!` at Excel's budget: 65,536, each call in progress costing 8 plus 4 a parameter
  (optional ones included) and 4 a `LET` name its body binds (5,461 calls of one parameter); where Excel stops a
  call or two earlier, or runs a call in tail position past the budget, the package charges it as any other (5 of
  the 233 captured formulas, listed in QUIRKS.md). Excel refuses a file
  with an empty `LAMBDA` parameter or body, `ISOMITTED()` or `REDUCE` of two arguments, and so does the package.
- `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL` and `MAKEARRAY`, captured from Excel (captures `lambda_helpers`,
  `lambda_more`, `empty_args`): `MAP` passes a range's elements as references and an array's as values, padding a
  smaller argument with `#N/A`; `REDUCE` and `SCAN` go row by row from their initial value; `BYROW` and `BYCOL` pass
  each row or column; `MAKEARRAY` takes positive whole sizes; an empty array argument is `#VALUE!`. A call whose
  result is not one value makes the result `#CALC!` (`REDUCE`'s last excepted). Twenty such functions may call one
  inside another through a recursion; the next call is `#VALUE!`, as in Excel. Written without `_xlfn.`, each is a
  name Excel does not know (`#NAME?`), and is reported with that cause (capture `prefixes`).
- A formula set through the API that calls a function value, or gives an uncalled `LAMBDA` as its result, is a
  dynamic array, as Excel marks it typed (every typed formula of the `lambda_*` captures).

### Changed
- xlsx files are read and written by [xlio](https://github.com/sheetmill/xlio), a new required dependency
  (`xlio==0.3.*`), which holds the reader and surgical writer this package had in `xlrecalc._xlsx`; that private
  subpackage is gone. `PackageError` and `LimitError` are xlio's, re-exported, so `except xlrecalc.PackageError` works as
  before; `ReadLimits` keeps its five fields and import path. Every value computed and every byte written is unchanged on
  the capture and benchmark workbooks. Two readings follow Excel where the old reader did not (xlio's captures): a cell
  whose format or metadata index is past its table makes the file refused (`PackageError`), as Excel refuses it, where
  it was read; the active cell is `activeCell` when it lies in the selection, else the selection's first cell.
- `save(..., full_calc_on_load=False)` and `recalculate(..., full_calc_on_load=False)` save the file without a
  request to recalculate on opening, removing one the file held, as Excel removes it when it saves; they left it.
- A load trusts a file's cached values where Excel does on opening it, and evaluates every formula where Excel
  recalculates (capture `open_calc`, Excel 16.115): when the file has no `calcPr`, has `fullCalcOnLoad`, was last
  calculated by an older Excel (`calcId` below 191028, `VERIFIED_CALC_ID`), was not saved by Excel (no
  `<fileVersion appName="xl">`: openpyxl writes none), or holds a volatile function, which
  recalculates every formula, not only its dependents; never in manual calculation. Before, only `fullCalcOnLoad` made
  a load evaluate everything. The new option `recalc_on_load` of `load` and `recalculate` chooses: `"excel"` (the
  default), `"always"` (evaluate every formula) or `"never"` (trust every cached value the file holds; a formula
  without one, or a volatile one, is evaluated all the same; in manual calculation `"excel"` keeps a volatile one's
  cached value too, as Excel shows it on opening). A `calcPr` without `calcId` counts as none. In manual
  calculation Excel shows the cached values on opening and saves them recalculated where a reason holds, so a load
  trusts them and `recalculate(path)` recalculates.
- Excel 16.115 for Mac under Microsoft 365 is the reference: every capture made on 16.114 (Office Home & Business 2021)
  was rerun on it. Its differences: `LEN`, `MID`, `REPLACE`, `FIND` and `SEARCH` count a character outside the first
  plane (an emoji) as one, as `LEFT` and `RIGHT` did already (`LEN` of an emoji is 1, was 2), and so does the package;
  `LENB`, `MIDB` and `REPLACEB` still count its two UTF-16 units, the limit of a text, 32,767, counts units too, and a
  wildcard's `?` matches one unit (capture `text_family`, 151 rows added). The `LAMBDA` helpers compute there, and
  `LAMBDA` typed in its formula bar is written with `_xlfn.` and `_xlpm.` (captures `prefixes`, `formula_bar`). Every
  other capture is unchanged except for random results.
- The coverage page (`docs/coverage.md`) counts a captured row that matches Excel exactly or within the function's
  declared tolerance as one figure, so it is the same on every platform; the split between them depends on the platform's
  math library. The rows that depend on that library are held strictly only on a named reference platform (macOS 26.5,
  arm64, Python 3.11): Python 3.14 on the same system brings four `BINOM.DIST` rows of `distributions_family` within 8
  units in the last place that 3.11 leaves past them.

### Deprecated
- `load(..., trust_cached=...)` and `recalculate(..., full=...)`, to be removed in 1.0: they warn (`DeprecationWarning`) and
  map to `recalc_on_load` (`trust_cached=False` and `full=True` are `"always"`; `trust_cached=True` and `full=False`
  the default, `"excel"`). `Workbook.recalculate(full=True)` stays.

### Fixed
- `ERROR.TYPE` gives Excel's numbers for `#CONNECT!` (10), `#BLOCKED!` (11), `#UNKNOWN!` (12), `#FIELD!` (13),
  `#BUSY!` (16) and `#TIMEOUT!` (20), where it gave `#N/A`, and a file's rich-value errors of those kinds are read as
  them, where they were read as `#VALUE!` (xlio's capture [`errors`](https://github.com/sheetmill/xlio/blob/main/tests/captures/errors.tsv): Excel 16.115 reading
  each from a file). `#GETTING_DATA` is written as `#N/A`, as Excel writes it back.
- A formula reading a defined name that refers to another name, or calls one holding a `LAMBDA`, is recalculated when
  a cell the other name reads changes; only the first name's own references were followed.
- A wildcard's `?` in criteria (`COUNTIF` and the other `IF` functions, the database functions), `MATCH`, `XMATCH`
  and `XLOOKUP` matches one UTF-16 unit, as in Excel, so a character outside the first plane takes `??`; it took `?`
  (capture `text_family`).
- The limit of a text in `&`, `CONCATENATE`, `CONCAT`, `TEXTJOIN` and `REPT` counts UTF-16 units, as Excel does; it
  counted characters (capture `text_family`).
- A formula cell whose cached value Excel had stored as a rich value (a newer error such as `#SPILL!` or `#CALC!`,
  cached as `#VALUE!` with `vm`) and that the package gave a new value kept its `vm`, in 0.2.0 and before: Excel,
  opening the file without recalculating (`full_calc_on_load=False`), showed and saved the old error in place of the
  new value, and a reader of rich values (this package's included) read it. A new value now drops `vm`; a cell still
  holding the error its rich value stands for keeps it (`capture/vm_probe.py`, Excel 16.115).
- A sheet listed in the workbook without a part (`r:id=""`), which is skipped, no longer moves sheet-local defined
  names and the active sheet onto the next sheet: `localSheetId` and `activeTab` count every listed sheet, and a name
  local to a skipped sheet is dropped. In 0.2.0 and before such a name was defined on the following sheet.
- `PRICE`, `YIELD`, `DURATION`, `MDURATION` and the `COUP` functions take a logical settlement or maturity as
  `#VALUE!`, as Excel does (capture `bonds`); `TRUE` was read as the date 1, and the result reached `#VALUE!` only
  through an internal error. A coupon period that would begin before 1900 (1904) is `#NUM!`, as in Excel, except
  in `COUPDAYS` outside basis 1, which needs no coupon date and gives the period's length: 365 days (basis 3) or 360
  (the others) divided by the frequency.
- A dynamic array that a trusted file caches as blocked (`#SPILL!`) spills when the cell in its way is cleared; in
  0.2.0 and before it stayed `#SPILL!` until a full recalculation.

## [0.2.0] - 2026-11-10

### Added
- Iterative calculation, for a workbook with iteration on (`<calcPr iterate="1">`), as Excel does it (captures
  `iterate_calc`, `calc_chain`, `iterate_open`): a run of up to `iterateCount` iterations from the values the cells hold, each
  computing the cells on and after circular references in place, in Excel's order (sheets by name, then row, then column),
  until the largest change of a number is below `iterateDelta`. A run happens where Excel runs one: an evaluating load
  (as an opening), each edit and each recalculation, and each save once the loop has run, so `Workbook.save` then changes
  the values in memory too; a trusting load with no edit runs nothing. `recalculate(path)` of a file it evaluates is a load and a save, two runs, which is what Excel
  saves after opening the file, whether or not the loop has cached values; a loop with none starts from the empty text, as
  in Excel (captures `iterate_uncached`, `iterate_opening`, `iterate_cached`). `ReadLimits.max_iteration_evaluations` (100,000,000 by default) bounds the cell evaluations of one run;
  past it, the cells keep their values and are reported.
- `LET`, captured from Excel (captures `dyn_let`, `let_typed`): names bound to values for a calculation, compared
  without regard to case, an inner `LET`'s shadowing an outer one's and a defined name; only names written with
  `_xlpm.` are `LET`'s, as Excel reads a file. A binding is evaluated when first read and once, so one nothing reads
  is never evaluated (a binding reading the formula's own cell is no circular reference); a name read before it is
  bound is `#NAME?`. A bound range stays a reference, spills, and is intersected in a plain formula. With no
  calculation after the bindings the last name is the calculation, as Excel writes it back. An empty value binds a
  blank (`LET(x,,ISBLANK(x))` is TRUE, `LET(x,,x+1)` 1) and an empty calculation is 0. A file with a name bound
  twice, a name without `_xlpm.`, or a number where a name goes does not open in Excel: such a formula keeps the value
  it holds and is in `Report.refused`. `set_formula` writes `LET` with the dynamic-array marker only where its
  calculation needs it (`LET(x,SEQUENCE(3),SUM(x))` is a plain formula, as Excel writes it typed).
- Functions that make arrays, captured from Excel as dynamic arrays (captures `dyn_*`, two sets of values each):
  - `SEQUENCE`: counts are truncated, an empty one is 1, 0 is `#CALC!` and a negative or too large one `#VALUE!`; each
    number is the one before plus the step; an array argument gives each element's first number, a range too in a
    dynamic array, where a plain formula intersects it.
  - `MMULT`: every element must be a number (`#VALUE!` for a text, a blank or a logical, the error for an error) and the
    sizes must fit; each element is summed in order, as Excel adds.
  - `UNIQUE`: rows, or columns with `by_col`, in the order they first appear, text compared without regard to case and
    kept as first written, numbers and numbers as text apart, `exactly_once`; none left is `#CALC!`.
  - `SORT`: numbers, then text in Excel's order without regard to case, then logicals, then errors by their code, blanks
    last in either direction; equal keys keep their order; several keys with their own orders, `by_col`.
  - `SORTBY`: the same order over other rows or columns, each with its own direction; a key of another length or shape is
    `#VALUE!`.
  - `FILTER`: the rows, or columns, whose include is TRUE or a number other than 0 (a text is `#VALUE!`, an include of
    another length or two-dimensional is `#VALUE!`); when none is left, `if_empty`, an array included, or `#CALC!`.
  - `CHOOSECOLS`, `CHOOSEROWS`: the columns or rows at the indexes given, negative ones from the end, repeats kept; a row
    or column of indexes picks several, a two-dimensional one, or an index of 0 or past the size, is `#VALUE!`.
  - `TAKE`, `DROP`: the first or last rows and columns, or all but them; a count past the size takes all, dropping all
    or taking none is `#CALC!`. Of a range they give a range, which a plain formula's cell intersects.
  - `EXPAND`: padded to a size with `pad_with`, `#N/A` when it is left out and 0 when it is empty; a size smaller than
    the array is `#VALUE!`, one past the sheet `#NUM!`.
  - `VSTACK`, `HSTACK`: one below another or side by side, padded with `#N/A`; an error given as an argument is the
    result, an empty argument `#VALUE!`.
  - `TOCOL`, `TOROW`: the values by rows or by columns, blanks, errors or both ignored; none left is `#CALC!`.
  - `MUNIT`: the identity matrix of a size truncated, read from text or a logical; below 1 `#VALUE!`.
  - `MINVERSE`: the inverse, through the factorization `MDETERM` uses, each column of the identity solved forward and
    back with sums in increasing order and a division by each pivot, as Excel computes it bit for bit; a zero pivot is
    `#NUM!`, and a subnormal result 0 (capture `matrix_family`, 285 elements).
  - `FREQUENCY`: how many numbers fall in each bin, in the bins' order, and above the largest in a last row; a number
    counts in the smallest bin at or above it, equal bins in the first; text, logicals and blanks are left out of both;
    with no number among the bins there is one bin, 0; an empty argument is `#VALUE!`.
  - `MODE.MULT`: every number that occurs most often, at least twice, in the order each first appears; logicals and text
    are left out, given directly too; none repeating is `#N/A`.
  - `TEXTSPLIT`: a text split into columns and rows at one or several delimiters, padded with `#N/A` or `pad_with`,
    empty pieces kept or dropped, matched with or without regard to case; empty text or an empty delimiter is `#VALUE!`;
    a range or array of texts is taken element by element.
    The text is read once from the start: where delimiters overlap the first to start is taken, and of several
    starting at one place a column delimiter before a row delimiter, whatever their lengths, and the longest of one
    kind (`TEXTSPLIT("a;;b",";",";;")` is one row, `a`, empty, `b`).
  - `RANDARRAY`: random numbers of a shape, between bounds, whole with `whole_number`, an array of counts or bounds
    taken element by element; new at every calculation, as Excel's are (its values are checked through their number,
    bounds and kind).
  - `WRAPROWS`, `WRAPCOLS`: a row or column of values in rows or columns of a count no wider than the values, the last
    padded (`#N/A` by default, empty included); a count below 1 is `#NUM!`, a two-dimensional array `#VALUE!`.

  Each takes its array argument whole in every formula; an error given as the array is the result, and an empty one
  `#VALUE!` (`EXPAND` takes it as a blank). A count given an array is taken element by element, each element giving
  the first value of its result (`#VALUE!` for a reference from `TAKE` or `DROP`); a range there is too in a dynamic
  array, where a plain formula intersects it.

  A formula set through `set_formula` whose text may give an array is written as a dynamic array whatever the size of
  its result, as Excel writes it typed, so that it spills when its data grows (capture `marker_typed`, 75 typed
  formulas): an array constant (`={1}`) or a call of one of them, or of `TRANSPOSE`, `LINEST` or `INDIRECT`, carried
  through operators, arguments taken element by element (`-SEQUENCE(1)`, `IF(TRUE,SEQUENCE(1))`, `ABS(SEQUENCE(1))`,
  `OFFSET(Z1,{0},0)`), `N`'s argument, `INDEX`'s array and defined names, but not through a function that takes an
  array (`SUM(SEQUENCE(3))`) nor an explicit `@`; `INDEX` with an index that is not a number other than 0, and `OFFSET`
  with a height or width that is not a number.
  A file holding `SORT` or `FILTER` without its `_xlfn._xlws.` prefix, or one of these functions with an argument count
  it does not take, does not open in Excel: such a formula keeps the value it holds and is reported in `Report.refused`.
  `UNIQUE`, `SORTBY` and `SEQUENCE` without their prefix are names Excel does not know, `#NAME?`. A `#CALC!` Excel
  caches (as `#VALUE!` with a rich value) is read as `#CALC!`.
- `Report.from_kept`: a cell holding the cached value of a function or feature not implemented, and every
  cell computed from one. After a change upstream of the formula they move to `uncomputed` and keep the
  values they hold; a change that removes the reliance takes them out.
- `ReadLimits.max_array_cells` (default 10,485,760, ten full columns): no formula makes an array
  with more cells (a range an array formula fills, a reference taken as an array, the result of
  an operation between arrays); one that would keeps the value the file holds and is reported.
  `ReadLimits` now bounds computing as well as reading.
- Functions, each captured from Excel over edge inputs: trigonometry (`SIN`, `COS`, `TAN`, `COT`, `SEC`, `CSC`,
  `ASIN`, `ACOS`, `ATAN`, `ATAN2`, `ACOT`), hyperbolics (`SINH`, `COSH`, `TANH`, `COTH`, `SECH`, `CSCH`, `ASINH`,
  `ACOSH`, `ATANH`, `ACOTH`), `DEGREES`, `RADIANS`, `SIGN`, `TRUNC`, `LOG`, `LOG10`, `SQRTPI`, `EXACT`, `TIME`;
  `CEILING`, `FLOOR` and their `.MATH` and `.PRECISE` forms, `ISO.CEILING`, `MROUND`, `EVEN`, `ODD`, `QUOTIENT`,
  `FACT`, `FACTDOUBLE`, `GCD`, `LCM`, `COMBIN`, `COMBINA`, `PERMUT`, `PERMUTATIONA`, `MULTINOMIAL`, `SERIESSUM`,
  `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `ROMAN`, `ARABIC`, `BASE`, `DECIMAL`.
- Distributions, captured from Excel (capture `distributions_family`, 3,848 rows): `BINOM.DIST`, `BINOMDIST`,
  `BINOM.DIST.RANGE`, `BINOM.INV`, `CRITBINOM`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `POISSON.DIST`, `POISSON`,
  `HYPGEOM.DIST`, `HYPGEOMDIST`, `EXPON.DIST`, `EXPONDIST`, `WEIBULL.DIST`, `WEIBULL`, `LOGNORM.DIST`, `LOGNORMDIST`,
  `LOGNORM.INV`, `LOGINV`, `GAMMA`, `GAMMALN`, `GAMMALN.PRECISE`, `ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`. Counts are
  truncated and every domain error is Excel's, its exceptions included: a hypergeometric count outside what can occur
  is 0, not `#NUM!`; `POISSON.DIST` of 0 is `EXP(-mean)` for a negative mean too; `WEIBULL.DIST`'s density at 0 is 0;
  `BINOM.INV` needs a probability and an alpha strictly between 0 and 1; `ERF` and `ERFC` take no logical. A subnormal
  result is 0. The discrete distributions are within 8 units in the last place of Excel and the others within 4, but
  for 170 listed rows, most of the binomial at 1,000 trials and more (`QUIRKS.md`). A sum of more than a million
  terms (`BINOM.DIST` over 1E15 trials) is not computed: the formula keeps the value it holds and is reported.
- The beta, gamma, chi-squared, F and t distributions, captured from Excel (capture `continuous_family`, 5,059 rows):
  `BETA.DIST`, `BETADIST`, `BETA.INV`, `BETAINV`, `GAMMA.DIST`, `GAMMADIST`, `GAMMA.INV`, `GAMMAINV`, `CHISQ.DIST`,
  `CHISQ.DIST.RT`, `CHIDIST`, `CHISQ.INV`, `CHISQ.INV.RT`, `CHIINV`, `F.DIST`, `F.DIST.RT`, `FDIST`, `F.INV`,
  `F.INV.RT`, `FINV`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `TDIST`, `T.INV`, `T.INV.2T`, `TINV`, and the tests
  `T.TEST`, `TTEST`, `F.TEST`, `FTEST`, `CHISQ.TEST`, `CHITEST`, `Z.TEST`, `ZTEST`, `CONFIDENCE.T`. Degrees of freedom
  are truncated, from 1 to 1E10; each tail is computed directly where it is the smaller, and each inverse is the
  root to the last bit, so that far tails and probabilities near 1 keep their digits; at large shapes, where logarithms of
  the gamma function cancel, Catherine Loader's saddle-point algorithm, DiDonato and Morris's expansion and Temme's uniform expansion
  take over. As in Excel, `CHISQ.INV.RT` and `CHIINV` at one degree of freedom invert the left tail at 1 - p (a p
  of at most 2^-54, about 5.55E-17, is `#NUM!`), an empty sample in a test is `#VALUE!` (`#DIV/0!` in `Z.TEST`), and an empty bound of
  the beta functions takes its default. The tests take ranges or arrays alike; `CHISQ.TEST` and a paired `T.TEST` pair
  their two arguments element by element in row-major order, whatever their shapes, when they hold as many elements
  (`#N/A` otherwise), and a paired `T.TEST` drops a pair with anything but a number on either side. Each function is within a relative tolerance of Excel from 1E-15 to 1E-12;
  110 rows are listed, 97 of them where Excel's result is the further from the true value (`QUIRKS.md`). Every one
  does bounded work on any input: a series or continued fraction stops at 20,000 terms (`#NUM!` past them) and an
  inverse is a bisection over the doubles' bit patterns, at most 64 evaluations; at extreme shapes, where Excel itself
  may calculate without end (seven formulas at a shape of 1.7E308), each gives its limit or `#NUM!`, never an error
  of its own.
- The complex-number functions, captured from Excel (capture `complex_family`, 1,229 rows, every one matching on
  the reference platform; 67 listed for others, where the math library can round a part's 15th digit the other way):
  `COMPLEX`, `IMREAL`, `IMAGINARY`, `IMABS`, `IMARGUMENT`, `IMCONJUGATE`, `IMSUM`, `IMSUB`, `IMPRODUCT`, `IMDIV`,
  `IMPOWER`, `IMSQRT`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMSIN`, `IMCOS`, `IMTAN`, `IMCOT`, `IMSEC`, `IMCSC`,
  `IMSINH`, `IMCOSH`, `IMSECH`, `IMCSCH`. A complex number is text such as `3+4i` or `-2.5-1.5j`, each part written
  with 15 significant digits, in digits below 1E21 and while they take at most 19 places after the point, else in
  the exponent form (`1E+21`, `1.23456789012345E-06`); `i` alone for 1, a part of 0 left out, spaces at either end
  dropped. Text that is no complex number is `#NUM!`; `i` and `j` in one calculation are `#NUM!` in `IMSUB` and
  `IMDIV` and `#VALUE!` in `IMSUM` and `IMPRODUCT`. The last digits are Excel's: `IMSQRT` and `IMPOWER` in polar form,
  a whole power by squaring and a negative one as a reciprocal (`IMPOWER(2,-0.5)` is 0.707106781186547), `IMLOG2`
  dividing by the double just below ln 2 (`IMLOG2(1E20)` is 66.4385618977473), `IMTAN` and `IMCOT` in the
  double-angle form. As in Excel, the trigonometric functions are `#NUM!` from a real part of 2^27 and the hyperbolic
  ones and `IMEXP` from an imaginary part of 2^27, but `IMCOT` of a real number from 2^27 is 0. An empty required
  argument is `#N/A`, an empty suffix is `i`, a later empty argument of `IMSUM` and `IMPRODUCT` is skipped, and
  Excel refuses a file holding a one-argument function called with its argument empty (`IMABS()`), as `set_formula`
  does (capture `empty_args`, 39 rows more).
- `MDETERM`, captured from Excel (capture `matrix_family`): elimination with partial pivoting, the first largest pivot,
  the pivots multiplied in order and signed by the swaps, bit for bit over integer, singular, Hilbert and random matrices
  up to 8 by 8; a zero pivot gives 0, an overflow `#NUM!`. Every element must be a number (`#VALUE!` for a text, a blank
  or a logical, the error for an error) and the matrix square.
- Closed-form finance, captured from Excel: `CUMIPMT`, `CUMPRINC`, `DB`, `DDB`, `SYD`, `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, `YIELDDISC`,
  `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `DOLLARDE`, `DOLLARFR`, `EFFECT`, `NOMINAL`, `FVSCHEDULE`, `ISPMT`, `MIRR`, `PDURATION`, `RRI`.
- Descriptive statistics and regression, captured from Excel: `AVEDEV`, `DEVSQ`, `GEOMEAN`, `HARMEAN`, `KURT`, `SKEW`, `SKEW.P`, `PEARSON`, `RSQ`, `SLOPE`,
  `INTERCEPT`, `STEYX`, `FORECAST`, `FORECAST.LINEAR`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `TRIMMEAN`, `STANDARDIZE`,
  `FISHER`, `FISHERINV`, `PHI`, `GAUSS`, `PERCENTRANK` and its `.INC` and `.EXC` forms, `PERCENTILE.EXC`, `QUARTILE.EXC`,
  `PROB`, `CONFIDENCE`, `CONFIDENCE.NORM`.
- Engineering, bases and bits, captured from Excel: the twelve conversions between `BIN`, `OCT`, `DEC` and `HEX`, `BITAND`, `BITOR`, `BITXOR`,
  `BITLSHIFT`, `BITRSHIFT`, `DELTA`, `GESTEP`.
- Database, captured from Excel: `DCOUNTA`, `DGET`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DVAR`, `DVARP`.
- Text, captured from Excel: `SEARCH`, `SUBSTITUTE`, `PROPER`, `CLEAN`, `T`, `UNICHAR`, `UNICODE`, `NUMBERVALUE`,
  `USDOLLAR`, `VALUETOTEXT`, `ARRAYTOTEXT`, `TEXTBEFORE`, `TEXTAFTER`, and `FINDB`, `SEARCHB`, `LEFTB`, `RIGHTB`, `MIDB`,
  `LENB` and `REPLACEB`, as they behave in an English language setting.
- Date and time, captured from Excel: `DAYS`, `ISOWEEKNUM`, `WEEKNUM`, `DATEDIF`.
- Logical and information, captured from Excel: `XOR`, `ISEVEN`, `ISODD`, `ISNONTEXT`, `ISREF`, `ISFORMULA`, `ERROR.TYPE`, `TYPE`,
  `SHEET`, `SHEETS`, `AREAS` and `HYPERLINK`, whose result is the text it shows and which follows nothing.
  `FORMULATEXT` does not show the `@` the formula bar adds to a legacy formula.
- Functions: `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS`, `MINIFS`, `LARGE`, `SMALL`, `PERCENTILE`,
  `PERCENTILE.INC`, `QUARTILE`, `QUARTILE.INC`, `MODE`, `MODE.SNGL`, `IFS`, `SWITCH`, `TEXTJOIN`, `CONCAT`,
  `XLOOKUP` and `XMATCH` (not the regular-expression match mode). Each is captured from Excel.

### Changed
- A function written in a file without the prefix Excel gives it (`XLOOKUP` for `_xlfn.XLOOKUP`, as openpyxl writes what it
  is given) is still a name Excel does not know, `#NAME?`; the report now says so and names the prefix:
  `XLOOKUP written without Excel's file prefix (_xlfn.): Excel shows #NAME?`. The README shows how to write these names
  with openpyxl.
- The database functions read a range's non-blank cells, not every cell, so they are computed over whole columns and
  sheets (one `DSUM` over ten whole columns of a small sheet took 1.9 s in 0.1.0, and now takes under 0.01 s), and
  `DCOUNT` passes over an error in its field, as Excel does (capture `database_family`).
- A cell naming a function not implemented keeps its cached value in a full recalculation too, as it
  did when cached values were trusted, and what depends on it is computed from that, not `#NAME?`.
  `Workbook.value` gives the kept value. Without a cached value it is `#NAME?`, as before.
- Evaluation lists fewer precedents (about 10% faster on the benchmark, and a workbook of whole-
  column references from 445 s to about 12 s), and writing values alone skips the code that inserts
  cells (about 7% faster).
- `MATCH`, `VLOOKUP`, `HLOOKUP` and `LOOKUP` over a whole column read its non-blank cells, not its
  million rows: a workbook of 31,912 such lookups went from more than 15 minutes to under 3 s.
- Requires xlformat 0.3 or later (`xlformat>=0.3,<1`): `TEXT` is xlformat's `text_function`,
  which does what `TEXT` does differently from a cell's display (a blank is 0, the empty format,
  a format Excel refuses, a value the format cannot show).

### Fixed
- `LINEST` with several regressors gave `#REF!`, and a computed criterion in a database function (a formula under a
  name the database lacks) matched no record, each with nothing reported. Neither is implemented: both are now
  reported (`Report.unsupported`, `uncomputed`) and keep the value the file holds.
- `INDEX` with a row index of 0 and a column index over a single column or row was `#VALUE!`; it is that column
  (`INDEX(Z1:Z4,0,1)` is Z1:Z4). A column index of 0 given over a single row or column is a row index and a column
  index as over any range (`INDEX(Z1:AB1,1,0)` is the row, `INDEX(Z1:AB1,2,0)` `#REF!`), where a column index left out
  counts along the line (`INDEX(Z1:AB1,2)` is AA1) (capture `dyn_index`).
- A number literal Excel refuses in a file formula, from `1E+308` up (the largest Excel takes is 9.99999999999999E+307) or
  below `1E-309`, was computed; the formula keeps the value it holds and is in `Report.refused`, as Excel refuses the file
  (capture `number_literals`).
- `A1#` of a dynamic array that cannot spill was the `#SPILL!` error; it is the anchor cell alone, which holds `#SPILL!`,
  so `ROWS(A1#)` is 1 and `SUM(A1#)` is `#SPILL!`, as in Excel (capture `dyn_sequence`).
- `VDB` with a fractional start or end period gave values far from Excel's (`VDB(78714.55552,0,15,14.43,15,1.5)` was 1,509.41
  where Excel gives 2,648.73). Without the switch to straight line, each period's depreciation is taken in proportion to the
  part of it the span covers; with it, the value left at a fractional start comes from periods aligned to that start, the
  fractional part first, and a straight-line period is capped after its part is taken, a declining-balance one before
  (capture `finance`: a sweep of fractional periods and 137 rows around the switch on two assets). 75 rows differ in their
  last bits.
- `XIRR` gave `#VALUE!` for values holding a blank or a number as text; a blank is 0 and the text is read as its number, as
  in Excel, while other text and a logical stay `#VALUE!` (capture `iterative`: `IRR`, `NPV`, `MIRR` and `XIRR` over flows
  holding an error, a text or a blank, where `IRR` gives `#VALUE!` for any error and the others give the error).
- A cell whose formula refers to another workbook (`[1]Sheet1!A1`, `[1]!Rate`) or across sheets (`SUM(S1:S3!A1)`), which
  is not computed, held `#NAME?` in a full recalculation, so `Workbook.value` and what was computed from it, an iterated
  loop included, disagreed with the written file, which kept the file's values. It keeps the value the file holds, as a
  cell calling a function not implemented does, and is named in `Report.from_kept` with what is computed from it, no longer
  in `Report.uncomputed`; it is still reported under `external or 3-D reference`, and the written file keeps the values it
  kept before. Without a cached value it is `#NAME?` and uncomputed, as before.
- A name qualified by the workbook itself, `[0]!Rate` as Excel writes it, gave `#REF!`: it is the workbook-level name, from any
  sheet, even one with a sheet-level name of its own (capture `workbook_name`). One qualified by another workbook (`[1]!Rate`)
  is reported as an external reference and keeps the value the file holds, as a cell reference into another workbook did.
- `INDEX` takes its fourth argument, the area: with one area, 1 is that area, a number below 1 is `#VALUE!` and above it
  `#REF!`, as in Excel (capture `functions`). It was `#VALUE!` for every area.
- A database function given an error, such as a name defined as `#REF!`, gave `#VALUE!`; the error is the result, the first
  in argument order (database, field, criteria), as in Excel. A file whose formula gives one a database that is no reference
  (`DSUM(1,"a",A1:A2)`, or an error other than `#REF!`) keeps the value it holds, in `Report.refused`, since Excel refuses
  the file (capture `database_family`).
- **An empty argument gave a wrong value with no report.** What it does differs by function, and each now follows a generated
  capture over every implemented function (`empty_args`): `AVERAGE(1,,3)` is 1.33, not 2, and `AND(1,,3)` is FALSE, not TRUE;
  `TEXTBEFORE("a-b","-",)` and `TEXTAFTER("abc","z",,,,"none")` take the default of what is empty, as `DEC2BIN(5,)`, `WEEKNUM(d,)` and
  `PERCENTRANK(r,3,)` do; `EDATE(d,)`, `MROUND(5,)` and other older functions are `#N/A`, and `LOOKUP(10,r,)` is `#VALUE!`. A file with a
  formula Excel refuses for an empty argument, such as `ABS()` or `SUMIF(r,10,)`, keeps the value it holds, in `Report.refused`.
- `RIGHT` with a count past the text's length but less than twice it gave too little: `RIGHT("ab",3)` was `b`.
- `LEN`, `MID`, `FIND` and `REPLACE` count a character outside the first plane, such as an emoji, as two, as Excel does:
  `LEN("😀")` is 2 and `FIND("b","a😀b")` is 4; `MID` can cut one in two (capture `text_family`).
- `DOLLAR` of a number whose result is longer than 255 characters is `#VALUE!`.
- **A workbook with iterative calculation on lost its values.** Version 0.1.0 treats a deliberate
  loop, such as circular interest in a financial model, as a circular reference with iteration
  off, so `recalculate` replaced the values Excel had iterated to, on the loop and on every cell
  depending on it, with the empty text, in the source file itself unless a destination was given,
  and reported them only as `circular`. This happened with `full=True`, in a file with
  `fullCalcOnLoad` set (openpyxl sets it on every file), and on the second `recalculate` of any such
  file, since the first writes that flag. These cells are now iterated as Excel iterates them (see
  Added) and are not in `Report.circular`. A file already run through 0.1.0 has lost those values
  until Excel calculates it again.
- **A circular reference with iteration off lost its values too.** A file holding values for cells on a
  loop, or depending on one, had them replaced with the empty text, whenever those cells were
  evaluated: the same paths as above. The rule came from captures of files with no cached values. Excel
  keeps the values, on opening, with `fullCalcOnLoad`, after a full recalculation and after saving
  (capture `circular_cached`), and so does the package; a cell with no value is still the empty text,
  and one set through the API is 0, as Excel gives. They stay in `Report.circular`.
- `VLOOKUP`, `HLOOKUP` and `LOOKUP` that find a blank cell give a blank, not 0, so `ISBLANK` of one is
  TRUE, `&""` is empty and `=""` is TRUE; as a cell's value it is still 0 (capture `criteria`).
- `SUBTOTAL` reads hidden rows: 101 to 111 leave out every hidden row, and 1 to 11 do too when a filter is
  hiding rows on a sheet the call names, as Excel does (capture `hidden_rows`). All counted every row.
- A name or reference to a block (several rows and columns) where one cell is meant takes the cell in the
  formula's row and column, on its sheet or another (capture `names`). It was `#VALUE!`.
- The intersection of two single cells works: `A1 A1` is that cell and `A1 A2` is `#NULL!`; both were
  `#VALUE!` (capture `criteria`).
- A blank cell as the criterion of `COUNTIF`, `SUMIF`, `AVERAGEIF`, `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`,
  `MAXIFS` and `MINIFS` matched blank cells; it is 0, as in Excel (capture `criteria`):
  `COUNTIF(T1:T9000,A5)` with `A5` empty gave the number of blank cells, and `0` is the answer when no
  cell holds 0.
- A defined name for one cell gave that cell's value, not a reference, so `OFFSET(Name,1,0)`,
  `SUMIF(OFFSET(Name,1,0),">0")`, `ROW(Name)`, `Name:OFFSET(...)` and ranges defined through such a name
  (`Sheet!$C$2:Name`) were `#VALUE!` or `#REF!` (capture `names`). An error in the range operator is now
  that error, not `#VALUE!`, and `ROW` of a name for a value is `#VALUE!`.
- A loop of references through a branch not taken was called circular, depending on the order of
  its cells: `A1` as `=IF(TRUE,1,B1)` and `B1` as `=A1+1` were both empty, and are 1 and 2 (capture
  `static_cycle`). Only references that evaluation follows make a cycle.
- An exact lookup over its own column was called circular wherever the formula sat. `MATCH`,
  `VLOOKUP`, `HLOOKUP`, `XLOOKUP` and `XMATCH` stop at their match, as Excel does (capture
  `index_range`): a formula below the match is computed, and only one that reads past itself is
  circular.
- A union of ranges as an argument gave a wrong value with no report: `SUM((A1,B2))` and
  `LARGE((A1,B2),1)` were `#VALUE!`, `COUNT((A1,B2))` was 0. Unions are not implemented; such a
  formula now keeps the value the file holds and is reported.
- Text no longer compares in code-point order, so `"a"<"~"` is FALSE, as in Excel, for the operators,
  criteria such as `">=a"`, and sorted lookups. Captured on Excel for Mac: every pair of 39 ASCII
  characters and 24 pairs of words. Marks and symbols sort before digits and letters, and accents
  after their base letter. Other characters are approximated (`QUIRKS.md`).
- A formula whose result is an array of references (`INDEX(r,{1;2})`, `OFFSET(A1,{0;1},0)`) stored a
  reference object as its value: the writer left the file's old cached value in place, and the
  report did not say. It now gives Excel's value. A function given such an array, which is not
  implemented, gave a wrong value (`N(OFFSET(...))` was 0); the formula now keeps the value the
  file holds and is reported.
- `ROW` and `COLUMN` of a range make an array in an array context, as Excel does: `ROW(A1:A4)` over
  a legacy array fills 1, 2, 3, 4, not 1, 1, 1, 1, and `SUMPRODUCT(ROW(A1:A4))` is 10, not 1.
- A range or array as a criterion (`COUNTIF`, `SUMIF`, `COUNTIFS`, `SUMIFS`) or a lookup key (`MATCH`,
  `VLOOKUP`, `HLOOKUP`) is taken element by element where Excel takes it so:
  `SUMPRODUCT(1/COUNTIF(A1:A4,A1:A4))` counts distinct values, and was `#DIV/0!`.
- `INDEX(A1:A4,0)` is the whole range, where it was `#VALUE!`, and `ROW` or `COLUMN` of a union is
  `#REF!`.
- `SUMIF` with a sum range that runs past the sheet's edge read cells from the next row; it stops
  at the edge, as Excel does.
- Writing an evaluated array formula took time quadratic in its rows and about 1.5 KB per cell;
  a declared array costs about 180 bytes a cell from reading to writing, and one over ten full
  columns takes about 18 s and 1.8 GiB.
- `TEXT` with a format holding `b` reads it as the Buddhist-era year (`TEXT(12.5,"abc")` is
  `a43c`), and `TEXT(x,"General")` with a three-digit exponent keeps what fits 11 characters
  (`2.2251E-308`), as Excel does (xlformat 0.3); both were known deviations.
- `TEXT(1,"""#""")`, a format of a quoted `#` alone, gave `#VALUE!` where Excel gives `#`
  (`-#` for -1): any result made only of `#` was taken for a run Excel shows when a value does
  not fit.
- A part that is not well-formed XML (a worksheet or the shared strings) raised expat's
  `ExpatError`; it is a `PackageError`, as documented. So do damaged data and false sizes
  (`zipfile.BadZipFile`, `zlib.error`), a row number off the sheet (`OverflowError`), a number,
  shared string or shared-formula index that is not one (`ValueError`, `IndexError`), and a
  sheet scope (`localSheetId`) that is not a number.
- Numbers in `<v>` are read as Excel reads them (capture `value_forms`): `nan`, `INF`,
  `Infinity`, `1_000`, `+5` and `0x10`, which Python reads and Excel refuses, make the file a
  `PackageError`; a number too large for a double is `#NULL!`; a negative shared-string index
  no longer reads the last string. Calculation settings that are not numbers are ignored.

### Security
- A small file could make the engine allocate without bound: a legacy array formula declared
  over the whole sheet, or `SUMPRODUCT(D!A:XFD*1)` over a sheet of two cells, made arrays of 17
  billion cells. See `max_array_cells` above.
- `SUMIFS` and `COUNTIFS` listed every position of their ranges before testing a criterion, so a
  small file with `SUMIFS(D!A:XFD,D!A:XFD,">0")` used memory without bound, past any limit. They
  now walk a range's non-blank cells; so does `SUMIF`, which refused such a range when blank cells matched. Over
  whole sheets, capture `array_functions` holds Excel's value for 9 formulas of these three and `COUNTIF`, and each
  matches.
- In 0.1.0 `MATCH`, `VLOOKUP`, `HLOOKUP` and `LOOKUP` read every row of a whole column, so a crafted workbook of such
  lookups could keep `recalculate` busy for hours; they now read its non-blank cells (figures under Changed).
- In 0.1.0 the database functions read every cell of their range, so a crafted workbook of them over whole columns
  could keep `recalculate` busy for hours, at about a second or more a formula; they now read its non-blank cells (figures under
  Changed).
- The refusal of a DTD in a package part could be bypassed: it matched the prolog's bytes, so a
  `<!DOCTYPE>` after a long comment (200 KB) or processing instruction (900 KB), in UTF-16, or in
  a worksheet part whose name does not end in `.xml` (`data.bin`) was accepted. expat now reads
  each part's prolog with a handler that refuses a doctype declaration and stops at the first
  element, for every part read, whatever its name. An entity expansion that got through was
  stopped only by expat's amplification limit, a ratio that depends on expat's version.
- A part stated in the archive as smaller than it is was read cut short, silently when its CRC
  matched the shorter part; bytes hidden past a part's stated size were ignored. A part must now
  inflate to exactly its stated size and CRC. Encrypted parts and compression methods other than
  stored and deflated (bzip2 and LZMA were read) are refused, as Excel refuses them.
- A cell reference to a column past XFD gave a key that collided with another cell; the cell is
  placed by position, as Excel places it. A row number off the sheet, which was stored at a negative row or raised
  `OverflowError`, and a row holding more cells than the sheet has columns are refused (`PackageError`).

## [0.1.0] - 2026-11-02

First release.

### Added
- **Recalculating a file.** `recalculate(source, destination=None, ...)` evaluates a
  workbook's formulas and writes the results into the file as its cached values, in place and
  atomically or to another file, so pandas, openpyxl's data-only mode and other readers see
  values. Every part of the file that does not change is copied byte for byte, compressed data
  included; a sheet is patched by a streaming scan that replaces only the `t` attribute and
  `<v>` element of formula cells whose value changed. By default the file asks Excel to
  recalculate when it opens it (`full_calc_on_load`). A million-row workbook written by
  openpyxl (3 million formulas) is read, computed and written in about 50 seconds on an Apple M4
  Pro.
- **Working with a workbook.** `load(source)` returns a `Workbook`: `value`, `values` and
  `formula` read cells, evaluating only what is stale; `set` stores a constant (always, unlike
  openpyxl's assignment) and `set_formula` a formula as the formula bar takes it
  (`FormulaError` for what Excel refuses); `recalculate` evaluates; `save` writes the changed
  cells and the current values surgically. Formulas set through the API are written as Excel
  writes them in a file (`_xlfn.` prefixes, the dynamic-array marker exactly when Excel sets
  it), constants as Excel reads them, new cells and rows in order; the calculation chain is
  removed when a formula is.
- **Report.** `Report` lists what a recalculation could not do: unsupported functions and
  features, uncomputed cells (which keep the values the file holds), circular references,
  formulas Excel refuses in a file, and internal errors, each contained to its cell. Cells are
  named as `CellRef(sheet, row, col)`, whose `str()` is the address as Excel writes it.
- **Excel's value model.** Error values (`ErrorValue`, not a `str`), blanks, coercion and
  comparison across kinds, number-to-text and text-to-number conversion with 15 significant
  digits, number literals read from their first 15 digits, the 1900 and 1904 date systems, and
  four quirks that can be turned off (`Quirks`: `leap_year_1900`, `fifteen_digit_precision`,
  `comparison_rounding`, `cancellation_snapping`).
- **Arrays and references.** Array constants and arithmetic with broadcasting, implicit
  intersection in legacy formulas, legacy array formulas, dynamic arrays that spill (`#SPILL!`
  when blocked, `A1#`, `@`); `OFFSET`, `INDIRECT`, `CELL` and `INDEX` returning a reference,
  with dependencies found during evaluation and volatility as in Excel; circular references
  left uncalculated, as Excel leaves them with iteration off; `IF`, `IFERROR`, `IFNA` and
  `CHOOSE` evaluate only the branch they take.
- **Functions.** 156 of Excel's functions, every one of the hundred most used in a census of
  real workbooks: math and rounding (`ROUNDUP` as Excel computes it), statistics, logic, text
  (`TEXT` through xlformat, `DOLLAR`, `FIXED`), dates and working days, lookup and reference,
  financial and bond functions, database functions. The documentation's coverage matrix lists
  every Excel function with its status and evidence.
- **Captures.** 12,731 formulas computed by Excel 16 for Mac and compared with the package's
  results: 12,608 match, bit for bit or within a tolerance declared per function (a few units in
  the last place; a relative 1E-9 for the iterative `IRR`, `XIRR`, `RATE` and `YIELD`), 121
  known deviations
  listed with their reasons in `QUIRKS.md`, and 2 not evaluated (they call `XLOOKUP`, not
  implemented yet).
- **Speed and memory.** Formulas of the same relative shape share one compiled function;
  dependents come from the templates' geometry, not per-cell edges, so changing one cell of a
  million-row model finds what it affects in under a millisecond; the cell store keeps rows and
  template ids in typed arrays. Three million formulas evaluate in about 14 seconds on an Apple
  M4 Pro.
- **Reading.** An xlsx reader in the standard library only: one streaming pass gives every
  cell's formula and cached value, with shared and array formulas, defined names, tables and
  calculation settings; archive limits (`ReadLimits`, `LimitError`) and a refusal of DTDs
  protect against hostile files; `PackageError` for a file that is not a readable package.

[Unreleased]: https://github.com/sheetmill/xlrecalc/compare/v0.16.0...HEAD
[0.16.0]: https://github.com/sheetmill/xlrecalc/compare/v0.15.0...v0.16.0
[0.15.0]: https://github.com/sheetmill/xlrecalc/compare/v0.14.0...v0.15.0
[0.14.0]: https://github.com/sheetmill/xlrecalc/compare/v0.13.0...v0.14.0
[0.13.0]: https://github.com/sheetmill/xlrecalc/compare/v0.12.0...v0.13.0
[0.12.0]: https://github.com/sheetmill/xlrecalc/compare/v0.11.0...v0.12.0
[0.11.0]: https://github.com/sheetmill/xlrecalc/compare/v0.10.1...v0.11.0
[0.10.1]: https://github.com/sheetmill/xlrecalc/compare/v0.10.0...v0.10.1
[0.10.0]: https://github.com/sheetmill/xlrecalc/compare/v0.9.0...v0.10.0
[0.9.0]: https://github.com/sheetmill/xlrecalc/compare/v0.8.1...v0.9.0
[0.8.1]: https://github.com/sheetmill/xlrecalc/compare/v0.8.0...v0.8.1
[0.8.0]: https://github.com/sheetmill/xlrecalc/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/sheetmill/xlrecalc/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/sheetmill/xlrecalc/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/sheetmill/xlrecalc/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/sheetmill/xlrecalc/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/sheetmill/xlrecalc/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/sheetmill/xlrecalc/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/sheetmill/xlrecalc/releases/tag/v0.1.0
