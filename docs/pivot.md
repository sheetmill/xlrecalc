# Pivot tables

`xlrecalc.pivot.compute` gives what Excel shows in a pivot table: the items of each field in their
order, the rows and columns, and the value in every cell. It is for programs that refresh or make
pivot tables in a file, or that need a pivot table's figures without Excel. It computes and nothing
else: `recalculate` and `load` leave a workbook's pivot tables as they are, and `compute` neither
reads a table's definition from a file nor writes one.

## A new pivot table

The source is a mapping from each column's header to its values, one per record: numbers as
`float`, texts, `datetime` for dates, `bool`, `xlrecalc.ErrorValue`, and `None` for a blank.
`order="build"` gives the table as Excel first makes it:

```python
>>> import datetime as dt
>>> from xlrecalc import pivot
>>> sales = {
...     "Region": ["East", "West", "East", "West", "North"],
...     "Item": ["Tea", "Tea", "Coffee", "Coffee", "Tea"],
...     "Date": [dt.datetime(2026, 1, 5), dt.datetime(2026, 1, 20), dt.datetime(2026, 2, 3),
...              dt.datetime(2026, 2, 14), dt.datetime(2026, 3, 1)],
...     "Amount": [10.0, 20.0, 5.0, 40.0, 7.0],
... }
>>> table = pivot.compute(
...     sales, rows=["Region"], columns=["Item"], values=[("Amount", "sum")], order="build")
>>> [item.value for item in table.items["Region"]]
['East', 'North', 'West']
>>> table.row_lines[0]
Line(members=(0,), kind='item', function=None)
```

A `Line` is a row or a column of the table. Its `members` are positions in the fields' items,
outermost field first; its `kind` is `"item"`, `"subtotal"` or, for the grand total, `"grand"`.
`values` gives each cell by its row line, its column line and its data field, counted from 0: `None`
for an empty cell, and a `KeyError` for a place outside the table. Looping over `values` gives only
the cells with a value. This prints a table of one row field:

```python
>>> def show(table, field):
...     for i, line in enumerate(table.row_lines):
...         name = "Grand Total" if line.kind == "grand" else (
...             table.items[field][line.members[0]].value)
...         print(name, [table.values[i, j, 0] for j in range(len(table.column_lines))])
>>> show(table, "Region")  # Coffee, Tea, Grand Total
East [5.0, 10.0, 15.0]
North [None, 7.0, 7.0]
West [40.0, 20.0, 60.0]
Grand Total [45.0, 37.0, 82.0]
```

## A refresh

Excel does not sort a table again when it refreshes it: items keep their places, new ones come
last, and an item no record has any more stays in the field, marked missing, with no line. So a
refresh, the default, needs the items the table holds, and the *shared items* (each field's distinct
values, as the pivot table's cache in the file lists them) that they point at. Here the record of
North becomes one of South:

```python
>>> sales["Region"][4] = "South"
>>> refreshed = pivot.compute(
...     sales, rows=["Region"], columns=["Item"], values=[("Amount", "sum")],
...     items=table.items, shared_items=table.shared_items)
>>> show(refreshed, "Region")
East [5.0, 10.0, 15.0]
West [40.0, 20.0, 60.0]
South [None, 7.0, 7.0]
Grand Total [45.0, 37.0, 82.0]
>>> [(item.value, item.missing) for item in refreshed.items["Region"]]
[('East', False), ('North', True), ('West', False), ('South', False)]
```

A field given no items, one new to the table for instance, comes sorted, as in a new table. An
`Item` also says whether it is hidden, collapsed (`show_details=False`) or renamed (`caption`). A
refresh keeps all three. A new item beside a hidden one is hidden too, unless the field's
`include_new_items` is on, Excel's "Include new items in manual filter".

A field left out of `items` is not the same as one given `[]`. Leave out a field just put on the
table: its items come sorted, as Excel sorts them then. Give `[]` for a field whose file lists no
items, as a program writes a pivot table it does not compute: they come as the source first shows
them, as in Excel's first refresh.

## Field settings: sorting, filters, groups

`fields` gives a field its settings, a `Field`. One sorted by the first data field's values, largest
first, and filtered to its two largest items, shown as percentages of the grand total:

```python
>>> share = pivot.compute(
...     sales, rows=["Region"], order="build",
...     values=[pivot.DataField("Amount", show_as="percent_of_grand_total")],
...     fields={"Region": pivot.Field(sort="descending", sort_by=0, filters=[
...         pivot.Filter("value_top_items", 2, data_field=0)])})
>>> show(share, "Region")
West [0.8]
East [0.2]
Grand Total [1.0]
```

The total is that of the items shown, as in Excel. A field can group its values, dates by month here;
`groups` gives every group's text and the bounds Excel chooses:

```python
>>> months = pivot.compute(
...     sales, rows=["Date"], values=[("Amount", "sum")], order="build",
...     fields={"Date": pivot.Field(grouping=pivot.Grouping("Date", "months"))})
>>> show(months, "Date")
Jan [30.0]
Feb [45.0]
Mar [7.0]
Grand Total [82.0]
>>> months.groups["Date"].items[:3]
('<1/5/2026', 'Jan', 'Feb')
```

## Calculated fields and items

A calculated field is a formula over the other fields' sums; a calculated item, over other items of
its own field. A grand total adds a calculated item to the items it is made of, as Excel's does:

```python
>>> calculated = pivot.compute(
...     sales, rows=["Region"], values=[("Half", "sum")], order="build",
...     calculated_fields={"Half": "Amount/2"},
...     calculated_items=[pivot.CalculatedItem("Region", "Coasts", "East+West")])
>>> show(calculated, "Region")
East [7.5]
South [3.5]
West [30.0]
Coasts [37.5]
Grand Total [78.5]
```

## Slicers and timelines

A slicer hides the items it does not choose: `Item(..., hidden=True)`, with
`Field(hidden_by_slicer=True)` for the field, in the table or off it. The file does not say so on the
field itself, so a caller reading one sets it for every field that a slicer or a timeline filters. It
tells two things apart. Off the table, Excel goes by slicers alone, and what a person hid before the
field left the table leaves nothing out. In the table, when a refresh takes away everything that was
shown, Excel shows every item for a slicer, and the first alone for items hidden by hand. A field of
groups that is not in the table, such as `Years`, needs its grouping in `fields` too.

## What it does not compute

Where Excel's result is not known, `compute` raises `xlrecalc.UnsupportedError`, whose text names the
setting, rather than give a figure that may be wrong:

- a value filter on a field placed after the values field on its axis;
- percent or sum Top 10 filters where an item's total is 0 or, for percent, the field's total is 0 or
  less; a value filter where a total is an error;
- label filters on dates or numbers whose format names months or days in a language other than
  English, and, for Excel for Mac, comparisons of texts that two different symbols decide;
- values shown relative to a column field with subtotals beside two or more data fields; percent of the
  parent row or column total on the innermost field's subtotals by function;
- a new table with a field grouped by hand, groups by hand over ranges or periods, and some filters on
  fields grouped by hand;
- sorting names of two of Excel's lists in one field (`Mon` beside `Jan`);
- a months field's item whose text is no month's name under the settings given, as in a file saved under
  other regional settings, unless `shared_items` holds the field's texts or the items carry their places
  (`Item.shared`), as those read from a file do;
- calculated items on a field grouped by ranges or periods, and a few rarer shapes of their formulas;
- a table of more than 10,000,000 cells where every cell holds a value: calculated fields, calculated
  items, and values shown as a percent or a difference. Other tables are computed however wide, as
  `PivotResult.values` stores no empty cell.

It also refuses, rather than ignore, what it cannot apply: the items or settings of a field that is
neither a column of the source nor given its grouping, such as the years a slicer chooses where
`fields` says nothing of `Years`.

It refuses what Excel refuses, such as a filter on a page field, or an average beside a
calculated item. Distinct Count and pivot tables on the data model, on an external source or on
several ranges are out of its reach.

Excel itself goes wrong in two places, and `compute` gives the figures Excel shows:

- in some tables with two data fields or more, subtotals by function show 0 or `#DIV/0!` in the Grand
  Total column. `quirks=xlrecalc.Quirks(pivot_wrong_subtotals=False)` gives the right ones
  ([Quirks](quirks.md), `pivot_wrong_subtotals`);
- beside a Max, a Min or a Product, the grand totals of a Count leave out the rows whose counted
  values are all texts, so a count of names beside a maximum has an empty Grand Total, although each
  row's own count is right. `quirks=xlrecalc.Quirks(pivot_incomplete_totals=False)` counts every
  record ([Quirks](quirks.md), `pivot_incomplete_totals`).

## Files

Names of functions, filters and settings are those of Excel's menus, in snake case. A file has its own
(`countNums`, `captionBeginsWith`), and a program reading one finds them in `FILE_DATA_FUNCTIONS`,
`FILE_SUBTOTALS`, `FILE_SHOW_AS` and `FILE_FILTER_KINDS`. The file also names the two grand totals the
other way round from Excel's menus, which `compute` follows: the file's `rowGrandTotals` is
`grand_totals_for_columns`. Each class below gives, in parentheses, the file's attribute for a setting.

## Reference

```{eval-rst}
.. autofunction:: xlrecalc.pivot.compute

.. autoclass:: xlrecalc.pivot.PivotResult

.. autoclass:: xlrecalc.pivot.Line

.. autoclass:: xlrecalc.pivot.Item

.. autoclass:: xlrecalc.pivot.Field

.. autoclass:: xlrecalc.pivot.DataField

.. autoclass:: xlrecalc.pivot.Filter

.. autoclass:: xlrecalc.pivot.Grouping

.. autoclass:: xlrecalc.pivot.GroupResult

.. autoclass:: xlrecalc.pivot.CalculatedItem

.. autodata:: xlrecalc.pivot.FilterKind
   :no-value:

.. autodata:: xlrecalc.pivot.ShowAs

.. autodata:: xlrecalc.pivot.SummaryFunction
   :no-value:

.. autodata:: xlrecalc.pivot.ALL_ITEMS

.. autodata:: xlrecalc.pivot.FILE_DATA_FUNCTIONS
   :no-value:

.. autodata:: xlrecalc.pivot.FILE_SUBTOTALS
   :no-value:

.. autodata:: xlrecalc.pivot.FILE_SHOW_AS
   :no-value:

.. autodata:: xlrecalc.pivot.FILE_FILTER_KINDS
   :no-value:
```

## Excel's rules in detail

This is the text the reference above calls the module docstring.

```{eval-rst}
.. automodule:: xlrecalc.pivot
   :no-members:
   :no-index:
```
