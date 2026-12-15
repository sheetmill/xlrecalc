# Structural edits

`xlrecalc.structure` makes structural edits as Excel makes them, on a workbook's parts: inserting
and deleting rows and columns (whole, or cells shifted across part of a sheet), copying and
moving ranges, renaming, deleting and copying sheets, converting a table to a range and renaming a
table or one of its columns. It is for a program that reads and writes a workbook's parts itself: each
function takes a part's XML and returns its new XML, and nothing here opens or writes a file.

```python
from xlrecalc import structure
from xlrecalc.structure import Edit

edit = Edit.insert_rows("Data", 8, count=2)          # two rows before row 8
if structure.refusal(edit, sheet_xml, tables, pivots) is None:
    made, cells = structure.effective_edit(edit, tables)
    for name, xml in worksheets.items():
        here = name == "Data"
        worksheets[name] = structure.edit_sheet(
            xml, made, sheet=name, edited=here, cells=cells if here else None
        )
    tables = [structure.edit_table(xml, made) for xml in tables]   # None: the table goes
    workbook_xml = structure.edit_workbook(workbook_xml, made)
```

## Refusal codes

`refusal` returns a `Refusal` whose `code` says what Excel would not do. A code starting `rows.`
or `columns.` refuses rows or columns inserted or deleted, one starting `cells.` cells shifted
across part of the sheet:

| code | refused |
|---|---|
| `rows.legacy_array` | through part of a legacy array formula |
| `rows.off_grid` | pushing cells with content past the last row or column |
| `rows.auto_filter` | through the sheet's auto filter |
| `rows.pivot_table` | through a pivot table, or taking a whole one |
| `rows.table_header` | a deletion through a table's header but not the whole table |
| `rows.table` | partly outside a table |
| `columns.legacy_array` | through part of a legacy array formula |
| `columns.off_grid` | pushing cells with content past the last row or column |
| `columns.auto_filter` | through the sheet's auto filter |
| `columns.pivot_table` | through a pivot table, or taking a whole one |
| `columns.table_header` | a deletion through a table's header but not the whole table |
| `columns.table` | partly outside a table |
| `cells.legacy_array` | through part of a legacy array formula |
| `cells.off_grid` | pushing cells with content past the last row or column |
| `cells.auto_filter` | through the sheet's auto filter |
| `cells.pivot_table` | through a pivot table, or taking a whole one |
| `cells.table_header` | a deletion through a table's header but not the whole table |
| `cells.table` | partly outside a table |
| `range.merged` | a copy onto, or a move of, part of a merge |
| `range.legacy_array` | a copy onto, or a move of, part of a legacy array |
| `range.off_grid` | a copy's or move's target past the grid |
| `copy.table` | a copied block holding a table, or a copied sheet with tables |
| `copy.table_growth` | a paste onto or beside a table, which Excel grows |
| `copy.pivot_table` | a copied sheet with pivot tables |
| `copy.threaded_comments` | a thread copied, or moved to another sheet |
| `copy.hyperlink` | a linked hyperlink going to another sheet |
| `copy.drawing` | a drawing going to another sheet |
| `copy.conditional_format` | a rule left reading another sheet |
| `sort.merged` | a merge meeting the sorted range |
| `sort.array` | an array formula in the sorted range |
| `table.name_invalid` | a table's new name Excel does not take |
| `table.name_taken` | a table's new name already taken |
| `table.column_taken` | a column's new name another column has |
| `table.column_empty` | a column's new name empty |

```{eval-rst}
.. automodule:: xlrecalc.structure
   :no-members:

.. autoclass:: xlrecalc.structure.Edit
   :members: insert_rows, delete_rows, insert_columns, delete_columns, copy_range, move_range,
      rename_sheet, delete_sheet, copy_sheet, convert_to_range, rename_table, rename_table_column,
      sort

.. autoclass:: xlrecalc.structure.Refusal

.. autofunction:: xlrecalc.structure.refusal

.. autofunction:: xlrecalc.structure.effective_edit

.. autofunction:: xlrecalc.structure.fill_table_column

.. autofunction:: xlrecalc.structure.qualify

.. autofunction:: xlrecalc.structure.edit_sheet

.. autofunction:: xlrecalc.structure.edit_table

.. autofunction:: xlrecalc.structure.edit_workbook

.. autofunction:: xlrecalc.structure.edit_notes

.. autofunction:: xlrecalc.structure.edit_note_shapes

.. autofunction:: xlrecalc.structure.edit_threaded_comments

.. autofunction:: xlrecalc.structure.edit_control_properties

.. autofunction:: xlrecalc.structure.sheet_sizes

.. autoclass:: xlrecalc.structure.Sizes

.. autofunction:: xlrecalc.structure.edit_drawing

.. autofunction:: xlrecalc.structure.edit_chart

.. autofunction:: xlrecalc.structure.edit_pivot_table

.. autofunction:: xlrecalc.structure.edit_pivot_cache

.. autofunction:: xlrecalc.structure.move
```
