"""What Excel shows in a pivot table: its items, its lines and its values, computed from the source.

:func:`compute` takes the source range as columns of values, the pivot table's fields and their
settings, and gives what Excel's own refresh of that table gives: each field's items in order, the
rows and the columns, and the value of every cell. With ``order="build"`` it gives a new table as
Excel first builds it. It computes numbers and orders only: it reads and writes no file, so finding
the table's definition in a workbook, and writing the result back, are the caller's.

It covers the pivot tables made from one range of a workbook: row, column and page fields; Excel's
eleven summary functions, shown as they are or as another value (percent of a total, running totals,
ranks and the rest of Show Values As); compact, outline and tabular form; subtotals and grand
totals; sorting; hidden, renamed and collapsed items; label, value, Top 10 and date filters, slicers
and timelines; groups by ranges, by periods and by hand; calculated fields and items. Where Excel's
result is not known, :class:`~xlrecalc.UnsupportedError` is raised rather than a figure that may be
wrong (one rare subtotal is given and named in ``PivotResult.unverified``). Distinct Count and
the other functions of the data model are not computed, and a setting of the table that ``compute``
has no argument for is the caller's to look for in its definition.

The words: a *shared item* is a distinct value of a field, as the pivot table's cache in the file
lists them; an *item* is a shared item in its place in a field, with its settings (hidden,
collapsed, renamed); a *missing* item is one no record has any more; a *line* is a row or a column
of the table; *Σ Values* is the field Excel adds for the data fields when there are two or more; a
*record* is a row of the source.

**The rules.** What follows is how Excel behaves, rule by rule, for who needs to know why a table
looks as it does. Each comes from tables Excel for Windows and Excel for Mac refreshed or built,
which agree unless a rule says otherwise; a name such as ``pivot_filter`` is that of the capture
showing it, in ``tests/captures/`` (the others are xlio's, kept in
``tests/captures/xlio_pivot_lines.json``).

- **Item identity.** Values are one item when they are of one type and, for text, equal letter by
  letter after each letter's simple upper case (``a``/``A``, ``i``/``I`` and the dotless i, the
  three sigmas, ``ǅ``/``Ǆ``/``ǆ``; but ``ß`` and ``ẞ``, ``İ`` and ``i``, the ohm and Kelvin signs
  and the ``ﬁ`` ligature apart, as ``"1"`` and 1, ``"TRUE"`` and TRUE, ``æ`` and ``ae``). Blanks are
  one item; empty text (``=""``) is another, a text item (capture ``pivot_blank``, built on Windows,
  refreshed on both platforms).
- **Item order.** A refresh never sorts: the items kept keep their places, an item no record has now
  stays as missing (in a field that held dates alone, whatever comes in their place, it is dropped,
  from the items and the shared items, as a grouping's base field's are; from a field that held
  numbers and no dates, any item but a number, a text, logical, error or blank, is dropped the same
  way; every other stays, filtered or hidden or not: captures ``pivot_options`` and ``pivot_keys``),
  one that returns keeps its place, and new ones are appended in the order the records first show
  them. The shared items are the records' distinct values in first-seen order, then the ones no
  record has now, in their old order. An item is shown in its first-seen spelling. A build
  (``order="build"``) sorts each axis field's items, as an ascending sort does: numbers by value;
  text by ``sort_key``'s order of text for the platform, case ignored, empty text first, names of
  months or days before other texts ("Sorted fields"); FALSE, TRUE; errors by ``ERROR.TYPE``; dates;
  the blank last; items equal there in first-seen order. Its shared items are in first-seen order. A
  field with no items is sorted the same way on a refresh too (capture ``pivot_moved``, both
  platforms): one new to the table, or one that comes back after a refresh emptied it, as Excel's
  refresh empties a field while it is off the table, but for one a slicer, a grouping or a
  calculated item uses. The base field of a value shown relative to one of its items
  (``difference_from`` and the like) it lists anew instead, the source's items alone, sorted (xlio's
  capture ``pivot_off_base``), which is what the field gets when it is back;
  ``DataField.base_item``, a position, is then whichever item is there. Its hidden, renamed and
  collapsed items are then lost; its settings are not. A field whose *file* lists no items, written
  by a program and not yet refreshed by Excel, is another matter: unless it is sorted, Excel lists
  its items as the source first shows them, of every kind and blanks among them, whatever the
  cache's shared items say, and a later refresh goes on from there (capture ``pivot_unlisted``, both
  platforms). ``compute`` takes a field ``items`` does not name as new to the table, and one it
  names with no items as listed without any.
- **Lines.** In each axis, the fields' items in item order, missing and hidden ones left out; a
  combination no record has is no line. A ``subtotal`` line holds a parent's totals: in the rows at
  the top of its group in compact and outline form, below it when its subtotals are at the bottom or
  the form is tabular; in the columns after its group. A row parent whose totals are not at the top
  has a line of its own all the same, of kind ``item`` with empty cells (none in tabular form); with
  its subtotals off a column parent has no line. A grand total last, unless turned off: the row
  lines' by ``grand_totals_for_columns`` (the Grand Total row at the bottom), the column lines',
  where there are column fields, by ``grand_totals_for_rows`` (the Grand Total column at the right).
  Column lines leave the values field out: ``values`` holds each data field's.
- **Filters.** A hidden item's records, and those of a page field's items but the one chosen, are
  left out of every line and total, whether its field is on an axis or not (a slicer is a manual
  filter on its field: capture ``pivot_slicer``, both platforms). A refresh keeps an item hidden,
  and hides a field's new items when it has a hidden one, unless ``Field.include_new_items`` is on
  (capture ``pivot_new_items``, both platforms: on the rows, the columns, the report filters and no
  axis, a field of groups too); an item hidden and gone is still hidden when it comes back; an item
  gone stays as it was (a slicer unselecting it is its caller's). A field on no axis given items (a
  slicer's or a timeline's) comes back with them sorted, as a build orders them, missing items in
  their place; a grouping's base and its groups keep their places; Excel drops the items of any
  other field on no axis (capture ``pivot_citem``), so a caller gives none. A timeline is
  ``date_between`` by whole days on its field (below), which applies on no axis too.
- **Hidden items of grouped fields** (capture ``pivot_group_slicers``, both platforms). A field of
  groups (``Years``, ``Months``, ranges of numbers, groups by hand) and the field they group filter
  by their hidden items wherever they are: on the rows or columns, among the report filters or on no
  axis, where a slicer hides them. A record stays where each of them shows its item, so years and
  months chosen off the table keep the months of those years; blank dates are of the first group
  (``<``). Groups are known by their texts: one a refresh makes anew is hidden beside a hidden one,
  but a months field's items, hidden or moved, are known by their groups' places. The texts hold the
  platform's short dates, so ``<11/20/2023`` is no group on a Mac, which names it ``<11/20/23``; and
  under other regional settings than the file was saved with the hours and the days are all new, in
  the groups' order and none hidden, where the months stay as they were (capture
  ``german_kept_groups``, both platforms). A refresh that removes the grouping drops what was hidden
  among the groups, and keeps it among the dates themselves.
- **Everything shown gone** (the same capture). Where every item a field showed has left it (the
  last date of the one year shown, say) and a hidden one is left, Excel shows the first item alone
  when the others were hidden by hand, and every item when a slicer chose them; where no hidden one
  is left either, it shows every item. A slicer chooses no item without a record, so it shows every
  item too when the ones it chose are kept as missing; hidden by hand, the table is then empty.
  ``Field.hidden_by_slicer`` says which it is. Off the table Excel filters by a slicer's choice
  alone: items hidden by hand before the field left the table stay hidden in the file, and leave
  nothing out, so there too the setting decides.
- **Field filters** (:class:`Filter`; capture ``pivot_filter``, both platforms). A refresh applies a
  field's label, value and date filters to its items: the records of the items a filter does not
  keep leave every line and total, as a hidden item's do, but the item is not hidden and keeps its
  place. Label and date filters apply first, on every field, then the value filters in the order of
  ``fields`` and, on each field, of its ``filters`` (the file's order: Excel ignores ``evalOrder``),
  each over the items the others left. A filter that keeps nothing leaves the table empty.
- **Label filters** (captures ``pivot_filter`` and ``pivot_number_format``, both platforms). A label
  filter tests the text the pivot table shows for the item: its new name when it is renamed
  (``Item.caption``, a text like any other), a number or a date in the pivot field's own format
  (``Field.number_format``; the source cells', the cache field's and the cells' own count for
  nothing), ``TRUE`` or ``FALSE``, an error's text, ``(blank)``. In General a number has its 15
  digits, with the regional settings' decimal separator, and a date their short date, with its time
  when it has one; spaces a format adds count, and its section for texts does not apply. The kinds
  that match take ``*``, ``?`` and ``~`` as ``COUNTIF`` does, without case. The criterion is read as
  ``COUNTIF`` reads one, whatever the format (the file keeps no type) and as in en-US whatever the
  regional settings (capture ``german_labels``: ``0.5`` is a half in a German Excel too, and ``0,5``
  a text, which matches a half shown so): ``30%``, ``1,000``, ``$5`` and ``1/1/2025`` are numbers,
  ``TRUE`` a logical, ``#N/A`` an error, but ``1/2`` is a half, not a day. Equals and does not equal
  compare by value with such a criterion, not by the text shown: ``0.5`` and ``50%`` both keep a
  half shown as ``50%``, and ``0.12`` keeps no 0.1234 shown so; a text that reads as the number
  equals it (``"7.0"`` is 7), and does not equal it too. An equals the file holds as a list of one
  text (``Filter.match_shown_text``) matches the text shown whole instead. The ordered kinds compare
  items of the criterion's type alone, dates as their serials; with a text criterion every item by
  the text shown, in Excel for Windows' order of text (``sort_key``'s, where ``'`` and ``-`` count
  only to break ties). In a between, a text bound after one that is not compares texts alone.
- **Value and Top 10 filters** (capture ``pivot_filter``, both platforms). A value filter tests each
  item's total for its data field (``data_field``), a calculated field's value or, shown as another,
  the value before it is shown (capture ``pivot_rest``, both platforms): an inner field's inside
  each item of the fields outside it on its axis, a row field's over the row's grand total where
  there are column fields, a column field's over the column's (capture ``pivot_filter_axes``, both
  platforms). It takes lines off its own axis alone: a line of the other axis it leaves empty stays,
  and an item there takes part in a later value filter with a total of 0, where a label or date
  filter leaves neither. A Top 10 filter keeps the ``value1`` items with the largest (smallest)
  totals, and every item tied with the last one; by percent or by sum it takes items from the
  largest (smallest) while their running total has not reached ``value1`` percent of the field's
  total, or ``value1``, and keeps at least one (``value1`` past the item count keeps them all). An
  empty total is tested as 0, but a Grand Total that Excel leaves empty or short ("Totals beside a
  max, min or product") is tested as it is shown (capture ``pivot_count_totals``, both platforms).
- **Date filters** (capture ``pivot_filter``, both platforms). A date filter tests each record's
  date, and keeps no blank. The kinds that compare with given dates compare moments, so that equals
  2026-12-09 keeps midnight alone and a between ends at its last day's midnight; with
  ``Filter.whole_day`` (Excel's "Whole Days"; capture ``pivot_whole_day``, both platforms) the
  record's time is dropped first, so each keeps the whole of its days. A given date's own time is
  never dropped (whole days equal to 15:30 are none), and ``date_before`` and
  ``date_after_or_equal_to`` compare the moments either way. The relative kinds test whole days,
  with ``whole_day`` or not, against ``now``: weeks Sunday to Saturday, calendar months and
  quarters, the year to date from January 1 to today, ``date_quarter_n`` and the months in any year.
- **Filters on grouped fields and off the axes.** A filter on a field on no axis is kept by Excel
  and applies nothing, but for ``date_between`` (a timeline's, through its own cache: the caller
  passes no other) and the date filters of grouped dates. On a grouped field (capture
  ``pivot_group_filters``, both platforms): a value filter on a field of groups (``Years``,
  ``Months``, days or ranges of numbers, groups by hand) tests its groups' totals as any field's.
  Date filters sit on the dates the groups are of, whichever field Excel was asked to filter, and
  filter the records by their dates, the dates on an axis or not; a value filter on those dates
  applies only while they are on an axis. Excel makes no label filter on groups by periods or
  ranges, nor on their dates: one in the file on a field of periods is kept and applies nothing, and
  a date filter there is dropped, so ``compute`` ignores both.
- **Filters Excel drops.** Excel's refresh drops a label filter on a field of dates alone, a date
  filter on a field holding anything but dates and blanks, a calculated item, which is a text, among
  it (captures ``pivot_rest`` and ``pivot_citem_dates``, both platforms), and a value filter whose
  data field is past the data fields, and ``compute`` ignores them alike.
- **Filters refused.** ``compute`` raises ``UnsupportedError`` where no capture settles Excel's
  result or it is not told enough: a label filter on a field grouped by ranges of numbers (Excel
  makes none), or on dates grouped by hand; one that tests a number or a date by its text in a
  format naming months or days in a language other than English; a timeline's dates on such a field;
  a date filter on a field grouped by hand or its groups, any filter on such a field on no axis, or
  one but a timeline's on dates whose groups are on neither the rows nor the columns; one on a page
  field (Excel makes
  none: its object model refuses one, a field moved to the pages loses its filter, and one written
  in the file filters nothing: capture ``pivot_filter_axes``); a value filter on a field after the
  values field on its axis (Excel filters that data field's lines alone); a total that is an error;
  by percent or by sum, an item whose total is 0, or by percent, a field total of 0 or
  less; on the Mac, whose order of symbols is its own, a label comparison that two different symbols
  decide (but ``~`` against ``*`` or ``?``), or a character beyond ASCII, ``'``, or what follows a
  ``-`` both texts hold (a symbol is below every digit and letter there, ``-`` too); and beside
  calculated items, a date filter on grouped dates.
- **Items with no data** (``Field.show_items_with_no_data``, Excel's "Show items with no data", the
  file's ``showAll``; capture ``pivot_show_all``, both platforms, and ``pivot_citem``). Under each
  item of the fields outside it, every item of the field has a line, an item no record has there
  with empty values, a missing item too (one no record has any more), the groups of a grouped field
  with none (``<`` and ``>`` included); subtotals and totals add the records alone, so they do not
  change. A hidden item, its own or an outer one, still has no line; an item a label filter leaves
  out has none; with a value filter, only the items it keeps in that group have lines, so none
  without records. On rows or columns alike, subtotals at the top, at the bottom or off; beside
  calculated items, a calculated item's cell there is its formula over the empty cells, each taken
  as 0.
- **Grouped fields sorted** (captures ``pivot_show_all`` and ``pivot_rest``, both platforms). A
  field grouped by periods or ranges sorts its groups by their texts, as a sorted field orders
  texts: names of months first, in the year's order, ``<`` and ``>`` among the others, days as
  ``1-Apr``, ``1-Aug`` (on Windows the hyphen counts only to break ties, so ``1-1`` comes before
  ``10-10``; on the Mac after it); descending is the reverse. Not sorted, the groups keep their own
  order.
- **Sum.** A cell adds its records' numbers (a date as its serial) in record order as ``SUM`` adds a
  range, with Excel's cancellation snapping; text, logicals and blanks are left out; records holding
  only text give 0, only blanks (or none) an empty cell. A total adds the innermost cells below it,
  in display order, not the subtotals between (captures ``pivot_values`` and ``pivot_moved``): a
  row's total its cells, a total of rows in one column theirs, and where the rows and the columns
  are both totals, the innermost rows' totals (a collapsed item's line is an innermost row). Where
  the data fields are not all sums, or a row or column field has subtotals by function, a total over
  one innermost row or column adds the records instead, one cell's after another's, which can differ
  in the last bits; subtotals by function and a calculated field's Sums add so too. Any error among
  the records makes a value the first error in record order. *Record order* is the source's until a
  record is left out, by a report filter, a hidden item of any field or a label or date filter: each
  one left out is replaced by the last still in the list, and that order holds for every sum and
  first error (capture ``pivot_shapes``, both platforms); a value filter changes no order. Beside
  calculated items with items hidden on the rows or columns, Excel's order is not known, and a last
  bit can differ.
- **Count.** The records holding anything (an error included); none, an empty cell. A total counts
  its records; beside a data field that is no count (``count`` and ``count_numbers`` are), a
  calculated field among them, a total over records holding an error is the first error in record
  order (captures ``pivot_options`` and ``pivot_count_totals``: row parents, leaf rows and the grand
  total against column items, column parents' subtotals and the grand total column). A ``count``
  subtotal by function over records holding an error is the first error too beside such a data
  field; without one it counts them, alone, and beside a subtotal by another function is the first
  error, as are a leaf row's and the grand total's values in the grand total column (captures
  ``pivot_gone`` and ``pivot_values_first``; beside ``count_numbers`` alone not captured:
  ``PivotResult.unverified``).
- **Average, max, min.** A value of its records' numbers, a total too (not of the values below it;
  an average's sum is added in a sum's order there); the first error in record order makes it that
  error; no number: average ``#DIV/0!``, max and min 0 (capture ``pivot_count_totals``).
- **Totals beside a max, min or product** (capture ``pivot_count_totals``, both platforms). Where a
  data field takes max, min or product, a calculated field too, or a row field has a subtotal by one
  of them, each data field leaves out of the totals that stand in both a total row and a total
  column (a row parent or the grand total, against the grand total column or a column parent's) the
  innermost rows in which its own field holds no number, date or error there: texts, logicals and
  blanks alone. So a count of texts beside a max has empty grand totals, and its filters and sorts
  go by them; a row's own total, a column's and a table of one axis have them all. A collapsed
  item's line is one innermost row. A calculated field's values leave nothing out; beside calculated
  items the rule is the same, a calculated item's row staying. Beside sums, counts, averages and
  deviations alone, nothing is left out, nor anywhere with ``Quirks.pivot_incomplete_totals`` off.
- **Groups by ranges and periods.** A grouped field's items are its groups' texts
  (``GroupResult.items``), each record in the group its value falls in (``xlrecalc._pivot_groups``:
  bounds, texts, membership and order, from the grouping captures and capture ``pivot_groups``, both
  platforms). The texts follow the regional settings: the names of the months (``Mär``) and the form
  of a day in the year (``01. Jan``) are the region's, and the short date in ``<``, ``>`` and day
  steps' texts is the settings' (captures ``german_pivot``, ``spanish_pivot`` and ``mexican_pivot``,
  both platforms); quarters stay ``Qtr1``. An hour has the form the settings' time pattern gives it,
  ``12 AM`` in en-US, ``00`` in Germany, ``0`` in Spain, ``12 a. m.`` in Mexico (``12 a.m.`` on the
  Mac), whatever the region (captures ``german_pivot_numbers``, ``spanish_hours`` and
  ``mexican_hours``, both platforms, and ``german_one_digit_hours`` and ``english_24_hours``,
  Windows). A source column a grouping reads (its base field, or a column grouped by itself) has as
  shared items the source's values anew, first seen first, as the cache holds them; a base field's
  own items (given in ``items``, or on an axis) keep their places while a record still has them, the
  others dropped, new ones after them (xlio's capture ``pivot_group``).
- **A grouping removed** (captures ``pivot_group_breaks``, ``pivot_group_kinds`` and
  ``pivot_discrete``, both platforms). A field grouped by periods or ranges stays grouped while its
  values are of the class they were in the cache (``shared_items``): numbers alone, dates alone,
  dates and blanks, or numbers with blanks, texts, logicals or errors among them, no dates. So a
  blank there when the column was grouped stays in the first group (named ``(blank)`` beside numbers
  and where the dates are grouped in their own field, as earlier versions of Excel group the finest
  period, ``<10 or (blank)`` after a start given), and one that arrives, or the last one leaving, is
  a change of class, as is a text joining dates. (A text, logical or error joining numbers grouped
  over blanks goes to the first group too; Excel saves that table in a file it does not open.) A
  refresh that finds another class, or that a date of a group by hand has left a field of dates
  alone, removes the grouping, without a word: the fields of its groups leave the axes, and the
  field they grouped stays only if it stood there itself, the dates still in the source in their
  places and the new values after them, a field grouped in place with its values in first-seen
  order. With nothing left on the axes the table is its total. ``compute`` gives that table and
  names the field in ``PivotResult.ungrouped``.
- **Groups by hand** (``by="discrete"``; capture ``pivot_discrete``, both platforms). A record is in
  the group its base value's shared item has (``Grouping.discrete``, by item identity); a value new
  to the base field is a group of its own, appended to the groups in the base's new shared items'
  order. No group is dropped: one no record has now keeps its place, its text and its item, which is
  not missing and has no line, and a value's group keeps the spelling it had (``apple`` beside a
  base now spelling it ``Apple``). The base field is an ordinary field, on an axis or not: its
  shared items and items follow the rules above (a value gone stays, missing). The group field keeps
  its items' order, new ones appended in the groups' order, hidden where the field hides an item;
  sorted, it orders its groups by their values as a build orders items (numbers, then texts such as
  ``Group1``, the blank last). A group renamed in Excel keeps its text in the groups and takes the
  new name as its item's caption (``Item.caption``), by which a sorted field orders it. Groups hold
  values of any kind, logicals, errors and dates typed. A base of dates alone drops a vanished date,
  and an ungrouped one's own group and item with it; a vanished date that is grouped makes Excel
  remove the grouping (above). ``compute`` refuses (``UnsupportedError``) a group by hand over a
  field grouped by ranges or periods, which Excel's Group regroups instead. Where Excel puts a group
  it makes (the first selected item's place in the base's order) is the act of grouping, not a
  refresh: a build with a field grouped by hand raises ``UnsupportedError``.
- **Sorted fields.** Ascending orders the items as a build does, descending the reverse, missing
  items in their place. Names on one of Excel's own custom lists (``Sun``, ``Sunday``, ``Jan`` or
  ``January`` and the rest, case ignored) come before the other texts, in the list's order, in a
  build too, unless ``sort_using_custom_lists`` is off (capture ``pivot_keys``, both platforms).
  Under other regional settings the region's names of days and months are such lists beside the
  English ones, each week from the settings' first day, and the region's language orders the other
  texts: in Spanish ``ñ`` is a letter between ``n`` and ``o`` (captures ``german_pivot``,
  ``spanish_pivot`` and ``mexican_pivot``; what differs is in ``QUIRKS.md``).
  Names no one list holds together (``Mon`` beside ``Jan``) Excel leaves in no order of their own:
  ``compute`` raises ``UnsupportedError``, as it does for such names in a sorted field grouped by
  hand. An item renamed (``Item.caption``, the file's ``n``) is ordered by its caption, as a text
  (capture ``pivot_discrete``, both platforms: a group and an item of either field).
- **Sorted by values** (``Field.sort_by``; capture ``pivot_options``, both platforms). In each group
  the items are ordered by the data field's value there (its value before it is shown as another; a
  calculated field's own value: capture ``pivot_rest``), at ``sort_at``'s items of the other axis or
  over all of them, as Excel sorts: the quicksort of Kernighan and Ritchie's C book (the middle item
  swapped to the front as the pivot, the items less than it, or descending not less than it, moved
  before it), an empty value as 0, an error past every number (last, both ways). The items keep
  their order; only the lines move. A total adds the values below it in item order all the same. A
  data field shown relative to a previous or next item sorts nothing: Excel drops the sort.
- **The values field** (``values_axis``, ``values_position``; capture ``pivot_options``). With two
  data fields or more, Σ Values is a field of its own on the rows or the columns (by default last on
  the columns); ``compute``'s lines leave it out, the caller repeats them per data field. A row
  field with Σ Values after it on the rows has its subtotals below its group.
- **Subtotals by function** (``Field.subtotals``; capture ``pivot_options``). One function takes the
  automatic subtotal's place; two or more are lines below the group, one per function in the order
  sum, count, average, max, min, product, count_numbers, stdev, stdevp, var, varp, the parent's own
  line empty. A function applies to the data field's source values whatever the data field's own
  function (a count's ``sum`` line adds the amounts); a total above adds the group's children, and
  the grand totals keep the data fields' functions. The innermost field's subtotals by function are
  lines after every group, per item and function, over all its records, their outer members
  :data:`ALL_ITEMS`: an item has them, empty, though the other fields' hidden items, pages or
  filters leave out all its records, but not when it is hidden itself, its own filter leaves it out
  or the source has it no more, and no item has any where a value filter is on a field of that axis
  (capture ``pivot_shapes``, both platforms). There are none where Σ Values is last on that field's
  axis, nor for a field alone on its axis. Where a row's and a column's subtotals by function cross,
  the cell holds the function's value when the two are the same, else it is empty, as is any value
  shown there. Under the values field they go wrong in Excel (capture ``pivot_values_first``, both
  platforms), and so here unless ``Quirks.pivot_wrong_subtotals`` is off: with two data fields or
  more, for a field inside Σ Values but not innermost, in the totals across the other axis (the
  Grand Total column and column fields' subtotals; with Σ Values on the columns, the total rows).
  There such a subtotal has only the statistics that the data fields together keep, of whatever
  source field, and that the subtotals by function of the innermost field and of the fields outside
  Σ Values need (where it crosses the other axis's subtotal by the same function it is right): a
  sum, max, min, product or count_numbers none keeps is 0; an average without the count of numbers
  (kept by average, count_numbers, stdev, stdevp, var and varp) is ``#DIV/0!``, without the sum 0; a
  deviation or a variance without that count is ``#DIV/0!``, without the squares 0; a count is
  right. An error among the records shows only where more than counts are kept, and a calculated
  field shows its total, empty elsewhere. Variance is (Σx² - (Σx)²/n)/(n - 1), the population's
  (nΣx² - (Σx)²)/n².
- **Product, count_numbers, stdev, stdevp, var, varp** as a data field's function (capture
  ``pivot_options``): of the records' numbers, a value and a total alike; records all blank give an
  empty cell; an error among the records gives the first one, but ``count_numbers`` counts past
  errors in a cell (a cell of one error is 0) and gives the first error in a total, unless every
  data field counts; stdev and var of fewer than two numbers ``#DIV/0!``. A product's total where
  the rows and the columns are both totals multiplies the innermost rows' totals, in display order,
  and one over a single innermost row or column the records, one cell's after another's (capture
  ``pivot_count_totals``: the last digits tell); past the largest number it is ``#NUM!`` (capture
  ``pivot_shapes``).
- **Shown values** (``DataField.show_as``; capture ``pivot_options``; the names are those of Excel's
  Show Values As menu). The values of the lines above, then shown, an empty line staying empty.
  ``percent_of_grand_total``, ``percent_of_row_total`` and ``percent_of_column_total``: over the
  grand total, the row's or the column's, an empty value as 0, a total of 0 ``#DIV/0!``; ``index``:
  value * grand total / row total / column total, left to right; an error among them is that error.
  ``percent_of_parent_row_total`` and ``percent_of_parent_column_total``: over the line one level up
  (the grand total over itself); ``percent_of_parent_total``: over the base field's line holding it,
  empty on a subtotal by function; a parent of 0 or empty, or an error, the value's or the parent's,
  gives an empty cell. Where the base field is on neither the rows nor the columns, taken off the
  table or moved to the report filters, every value is ``#N/A``, totals and empty cells included,
  but an error in ``percent_running_total_in``, which stays (capture ``pivot_moved``, both
  platforms); with the field back the values are too. Relative to the base field's items, lines
  without the base field empty: ``difference_from``, ``percent_of`` and ``percent_difference_from``
  compare with the line holding the base item in its place (a position, or the previous or next item
  having such a line, the item itself at the ends); none such: ``#N/A``; on the base item's own
  line, empty (``percent_of``: 1, or ``#DIV/0!`` for 0); ``difference_from`` takes an empty value as
  0 and gives an error, the value's first; ``percent_of`` and ``percent_difference_from`` give
  ``#NULL!`` for an empty value, then the value's error, an empty cell for an empty base or one that
  is an error, ``#DIV/0!`` for a base of 0. ``running_total_in`` adds the values over the base
  field's items up to the line's own, in display order, an error among them the first;
  ``percent_running_total_in`` is that over the last item's, its own error on every line, a total of
  0 ``#DIV/0!`` (an empty cell where every value it adds is 0 or empty).
  ``rank_smallest_to_largest`` and ``rank_largest_to_smallest``: the dense rank among the base
  field's items' values, an empty value or an error unranked. Shown relative to a column field with
  subtotals beside two data fields or more, Excel's subtotal columns mix the data fields:
  ``compute`` refuses it, as it refuses percent of the parent row or column total on the innermost
  field's subtotals by function, which Excel divides by the next item's total.
- **Calculated items** (``calculated_items``; capture ``pivot_citem``, both platforms). A calculated
  item is an item of its field, kept in its place on a refresh (new items come after it), its shared
  item after the field's others; a sorted field orders it by its name. Excel adds one only to a
  table that exists, so a build with calculated items is a build and then each added in turn
  (capture ``pivot_citem_build``, both platforms): after all its field's items, the blank included,
  in the order given, or by its name at once in a sorted field. Its lines are laid out where the
  items it names on its own field have records. A cell at a calculated item is its formula over the
  cells at the items it names, the same data field and the other coordinates the same; where two
  calculated items meet, the later one in the list's formula over the earlier one's cells. An item
  is named ``Field[Item]``, by its name alone (bare or quoted) where one field alone has an item of
  that name and no field is called so, or by its position among the items shown, hidden and missing
  ones not counted, absolute (``Region[1]``) or from the calculated item's own place
  (``Region[-1]``), a position off the list giving ``#REF!``, as does a cell that leads back to
  itself, through another field's item or its own item naming itself, even where ``IF`` or
  ``IFERROR`` would pass over it (an item naming none of its own field's has a line, its field alone
  on its axis: ``compute`` refuses it beside others); a hidden item can be named, an item no record
  has any more counts as 0, an error carries through. A filter (captures ``pivot_filter_axes`` and
  ``pivot_citem_dates``, both platforms) on another field takes that field's items out for a
  calculated item too; on its own it tests the calculated item as any item, a label filter by its
  name, a value filter by its total, which combines the cells left; an item a filter leaves out can
  still be named, its cells as they were, and counts in a position. Every total, on rows and
  columns, combines the visible leaf cells below it with the data field's function, calculated items
  included (so the grand total counts them again), never a formula over totals. Min, product and
  count_numbers data fields take their own functions: a cell's as any pivot's (a count_numbers cell
  counting past errors), a total the smallest, the product or the sum of the cells, those of no
  number left out (capture ``pivot_count_totals``). Two calculated
  items on different fields meet in the list's order, which Excel's Solve Order dialog rewrites. A
  calculated field beside them evaluates its formula last, over each field's Sum at the cell: a
  calculated item's Sum is its formula over the other items' Sums, a total's the Sums of its leaf
  cells added, calculated items included. A field grouped by hand over a field with calculated items
  groups a calculated item as any item (one in no group is a group of its own): its records' copies
  take its group, and a reference to an item reads that item's cell in that item's own group. Excel
  refuses to refresh beside calculated items an average, stdev or var data field, two data fields
  over one source field, the field on the page axis and subtotals by function; ``compute`` raises
  ``UnsupportedError`` for those and for what no capture settles (grouping by ranges or periods).
  Values shown as another are computed from these values, a sort by values orders the items by them
  (a calculated item's too), the values field may be on the rows, and a collapsed item's line
  combines the cells it hides.
- **Calculated items' formulas** (``PivotResult.calculated_items``; capture ``pivot_keys``, both
  platforms). Excel rewrites a formula as it opens a file, and so does ``compute``: each item as
  ``Field[Item]``, spelled as the field and the item are, a name quoted (``'New York'``, ``'2024'``,
  ``'a-b'``, a quote doubled) unless it holds only letters, digits, underscores, points, question
  marks and backslashes, starts with none of digit, point and question mark, and is not ``TRUE`` or
  ``FALSE``; a position as a number (``Region[1]``, ``Region[-1]``); functions in capitals, numbers
  in their shortest form, no leading ``=``. Spaces stay, but those before a comma, and those after
  an item, where the ones that stood before the item go. A formula Excel does not open, naming
  nothing, or by a name alone a field or an item of two fields, raises ``UnsupportedError``.
- **Calculated fields** (``calculated_fields``; capture ``pivot_calc``, both platforms). A value
  cell of a data field over one, its totals included, is the formula evaluated once over the cell's
  own records: each field it names stands for that field's Sum there, all its digits (capture
  ``pivot_shapes``; numbers only, text, logicals and blanks left out, the first error in record
  order), never a sum of the cells below: a total of ``Price*Qty`` is the total price times the
  total quantity, not the rows' products added, as Microsoft documents ("Calculated field returns
  incorrect grand total in Excel", support.microsoft.com/help/211470), and a ratio such as
  ``Profit/Sales`` is right in every total for the same reason; a cell without records evaluates
  over sums of 0, where an ordinary field's is empty. The data field's function is ignored (Count,
  Average and Max give that value); a subtotal by function leaves the cell empty; values shown as
  another are computed from these values. The formula is Excel's (the engine evaluates it: the left
  operand's error first, ``IF`` evaluating one branch), its result a number, a logical shown as 1 or
  0, an error, or ``#VALUE!`` for a text. Field names match without regard to case, quoted as a
  sheet name is (``'Unit Price'``, ``'Bob''s'``) or with a space unquoted; a name of no field is
  ``#NAME?``, and a calculated field may name another, which evaluates over the same sums (naming
  itself through others raises ``UnsupportedError``).
- **Items pointed at by position.** The item a page field shows and the one values are shown
  relative to (``DataField.base_item``) are given by their positions among the items the field had,
  and stay on their item wherever the refresh puts it: a sorted field takes new items in between,
  one that drops an item moves the later ones up, and groups made anew change their order (captures
  ``pivot_gone`` and ``pivot_group_slicers``, both platforms). Where the refresh drops the item
  itself (a date, "Item order", or a group), the page shows all, and the values are shown as they
  are. A page's item kept as missing gives way to the next item with records, in item order,
  wrapping to the first (xlio's capture ``pivot_page_formats``, both platforms), but to all of them
  where a slicer chose it (``Field.hidden_by_slicer``). ``Field.sort_at`` alone is a place, not an
  item: Excel sorts at whichever item is there after the refresh, and drops the sort when none is.

The names the file uses for the functions, forms and filters map to this module's through
:data:`FILE_SHOW_AS`, :data:`FILE_SUBTOTALS`, :data:`FILE_DATA_FUNCTIONS` and
:data:`FILE_FILTER_KINDS`.
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import functools
import math
import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Literal

from xlrecalc import _pivot_calc as _calc
from xlrecalc import _pivot_citems as _citems
from xlrecalc import _pivot_filters as _flt
from xlrecalc import _pivot_groups as _grouping
from xlrecalc import _regional
from xlrecalc._arith import plain_sum
from xlrecalc._compare import text_order
from xlrecalc._ordering import value_key
from xlrecalc._quirks import Quirks
from xlrecalc._values import ErrorValue

if TYPE_CHECKING:
    import xlformat

__all__ = [
    "ALL_ITEMS",
    "FILE_DATA_FUNCTIONS",
    "FILE_FILTER_KINDS",
    "FILE_SHOW_AS",
    "FILE_SUBTOTALS",
    "CalculatedItem",
    "DataField",
    "Field",
    "Filter",
    "FilterKind",
    "GroupResult",
    "Grouping",
    "Item",
    "Line",
    "PivotResult",
    "ShowAs",
    "SummaryFunction",
    "compute",
]

ALL_ITEMS = -1
"""In a line's members, every item of that field, as the outer members of the innermost field's
subtotals by function are (the file's 1048832)."""

Value = float | str | bool | ErrorValue | dt.datetime | None
"""A source cell's value as ``compute`` takes it: ``None`` for a blank, ``datetime`` for a date."""


@dataclass(frozen=True, slots=True)
class Item:
    """An axis field's item: its value, whether missing, its shared item, hidden, collapsed.

    ``missing``: no record has it now; ``shared``: its shared item's index (a grouped field's:
    into ``GroupResult.items``).

    ``value`` is the shared item it stands for, resolved (a grouped field's: its group's text).
    A hidden item's records are left out of every line and total; a refresh keeps it hidden.
    ``show_details`` false (``sd="0"``) collapses an item of an outer field: one line of kind
    ``subtotal`` holding its group's totals, no lines of its children. A refresh keeps it; new
    items come expanded; a months field's item is the old one of its group's place.
    ``caption``: the name the item is shown by when renamed (``n``), or ``None``; a refresh keeps
    it, and a sorted field orders the item by it as by a text (capture ``pivot_discrete``).
    """

    value: Value
    missing: bool = False
    shared: int = 0
    hidden: bool = False
    show_details: bool = True
    caption: str | None = None


@dataclass(frozen=True, slots=True)
class Grouping:
    """How a field groups the values of a source column (``fieldGroup``, ``rangePr``).

    Attributes:
        base: The source column grouped. A field named so is that column grouped; a field of
            another name is a period Excel adds beside it (``Quarters``, ``Years``).
        by: ``"range"`` for numbers in steps; ``"seconds"``, ``"minutes"``, ``"hours"``,
            ``"days"``, ``"months"``, ``"quarters"`` or ``"years"`` for dates.
        start: The first group's start (``startNum``, ``startDate``); ``None``: the smallest
            value (``autoStart``).
        end: The last group's end (``endNum``, ``endDate``); ``None``: the largest value, a
            date's as the cache's ``maxDate`` (``autoEnd``).
        interval: The step of a range, or of days (``groupInterval``); ``None``: 1.
        discrete: Grouped by hand (``by="discrete"``, ``discretePr``): for each of the base
            field's shared items (``compute``'s ``shared_items``), its group, an index into
            ``items``.
        items: Grouped by hand: the groups (``groupItems``), each value left alone as itself,
            then the groups' names.
    """

    base: str
    by: Literal[
        "range", "seconds", "minutes", "hours", "days", "months", "quarters", "years", "discrete"
    ]
    start: float | dt.datetime | None = None
    end: float | dt.datetime | None = None
    interval: float | None = None
    discrete: Sequence[int] = ()
    items: Sequence[Value] = ()


@dataclass(frozen=True, slots=True)
class CalculatedItem:
    """A calculated item (the file's ``calculatedItem``): an item of a field computed by a formula.

    Attributes:
        field: The field it is an item of.
        name: Its name, the item's value (its shared item, ``f="1"``).
        formula: Its formula, with or without a leading ``=`` (``Region[East]+Region[West]``).
    """

    field: str
    name: str
    formula: str


SummaryFunction = Literal[
    "sum", "count", "average", "max", "min", "product", "count_numbers", "stdev", "stdevp", "var",
    "varp",
]  # fmt: skip
"""How values are summarized, as Excel's Field Settings and Value Field Settings name the functions
(:data:`FILE_DATA_FUNCTIONS` and :data:`FILE_SUBTOTALS` for the file's names)."""


FilterKind = Literal[
    "label_equals", "label_does_not_equal", "label_begins_with", "label_does_not_begin_with",
    "label_ends_with", "label_does_not_end_with", "label_contains", "label_does_not_contain",
    "label_greater_than", "label_greater_than_or_equal_to", "label_less_than",
    "label_less_than_or_equal_to", "label_between", "label_not_between",
    "value_equals", "value_does_not_equal", "value_greater_than", "value_greater_than_or_equal_to",
    "value_less_than", "value_less_than_or_equal_to", "value_between", "value_not_between",
    "value_top_items", "value_bottom_items", "value_top_percent", "value_bottom_percent",
    "value_top_sum", "value_bottom_sum",
    "date_equals", "date_does_not_equal", "date_before", "date_before_or_equal_to", "date_after",
    "date_after_or_equal_to", "date_between", "date_not_between",
    "date_tomorrow", "date_today", "date_yesterday", "date_next_week", "date_this_week",
    "date_last_week", "date_next_month", "date_this_month", "date_last_month", "date_next_quarter",
    "date_this_quarter", "date_last_quarter", "date_next_year", "date_this_year", "date_last_year",
    "date_year_to_date", "date_quarter_1", "date_quarter_2", "date_quarter_3", "date_quarter_4",
    "date_january", "date_february", "date_march", "date_april", "date_may", "date_june",
    "date_july", "date_august", "date_september", "date_october", "date_november",
    "date_december",
]  # fmt: skip
"""A field filter's kind, as Excel's Label Filters, Value Filters and Date Filters menus name
them (:data:`FILE_FILTER_KINDS` for the file's names)."""


@dataclass(frozen=True, slots=True)
class Filter:
    """A filter on a field's items (the file's ``filter``), as Excel's field filters name them.

    The kinds, by Excel's menus:

    - Label Filters: ``label_equals``, ``label_does_not_equal``, ``label_begins_with``,
      ``label_does_not_begin_with``, ``label_ends_with``, ``label_does_not_end_with``,
      ``label_contains``, ``label_does_not_contain``, ``label_greater_than``,
      ``label_greater_than_or_equal_to``, ``label_less_than``, ``label_less_than_or_equal_to``,
      ``label_between``, ``label_not_between``;
    - Value Filters: ``value_equals``, ``value_does_not_equal``, ``value_greater_than``,
      ``value_greater_than_or_equal_to``, ``value_less_than``, ``value_less_than_or_equal_to``,
      ``value_between``, ``value_not_between``, and Top 10's ``value_top_items``,
      ``value_bottom_items``, ``value_top_percent``, ``value_bottom_percent``, ``value_top_sum``,
      ``value_bottom_sum``;
    - Date Filters, against given dates: ``date_equals``, ``date_does_not_equal``, ``date_before``,
      ``date_before_or_equal_to``, ``date_after``, ``date_after_or_equal_to``, ``date_between``,
      ``date_not_between``;
    - Date Filters, against ``compute``'s ``now``: ``date_yesterday``, ``date_today``,
      ``date_tomorrow``, ``date_last_``, ``date_this_`` and ``date_next_`` followed by ``week``,
      ``month``, ``quarter`` or ``year``, ``date_year_to_date``; and in any year, ``date_quarter_1``
      to ``date_quarter_4`` and ``date_january`` to ``date_december``.

    Label kinds test the text each item is shown by (``Field.number_format``) against
    ``value1`` (and ``value2`` for between): ``*``, ``?`` and ``~`` are wildcards for the kinds
    that match (equals, begins with, ends with, contains, and their negations); equals and the
    ordered kinds compare values with a criterion that is or reads as a number (``30%``, a
    date), a logical or an error, and texts in Excel's order otherwise (module docstring, "Label
    filters"). A file holds the criterion twice: Excel applies the one in ``customFilter@val``,
    not ``filter@stringValue1``, where they differ. Value kinds test each item's total for the
    data field ``data_field`` against ``value1`` (and ``value2``); the Top 10 kinds keep the
    ``value1`` items, percent or sum from the top or the bottom. Date kinds test each record's
    date: against ``value1`` and ``value2`` for the kinds that take them, by moments or by whole
    days (``whole_day``), the others by whole days relative to ``compute``'s ``now``. ``value1``
    and ``value2`` are the object model's (``PivotFilters.Add2``).

    Attributes:
        kind: The filter's kind, one of those above (:data:`FilterKind`).
        value1: The first value it tests against: a text or number for a label kind (the text as
            a file holds it, read as in en-US whatever the regional settings), a number for a
            value kind (the count, percent or sum of a Top 10 kind), a date (a ``datetime``, its
            time counting) for a date kind that takes one.
        value2: The second, for the between kinds.
        data_field: For a value kind, the data field whose totals it tests: its position in
            ``values`` (as ``Field.sort_by``; the file's ``iMeasureFld``).
        whole_day: For a date kind that takes dates, Excel's "Whole Days" (the object model's
            ``WholeDayFilter``, the file's ``x15:pivotFilter useWholeDay``): a record's time of
            day is ignored. ``False``, the default, is the box as Excel's dialog opens, not
            ticked: over dates with times, ``date_equals`` a day keeps only its midnight, and
            ``date_between`` leaves out the last day's later times. A timeline's filter takes
            ``True``. The other kinds are the same either way.
        match_shown_text: For ``label_equals``, the form of the file's filter: ``True`` where it
            is a list of one text (``<filters><filter val>``, as Excel writes one for a date, a
            logical or any criterion given to ``PivotFilters.Add2``), which matches the text
            shown whole, without case or wildcards and never by value (``0.12`` keeps 0.1234
            shown so, ``0.5`` no half shown as ``50%``); ``False``, the default, where it is a
            ``customFilter``, which compares values (module docstring, "Label filters"). The
            other kinds are the same either way.
    """

    kind: FilterKind
    value1: Value = None
    value2: Value = None
    data_field: int | None = None
    whole_day: bool = False
    match_shown_text: bool = False


@dataclass(frozen=True, slots=True)
class Field:
    """An axis field's settings.

    Attributes:
        subtotals: ``True``: its automatic subtotals (``defaultSubtotal``), by each data field's
            own function; ``False``: none; or its subtotals by function
            (:data:`SummaryFunction`), as Excel's Field Settings name them (``"sum"``,
            ``"count"``, ``"average"``, ``"max"``, ``"min"``, ``"product"``,
            ``"count_numbers"``, ``"stdev"``, ``"stdevp"``, ``"var"``, ``"varp"``; the file's
            ``sumSubtotal`` and the like, :data:`FILE_SUBTOTALS`).
        subtotal_top: A row field's subtotals are at the top of its groups (``subtotalTop``), in
            compact or outline form.
        form: ``"compact"``, ``"outline"`` or ``"tabular"`` (Excel's layout names): in tabular
            form a row parent has no line of its own, and its subtotals are below its group.
        sort: ``"manual"`` keeps the items' order; ``"ascending"`` and ``"descending"`` sort
            them by value (``sortType``), as a build orders them, or the reverse.
        grouping: How the field groups a source column, or ``None``.
        sort_by: The data field (its position in ``values``) whose values order the items,
            ascending or descending as ``sort`` says (``autoSortScope``), in each group apart;
            ``None``: by the items' values.
        sort_at: The items of fields on the other axis whose values order the items (their
            positions), by field name; ``None``: the totals.
        show_items_with_no_data: Excel's "Show items with no data" (``showAll``, on where the
            file leaves it out): under each item of the fields outside it, every item of the
            field not hidden has a line, one no record has there (or anywhere: a missing item)
            with empty values, but those its label filters leave out and, with a value filter,
            those it does not keep in that group (module docstring, "Items with no data").
        filters: The field's filters (:class:`Filter`), in the file's order: value filters
            apply in this order, and those of different fields in the order of ``compute``'s
            ``fields`` (module docstring, "Field filters").
        number_format: The field's number format code, ``None`` for General: the one the file
            gives the pivot field itself (``pivotField@numFmtId``), not the source cells' nor the
            cache field's (``cacheField@numFmtId``), which Excel does not test by. A label filter
            tests numbers and dates by the texts it gives, so a caller reading a file must pass
            it: left out on a field that has one, the filter keeps the wrong rows. An id's code
            is ``xlformat.builtin_format``'s for the platform, or the file's ``numFmt``.
        include_new_items: Excel's "Include new items in manual filter" (Field Settings; the
            file's ``includeNewItemsInFilter``): beside a hidden item, an item new at a refresh
            is shown (``True``) or hidden too (``False``, the default).
        hidden_by_slicer: Who hid the field's hidden items, or chose the one item a report filter
            shows: a slicer or a timeline (``True``), or a person by hand (``False``). A caller
            reading a file sets it for every field a slicer or a timeline filters, in the table or
            off it; the pivot field itself does not say so. Off the table, only a slicer's hidden
            items leave records out; in it, the two differ once a refresh leaves none of the items
            shown with a record: every item then shows where a slicer chose them, the first alone
            where a person did (module docstring, "Everything shown gone").
    """

    subtotals: bool | tuple[SummaryFunction, ...] = True
    subtotal_top: bool = True
    form: Literal["compact", "outline", "tabular"] = "compact"
    sort: Literal["manual", "ascending", "descending"] = "manual"
    grouping: Grouping | None = None
    sort_by: int | None = None
    sort_at: Mapping[str, int] | None = None
    filters: tuple[Filter, ...] = ()
    show_items_with_no_data: bool = False
    number_format: str | None = None
    include_new_items: bool = False
    hidden_by_slicer: bool = False


_DEFAULT = Field()


@dataclass(frozen=True, slots=True)
class GroupResult:
    """A grouped field's groups (``groupItems``) and bounds, as a refresh or a build gives them.

    Attributes:
        items: Every group's text in the groups' order, ``<`` and ``>`` first and last; grouped
            by hand, the groups as ``Grouping.items`` holds them, each new value of the
            base field appended as a group of its own.
        start: The first group's start, given or computed (``startNum``, ``startDate``);
            ``None`` grouped by hand.
        end: The last group's end, given or computed (``endNum``, ``endDate``); ``None``
            grouped by hand.
        discrete: Grouped by hand: for each of the base field's new shared items, its group,
            an index into ``items`` (``discretePr``).
    """

    items: tuple[Value, ...]
    start: float | dt.datetime | None
    end: float | dt.datetime | None
    discrete: tuple[int, ...] = ()


@dataclass(frozen=True, slots=True)
class Line:
    """A row or column of the pivot: positions in each field's items, outermost first.

    ``kind`` is ``"item"`` for a line of every field, ``"subtotal"`` for a parent's (fewer
    members), ``"grand"`` for the grand total (none). ``function`` is a subtotal's function
    where the field's subtotals are by function (``Field.subtotals``), else ``None``. The
    innermost field's subtotals by function come after every group, one per item and function,
    their outer members :data:`ALL_ITEMS`.
    """

    members: tuple[int, ...]
    kind: Literal["item", "subtotal", "grand"]
    function: SummaryFunction | None = None


ShowAs = Literal[
    "no_calculation", "percent_of_grand_total", "percent_of_column_total", "percent_of_row_total",
    "percent_of", "percent_of_parent_row_total", "percent_of_parent_column_total",
    "percent_of_parent_total", "difference_from", "percent_difference_from", "running_total_in",
    "percent_running_total_in", "rank_smallest_to_largest", "rank_largest_to_smallest", "index",
]  # fmt: skip
"""How a data field shows its values, as Excel's Show Values As menu names them
(:data:`FILE_SHOW_AS` for the file's names)."""


FILE_SHOW_AS: Mapping[str, ShowAs] = MappingProxyType({
    "normal": "no_calculation", "percentOfTotal": "percent_of_grand_total",
    "percentOfCol": "percent_of_column_total", "percentOfRow": "percent_of_row_total",
    "percent": "percent_of", "percentOfParentRow": "percent_of_parent_row_total",
    "percentOfParentCol": "percent_of_parent_column_total",
    "percentOfParent": "percent_of_parent_total", "difference": "difference_from",
    "percentDiff": "percent_difference_from", "runTotal": "running_total_in",
    "percentOfRunningTotal": "percent_running_total_in",
    "rankAscending": "rank_smallest_to_largest", "rankDescending": "rank_largest_to_smallest",
    "index": "index",
})  # fmt: skip
"""The file's names (``showDataAs``, ``x14:dataField@pivotShowAs``) to ``DataField.show_as``'s."""

FILE_SUBTOTALS: Mapping[str, SummaryFunction] = MappingProxyType({
    "sum": "sum", "countA": "count", "avg": "average", "max": "max", "min": "min",
    "product": "product", "count": "count_numbers", "stdDev": "stdev", "stdDevP": "stdevp",
    "var": "var", "varP": "varp",
})  # fmt: skip
"""The file's subtotal functions (``<item t>``, ``sumSubtotal`` and the like) to the names of
``Field.subtotals`` and ``Line.function``. ``count`` there is ``count_numbers`` here."""

FILE_DATA_FUNCTIONS: Mapping[str, SummaryFunction] = MappingProxyType({
    "sum": "sum", "count": "count", "average": "average", "max": "max", "min": "min",
    "product": "product", "countNums": "count_numbers", "stdDev": "stdev", "stdDevp": "stdevp",
    "var": "var", "varp": "varp",
})  # fmt: skip
"""The file's data-field functions (``dataField@subtotal``) to ``DataField.function``'s."""

FILE_FILTER_KINDS: Mapping[str, FilterKind] = MappingProxyType({
    "captionEqual": "label_equals", "captionNotEqual": "label_does_not_equal",
    "captionBeginsWith": "label_begins_with", "captionNotBeginsWith": "label_does_not_begin_with",
    "captionEndsWith": "label_ends_with", "captionNotEndsWith": "label_does_not_end_with",
    "captionContains": "label_contains", "captionNotContains": "label_does_not_contain",
    "captionGreaterThan": "label_greater_than",
    "captionGreaterThanOrEqual": "label_greater_than_or_equal_to",
    "captionLessThan": "label_less_than", "captionLessThanOrEqual": "label_less_than_or_equal_to",
    "captionBetween": "label_between", "captionNotBetween": "label_not_between",
    "valueEqual": "value_equals", "valueNotEqual": "value_does_not_equal",
    "valueGreaterThan": "value_greater_than",
    "valueGreaterThanOrEqual": "value_greater_than_or_equal_to",
    "valueLessThan": "value_less_than", "valueLessThanOrEqual": "value_less_than_or_equal_to",
    "valueBetween": "value_between", "valueNotBetween": "value_not_between",
    "count": "value_top_items", "percent": "value_top_percent", "sum": "value_top_sum",
    "dateEqual": "date_equals", "dateNotEqual": "date_does_not_equal",
    "dateOlderThan": "date_before", "dateOlderThanOrEqual": "date_before_or_equal_to",
    "dateNewerThan": "date_after", "dateNewerThanOrEqual": "date_after_or_equal_to",
    "dateBetween": "date_between", "dateNotBetween": "date_not_between",
    "tomorrow": "date_tomorrow", "today": "date_today", "yesterday": "date_yesterday",
    "nextWeek": "date_next_week", "thisWeek": "date_this_week", "lastWeek": "date_last_week",
    "nextMonth": "date_next_month", "thisMonth": "date_this_month",
    "lastMonth": "date_last_month", "nextQuarter": "date_next_quarter",
    "thisQuarter": "date_this_quarter", "lastQuarter": "date_last_quarter",
    "nextYear": "date_next_year", "thisYear": "date_this_year", "lastYear": "date_last_year",
    "yearToDate": "date_year_to_date", "Q1": "date_quarter_1", "Q2": "date_quarter_2",
    "Q3": "date_quarter_3", "Q4": "date_quarter_4", "M1": "date_january", "M2": "date_february",
    "M3": "date_march", "M4": "date_april", "M5": "date_may", "M6": "date_june", "M7": "date_july",
    "M8": "date_august", "M9": "date_september", "M10": "date_october", "M11": "date_november",
    "M12": "date_december",
})  # fmt: skip
"""The file's filter types (``filter@type``, ST_PivotFilterType) to ``Filter.kind``'s. The
Top 10 types ``count``, ``percent`` and ``sum`` give the top kinds; with the filter's
``top10 top="0"`` they are the bottom ones (``value_bottom_items`` and the like)."""


@dataclass(frozen=True, slots=True)
class DataField:
    """A data field: a source column summarized, its values shown as they are or as another.

    Attributes:
        field: The source column.
        function: How its values are summarized (:data:`SummaryFunction`), as Excel's Value Field
            Settings name it: ``"sum"``, ``"count"``, ``"average"``, ``"max"``, ``"min"``,
            ``"product"``, ``"count_numbers"``, ``"stdev"``, ``"stdevp"``, ``"var"`` or
            ``"varp"``.
        show_as: How its values are shown (:data:`ShowAs`), as Excel's Show Values As menu names it
            (module docstring, "Shown values"): ``"no_calculation"``, ``"percent_of_grand_total"``,
            ``"percent_of_column_total"``, ``"percent_of_row_total"``, ``"percent_of"``,
            ``"percent_of_parent_row_total"``, ``"percent_of_parent_column_total"``,
            ``"percent_of_parent_total"``, ``"difference_from"``, ``"percent_difference_from"``,
            ``"running_total_in"``, ``"percent_running_total_in"``, ``"rank_smallest_to_largest"``,
            ``"rank_largest_to_smallest"`` or ``"index"``.
        base_field: The field ``show_as`` refers to (``baseField``), where it needs one. It may
            be off the rows and the columns, where Excel shows ``#N/A``; a field of groups
            there is to be in ``compute``'s ``fields``.
        base_item: The item it refers to: its position in the base field's items, or
            ``"previous"`` or ``"next"`` (``baseItem``).
    """

    field: str
    function: SummaryFunction = "sum"
    show_as: ShowAs = "no_calculation"
    base_field: str | None = None
    base_item: int | Literal["previous", "next"] | None = None


@dataclass(frozen=True, slots=True)
class PivotResult:
    """What a refresh gives.

    Attributes:
        items: Each axis field's items, in item order, each grouped base field's own, and those
            of each field on no axis given items, groups among them.
        shared_items: Each axis field's shared items, in the cache's order (a grouped field's:
            its groups' texts, or for a source column, its values), and each grouped base
            field's.
        row_lines: The rows, top to bottom.
        column_lines: The columns, left to right; one grand line without column fields.
        values: ``(row line, column line, data field)`` to its value. ``values[place]`` is
            ``None`` for an empty cell of the table, and raises ``KeyError`` for a place outside
            it. Looping over ``values``, its length and ``in`` take only the cells with a value;
            ``values.get(place, default)`` gives the default for any other.
        unverified: The places of ``values`` whose rule no capture has checked in that shape.
        groups: Each grouped field's groups and bounds, on an axis or not.
        calculated_items: The calculated items given, in their order, each formula as Excel
            stores it (module docstring, "Calculated items"): what a refresh writes.
        kept_records: For each field with label or date filters (``Field.filters``), by the
            name ``fields`` gives it, whether those, all of them together, keep each source
            record, in the source's order. A value or Top 10 filter counts for nothing, nor does
            a filter Excel drops or ignores (module docstring, "Filters Excel drops"); a field with
            no other has no entry. A label filter keeps the records of the items it keeps; a date
            filter decides record by record, on a grouped field too, so a group may hold records
            of both kinds. A field's flags are its own, whatever the other fields' filters, hidden
            items and page items leave. A calculated item has no records, so no flags.
        ungrouped: The source fields whose grouping the refresh removed (module docstring, "A
            grouping removed"): the fields of their groups are in no line and in no other
            attribute, and the pivot table and its cache are to lose them.
    """

    items: Mapping[str, tuple[Item, ...]]
    shared_items: Mapping[str, tuple[Value, ...]]
    row_lines: tuple[Line, ...]
    column_lines: tuple[Line, ...]
    values: Mapping[tuple[int, int, int], Value]
    unverified: frozenset[tuple[int, int, int]] = field(default_factory=frozenset)
    groups: Mapping[str, GroupResult] = field(default_factory=dict)
    calculated_items: tuple[CalculatedItem, ...] = ()
    kept_records: Mapping[str, tuple[bool, ...]] = field(default_factory=dict)
    ungrouped: tuple[str, ...] = ()


def identity(value: Value) -> tuple[Any, ...]:
    """The key equal for values that are one item (module docstring)."""
    if value is None:
        return ("blank",)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, ErrorValue):
        return ("error", str(value))
    if isinstance(value, dt.datetime):
        return ("date", value)
    if isinstance(value, str):
        return ("text", "".join(_upper(c) for c in value))
    return ("number", float(value))


def _upper(c: str) -> str:
    u = c.upper()
    return u if len(u) == 1 else c  # simple case mapping only: ß stays ß, ﬁ stays ﬁ


Lists = tuple[tuple[str, ...], ...]
_LISTS = tuple(
    tuple(names.split())
    for names in (
        "sun mon tue wed thu fri sat",
        "sunday monday tuesday wednesday thursday friday saturday",
        "jan feb mar apr may jun jul aug sep oct nov dec",
        "january february march april may june july august september october november december",
    )
)
"""Excel's own custom lists, in English."""
_DAYS_OF_WEEK = ("sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday")


def compute(
    source: Mapping[str, Sequence[Value]],
    *,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Sequence[tuple[str, str] | DataField],
    items: Mapping[str, Sequence[Item]] | None = None,
    shared_items: Mapping[str, Sequence[Value]] | None = None,
    date1904: bool = False,
    order: Literal["refresh", "build"] = "refresh",
    platform: str | xlformat.Platform | None = None,
    fields: Mapping[str, Field] | None = None,
    pages: Mapping[str, int | None] | None = None,
    grand_totals_for_rows: bool = True,
    grand_totals_for_columns: bool = True,
    regional_settings: xlformat.RegionalSettings | None = None,
    values_axis: Literal["rows", "columns"] = "columns",
    values_position: int | None = None,
    calculated_fields: Mapping[str, str] | None = None,
    calculated_items: Sequence[CalculatedItem] = (),
    now: dt.datetime | None = None,
    sort_using_custom_lists: bool = True,
    quirks: Quirks | None = None,
) -> PivotResult:
    """What a refresh of a pivot table gives, or with ``order="build"`` a new one.

    The least it takes is the source, the row fields and the data fields; a refresh also takes the
    items and shared items the table holds, which decide the order of what it gives. Excel's rules
    are in the module docstring.

    The grand totals' flags are named as Excel's UI and object model name them (capture
    ``pivot_grand_totals``: PivotTable Design > Grand Totals, the PivotTable Options dialog,
    ``RowGrand`` and ``ColumnGrand``, both platforms): grand totals *for rows* are the column at
    the right that totals each row. The file format, and libraries that follow it (xlio among
    them), name the same settings the other way round: its ``rowGrandTotals`` is the row at the
    bottom, here ``grand_totals_for_columns``. Excel's four Grand Totals choices:

    ================================  =========================  ============================
    PivotTable Design > Grand Totals  ``grand_totals_for_rows``  ``grand_totals_for_columns``
    ================================  =========================  ============================
    Off for Rows and Columns          ``False``                  ``False``
    On for Rows and Columns           ``True``                   ``True``
    On for Rows Only                  ``True``                   ``False``
    On for Columns Only               ``False``                  ``True``
    ================================  =========================  ============================

    Args:
        source: The source range's columns by field name (its header), each the same length:
            the records, top to bottom.
        rows: The row fields, outermost first.
        columns: The column fields, outermost first.
        values: The data fields in their order: :class:`DataField`, or ``(field, function)``
            for one shown as it is (functions: ``DataField.function``).
        items: Each axis field's items as the pivot holds them now (``Item.shared`` indexing
            ``shared_items``). A field left out is not a field given ``[]``: leave out one just put
            on the table, whose items come sorted, as a build's; give ``[]`` for one in the table
            whose file lists no items, which come as the source first shows them (module docstring,
            "Item order"). A grouped base field's own items may be given too, and those of any field
            on no axis (a slicer's or a timeline's, ``[]`` for a new one's); a field of groups there
            needs its ``Field.grouping`` in ``fields``. In the table, a hidden item's records are
            left out; off it, only where a slicer hid it (``Field.hidden_by_slicer``).
        shared_items: Each axis field's shared items as the cache holds them now, and those of
            a column a grouping reads, by hand (which ``Grouping.discrete`` indexes) or by
            periods or ranges: their kinds of values tell whether the grouping stays (module
            docstring, "A grouping removed"); left out, they are taken as dates or numbers alone.
            A months field's items are known by their texts' places here or among the texts the
            groups have now. An item of neither, as in a file saved under other regional settings
            whose field groups its own column (the dates are its shared items), is known by its
            own place (``Item.shared``) where the items can only be a months field's, and raises
            ``UnsupportedError`` otherwise.
        date1904: The workbook's date system, for a date summed as its serial.
        order: ``"refresh"``, Excel's refresh of the pivot; ``"build"``, a new pivot as Excel
            builds it, its items sorted (module docstring), which takes neither ``items`` nor
            ``shared_items``.
        platform: The platform whose order of text a build or a sorted field sorts by
            (``sort_key``); ``None`` for the default.
        fields: Each axis field's settings (:class:`Field`); a field left out has the defaults.
            Their order is the order in which the value filters of different fields apply
            (``Field.filters``): a caller reading a file gives the fields in the order of
            the file's filters.
        pages: The page fields, each to the position of the item it shows in its ``items``,
            or ``None`` for all of them. A page field has items and shared items as an axis
            field does.
        grand_totals_for_rows: The Grand Total column at the right, which totals each row
            across: the column lines end with a grand total, where there are column fields
            (Excel's "On for Rows Only", "Show grand totals for rows", ``PivotTable.RowGrand``;
            the file's ``colGrandTotals``).
        grand_totals_for_columns: The Grand Total row at the bottom, which totals each column:
            the row lines end with a grand total (Excel's "On for Columns Only", "Show grand
            totals for columns", ``PivotTable.ColumnGrand``; the file's ``rowGrandTotals``).
        regional_settings: The viewer's regional settings, an ``xlformat.RegionalSettings``
            (``RegionalSettings("de-DE")``). They decide the texts of date groups (the names of
            months, a day's and an hour's form, the short date in ``<``, ``>`` and day steps); the
            names of days and months that sort by the calendar, beside the English ones, and the
            week's first day among them; by the region's language, the order of the other texts; and
            the form in which a label filter tests an item's number or date. A field they do not
            state is its region's for the platform; ``None`` is the platform's en-US preset.
        values_axis: Where Σ Values is, with two data fields or more: ``"rows"`` or
            ``"columns"`` (``dataOnRows``).
        values_position: Its position among that axis's fields (``dataPosition``); ``None``:
            last.
        calculated_fields: Each calculated field's formula by its name, with or without a
            leading ``=`` (xlio's ``CacheField.formula`` gives it without, as the file stores
            it); a data field names one as it names a source column.
        calculated_items: The calculated items (:class:`CalculatedItem`), in the file's order
            (``calculatedItems``), which decides where two of them meet; each is an item of its
            field, in ``items`` and ``shared_items`` as the pivot holds it. A build adds each to
            the table it makes, in this order.
        now: The moment of the refresh: the day the relative date filters (``date_today``,
            ``date_this_week`` ...) count from, and ``TODAY`` and ``NOW`` in calculated fields
            and items; ``None``: the system's local time, read once.
        sort_using_custom_lists: A build and a sorted field order names of months and days by
            Excel's custom lists (``PivotTable.SortUsingCustomLists``, "Use Custom Lists when
            sorting" in the PivotTable Options dialog, the file's ``customListSort``).
        quirks: Which Excel quirks to reproduce (:class:`xlrecalc.Quirks`); ``None``: all, as
            Excel shows the table.

    Raises:
        UnsupportedError: A function other than those above; a value shown relative to a column
            field with subtotals beside two data fields or more; a build with a field grouped by
            hand, or a field grouped by hand over one grouped by ranges or periods; a filter in a
            shape no capture settles (module docstring, "Filters refused"); a calculated item's
            formula Excel does not open; names of two custom lists sorted; items, shared items or
            settings (but filters alone) of a field that is no source column and has no grouping
            given; hidden groups by hand, on no axis, of a field with calculated items; a table of
            more than
            10,000,000 cells where every one holds a value: lines of rows times lines of columns
            times the data fields shown as another value or calculated, or beside calculated items.
        ValueError: A field the source lacks, columns of different lengths, a field on two axes or
            twice on one, a page field showing an item it does not have, a field sorted by a data
            field or at a field there is none of, an unknown ``order``, ``sort``, ``form``,
            ``show_as``, subtotal function or ``values_axis``, a ``values_position`` past its axis's
            fields, a build given ``items`` or ``shared_items``, a value shown relative to no field
            or one not named here, or to an item with no base item, or a field grouped by hand whose
            ``discrete`` is not one group for each of its base's shared items, or points past its
            ``items``; a filter of no kind :class:`Filter` lists, without the values or the
            ``data_field`` its kind takes, or a Top 10 filter keeping a count that is not a whole
            number from 1 or a percent outside 0 to 100.
    """
    from xlrecalc._evaluate import UnsupportedError
    from xlrecalc._platform import resolve

    platform_name, regional = resolve(platform, regional_settings)
    collated = text_order(platform_name, regional.region)
    quirks = Quirks.EXCEL if quirks is None else quirks
    by_lists = _lists(regional) if sort_using_custom_lists else ()
    settings = dict(fields or {})
    page_fields = dict(pages or {})
    groupings = {name: f.grouping for name, f in settings.items() if f.grouping is not None}
    by_hand = {g.base for g in groupings.values() if g.by == "discrete"}
    bases = {g.base for g in groupings.values() if g.by != "discrete"} - set(groupings)
    axes = (*rows, *columns, *page_fields)
    data = [v if isinstance(v, DataField) else DataField(v[0], v[1]) for v in values]  # type: ignore[arg-type]
    n = None
    calculated = dict(calculated_fields or {})
    citems = list(calculated_items)
    _check_given(source, axes, settings, items or {}, shared_items or {}, calculated, len(data))
    lost = _ungrouped(groupings, source, shared_items or {}) if order == "refresh" else ()
    if lost:
        return _without_groups(
            lost, groupings, source, settings, rows=rows, columns=columns, pages=page_fields,
            values=data, values_axis=values_axis, values_position=values_position,
            items=items or {}, shared_items=shared_items or {}, date1904=date1904,
            platform=platform, grand_totals_for_rows=grand_totals_for_rows,
            grand_totals_for_columns=grand_totals_for_columns,
            regional_settings=regional_settings, calculated_fields=calculated,
            calculated_items=citems, now=now, sort_using_custom_lists=sort_using_custom_lists,
            quirks=quirks,
        )  # fmt: skip
    named: dict[str, list[str]] = {}  # each field's calculated items' names
    for each_item in citems:
        named.setdefault(each_item.field, []).append(each_item.name)
    for name in (*axes, *(d.field for d in data if d.field not in calculated)):
        read = source.get(groupings[name].base if name in groupings else name)
        if read is None:
            raise ValueError(f"no source column named {name!r}")
        if n is None:
            n = len(read)
        elif len(read) != n:
            raise ValueError("the source's columns differ in length")
    if order not in ("refresh", "build"):
        raise ValueError(f"order is 'refresh' or 'build', not {order!r}")
    if order == "build" and (items or shared_items):
        raise ValueError("a build takes neither items nor shared_items")
    if order == "build" and by_hand:
        raise UnsupportedError("a build of a pivot table with a field grouped by hand")
    over = sorted(by_hand & (bases | set(groupings)))  # Excel's Group regroups those instead
    if over:
        raise UnsupportedError(f"a field grouped by hand over {over[0]!r}, grouped by ranges")
    for each in data:
        if each.function not in _FUNCTIONS | _MORE:
            raise UnsupportedError(f"a pivot's data field summarized by {each.function}")
    _check_shown(data, rows, columns, settings, {*source, *axes, *settings, *calculated})
    on = values_axis
    if on not in ("rows", "columns"):
        raise ValueError(f"values_axis is 'rows' or 'columns', not {on!r}")
    along = rows if on == "rows" else columns
    at = len(along) if values_position is None else values_position
    if not 0 <= at <= len(along):
        raise ValueError(f"no position {at} among the {len(along)} {on} fields")
    shown_twice = len(data) > 1
    records = n or 0
    new_items: dict[str, tuple[Item, ...]] = {}
    new_shared: dict[str, tuple[Value, ...]] = {}

    def was_dates(name: str) -> bool:
        """Whether a field held dates alone before, whose items gone a refresh drops."""
        known = [i.value for i in (items or {}).get(name, ()) if not i.missing]
        known = known or list((shared_items or {}).get(name, ()))
        plain = [v for v in known if v not in named.get(name, ())]  # no calculated item
        return _dates_alone(plain or source[name])

    groups: dict[str, GroupResult] = {}
    positions: dict[str, list[int]] = {}  # per axis field, each record's item position
    off_axis: dict[str, list[int]] = {}  # the same of each field on no axis with items
    # groups on no axis that a slicer chooses among: refreshed as an axis's are
    sliced = [name for name in items or {} if name in groupings and name not in axes]
    moves: dict[str, list[int | None]] = {}  # where each old item is now, by field; None: dropped
    unsliced = [name for name in groupings if name not in axes and name not in sliced]
    for name in (*axes, *sliced, *unsliced):
        old = list((items or {}).get(name, ()))
        old_shared = list((shared_items or {}).get(name, ()))
        mine = named.get(name, [])
        placed = [(k, item) for k, item in enumerate(old) if item.value in mine]
        old = [item for item in old if item.value not in mine]
        old_shared = [v for v in old_shared if v not in mine]
        field = settings.get(name, _DEFAULT)
        keys_of: Sequence[Value] = source.get(name, ())
        grouped = None
        if field.grouping is not None and field.grouping.by == "discrete":
            base = field.grouping.base
            old_base = list((shared_items or {}).get(base, ()))
            drop = was_dates(base)  # its vanished dates dropped, as any such field's
            _, base_shared, _ = _field(source[base], [], old_base, platform_name, None, None, drop)
            left = {identity(v) for v in base_shared}
            if not drop and any(identity(v) not in left for v in old_base):
                raise UnsupportedError(f"an item dropped from {base!r}, which is grouped by hand")
            grouped = _grouping.by_hand(field.grouping, source[base], old_base, base_shared)
            groups[name] = grouped.result
            keys_of = grouped.column
            new_shared.setdefault(base, base_shared)
        elif field.grouping is not None:
            grouped = _grouping.groups(
                field.grouping, source[field.grouping.base], date1904, regional,
                in_place=field.grouping.base == name, platform=platform_name,
            )  # fmt: skip
            groups[name] = grouped.result
            keys_of = grouped.column
            if grouped.positional:
                old = _relabelled(name, old, old_shared, grouped.items)
        if name in unsliced:  # its groups alone, which the pivot's cache holds all the same
            continue
        # a build's fields, and one just put on the table, are sorted (capture pivot_moved); one
        # whose file lists no items is not (capture pivot_unlisted)
        fresh = order == "build" or (grouped is None and name not in (items or {}))
        sort = field.sort if field.sort != "manual" else "ascending" if fresh else None
        if field.sort_by is not None:  # sorted by values: the lines, not the items
            sort = "ascending" if fresh else None
        dates = grouped is None and was_dates(name)
        # a field of dates alone drops the items no record has, as a base field does
        by = field.grouping.by if field.grouping is not None else None
        if grouped is not None and by != "discrete" and field.sort == "manual":
            sort = None  # a build leaves the groups in their own order
        places = off_axis if name in sliced else positions
        new_items[name], new_shared[name], places[name] = _field(
            keys_of, old, old_shared, collated, sort, grouped, name in bases or dates, by,
            by_lists, field.include_new_items, field.hidden_by_slicer,
            any(item.value in mine and not item.hidden for item in (items or {}).get(name, ())),
        )  # fmt: skip
        if grouped is None:
            left = {identity(item.value) for item in new_items[name]}
            everyone = list((items or {}).get(name, ()))
            dropped = [
                k for k, item in enumerate(everyone)
                if item.value not in mine and identity(item.value) not in left
            ]  # fmt: skip
            if dropped:
                placed = [(k - len([j for j in dropped if j < k]), item) for k, item in placed]
        if mine:  # calculated items in their places, their shared items last
            new_items[name], new_shared[name], positions[name] = _with_calculated(
                new_items[name],
                new_shared[name],
                positions[name],
                mine,
                placed,
                field.sort if field.sort != "manual" and field.sort_by is None else None,
                collated,
                by_lists,
            )
        if name not in sliced and (items or {}).get(name):
            where = {identity(item.value): k for k, item in enumerate(new_items[name])}
            given = old if grouped is not None and grouped.positional else (items or {})[name]
            moves[name] = [where.get(identity(item.value)) for item in given]
    for name in groupings:  # a source column grouped by itself: the source's values anew
        if name in source:
            _, new_shared[name], _ = _field(source[name], [], [], platform_name, None, None, True)
    for name in bases:  # a grouped source column no axis shows: its own items all the same
        if name in new_items or name not in source:
            continue
        made, new_shared[name], at_items = _field(
            source[name], list((items or {}).get(name, ())), [], collated, None, None, True,
            include_new=settings.get(name, _DEFAULT).include_new_items,
            sliced=settings.get(name, _DEFAULT).hidden_by_slicer,
        )  # fmt: skip
        if (items or {}).get(name):
            new_items[name], off_axis[name] = made, at_items
    for name in by_hand:  # a base grouped by hand on no axis: its own items all the same
        if name not in new_items and (items or {}).get(name):
            old_shared = list((shared_items or {}).get(name, ()))
            new_items[name], new_shared[name], off_axis[name] = _field(
                source[name], list((items or {})[name]), old_shared, collated, None, None,
                was_dates(name), None, by_lists, settings.get(name, _DEFAULT).include_new_items,
                settings.get(name, _DEFAULT).hidden_by_slicer,
            )  # fmt: skip
    for name, given in (items or {}).items():  # on no axis (a slicer's field): sorted anew
        if name in new_items or name in groupings or name not in source:
            continue
        old_shared = list((shared_items or {}).get(name, ()))
        new_items[name], new_shared[name], off_axis[name] = _field(
            source[name], list(given), old_shared, collated, "ascending", None,
            was_dates(name), None, by_lists, settings.get(name, _DEFAULT).include_new_items,
                settings.get(name, _DEFAULT).hidden_by_slicer,
        )  # fmt: skip
    clock = now if now is not None else dt.datetime.now()
    flags, by_values, labeled = _filtered(
        settings, source, records, rows=rows, columns=columns, pages=page_fields,
        positions=positions, items=new_items, data=data, date1904=date1904,
        owners=set(named), platform=platform_name, regional_settings=regional,
        today=clock.date(), quirks=quirks, values_before=(on, at) if shown_twice else None,
    )  # fmt: skip
    data = list(data)
    for name, spots in moves.items():  # positions given in the old items (capture pivot_gone)

        def moved(k: int, what: str, spots: list[int | None] = spots) -> int | None:
            if not 0 <= k < len(spots):
                raise ValueError(f"{what} item {k}, of {len(spots)}")
            return spots[k]

        chosen = page_fields.get(name)
        if chosen is not None:  # its item dropped, the page shows them all
            page_fields[name] = moved(chosen, f"page field {name!r} shows")
        for at_one, one in enumerate(data):
            if one.base_field == name and isinstance(one.base_item, int):
                base_item = (  # past the items, it is none of them: #N/A
                    spots[one.base_item] if 0 <= one.base_item < len(spots) else one.base_item
                )
                data[at_one] = (  # its base item dropped, the values are shown as they are
                    DataField(one.field, one.function)
                    if base_item is None
                    else dataclasses.replace(one, base_item=base_item)
                )
        for other, own in list(settings.items()):  # a sort keeps the place, whichever item is there
            place = (own.sort_at or {}).get(name)
            if place is not None:
                moved(place, f"{other!r} is sorted at {name!r}'s")
                if place >= len(new_items[name]):
                    settings[other] = dataclasses.replace(
                        own, sort="manual", sort_by=None, sort_at=None
                    )
    for name, k in page_fields.items():  # a chosen item gone: the next one with records
        found = new_items[name]
        if k is not None and not 0 <= k < len(found):
            raise ValueError(f"page field {name!r} shows item {k}, of {len(found)}")
        if k is not None and found[k].missing and settings.get(name, _DEFAULT).hidden_by_slicer:
            page_fields[name] = None  # its slicer shows all
        elif k is not None and found[k].missing:
            ahead = [(k + step) % len(found) for step in range(len(found))]
            page_fields[name] = next((j for j in ahead if not found[j].missing), k)
    real = list(range(records))  # each record's own, a calculated item's copies included
    if citems:
        _check_citems(
            citems, data, rows, columns, page_fields, settings, calculated, values_axis == "rows",
        )  # fmt: skip
        for name in sliced:
            base = groupings[name].base
            chosen = settings[name].hidden_by_slicer and any(i.hidden for i in new_items[name])
            if base in named and chosen:
                raise UnsupportedError(
                    f"items of {name!r} hidden on no axis, beside {base!r}'s calculated items"
                )
        engine = _citems.Items(
            [(ci.field, ci.name, ci.formula) for ci in citems],
            {f: [_name(i.value) for i in new_items[f]] for f in new_items},
            [*source, *named], platform_name, clock, quirks,
        )  # fmt: skip
        follows = _follows(groupings, set(named), new_items, new_shared, groups)
        real = _copies(
            citems,
            engine,
            new_items,
            positions,
            real,
            {fs[0] for fs in (rows, columns) if len(fs) == 1},
            follows,
        )

    beside = [own for name, own in flags.items() if not citems or name not in positions]
    passing = [all(own) for own in zip(*beside, strict=True)] or [True] * records

    def passes(i: int) -> bool:
        r = real[i]
        return (
            # off the table a slicer's choice alone filters (capture pivot_group_slicers)
            all(
                not new_items[name][at[r]].hidden
                for name, at in off_axis.items()
                if settings.get(name, _DEFAULT).hidden_by_slicer
            )
            and all(
                not new_items[name][positions[name][i]].hidden
                and (k is None or positions[name][i] == k)
                for name, k in page_fields.items()
            )
            and passing[r]
        )

    def stays(i: int) -> bool:
        """Its items hidden by no one, and beside calculated items kept by each field's filters.

        There a filter leaves an item's cells to the formulas that name it, as a hidden item's
        are, and a calculated item is tested as an item.
        """
        return all(not new_items[name][positions[name][i]].hidden for name in axes) and (
            not citems
            or all(
                positions[name][i] in labeled[name] if name in labeled else own[real[i]]
                for name, own in flags.items()
                if name in positions
            )
        )

    # what a calculated item's reference reads
    pool = _compacted(records, {i for i in range(records) if passes(i)})
    keep = [i for i in range(len(real)) if passes(i) and stays(i)]
    if not citems:
        keep = _compacted(records, set(keep))
    formulas = (
        _calc.Calculated(calculated, list(source), platform_name, clock, quirks)
        if calculated
        else None
    )
    # A total of totals leaves out its innermost rows holding no number of its data field, where a
    # max, min or product is kept (module docstring, "Max, min and product beside others").
    cutting = (
        quirks.pivot_incomplete_totals
        and bool(rows and columns)
        and not _ABSORBING.isdisjoint(
            [*(d.function for d in data), *(f for n in rows for f in _by_functions(settings, n))]
        )
    )
    collapsing = {
        n: {k for k, item in enumerate(new_items[n]) if not item.show_details}
        for n in (*rows, *columns)
    }

    def innermost(fields: Sequence[str], members: Mapping[str, int]) -> bool:
        """A line at these items is an innermost one: all its axis's, or down to one collapsed."""
        for f in fields:
            if f not in members:
                return False
            if members[f] in collapsing[f]:
                return True
        return True

    cells = None
    if citems:
        cells = _Cells(
            data, citems, engine, rows, columns, positions, new_items, source, pool, date1904,
            formulas, follows, cutting,
        )  # fmt: skip

    @functools.cache
    def row_of(i: int) -> tuple[int, ...]:
        """A record's innermost row."""
        out = []
        for f in rows:
            out.append(positions[f][i])
            if out[-1] in collapsing[f]:
                break
        return tuple(out)

    def solid(name: str, subset: list[int]) -> list[int]:
        """``subset`` without the records of the innermost rows that hold no number there."""
        column = source[name]
        full = {
            row_of(i)
            for i in subset
            if isinstance(column[i], ErrorValue) or _number(column[i], date1904) is not None
        }
        return [i for i in subset if row_of(i) in full]

    def whole(by: DataField, subset: list[int], members: Mapping[str, int]) -> Value:
        """A data field's value at some items, over their records, as the table's line has it."""
        if cutting and not innermost(rows, members) and not innermost(columns, members):
            subset = solid(by.field, subset)
        return _cell(source[by.field], subset, by.function, date1904, quirks) if subset else None

    laid = {"rows": keep, "columns": keep}  # each axis's lines: its own value filters alone

    def total(axis: str, d: int, subset: list[int], depth: int) -> Value:
        """An item's total for a data field, over its records (``subset``) the other axis shows.

        ``depth``: how many of its axis's fields the item and those outside it are.

        0 where the value filters of the other axis left none (capture ``pivot_filter_axes``).
        """
        by = data[d]
        own = (rows if axis == "rows" else columns)[:depth]
        members = {f: positions[f][subset[0]] for f in own}
        if cells is None:
            shown = [i for i in subset if i in kept_now]
            if formulas is not None and by.field in calculated:
                return _calculated_over(formulas, by.field, shown, source, date1904)
            if not shown:
                return 0.0
            return whole(by, shown, members)
        if axis == "rows":
            pair = cells.tuples(rows, subset), cells.tuples(columns, laid["columns"])
        else:
            pair = cells.tuples(rows, laid["rows"]), cells.tuples(columns, subset)
        totals = not innermost(rows, members) and not innermost(columns, members)
        got = cells.combined(d, *pair, totals)
        return 0.0 if got is None and not any(i in kept_now for i in subset) else got

    valued: dict[str, set[tuple[tuple[int, ...], int]]] = {}  # each group's items kept
    for name, rule in by_values:  # value filters, in the file's order, over what is left
        axis, fields_of = ("rows", rows) if name in rows else ("columns", columns)
        outer = fields_of[: fields_of.index(name)]
        kept_now = set(keep)
        laid[axis], valued[name] = _by_values(
            name,
            rule,
            laid[axis],
            outer,
            positions,
            functools.partial(total, axis, depth=len(outer) + 1),
        )
        there = set(laid[axis])
        keep = [i for i in keep if i in there]
    kept_records = {name: tuple(own) for name, own in flags.items()}

    def arrange(name: str, shown: list[int], by_item: dict[int, list[int]]) -> list[int]:
        """A field's items in a group, sorted by a data field's values where it says so."""
        field = settings.get(name, _DEFAULT)
        if field.sort_by is None or field.sort == "manual":
            return shown
        if cells is not None:  # by the cells, calculated items' included (capture pivot_citem)
            own, other = (rows, columns) if name in rows else (columns, rows)
            area = [
                i for i in keep
                if all(positions[f][i] == k for f, k in (field.sort_at or {}).items())
            ]  # fmt: skip
            across = cells.tuples(other, area)
            keys = {}
            for k in shown:
                mine = cells.tuples(own, by_item[k])
                pair = (mine, across) if own is rows else (across, mine)
                at_item = {f: positions[f][by_item[k][0]] for f in own[: own.index(name) + 1]}
                at_item |= dict(field.sort_at or {})
                totals = not innermost(rows, at_item) and not innermost(columns, at_item)
                keys[k] = cells.combined(field.sort_by, *pair, totals)
            return _sorted_by_values(shown, keys, field.sort == "descending")
        by = data[field.sort_by]
        if by.base_item in ("previous", "next"):
            return shown  # shown relative to a previous or next item: Excel drops the sort
        scope = set(keep)
        for other, k in (field.sort_at or {}).items():
            scope &= {i for i in keep if positions[other][i] == k}
        keys = {}
        for k in shown:
            subset = [i for i in by_item[k] if i in scope]
            if formulas is not None and by.field in calculated:
                keys[k] = _calculated_over(formulas, by.field, subset, source, date1904)
            elif subset:
                own = rows if name in rows else columns
                members = {f: positions[f][subset[0]] for f in own[: own.index(name) + 1]}
                keys[k] = whole(by, subset, members | dict(field.sort_at or {}))
            else:
                keys[k] = None
        return _sorted_by_values(shown, keys, field.sort == "descending")

    def last(axis: str, fields: Sequence[str]) -> bool:
        """The values field follows the axis's innermost field."""
        return shown_twice and on == axis and at == len(fields)

    def admits(name: str, prefix: tuple[int, ...], k: int) -> bool:
        """An item with no records there has a line (module docstring, "Items with no data").

        Its field shows items with no data and no label filter leaves it out, nor a value
        filter, which keeps none such.
        """
        return (
            settings.get(name, _DEFAULT).show_items_with_no_data
            and k in labeled.get(name, {k})
            and (name not in valued or (prefix, k) in valued[name])
        )

    def lists(name: str, k: int) -> bool:
        """An innermost field's item has lines for its subtotals by function.

        A record has it, whatever the other fields leave out, and its own filters keep it
        (capture ``pivot_shapes``).
        """
        axis = rows if name in rows else columns
        if any(filtered in axis for filtered, _ in by_values):
            return False  # a value filter on its axis leaves no such line
        return k in having(name)

    @functools.cache
    def having(name: str) -> set[int]:
        """The items of a field that a record its own filters keep has."""
        own, at = flags.get(name), positions[name]
        return {at[i] for i, r in enumerate(real) if own is None or own[r]}

    row_axis = _axis(
        rows, settings, positions, new_items, laid["rows"], rows=True,
        grand=grand_totals_for_columns,
        arrange=arrange, inner=not last("rows", rows),
        below=at if shown_twice and on == "rows" else 0, admits=admits, lists=lists,
    )  # fmt: skip
    col_axis = _axis(
        columns, settings, positions, new_items, laid["columns"], rows=False,
        grand=grand_totals_for_rows,
        arrange=arrange, inner=not last("columns", columns), admits=admits,
        lists=lists,
    )  # fmt: skip
    if citems:
        assert cells is not None
        return dataclasses.replace(
            _with_items(cells, row_axis, col_axis, new_items, new_shared, groups),
            calculated_items=tuple(
                dataclasses.replace(c, formula=engine.text[(c.field, c.name)]) for c in citems
            ),
            kept_records=kept_records,
        )
    # subtotals by another function beside the count's, where no data field sums
    others = {f for n in rows for f in _by_functions(settings, n) if f != "count"}
    # All that a subtotal by function of a field inside the values field has in the totals across
    # the other axis, the innermost field's apart: the statistics the data fields keep, and those
    # the innermost field's own functions and the fields' outside need
    # (``Quirks.pivot_wrong_subtotals``; capture pivot_values_first).
    faulty = shown_twice and quirks.pivot_wrong_subtotals
    along = rows if on == "rows" else columns
    asked = {f for n in (*along[:at], *along[at:][-1:]) for f in _by_functions(settings, n)}
    held: frozenset[str] = frozenset().union(*(
        _KEEPS["sum"] if d.field in calculated else _KEEPS.get(d.function, ()) for d in data
    ), *(_KEEPS.get(f, ()) for f in asked))  # fmt: skip
    # the functions such totals take an error from
    with_totals = others & asked if faulty and on == "rows" and columns else others
    # a data field that is no count: the totals of counts take an error from their records
    loud = any(d.function not in ("count", "count_numbers") or d.field in calculated for d in data)

    def short(r: int, c: int) -> str | None:
        """The function of a subtotal that has only the data fields' statistics, or ``None``."""
        line, across, whole = (
            (row_axis.lines[r], col_axis.lines[c], col_axis.leaf(c))
            if on == "rows"
            else (col_axis.lines[c], row_axis.lines[r], row_axis.leaf(r))
        )
        if not faulty or not (rows and columns) or whole or across.function is not None:
            return None
        return line.function if at < len(line.members) < len(along) else None

    out: dict[tuple[int, int, int], Value] = {}
    unverified: set[tuple[int, int, int]] = set()
    # The records of each pair of lines that has some: what follows goes by these, not by every
    # row against every column, most of which are empty in a wide table.
    _bounded(row_axis, col_axis, len([  # the data fields with a value in an empty cell
        d for d in data if d.field in calculated or d.show_as != "no_calculation"
    ]))  # fmt: skip
    columns_of: dict[int, list[int]] = {}
    for c, line_records in enumerate(col_axis.records):
        for i in line_records:
            columns_of.setdefault(i, []).append(c)
    held_by: dict[tuple[int, int], list[int]] = {}
    for r, line_records in enumerate(row_axis.records):
        for i in line_records:
            for c in columns_of.get(i, ()):
                held_by.setdefault((r, c), []).append(i)
    plain = all(d.function == "sum" for d in data) and not any(
        _by_functions(settings, n) for n in (*rows, *columns)
    )

    def added(
        r: int,
        c: int,
        subset: list[int],
        column: Sequence[Value],
        cell: Callable[[int, int], Value] | None,
    ) -> Value:
        """A total's sum in the order Excel adds it (module docstring, "Sum").

        ``cell`` gives a Sum's cells; ``None`` for the sum an average divides.
        """
        if row_axis.leaf(r) or col_axis.leaf(c):
            if cell is not None and plain:
                if row_axis.leaf(r):
                    return _add([cell(r, y) for y, _ in col_axis.split(c, subset)], quirks)
                return _add([cell(x, c) for x, _ in row_axis.split(r, subset)], quirks)
            place = (col_axis.cells_of(c) if row_axis.leaf(r) else row_axis.cells_of(r)).get
            ordered = sorted(subset, key=lambda i: place(i, 0))
            return _cell(column, ordered, "sum", date1904, quirks)
        under = row_axis.split(r, subset)
        if cell is not None:
            return _add([cell(x, c) for x, _ in under], quirks)
        return _add([added(x, c, part, column, None) for x, part in under], quirks)

    @functools.cache
    def summed(name: str, r: int, c: int) -> Value:
        """A field's Sum at a line pair, as a Sum data field's, for a calculated field."""
        subset = held_by.get((r, c))
        if not subset:
            return None
        if (row_axis.leaf(r) and col_axis.leaf(c)) or _first_error(source[name], subset):
            return _cell(source[name], subset, "sum", date1904, quirks)
        return added(r, c, subset, source[name], None)

    def multiplied(r: int, c: int, subset: list[int], column: Sequence[Value]) -> Value:
        """A product, its numbers in the order Excel multiplies them (module docstring)."""
        if row_axis.leaf(r) or col_axis.leaf(c):
            place = (col_axis.cells_of(c) if row_axis.leaf(r) else row_axis.cells_of(r)).get
            ordered = sorted(subset, key=lambda i: place(i, 0))
            return _by_function(column, ordered, "product", date1904, quirks)
        product, some = 1.0, False
        for x, part in row_axis.split(r, subset):
            if any(_number(column[i], date1904) is not None for i in part):
                value = multiplied(x, c, part, column)
                if not isinstance(value, float):
                    return value  # past the largest number: #NUM!
                product, some = product * value, True
        if not some:
            return _by_function(column, subset, "product", date1904, quirks)
        return product if math.isfinite(product) else ErrorValue.NUM

    for d, spec in enumerate(data):
        name, function = spec.field, spec.function
        if formulas is not None and name in calculated:
            raw = {
                (r, c): _calculated(
                    formulas,
                    name,
                    r,
                    c,
                    row_axis,
                    col_axis,
                    summed,
                    whatever=short(r, c) is not None,
                )
                for r in range(len(row_axis.lines))
                for c in range(len(col_axis.lines))
            }
            if spec.show_as != "no_calculation":
                raw = _shown(spec, raw, row_axis, col_axis, rows, columns, unverified, d)
            for (r, c), v in raw.items():
                out[(r, c, d)] = v
            continue
        column = source[name]
        cache: dict[tuple[int, int], Value] = {}

        def value(
            r: int,
            c: int,
            d: int = d,
            column: Sequence[Value] = column,
            name: str = name,
            function: str = function,
            cache: dict[tuple[int, int], Value] = cache,
        ) -> Value:
            got = cache.get((r, c), _UNSET)
            if got is not _UNSET:
                return got  # type: ignore[return-value]
            if row_axis.empty[r] or col_axis.empty[c]:
                result: Value = None
            else:
                subset = held_by.get((r, c), [])
                if cutting and not row_axis.leaf(r) and not col_axis.leaf(c):
                    subset = solid(name, subset)
                by = row_axis.lines[r].function or col_axis.lines[c].function
                if not subset:
                    result = None
                elif (row_axis.lines[r].function and col_axis.lines[c].function
                      and row_axis.lines[r].function != col_axis.lines[c].function):  # fmt: skip
                    result = None  # two subtotals by different functions cross: an empty cell
                elif (function_of := short(r, c)) is not None:
                    result = _from_held(column, subset, function_of, held, date1904, quirks)
                elif by is not None:
                    error = _first_error(column, subset)
                    if by == "count" and error is not None:  # as a count's total
                        result = error if loud or others else _count(column, subset)
                        if not loud and (others == {"count_numbers"} or col_axis.lines[c].function):
                            unverified.add((r, c, d))
                    else:
                        result = _by_function(
                            column, subset, by, date1904, quirks,
                            functools.partial(added, r, c, subset, cell=None),
                        )  # fmt: skip
                elif function == "count_numbers" and (
                    not (loud or (with_totals and col_axis.lines[c].kind == "grand"))
                    or (row_axis.leaf(r) and col_axis.leaf(c))
                    or _first_error(column, subset) is None
                ):  # a cell skips errors; a total beside another function gives the first
                    blank = all(column[i] is None for i in subset)
                    numbers = [i for i in subset if _number(column[i], date1904) is not None]
                    result = None if blank else float(len(numbers))
                elif function == "product" and _first_error(column, subset) is None:
                    result = multiplied(r, c, subset, column)
                elif function in _MORE:
                    result = _by_function(
                        column, subset, function, date1904, quirks,
                        None
                        if row_axis.leaf(r) and col_axis.leaf(c)
                        else functools.partial(added, r, c, subset, cell=None),
                    )  # fmt: skip
                elif (
                    function == "average"
                    and not (row_axis.leaf(r) and col_axis.leaf(c))
                    and _first_error(column, subset) is None
                    and (n := len([i for i in subset if _number(column[i], date1904) is not None]))
                    and isinstance(total := added(r, c, subset, column, None), float)
                ):
                    result = total / n
                elif (row_axis.leaf(r) and col_axis.leaf(c)) or function not in ("sum", "count"):
                    result = _cell(column, subset, function, date1904, quirks)
                else:
                    error = _first_error(column, subset)
                    if error is not None and (function == "sum" or loud):
                        result = error
                    elif error is not None and with_totals and col_axis.lines[c].kind == "grand":
                        result = error  # but the grand total row's counts (capture pivot_gone)
                        if with_totals == {"count_numbers"}:
                            unverified.add((r, c, d))
                    elif function == "count":
                        result = _count(column, subset)
                    else:
                        result = added(r, c, subset, column, value)
            cache[(r, c)] = result
            return result

        raw = {pair: value(*pair) for pair in held_by}
        if spec.show_as != "no_calculation":  # an empty cell may be shown as a value
            raw = {(r, c): raw.get((r, c)) for r in range(len(row_axis.lines))
                   for c in range(len(col_axis.lines))}  # fmt: skip
            raw = _shown(spec, raw, row_axis, col_axis, rows, columns, unverified, d)
        for (r, c), v in raw.items():
            out[(r, c, d)] = v
    row_at = [k for k in range(len(row_axis.lines)) if k not in row_axis.hidden]
    col_at = [k for k in range(len(col_axis.lines)) if k not in col_axis.hidden]
    return PivotResult(
        new_items,
        new_shared,
        tuple(row_axis.lines[k] for k in row_at),
        tuple(col_axis.lines[k] for k in col_at),
        _placed(out, row_at, col_at, len(data)),
        frozenset(
            (row_at.index(r), col_at.index(c), d)
            for r, c, d in unverified
            if r in row_at and c in col_at
        ),
        groups,
        kept_records=kept_records,
    )


class _Values(dict[tuple[int, int, int], Value]):
    """A table's values by place, without its empty cells, which are ``None`` when asked for.

    A key that is no place of the table raises ``KeyError``, as in any dictionary.
    """

    size: tuple[int, int, int] = (0, 0, 0)
    """The table's: its row lines, its column lines and its data fields."""

    def __missing__(self, place: object) -> None:
        if (
            isinstance(place, tuple)
            and len(place) == 3
            and all(k in range(n) for k, n in zip(place, self.size, strict=True))
        ):
            return None
        raise KeyError(place)


def _placed(
    out: Mapping[tuple[int, int, int], Value],
    row_at: Sequence[int],
    col_at: Sequence[int],
    fields: int,
) -> _Values:
    """The values of the lines shown, by their places among those; none for an empty cell."""
    rows = {k: n for n, k in enumerate(row_at)}
    columns = {k: n for n, k in enumerate(col_at)}
    kept = [
        ((rows[r], columns[c], d), v)
        for (r, c, d), v in out.items()
        if v is not None and r in rows and c in columns
    ]
    values = _Values(sorted(kept, key=lambda x: x[0]))
    values.size = (len(row_at), len(col_at), fields)
    return values


_MAX_VALUES = 10_000_000
"""The most cells of a pivot table computed where every one holds a value."""


def _bounded(row_axis: _Axis, col_axis: _Axis, fields: int) -> None:
    """Stop before a table whose values would not fit in memory.

    Raises:
        UnsupportedError: More than ``_MAX_VALUES``.
    """
    from xlrecalc._evaluate import UnsupportedError

    rows, columns = len(row_axis.lines), len(col_axis.lines)
    if rows * columns * fields > _MAX_VALUES:
        raise UnsupportedError(
            f"a pivot table of {rows:,} rows by {columns:,} columns"
            + (f" of {fields} data fields" if fields > 1 else "")
            + f": more than {_MAX_VALUES:,} values"
        )


def _compacted(records: int, kept: set[int]) -> list[int]:
    """The records left, in the order Excel takes them after a filter.

    Each one left out is replaced by the last of the list (module docstring, "Sum").
    """
    order, end, at = list(range(records)), records, 0
    while at < end:
        if order[at] in kept:
            at += 1
        else:
            end -= 1
            order[at] = order[end]
    return order[:end]


def _kinds(column: Sequence[Value]) -> str:
    """The class of a grouped column's values: a grouping outlives a refresh while it is one."""
    dated = any(isinstance(v, dt.datetime) for v in column)
    others = {identity(v)[0] for v in column} - {"date"}
    if dated:
        return "dates" if not others else "dates and blanks" if others == {"blank"} else "mixed"
    return "numbers" if others <= {"number"} else "numbers and others"


def _ungrouped(
    groupings: Mapping[str, Grouping],
    source: Mapping[str, Sequence[Value]],
    shared: Mapping[str, Sequence[Value]],
) -> tuple[str, ...]:
    """The fields whose grouping a refresh removes.

    Grouped by periods or ranges, one whose kinds of values are of another class than its shared
    items' (``_kinds``; captures pivot_group_breaks, pivot_group_kinds); without those, one
    holding more than dates or numbers. Grouped by hand, one that held dates alone and lost a
    date of a group (capture pivot_discrete).
    """
    from xlrecalc._evaluate import UnsupportedError

    lost: dict[str, None] = {}
    for g in groupings.values():
        column = source.get(g.base, ())
        before = shared.get(g.base, ())
        if g.by != "discrete":
            new = _kinds(column)
            old = "numbers" if g.by == "range" else "dates"
            if before and all(isinstance(v, str) for v in before):  # its groups, by their names
                if str(before[0]).endswith("(blank)"):
                    old = "numbers and others" if g.by == "range" else "dates and blanks"
                elif new == "dates and blanks":
                    raise UnsupportedError(f"{g.base!r}, grouped in place, its old dates not given")
            elif before:
                old = _kinds(before)
            if new != old or new == "mixed":
                lost[g.base] = None
        elif _dates_alone(before or column):
            held = {identity(v) for v in column}
            gone = [k for k, v in enumerate(before) if identity(v) not in held]
            if any(k < len(g.discrete) and list(g.discrete).count(g.discrete[k]) > 1 for k in gone):
                lost[g.base] = None
    return tuple(lost)


def _without_groups(
    lost: tuple[str, ...],
    groupings: Mapping[str, Grouping],
    source: Mapping[str, Sequence[Value]],
    settings: Mapping[str, Field],
    *,
    rows: Sequence[str],
    columns: Sequence[str],
    pages: Mapping[str, int | None],
    values: Sequence[DataField],
    values_axis: Literal["rows", "columns"],
    values_position: int | None,
    items: Mapping[str, Sequence[Item]],
    shared_items: Mapping[str, Sequence[Value]],
    **others: Any,
) -> PivotResult:
    """The refresh of a pivot table whose grouping of the fields ``lost`` Excel removes.

    The fields of groups leave the axes; the field they grouped stays where it stood, with its
    own items, a field grouped in place with none yet (module docstring, "A grouping removed").
    """
    from xlrecalc._evaluate import UnsupportedError

    added = {n for n, g in groupings.items() if g.base in lost and n != g.base}
    in_place = {n for n, g in groupings.items() if g.base in lost and n == g.base}
    along = rows if values_axis == "rows" else columns
    if values_position is not None and added & set(along[:values_position]):
        raise UnsupportedError("a grouping removed before the values field on its axis")
    if added & {d.base_field for d in values} or any(
        added & set(f.sort_at or {}) for n, f in settings.items() if n not in added
    ):
        raise UnsupportedError("a grouping removed that a data field or a sort refers to")
    kept = {n: f for n, f in settings.items() if n not in added}
    for name in in_place:
        kept[name] = dataclasses.replace(kept[name], grouping=None)
    if any(pages.get(n) is not None for n in (*lost, *added)):
        raise UnsupportedError("a grouping removed from a page field showing one item")
    gone = added | in_place
    axes = {*rows, *columns, *pages} - added
    own = dict(items)  # the dates a record still has keep their places, on an axis
    for name in lost:
        first: dict[tuple[Any, ...], Value] = {}
        for v in source[name]:
            first.setdefault(identity(v), v)
        given = own.pop(name, ())
        if name not in axes and name not in in_place and any(i.hidden for i in given):
            own[name] = given  # a slicer's choice among its dates stays; one of groups goes
            continue
        if name not in axes or not (given or name in in_place):
            continue  # one with no items is sorted
        kept_items = [] if name in in_place else [i for i in given if identity(i.value) in first]
        own[name] = kept_items or [Item(v) for v in first.values()]
    result = compute(
        source,
        rows=[n for n in rows if n not in added],
        columns=[n for n in columns if n not in added],
        values=values,
        values_axis=values_axis,
        values_position=values_position,
        items={n: v for n, v in own.items() if n not in added},
        shared_items={n: v for n, v in shared_items.items() if n not in gone and n not in lost},
        fields=kept,
        pages={n: k for n, k in pages.items() if n not in added},
        **others,
    )
    return dataclasses.replace(result, ungrouped=lost)


def _calculated(
    formulas: _calc.Calculated,
    name: str,
    r: int,
    c: int,
    row_axis: _Axis,
    col_axis: _Axis,
    summed: Callable[[str, int, int], Value],
    whatever: bool = False,
) -> Value:
    """A calculated field's value at a line pair (capture ``pivot_calc``).

    Its formula over the Sums of the pair's own records (``summed``), 0 for a field with none;
    empty on a subtotal by function, unless ``whatever`` the line is.
    """
    if row_axis.empty[r] or col_axis.empty[c]:
        return None
    if not whatever and (row_axis.lines[r].function or col_axis.lines[c].function):
        return None

    def sums(field: str) -> Value:
        got = summed(field, r, c)
        return 0.0 if got is None else got

    return formulas.value(name, sums)  # type: ignore[no-any-return]


def _calculated_over(
    formulas: _calc.Calculated,
    name: str,
    subset: list[int],
    source: Mapping[str, Sequence[Value]],
    date1904: bool,
) -> Value:
    """A calculated field's value over records: its formula over their Sums, 0 for none."""

    def sums(field: str) -> Value:
        got = _cell(source[field], subset, "sum", date1904, formulas.quirks) if subset else None
        return 0.0 if got is None else got

    return formulas.value(name, sums)  # type: ignore[no-any-return]


def _with_calculated(
    made: tuple[Item, ...],
    shared: tuple[Value, ...],
    at: list[int],
    mine: list[str],
    placed: list[tuple[int, Item]],
    sort: str | None,
    order: str,
    by_lists: Lists,
) -> tuple[tuple[Item, ...], tuple[Value, ...], list[int]]:
    """A field's items with its calculated items in their places (capture ``pivot_citem``).

    Each keeps its place among the items it was given in (one not given goes last), so the
    field's new items come after it; a sorted field orders it by its name among the others. Its
    shared item follows the field's others, the gone ones included.
    """
    out = list(made)
    old = {item.value: (k, item) for k, item in placed}
    for name in sorted(mine, key=lambda n: old.get(n, (len(made) + mine.index(n),))[0]):
        k, item = old.get(name, (len(out), Item(name)))
        made_item = Item(
            name, False, len(shared) + mine.index(name), item.hidden, item.show_details,
            item.caption,
        )  # fmt: skip
        out.insert(min(k, len(out)), made_item)
    if sort is not None:
        names = _calendar(out, by_lists) if by_lists else None
        out.sort(key=lambda item: _sort_key(item, order, names))
        if sort == "descending":
            out.reverse()
    where = {identity(item.value): k for k, item in enumerate(out)}
    return tuple(out), (*shared, *mine), [where[identity(made[p].value)] for p in at]


def _check_citems(
    citems: Sequence[CalculatedItem],
    data: Sequence[DataField],
    rows: Sequence[str],
    columns: Sequence[str],
    pages: Mapping[str, int | None],
    settings: Mapping[str, Field],
    calculated: Mapping[str, str],
    values_on_rows: bool,
) -> None:
    """Refuse what Excel refuses to refresh beside calculated items, and what no capture settles.

    Raises:
        UnsupportedError: A data field summarized by average, stdev or var (Excel refuses them);
            two data fields over one source field (Excel refuses them); a calculated item's
            field as a page field (Excel refuses it) or on no axis; subtotals by function (Excel
            refuses them); a field grouped (not captured).
    """
    from xlrecalc._evaluate import UnsupportedError

    def no(what: str) -> UnsupportedError:
        return UnsupportedError(f"a pivot with calculated items and {what}")

    for d in data:
        if (
            d.function in ("average", "stdev", "stdevp", "var", "varp")
            and d.field not in calculated
        ):
            raise no(f"a data field summarized by {d.function}")
    if len({d.field for d in data}) < len(data):
        raise no("two data fields over one source field")
    owners = {c.field for c in citems}
    for name in owners:
        if name in pages or name not in (*rows, *columns):
            raise no(f"{name!r} not on the rows or the columns")
    for name, spec in settings.items():
        grouped = spec.grouping is not None and (name in owners or spec.grouping.base in owners)
        if grouped and not (spec.grouping.by == "discrete" and name not in owners):  # type: ignore[union-attr]
            raise no(f"{name!r} grouped by ranges or periods")
        if isinstance(spec.subtotals, tuple):
            raise no(f"{name!r} subtotaled by function")


def _name(value: Value) -> str:
    """An item's name in a calculated item's formula."""
    return _flt.caption(value, None)


def _resolve(
    ref: _citems.Ref, field: str, at: int, items: Mapping[str, tuple[Item, ...]]
) -> int | None:
    """The position a calculated item's reference names among its field's items."""
    found = items.get(ref.field, ())
    if ref.name is not None:
        low = ref.name.lower()
        return next((k for k, i in enumerate(found) if _name(i.value).lower() == low), None)
    shown = [k for k, i in enumerate(found) if not (i.missing or i.hidden)]
    if not ref.relative:  # positions count the items shown (capture pivot_keys)
        return shown[ref.position - 1] if 1 <= ref.position <= len(shown) else None
    if ref.field != field:
        return None
    ahead = [k for k in shown if k > at] if ref.position > 0 else [k for k in shown if k < at][::-1]
    n = abs(ref.position)
    return at if n == 0 else ahead[n - 1] if n <= len(ahead) else None


def _follows(
    groupings: Mapping[str, Grouping],
    owners: set[str],
    items: Mapping[str, tuple[Item, ...]],
    shared: Mapping[str, tuple[Value, ...]],
    groups: Mapping[str, GroupResult],
) -> dict[str, tuple[str, dict[int, int]]]:
    """Each field grouped by hand over a field with calculated items, and how it follows it.

    The field it groups, and for each of that field's item positions the position of its group's
    item (capture ``pivot_citem``).
    """
    out: dict[str, tuple[str, dict[int, int]]] = {}
    for name, g in groupings.items():
        if g.by != "discrete" or g.base not in owners or name not in items:
            continue
        result = groups[name]
        keys = [identity(v) for v in shared[g.base]]
        texts = [identity(i.value) for i in items[name]]
        group_of = {}
        for k, item in enumerate(items[g.base]):
            key = identity(item.value)
            if key in keys and keys.index(key) < len(result.discrete):
                text = identity(result.items[result.discrete[keys.index(key)]])
                if text in texts:
                    group_of[k] = texts.index(text)
        out[name] = (g.base, group_of)
    return out


def _copies(
    citems: Sequence[CalculatedItem],
    engine: _citems.Items,
    items: Mapping[str, tuple[Item, ...]],
    positions: dict[str, list[int]],
    real: list[int],
    alone: set[str],
    follows: Mapping[str, tuple[str, dict[int, int]]],
) -> list[int]:
    """Records copied for each calculated item, never added up.

    So that its lines are laid out where the items it names on its own field have records
    (capture ``pivot_citem``); an item naming none (a position off the list, another field's
    item) has a line of its own, its field alone on its axis.

    Raises:
        UnsupportedError: An item naming none beside other fields of its axis (not captured).
    """
    from xlrecalc._evaluate import UnsupportedError

    places = {
        (c.field, c.name): next(k for k, i in enumerate(items[c.field]) if i.value == c.name)
        for c in citems
    }
    by_place = {(field, at): name for (field, name), at in places.items()}

    def plain(field: str, name: str, seen: frozenset[str]) -> set[int]:
        """The plain items a calculated item names on its own field, through others it names."""
        at, out = places[(field, name)], set()
        for ref in engine.refs(field, name):
            k = _resolve(ref, field, at, items) if ref.field == field else None
            if k is None:
                continue
            other = by_place.get((field, k))
            if other is None:
                out.add(k)
            elif other not in seen:
                out |= plain(field, other, seen | {other})
        return out

    for c in citems:
        at, named = places[(c.field, c.name)], plain(c.field, c.name, frozenset({c.name}))
        if not named and c.field not in alone:
            raise UnsupportedError(
                f"calculated item {c.name!r}, naming no item, beside other fields"
            )
        for i in range(len(real)):  # naming none: wherever there are records
            if positions[c.field][i] in named or (not named and i == real[i]):
                real.append(real[i])
                for name, column in positions.items():
                    base, group_of = follows.get(name, ("", {}))
                    if name == c.field:
                        column.append(at)
                    elif base == c.field and at in group_of:  # the item's own group
                        column.append(group_of[at])
                    else:
                        column.append(column[i])
    return real


class _Cells:
    """The cells of a pivot with calculated items, by item positions (capture ``pivot_citem``).

    A cell of plain items is its records' value; a cell at a calculated item is its formula over
    the cells at the items it names, the other coordinates the same (where two calculated items
    meet, the later one's). ``combined`` is a total: the cells it holds combined with the data
    field's function.
    """

    def __init__(
        self,
        data: Sequence[DataField],
        citems: Sequence[CalculatedItem],
        engine: _citems.Items,
        rows: Sequence[str],
        columns: Sequence[str],
        positions: Mapping[str, list[int]],
        items: Mapping[str, tuple[Item, ...]],
        source: Mapping[str, Sequence[Value]],
        pool: list[int],
        date1904: bool,
        formulas: _calc.Calculated | None = None,
        follows: Mapping[str, tuple[str, dict[int, int]]] | None = None,
        cutting: bool = False,
    ) -> None:
        self.cutting = cutting
        self.formulas, self.follows = formulas, dict(follows or {})
        self.data, self.engine, self.rows, self.columns = data, engine, rows, columns
        self.positions, self.items, self.source, self.pool = positions, items, source, pool
        self.date1904, self.quirks = date1904, engine.quirks
        self.records: dict[tuple[tuple[int, ...], tuple[int, ...]], list[int]] = {}
        for i in pool:  # the records of each leaf cell
            at = (
                tuple(positions[f][i] for f in rows), tuple(positions[f][i] for f in columns)
            )  # fmt: skip
            self.records.setdefault(at, []).append(i)
        self.rank = {(c.field, c.name): k for k, c in enumerate(citems)}
        self.open: set[tuple[DataField, tuple[int, ...], tuple[int, ...]]] = set()
        self.memo: dict[tuple[DataField, tuple[int, ...], tuple[int, ...]], Value] = {}

    def tuples(self, fields: Sequence[str], records: Sequence[int]) -> list[tuple[int, ...]]:
        """The distinct item positions of ``records`` on ``fields``, first seen first."""
        return list(dict.fromkeys(tuple(self.positions[f][i] for f in fields) for i in records))

    def cell(self, spec: DataField, rm: tuple[int, ...], cm: tuple[int, ...]) -> Value:
        from xlrecalc._evaluate import UnsupportedError

        key = (spec, rm, cm)
        if key in self.memo:
            return self.memo[key]
        items = self.items
        if self.formulas is not None and spec.field in self.formulas.calculated:
            got = self.calculated(spec.field, [rm], [cm])
            self.memo[key] = got
            return got
        coords = {
            **dict(zip(self.rows, rm, strict=True)),
            **dict(zip(self.columns, cm, strict=True)),
        }
        at = [
            (self.rank[(f, str(items[f][p].value))], f)
            for f, p in coords.items()
            if (f, str(items[f][p].value)) in self.rank
        ]
        if not at:
            subset = self.records.get((rm, cm), [])
            column = self.source[spec.field]
            if not subset:
                got = None
            elif spec.function == "count_numbers":  # a cell counts past errors
                blank = all(column[i] is None for i in subset)
                numbers = [i for i in subset if _number(column[i], self.date1904) is not None]
                got = None if blank else float(len(numbers))
            elif spec.function in _MORE:
                got = _by_function(column, subset, spec.function, self.date1904, self.quirks)
            else:
                got = _cell(column, subset, spec.function, self.date1904, self.quirks)
        else:
            _, f = max(at)
            p = coords[f]

            itself = False

            def bind(ref: _citems.Ref) -> Value:
                if ref.field not in coords:
                    raise UnsupportedError(f"a calculated item naming {ref.field!r}, on no axis")
                target = _resolve(ref, f, p, items)
                if target is None and ref.name is None and (not ref.relative or ref.field == f):
                    return ErrorValue.REF  # a position off the list (capture pivot_citem)
                if target is None:
                    raise UnsupportedError(f"a calculated item naming {ref!r}, no item")
                moved = {**coords, ref.field: target}
                for group, (base, group_of) in self.follows.items():
                    if base == ref.field and group in moved and target in group_of:
                        moved[group] = group_of[target]  # the named item's group
                there = (
                    spec,
                    tuple(moved[x] for x in self.rows),
                    tuple(moved[x] for x in self.columns),
                )
                if there in self.open:  # back to a cell it is part of (capture pivot_keys)
                    nonlocal itself
                    itself = itself or there == key
                    return ErrorValue.REF
                return self.cell(*there)

            self.open.add(key)
            got = self.engine.value(f, str(items[f][p].value), bind)
            if itself:  # whatever the formula does with it (``IF``, ``IFERROR``)
                got = ErrorValue.REF
            self.open.discard(key)
        self.memo[key] = got
        return got

    def holds(self, spec: DataField, rm: tuple[int, ...], cm: tuple[int, ...]) -> bool:
        """A cell's records hold a number or an error, or it is a calculated item's, not empty."""
        coords = [*zip(self.rows, rm, strict=True), *zip(self.columns, cm, strict=True)]
        if any((f, str(self.items[f][p].value)) in self.rank for f, p in coords):
            return self.cell(spec, rm, cm) is not None
        column = self.source[spec.field]
        return any(
            isinstance(column[i], ErrorValue) or _number(column[i], self.date1904) is not None
            for i in self.records.get((rm, cm), ())
        )

    def innermost(self, rm: tuple[int, ...]) -> tuple[int, ...]:
        """The innermost row of a leaf cell: itself, or the collapsed item it is under."""
        for k, (f, p) in enumerate(zip(self.rows, rm, strict=True)):
            if not self.items[f][p].show_details:
                return rm[: k + 1]
        return rm

    def combined(
        self,
        d: int,
        rows: Sequence[tuple[int, ...]],
        columns: Sequence[tuple[int, ...]],
        total: bool = False,
    ) -> Value:
        """A value over leaf cells: their cells combined, a calculated field's formula last.

        ``total``: of totals on both axes, which may leave innermost rows out (``cutting``).
        """
        spec = self.data[d]
        if self.formulas is not None and spec.field in self.formulas.calculated:
            return self.calculated(spec.field, rows, columns)
        if total and self.cutting:
            full = {self.innermost(rm) for rm in rows
                    if any(self.holds(spec, rm, cm) for cm in columns)}  # fmt: skip
            rows = [rm for rm in rows if self.innermost(rm) in full]
            if not rows:
                return None
        pairs = [(rm, cm) for rm in rows for cm in columns]
        if spec.function in _ABSORBING and len(pairs) > 1:  # a cell of no number shows 0, adds none
            pairs = [pair for pair in pairs if self.holds(spec, *pair)] or pairs
        parts = [self.cell(spec, *pair) for pair in pairs]
        return parts[0] if len(parts) == 1 else _combined(parts, spec.function, self.quirks)

    def calculated(
        self, name: str, rows: Sequence[tuple[int, ...]], columns: Sequence[tuple[int, ...]]
    ) -> Value:
        """A calculated field over leaf cells: its formula over each field's Sum there.

        Each Sum is the Sum cells combined, a calculated item's its formula over the other
        items' Sums (capture ``pivot_citem``).
        """
        assert self.formulas is not None

        def sums(field: str) -> Value:
            plain = DataField(field, "sum")
            parts = [self.cell(plain, rm, cm) for rm in rows for cm in columns]
            got = _combined(parts, "sum", self.quirks)
            return 0.0 if got is None else got

        return self.formulas.value(name, sums)  # type: ignore[no-any-return]

    def leaves(self, axis: _Axis, fields: Sequence[str], k: int) -> list[tuple[int, ...]]:
        """The leaf cells' positions a line holds.

        Its own, a collapsed item's hidden ones, or the visible leaves below a total.
        """
        if k in axis.collapsed:
            return self.tuples(fields, axis.records[k])
        if axis.leaf(k):
            return [axis.lines[k].members]
        m = axis.lines[k].members
        out: list[tuple[int, ...]] = []
        for j in range(len(axis.lines)):
            if axis.leaf(j) and j not in axis.hidden and axis.lines[j].members[: len(m)] == m:
                out += self.leaves(axis, fields, j)
        return out


def _with_items(
    cells: _Cells,
    row_axis: _Axis,
    col_axis: _Axis,
    items: Mapping[str, tuple[Item, ...]],
    shared: Mapping[str, tuple[Value, ...]],
    groups: Mapping[str, GroupResult],
) -> PivotResult:
    """The values of a pivot with calculated items (capture ``pivot_citem``, module docstring).

    Every total combines the leaf cells below it, the visible ones, calculated items included.
    """
    out: dict[tuple[int, int, int], Value] = {}
    unverified: set[tuple[int, int, int]] = set()
    rows, columns = cells.rows, cells.columns
    _bounded(row_axis, col_axis, len(cells.data))
    under_row = [cells.leaves(row_axis, rows, r) for r in range(len(row_axis.lines))]
    under_col = [cells.leaves(col_axis, columns, c) for c in range(len(col_axis.lines))]
    for d, spec in enumerate(cells.data):
        raw: dict[tuple[int, int], Value] = {}
        for r in range(len(row_axis.lines)):
            for c in range(len(col_axis.lines)):
                if row_axis.empty[r] or col_axis.empty[c]:
                    raw[(r, c)] = None
                    continue
                raw[(r, c)] = cells.combined(
                    d,
                    under_row[r],
                    under_col[c],
                    not row_axis.leaf(r) and not col_axis.leaf(c),
                )
        if spec.show_as != "no_calculation":
            raw = _shown(spec, raw, row_axis, col_axis, rows, columns, unverified, d)
        for (r, c), v in raw.items():
            out[(r, c, d)] = v
    row_at = [k for k in range(len(row_axis.lines)) if k not in row_axis.hidden]
    col_at = [k for k in range(len(col_axis.lines)) if k not in col_axis.hidden]
    return PivotResult(
        dict(items),
        dict(shared),
        tuple(row_axis.lines[k] for k in row_at),
        tuple(col_axis.lines[k] for k in col_at),
        _placed(out, row_at, col_at, len(cells.data)),
        frozenset(),
        groups,
    )


def _combined(parts: list[Value], function: str, quirks: Quirks) -> Value:
    """A total over leaf cells.

    The first error among them, else their largest (max), smallest (min), product (product, left
    to right) or sum (sum, count, count_numbers), empty ones left out.
    """
    for p in parts:
        if isinstance(p, ErrorValue):
            return p
    numbers = [p for p in parts if isinstance(p, float)]
    if not numbers:
        return None
    if function == "max":
        return max(numbers)
    if function == "min":
        return min(numbers)
    if function == "product":
        product = 1.0
        for x in numbers:
            product *= x
        return product
    return _snapped_sum(numbers, quirks)


_UNSET = object()
_FUNCTIONS = frozenset({"sum", "count", "average", "max", "min"})
_MORE = frozenset({"product", "count_numbers", "stdev", "stdevp", "var", "varp"})
_RANK = {"number": 0, "text": 1, "bool": 2, "error": 3, "date": 4, "blank": 5}


def _build_key(value: Value, order: str) -> tuple[Any, ...]:
    """Where a build or an ascending sort puts an item (module docstring)."""
    kind = identity(value)[0]
    if kind == "blank":
        return (_RANK[kind],)
    if kind == "date":
        return (_RANK[kind], value)
    return (_RANK[kind], value_key(value, order)[1:])


def _relabelled(
    name: str, old: Sequence[Item], old_shared: Sequence[Value], shared: Sequence[Value]
) -> list[Item]:
    """A months field's old items under the texts their groups have now.

    An item is its group's by the group's place in the cache's list, whatever the text: the ends'
    dates move, and another region names the months otherwise (capture ``german_kept_groups``).
    The place is the text's in ``old_shared``, or else among the texts of now, the first or the
    last by ``<`` and ``>``. Where a text is in neither (a field that groups its own column has
    dates as its shared items), the items' own places tell (``Item.shared``). ``old_shared`` and
    the items' places are taken only as a months field's whole list (``_months_list``).

    Raises:
        UnsupportedError: Items whose months nothing tells, or places and texts at odds.
    """
    last = len(shared) - 1
    places = {identity(v): k for k, v in enumerate(shared)}
    if _months_list(old_shared, len(shared)):
        places |= {identity(v): k for k, v in enumerate(old_shared)}
    found = [places.get(identity(item.value)) for item in old]
    for k, item in enumerate(old):
        if found[k] is None and _is_end(item.value, "<"):
            found[k] = 0
        elif found[k] is None and _is_end(item.value, ">"):
            found[k] = last
    if None in found:
        by_place = sorted(old, key=lambda item: item.shared)
        whole = [item.shared for item in by_place] == list(range(len(shared)))
        told = whole and _months_list([item.value for item in by_place], len(shared))
        if not told or any(k not in (None, i.shared) for k, i in zip(found, old, strict=True)):
            raise _untold(name, old[found.index(None)].value, old_shared)
        found = [item.shared for item in old]
    return [
        dataclasses.replace(item, value=shared[at])
        for item, at in zip(old, found, strict=True)
        if at is not None
    ]


def _is_end(text: Value, mark: str) -> bool:
    """Whether a group's text is the one before the first date (``<``) or after the last (``>``)."""
    if not isinstance(text, str):
        return False
    return text.startswith(mark) or (mark == "<" and text == "(blank)")


def _months_list(texts: Sequence[Value], groups: int) -> bool:
    """Whether texts in the cache's order can be a months field's groups, whatever the language.

    One for each group, the first with ``<`` and the last with ``>``, and between them no text
    with a number but its place (``3月``). Twelve years (``2012``), twelve steps of days and twelve
    ranges of numbers make as many groups.
    """
    if len(texts) != groups or not (_is_end(texts[0], "<") and _is_end(texts[-1], ">")):
        return False
    return all(
        isinstance(text, str) and _NUMBERS.findall(text) in ([], [str(k)])
        for k, text in enumerate(texts[1:-1], 1)
    )


def _untold(name: str, text: Value, old_shared: Sequence[Value]) -> Exception:
    """The refusal of a months field's items, and what would tell their months if anything."""
    from xlrecalc._evaluate import UnsupportedError

    told = f"the months field {name!r} with an item {text!r}, no month's name under these settings"
    named = isinstance(text, str) and not _NUMBERS.search(text)  # another region's, perhaps
    if named and not any(isinstance(v, str) for v in old_shared):
        told += "; the field's texts as shared_items, or each item's place, would tell it"
    return UnsupportedError(told)


_NUMBERS = re.compile(r"\d+")


def _field(
    column: Sequence[Value],
    old: list[Item],
    old_shared: list[Value],
    order: str,
    sort: str | None,
    grouped: Any = None,
    base: bool = False,
    by: str | None = None,
    by_lists: Lists = _LISTS,
    include_new: bool = False,
    sliced: bool = False,
    still: bool = False,
) -> tuple[tuple[Item, ...], tuple[Value, ...], list[int]]:
    """A field's new items, its shared items ("Item order") and each record's item position.

    With ``sort`` (``"ascending"``, a build's order, or ``"descending"``) the items are sorted;
    a grouped field's come in its groups' order (:mod:`xlrecalc._pivot_groups`). A ``base``
    field, the source column another field groups, has the source's values anew as its shared
    items and drops an item no record has now, where any other field keeps it as missing.
    ``sliced``: its hidden items are those a slicer leaves out; ``still``: an item not among
    ``old``, a calculated one, is shown too (``_refiltered``).
    """
    first: dict[tuple[Any, ...], Value] = {}
    for v in column:
        first.setdefault(identity(v), v)
    if grouped is not None:
        shared = list(grouped.items)
        index = {identity(v): k for k, v in enumerate(shared)}
        ordered = grouped.order([item.value for item in old], shared)
        # new groups join the hidden ones a refresh keeps, unless the field includes them
        filtered = not include_new and any(i.hidden and identity(i.value) in index for i in old)
        olds = {identity(item.value) for item in old}
        made = [
            Item(
                v,
                False,
                index[identity(v)],
                _was_hidden(old, v) or (filtered and identity(v) not in olds),
                _shows_details(old, v),
                _caption(old, v),
            )
            for v in ordered
        ]
        made = _refiltered(made, old, sliced, still)
        if sort is not None and grouped.sortable:  # groups by hand sort as values do
            if by_lists and _calendar(made, by_lists) is not None:
                from xlrecalc._evaluate import UnsupportedError

                raise UnsupportedError("a sorted field grouped by hand, a month's or day's name")
            made.sort(key=lambda item: _sort_key(item, order))
            if sort == "descending":
                made.reverse()
        elif sort is not None:  # periods and ranges: as texts (capture pivot_rest)
            names = _calendar(made, by_lists) if by_lists else None
            made.sort(key=lambda item: _sort_key(item, order, names))
            if sort == "descending":
                made.reverse()
        at = {identity(item.value): k for k, item in enumerate(made)}
        return tuple(made), tuple(shared), [at[identity(v)] for v in column]
    shared = list(first.values())
    seen = set(first)
    held = {identity(v)[0] for v in old_shared}
    only = "number" in held and "date" not in held  # as the items below
    for v in () if base else old_shared:
        key = identity(v)
        if key not in seen and not (only and key[0] != "number"):
            seen.add(key)
            shared.append(v)
    index = {identity(v): k for k, v in enumerate(shared)}
    keys: list[tuple[Any, ...]] = []
    out = []
    kinds = {identity(item.value)[0] for item in old}
    # a field of numbers, no date among them, keeps only numbers gone (capture pivot_keys)
    numeric = "number" in kinds and "date" not in kinds
    for item in old:
        key = identity(item.value)
        if key in keys:
            continue
        present = key in first
        if (base or (numeric and key[0] != "number")) and not present:
            continue
        keys.append(key)
        out.append(
            Item(
                first[key] if present else shared[index[key]] if key in index else item.value,
                not present,
                index.get(key, 0),
                item.hidden,
                item.show_details,
                item.caption,
            )
        )
    # new items join a filter's hidden ones, unless the field includes them
    filtered = not include_new and any(item.hidden for item in out)
    for key, v in first.items():
        if key not in keys:
            keys.append(key)
            out.append(Item(v, False, index[key], filtered))
    out = _refiltered(out, old, sliced, still)
    if sort is not None:
        names = _calendar(out, by_lists) if by_lists else None
        ranked = sorted(range(len(out)), key=lambda k: _sort_key(out[k], order, names))
        if sort == "descending":
            ranked.reverse()
        out = [out[k] for k in ranked]
        keys = [keys[k] for k in ranked]
    where = {key: k for k, key in enumerate(keys)}
    return tuple(out), tuple(shared), [where[identity(v)] for v in column]


def _filtered(
    settings: Mapping[str, Field],
    source: Mapping[str, Sequence[Value]],
    records: int,
    *,
    rows: Sequence[str],
    columns: Sequence[str],
    pages: Mapping[str, int | None],
    positions: Mapping[str, list[int]],
    items: Mapping[str, tuple[Item, ...]],
    data: Sequence[DataField],
    date1904: bool,
    owners: set[str],
    platform: str,
    regional_settings: xlformat.RegionalSettings,
    today: dt.date,
    quirks: Quirks,
    values_before: tuple[str, int] | None,
) -> tuple[dict[str, list[bool]], list[tuple[str, Filter]], dict[str, set[int]]]:
    """The records each field's label and date filters keep; the value filters; label passes.

    The records are a flag each, by field; a field none of whose filters apply has no entry. The
    value filters come in order, and the items each field's label filters keep by field.

    The value filters apply after the others (module docstring, "Field filters").

    Raises:
        UnsupportedError: A filter in a shape no capture settles (module docstring, "Filters
            refused").
        ValueError: An unknown kind, a filter on a field the source lacks, or values of the
            wrong type for the kind.
    """
    from xlrecalc._evaluate import UnsupportedError

    kept: dict[str, list[bool]] = {}
    later: list[tuple[str, Filter]] = []
    labeled: dict[str, set[int]] = {}
    groupings = {n: f.grouping for n, f in settings.items() if f.grouping is not None}
    for name, spec in settings.items():
        grouping = spec.grouping
        column = source.get(grouping.base if grouping is not None else name)
        for rule in spec.filters:
            kind = rule.kind
            if kind not in _flt.KINDS:
                raise ValueError(f"no filter kind {kind!r}")
            if column is None:  # a field of groups off the table, its grouping not given
                if kind in _flt.DATE:
                    raise UnsupportedError(f"a {kind} filter on {name!r}, no source column")
                continue  # on no axis: Excel keeps it and applies nothing
            given = kind in _flt.DATE_GIVEN or kind in _flt.LABEL or kind in _flt.VALUE_COMPARED
            two = kind.endswith("between")
            if kind in _flt.DATE_GIVEN and not (
                isinstance(rule.value1, dt.datetime)
                and (not two or isinstance(rule.value2, dt.datetime))
            ):
                raise ValueError(f"a {kind} filter takes {'two dates' if two else 'a date'}")
            if (given or kind in _flt.VALUE_TOP) and (
                rule.value1 is None or (two and rule.value2 is None)
            ):
                raise ValueError(f"a {kind} filter takes {'two values' if two else 'a value'}")
            on_axis = name in rows or name in columns
            beside = [(n, g) for n, g in groupings.items() if g.base == name and n != name]
            # the fields grouping it by periods adds (Years, Quarters, Months), and groups by hand
            periods = [n for n, g in beside if g.by != "discrete"]
            by_hand = [n for n, g in beside if g.by == "discrete"]
            if name in pages:
                if kind != "date_between":
                    raise UnsupportedError(f"a {kind} filter on page field {name!r}")
            elif (
                periods
                and not on_axis
                and kind != "date_between"  # a timeline's, whole dates (pivot_group_slicers)
                and not any(n in rows or n in columns for n in periods)
            ):
                raise UnsupportedError(f"a filter on {name!r}, its groups on neither axis")
            elif by_hand and (not on_axis or kind in _flt.DATE):
                raise UnsupportedError(f"a {kind} filter on {name!r}, grouped by hand")
            elif grouping is not None and on_axis and kind != "date_between":
                if grouping.by == "discrete":
                    if kind in _flt.DATE:
                        raise UnsupportedError(f"a {kind} filter on {name!r}, grouped by hand")
                elif grouping.base != name:
                    if kind not in _flt.VALUE:
                        continue  # Excel keeps a label filter there and applies nothing, and
                        # drops a date one: its own are on the dates (pivot_group_filters)
                elif grouping.by != "range" or kind in _flt.LABEL:
                    raise UnsupportedError(f"a {kind} filter on {name!r}, grouped by {grouping.by}")
            elif not on_axis and not periods and kind != "date_between":
                continue  # on no axis: Excel keeps it and applies nothing
            if name in owners and kind in _flt.DATE:
                continue  # its calculated item is a text: dropped (capture pivot_citem_dates)
            if owners and periods and kind in _flt.DATE:
                raise UnsupportedError(
                    f"a {kind} filter on {name!r}, grouped, beside calculated items"
                )
            if grouping is not None and grouping.by == "discrete":
                column = [item.value for item in items[name]]  # its groups
            if kind in _flt.DATE:
                if not _dates_alone(column):
                    if not on_axis and any(isinstance(v, dt.datetime) for v in column):
                        raise UnsupportedError(f"a timeline's dates on {name!r}, of mixed kinds")
                    continue  # no dates, or other values beside them: Excel's refresh drops it
                own = kept.setdefault(name, [True] * records)
                for i, v in enumerate(column):
                    own[i] = (  # a blank is kept by none
                        own[i]
                        and isinstance(v, dt.datetime)
                        and _flt.date_keeps(
                            kind, v, rule.value1, rule.value2, today, rule.whole_day
                        )
                    )
            elif kind in _flt.LABEL:
                if _dates_alone(column) and name not in owners:
                    continue  # a label filter on a field of dates: Excel's refresh drops it
                dated = any(isinstance(v, dt.datetime) for v in column)
                if dated and grouping is not None:
                    raise UnsupportedError(f"a {kind} filter on {name!r}, dates grouped by hand")
                code = spec.number_format or "General"
                region = _regional.region(regional_settings, platform)
                foreign = _flt.foreign_names(code)
                first, second = (
                    _number(v, date1904) if isinstance(v, dt.datetime) else v
                    for v in (rule.value1, rule.value2)
                )
                ok = []
                for item in items[name]:
                    value = item.value if item.caption is None else item.caption
                    serial = None
                    if isinstance(value, float | int | dt.datetime) and not isinstance(value, bool):
                        serial = _number(value, date1904)
                    shown = functools.partial(
                        _flt.shown_text, item.value, item.caption, code, serial, platform, region,
                        date1904=date1904, quirks=quirks,
                    )  # fmt: skip
                    if foreign and serial is not None and item.caption is None:
                        shown = functools.partial(_foreign, name)
                    ok.append(
                        _flt.label_keeps(
                            kind, value if serial is None else serial, shown, first, second,
                            text_order(platform, regional_settings.region), UnsupportedError,
                            date1904, today, quirks, region, rule.match_shown_text,
                        )
                    )  # fmt: skip
                own = kept.setdefault(name, [True] * records)
                at = positions[name]
                for i in range(records):
                    own[i] = own[i] and ok[at[i]]
                passing = {k for k, yes in enumerate(ok) if yes}
                labeled[name] = labeled.get(name, passing) & passing
            else:
                if rule.data_field is None or rule.data_field < 0:
                    raise ValueError(f"a {kind} filter takes data_field, a data field's position")
                if not on_axis:
                    continue  # on the dates of groups: Excel keeps it and applies nothing
                if rule.data_field >= len(data):
                    continue  # past the data fields: Excel's refresh drops it
                own_axis = ("rows", rows) if name in rows else ("columns", columns)
                if values_before is not None and (
                    values_before[0] == own_axis[0] and values_before[1] <= own_axis[1].index(name)
                ):  # Excel filters that data field's lines alone (capture pivot_filter_axes)
                    raise UnsupportedError(f"a value filter on {name!r}, after Σ Values")
                numbers = [rule.value1] + ([rule.value2] if two else [])
                if not all(isinstance(x, int | float) and not isinstance(x, bool) for x in numbers):
                    raise ValueError(f"a {kind} filter takes numbers")
                amount = float(rule.value1)  # type: ignore[arg-type]
                if kind.endswith("_items") and (amount < 1 or not amount.is_integer()):
                    raise ValueError(f"a {kind} filter keeps a whole number of items, 1 or more")
                if kind.endswith("_percent") and not 0 < amount <= 100:
                    raise ValueError(f"a {kind} filter keeps a percent from 0 to 100")
                later.append((name, rule))
    return kept, later, labeled


def _foreign(name: str) -> str:
    from xlrecalc._evaluate import UnsupportedError

    raise UnsupportedError(
        f"a label filter on {name!r}, its months or days named in a language other than English"
    )


def _by_values(
    name: str,
    rule: Filter,
    keep: list[int],
    outer: Sequence[str],
    positions: Mapping[str, list[int]],
    total_of: Callable[[int, list[int]], Value],
) -> tuple[list[int], set[tuple[tuple[int, ...], int]]]:
    """The records of ``keep`` whose item a value filter keeps, and the items it keeps.

    Each item is tested by its total inside each item of the fields outside it on its axis
    (module docstring, "Field filters").
    """
    from xlrecalc._evaluate import UnsupportedError

    groups: dict[tuple[int, ...], dict[int, list[int]]] = {}
    for i in keep:
        prefix = tuple(positions[f][i] for f in outer)
        groups.setdefault(prefix, {}).setdefault(positions[name][i], []).append(i)
    allowed: set[tuple[tuple[int, ...], int]] = set()
    for prefix, by_item in groups.items():
        totals = []
        for k, subset in by_item.items():
            total = total_of(rule.data_field, subset)  # type: ignore[arg-type]
            if total is None:
                total = 0.0  # (capture pivot_count_totals)
            if not isinstance(total, float):
                raise UnsupportedError(f"a value filter over a total that is {total!r}")
            totals.append((k, total))
        if rule.kind in _flt.VALUE_TOP:
            ok = _flt.top_kept(totals, rule.kind, float(rule.value1), UnsupportedError)  # type: ignore[arg-type]
        else:
            ok = {
                k for k, t in totals
                if _flt.value_keeps(rule.kind, t, rule.value1, rule.value2)  # type: ignore[arg-type]
            }  # fmt: skip
        allowed |= {(prefix, k) for k in ok}
    return [
        i for i in keep if (tuple(positions[f][i] for f in outer), positions[name][i]) in allowed
    ], allowed


def _dates_alone(column: Sequence[Value]) -> bool:
    """Every value of ``column`` that is not blank is a date, and there is one."""
    present = [v for v in column if v is not None]
    return bool(present) and all(isinstance(v, dt.datetime) for v in present)


def _lists(regional: xlformat.RegionalSettings) -> Lists:
    """Excel's own custom lists under the settings.

    The region's names of days and months and the English ones, each week from the region's first
    day (capture ``german_pivot``).
    """
    start = _DAYS_OF_WEEK.index(str(regional.first_day_of_week))
    own = (
        regional.short_day_names, regional.day_names,
        regional.short_month_names, regional.month_names,
    )  # fmt: skip
    lists = [*_LISTS, *(tuple(n.lower() for n in names or ()) for names in own)]
    turned = [names[start:] + names[:start] if len(names) == 7 else names for names in lists]
    return tuple(dict.fromkeys(turned))


def _calendar(items: Sequence[Item], lists: Lists) -> tuple[str, ...] | None:
    """The custom list the items' texts are on, or ``None`` (capture ``pivot_keys``).

    Raises:
        UnsupportedError: Texts of two lists, which Excel orders by no order of their own.
    """
    from xlrecalc._evaluate import UnsupportedError

    shown = [i.value if i.caption is None else i.caption for i in items]
    texts = {v.lower() for v in shown if isinstance(v, str)}
    listed = {t for t in texts if any(t in names for names in lists)}
    if not listed:
        return None
    for names in lists:
        if listed <= set(names):
            return names
    raise UnsupportedError("sorted items naming months or days of two custom lists")


def _sort_key(item: Item, order: str, names: tuple[str, ...] | None = None) -> tuple[Any, ...]:
    """Where a sorted field puts an item: by its caption, as a text, when it has one.

    A text on the custom list ``names`` comes before the other texts, in the list's order.
    """
    value = item.value if item.caption is None else item.caption
    if names is None or not isinstance(value, str):
        return _build_key(value, order)
    if value.lower() in names:
        return (_RANK["text"], 0, names.index(value.lower()))
    return (_RANK["text"], 1, *_build_key(value, order)[1:])


def _caption(old: list[Item], value: Value) -> str | None:
    key = identity(value)
    return next((item.caption for item in old if identity(item.value) == key), None)


def _shows_details(old: list[Item], value: Value) -> bool:
    key = identity(value)
    return all(item.show_details for item in old if identity(item.value) == key)


def _refiltered(new: list[Item], old: list[Item], sliced: bool, still: bool) -> list[Item]:
    """A field's items after a refresh, where what its hidden ones left to show may have gone.

    With nothing shown any more, Excel shows every item where a slicer chose them, which chooses
    none without a record, and the first item alone where they were hidden by hand (capture
    ``pivot_group_slicers``; module docstring, "Everything shown gone").
    """
    if len({item.hidden for item in old}) < 2:  # no choice
        return new
    if sliced:
        chosen = [dataclasses.replace(item, hidden=item.hidden or item.missing) for item in new]
        if not still and all(item.hidden for item in chosen):
            return [dataclasses.replace(item, hidden=False) for item in new]
        return chosen
    if still or not all(item.hidden for item in new):
        return new
    return [dataclasses.replace(item, hidden=k > 0) for k, item in enumerate(new)]


def _was_hidden(old: list[Item], value: Value) -> bool:
    key = identity(value)
    return any(item.hidden for item in old if identity(item.value) == key)


@dataclass
class _Axis:
    lines: list[Line]
    records: list[list[int]]  # per line, its records in record order
    sets: list[frozenset[int]]
    children: list[list[int]]  # per line, the lines its total adds, in display order
    empty: list[bool]  # per line, a parent's line without totals: its cells empty
    fields: int
    collapsed: frozenset[int] = frozenset()  # lines of collapsed items: values from records
    hidden: frozenset[int] = frozenset()  # lines holding a group's totals, not shown
    totals: dict[tuple[int, ...], int] = field(default_factory=dict)  # group -> its totals' line
    index: dict[tuple[Any, ...], int] = field(default_factory=dict)  # (members, kind, function)
    placed: dict[int, dict[int, int]] = field(default_factory=dict)  # ``cells_of``, as asked for
    under: dict[int, list[int]] = field(default_factory=dict)  # ``leaves``, as asked for
    orders: dict[int, dict[tuple[int, ...], list[int]]] = field(default_factory=dict)  # ``_order``

    def __post_init__(self) -> None:
        for k, line in enumerate(self.lines):
            self.index.setdefault((line.members, line.kind, line.function), k)

    def leaf(self, k: int) -> bool:
        line = self.lines[k]
        if k in self.collapsed:
            return True
        return self.fields == 0 or (line.kind == "item" and len(line.members) == self.fields)

    def leaves(self, k: int) -> list[int]:
        """The innermost lines a total covers, in display order."""
        if k not in self.under:
            self.under[k] = self._leaves(k)
        return self.under[k]

    def split(self, k: int, subset: list[int]) -> list[tuple[int, list[int]]]:
        """The innermost lines a total covers that have records of ``subset``, with theirs."""
        place, parts = self.cells_of(k), {}  # type: ignore[var-annotated]
        for i in subset:
            if (at := place.get(i)) is not None:
                parts.setdefault(at, []).append(i)
        lines = self.leaves(k)
        return [(lines[at], parts[at]) for at in sorted(parts)]

    def _leaves(self, k: int) -> list[int]:
        top = self.lines[k]
        if top.members[:1] == (ALL_ITEMS,):  # an innermost item's subtotal by function
            return [
                x for x, other in enumerate(self.lines)
                if self.leaf(x) and other.members[-1:] == top.members[-1:]
            ]  # fmt: skip
        if top.function is not None:
            k = self.totals.get(top.members, k)
        out, left = [], [k]
        while left:
            line = left.pop()
            if self.leaf(line):
                out.append(line)
            else:
                left += reversed(self.children[line])
        return out

    def cells_of(self, k: int) -> dict[int, int]:
        """Each record a total covers to the place of its innermost line among them."""
        if k not in self.placed:
            self.placed[k] = {i: n for n, x in enumerate(self.leaves(k)) for i in self.sets[x]}
        return self.placed[k]


_ORDER: tuple[SummaryFunction, ...] = (
    "sum", "count", "average", "max", "min", "product", "count_numbers", "stdev", "stdevp", "var",
    "varp",
)  # fmt: skip
"""The subtotal functions in the order Excel shows them (capture ``pivot_options``)."""


def _functions(field: Field) -> tuple[SummaryFunction | None, ...]:
    """A field's subtotals: ``(None,)`` for the automatic one, else its functions in order."""
    if field.subtotals is True:
        return (None,)
    if field.subtotals is False:
        return ()
    unknown = set(field.subtotals) - set(_ORDER)
    if unknown:
        raise ValueError(f"unknown subtotal functions {sorted(unknown)}")
    return tuple(f for f in _ORDER if f in field.subtotals)


def _axis(
    fields: Sequence[str],
    settings: Mapping[str, Field],
    positions: Mapping[str, list[int]],
    items: Mapping[str, tuple[Item, ...]],
    keep: list[int],
    *,
    rows: bool,
    grand: bool,
    arrange: Any = None,
    inner: bool = True,
    below: int = 0,
    admits: Any = None,
    lists: Any = None,
) -> _Axis:
    """An axis's lines (module docstring).

    A parent's totals are above its children in the rows (compact or outline form, subtotals at
    the top), below them otherwise; none where its subtotals are off, where a row parent keeps a
    line of its own without totals (not in tabular form) and a column parent none. Subtotals by
    two functions or more are lines below the group, one per function; the innermost field's
    (``inner``: no values field after it) are lines after every group, per item. Every group has
    a line holding its totals, hidden where none is shown, as has the axis (its grand total).
    ``arrange(name, positions, by_item)`` orders a field's items in a group (a sort by values).
    """
    if not fields:
        return _Axis([Line((), "grand")], [keep], [frozenset(keep)], [[]], [False], 0,
                     totals={(): 0})  # fmt: skip
    lines: list[Line] = []
    recs: list[list[int]] = []
    children: list[list[int]] = []
    empty: list[bool] = []
    whole: set[int] = set()
    hidden: set[int] = set()
    totals: dict[tuple[int, ...], int] = {}

    def add(line: Line, subset: list[int], kids: list[int], blank: bool = False) -> int:
        lines.append(line)
        recs.append(subset)
        children.append(kids)
        empty.append(blank)
        return len(lines) - 1

    def build(level: int, prefix: tuple[int, ...], subset: list[int]) -> list[int]:
        """The lines under ``prefix`` at ``level``, in display order.

        Returns the indexes of those whose values a total above them adds.
        """
        name = fields[level]
        field = settings.get(name, _DEFAULT)
        by_item: dict[int, list[int]] = {}
        for i in subset:
            by_item.setdefault(positions[name][i], []).append(i)
        shown = [
            k
            for k, item in enumerate(items[name])
            if not item.hidden
            and (
                (k in by_item and not item.missing)
                or (admits is not None and admits(name, prefix, k))
            )
        ]
        for k in shown:
            by_item.setdefault(k, [])
        place = {k: n for n, k in enumerate(shown)}  # item order: the order totals add in
        if arrange is not None:
            shown = arrange(name, shown, by_item)
        functions = _functions(field)
        mine: list[int] = []
        for k in shown:
            item = items[name][k]
            members = (*prefix, k)
            if level + 1 == len(fields):
                mine.append(add(Line(members, "item"), by_item[k], []))
                continue
            if not item.show_details:  # collapsed: one line holding its group's totals
                folded = add(Line(members, "subtotal"), by_item[k], [])
                whole.add(folded)
                totals[members] = folded
                mine.append(folded)
                continue
            default = functions == (None,)
            single = len(functions) == 1
            top = rows and single and field.subtotal_top and field.form != "tabular"
            top = top and level >= below  # the values field after it: its totals below
            own = rows and field.form != "tabular"  # the parent's own line
            at = None
            if own:
                kind: Literal["item", "subtotal"] = "subtotal" if top else "item"
                at = add(Line(members, kind, functions[0] if top else None), by_item[k], [],
                         not top)  # fmt: skip
            kids = build(level + 1, members, by_item[k])
            if top and default:
                assert at is not None
                children[at] = kids
                totals[members] = at
                mine.append(at)
                continue
            if top:
                assert at is not None
                children[at] = kids
            for f in () if top else functions:
                line = add(Line(members, "subtotal", f), by_item[k], kids if f is None else [])
                if f is None:
                    totals[members] = line
            if members in totals:
                mine.append(totals[members])
                continue
            totals[members] = add(Line(members, "subtotal"), by_item[k], kids)
            hidden.add(totals[members])  # the group's totals, kept for what refers to them
            mine.extend(kids)  # no total of the group shown: a total above adds its children
        return sorted(mine, key=lambda line: place[lines[line].members[level]])

    top = build(0, (), keep)
    last = fields[-1]
    if inner and len(fields) > 1:
        for f in _functions(settings.get(last, _DEFAULT)):
            if f is None:
                break
        else:  # the innermost field's subtotals by function: per item, after every group
            pad = (ALL_ITEMS,) * (len(fields) - 1)
            by_item: dict[int, list[int]] = {}
            for i in keep:
                by_item.setdefault(positions[last][i], []).append(i)
            for k, item in enumerate(items[last]):
                if item.missing or item.hidden or lists is None or not lists(last, k):
                    continue  # one whose records are all left out elsewhere has its lines, empty
                for f in _functions(settings.get(last, _DEFAULT)):
                    add(Line((*pad, k), "subtotal", f), by_item.get(k, []), [])
    totals[()] = add(Line((), "grand"), keep, top)
    if not grand:
        hidden.add(totals[()])
    return _Axis(
        lines,
        recs,
        [frozenset(r) for r in recs],
        children,
        empty,
        len(fields),
        frozenset(whole),
        frozenset(hidden),
        totals,
    )


def _sorted_by_values(shown: list[int], keys: Mapping[int, Value], descending: bool) -> list[int]:
    """Items ordered by their values as Excel sorts them (capture ``pivot_options``).

    The quicksort of Kernighan and Ritchie's C book: the middle item swapped to the front as the
    pivot, the items less than it (descending: not less than it) moved before it, each side
    sorted the same way. An empty value counts as 0, an error as past every number (last, both
    ways).
    """
    last = -math.inf if descending else math.inf
    key = {
        k: 0.0 if v is None else last if isinstance(v, ErrorValue) else float(v)  # type: ignore[arg-type]
        for k, v in keys.items()
    }
    a = list(shown)
    ranges = [(0, len(a) - 1)]
    while ranges:
        lo, hi = ranges.pop()
        if lo >= hi:
            continue
        mid = (lo + hi) // 2
        a[lo], a[mid] = a[mid], a[lo]
        last = lo
        for i in range(lo + 1, hi + 1):
            if (key[a[i]] < key[a[lo]]) is not descending:
                last += 1
                a[last], a[i] = a[i], a[last]
        a[lo], a[last] = a[last], a[lo]
        ranges += [(lo, last - 1), (last + 1, hi)]
    return a


def _by_function(
    column: Sequence[Value], subset: list[int], function: str, date1904: bool, quirks: Quirks,
    total_of: Callable[[Sequence[Value]], Value] | None = None,
) -> Value:  # fmt: skip
    """A subtotal by function: the function over the data field's source values (not its own).

    ``total_of`` adds a column's numbers over ``subset`` in a total's order; without it, they are
    added as ``subset`` has them.
    """
    if function == "count":
        return _count(column, subset)
    error = _first_error(column, subset)
    if error is not None:
        return error
    if all(column[i] is None for i in subset):
        return None
    numbers = [x for i in subset if (x := _number(column[i], date1904)) is not None]
    if function == "count_numbers":
        return float(len(numbers))
    if function in ("sum", "average") and numbers and total_of is not None:
        total = total_of(column)
        assert isinstance(total, float)
        return total if function == "sum" else total / len(numbers)
    if function in ("sum", "average", "max", "min"):
        return _cell(column, subset, function, date1904, quirks)
    if function == "product":
        product = 1.0 if numbers else 0.0
        for x in numbers:
            product *= x
        return product if math.isfinite(product) else ErrorValue.NUM
    n = len(numbers)
    if n < (2 if function in ("stdev", "var") else 1):
        return ErrorValue.DIV0
    total = plain_sum(numbers)
    squares = plain_sum([x * x for x in numbers])
    if total_of is not None:
        squared = {i: None if (x := _number(column[i], date1904)) is None else x * x
                   for i in subset}  # fmt: skip
        total, squares = (
            float(total_of(values))  # type: ignore[arg-type]
            for values in (column, squared)
        )
    if function in ("stdev", "var"):
        variance = (squares - total * total / n) / (n - 1)
    else:
        variance = (n * squares - total * total) / (n * n)
    variance = max(variance, 0.0)
    return math.sqrt(variance) if function.startswith("stdev") else variance


def _by_functions(settings: Mapping[str, Field], name: str) -> tuple[str, ...]:
    """The functions of a field's subtotals, none where they are automatic or off."""
    given = settings.get(name, _DEFAULT).subtotals
    return given if isinstance(given, tuple) else ()


_ABSORBING = frozenset({"max", "min", "product"})
"""The functions that make the totals of totals leave out innermost rows without numbers."""
_MOMENTS = frozenset({"count_numbers", "sum", "squares"})
_KEEPS: Mapping[str, frozenset[str]] = MappingProxyType({
    "sum": frozenset({"sum"}), "max": frozenset({"max"}), "min": frozenset({"min"}),
    "product": frozenset({"product"}), "count_numbers": frozenset({"count_numbers"}),
    "average": frozenset({"count_numbers", "sum"}), "stdev": _MOMENTS, "stdevp": _MOMENTS,
    "var": _MOMENTS, "varp": _MOMENTS,
})  # fmt: skip
"""The statistics of its numbers each function needs; a count of the records is always there."""


def _from_held(
    column: Sequence[Value],
    subset: list[int],
    function: str,
    held: frozenset[str],
    date1904: bool,
    quirks: Quirks,
) -> Value:
    """A subtotal by function out of the statistics ``held`` alone, any other taken as 0.

    What Excel shows in the totals across the other axis for a field inside the values field
    (capture ``pivot_values_first``): the function's own formula, a missing sum of squares giving a
    variance of 0; an error among the records shows only where a statistic but the count of
    numbers is held.
    """
    if function == "count":
        error = _first_error(column, subset) if held - {"count_numbers"} else None
        return _count(column, subset) if error is None else error
    if held - {"count_numbers"} and (error := _first_error(column, subset)) is not None:
        return error
    if all(column[i] is None for i in subset):
        return None
    if held >= _KEEPS[function]:
        clean = [i for i in subset if not isinstance(column[i], ErrorValue)]
        return _by_function(column, clean, function, date1904, quirks)
    if function in ("sum", "max", "min", "product", "count_numbers"):
        return 0.0
    n = len([i for i in subset if _number(column[i], date1904) is not None])
    if "count_numbers" not in held or n < (2 if function in ("stdev", "var") else 1):
        return ErrorValue.DIV0
    return 0.0  # no sum, or no sum of squares


_BASED = frozenset(
    {"percent_of", "difference_from", "percent_difference_from", "running_total_in",
     "percent_of_parent_total", "percent_running_total_in", "rank_smallest_to_largest",
     "rank_largest_to_smallest"}
)  # fmt: skip
_ITEMED = frozenset({"percent_of", "difference_from", "percent_difference_from"})
_SHOW_AS = frozenset(ShowAs.__args__)  # type: ignore[attr-defined]


def _check_given(
    source: Mapping[str, Sequence[Value]],
    axes: Sequence[str],
    settings: Mapping[str, Field],
    items: Mapping[str, Sequence[Item]],
    shared_items: Mapping[str, Sequence[Value]],
    calculated: Mapping[str, str],
    fields: int,
) -> None:
    """Refuse what would be read and then left out of the result without a word.

    Raises:
        UnsupportedError: Items, shared items or settings of a field that is no source column and
            has no grouping: hidden items and filters there would change the table unseen.
        ValueError: A source column of another length, a field in two places, a grouping of a
            field the source lacks, or a ``sort``, ``form``, ``sort_by`` or ``sort_at`` that is
            none.
    """
    from xlrecalc._evaluate import UnsupportedError

    if len({len(column) for column in source.values()}) > 1:
        raise ValueError("the source's columns differ in length")
    twice = next((name for name in axes if list(axes).count(name) > 1), None)
    if twice is not None:
        raise ValueError(f"{twice!r} is in two places: a field is on one axis, once")
    for name, spec in settings.items():
        if spec.grouping is not None and spec.grouping.base not in source:
            raise ValueError(f"{name!r} groups {spec.grouping.base!r}, no source column")
        if spec.sort not in ("manual", "ascending", "descending"):
            raise ValueError(f"no sort {spec.sort!r}")
        if spec.form not in ("compact", "outline", "tabular"):
            raise ValueError(f"no form {spec.form!r}")
        if spec.sort_by is not None and not 0 <= spec.sort_by < fields:
            raise ValueError(f"{name!r} is sorted by data field {spec.sort_by}, of {fields}")
        lacking = next((other for other in spec.sort_at or {} if other not in axes), None)
        if lacking is not None:
            raise ValueError(f"{name!r} is sorted at an item of {lacking!r}, on no axis")
    grouped = {name for name, spec in settings.items() if spec.grouping is not None}
    known = {*source, *grouped}
    for what, given in (("items", items), ("shared items", shared_items), ("settings", settings)):
        for name in given:
            # filters alone are tested later: off the table Excel applies none but a date's
            fine = given is settings and (name in calculated or settings[name].filters)
            if name not in known and not fine:
                raise UnsupportedError(
                    f"{what} of {name!r}, which is no source column and has no grouping given"
                )


def _check_shown(
    data: Sequence[DataField], rows: Sequence[str], columns: Sequence[str],
    settings: Mapping[str, Field], known: set[str],
) -> None:  # fmt: skip
    """Each data field's ``show_as`` with what it needs; the shape Excel gets wrong refused."""
    from xlrecalc._evaluate import UnsupportedError

    for d in data:
        if d.show_as not in _SHOW_AS:
            raise ValueError(f"unknown show_as {d.show_as!r}")
        if d.show_as not in _BASED:
            continue
        if d.base_field not in known:
            raise ValueError(f"{d.show_as} needs a base field: no field named {d.base_field!r}")
        if d.show_as in _ITEMED and d.base_item is None:
            raise ValueError(f"{d.show_as} needs a base item")
        if (
            d.base_field in columns
            and len(data) > 1
            and columns.index(d.base_field) < len(columns) - 1
            and _functions(settings.get(d.base_field, _DEFAULT))
        ):  # Excel mixes the data fields in such a field's subtotal columns
            raise UnsupportedError(
                f"{d.show_as} by a column field with subtotals beside two data fields"
            )


def _div(x: Value, den: Value) -> Value:
    if isinstance(x, ErrorValue):
        return x
    if isinstance(den, ErrorValue):
        return den
    if not isinstance(den, float) or den == 0:
        return ErrorValue.DIV0
    return (x if isinstance(x, float) else 0.0) / den


def _shown(
    spec: DataField,
    raw: Mapping[tuple[int, int], Value],
    ra: _Axis,
    ca: _Axis,
    rows: Sequence[str],
    columns: Sequence[str],
    unverified: set[tuple[int, int, int]],
    d: int,
) -> dict[tuple[int, int], Value]:
    """A data field's values shown as ``spec.show_as`` says (module docstring, "Shown values")."""
    form = spec.show_as
    gr, gc = ra.totals[()], ca.totals[()]
    out: dict[tuple[int, int], Value] = {}
    for (r, c), v in raw.items():
        rf, cf = ra.lines[r].function, ca.lines[c].function
        if ra.empty[r] or ca.empty[c] or (rf and cf and rf != cf):
            out[(r, c)] = None
        elif form == "percent_of_grand_total":
            out[(r, c)] = _div(v, raw[(gr, gc)])
        elif form == "percent_of_row_total":
            out[(r, c)] = _div(v, raw[(r, gc)])
        elif form == "percent_of_column_total":
            out[(r, c)] = _div(v, raw[(gr, c)])
        elif form == "index":
            g, rt, ct = raw[(gr, gc)], raw[(r, gc)], raw[(gr, c)]
            bad = next((x for x in (v, g, rt, ct) if isinstance(x, ErrorValue)), None)
            if bad is not None:
                out[(r, c)] = bad
            elif not all(isinstance(x, float) and x != 0 for x in (g, rt, ct)):
                out[(r, c)] = ErrorValue.DIV0
            else:
                x = v if isinstance(v, float) else 0.0
                out[(r, c)] = x * g / rt / ct  # type: ignore[operator]
        elif form in ("percent_of_parent_row_total", "percent_of_parent_column_total"):
            on_rows = form == "percent_of_parent_row_total"
            axis, k = (ra, r) if on_rows else (ca, c)
            parent = _parent(axis, k)
            if parent is None:  # Excel divides by the next item's total there
                from xlrecalc._evaluate import UnsupportedError

                raise UnsupportedError(f"{form} on the innermost field's subtotals by function")
            pv = raw[(parent, c)] if on_rows else raw[(r, parent)]
            out[(r, c)] = _of_parent(v, pv)
        elif spec.base_field not in (*rows, *columns):  # capture pivot_moved
            running = form == "percent_running_total_in" and isinstance(v, ErrorValue)
            out[(r, c)] = v if running else ErrorValue.NA
        else:
            out[(r, c)] = _based(spec, raw, ra, ca, rows, columns, r, c, unverified, d)
    return out


def _parent(axis: _Axis, k: int) -> int | None:
    """The line holding the totals of a line's parent group: the grand total's is itself."""
    line = axis.lines[k]
    if line.kind == "grand" or not line.members:
        return k
    return axis.totals.get(line.members[:-1])


def _of_parent(v: Value, parent: Value) -> Value:
    if isinstance(v, ErrorValue) or isinstance(parent, ErrorValue):
        return None  # an error, the value's or the parent's: an empty cell
    if not isinstance(parent, float) or parent == 0:
        return None
    return (v if isinstance(v, float) else 0.0) / parent


def _based(
    spec: DataField,
    raw: Mapping[tuple[int, int], Value],
    ra: _Axis,
    ca: _Axis,
    rows: Sequence[str],
    columns: Sequence[str],
    r: int,
    c: int,
    unverified: set[tuple[int, int, int]],
    d: int,
) -> Value:
    """A value shown relative to its base field's items (module docstring, "Shown values")."""
    assert spec.base_field is not None
    on_rows = spec.base_field in rows
    axis, x = (ra, r) if on_rows else (ca, c)
    level = (rows if on_rows else columns).index(spec.base_field)
    line = axis.lines[x]
    m = line.members
    v = raw[(r, c)]
    if isinstance(v, ErrorValue) and spec.show_as == "percent_running_total_in":
        return v  # on every line, the base field's or not
    if line.kind == "grand" or len(m) <= level or m[level] < 0:
        return None

    def at(j: int) -> int | None:
        key = (*m[:level], j, *m[level + 1 :])
        return axis.index.get((key, line.kind, line.function))

    def value(k: int) -> Value:
        return raw[(k, c)] if on_rows else raw[(r, k)]

    order = _order(axis, m[:level], level)
    i = m[level]
    form = spec.show_as
    if form == "percent_of_parent_total":
        if line.function is not None:
            return None  # a subtotal by function: an empty cell
        parent = axis.totals.get(m[: level + 1], x)
        return _of_parent(v, value(parent))
    if form in (
        "running_total_in",
        "percent_running_total_in",
        "rank_smallest_to_largest",
        "rank_largest_to_smallest",
    ):
        lines = [k for j in order if (k := at(j)) is not None]
        if form.startswith("rank_"):
            if not isinstance(v, float):
                return None  # empty or an error: unranked
            seen = {value(k) for k in lines}
            numbers = {y for y in seen if isinstance(y, float)}
            higher = [
                y for y in numbers if (y > v if form == "rank_largest_to_smallest" else y < v)
            ]
            return float(len(higher) + 1)
        upto = lines[: [axis.lines[k].members[level] for k in lines].index(i) + 1]
        running = _running([value(k) for k in upto])
        if form == "running_total_in":
            return running
        total = _running([value(k) for k in lines])
        if isinstance(running, ErrorValue):
            return running
        if isinstance(total, ErrorValue):
            return total
        if total == 0:  # every value 0 or empty: an empty cell; else #DIV/0!
            values = [value(k) for k in lines]
            return None if all(y is None or y == 0 for y in values) else ErrorValue.DIV0
        return running / total  # type: ignore[operator]
    base = spec.base_item
    if base == "previous" or base == "next":  # among the items that have such a line
        present = [j for j in order if at(j) is not None]
        k = present.index(i) + (-1 if base == "previous" else 1)
        j = present[k] if 0 <= k < len(present) else i
    else:
        assert isinstance(base, int)
        j = base
    if j == i:
        if form != "percent_of" or v is None:
            return None
        if isinstance(v, ErrorValue):
            return v
        return ErrorValue.DIV0 if v == 0 else 1.0
    other = at(j)
    if other is None:
        return ErrorValue.NA
    b = value(other)
    if form == "difference_from":
        if isinstance(v, ErrorValue):
            return v
        if isinstance(b, ErrorValue):
            return b
        return (v if isinstance(v, float) else 0.0) - (b if isinstance(b, float) else 0.0)
    if v is None:
        return ErrorValue.NULL
    if isinstance(v, ErrorValue):
        return v
    if b is None or isinstance(b, ErrorValue):
        return None
    if not isinstance(v, float) or not isinstance(b, float):
        raise AssertionError((v, b))  # a pivot's values are numbers, errors or empty
    if b == 0:
        return ErrorValue.DIV0
    return (v - b) / b if form == "percent_difference_from" else v / b


def _running(values: list[Value]) -> Value:
    """A running total: the values added in display order, empty ones left out."""
    total = 0.0
    for y in values:
        if isinstance(y, ErrorValue):
            return y
        if isinstance(y, float):
            total += y
    return total


def _order(axis: _Axis, prefix: tuple[int, ...], level: int) -> list[int]:
    """The items of the field at ``level`` under ``prefix``, in display order."""
    if level not in axis.orders:
        found: dict[tuple[int, ...], dict[int, None]] = {}
        for line in axis.lines:
            m = line.members
            if len(m) > level and m[level] >= 0:
                found.setdefault(m[:level], {}).setdefault(m[level], None)
        axis.orders[level] = {under: list(seen) for under, seen in found.items()}
    return axis.orders[level].get(prefix, [])


def _number(v: Value, date1904: bool) -> float | None:
    if isinstance(v, bool) or v is None or isinstance(v, str | ErrorValue):
        return None
    if isinstance(v, dt.datetime):  # Excel's serial: before March 1900, one less (1900 a leap year)
        if date1904:
            base = dt.datetime(1904, 1, 1)
        elif v < dt.datetime(1900, 3, 1):
            base = dt.datetime(1899, 12, 31)
        else:
            base = dt.datetime(1899, 12, 30)
        return (v - base) / dt.timedelta(days=1)
    return float(v)


def _first_error(column: Sequence[Value], subset: list[int]) -> ErrorValue | None:
    for i in subset:
        if isinstance(column[i], ErrorValue):
            return column[i]  # type: ignore[return-value]
    return None


def _cell(
    column: Sequence[Value], subset: list[int], function: str, date1904: bool, quirks: Quirks
) -> Value:
    """A value of its records: their sum, count, average, max or min."""
    error = _first_error(column, subset)
    if function == "count":
        return _count(column, subset)
    if error is not None:
        return error
    if all(column[i] is None for i in subset):
        return None
    numbers = [x for i in subset if (x := _number(column[i], date1904)) is not None]
    if function == "sum":
        return _snapped_sum(numbers, quirks)
    if function == "average":
        return _snapped_sum(numbers, quirks) / len(numbers) if numbers else ErrorValue.DIV0
    if not numbers:
        return 0.0
    return max(numbers) if function == "max" else min(numbers)


def _count(column: Sequence[Value], subset: list[int]) -> Value:
    """The records holding anything, or an empty cell."""
    n = len([i for i in subset if column[i] is not None])
    return float(n) if n else None


def _add(parts: list[Value], quirks: Quirks) -> Value:
    """A sum's total: its children's values added in display order, empty ones left out."""
    numbers = [p for p in parts if isinstance(p, float)]
    return _snapped_sum(numbers, quirks) if numbers else None


def _snapped_sum(values: Any, quirks: Quirks) -> float:
    """Left to right, as ``SUM`` adds a range, with cancellation snapping.

    A result within 8 units of the last place of the sum before it is 0
    (``Quirks.cancellation_snapping``).
    """
    if not quirks.cancellation_snapping:
        return plain_sum(values)
    s = 0.0
    for v in values:
        r = s + v
        s = 0.0 if s and r and abs(r) < 8 * math.ulp(s) else r
    return s
