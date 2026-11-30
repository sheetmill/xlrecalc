"""Set precision as displayed (``fullPrecision="0"``): a number stored as its cell shows it.

With the flag, Excel stores a formula's numeric result, and a number entered, as the cell's
number format displays it (capture ``precision``, Excel for Mac and Excel for Windows, which store
the same values): ``1.005`` under ``0.00`` is stored ``1.01``, ``1/3`` under General
``0.333333333333333``; formulas then read the stored value. Constants already in the file are not
rounded on opening. The rounding is xlformat's (``NumberFormat.displayed_number``); this module
parses each style's format once.
"""

from __future__ import annotations

import xlformat

from xlrecalc._cellinfo import CellStyles


class Displayed:
    """The number a cell shows, by the cell's style index in the workbook's cell formats."""

    __slots__ = ("_date1904", "_parsed", "_quirks", "_styles")

    def __init__(self, styles: CellStyles, date1904: bool, quirks: xlformat.Quirks) -> None:
        self._styles = styles
        self._date1904 = date1904
        self._quirks = quirks
        self._parsed: dict[int, xlformat.NumberFormat | None] = {}

    def number(self, style: int, value: float) -> float:
        """``value`` as a cell of style ``style`` shows it.

        A style the workbook does not define is General's; a format xlformat cannot read leaves
        the value as it is.
        """
        parsed = self._parsed
        if style in parsed:
            fmt = parsed[style]
        else:
            try:
                fmt = xlformat.NumberFormat.parse(self._styles.number_format(style))
            except ValueError:
                fmt = None
            parsed[style] = fmt
        if fmt is None:
            return value
        return fmt.displayed_number(value, date1904=self._date1904, quirks=self._quirks)
