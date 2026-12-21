"""Recalculate Excel workbooks in pure Python and write the results back as cached values."""

from __future__ import annotations

from xlio import LimitError, PackageError

from xlrecalc._check import RecalcCheck
from xlrecalc._conditional import ConditionalFormula
from xlrecalc._custom import BUILTIN, OMITTED, CompiledPattern, Functions, Match, RegexEngine
from xlrecalc._evaluate import Formula, Reference, UnsupportedError, evaluate
from xlrecalc._limits import ReadLimits
from xlrecalc._ordering import criterion, duplicate_counts, equal, sort_key
from xlrecalc._quirks import Quirks
from xlrecalc._recalc import recalculate
from xlrecalc._report import CellRef, CellState, CellStatus, Report
from xlrecalc._values import ErrorValue
from xlrecalc._workbook import (
    CachedUpdates,
    CellValue,
    FormulaError,
    Loader,
    Workbook,
    file_formula,
    load,
)

__version__ = "0.19.0"

__all__ = [
    "BUILTIN",
    "OMITTED",
    "CachedUpdates",
    "CellRef",
    "CellState",
    "CellStatus",
    "CellValue",
    "CompiledPattern",
    "ConditionalFormula",
    "ErrorValue",
    "Formula",
    "FormulaError",
    "Functions",
    "LimitError",
    "Loader",
    "Match",
    "PackageError",
    "Quirks",
    "ReadLimits",
    "RecalcCheck",
    "Reference",
    "RegexEngine",
    "Report",
    "UnsupportedError",
    "Workbook",
    "__version__",
    "criterion",
    "duplicate_counts",
    "equal",
    "evaluate",
    "file_formula",
    "load",
    "recalculate",
    "sort_key",
]
