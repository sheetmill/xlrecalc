"""Excel's UPPER, LOWER and PROPER (capture ``case_maps``, ``src/xlrecalc/_casemaps.py``).

The capture's rows for the four functions are the same on both platforms, so one table serves
both; the committed module is what ``tools/case_tables.py`` writes from the capture.
"""

from __future__ import annotations

import importlib.util
from pathlib import Path

ROOT = Path(__file__).parents[1]
CAPTURES = ROOT / "tests" / "captures"


def _rows(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_the_platforms_agree() -> None:
    assert _rows(CAPTURES / "case_maps.tsv") == _rows(CAPTURES / "windows" / "case_maps.tsv")


def test_the_module_is_what_the_generator_writes() -> None:
    spec = importlib.util.spec_from_file_location("case_tables", ROOT / "tools" / "case_tables.py")
    assert spec is not None
    assert spec.loader is not None
    tool = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(tool)
    written = (ROOT / "src" / "xlrecalc" / "_casemaps.py").read_text(encoding="utf-8")
    assert tool.source() == written
