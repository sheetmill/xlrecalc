"""Files no Excel writes, refused where Excel refuses them (capture ``crafted_files``).

A shared formula's ``si`` of 2^31-1 opens (Excel renumbers it); one from 2^32-1 on, and a workbook
with no sheet, make Excel refuse the file, and loading them is a plain ``PackageError``.
"""

from __future__ import annotations

from pathlib import Path

import pytest
import xlio

from tests.xlsx_files import package
from xlrecalc._load import load

CAPTURES = Path(__file__).with_name("captures")
INDEX = {
    "si_zero": 0,
    "si_65535": 65535,
    "si_2_31": 2**31 - 1,
    "si_max": 2**32 - 1,
    "si_past": 10**10,
    "si_2_64": 2**64 - 1,
}


def _book(tmp_path: Path, case: str) -> Path:
    if case == "no_sheets":
        data = package(sheets="")
    else:
        si = INDEX[case]
        cells = (
            f'<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="{si}">D1*2</f></c>'
            '<c r="D1"><v>1</v></c></row>'
            f'<row r="2"><c r="B2"><f t="shared" si="{si}"/></c><c r="D2"><v>2</v></c></row>'
        )
        data = package(cells)
    path = tmp_path / f"{case}.xlsx"
    path.write_bytes(data)
    return path


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_file_opens_or_is_refused_as_excel_does(tmp_path: Path, platform: str) -> None:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "crafted_files.tsv"
    rows = [line.split("\t") for line in path.read_text("utf-8").splitlines() if line[:1] != "#"]
    assert [r[0] for r in rows] == [*INDEX, "no_sheets"]
    for case, opened, *rest in rows:
        if opened == "True":
            engine = load(str(_book(tmp_path, case)), recalc_on_load="full", platform=platform)
            engine.recalculate(full=True)
            assert (engine.get(0, 0, 1), engine.get(0, 1, 1)) == (float(rest[2]), float(rest[4]))
        else:
            with pytest.raises(xlio.PackageError, match="which Excel refuses"):
                load(str(_book(tmp_path, case)), platform=platform)
