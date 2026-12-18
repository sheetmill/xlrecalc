"""``structure.edit_chart`` is deprecated: it warns, from the caller's line, and moves as before."""

from __future__ import annotations

import pytest

from xlrecalc import _structure, structure
from xlrecalc.structure import Edit

CHART = (
    b'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
    b"<c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f>"
    b"</c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"
)


@pytest.mark.parametrize(
    "edit",
    [
        Edit.insert_rows("Data", 1),
        Edit.delete_rows("Data", 2),
        Edit.rename_sheet("Data", "New name"),
        Edit.delete_sheet("Data", ["Data", "Other"]),
        Edit.sort("Data", (1, 1, 3, 1), [2, 1, 0]),
    ],
)
def test_edit_chart_warns_and_gives_what_it_gave(edit: Edit) -> None:
    with pytest.warns(DeprecationWarning, match=r"structure\.edit_chart is deprecated") as caught:
        made = structure.edit_chart(CHART, edit)
    assert caught[0].filename == __file__  # the caller's line, not the library's
    expected = CHART if edit._edit.kind == "sort" else _structure.edit_chart(CHART, edit._edit)
    assert made == expected


def test_its_references_still_move() -> None:
    with pytest.warns(DeprecationWarning, match="edit_chart"):
        made = structure.edit_chart(CHART, Edit.insert_rows("Data", 1))
    assert b"<c:f>Data!$A$2:$A$4</c:f>" in made
