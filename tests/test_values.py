"""ErrorValue (ARCHITECTURE.md §4.2)."""

import enum
import pickle

import pytest
import xlformat
import xlio

from xlrecalc._values import USUAL, ErrorValue, from_xlformat

CONSTANTS = {
    "NULL": ("#NULL!", 1), "DIV0": ("#DIV/0!", 2), "VALUE": ("#VALUE!", 3), "REF": ("#REF!", 4),
    "NAME": ("#NAME?", 5), "NUM": ("#NUM!", 6), "NA": ("#N/A", 7),
    "GETTING_DATA": ("#GETTING_DATA", 8),
    "SPILL": ("#SPILL!", 9), "CONNECT": ("#CONNECT!", 10), "BLOCKED": ("#BLOCKED!", 11),
    "UNKNOWN": ("#UNKNOWN!", 12), "FIELD": ("#FIELD!", 13), "CALC": ("#CALC!", 14),
    "BUSY": ("#BUSY!", 16), "PYTHON": ("#PYTHON!", 19), "TIMEOUT": ("#TIMEOUT!", 20),
}  # fmt: skip


@pytest.mark.parametrize(("name", "pair"), CONSTANTS.items())
def test_each_constant_is_the_usual_pair_of_its_text(name: str, pair: tuple[str, int]) -> None:
    error = getattr(ErrorValue, name)
    assert (error.text, error.error_type) == pair
    assert ErrorValue(pair[0]) is error
    assert ErrorValue(pair[0], None) is error
    assert ErrorValue(*pair) is error
    assert repr(error) == f"ErrorValue.{name}"
    assert eval(repr(error)) is error


def test_the_constants_are_every_text_and_no_external() -> None:
    assert {text for text, _ in CONSTANTS.values()} == set(USUAL)
    assert not hasattr(ErrorValue, "EXTERNAL")


def test_another_pair_is_its_own_interned_error() -> None:
    calc15 = ErrorValue("#CALC!", 15)
    assert calc15 is ErrorValue("#CALC!", 15)
    assert calc15 != ErrorValue.CALC
    assert hash(calc15) == hash(("#CALC!", 15))
    assert str(calc15) == "#CALC!"
    assert repr(calc15) == "ErrorValue('#CALC!', 15)"
    assert eval(repr(calc15)) is calc15
    assert len({calc15, ErrorValue.CALC}) == 2


def test_pickles_to_the_same_object() -> None:
    assert pickle.loads(pickle.dumps(ErrorValue.NA)) is ErrorValue.NA
    calc15 = ErrorValue("#CALC!", 15)
    assert pickle.loads(pickle.dumps(calc15)) is calc15


def test_not_a_str_and_never_equal_to_text() -> None:
    assert not isinstance(ErrorValue.NA, str)
    assert not isinstance(ErrorValue.NA, enum.Enum)
    assert str(ErrorValue.NA) == "#N/A"
    assert ErrorValue.NA != "#N/A"
    assert "#N/A" != ErrorValue.NA  # noqa: SIM300 - the reflected comparison is the point
    assert len({ErrorValue.NA, "#N/A"}) == 2


def test_never_equal_to_other_packages_errors() -> None:
    """Converted at the boundary with the constructor, never compared."""
    assert ErrorValue.NA != xlio.ErrorCode.NA
    assert ErrorValue.NA != xlformat.ExcelError.NA
    assert ErrorValue(xlio.ErrorCode.NA.text, xlio.ErrorCode.NA.error_type) is ErrorValue.NA


@pytest.mark.parametrize("text", ["", "N/A", "#n/a", "hello", "#", "#EXTERNAL!", "#FUTURE!", 7])
def test_refuses_a_text_it_does_not_know(text: object) -> None:
    with pytest.raises(ValueError, match="not an error Excel shows"):
        ErrorValue(text)  # type: ignore[arg-type]


@pytest.mark.parametrize("error_type", [-1, True, False, 15.0, "15"])
def test_refuses_an_error_type_not_a_non_negative_int(error_type: object) -> None:
    with pytest.raises(ValueError, match="non-negative int"):
        ErrorValue("#CALC!", error_type)  # type: ignore[arg-type]


def test_immutable() -> None:
    with pytest.raises(AttributeError):
        ErrorValue.NA.text = "#VALUE!"  # type: ignore[misc]
    with pytest.raises(AttributeError):
        ErrorValue.NA.error_type = 3  # type: ignore[misc]
    with pytest.raises(AttributeError):
        del ErrorValue.NA.text


def test_to_and_from_xlformat() -> None:
    assert from_xlformat(ErrorValue.NA.to_xlformat()) is ErrorValue.NA
    assert from_xlformat(xlformat.ExcelError("#DIV/0!")) is ErrorValue.DIV0
    assert str(ErrorValue("#CALC!", 15).to_xlformat()) == "#CALC!"
