"""Committed files carry no personal data: none that Office saves into a document, no home path."""

import re
import subprocess
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SUFFIXES = (".xlsx", ".docx", ".pptx")
# Excel saves the folder a workbook was saved in (x15ac:absPath in xl/workbook.xml) and the user
# who saved it (cp:lastModifiedBy in docProps/core.xml).
MARKERS = (b"absPath", b"lastModifiedBy")
# Home-directory paths, in any part: a cached CELL("filename") value, an external link, a
# saved path. Excel writes / and \ as they are, and XML may escape neither.
HOME = re.compile(rb"/Users/|/home/|[A-Za-z]:\\Users\\", re.I)
HOME_IN_JSON = re.compile(rb"[A-Za-z]:\\\\Users\\\\", re.I)
# The author Excel records (dc:creator in docProps/core.xml) is the user's name; a fixture may
# name only the tool that wrote it.
CREATOR = re.compile(rb"<dc:creator>([^<]*)</dc:creator>")
TOOLS = frozenset({b"", b"openpyxl", b"xlrecalc"})
# The user who last refreshed a pivot cache: ``capture/strip.py`` writes ``user``.
REFRESHED = re.compile(rb"""\brefreshedBy\s*=\s*("[^"]*"|'[^']*')""")
# The files that may hold a home path: this one, and the one that tests a path in Excel's container
# on an account ``u``.
NAMING_HOMES = frozenset({"tests/test_fixtures.py", "tests/test_excel_steps.py"})
# Elements of docProps/app.xml that name an organization or a person when filled in.
FILLED = re.compile(rb"<(Company|Manager)>[^<]+</")
# Parts holding comments name their authors: Excel's comments and threaded comments and their
# persons, Word's and PowerPoint's comments and comment authors.
COMMENTS = re.compile(r"(^|/)(comments?\d*|threadedComment\w*|persons?|commentAuthors)\.xml$", re.I)


def committed(suffixes: tuple[str, ...] | None) -> list[Path]:
    """Committed files with these suffixes (all for ``None``): tracked ones, or under an sdist the
    files it holds."""
    try:
        listed = subprocess.run(
            ["git", "ls-files"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split()
        files = [ROOT / name for name in listed]
    except (OSError, subprocess.CalledProcessError):
        files = [p for p in ROOT.rglob("*") if not {".venv", "__pycache__"} & {*p.parts}]
    return sorted(
        p for p in files if (suffixes is None or p.suffix.lower() in suffixes) and p.is_file()
    )


DOCUMENTS = committed(SUFFIXES)
# Parts taken out of a workbook Excel saved and committed alone, such as the rich-value parts of
# the dyn_* captures.
PARTS = [p for p in committed((".xml",)) if "captures" in p.parts]


def _check_part(name: str, data: bytes) -> None:
    for marker in MARKERS:
        assert marker not in data, f"{name} contains {marker.decode()}"
    assert not FILLED.search(data), f"{name} names a company or manager"
    assert not HOME.search(data), f"{name} holds a home-directory path"
    for creator in CREATOR.findall(data):
        assert creator.strip() in TOOLS, f"{name}: dc:creator {creator.decode()!r}"
    for by in REFRESHED.findall(data):
        assert by[1:-1] == b"user", f"{name}: refreshedBy {by.decode()}"


@pytest.mark.parametrize("path", DOCUMENTS, ids=lambda p: p.relative_to(ROOT).as_posix())
def test_no_personal_data(path):
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        assert "docProps/custom.xml" not in names, "custom document properties"
        assert "docMetadata/LabelInfo.xml" not in names, "a sensitivity label"
        for name in names:
            assert not COMMENTS.search(name), f"{name}: comments name their authors"
            _check_part(name, archive.read(name))


@pytest.mark.parametrize("path", PARTS, ids=lambda p: p.relative_to(ROOT).as_posix())
def test_no_personal_data_in_a_loose_part(path):
    assert not COMMENTS.search(path.name), f"{path.name}: comments name their authors"
    _check_part(path.name, path.read_bytes())


def test_no_home_path_in_any_other_file():
    others = [p for p in committed(None) if p.suffix.lower() not in SUFFIXES]
    assert len(others) > 300
    found = [
        name
        for p in others
        if (name := p.relative_to(ROOT).as_posix()) not in NAMING_HOMES
        and (HOME.search(data := p.read_bytes()) or HOME_IN_JSON.search(data))
    ]
    assert not found


def test_the_user_of_a_pivot_cache_is_found():
    for data in (b'<x refreshedBy="Jane" a="1"/>', b"<x refreshedBy='Jane'/>"):
        with pytest.raises(AssertionError, match="Jane"):
            _check_part("cache.xml", data)
    _check_part("cache.xml", b'<x refreshedBy="user"/>')


def test_loose_parts_are_found():
    assert any(p.name.startswith("dyn_") and p.name.endswith("_rdrichvalue.xml") for p in PARTS)


def test_a_person_as_creator_is_found():
    found = CREATOR.findall(b"<dc:creator>Jane Doe</dc:creator>")
    assert found == [b"Jane Doe"]
    assert found[0] not in TOOLS


def test_home_paths_are_found():
    assert HOME.search(b"<v>/Users/someone/Documents/[a.xlsx]Sheet1</v>")
    assert HOME.search(rb"<v>C:\Users\someone\a.xlsx</v>")
    assert not HOME.search(b"<v>Users</v>")
