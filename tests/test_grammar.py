"""The formula grammar (``xlrecalc._grammar``) and the structure layer stand apart from the engine.

The grammar's modules import only the standard library and each other, and the structure layer
(``xlrecalc._structure``, and the public ``xlrecalc.structure`` over it) only those, so that they
can leave the package as a whole; what the engine knows comes in as arguments.
"""

from __future__ import annotations

import ast
import subprocess
import sys
from pathlib import Path

import pytest

from xlrecalc._grammar._tokens import ERROR_TEXTS
from xlrecalc._values import USUAL

GRAMMAR = Path(__file__).resolve().parent.parent / "src" / "xlrecalc" / "_grammar"


def _imports(path: Path) -> set[str]:
    """Every module a file imports, at any depth (function-level imports too)."""
    found: set[str] = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            found.update(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            assert node.level == 0, f"{path.name}: a relative import"
            found.add(node.module or "")
    return found


def test_the_grammar_imports_only_the_standard_library_and_itself():
    modules = sorted(GRAMMAR.glob("*.py"))
    assert {p.stem for p in modules} >= {"_tokens", "_nodes", "_parser", "_fileform", "_prefixes"}
    for path in modules:
        for name in _imports(path):
            top = name.split(".")[0]
            assert name.startswith("xlrecalc._grammar") or (
                top in sys.stdlib_module_names or top == "__future__"
            ), f"{path.name} imports {name}"


@pytest.mark.parametrize("module", ["_structure", "structure"])
def test_the_structure_layer_imports_only_the_standard_library_and_the_grammar(module):
    # xlrecalc._structure and the public xlrecalc.structure stand apart from the engine too, so
    # that they can leave with the grammar
    path = GRAMMAR.parent / f"{module}.py"
    # structure.sheet_sizes measures through xlformat (the Normal font), outside the layer
    allowed = ("xlrecalc", "xlrecalc._structure") + (
        ("xlrecalc._sheet_sizes", "xlrecalc._prefixes") if module == "structure" else ()
    )
    for name in _imports(path):
        top = name.split(".")[0]
        assert (
            name in allowed
            or name.startswith("xlrecalc._grammar")
            or (top in sys.stdlib_module_names or top == "__future__")
        ), f"{path.name} imports {name}"


def test_the_error_texts_are_the_engines():
    assert sorted(ERROR_TEXTS) == sorted(USUAL)
    assert len(set(ERROR_TEXTS)) == len(ERROR_TEXTS)


def test_the_grammar_and_the_structure_layer_load_without_the_engine():
    # A fresh interpreter, the package's own __init__ (which loads the engine) bypassed
    code = f"""
import importlib, sys, types
pkg = types.ModuleType("xlrecalc")
pkg.__path__ = [{str(GRAMMAR.parent)!r}]
sys.modules["xlrecalc"] = pkg
fileform = importlib.import_module("xlrecalc._grammar._fileform")
parser = importlib.import_module("xlrecalc._grammar._parser")
parser.parse("SUM(Sheet2!A1:B2)+#N/A")
structure = importlib.import_module("xlrecalc._structure")
structure.edit_sheet(b"<worksheet/>", structure.Edit("rows", "S", 2, 1), sheet="S", edited=True)
public = importlib.import_module("xlrecalc.structure")
public.edit_sheet(b"<worksheet/>", public.Edit.insert_rows("S", 2), sheet="S", edited=True)
print(fileform.file_form("=ifna(a1,1.50)", known={{"IFNA"}}, number=lambda t: t.rstrip("0")))
print(sorted(m for m in sys.modules if m.split(".")[0] in ("xlrecalc", "xlio", "xlformat")))
"""
    out = subprocess.run([sys.executable, "-I", "-c", code], capture_output=True, text=True)
    assert out.returncode == 0, out.stderr
    printed, loaded = out.stdout.splitlines()
    assert printed == "_xlfn.IFNA(A1,1.5)"
    apart = ("xlrecalc", "xlrecalc._structure", "xlrecalc.structure", "xlrecalc._prefixes")
    assert all(m in apart or m.startswith("xlrecalc._grammar") for m in eval(loaded))
