"""Each capture script takes an explicit action and starts nothing without one (``capture/_cli``).

The scripts are imported and their ``main`` called in this process with every way of starting a
process replaced by a failure, so a script that fell through to driving Excel fails here instead
of starting it.
"""

from __future__ import annotations

import ast
import importlib
import os
import subprocess
from pathlib import Path

import pytest

CAPTURE = Path(__file__).resolve().parent.parent / "capture"
SCRIPTS = sorted(p.stem for p in CAPTURE.glob("*.py") if '__name__ == "__main__"' in p.read_text())


def _main_block(tree: ast.Module) -> ast.If:
    (block,) = [
        node
        for node in tree.body
        if isinstance(node, ast.If) and ast.unparse(node.test) == "__name__ == '__main__'"
    ]
    return block


def test_the_scripts_are_found():
    assert len(SCRIPTS) > 40
    assert {"entry_probe", "pipeline", "excel_watch"} <= set(SCRIPTS)


@pytest.mark.parametrize("name", SCRIPTS)
def test_a_script_reads_its_arguments_only_through_main(name):
    source = (CAPTURE / f"{name}.py").read_text()
    assert "sys.argv" not in source  # argparse reads them, in _cli
    block = _main_block(ast.parse(source))
    *imports, last = block.body
    assert all(isinstance(node, ast.ImportFrom) for node in imports)
    assert isinstance(last, ast.Expr)
    assert isinstance(last.value, ast.Call)
    assert ast.unparse(last.value) in ("main()", f"{name}.main()")


@pytest.fixture
def no_processes(monkeypatch):
    def refuse(*args, **kwargs):
        raise AssertionError(f"a capture script started a process: {args[:1]}")

    monkeypatch.setattr(subprocess, "Popen", refuse)
    for name in ("system", "fork", "posix_spawn", "posix_spawnp", "execv", "execvp", "execve"):
        if hasattr(os, name):
            monkeypatch.setattr(os, name, refuse)


@pytest.mark.parametrize("name", SCRIPTS)
@pytest.mark.parametrize(
    ("argv", "code"),
    [(["--help"], 0), ([], 2), (["--no-such-option"], 2), (["no-such-action"], 2)],
)
def test_no_action_or_an_unknown_one_starts_nothing(name, argv, code, no_processes, capsys):
    pytest.importorskip("openpyxl")  # most scripts build their workbooks with it
    module = importlib.import_module(f"capture.{name}")
    with pytest.raises(SystemExit) as stop:
        module.main(argv)
    assert stop.value.code == code
    if code == 0:
        assert capsys.readouterr().out.startswith(f"usage: python -m capture.{name} ")
