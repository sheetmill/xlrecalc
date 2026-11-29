"""The command line every capture script takes.

A capture script never drives Excel by default. Each takes an explicit action, parsed by
``argparse`` before anything else runs: ``--help`` prints the usage and exits, and a missing
action or an unknown argument is an error, so a mistyped command never reaches Excel.
``tests/test_capture_cli.py`` holds every script in ``capture/`` to this.
"""

from __future__ import annotations

import argparse
from collections.abc import Callable, Sequence
from typing import Any


def command(module: str, doc: str | None) -> tuple[argparse.ArgumentParser, Any]:
    """A parser for ``python -m MODULE`` whose action is required, and its subparsers.

    Args:
        module: The module's dotted name, such as ``"capture.name_probe"``.
        doc: The module's docstring, shown by ``--help``.

    Returns:
        The parser and the object whose ``add_parser`` adds an action (see ``action``).
    """
    parser = plain(module, doc)
    actions = parser.add_subparsers(dest="action", required=True, metavar="ACTION")
    return parser, actions


def plain(module: str, doc: str | None) -> argparse.ArgumentParser:
    """A parser for ``python -m MODULE`` without actions, for a script whose action is its operand.

    Such a script (``pipeline``, ``dynamic_probe``, ``slow_probe``) names what it captures, with
    ``nargs="+"`` and ``choices``, so that a missing or unknown name is an error as well.
    """
    return argparse.ArgumentParser(
        prog=f"python -m {module}",
        description=doc,
        formatter_class=argparse.RawDescriptionHelpFormatter,
        allow_abbrev=False,
    )


def action(actions: Any, name: str, summary: str) -> argparse.ArgumentParser:
    """Add the action ``name``, whose options take no abbreviation."""
    parser: argparse.ArgumentParser = actions.add_parser(
        name, help=summary, description=summary, allow_abbrev=False
    )
    return parser


def run_only(
    module: str,
    doc: str | None,
    argv: Sequence[str] | None,
    run: Callable[[], object],
    summary: str = "drive Excel and write the capture",
) -> None:
    """Parse a command line whose one action is ``run``, then call ``run``.

    Args:
        module: The module's dotted name.
        doc: The module's docstring.
        argv: The arguments, ``sys.argv[1:]`` when None.
        run: What the ``run`` action does.
        summary: The action's help text.
    """
    parser, actions = command(module, doc)
    action(actions, "run", summary)
    parser.parse_args(argv)
    run()
