"""Write ``src/xlrecalc/_casemaps.py`` from capture ``case_maps``: Excel's UPPER, LOWER and PROPER.

    uv run python tools/case_tables.py

The capture holds ``UPPER``, ``LOWER``, ``PROPER`` and ``PROPER("x"&c)`` of every code point some
Unicode version (14 and 16) gives a case, and Excel for Mac and Excel for Windows give the same
characters for each (``tests/test_case_maps.py`` checks it). Each result is one character. The
module keeps only the characters a function changes, as ``str.translate`` tables; ``PROPER``
after a letter is ``LOWER``, so it has no table of its own. Python's own case methods are not
used: they map to more than one character (``ß`` to ``SS``) and change with its Unicode version.
"""

from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).parents[1]
CAPTURE = ROOT / "tests" / "captures" / "case_maps.tsv"
MODULE = ROOT / "src" / "xlrecalc" / "_casemaps.py"


def maps() -> dict[str, dict[str, str]]:
    """Each function's changed characters, from the capture: ``upper``, ``lower``, ``proper``."""
    out: dict[str, dict[str, str]] = {"upper": {}, "lower": {}, "proper": {}}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        _, group, _, _, inputs, kind, value = line.split("\t")
        if group not in out:
            continue
        (char,) = ast.literal_eval(inputs)
        result = ast.literal_eval(value)
        if kind != "str" or len(result) != 1:
            raise SystemExit(f"{group} of {char!r}: {kind} {result!r}, not one character")
        if result != char:
            out[group][char] = result
    return out


def _chunks(name: str, text: str) -> list[str]:
    body = ascii(text)[1:-1]
    lines, cur = [], ""
    for i in range(0, len(body)):
        cur += body[i]
        if len(cur) >= 84 and not cur.endswith("\\") and not body[i + 1 : i + 2].isalnum():
            lines.append(cur)
            cur = ""
    if cur:
        lines.append(cur)
    return [f"_{name} = (", *(f'    "{line}"' for line in lines), ")"]


def source() -> str:
    """The module's text."""
    out = [
        '"""Excel\'s UPPER, LOWER and PROPER, one character for one: generated, do not edit.',
        "",
        "Written by ``tools/case_tables.py`` from capture ``case_maps`` (Excel for Mac and Excel",
        "for Windows, the same characters). Each table maps the characters the function changes;",
        "every other character stays as it is.",
        '"""',
        "",
    ]
    for name, table in maps().items():
        keys = "".join(table)
        values = "".join(table[k] for k in keys)
        out += _chunks(f"{name.upper()}_FROM", keys)
        out += _chunks(f"{name.upper()}_TO", values)
    out += [
        "",
        "UPPER = str.maketrans(_UPPER_FROM, _UPPER_TO)",
        "LOWER = str.maketrans(_LOWER_FROM, _LOWER_TO)",
        "PROPER = str.maketrans(_PROPER_FROM, _PROPER_TO)",
        '"""The first letter of a word under ``PROPER``; the others take ``LOWER``."""',
        "",
    ]
    return "\n".join(out)


if __name__ == "__main__":
    MODULE.write_text(source(), encoding="utf-8")
    print(MODULE)
