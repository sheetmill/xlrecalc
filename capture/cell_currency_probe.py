"""CELL's formatting kinds of currency formats, quoted and not: capture ``cell_currency``.

    uv run python -m capture.cell_currency_probe run             # Excel for Mac
    uv run python -m capture.cell_currency_probe job JOB OUT     # Windows: the job
    uv run python -m capture.cell_currency_probe read JOB RESULT # Windows: the capture

Made as ``capture/cell_format_probe.py`` makes ``cell_format`` (its ``build``, ``rows``, ``job``
and ``read``), over :data:`ROWS`: the number 1234.5 under each of :data:`SHAPES` with a currency
symbol (``$``, ``€``, ``£``, ``¥``) written as itself, in quotes and after a backslash, under a
locale tag (``[$$-409]``, ``[$€-407]``, ``[$£-809]``), and under quoted text that is no currency
symbol, each read by ``CELL("format")``, ``CELL("color")``, ``CELL("parentheses")``,
``CELL("prefix")`` and ``CELL("protect")``. No column widths are read. Writes
``tests/captures/cell_currency.tsv`` (Mac) and ``tests/captures/windows/cell_currency.tsv``.
"""

from __future__ import annotations

from pathlib import Path

from capture import _cli
from capture import cell_format_probe as base

NAME = "cell_currency"
GENERATOR = "capture/cell_currency_probe.py"
SHAPES = (
    "{s}#,##0",
    "{s}#,##0.00",
    "{s}0",
    "{s}#,##0_);({s}#,##0)",
    "{s}#,##0.00_);({s}#,##0.00)",
    "{s}#,##0.00_);[Red]({s}#,##0.00)",
    "{s}#,##0.00;-{s}#,##0.00",
    "#,##0.00{s}",
    "#,##0.00 {s}",
    "#,##0.00_);(#,##0.00){s}",
)
"""Where the symbol stands: before the digits, in both sections, after them."""
SYMBOLS = ("$", "€", "£", "¥")
SPELLINGS = ("{c}", '"{c}"', "\\{c}")
"""A symbol as itself, quoted, after a backslash."""
TAGS = ("[$$-409]", "[$€-407]", "[$£-809]")
TEXTS = ('"x"', '"kr "', '"USD "', '"$x"', '"x$"')
"""Quoted texts: one without a currency symbol, currency names, a symbol beside a letter."""
FORMATS = (
    *(shape.format(s=sp.format(c=c)) for c in SYMBOLS for sp in SPELLINGS for shape in SHAPES),
    *(shape.format(s=t) for t in TAGS for shape in SHAPES),
    *(shape.format(s=t) for t in TEXTS for shape in SHAPES[:5]),
)
ROWS: tuple[base.Row, ...] = tuple((1234.5, f, None, True) for f in FORMATS)
WIDTHS: tuple[float | None, ...] = ()


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.cell_currency_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    jobs = _cli.action(actions, "job", "Windows: write the job")
    jobs.add_argument("job_id", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "Windows: the capture from the job's result")
    reading.add_argument("job_dir", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        base._run(NAME, ROWS, WIDTHS, GENERATOR)
    elif args.action == "job":
        print(base.job(args.job_id, args.out, NAME, ROWS, WIDTHS))
    else:
        print(base.read(args.job_dir, args.result, NAME, ROWS, WIDTHS, GENERATOR))


if __name__ == "__main__":
    main()
