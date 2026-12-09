"""Command-line interface: ``xls2xlsx INPUT.xls [OUTPUT.xlsx]``."""

import sys
from argparse import ArgumentParser
from pathlib import Path

import xlrd

from .converter import convert


def main(argv: list[str] | None = None) -> int:
    parser = ArgumentParser(
        prog="xls2xlsx",
        description="Convert a .xls workbook (values and formatting) to .xlsx.",
    )
    parser.add_argument("input", type=Path, help="source .xls file")
    parser.add_argument(
        "output", type=Path, nargs="?",
        help="destination .xlsx file (default: INPUT with the .xlsx suffix)",
    )
    parser.add_argument(
        "-f", "--force", action="store_true", help="overwrite an existing output file",
    )
    args = parser.parse_args(argv)

    output = args.output or args.input.with_suffix(".xlsx")
    if output.exists() and not args.force:
        parser.error(f"{output} already exists (use --force to overwrite)")
    try:
        convert(args.input, output)
    except (OSError, xlrd.XLRDError) as error:
        print(f"xls2xlsx: {args.input}: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
