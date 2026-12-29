"""Command line interface."""

from __future__ import annotations

import argparse
from pathlib import Path

from .core import read_csv, read_json, read_jsonld_html, write_workbook


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Turn a merchant-owned menu into a GoOrder review workbook")
    parser.add_argument("input", type=Path, help="CSV, JSON array, or saved HTML with MenuItem JSON-LD")
    parser.add_argument("--store", required=True, help="Verified exact GoOrder store title")
    parser.add_argument("--output", type=Path, required=True, help="Destination .xlsx")
    args = parser.parse_args(argv)
    try:
        suffix = args.input.suffix.lower()
        if suffix == ".csv":
            items, issues = read_csv(args.input), []
        elif suffix == ".json":
            items, issues = read_json(args.input), []
        elif suffix in (".html", ".htm"):
            items, issues = read_jsonld_html(args.input)
        else:
            parser.error("input must be .csv, .json, .html or .htm")
        write_workbook(items, args.store, args.output, issues)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(f"Wrote {len(items)} products to {args.output}; {len(issues)} review issue(s)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
