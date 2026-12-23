from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .core import (
    BatchError, build_plan, counts, execute_batch, inspect_workbooks,
    show_plan, validate_paths,
)
from .pdf import ConversionError, find_soffice
from .settings import DEFAULT_CONFIG, load_config, parse_config


def parse_overrides(items: list[str]) -> dict[str, str]:
    values = {}
    for item in items:
        name, separator, value = item.partition("=")
        if not separator or not name:
            raise BatchError("--var expects NAME=VALUE (quote the argument if the value contains spaces).")
        if name in values:
            raise BatchError(f"Variable {name!r} was supplied more than once.")
        values[name] = value
    return values


def write_initial_config(path: Path):
    config = dict(DEFAULT_CONFIG)
    # The standalone installed CLI does not assume the repository schema exists.
    if not (path.parent / "schema" / "config.schema.json").is_file():
        config.pop("$schema", None)
    with path.open("x", encoding="utf-8") as handle:
        json.dump(config, handle, indent=2, ensure_ascii=False)
        handle.write("\n")


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="excel-batch-pdf",
        description="Safely update Excel workbooks and/or export individual worksheets to PDF.",
    )
    parser.add_argument("--input", type=Path, default=Path("input"), help="Source folder (default: input)")
    parser.add_argument("--output", type=Path, default=Path("output"), help="New/empty output folder (default: output)")
    parser.add_argument("--config", type=Path, default=Path("config.json"), help="JSON settings (default: config.json)")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="Preview edits and output names without writing")
    mode.add_argument("--inspect", action="store_true", help="List discovered workbooks and worksheet selection without planning edits")
    mode.add_argument("--validate-config", action="store_true", help="Validate configuration only")
    mode.add_argument("--init-config", action="store_true", help="Create a starter config for PDF-only conversion; never overwrite")
    parser.add_argument("--json", action="store_true", help="Output inspection results as JSON (requires --inspect)")
    parser.add_argument("--redact-values", action="store_true", help="Hide before/after cell text in dry-run output (filenames/labels remain visible)")
    parser.add_argument("--var", action="append", default=[], metavar="NAME=VALUE", help="Set or override a configured text variable; repeatable")
    parser.add_argument("--soffice", help="Optional path to the LibreOffice executable")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    try:
        if args.json and not args.inspect:
            raise BatchError("--json requires --inspect.")
        if args.init_config:
            if args.var:
                raise BatchError("--init-config does not accept --var; edit the new config instead.")
            write_initial_config(args.config)
            print(f"Created starter config: {args.config}")
            return 0
        overrides = parse_overrides(args.var)
        if args.inspect and args.config == Path("config.json") and not args.config.exists():
            config = parse_config(DEFAULT_CONFIG, overrides)
        else:
            config = load_config(args.config, overrides)
        if args.validate_config:
            print(f"Configuration valid: {args.config}")
            return 0
        if args.inspect:
            inventory = inspect_workbooks(args.input, config)
            if args.json:
                print(json.dumps(inventory, ensure_ascii=False, indent=2))
            else:
                for note in inventory["notices"]:
                    print(f"NOTE: {note}")
                for book in inventory["workbooks"]:
                    print(book["path"])
                    for sheet in book["worksheets"]:
                        status = "selected" if sheet["selected"] else "skipped"
                        print(f"  [{status}] {sheet['name']} ({sheet['state']})")
                        if sheet["reason"]:
                            print(f"    {sheet['reason']}")
            return 0
        source, output = validate_paths(args.input, args.output)
        plan = build_plan(source, config, output)
        show_plan(plan, config, source, output, args.dry_run, args.redact_values)
    except (BatchError, OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if args.dry_run:
        return 0
    if not plan.books:
        print("No eligible worksheets or applicable Excel-only updates; nothing was written.")
        return 0
    try:
        soffice = find_soffice(args.soffice) if config.export_pdfs else None
        execute_batch(plan, config, output, soffice)
    except (BatchError, ConversionError, OSError, ValueError) as exc:
        print(f"ERROR: {exc}\nBatch stopped. Check the output folder before retrying.", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}\nBatch stopped. Check the output folder before retrying.", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nInterrupted. Check the output folder before retrying.", file=sys.stderr)
        return 130

    books, pdfs, edits = counts(plan)
    print(f"SUCCESS: {books} workbook(s), {pdfs} PDF(s), {edits} cell update(s).")
    print(f"Results and manifest: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
