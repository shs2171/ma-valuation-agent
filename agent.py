#!/usr/bin/env python3
"""PE/M&A DCF Valuation Agent — entry point.

Usage
-----
    python agent.py --template
        Generate input_template.xlsx (blank, ready for analyst data entry).

    python agent.py --sample
        Fill the template with realistic mid-market sample data and run the
        full valuation model end-to-end so you can inspect a working example.

    python agent.py --sample --output demo.xlsx
        Same as above, but write the output model to ``demo.xlsx``.

    python agent.py --input financials.xlsx
        Read a filled-in template, validate it, and produce
        ``valuation_model.xlsx``.

    python agent.py --input financials.xlsx --output deal_q3.xlsx
        Custom output path.
"""
import argparse
import sys
from pathlib import Path

from reader import InputError, read_and_validate


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="agent.py",
        description="PE/M&A DCF Valuation Agent",
    )
    parser.add_argument(
        "--input", help="Path to a filled-in input template (.xlsx)"
    )
    parser.add_argument(
        "--output", default="valuation_model.xlsx",
        help="Path for the output model (default: valuation_model.xlsx)",
    )
    parser.add_argument(
        "--template", action="store_true",
        help="Write a blank input template (input_template.xlsx) and exit",
    )
    parser.add_argument(
        "--sample", action="store_true",
        help="Run end-to-end with built-in sample data",
    )
    args = parser.parse_args(argv)

    if args.template:
        from template import write_template
        out = Path("input_template.xlsx")
        write_template(out)
        print(f"Wrote blank template -> {out.resolve()}")
        return 0

    if args.sample:
        from model import build_model
        from template import write_sample
        sample_input = Path("sample_input.xlsx")
        write_sample(sample_input)
        print(f"Wrote sample input -> {sample_input.resolve()}")
        try:
            data = read_and_validate(sample_input)
        except InputError as e:
            print(f"ERROR reading sample input: {e}", file=sys.stderr)
            return 2
        out = Path(args.output)
        build_model(data, out)
        print(f"Wrote sample valuation model -> {out.resolve()}")
        return 0

    if not args.input:
        parser.error("--input is required (or use --template / --sample)")

    from model import build_model
    try:
        data = read_and_validate(Path(args.input))
    except InputError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    out = Path(args.output)
    build_model(data, out)
    print(f"Wrote valuation model -> {out.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
