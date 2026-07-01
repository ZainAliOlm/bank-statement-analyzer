"""Command-line version: python cli.py <input.xlsx|pdf> [output.xlsx] [--no-translate]"""

import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from bank_analyzer.core import analyze


def main():
    parser = argparse.ArgumentParser(description="Analyze a bank statement (Excel/PDF).")
    parser.add_argument("input", help="Path to the bank statement (.xlsx, .xls or .pdf)")
    parser.add_argument("output", nargs="?", help="Output .xlsx path (optional)")
    parser.add_argument("--no-translate", action="store_true", help="Disable Arabic->English translation")
    args = parser.parse_args()

    out = args.output or (os.path.splitext(args.input)[0] + "_analyzed.xlsx")

    def progress(done, total, name):
        print(f"\r  {done}/{total}", end="", flush=True)

    summary = analyze(args.input, out, translate_enabled=not args.no_translate, progress=progress)
    print()
    print(f"Saved: {summary['output_path']}")
    print(
        f"{summary['rows']} rows · {summary['named']} names · "
        f"{summary['bank_charges']} bank charges · {summary['reversals']} reversals"
    )


if __name__ == "__main__":
    main()
