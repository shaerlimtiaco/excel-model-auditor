"""Command-line tool: audit an Excel workbook and print or save a findings report."""

import argparse
import csv
import sys
from pathlib import Path

from openpyxl import load_workbook

from model_auditor import checks


def audit(path):
    """Run every check on one workbook. Returns (findings, unsaved_result_count)."""
    wb_formulas = load_workbook(path, data_only=False)
    wb_values = load_workbook(path, data_only=True)
    findings = (
        checks.find_error_values(wb_values)
        + checks.find_broken_references(wb_formulas)
        + checks.find_external_links(wb_formulas)
        + checks.find_hardcoded_numbers(wb_formulas)
        + checks.find_inconsistent_formulas(wb_formulas)
        + checks.find_typed_over_formulas(wb_formulas)
    )
    return findings, checks.count_unsaved_results(wb_formulas, wb_values)


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="model-audit",
        description="Find error cells, broken references, external links, hard-coded "
        "numbers and inconsistent formulas in an Excel workbook.",
    )
    parser.add_argument("workbook", help="path to an .xlsx or .xlsm file")
    parser.add_argument("--csv", help="also save the findings to this CSV file")
    args = parser.parse_args(argv)

    path = Path(args.workbook)
    if not path.exists():
        print(f"Error: {path} not found.", file=sys.stderr)
        return 2
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        print("Error: only .xlsx and .xlsm files are supported.", file=sys.stderr)
        return 2

    findings, unsaved = audit(path)

    print(f"Audit of {path.name}: {len(findings)} finding(s)\n")
    for f in sorted(findings, key=lambda f: (f.sheet, f.check, f.cell)):
        print(f"  [{f.check}] {f.sheet}!{f.cell}: {f.detail}")
    if unsaved:
        print(
            f"\nNote: {unsaved} formula(s) have no saved result, so error values in them "
            "can't be checked. Open and save the file in Excel, then audit again."
        )

    if args.csv:
        with open(args.csv, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["check", "sheet", "cell", "detail"])
            for f in findings:
                w.writerow([f.check, f.sheet, f.cell, f.detail])
        print(f"\nSaved {args.csv}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
