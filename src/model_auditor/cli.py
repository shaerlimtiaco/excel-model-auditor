"""Command-line tool: audit an Excel workbook and print or save a findings report."""

import argparse
import csv
import sys
from pathlib import Path

from openpyxl import load_workbook

from model_auditor import chains, checks


def _load(path):
    return load_workbook(path, data_only=False), load_workbook(path, data_only=True)


def audit(path):
    """Run every check on one workbook. Returns (findings, unsaved_result_count)."""
    wb_formulas, wb_values = _load(path)
    findings = (
        checks.find_error_values(wb_values)
        + checks.find_broken_references(wb_formulas)
        + checks.find_external_links(wb_formulas)
        + checks.find_hardcoded_numbers(wb_formulas)
        + checks.find_inconsistent_formulas(wb_formulas)
        + checks.find_typed_over_formulas(wb_formulas)
    )
    return findings, checks.count_unsaved_results(wb_formulas, wb_values)


def trace(path):
    """Group a workbook's error cells by root cause. Returns (chains, errors)."""
    return chains.error_chains(*_load(path))


def _sort_key(cell):
    sheet, coordinate = cell
    return sheet, checks.cell_sort_key(coordinate)


def _name(cell):
    return f"{cell[0]}!{cell[1]}"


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
    error_roots, errors = trace(path)
    root_of = {}
    for root, caused in error_roots.items():
        for cell in caused | {root}:
            root_of.setdefault(cell, []).append(root)

    print(f"Audit of {path.name}: {len(findings)} finding(s)\n")
    for f in sorted(findings, key=lambda f: (f.sheet, f.check, checks.cell_sort_key(f.cell))):
        print(f"  [{f.check}] {f.sheet}!{f.cell}: {f.detail}")

    if errors:
        print(
            f"\nError chains: {len(errors)} error cell(s) trace back to "
            f"{len(error_roots)} root cause(s). Fix these first:"
        )
        ranked = sorted(error_roots.items(), key=lambda kv: (-len(kv[1]), _sort_key(kv[0])))
        for root, caused in ranked:
            line = f"  {_name(root)} ({errors[root]})"
            if caused:
                shown = ", ".join(_name(c) for c in sorted(caused, key=_sort_key))
                line += f" -> causes {len(caused)} more: {shown}"
            print(line)

    if unsaved:
        print(
            f"\nNote: {unsaved} formula(s) have no saved result, so error values in them "
            "can't be checked. Open and save the file in Excel, then audit again."
        )

    if args.csv:
        with open(args.csv, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["check", "sheet", "cell", "detail", "root_cause"])
            for f in findings:
                roots = root_of.get((f.sheet, f.cell), []) if f.check == "error_value" else []
                w.writerow(
                    [f.check, f.sheet, f.cell, f.detail, "; ".join(_name(r) for r in sorted(roots))]
                )
        print(f"\nSaved {args.csv}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
