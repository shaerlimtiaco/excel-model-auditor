# Excel Model Auditor

A Python command-line tool that scans an Excel workbook for the silent errors that break spreadsheet models, and lists each one by sheet and cell.

## What it checks

| Check | What it catches | Example |
|---|---|---|
| `error_value` | Cells whose saved result is an Excel error | `#DIV/0!`, `#N/A`, `#REF!` |
| `broken_reference` | Formulas pointing at a deleted cell, row or sheet | `=D5/#REF!` |
| `external_link` | Formulas that depend on another workbook | `='[1]Rates'!B4` |
| `hardcoded_number` | Numbers typed into formulas instead of referenced from an input cell | `=B6*C6*1.07` |
| `typed_over_formula` | A plain number sitting in the middle of a calculated column | `2400` between formulas |
| `inconsistent_formula` | A formula that does something different from the rest of its column | `=B9*B9` where the column uses `=B*C` |

### Error chains: root causes first

One broken cell can make dozens of others show errors. In the sample budget, a single link to another workbook (D11) breaks the total (D12), and every "share of total" cell divides by that total. The auditor follows each error cell's formula back through the cells it reads and groups errors by the cell that caused them:

```
Error chains: 11 error cell(s) trace back to 3 root cause(s). Fix these first:
  Budget!D11 (#NAME?) -> causes 8 more: Budget!E2, Budget!E3, Budget!E4, Budget!E6, Budget!E8, Budget!E9, Budget!E10, Budget!D12
  Budget!E5 (#REF!)
  Budget!E7 (#DIV/0!)
```

So the to-do list is 3 cells, not 11. The CSV report adds a `root_cause` column for every error cell.

Inconsistent formulas are found by rewriting each formula relative to its own cell (so `=B2*C2` in row 2 and `=B3*C3` in row 3 both read "two columns left times one column left"), then flagging cells that break the column's dominant pattern. Formulas at the edges of a block, such as a total row, are left alone.

## How it's tested

`make_sample.py` builds a project budget workbook with six mistakes planted on purpose. The main test passes only if the auditor finds **every planted mistake and nothing else**, including leaving the total row alone. `examples/sample_budget_saved.xlsx` is the same workbook after recalculation in LibreOffice, so it carries saved results; tests check that its 11 error cells trace back to exactly 3 root causes. Other tests cover the relative-formula logic, references across sheets and ranges, circular references, row-number sorting, a clean workbook with no findings, and the command-line tool's exit codes and CSV output.

## Run it

```
pip install -e ".[dev]"
python make_sample.py
model-audit sample_budget.xlsx --csv findings.csv
model-audit examples/sample_budget_saved.xlsx
pytest
```

The tool exits with code 0 when the workbook is clean, 1 when it finds problems and 2 for a missing or unsupported file, so it can run in automated checks.

## Limitations

- **Saved results only.** openpyxl reads formulas and the results Excel last saved; it doesn't recalculate. If a file was never opened and saved in Excel, error values can't be checked, and the tool says so.
- **Pattern checks are column-based.** Models laid out across rows (one formula per column) aren't checked for row-wise consistency yet.
- **Chains stop at other workbooks.** A reference to another file can't be followed, so the cell holding it is treated as the root cause.
- **Error text depends on the program.** Excel, Google Sheets and LibreOffice don't always show the same error for the same problem (the sample's broken link shows `#REF!` in Google Sheets and `#NAME?` in LibreOffice), but the chain is the same.
- **0 and 1 are allowed in formulas** as normal constants; everything else typed into a formula is flagged.
