"""Checks that find common, silent errors in Excel models.

Each check takes an openpyxl workbook (or two: one with formulas, one with
saved results) and returns a list of Finding objects.
"""

import re
from collections import Counter
from dataclasses import dataclass

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string

ERROR_VALUES = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"}

# Numbers that are normal inside formulas (e.g. =SUM(A1:A9)/1, =IF(A1>0, ...)).
ALLOWED_CONSTANTS = {"0", "1"}

CELL_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
EXTERNAL_REF = re.compile(r"\[\d+\]|\[[^\]]+\.xl\w*\]", re.IGNORECASE)


@dataclass(frozen=True)
class Finding:
    check: str
    sheet: str
    cell: str
    detail: str


def cell_sort_key(coordinate):
    """Sort cells by row, then column, so E2 comes before E10."""
    col_letters, row = coordinate_from_string(coordinate)
    return row, column_index_from_string(col_letters)


def is_formula(value):
    return isinstance(value, str) and value.startswith("=")


def find_error_values(wb_values):
    """Cells whose saved result is an Excel error such as #DIV/0!."""
    findings = []
    for ws in wb_values.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERROR_VALUES:
                    findings.append(
                        Finding("error_value", ws.title, c.coordinate, f"cell shows {c.value}")
                    )
    return findings


def find_broken_references(wb_formulas):
    """Formulas that point at #REF!, usually because a referenced row or sheet was deleted."""
    findings = []
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if is_formula(c.value) and "#REF!" in c.value:
                    findings.append(
                        Finding(
                            "broken_reference",
                            ws.title,
                            c.coordinate,
                            f"formula refers to a deleted cell: {c.value}",
                        )
                    )
    return findings


def find_external_links(wb_formulas):
    """Formulas that pull values from another workbook."""
    findings = []
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if is_formula(c.value) and EXTERNAL_REF.search(c.value):
                    findings.append(
                        Finding(
                            "external_link",
                            ws.title,
                            c.coordinate,
                            f"formula depends on another file: {c.value}",
                        )
                    )
    return findings


def find_hardcoded_numbers(wb_formulas, allowed=ALLOWED_CONSTANTS):
    """Formulas with numbers typed into them (e.g. =B5*1.07) instead of cell references."""
    findings = []
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not is_formula(c.value):
                    continue
                numbers = [
                    t.value
                    for t in Tokenizer(c.value).items
                    if t.type == Token.OPERAND
                    and t.subtype == Token.NUMBER
                    and t.value not in allowed
                ]
                if numbers:
                    findings.append(
                        Finding(
                            "hardcoded_number",
                            ws.title,
                            c.coordinate,
                            f"number(s) {', '.join(numbers)} typed into {c.value}",
                        )
                    )
    return findings


def relative_form(formula, row, col):
    """Rewrite cell references relative to the formula's own cell.

    =B2*C2 in D2 and =B3*C3 in D3 both become =R[0]C[-2]*R[0]C[-1], so formulas
    that do the same thing on different rows compare as equal.
    """
    parts = []
    for t in Tokenizer(formula).items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:

            def swap(m):
                col_abs, col_letters, row_abs, row_num = m.groups()
                c_idx = column_index_from_string(col_letters)
                r_part = f"R{row_num}" if row_abs else f"R[{int(row_num) - row}]"
                c_part = f"C{c_idx}" if col_abs else f"C[{c_idx - col}]"
                return r_part + c_part

            parts.append(CELL_REF.sub(swap, t.value))
        else:
            parts.append(t.value)
    return "=" + "".join(parts)


def find_inconsistent_formulas(wb_formulas, min_run=3):
    """Cells whose formula differs from the rest of its column.

    Looks at each column's formulas; when one relative pattern covers most of
    them (at least min_run cells), a formula with a different pattern is flagged
    if it sits between rows that follow the pattern. Formulas at the edges of the
    block, such as a total row underneath, are left alone. Formulas containing
    #REF! are skipped because find_broken_references already reports them.
    """
    findings = []
    for ws in wb_formulas.worksheets:
        for col_cells in ws.iter_cols():
            forms = [
                (c, relative_form(c.value, c.row, c.column))
                for c in col_cells
                if is_formula(c.value)
            ]
            if len(forms) < min_run:
                continue
            pattern, count = Counter(f for _, f in forms).most_common(1)[0]
            if count < min_run or count <= len(forms) / 2:
                continue
            pattern_rows = [c.row for c, f in forms if f == pattern]
            first, last = min(pattern_rows), max(pattern_rows)
            for c, f in forms:
                if f != pattern and first < c.row < last and "#REF!" not in c.value:
                    findings.append(
                        Finding(
                            "inconsistent_formula",
                            ws.title,
                            c.coordinate,
                            f"{c.value} breaks the column pattern",
                        )
                    )
    return findings


def find_typed_over_formulas(wb_formulas):
    """Plain numbers sitting between formulas in a calculated column."""
    findings = []
    for ws in wb_formulas.worksheets:
        for col_cells in ws.iter_cols():
            for i in range(1, len(col_cells) - 1):
                above, cell, below = col_cells[i - 1], col_cells[i], col_cells[i + 1]
                if (
                    isinstance(cell.value, (int, float))
                    and not isinstance(cell.value, bool)
                    and is_formula(above.value)
                    and is_formula(below.value)
                ):
                    findings.append(
                        Finding(
                            "typed_over_formula",
                            ws.title,
                            cell.coordinate,
                            f"number {cell.value} where neighbors are formulas",
                        )
                    )
    return findings


def count_unsaved_results(wb_formulas, wb_values):
    """Formulas with no saved result (the file was never recalculated in Excel)."""
    missing = 0
    for ws_f, ws_v in zip(wb_formulas.worksheets, wb_values.worksheets, strict=True):
        for row in ws_f.iter_rows():
            for c in row:
                if is_formula(c.value) and ws_v[c.coordinate].value is None:
                    missing += 1
    return missing
