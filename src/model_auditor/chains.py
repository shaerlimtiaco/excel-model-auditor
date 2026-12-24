"""Trace error cells back to the cells that actually caused them.

One broken cell can make dozens of others show errors: a #REF! in an input
flows into a total, and from the total into every percentage that divides by it.
Reporting all of them as separate problems buries the one cell to fix. This
module follows each error cell's formula back through the cells it uses and
groups the errors by root cause.
"""

import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token
from openpyxl.utils.cell import get_column_letter, range_boundaries

from model_auditor.checks import ERROR_VALUES, is_formula

MAX_RANGE_CELLS = 100_000  # don't expand whole-column references like A:A

SHEET_SPLIT = re.compile(r"^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$")


def precedents(formula, own_sheet):
    """Cells a formula reads from, as (sheet, coordinate) pairs.

    References to other workbooks are skipped, since their cells can't be followed.
    """
    cells = set()
    for t in Tokenizer(formula).items:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE:
            continue
        ref = t.value
        if ref.startswith("[") or ref.startswith("'["):
            continue  # another workbook
        sheet = own_sheet
        m = SHEET_SPLIT.match(ref)
        if m:
            sheet = (m.group(1) or m.group(2)).replace("''", "'")
            ref = m.group(3)
        ref = ref.replace("$", "")
        try:
            min_col, min_row, max_col, max_row = range_boundaries(ref)
        except ValueError:
            continue  # a defined name or something else that isn't a cell range
        if None in (min_col, min_row, max_col, max_row):
            continue
        if (max_col - min_col + 1) * (max_row - min_row + 1) > MAX_RANGE_CELLS:
            continue
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                cells.add((sheet, f"{get_column_letter(c)}{r}"))
    return cells


def trace_error_roots(formulas, errors):
    """Group error cells by the cell(s) that caused them.

    formulas: {(sheet, coordinate): formula text} for every formula cell
    errors:   {(sheet, coordinate): error text} for every cell showing an error

    Returns {root: set of error cells it causes, not counting the root itself}.
    A root is an error cell whose formula doesn't read from any other error cell
    (or that isn't a formula at all, such as a pasted error value).
    """
    memo = {}

    def roots_of(cell, visiting):
        if cell in memo:
            return memo[cell]
        if cell in visiting:  # circular reference: treat as its own root
            return {cell}
        formula = formulas.get(cell)
        parents = [p for p in precedents(formula, cell[0]) if p in errors] if formula else []
        if not parents:
            result = {cell}
        else:
            result = set()
            for p in parents:
                result |= roots_of(p, visiting | {cell})
        memo[cell] = result
        return result

    chains = {}
    for cell in errors:
        for root in roots_of(cell, frozenset()):
            chains.setdefault(root, set())
            if cell != root:
                chains[root].add(cell)
    return chains


def error_chains(wb_formulas, wb_values):
    """Read formulas and saved errors from a workbook and trace their roots."""
    formulas, errors = {}, {}
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if is_formula(c.value):
                    formulas[(ws.title, c.coordinate)] = c.value
    for ws in wb_values.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERROR_VALUES:
                    errors[(ws.title, c.coordinate)] = c.value
    return trace_error_roots(formulas, errors), errors
