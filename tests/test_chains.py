"""Tests for error-chain tracing and row-number sorting."""

import csv
from pathlib import Path

from model_auditor import chains, checks
from model_auditor.cli import main, trace

SAVED = Path(__file__).resolve().parents[1] / "examples" / "sample_budget_saved.xlsx"


def test_cells_sort_by_row_number():
    cells = ["E10", "E2", "D11", "A1"]
    assert sorted(cells, key=checks.cell_sort_key) == ["A1", "E2", "E10", "D11"]


def test_precedents_reads_ranges_sheets_and_absolute_refs():
    got = chains.precedents("=SUM(B2:B3)+Inputs!$B$2+'Rate table'!C4", "Budget")
    assert got == {
        ("Budget", "B2"),
        ("Budget", "B3"),
        ("Inputs", "B2"),
        ("Rate table", "C4"),
    }


def test_precedents_skips_other_workbooks():
    assert chains.precedents("='[1]Rates'!B4", "Budget") == set()


def test_errors_are_grouped_under_their_root_cause():
    formulas = {
        ("S", "A1"): "='[1]Rates'!B4",  # broken link: the root
        ("S", "A2"): "=A1*2",  # depends on A1
        ("S", "A3"): "=A2+1",  # depends on A2, so on A1
        ("S", "B1"): "=1/0",  # a separate problem
    }
    errors = {
        ("S", "A1"): "#REF!",
        ("S", "A2"): "#REF!",
        ("S", "A3"): "#REF!",
        ("S", "B1"): "#DIV/0!",
    }
    assert chains.trace_error_roots(formulas, errors) == {
        ("S", "A1"): {("S", "A2"), ("S", "A3")},
        ("S", "B1"): set(),
    }


def test_circular_references_do_not_loop_forever():
    formulas = {("S", "A1"): "=A2", ("S", "A2"): "=A1"}
    errors = {("S", "A1"): "#REF!", ("S", "A2"): "#REF!"}
    result = chains.trace_error_roots(formulas, errors)
    assert set().union(*result.values(), result) == set(errors)


def test_saved_sample_traces_to_three_root_causes():
    error_roots, errors = trace(SAVED)
    assert len(errors) == 11
    budget = {root[1]: {c[1] for c in caused} for root, caused in error_roots.items()}
    assert budget == {
        "D11": {"D12", "E2", "E3", "E4", "E6", "E8", "E9", "E10"},
        "E5": set(),
        "E7": set(),
    }


def test_csv_lists_root_cause_for_each_error(tmp_path):
    out_csv = tmp_path / "findings.csv"
    main([str(SAVED), "--csv", str(out_csv)])
    with open(out_csv, encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    e2 = next(r for r in rows if r["check"] == "error_value" and r["cell"] == "E2")
    assert e2["root_cause"] == "Budget!D11"
    assert all(r["root_cause"] == "" for r in rows if r["check"] != "error_value")
