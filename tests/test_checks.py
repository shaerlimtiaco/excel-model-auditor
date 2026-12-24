"""Tests: the auditor must find every planted mistake in the sample budget, and nothing else."""

import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from make_sample import PLANTED, build  # noqa: E402

from model_auditor import checks  # noqa: E402
from model_auditor.cli import audit, main  # noqa: E402

# D6's typed-in tax rate also makes it differ from the rest of column D,
# so it is correctly reported by two checks.
EXPECTED = PLANTED | {("inconsistent_formula", "Budget", "D6")}


@pytest.fixture
def sample(tmp_path):
    return build(tmp_path / "sample_budget.xlsx")


def test_finds_every_planted_mistake_and_nothing_else(sample):
    findings, _ = audit(sample)
    found = {(f.check, f.sheet, f.cell) for f in findings}
    assert found == EXPECTED


def test_total_row_is_not_flagged(sample):
    findings, _ = audit(sample)
    assert not any(f.cell == "D12" for f in findings)


def test_relative_form_matches_same_formula_on_different_rows():
    assert checks.relative_form("=B2*C2", 2, 4) == checks.relative_form("=B3*C3", 3, 4)
    assert checks.relative_form("=B2*C2", 2, 4) != checks.relative_form("=B3*B3", 3, 4)


def test_absolute_references_stay_fixed():
    assert checks.relative_form("=D2/$D$12", 2, 5) == "=R[0]C[-1]/R12C4"


def test_allowed_constants_are_not_flagged():
    wb = Workbook()
    wb.active["A1"] = "=IF(B1>0, B1*1, 0)"
    assert checks.find_hardcoded_numbers(wb) == []


def test_clean_workbook_has_no_findings(tmp_path):
    wb = Workbook()
    ws = wb.active
    for r in range(1, 6):
        ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"] = r, 2 * r, f"=A{r}*B{r}"
    path = tmp_path / "clean.xlsx"
    wb.save(path)
    findings, _ = audit(path)
    assert findings == []


def test_cli_exit_codes_and_csv(sample, tmp_path, capsys):
    out_csv = tmp_path / "findings.csv"
    assert main([str(sample), "--csv", str(out_csv)]) == 1
    lines = out_csv.read_text(encoding="utf-8").splitlines()
    assert lines[0] == "check,sheet,cell,detail,root_cause"
    assert len(lines) == len(EXPECTED) + 1
    assert main([str(tmp_path / "missing.xlsx")]) == 2
    assert "not found" in capsys.readouterr().err
