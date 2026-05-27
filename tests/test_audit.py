from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from excel_model_audit import audit_workbook, render_markdown


ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "examples" / "sample-model.xlsx"


def ensure_sample() -> None:
    subprocess.run([sys.executable, str(ROOT / "examples" / "make_sample_workbook.py")], check=True)


def test_audit_counts_risks() -> None:
    ensure_sample()
    audit = audit_workbook(SAMPLE)

    assert audit["totals"]["sheets"] == 2
    assert audit["totals"]["formulas"] == 8
    assert audit["totals"]["volatile_formula_count"] == 1
    assert audit["totals"]["external_reference_count"] == 1
    assert audit["totals"]["error_cells"] == 1
    assert audit["risk_level"] == "high"


def test_markdown_contains_actionable_sections() -> None:
    ensure_sample()
    report = render_markdown(audit_workbook(SAMPLE))

    assert "# Excel Model Audit" in report
    assert "Workbook Summary" in report
    assert "External references to check" in report
    assert "Cleanup Plan" in report
