"""Pytest verification of all 7 executive Excel templates using openpyxl."""

from __future__ import annotations

from pathlib import Path
import warnings

import openpyxl
import pytest

EXCEL_DIR = Path(__file__).resolve().parent.parent / "excel_templates"

TEMPLATE_FILES = [
    "01_RM_Workload_Allocation_Tracker.xlsx",
    "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx",
    "03_External_CAS_Wallet_Share_Tracker.xlsx",
    "04_Cross_Sell_Product_Gap_Matrix.xlsx",
    "05_Client_App_Adoption_Dashboard.xlsx",
    "06_30_60_90_Renewal_Maturity_Calendar.xlsx",
    "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx",
]


@pytest.mark.parametrize("filename", TEMPLATE_FILES)
def test_workbook_opens_cleanly_with_openpyxl(filename: str) -> None:
    path = EXCEL_DIR / filename
    assert path.exists(), f"Missing workbook: {filename}"
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        wb = openpyxl.load_workbook(path, data_only=False)
        assert "README_Instructions" in wb.sheetnames
        assert "Dashboard" in wb.sheetnames

        dash = wb["Dashboard"]
        formula_cells = [
            cell.value
            for row in dash.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        assert len(formula_cells) >= 40, f"Expected rich live formulas on Dashboard in {filename}"
        assert any("TODAY()" in f for f in formula_cells), f"Missing TODAY() in {filename}"
        assert any("RECONCILED" in f for f in formula_cells), f"Missing Reconciliation check in {filename}"
        assert sum(1 for f in formula_cells if "TEXT(" in f and "&" in f) >= 4, (
            f"Expected >=4 dynamic business interpretation formulas in {filename}"
        )
        assert len(dash._charts) >= 3, f"Expected >=3 native charts on Dashboard in {filename}, got {len(dash._charts)}"
        wb.close()

    style_warnings = [w for w in caught if "default style" in str(w.message).lower()]
    assert not style_warnings, f"Unexpected openpyxl style warnings in {filename}: {style_warnings}"
