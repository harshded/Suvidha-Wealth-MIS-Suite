"""Dependency-free verification suite for CSV datasets, OOXML .xlsx templates, and code hygiene.

Runs with standard library Python (`python -m unittest discover -s tests -p "test_xlsx_and_data.py" -v`).
"""

from __future__ import annotations

import csv
from pathlib import Path
import py_compile
import re
import unittest
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
EXCEL_DIR = ROOT / "excel_templates"

EXPECTED_CSVS = [
    "01_rm_aum_clients.csv",
    "01_rm_crm_tasks.csv",
    "02_sip_active_book.csv",
    "02_sip_rta_bounces.csv",
    "03_internal_mf_holdings.csv",
    "03_external_cas_holdings.csv",
    "04_mf_sip_families.csv",
    "04_insurance_register.csv",
    "04_corporate_fd_register.csv",
    "05_app_usage_log.csv",
    "05_inbound_service_requests.csv",
    "06_renewal_maturity_calendar.csv",
    "07_lead_funnel_kyc.csv",
]

EXPECTED_EXCELS = {
    "01_RM_Workload_Allocation_Tracker.xlsx": ["README_Instructions", "Input_Clients", "Input_CRM_Tasks", "Dashboard"],
    "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx": ["README_Instructions", "Input_SIP_Book", "Input_RTA_Bounces", "Dashboard"],
    "03_External_CAS_Wallet_Share_Tracker.xlsx": ["README_Instructions", "Input_External_CAS", "Input_Internal_MF", "Dashboard"],
    "04_Cross_Sell_Product_Gap_Matrix.xlsx": ["README_Instructions", "Input_Insurance_Register", "Input_Corporate_FD_Register", "Input_MF_Families", "Dashboard"],
    "05_Client_App_Adoption_Dashboard.xlsx": ["README_Instructions", "Input_Service_Requests", "Input_App_Usage", "Dashboard"],
    "06_30_60_90_Renewal_Maturity_Calendar.xlsx": ["README_Instructions", "Input_Calendar", "Dashboard"],
    "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx": ["README_Instructions", "Input_Leads", "Dashboard"],
}


class TestSyntheticDataAndExcels(unittest.TestCase):
    def test_all_13_csv_files_exist_and_non_empty(self) -> None:
        for fname in EXPECTED_CSVS:
            path = DATA_DIR / fname
            self.assertTrue(path.exists(), f"Missing CSV: {fname}")
            with path.open("r", encoding="utf-8") as f:
                rows = list(csv.DictReader(f))
            self.assertGreater(len(rows), 10, f"CSV too small: {fname}")

    def test_masked_pan_format_has_no_real_pans(self) -> None:
        for fname in ("03_internal_mf_holdings.csv", "04_mf_sip_families.csv"):
            with (DATA_DIR / fname).open("r", encoding="utf-8") as f:
                for row in csv.DictReader(f):
                    self.assertTrue(
                        row["PAN_Masked"].startswith("DEMO"),
                        f"Non-synthetic PAN detected in {fname}: {row['PAN_Masked']}",
                    )

    def test_all_7_excel_templates_valid_ooxml_with_multi_charts_and_dashboards(self) -> None:
        ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        ns_xdr = {"xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"}
        chart_types_seen = set()

        for fname, expected_sheets in EXPECTED_EXCELS.items():
            path = EXCEL_DIR / fname
            self.assertTrue(path.exists(), f"Missing Excel template: {fname}")
            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("[Content_Types].xml", names)
                self.assertIn("xl/workbook.xml", names)
                self.assertIn("xl/styles.xml", names)
                self.assertIn("xl/drawings/drawing1.xml", names, f"Missing drawing in {fname}")

                # Verify default cellStyle exists in styles.xml (prevents openpyxl default-style warning)
                styles_root = ET.fromstring(zf.read("xl/styles.xml"))
                self.assertIsNotNone(
                    styles_root.find(".//m:cellStyles/m:cellStyle[@name='Normal']", ns_main),
                    f"Missing Normal cellStyle in {fname}",
                )

                # Verify 3 native Excel charts per dashboard and strict CT_ChartSpace schema order
                chart_files = sorted(n for n in names if n.startswith("xl/charts/chart") and n.endswith(".xml"))
                self.assertGreaterEqual(len(chart_files), 3, f"Expected >=3 native charts in {fname}, found {len(chart_files)}")
                for cf in chart_files:
                    c_bytes = zf.read(cf)
                    c_xml = c_bytes.decode("utf-8")
                    c_root = ET.fromstring(c_bytes)
                    child_tags = [el.tag.split("}", 1)[-1] for el in c_root]
                    self.assertIn("chart", child_tags, f"Missing <c:chart> in {fname}:{cf}")
                    if "spPr" in child_tags:
                        self.assertLess(
                            child_tags.index("chart"),
                            child_tags.index("spPr"),
                            f"OOXML schema violation in {fname}:{cf}: <c:spPr> must appear AFTER <c:chart>",
                        )
                    for tag in ("barChart", "pieChart", "doughnutChart", "lineChart"):
                        if f"<c:{tag}" in c_xml:
                            chart_types_seen.add(tag)

                # Verify chart anchors in drawing1.xml do not overlap each other
                dr_root = ET.fromstring(zf.read("xl/drawings/drawing1.xml"))
                boxes = []
                for anchor in dr_root.findall("xdr:twoCellAnchor", ns_xdr):
                    fc = int(anchor.findtext("xdr:from/xdr:col", namespaces=ns_xdr))
                    fr = int(anchor.findtext("xdr:from/xdr:row", namespaces=ns_xdr))
                    tc = int(anchor.findtext("xdr:to/xdr:col", namespaces=ns_xdr))
                    tr = int(anchor.findtext("xdr:to/xdr:row", namespaces=ns_xdr))
                    boxes.append((fc, fr, tc, tr))
                self.assertEqual(len(boxes), len(chart_files), f"Anchor/chart count mismatch in {fname}")
                for i in range(len(boxes)):
                    for j in range(i + 1, len(boxes)):
                        c1a, r1a, c2a, r2a = boxes[i]
                        c1b, r1b, c2b, r2b = boxes[j]
                        overlaps = not (c2a <= c1b or c2b <= c1a or r2a <= r1b or r2b <= r1a)
                        self.assertFalse(overlaps, f"Overlapping chart anchors in {fname}: {boxes[i]} vs {boxes[j]}")

                # Parse every XML file in the archive to ensure well-formed XML
                for member in names:
                    if member.endswith((".xml", ".rels")):
                        ET.fromstring(zf.read(member))

                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                sheet_names = [el.attrib["name"] for el in wb_root.findall(".//m:sheet", ns_main)]
                self.assertEqual(sheet_names, expected_sheets, f"Sheet mismatch in {fname}")

                # Verify AutoFilter on all Input_* sheets
                for s_idx, s_name in enumerate(sheet_names, start=1):
                    if s_name.startswith("Input_"):
                        s_root = ET.fromstring(zf.read(f"xl/worksheets/sheet{s_idx}.xml"))
                        self.assertIsNotNone(
                            s_root.find(".//m:autoFilter", ns_main),
                            f"Missing AutoFilter on {s_name} in {fname}",
                        )

                # Verify Dashboard sheet contains live formulas, TODAY(), Reconciliation, and Dynamic Commentary
                dash_idx = expected_sheets.index("Dashboard") + 1
                dash_root = ET.fromstring(zf.read(f"xl/worksheets/sheet{dash_idx}.xml"))

                # Verify chart anchors do not overlap any occupied Dashboard cell
                occupied = set()
                for c_el in dash_root.findall(".//m:sheetData/m:row/m:c", ns_main):
                    m_ref = re.match(r"([A-Z]+)(\d+)", c_el.attrib["r"])
                    if m_ref:
                        c_idx = 0
                        for ch in m_ref.group(1):
                            c_idx = c_idx * 26 + (ord(ch) - 64)
                        occupied.add((c_idx, int(m_ref.group(2))))
                for fc, fr, tc, tr in boxes:
                    hits = [(c, r) for (c, r) in occupied if (fc + 1 <= c <= tc) and (fr + 1 <= r <= tr)]
                    self.assertEqual(hits, [], f"Chart anchor {(fc, fr, tc, tr)} overlaps cells in {fname}: {hits[:5]}")
                formulas = [el.text or "" for el in dash_root.findall(".//m:f", ns_main)]
                self.assertGreaterEqual(len(formulas), 40, f"Expected rich live formulas on Dashboard of {fname}")
                for f_text in formulas:
                    self.assertNotIn("XLOOKUP", f_text, f"Avoid _xlfn.XLOOKUP compatibility risk in {fname}")
                    self.assertEqual(f_text.count("("), f_text.count(")"), f"Unbalanced parentheses in {fname}: {f_text}")

                self.assertTrue(any("TODAY()" in f for f in formulas), f"Missing =TODAY() refresh date in {fname}")
                self.assertTrue(any("RECONCILED" in f and "ABS(" in f for f in formulas), f"Missing Data Reconciliation check in {fname}")
                dynamic_text_formulas = [f for f in formulas if "TEXT(" in f and "&" in f]
                self.assertGreaterEqual(len(dynamic_text_formulas), 4, f"Expected >=4 dynamic business interpretation formulas in {fname}")
                self.assertIsNotNone(dash_root.find(".//m:drawing", ns_main), f"Missing chart drawing on Dashboard of {fname}")

        # Verify suite showcases multiple distinct chart types
        self.assertTrue(
            {"barChart", "pieChart", "doughnutChart", "lineChart"}.issubset(chart_types_seen),
            f"Expected all 4 chart families across suite, saw {chart_types_seen}",
        )

    def test_abc_analysis_present_in_key_workbooks(self) -> None:
        ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        abc_targets = {
            "01_RM_Workload_Allocation_Tracker.xlsx": ("Input_Clients", "G2", "H2", "I2"),
            "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx": ("Input_SIP_Book", "I2", "J2", "K2"),
            "03_External_CAS_Wallet_Share_Tracker.xlsx": ("Input_Internal_MF", "J2", "K2", "L2"),
        }
        for fname, (sheet_name, rank_cell, cum_cell, cls_cell) in abc_targets.items():
            path = EXCEL_DIR / fname
            with zipfile.ZipFile(path, "r") as zf:
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                sheet_names = [el.attrib["name"] for el in wb_root.findall(".//m:sheet", ns_main)]
                s_idx = sheet_names.index(sheet_name) + 1
                s_root = ET.fromstring(zf.read(f"xl/worksheets/sheet{s_idx}.xml"))
                rank_f = s_root.findtext(f".//m:c[@r='{rank_cell}']/m:f", namespaces=ns_main) or ""
                cum_f = s_root.findtext(f".//m:c[@r='{cum_cell}']/m:f", namespaces=ns_main) or ""
                cls_f = s_root.findtext(f".//m:c[@r='{cls_cell}']/m:f", namespaces=ns_main) or ""
                self.assertIn("RANK(", rank_f, f"Missing RANK formula at {sheet_name}!{rank_cell} in {fname}")
                self.assertIn("SUMIF(", cum_f, f"Missing cumulative SUMIF formula at {sheet_name}!{cum_cell} in {fname}")
                self.assertIn('"A"', cls_f, f"Missing ABC class formula at {sheet_name}!{cls_cell} in {fname}")

    def test_input_helper_formulas_prefilled_to_row_500_and_blank_safe(self) -> None:
        ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        checks = {
            "01_RM_Workload_Allocation_Tracker.xlsx": ("Input_Clients", "F500"),
            "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx": ("Input_RTA_Bounces", "I500"),
            "03_External_CAS_Wallet_Share_Tracker.xlsx": ("Input_Internal_MF", "I500"),
            "04_Cross_Sell_Product_Gap_Matrix.xlsx": ("Input_MF_Families", "J500"),
            "05_Client_App_Adoption_Dashboard.xlsx": ("Input_App_Usage", "I500"),
            "06_30_60_90_Renewal_Maturity_Calendar.xlsx": ("Input_Calendar", "K500"),
            "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx": ("Input_Leads", "K500"),
        }
        for fname, (sheet_name, cell_ref) in checks.items():
            path = EXCEL_DIR / fname
            with zipfile.ZipFile(path, "r") as zf:
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                sheet_names = [el.attrib["name"] for el in wb_root.findall(".//m:sheet", ns_main)]
                s_idx = sheet_names.index(sheet_name) + 1
                s_root = ET.fromstring(zf.read(f"xl/worksheets/sheet{s_idx}.xml"))
                target = s_root.find(f".//m:c[@r='{cell_ref}']/m:f", ns_main)
                self.assertIsNotNone(target, f"Missing pre-filled formula at {sheet_name}!{cell_ref} in {fname}")
                f_text = target.text or ""
                self.assertIn('""', f_text, f"Formula at {sheet_name}!{cell_ref} in {fname} must be blank-safe")
                self.assertEqual(f_text.count("("), f_text.count(")"), f"Unbalanced parentheses in {fname}!{cell_ref}")
                if fname == "01_RM_Workload_Allocation_Tracker.xlsx":
                    self.assertNotIn("Rohan Kulkarni", f_text, "Rebalance_Eligible must not hardcode a specific RM name")
                if fname == "05_Client_App_Adoption_Dashboard.xlsx":
                    cf_rules = [el.attrib.get("text", "") for el in s_root.findall(".//m:cfRule", ns_main)]
                    self.assertNotIn("Active", cf_rules, 'Avoid SEARCH("Active") falsely matching "Inactive"')
                    self.assertIn("Self-Service Active", cf_rules)

    def test_empty_records_build_valid_ooxml_for_all_7_workbooks(self) -> None:
        import sys
        import tempfile

        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        from src.excel_builder import (
            build_01_rm_workload,
            build_02_sip_bounce,
            build_03_cas_wallet_share,
            build_04_cross_sell_matrix,
            build_05_app_adoption,
            build_06_renewal_calendar,
            build_07_lead_funnel_kyc,
        )
        from src.synthetic_data import generate_all_records

        empty_records = {k: [] for k in generate_all_records().keys()}
        builders = [
            build_01_rm_workload,
            build_02_sip_bounce,
            build_03_cas_wallet_share,
            build_04_cross_sell_matrix,
            build_05_app_adoption,
            build_06_renewal_calendar,
            build_07_lead_funnel_kyc,
        ]
        with tempfile.TemporaryDirectory() as td:
            td_path = Path(td)
            for idx, fn in enumerate(builders, start=1):
                out = fn(empty_records, td_path / f"empty_{idx:02d}.xlsx")
                with zipfile.ZipFile(out, "r") as zf:
                    for member in zf.namelist():
                        if member.endswith((".xml", ".rels")):
                            ET.fromstring(zf.read(member))

    def test_all_python_files_compile_cleanly(self) -> None:
        py_files = list(ROOT.rglob("*.py"))
        self.assertGreaterEqual(len(py_files), 6)
        for py_file in py_files:
            py_compile.compile(str(py_file), doraise=True)

    def test_zero_hardcoded_local_windows_paths(self) -> None:
        pattern = re.compile(r"[A-Za-z]:\\Users\\", re.IGNORECASE)
        for ext in ("*.py", "*.md", "*.txt"):
            for path in ROOT.rglob(ext):
                text = path.read_text(encoding="utf-8")
                self.assertIsNone(
                    pattern.search(text),
                    f"Hardcoded local Windows path found in {path.relative_to(ROOT)}",
                )


if __name__ == "__main__":
    unittest.main()
