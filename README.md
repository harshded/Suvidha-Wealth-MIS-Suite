# Wealth Operations MIS Suite — 7 Reusable Excel Templates & Interactive Streamlit App

[![Python](https://img.shields.io/badge/Python-3.10%2B%20%7C%20pandas%20%7C%20openpyxl-3776AB?logo=python&logoColor=white)](src/mis_logic.py)
[![Streamlit](https://img.shields.io/badge/Streamlit-7--Workflow%20MIS%20App-FF4B4B?logo=streamlit&logoColor=white)](https://suvidha-wealth-mis-suite.streamlit.app)
[![Excel](https://img.shields.io/badge/Excel-7%20Live--Formula%20Templates-217346?logo=microsoftexcel&logoColor=white)](excel_templates/)
[![Pytest](https://img.shields.io/badge/Pytest-3%20Test%20Suites-2E7D32?logo=pytest&logoColor=white)](tests/)
---

> **Live Interactive Dashboard:** [Wealth Operations MIS Suite](https://suvidha-wealth-mis-suite.streamlit.app)
---

An end-to-end **Wealth Management & Advisory MIS Suite** built from a 9-month MIS Executive Internship workflow supporting **3 Relationship Managers (RMs)** across **Mutual Funds (SIPs & Lumpsum), Life/Health Insurance, and Corporate Fixed Deposits**. It combines **7 live-formula `.xlsx` Excel MIS templates** (`excel_templates/`) with a **7-dashboard interactive Streamlit application** (`streamlit_app.py`) where users can explore realistic synthetic wealth data, download templates, or upload their own CSV/Excel files to generate instant exception queues and RM call sheets.

| Project Snapshot | Details |
|---|---|
| **Business Domain** | Wealth Management Operations, Client Retention, AUM Growth & RM Productivity |
| **Workflows Covered** | 7 daily/monthly MIS trackers (RM Workload, SIP Bounces, External CAS Wallet-Share, Cross-Sell Gaps, App Adoption, 30/60/90-Day Renewals, Lead-to-AUM & KYC SLA) |
| **Core Tools** | Excel (Universal formulas: `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `INDEX/MATCH`, `TODAY()`, conditional formatting & native charts), Python (`pandas`, `plotly`, `streamlit`, `pytest`) |
| **Primary Deliverable** | 7 reusable `.xlsx` workbooks (`excel_templates/`), 13 synthetic CSV schemas (`data/`), 7-workflow Streamlit app, and 3 automated test suites (`tests/`) |
| **Privacy & Data Hygiene** | **100% synthetic Indian wealth data** (`FAM-1001`, `DEMO0001A`, fictional names) — zero real client names, PANs, phone numbers, or folio numbers |

---

## 1. Business Context & Problem Statement

In Indian wealth advisory practices, Relationship Managers juggle hundreds of family portfolios across Mutual Funds, Insurance, and Corporate FDs. Without structured MIS trackers, practices suffer from six recurring operational leaks:
- **Uneven RM workloads** that slow down client turnaround times (TAT).
- **Unmonitored SIP bounces** that silently erode recurring monthly inflows.
- **Unseen external mutual fund holdings (CAS)** sitting with outside distributors.
- **Missed cross-sell gaps** where SIP households lack insurance or fixed-income cover.
- **Manual statement calls** eating up RM hours because clients have not activated the mobile app.
- **Missed FD maturities, insurance renewals, and stalled KYC approvals** delaying AUM inflows.

This suite turns those seven operational pain points into repeatable, formula-driven Excel workbooks and interactive web workflows.

---

## 2. What I Did, How I Did It & Business Impact

- **Designed 7 reusable, live-formula Excel MIS templates (`excel_templates/`):** Built a pure-Python OOXML workbook generator (`src/xlsx_writer.py`, `src/excel_builder.py`) producing 7 ready-to-use `.xlsx` workbooks—each featuring a `README_Instructions` tab, `Input_*` data tabs (supporting up to 500 rows), a live `Dashboard` tab with universal Excel formulas, INR currency formatting, Red/Amber/Green exception rules, and native Excel charts.
- **Engineered a unified 7-workflow Streamlit Operations Suite (`streamlit_app.py`):** Gave every module a purpose-built UX tailored to how wealth teams actually work—including a **What-If RM Rebalancing Simulator**, **Morning SIP Bounce Triage Queue**, **1-Page External CAS Switch-In Pitch Sheet**, **3-Product Cross-Sell Heatmap**, **RM Time-Savings Calculator**, **Rolling 30/60/90-Day Renewal Calendar**, and **Lead-to-AUM Conversion Funnel + KYC SLA Monitor**.
- **Enabled instant Bring-Your-Own-Data (BYOD) analysis:** Built schema validation and one-click CSV/Excel upload and download toolbars (`src/ui_helpers.py`, `src/mis_logic.py`) so advisory teams can paste their own exports and immediately export filtered RM call sheets.
- **Verified every formula, workbook, and analytics rule with automated tests:** Created three dedicated test suites (`tests/test_xlsx_and_data.py`, `tests/test_mis_logic.py`, `tests/test_excel_templates.py`) validating all 7 pandas modules, OOXML `.xlsx` structure, formula integrity, edge cases, and privacy hygiene.

---

## 3. End-to-End MIS Workflow

```mermaid
flowchart LR
    A["1. Source Exports<br/>Investwell · RTA Bounce Feeds<br/>CAS · Insurance · FD · CRM"] --> B["2. Schema Validation<br/>13 Clean Input Tables<br/>Synthetic or Uploaded CSV/XLSX"]
    B --> C["3. Dual Analytics Engine<br/>Live Excel Formulas (.xlsx) +<br/>Python pandas Engine (mis_logic.py)"]
    C --> D["4. Exception & Triage Rules<br/>Overloaded RM · High-Risk SIP<br/>>60% External CAS · KYC >5d"]
    D --> E["5. Daily RM Execution<br/>7 Interactive Dashboards +<br/>Downloadable Call & Pitch Sheets"]
```

---

## 4. Key Concepts Explained Simply

- **AUM (Assets Under Management):** Total rupee value of client investments managed by the advisory practice—the core growth metric for wealth firms.
- **SIP Bounce & RTA Feed:** A Systematic Investment Plan (`SIP`) auto-debit failure reported by Registrars & Transfer Agents (like CAMS/KFintech); calling high-value or repeat bounces the same day protects recurring AUM.
- **External CAS (Consolidated Account Statement) Wallet-Share:** Compares what a family invests *with us* vs. *outside us*—families holding `> 60%` externally are prime candidates for portfolio consolidation.
- **Cross-Sell Product Gap Matrix:** Matches family-head PANs across Mutual Funds, Insurance, and Corporate FDs to spot warm single-product clients missing protection or fixed-income solutions.
- **30/60/90-Day Rolling Horizon (`TODAY()`):** Automatically buckets upcoming FD maturities, insurance renewals, and idle cash by days remaining so RMs never miss a renewal window.
- **KYC Turnaround SLA (`> 5 Days`):** Tracks how many days new leads sit waiting for KYC/NACH mandate approval—exposing onboarding bottlenecks slowing down AUM closure.

---

## 5. Seven Live Excel Templates & Interactive Dashboards

| # | Excel Workbook (`excel_templates/`) | Operational Decision Supported | Core Excel Formulas |
|---|---|---|---|
| **01** | `01_RM_Workload_Allocation_Tracker.xlsx` | Spots RM bottlenecks (`> 40%` family share) & simulates Mid-Tier rebalancing | `COUNTIF`, `COUNTIFS`, `SUMIF`, `AVERAGEIF`, `IF` |
| **02** | `02_Daily_SIP_Bounce_Retention_Dashboard.xlsx` | Prioritizes repeat & high-value RTA SIP bounces into same-day RM call queues | `INDEX/MATCH`, `COUNTIFS`, `SUMIF`, `IF`, `OR` |
| **03** | `03_External_CAS_Wallet_Share_Tracker.xlsx` | Flags families holding `> 60%` MF wealth externally & generates switch-in pitch sheets | `SUMIF`, `SUMIFS`, `COUNTIFS`, `IF` |
| **04** | `04_Cross_Sell_Product_Gap_Matrix.xlsx` | Maps family-head PANs across MF, Insurance & Corporate FDs to find warm leads | `COUNTIF`, `COUNTIFS`, `IF`, `AND` |
| **05** | `05_Client_App_Adoption_Dashboard.xlsx` | Targets inactive high-frequency statement callers for app onboarding to save RM hours | `SUMIF`, `SUMIFS`, `COUNTIFS`, `IF`, `AND` |
| **06** | `06_30_60_90_Renewal_Maturity_Calendar.xlsx` | Rolling `TODAY()` calendar bucketing Overdue, 0–30, 31–60 & 61–90 day events | `TODAY()`, `IF`, `COUNTIF`, `COUNTIFS`, `SUMIF` |
| **07** | `07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx` | Tracks CRM lead conversion, closed AUM & KYC turnaround SLA breaches (`> 5d`) | `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `IFERROR` |

### Using the Excel Templates With Your Own Data
1. Open any `.xlsx` workbook inside `excel_templates/`.
2. Replace the sample rows in the `Input_*` tab(s) with your own records (keep Row 1 headers intact; supports up to 500 rows out of the box).
3. Switch to the `Dashboard` tab — all KPIs, Red/Amber/Green flags, and charts recalculate automatically.

---

## 6. Repository Structure & Quick Start

```text
Suvidha-Wealth-MIS-Suite/
├── data/                         # 13 synthetic CSV schemas (Investwell/RTA/CAS/Insurance/FD/CRM)
├── excel_templates/              # 7 live-formula .xlsx Excel MIS templates
├── src/
│   ├── __init__.py
│   ├── synthetic_data.py         # Deterministic synthetic wealth data generator (seed=42)
│   ├── mis_logic.py              # Core pandas analytics & validation for all 7 modules
│   ├── xlsx_writer.py            # Pure-Python OOXML (.xlsx) workbook + chart writer
│   ├── excel_builder.py          # Builds all 7 live-formula Excel templates
│   └── ui_helpers.py             # INR formatting & CSV/Excel upload/download toolbars
├── tests/
│   ├── test_xlsx_and_data.py     # Verifies CSVs, OOXML .xlsx structure, formulas & hygiene
│   ├── test_mis_logic.py         # Pytest suite for all 7 pandas modules & edge cases
│   └── test_excel_templates.py   # Pytest suite verifying all 7 .xlsx files via openpyxl
├── streamlit_app.py              # Unified 7-dashboard interactive Streamlit app
├── requirements.txt
├── .gitignore
└── README.md
```

### Quick Start
```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. (Optional) Regenerate synthetic CSVs and all 7 live Excel templates
python src/synthetic_data.py
python src/excel_builder.py

# 3. Run all automated test suites
pytest -v

# 4. Launch the 7-dashboard interactive Streamlit app
streamlit run streamlit_app.py
```

---

## 7. Data Privacy & Disclaimer

All pre-loaded datasets in `data/` and `excel_templates/` are **100% synthetic** Indian wealth-operations records (`FAM-1001`, `DEMO0001A`, fictional demo names). No real client names, PANs, mobile numbers, or folio numbers are stored or distributed anywhere in this repository.
