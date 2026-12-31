"""Builds all 7 executive-grade, live-formula Excel (.xlsx) MIS templates.

Each workbook includes:
- README_Instructions: executive guide, Excel skills matrix, and PowerPoint/interview talking points
- Input_* tabs: PivotTable-ready tabular datasets with AutoFilter and blank-safe helper formulas pre-filled to Row 500
  (including ABC Analysis via RANK + SUMIF cumulative % + IF in key value-concentration workbooks)
- Dashboard tab:
  * Dark navy Executive Banner with 1-line Business Objective & live =TODAY() Refresh Date
  * 4-Card KPI Scorecard Strip with 1-line plain-English explanations under every KPI
  * 2 Analytical Tables (Primary Breakdown + Secondary ABC / Root-Cause / Segmentation / Funnel Breakdown)
  * 3 Distinct Native Excel Charts (Clustered Column, Pie/Doughnut, Horizontal Bar, Line) with zero overlap
  * Formula-Driven Business Interpretation & Recommended Company Actions Panel
  * Automated Data Reconciliation & Audit Check (RECONCILED / CHECK with Green/Red Conditional Formatting)
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
import sys
from typing import Any, Dict, List, Tuple

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from src.synthetic_data import generate_all_records
from src.xlsx_writer import (
    ChartSpec,
    CondFormatRule,
    DXF_AMBER,
    DXF_GREEN,
    DXF_RED,
    STYLE_ACTION_TEXT,
    STYLE_CALLOUT_LABEL,
    STYLE_CALLOUT_TEXT,
    STYLE_DATE,
    STYLE_DEC,
    STYLE_HEADER,
    STYLE_INR,
    STYLE_INT,
    STYLE_KPI_VAL_DEC,
    STYLE_KPI_VAL_INR,
    STYLE_KPI_VAL_INT,
    STYLE_KPI_VAL_PCT,
    STYLE_PCT,
    STYLE_SECTION,
    STYLE_TEXT,
    STYLE_TEXT_WRAP,
    STYLE_TOTAL_DEC,
    STYLE_TOTAL_INR,
    STYLE_TOTAL_INT,
    STYLE_TOTAL_LABEL,
    STYLE_TOTAL_PCT,
    SheetSpec,
    WorkbookWriter,
    col_letter,
)

RM_NAMES = ["Rohan Kulkarni", "Priya Deshmukh", "Amit Joshi"]
MAX_ROW = 500


def _add_readme_sheet(
    wb: WorkbookWriter,
    code: str,
    title: str,
    purpose: str,
    inputs: List[str],
    skills: List[str],
    ppt_tips: str,
) -> None:
    sh = wb.add_sheet("README_Instructions", freeze_row=2, show_gridlines=True)
    sh.write_banner(
        f"{code} — {title}",
        "Executive Excel MIS Template | Pre-loaded with 100% Synthetic Demo Data (Zero Real Client PII)",
        max_col=5,
    )
    sh.col_widths = {1: 30, 2: 80, 3: 16, 4: 16, 5: 16}

    rows = [
        ("Business Objective", purpose),
        (
            "How to Refresh with Real Data",
            "1. Open the Input_* tab(s). 2. Paste your raw export below Row 1 (keep headers intact, up to 500 rows; AutoFilter & PivotTable-ready). 3. Open the Dashboard tab — all KPIs, 3 charts, ABC tiers, dynamic business commentary, and reconciliation checks update automatically.",
        ),
        ("Input Tabs & Schema", " | ".join(inputs)),
        ("Excel Skills Demonstrated", ", ".join(skills)),
        (
            "Universal Formula Compatibility",
            "Built with 100% universal Excel functions (INDEX/MATCH, SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, RANK, IF, IFERROR, TODAY, TEXT, ABS) so it opens with zero #NAME? errors in all versions of Excel & LibreOffice. In Excel 365 interviews, note that INDEX/MATCH maps directly to XLOOKUP and filtered tables map to FILTER().",
        ),
        ("PowerPoint & Interview Pitch", ppt_tips),
        (
            "Privacy & Data Notice",
            "All sample records use synthetic demo names, masked dummy PANs (DEMO0001A), and fictional IDs. Zero real client PII is included.",
        ),
    ]
    sh.row_heights[4] = 24
    sh.set_cell(4, 1, "Section", style=STYLE_HEADER)
    sh.write_merged(4, 2, 5, "Executive Guide & Technical Notes", style=STYLE_HEADER)
    for idx, (label, desc) in enumerate(rows, start=5):
        sh.set_cell(idx, 1, label, style=STYLE_SECTION)
        sh.write_merged(idx, 2, 5, desc, style=STYLE_TEXT_WRAP, row_height=38 if len(desc) > 140 else 28)


def _setup_dashboard_columns(dash: SheetSpec, widths: List[float]) -> None:
    for idx, w in enumerate(widths, start=1):
        dash.col_widths[idx] = w


def _write_interpretation_panel(
    dash: SheetSpec,
    start_row: int,
    section_title: str,
    insights: List[Tuple[str, str, bool]],
) -> int:
    """Write a styled, formula-driven Business Interpretation & Company Action panel.

    Each insight is (category_label, excel_formula, is_action_highlight).
    Returns last row written.
    """
    dash.write_section_bar(start_row, section_title, max_col=8)
    r = start_row + 1
    for label, formula_str, is_action in insights:
        dash.write_merged(r, 1, 2, label, style=STYLE_CALLOUT_LABEL, row_height=42 if is_action else 38)
        dash.write_merged(
            r,
            3,
            8,
            formula=formula_str,
            style=STYLE_ACTION_TEXT if is_action else STYLE_CALLOUT_TEXT,
            row_height=42 if is_action else 38,
        )
        r += 1
    return r - 1


def _write_reconciliation_block(
    dash: SheetSpec,
    start_row: int,
    checks: List[Tuple[str, str, str, int, str]],
) -> int:
    """Write an automated Data Reconciliation & Audit Check block with Green/Red CF.

    Each check is (metric_label, input_formula, dash_formula, num_style, audit_note).
    Returns last row written.
    """
    dash.write_section_bar(
        start_row,
        "4. DATA RECONCILIATION & AUDIT CHECK (INPUT TABS VS DASHBOARD SUMMARY)",
        max_col=8,
    )
    hdr_row = start_row + 1
    dash.row_heights[hdr_row] = 24
    dash.write_merged(hdr_row, 1, 2, "Reconciliation Check", style=STYLE_HEADER)
    dash.set_cell(hdr_row, 3, "Input Tab Total", style=STYLE_HEADER)
    dash.set_cell(hdr_row, 4, "Dashboard Total", style=STYLE_HEADER)
    dash.set_cell(hdr_row, 5, "Variance", style=STYLE_HEADER)
    dash.set_cell(hdr_row, 6, "Audit Status", style=STYLE_HEADER)
    dash.write_merged(hdr_row, 7, 8, "Control Purpose", style=STYLE_HEADER)

    first_data = hdr_row + 1
    r = first_data
    for label, in_f, dash_f, num_style, note in checks:
        dash.row_heights[r] = 30
        dash.write_merged(r, 1, 2, label, style=STYLE_TEXT)
        dash.set_cell(r, 3, formula=in_f, style=num_style)
        dash.set_cell(r, 4, formula=dash_f, style=num_style)
        dash.set_cell(r, 5, formula=f"ABS(C{r}-D{r})", style=num_style)
        dash.set_cell(r, 6, formula=f'IF(ABS(C{r}-D{r})<0.01,"RECONCILED","CHECK")', style=STYLE_TEXT)
        dash.write_merged(r, 7, 8, note, style=STYLE_TEXT_WRAP)
        r += 1

    last_data = r - 1
    dash.cond_formats.append(CondFormatRule(f"F{first_data}:F{last_data}", "containsText", "RECONCILED", DXF_GREEN))
    dash.cond_formats.append(CondFormatRule(f"F{first_data}:F{last_data}", "containsText", "CHECK", DXF_RED))
    return last_data


def build_01_rm_workload(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-01",
        "3-RM Workload & Client Allocation Tracker",
        "Combines Investwell AUM exports with CRM task logs to detect RM servicing bottlenecks (>40% family share), run ABC client concentration analysis, and identify Mid-Tier accounts eligible for rebalancing.",
        [
            "Input_Clients (Client_ID, Family_Head, RM_Name, Client_Tier, AUM_INR + ABC & Rebalance helpers)",
            "Input_CRM_Tasks (Task_ID, Client_ID, RM_Name, Query_Category, Open_Date, Close_Date, Ticket_Status, Turnaround_Hours)",
        ],
        [
            "COUNTIF/COUNTIFS",
            "SUMIF/SUMIFS",
            "AVERAGEIF",
            "INDEX/MATCH",
            "RANK + Cumulative % ABC Analysis",
            "TODAY()",
            "TEXT() Dynamic Commentary",
            "Data Reconciliation",
            "Conditional Formatting",
            "AutoFilter (PivotTable-Ready)",
            "3 Native Charts (Column, Doughnut, Horizontal Bar)",
        ],
        "Slide 1: Paste the 4 KPI cards + Column Chart (Families vs Open Tickets) to show the Senior RM bottleneck. Slide 2: Show the ABC Concentration Bar Chart + Recommended Rebalancing Action quantifying exact Mid-Tier accounts to move.",
    )

    sh_cli = wb.add_sheet("Input_Clients", freeze_row=1)
    sh_cli.write_table(
        1,
        ["Client_ID", "Family_Head", "RM_Name", "Client_Tier", "AUM_INR"],
        records["01_rm_aum_clients"],
        col_styles={"AUM_INR": STYLE_INR},
        extra_formula_cols=[
            (
                "Rebalance_Eligible",
                lambda r: f'IF(A{r}="","",IF(AND(D{r}="Mid-Tier",IFERROR(INDEX(Dashboard!$H$11:$H$13,MATCH(C{r},Dashboard!$A$11:$A$13,0)),"")="OVERLOADED"),"Yes - Rebalance","Keep"))',
                STYLE_TEXT,
            ),
            (
                "AUM_Rank",
                lambda r: f'IF(A{r}="","",RANK(E{r},$E$2:$E${MAX_ROW},0))',
                STYLE_INT,
            ),
            (
                "Cumulative_AUM_%",
                lambda r: f'IF(A{r}="","",IF(SUM($E$2:$E${MAX_ROW})=0,0,SUMIF($E$2:$E${MAX_ROW},">="&E{r})/SUM($E$2:$E${MAX_ROW})))',
                STYLE_PCT,
            ),
            (
                "ABC_Class",
                lambda r: f'IF(A{r}="","",IF(H{r}<=0.7,"A",IF(H{r}<=0.9,"B","C")))',
                STYLE_TEXT,
            ),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_cli.cond_formats = [
        CondFormatRule("F2:F500", "containsText", "Yes - Rebalance", DXF_AMBER),
        CondFormatRule("I2:I500", "containsText", "A", DXF_GREEN),
    ]

    sh_tsk = wb.add_sheet("Input_CRM_Tasks", freeze_row=1)
    sh_tsk.write_table(
        1,
        ["Task_ID", "Client_ID", "RM_Name", "Query_Category", "Open_Date", "Close_Date", "Ticket_Status", "Turnaround_Hours"],
        records["01_rm_crm_tasks"],
        col_styles={"Turnaround_Hours": STYLE_DEC},
        date_cols={"Open_Date", "Close_Date"},
    )

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [22, 16, 15, 20, 15, 16, 20, 22])
    dash.write_exec_banner(
        "SFS-MIS-01 | 3-RM Workload & Client Allocation Executive Dashboard",
        "Business Goal: Spot RM servicing bottlenecks (>40% family share), protect Class-A HNI AUM, and rebalance Mid-Tier accounts.",
        max_col=8,
    )

    # KPI Scorecard (Rows 4-7)
    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TOTAL TRACKED FAMILIES", "B14", STYLE_KPI_VAL_INT, "Active client families across all 3 RMs; baseline for capacity planning."),
            ("TOTAL MANAGED AUM (INR)", "D14", STYLE_KPI_VAL_INR, "Combined Investwell portfolio value requiring active RM oversight."),
            ("OPEN CRM TICKETS", "E14", STYLE_KPI_VAL_INT, "Unresolved client service queries; spikes indicate RM servicing overload."),
            ("AVG TICKET TAT (HOURS)", "F14", STYLE_KPI_VAL_DEC, "Mean resolution time across all CRM tasks; target SLA is under 16 hours."),
        ],
    )

    # Table 1: RM Workload & Capacity Matrix (Rows 9-14)
    dash.write_section_bar(9, "1. RM WORKLOAD, SERVICING TAT & REBALANCING MATRIX", max_col=8)
    headers = [
        "RM_Name", "Families_Count", "Family_Share_%", "Total_AUM_INR",
        "Open_Tickets", "Avg_TAT_Hours", "MidTier_Rebalance_Pool", "Workload_Status",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_Clients!$C$2:$C${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'IF($B$14=0,0,B{idx}/$B$14)', style=STYLE_PCT)
        dash.set_cell(idx, 4, formula=f'SUMIF(Input_Clients!$C$2:$C${MAX_ROW},A{idx},Input_Clients!$E$2:$E${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(idx, 5, formula=f'COUNTIFS(Input_CRM_Tasks!$C$2:$C${MAX_ROW},A{idx},Input_CRM_Tasks!$G$2:$G${MAX_ROW},"Open")', style=STYLE_INT)
        dash.set_cell(idx, 6, formula=f'IFERROR(AVERAGEIF(Input_CRM_Tasks!$C$2:$C${MAX_ROW},A{idx},Input_CRM_Tasks!$H$2:$H${MAX_ROW}),0)', style=STYLE_DEC)
        dash.set_cell(idx, 7, formula=f'COUNTIFS(Input_Clients!$C$2:$C${MAX_ROW},A{idx},Input_Clients!$D$2:$D${MAX_ROW},"Mid-Tier")', style=STYLE_INT)
        dash.set_cell(idx, 8, formula=f'IF(C{idx}>0.4,"OVERLOADED",IF(C{idx}<0.25,"CAPACITY AVAILABLE","BALANCED"))', style=STYLE_TEXT)

    dash.set_cell(14, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(14, 2, formula="SUM(B11:B13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 3, formula="SUM(C11:C13)", style=STYLE_TOTAL_PCT)
    dash.set_cell(14, 4, formula="SUM(D11:D13)", style=STYLE_TOTAL_INR)
    dash.set_cell(14, 5, formula="SUM(E11:E13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 6, formula=f'IFERROR(AVERAGE(Input_CRM_Tasks!$H$2:$H${MAX_ROW}),0)', style=STYLE_TOTAL_DEC)
    dash.set_cell(14, 7, formula="SUM(G11:G13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 8, formula='IF(COUNTIF(H11:H13,"OVERLOADED")>0,"REBALANCING NEEDED","HEALTHY")', style=STYLE_TOTAL_LABEL)

    dash.cond_formats = [
        CondFormatRule("H11:H14", "containsText", "OVERLOADED", DXF_RED),
        CondFormatRule("H11:H14", "containsText", "REBALANCING", DXF_RED),
        CondFormatRule("H11:H14", "containsText", "BALANCED", DXF_GREEN),
        CondFormatRule("H11:H14", "containsText", "HEALTHY", DXF_GREEN),
        CondFormatRule("H11:H14", "containsText", "CAPACITY", DXF_AMBER),
    ]

    # Charts 1 & 2 side-by-side (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="RM Workload: Families vs Open CRM Tickets",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Families", "$B$11:$B$13"), ("Open Tickets", "$E$11:$E$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Managed AUM Share by RM (INR)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Managed AUM", "$D$11:$D$13")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="doughnut",
        )
    )

    # Table 2: ABC Analysis — Client AUM Concentration (Rows 33-38)
    dash.write_section_bar(33, "2. ABC ANALYSIS — CLIENT AUM CONCENTRATION (PARETO 70% / 20% / 10%)", max_col=8)
    abc_headers = ["ABC_Class", "Tier_Definition", "Clients_Count", "Client_Share_%", "Total_AUM_INR", "AUM_Share_%", "Avg_AUM_Per_Client", "Servicing_Strategy"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(abc_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    abc_rows = [
        ("A", "Top 70% Cumulative AUM", "High-touch Senior RM monthly reviews"),
        ("B", "Next 20% Cumulative AUM", "Quarterly RM portfolio check-ins"),
        ("C", "Bottom 10% Cumulative AUM", "Digital self-service + annual review"),
    ]
    for offset, (cls_code, defn, strat) in enumerate(abc_rows):
        r = 35 + offset
        dash.row_heights[r] = 32
        dash.set_cell(r, 1, cls_code, style=STYLE_TEXT)
        dash.set_cell(r, 2, defn, style=STYLE_TEXT)
        dash.set_cell(r, 3, formula=f'COUNTIF(Input_Clients!$I$2:$I${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 4, formula=f'IF($C$38=0,0,C{r}/$C$38)', style=STYLE_PCT)
        dash.set_cell(r, 5, formula=f'SUMIF(Input_Clients!$I$2:$I${MAX_ROW},A{r},Input_Clients!$E$2:$E${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 6, formula=f'IF($E$38=0,0,E{r}/$E$38)', style=STYLE_PCT)
        dash.set_cell(r, 7, formula=f'IF(C{r}=0,0,E{r}/C{r})', style=STYLE_INR)
        dash.set_cell(r, 8, strat, style=STYLE_TEXT_WRAP)

    dash.set_cell(38, 1, "Total", style=STYLE_TOTAL_LABEL)
    dash.set_cell(38, 2, "100% Client Base", style=STYLE_TOTAL_LABEL)
    dash.set_cell(38, 3, formula="SUM(C35:C37)", style=STYLE_TOTAL_INT)
    dash.set_cell(38, 4, formula="SUM(D35:D37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 5, formula="SUM(E35:E37)", style=STYLE_TOTAL_INR)
    dash.set_cell(38, 6, formula="SUM(F35:F37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 7, formula="IF(C38=0,0,E38/C38)", style=STYLE_TOTAL_INR)
    dash.set_cell(38, 8, "Pareto Focus on Class A", style=STYLE_TOTAL_LABEL)

    # Chart 3: ABC Concentration Horizontal Bar (Rows 40-54 -> 0-based 39..54)
    dash.add_chart(
        ChartSpec(
            title="ABC Analysis: Total Managed AUM by Client Class (INR)",
            sheet_name="Dashboard",
            cat_range="$B$35:$B$37",
            val_series=[("Total AUM (INR)", "$E$35:$E$37")],
            from_col=0, from_row=39, to_col=8, to_row=54, chart_type="bar",
        )
    )

    # Section 3: Dynamic Business Interpretation & Company Actions (Rows 56-60)
    last_interp = _write_interpretation_panel(
        dash,
        56,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Workload Imbalance",
                '="Lead RM " & INDEX($A$11:$A$13,MATCH(MAX($B$11:$B$13),$B$11:$B$13,0)) & " carries " & TEXT(MAX($C$11:$C$13),"0.0%") & " of all families (" & MAX($B$11:$B$13) & " clients), causing an average TAT of " & TEXT(INDEX($F$11:$F$13,MATCH(MAX($B$11:$B$13),$B$11:$B$13,0)),"0.0") & " hrs vs team average " & TEXT($F$14,"0.0") & " hrs."',
                False,
            ),
            (
                "ABC Pareto Concentration",
                '="Only " & C35 & " Class-A families (" & TEXT(D35,"0.0%") & " of client count) control " & TEXT(F35,"0.0%") & " of total AUM (INR " & TEXT(E35,"#,##0") & "). Losing even 2-3 Class-A clients creates severe revenue risk."',
                False,
            ),
            (
                "Servicing SLA Signal",
                '="There are currently " & TEXT(E14,"#,##0") & " open CRM tickets across the desk. " & COUNTIF(H11:H13,"OVERLOADED") & " RM(s) are flagged OVERLOADED (>40% family share), directly driving slower response times."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Reassign up to " & COUNTIF(Input_Clients!$F$2:$F$500,"Yes - Rebalance") & " Mid-Tier families from overloaded RM(s) to " & INDEX($A$11:$A$13,MATCH(MIN($B$11:$B$13),$B$11:$B$13,0)) & " (" & TEXT(MIN($C$11:$C$13),"0.0%") & " share) while keeping all Class-A HNI families with Senior RM."',
                True,
            ),
        ],
    )

    # Section 4: Data Reconciliation
    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total Client Families", f'COUNTIF(Input_Clients!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms 100% of Input_Clients rows are captured in RM table."),
            ("Total Managed AUM (INR)", f"SUM(Input_Clients!$E$2:$E${MAX_ROW})", "D14", STYLE_INR, "Confirms Dashboard RM AUM matches raw Investwell export."),
            ("ABC Class AUM Tie-Out", f"SUM(Input_Clients!$E$2:$E${MAX_ROW})", "E38", STYLE_INR, "Confirms ABC A+B+C segments sum exactly to total AUM."),
        ],
    )
    return wb.save(out_path)


def build_02_sip_bounce(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-02",
        "Daily SIP Bounce & Retention Alert Dashboard",
        "Cross-references active SIP books with daily RTA bounce feeds to flag high-value and repeat bounces for same-day RM retention calls, quantify annualized inflow risk, and segment SIPs by ABC value tier.",
        [
            "Input_SIP_Book (SIP_ID, Client_ID, Family_Head, RM_Name, AMC, Scheme, Monthly_Amount_INR, SIP_Status + ABC helpers)",
            "Input_RTA_Bounces (Bounce_ID, SIP_ID, Bounce_Date, Bounce_Reason, Consecutive_Bounces, Followup_Status + INDEX/MATCH lookups)",
        ],
        [
            "INDEX/MATCH (XLOOKUP equivalent)",
            "COUNTIF/COUNTIFS",
            "SUMIF/SUMIFS",
            "RANK + ABC Analysis",
            "IF/OR Priority Rules",
            "TODAY()",
            "TEXT() Dynamic Insights",
            "Data Reconciliation",
            "Conditional Formatting",
            "3 Native Charts (Column, Pie, Horizontal Bar)",
        ],
        "Slide 1: Show the Monthly & Annualized SIP at Risk KPIs plus the Pie Chart of RM risk share to align morning retention huddles. Slide 2: Present the Bounce Root-Cause Horizontal Bar Chart to separate 'Insufficient Funds' (client follow-up) from 'NACH Mandate Pending' (ops fix).",
    )

    sh_sip = wb.add_sheet("Input_SIP_Book", freeze_row=1)
    sh_sip.write_table(
        1,
        ["SIP_ID", "Client_ID", "Family_Head", "RM_Name", "AMC", "Scheme", "Monthly_Amount_INR", "SIP_Status"],
        records["02_sip_active_book"],
        col_styles={"Monthly_Amount_INR": STYLE_INR},
        extra_formula_cols=[
            ("SIP_Rank", lambda r: f'IF(A{r}="","",RANK(G{r},$G$2:$G${MAX_ROW},0))', STYLE_INT),
            ("Cumulative_SIP_%", lambda r: f'IF(A{r}="","",IF(SUM($G$2:$G${MAX_ROW})=0,0,SUMIF($G$2:$G${MAX_ROW},">="&G{r})/SUM($G$2:$G${MAX_ROW})))', STYLE_PCT),
            ("ABC_Class", lambda r: f'IF(A{r}="","",IF(J{r}<=0.7,"A",IF(J{r}<=0.9,"B","C")))', STYLE_TEXT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_sip.cond_formats = [CondFormatRule("K2:K500", "containsText", "A", DXF_GREEN)]

    sh_bnc = wb.add_sheet("Input_RTA_Bounces", freeze_row=1)
    sh_bnc.write_table(
        1,
        ["Bounce_ID", "SIP_ID", "Bounce_Date", "Bounce_Reason", "Consecutive_Bounces", "Followup_Status"],
        records["02_sip_rta_bounces"],
        col_styles={"Consecutive_Bounces": STYLE_INT},
        date_cols={"Bounce_Date"},
        extra_formula_cols=[
            ("RM_Name", lambda r: f'IF(B{r}="","",IFERROR(INDEX(Input_SIP_Book!$D$2:$D${MAX_ROW},MATCH(B{r},Input_SIP_Book!$A$2:$A${MAX_ROW},0)),"Unknown"))', STYLE_TEXT),
            ("Monthly_Amount_INR", lambda r: f'IF(B{r}="","",IFERROR(INDEX(Input_SIP_Book!$G$2:$G${MAX_ROW},MATCH(B{r},Input_SIP_Book!$A$2:$A${MAX_ROW},0)),0))', STYLE_INR),
            ("Alert_Priority", lambda r: f'IF(B{r}="","",IF(OR(E{r}>=2,H{r}>=25000),"High",IF(H{r}>=15000,"Medium","Low")))', STYLE_TEXT),
            ("Annualized_Risk_INR", lambda r: f'IF(B{r}="","",H{r}*12)', STYLE_INR),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_bnc.cond_formats = [
        CondFormatRule("I2:I500", "containsText", "High", DXF_RED),
        CondFormatRule("I2:I500", "containsText", "Medium", DXF_AMBER),
        CondFormatRule("I2:I500", "containsText", "Low", DXF_GREEN),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [24, 15, 15, 15, 15, 16, 20, 22])
    dash.write_exec_banner(
        "SFS-MIS-02 | Daily SIP Bounce & Retention Alert Executive Dashboard",
        "Business Goal: Prevent recurring SIP cancellations by triggering same-day RM calls on High-Priority (>=2x repeat or >=Rs 25k) bounces.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TOTAL SIP BOUNCES", "B14", STYLE_KPI_VAL_INT, "Failed SIP debit installments reported in the latest RTA bounce feed."),
            ("HIGH-PRIORITY ALERTS", "C14", STYLE_KPI_VAL_INT, "Repeat (>=2 consecutive) or high-ticket (>=Rs 25k) bounces needing same-day calls."),
            ("MONTHLY SIP AT RISK (INR)", "G14", STYLE_KPI_VAL_INR, "Recurring monthly inflow threatened if bounced SIP mandates lapse."),
            ("PENDING RETENTION CALLS", "F14", STYLE_KPI_VAL_INT, "Uncontacted bounced clients; 3 consecutive bounces auto-cancel SIPs."),
        ],
    )

    # Table 1: RM Retention Queue (Rows 9-14)
    dash.write_section_bar(9, "1. RM DAILY BOUNCE QUEUE & ANNUALIZED SIP INFLOW AT RISK", max_col=8)
    headers = [
        "RM_Name", "Total_Bounces", "High_Priority", "Medium_Priority",
        "Low_Priority", "Pending_Calls", "Monthly_SIP_At_Risk_INR", "Annualized_Risk_INR",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx},Input_RTA_Bounces!$I$2:$I${MAX_ROW},"High")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'COUNTIFS(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx},Input_RTA_Bounces!$I$2:$I${MAX_ROW},"Medium")', style=STYLE_INT)
        dash.set_cell(idx, 5, formula=f'COUNTIFS(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx},Input_RTA_Bounces!$I$2:$I${MAX_ROW},"Low")', style=STYLE_INT)
        dash.set_cell(idx, 6, formula=f'COUNTIFS(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx},Input_RTA_Bounces!$F$2:$F${MAX_ROW},"Pending Call")', style=STYLE_INT)
        dash.set_cell(idx, 7, formula=f'SUMIF(Input_RTA_Bounces!$G$2:$G${MAX_ROW},A{idx},Input_RTA_Bounces!$H$2:$H${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(idx, 8, formula=f"G{idx}*12", style=STYLE_INR)

    dash.set_cell(14, 1, "Total", style=STYLE_TOTAL_LABEL)
    for col_i in range(2, 7):
        col_l = col_letter(col_i)
        dash.set_cell(14, col_i, formula=f"SUM({col_l}11:{col_l}13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 7, formula="SUM(G11:G13)", style=STYLE_TOTAL_INR)
    dash.set_cell(14, 8, formula="SUM(H11:H13)", style=STYLE_TOTAL_INR)

    dash.cond_formats = [
        CondFormatRule("C11:C13", "greaterThan", "4", DXF_RED),
        CondFormatRule("F11:F13", "greaterThan", "5", DXF_AMBER),
    ]

    # Charts 1 & 2 (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="SIP Bounces by RM: High Priority vs Pending Calls",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("High Priority", "$C$11:$C$13"), ("Pending Calls", "$F$11:$F$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Monthly SIP Value at Risk by RM (INR)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Monthly SIP at Risk", "$G$11:$G$13")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="pie",
        )
    )

    # Table 2: Bounce Root-Cause Analysis (Rows 33-40)
    dash.write_section_bar(33, "2. BOUNCE ROOT-CAUSE BREAKDOWN & RETENTION PLAYBOOK", max_col=8)
    rc_headers = ["Bounce_Reason", "Bounce_Count", "Share_%", "Pending_Calls", "Monthly_Risk_INR", "Annualized_Risk_INR", "High_Ticket_>=25k", "Recommended_Playbook"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(rc_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    reasons = [
        ("Insufficient Funds", "Call client 2 days before next SIP date; offer date shift"),
        ("NACH Mandate Pending", "Ops desk to re-trigger e-NACH link immediately"),
        ("Bank Technical Error", "Re-present installment; no client churn intent"),
        ("Account Frozen / Dormant", "Collect alternate active bank mandate via Investwell"),
        ("Debit Limit Exceeded", "Split SIP or increase NACH upper cap with bank"),
    ]
    for offset, (rsn, playbook) in enumerate(reasons):
        r = 35 + offset
        dash.row_heights[r] = 34
        dash.set_cell(r, 1, rsn, style=STYLE_TEXT)
        dash.set_cell(r, 2, formula=f'COUNTIF(Input_RTA_Bounces!$D$2:$D${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 3, formula=f'IF($B$40=0,0,B{r}/$B$40)', style=STYLE_PCT)
        dash.set_cell(r, 4, formula=f'COUNTIFS(Input_RTA_Bounces!$D$2:$D${MAX_ROW},A{r},Input_RTA_Bounces!$F$2:$F${MAX_ROW},"Pending Call")', style=STYLE_INT)
        dash.set_cell(r, 5, formula=f'SUMIF(Input_RTA_Bounces!$D$2:$D${MAX_ROW},A{r},Input_RTA_Bounces!$H$2:$H${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 6, formula=f"E{r}*12", style=STYLE_INR)
        dash.set_cell(r, 7, formula=f'COUNTIFS(Input_RTA_Bounces!$D$2:$D${MAX_ROW},A{r},Input_RTA_Bounces!$H$2:$H${MAX_ROW},">=25000")', style=STYLE_INT)
        dash.set_cell(r, 8, playbook, style=STYLE_TEXT_WRAP)

    dash.set_cell(40, 1, "Total", style=STYLE_TOTAL_LABEL)
    dash.set_cell(40, 2, formula="SUM(B35:B39)", style=STYLE_TOTAL_INT)
    dash.set_cell(40, 3, formula="SUM(C35:C39)", style=STYLE_TOTAL_PCT)
    dash.set_cell(40, 4, formula="SUM(D35:D39)", style=STYLE_TOTAL_INT)
    dash.set_cell(40, 5, formula="SUM(E35:E39)", style=STYLE_TOTAL_INR)
    dash.set_cell(40, 6, formula="SUM(F35:F39)", style=STYLE_TOTAL_INR)
    dash.set_cell(40, 7, formula="SUM(G35:G39)", style=STYLE_TOTAL_INT)
    dash.set_cell(40, 8, "Prioritize High-Ticket & Repeat", style=STYLE_TOTAL_LABEL)

    # Chart 3: Root Cause Horizontal Bar (Rows 42-56 -> 0-based 41..56)
    dash.add_chart(
        ChartSpec(
            title="SIP Bounces by Root Cause (Count)",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$39",
            val_series=[("Bounced SIPs", "$B$35:$B$39"), ("Pending Calls", "$D$35:$D$39")],
            from_col=0, from_row=41, to_col=8, to_row=56, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        58,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Annualized Revenue Risk",
                '="Current bounces put INR " & TEXT(G14,"#,##0") & "/month (INR " & TEXT(H14,"#,##0") & " annualized) of recurring SIP inflows at risk. " & C14 & " of " & B14 & " bounces are High Priority."',
                False,
            ),
            (
                "Top Root-Cause Driver",
                '="Primary bounce driver is \'" & INDEX($A$35:$A$39,MATCH(MAX($B$35:$B$39),$B$35:$B$39,0)) & "\' accounting for " & TEXT(MAX($C$35:$C$39),"0.0%") & " of failures (" & MAX($B$35:$B$39) & " cases)."',
                False,
            ),
            (
                "Active Book ABC Focus",
                '="In the full SIP book, " & TEXT(COUNTIF(Input_SIP_Book!$K$2:$K$500,"A"),"#,##0") & " Class-A SIPs drive " & TEXT(IF(SUM(Input_SIP_Book!$G$2:$G$500)=0,0,SUMIF(Input_SIP_Book!$K$2:$K$500,"A",Input_SIP_Book!$G$2:$G$500)/SUM(Input_SIP_Book!$G$2:$G$500)),"0.0%") & " of monthly recurring inflows (top Pareto tier); protecting high-ticket SIPs prevents disproportionate AUM drag."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Clear all " & TEXT(F14,"#,##0") & " pending retention calls today — start with " & INDEX($A$11:$A$13,MATCH(MAX($F$11:$F$13),$F$11:$F$13,0)) & " (" & MAX($F$11:$F$13) & " pending calls) and shift SIP debit dates for repeat Insufficient Funds clients."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total Bounced SIP Count", f'COUNTIF(Input_RTA_Bounces!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms every RTA bounce maps to an RM on Dashboard."),
            ("Monthly SIP at Risk (INR)", f"SUM(Input_RTA_Bounces!$H$2:$H${MAX_ROW})", "G14", STYLE_INR, "Confirms RM risk total equals raw RTA bounce value."),
            ("Root-Cause Bounce Tie-Out", "B14", "B40", STYLE_INT, "Confirms all bounce reasons partition 100% of bounces."),
        ],
    )
    return wb.save(out_path)


def build_03_cas_wallet_share(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-03",
        "External CAS & Mutual-Fund Wallet-Share Tracker",
        "Matches external CAS mutual fund holdings against internal Investwell AUM to quantify wallet-share leakage, flag families holding >60% externally, and run ABC Pareto analysis on external capture potential.",
        [
            "Input_External_CAS (Client_ID, PAN_Masked, External_AMC, External_MF_Value_INR)",
            "Input_Internal_MF (Client_ID, PAN_Masked, Family_Head, RM_Name, Internal_MF_Value_INR + SUMIF & ABC helpers)",
        ],
        [
            "SUMIF/SUMIFS",
            "COUNTIF/COUNTIFS",
            "RANK + ABC Analysis (70/20/10)",
            "Wallet-Share % Calculation",
            "TODAY()",
            "TEXT() Dynamic Commentary",
            "Data Reconciliation",
            "Conditional Formatting",
            "3 Native Charts (Column, Doughnut, Horizontal Bar)",
        ],
        "Slide 1: Show Internal vs External MF AUM Column Chart to demonstrate the organic AUM growth sitting inside existing client relationships. Slide 2: Present the ABC External Capture Chart showing how few Class-A families represent 70% of switch-in AUM.",
    )

    sh_ext = wb.add_sheet("Input_External_CAS", freeze_row=1)
    sh_ext.write_table(
        1,
        ["Client_ID", "PAN_Masked", "External_AMC", "External_MF_Value_INR"],
        records["03_external_cas_holdings"],
        col_styles={"External_MF_Value_INR": STYLE_INR},
    )

    sh_int = wb.add_sheet("Input_Internal_MF", freeze_row=1)
    sh_int.write_table(
        1,
        ["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Internal_MF_Value_INR"],
        records["03_internal_mf_holdings"],
        col_styles={"Internal_MF_Value_INR": STYLE_INR},
        extra_formula_cols=[
            ("External_MF_Value_INR", lambda r: f'IF(A{r}="","",SUMIF(Input_External_CAS!$A$2:$A${MAX_ROW},A{r},Input_External_CAS!$D$2:$D${MAX_ROW}))', STYLE_INR),
            ("Total_MF_Wallet_INR", lambda r: f'IF(A{r}="","",E{r}+F{r})', STYLE_INR),
            ("External_Share_%", lambda r: f'IF(A{r}="","",IF(G{r}=0,0,F{r}/G{r}))', STYLE_PCT),
            ("Consolidation_Flag", lambda r: f'IF(A{r}="","",IF(H{r}>0.6,"Priority (>60% External)","Standard"))', STYLE_TEXT),
            ("Ext_Opportunity_Rank", lambda r: f'IF(A{r}="","",RANK(F{r},$F$2:$F${MAX_ROW},0))', STYLE_INT),
            ("Cumulative_Ext_%", lambda r: f'IF(A{r}="","",IF(SUM($F$2:$F${MAX_ROW})=0,0,SUMIF($F$2:$F${MAX_ROW},">="&F{r})/SUM($F$2:$F${MAX_ROW})))', STYLE_PCT),
            ("ABC_Class", lambda r: f'IF(A{r}="","",IF(K{r}<=0.7,"A",IF(K{r}<=0.9,"B","C")))', STYLE_TEXT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_int.cond_formats = [
        CondFormatRule("I2:I500", "containsText", "Priority", DXF_RED),
        CondFormatRule("I2:I500", "containsText", "Standard", DXF_GREEN),
        CondFormatRule("L2:L500", "containsText", "A", DXF_AMBER),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [22, 16, 17, 19, 19, 19, 16, 20])
    dash.write_exec_banner(
        "SFS-MIS-03 | External CAS & MF Wallet-Share Opportunity Dashboard",
        "Business Goal: Capture organic AUM growth by identifying existing families holding >60% of mutual funds with outside distributors.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TRACKED CAS FAMILIES", "B14", STYLE_KPI_VAL_INT, "Existing clients whose external CAMS/KFintech CAS statements were audited."),
            ("TOTAL EXTERNAL MF AUM", "E14", STYLE_KPI_VAL_INR, "Mutual fund wealth currently held outside Suvidha — zero-CAC growth pool."),
            ("PRIORITY TARGETS (>60%)", "C14", STYLE_KPI_VAL_INT, "Families holding >60% externally; highest ROI for RM consolidation pitches."),
            ("OVERALL EXTERNAL SHARE %", "G14", STYLE_KPI_VAL_PCT, "Portion of total tracked MF wallet sitting outside Suvidha management."),
        ],
    )

    # Table 1: RM Wallet-Share Opportunity Matrix (Rows 9-14)
    dash.write_section_bar(9, "1. RM WALLET-SHARE LEAKAGE & PRIORITY CONSOLIDATION POOL", max_col=8)
    headers = [
        "RM_Name", "Tracked_Families", "Priority_Targets_>60%", "Internal_MF_AUM",
        "External_MF_AUM", "Total_Wallet_AUM", "External_Share_%", "Priority_External_AUM",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_Internal_MF!$D$2:$D${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_Internal_MF!$D$2:$D${MAX_ROW},A{idx},Input_Internal_MF!$I$2:$I${MAX_ROW},"Priority (>60% External)")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'SUMIF(Input_Internal_MF!$D$2:$D${MAX_ROW},A{idx},Input_Internal_MF!$E$2:$E${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(idx, 5, formula=f'SUMIF(Input_Internal_MF!$D$2:$D${MAX_ROW},A{idx},Input_Internal_MF!$F$2:$F${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(idx, 6, formula=f"D{idx}+E{idx}", style=STYLE_INR)
        dash.set_cell(idx, 7, formula=f"IF(F{idx}=0,0,E{idx}/F{idx})", style=STYLE_PCT)
        dash.set_cell(idx, 8, formula=f'SUMIFS(Input_Internal_MF!$F$2:$F${MAX_ROW},Input_Internal_MF!$D$2:$D${MAX_ROW},A{idx},Input_Internal_MF!$I$2:$I${MAX_ROW},"Priority (>60% External)")', style=STYLE_INR)

    dash.set_cell(14, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(14, 2, formula="SUM(B11:B13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 3, formula="SUM(C11:C13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 4, formula="SUM(D11:D13)", style=STYLE_TOTAL_INR)
    dash.set_cell(14, 5, formula="SUM(E11:E13)", style=STYLE_TOTAL_INR)
    dash.set_cell(14, 6, formula="SUM(F11:F13)", style=STYLE_TOTAL_INR)
    dash.set_cell(14, 7, formula="IF(F14=0,0,E14/F14)", style=STYLE_TOTAL_PCT)
    dash.set_cell(14, 8, formula="SUM(H11:H13)", style=STYLE_TOTAL_INR)

    dash.cond_formats = [CondFormatRule("G11:G13", "greaterThan", "0.55", DXF_RED)]

    # Charts 1 & 2 (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="Internal vs External Mutual Fund AUM by RM (INR)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Internal MF AUM", "$D$11:$D$13"), ("External MF AUM", "$E$11:$E$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Priority (>60%) External AUM Opportunity by RM",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Priority External AUM", "$H$11:$H$13")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="doughnut",
        )
    )

    # Table 2: ABC Analysis of External AUM Opportunity (Rows 33-38)
    dash.write_section_bar(33, "2. ABC ANALYSIS — EXTERNAL AUM CAPTURE CONCENTRATION (PARETO 70% / 20% / 10%)", max_col=8)
    abc_headers = ["ABC_Class", "Opportunity_Tier", "Families_Count", "Family_Share_%", "External_AUM_INR", "Ext_AUM_Share_%", "Avg_External_AUM", "Switch_In_Pitch_Strategy"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(abc_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    abc_rows = [
        ("A", "Top 70% External AUM", "In-person portfolio overlap & tax-efficient switch-in review"),
        ("B", "Next 20% External AUM", "Consolidated CAS review call + single-dashboard pitch"),
        ("C", "Bottom 10% External AUM", "Include in quarterly email review & gradual consolidation"),
    ]
    for offset, (cls_code, tier_lbl, strat) in enumerate(abc_rows):
        r = 35 + offset
        dash.row_heights[r] = 34
        dash.set_cell(r, 1, cls_code, style=STYLE_TEXT)
        dash.set_cell(r, 2, tier_lbl, style=STYLE_TEXT)
        dash.set_cell(r, 3, formula=f'COUNTIF(Input_Internal_MF!$L$2:$L${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 4, formula=f'IF($C$38=0,0,C{r}/$C$38)', style=STYLE_PCT)
        dash.set_cell(r, 5, formula=f'SUMIF(Input_Internal_MF!$L$2:$L${MAX_ROW},A{r},Input_Internal_MF!$F$2:$F${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 6, formula=f'IF($E$38=0,0,E{r}/$E$38)', style=STYLE_PCT)
        dash.set_cell(r, 7, formula=f'IF(C{r}=0,0,E{r}/C{r})', style=STYLE_INR)
        dash.set_cell(r, 8, strat, style=STYLE_TEXT_WRAP)

    dash.set_cell(38, 1, "Total", style=STYLE_TOTAL_LABEL)
    dash.set_cell(38, 2, "100% Tracked Base", style=STYLE_TOTAL_LABEL)
    dash.set_cell(38, 3, formula="SUM(C35:C37)", style=STYLE_TOTAL_INT)
    dash.set_cell(38, 4, formula="SUM(D35:D37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 5, formula="SUM(E35:E37)", style=STYLE_TOTAL_INR)
    dash.set_cell(38, 6, formula="SUM(F35:F37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 7, formula="IF(C38=0,0,E38/C38)", style=STYLE_TOTAL_INR)
    dash.set_cell(38, 8, "Target Class-A First", style=STYLE_TOTAL_LABEL)

    # Chart 3: ABC Horizontal Bar (Rows 40-54 -> 0-based 39..54)
    dash.add_chart(
        ChartSpec(
            title="ABC Analysis: External MF AUM Capture Potential (INR)",
            sheet_name="Dashboard",
            cat_range="$B$35:$B$37",
            val_series=[("External AUM (INR)", "$E$35:$E$37")],
            from_col=0, from_row=39, to_col=8, to_row=54, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        56,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Wallet-Share Leakage",
                '="Existing clients hold " & TEXT(G14,"0.0%") & " of their mutual fund wealth externally (INR " & TEXT(E14,"#,##0") & " vs INR " & TEXT(D14,"#,##0") & " internal). This is warm, zero-CAC AUM."',
                False,
            ),
            (
                "Priority Consolidation Pool",
                '="" & C14 & " families hold >60% externally, representing INR " & TEXT(H14,"#,##0") & " in high-propensity switch-in potential."',
                False,
            ),
            (
                "ABC Whale Concentration",
                '="Just " & C35 & " Class-A families (" & TEXT(D35,"0.0%") & " of tracked clients) hold " & TEXT(F35,"0.0%") & " of all external AUM (avg INR " & TEXT(G35,"#,##0") & "/family)."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Launch a 30-day CAS Consolidation Sprint led by " & INDEX($A$11:$A$13,MATCH(MAX($H$11:$H$13),$H$11:$H$13,0)) & " (INR " & TEXT(MAX($H$11:$H$13),"#,##0") & " priority pool) pitching unified Investwell reporting + exit-load-free switch-ins."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Tracked CAS Families", f'COUNTIF(Input_Internal_MF!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms 100% of internal MF clients map to Dashboard."),
            ("Internal MF AUM (INR)", f"SUM(Input_Internal_MF!$E$2:$E${MAX_ROW})", "D14", STYLE_INR, "Confirms Internal AUM matches raw Investwell export."),
            ("External CAS AUM (INR)", f"SUM(Input_External_CAS!$D$2:$D${MAX_ROW})", "E14", STYLE_INR, "Confirms Dashboard External AUM ties out to raw CAS file."),
        ],
    )
    return wb.save(out_path)


def build_04_cross_sell_matrix(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-04",
        "Cross-Sell Product Gap Matrix (MF, Insurance & Corporate FDs)",
        "Maps family-head PANs across Mutual Fund, Insurance, and Corporate FD registers to identify under-insured households, measure multi-product depth, and prioritize SIP-Only warm leads.",
        [
            "Input_Insurance_Register (Policy_ID, PAN_Masked, Insurer, Policy_Type, Annual_Premium_INR)",
            "Input_Corporate_FD_Register (FD_ID, PAN_Masked, FD_Issuer, FD_Amount_INR)",
            "Input_MF_Families (Client_ID, PAN_Masked, Family_Head, RM_Name, Client_Tier, Monthly_SIP_INR, MF_AUM_INR + Cross-Sell Gap helpers)",
        ],
        [
            "Multi-Tab PAN Reconciliation (COUNTIF)",
            "COUNTIFS/SUMIFS/AVERAGEIFS",
            "Nested IF + AND Logic",
            "Products-Per-Family Depth KPI",
            "TODAY()",
            "TEXT() Dynamic Insights",
            "Data Reconciliation",
            "Conditional Formatting",
            "3 Native Charts (Column, Doughnut, Horizontal Bar)",
        ],
        "Slide 1: Present the Coverage Split Doughnut Chart to show how many MF families lack protection (Insurance) or fixed-income stability (Corporate FDs). Slide 2: Use the Horizontal Bar Chart of MF AUM by Product Gap to focus RMs on high-AUM SIP-Only families first.",
    )

    sh_ins = wb.add_sheet("Input_Insurance_Register", freeze_row=1)
    sh_ins.write_table(
        1,
        ["Policy_ID", "PAN_Masked", "Insurer", "Policy_Type", "Annual_Premium_INR"],
        records["04_insurance_register"],
        col_styles={"Annual_Premium_INR": STYLE_INR},
    )

    sh_fd = wb.add_sheet("Input_Corporate_FD_Register", freeze_row=1)
    sh_fd.write_table(
        1,
        ["FD_ID", "PAN_Masked", "FD_Issuer", "FD_Amount_INR"],
        records["04_corporate_fd_register"],
        col_styles={"FD_Amount_INR": STYLE_INR},
    )

    sh_mf = wb.add_sheet("Input_MF_Families", freeze_row=1)
    sh_mf.write_table(
        1,
        ["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Client_Tier", "Monthly_SIP_INR", "MF_AUM_INR"],
        records["04_mf_sip_families"],
        col_styles={"Monthly_SIP_INR": STYLE_INR, "MF_AUM_INR": STYLE_INR},
        extra_formula_cols=[
            ("Has_Insurance", lambda r: f'IF(B{r}="","",IF(COUNTIF(Input_Insurance_Register!$B$2:$B${MAX_ROW},B{r})>0,"Yes","No"))', STYLE_TEXT),
            ("Has_Corp_FD", lambda r: f'IF(B{r}="","",IF(COUNTIF(Input_Corporate_FD_Register!$B$2:$B${MAX_ROW},B{r})>0,"Yes","No"))', STYLE_TEXT),
            ("Cross_Sell_Gap", lambda r: f'IF(B{r}="","",IF(AND(H{r}="No",I{r}="No"),"SIP-Only (Needs Ins + FD)",IF(H{r}="No","Missing Insurance",IF(I{r}="No","Missing Corporate FD","Fully Covered"))))', STYLE_TEXT),
            ("Products_Held", lambda r: f'IF(B{r}="","",1+IF(H{r}="Yes",1,0)+IF(I{r}="Yes",1,0))', STYLE_INT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_mf.cond_formats = [
        CondFormatRule("J2:J500", "containsText", "SIP-Only", DXF_RED),
        CondFormatRule("J2:J500", "containsText", "Missing", DXF_AMBER),
        CondFormatRule("J2:J500", "containsText", "Fully Covered", DXF_GREEN),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [25, 16, 15, 15, 18, 17, 17, 18])
    dash.write_exec_banner(
        "SFS-MIS-04 | Cross-Sell Product Gap Matrix Executive Dashboard",
        "Business Goal: Increase revenue per family & client stickiness by cross-selling Insurance and Corporate FDs to single-product MF households.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TOTAL MF FAMILIES", "B14", STYLE_KPI_VAL_INT, "Active mutual fund families audited across Insurance & Corporate FD books."),
            ("INSURANCE PENETRATION %", "G14", STYLE_KPI_VAL_PCT, "Share of MF families holding at least one Term/Health policy with Suvidha."),
            ("SIP-ONLY HOT LEADS", "F14", STYLE_KPI_VAL_INT, "Single-product MF families lacking BOTH Insurance & FD — highest churn risk."),
            ("AVG PRODUCTS / FAMILY", "H14", STYLE_KPI_VAL_DEC, "Product depth out of 3.0 max (MF + Ins + FD); 2.0+ drives strong retention."),
        ],
    )

    # Table 1: RM Cross-Sell Gap Matrix (Rows 9-14)
    dash.write_section_bar(9, "1. RM CROSS-SELL PENETRATION & WARM LEAD PIPELINE", max_col=8)
    headers = [
        "RM_Name", "Total_MF_Families", "Has_Insurance", "Has_Corp_FD",
        "Missing_Insurance", "SIP_Only_Hot_Leads", "Insurance_Penetration_%", "Avg_Products_Per_Family",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_MF_Families!$D$2:$D${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_MF_Families!$D$2:$D${MAX_ROW},A{idx},Input_MF_Families!$H$2:$H${MAX_ROW},"Yes")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'COUNTIFS(Input_MF_Families!$D$2:$D${MAX_ROW},A{idx},Input_MF_Families!$I$2:$I${MAX_ROW},"Yes")', style=STYLE_INT)
        dash.set_cell(idx, 5, formula=f'COUNTIFS(Input_MF_Families!$D$2:$D${MAX_ROW},A{idx},Input_MF_Families!$H$2:$H${MAX_ROW},"No")', style=STYLE_INT)
        dash.set_cell(idx, 6, formula=f'COUNTIFS(Input_MF_Families!$D$2:$D${MAX_ROW},A{idx},Input_MF_Families!$J$2:$J${MAX_ROW},"SIP-Only (Needs Ins + FD)")', style=STYLE_INT)
        dash.set_cell(idx, 7, formula=f'IF(B{idx}=0,0,C{idx}/B{idx})', style=STYLE_PCT)
        dash.set_cell(idx, 8, formula=f'IFERROR(AVERAGEIFS(Input_MF_Families!$K$2:$K${MAX_ROW},Input_MF_Families!$D$2:$D${MAX_ROW},A{idx},Input_MF_Families!$K$2:$K${MAX_ROW},">0"),0)', style=STYLE_DEC)

    dash.set_cell(14, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    for col_i in range(2, 7):
        col_l = col_letter(col_i)
        dash.set_cell(14, col_i, formula=f"SUM({col_l}11:{col_l}13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 7, formula="IF(B14=0,0,C14/B14)", style=STYLE_TOTAL_PCT)
    dash.set_cell(14, 8, formula=f'IFERROR(AVERAGEIF(Input_MF_Families!$K$2:$K${MAX_ROW},">0"),0)', style=STYLE_TOTAL_DEC)

    dash.cond_formats = [CondFormatRule("G11:G13", "lessThan", "0.5", DXF_AMBER)]

    # Charts 1 & 2 (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="Cross-Sell Warm Leads by RM (Missing Ins vs SIP-Only)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Missing Insurance", "$E$11:$E$13"), ("SIP-Only Hot Leads", "$F$11:$F$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Client Base by Product Coverage Segment",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$38",
            val_series=[("Families", "$B$35:$B$38")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="doughnut",
        )
    )

    # Table 2: Product Coverage & Gap Segmentation (Rows 33-39)
    dash.write_section_bar(33, "2. PRODUCT COVERAGE SEGMENTATION & AUM EXPOSURE", max_col=8)
    seg_headers = ["Cross_Sell_Segment", "Families_Count", "Share_%", "Total_MF_AUM_INR", "AUM_Share_%", "Avg_Monthly_SIP_INR", "Priority_Level", "Pitch_Recommendation"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(seg_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    segs = [
        ("SIP-Only (Needs Ins + FD)", "P1 - Urgent", "Bundle Term/Health audit + AAA Corporate FD ladder"),
        ("Missing Insurance", "P2 - High", "Pitch Term Life / Health Floater at next SIP review"),
        ("Missing Corporate FD", "P3 - Medium", "Pitch Bajaj/Shriram FD for debt allocation stability"),
        ("Fully Covered", "Retain", "Focus on AUM top-ups & referral generation"),
    ]
    for offset, (seg_name, prio, pitch) in enumerate(segs):
        r = 35 + offset
        dash.row_heights[r] = 34
        dash.set_cell(r, 1, seg_name, style=STYLE_TEXT)
        dash.set_cell(r, 2, formula=f'COUNTIF(Input_MF_Families!$J$2:$J${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 3, formula=f'IF($B$39=0,0,B{r}/$B$39)', style=STYLE_PCT)
        dash.set_cell(r, 4, formula=f'SUMIF(Input_MF_Families!$J$2:$J${MAX_ROW},A{r},Input_MF_Families!$G$2:$G${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 5, formula=f'IF($D$39=0,0,D{r}/$D$39)', style=STYLE_PCT)
        dash.set_cell(r, 6, formula=f'IFERROR(AVERAGEIF(Input_MF_Families!$J$2:$J${MAX_ROW},A{r},Input_MF_Families!$F$2:$F${MAX_ROW}),0)', style=STYLE_INR)
        dash.set_cell(r, 7, prio, style=STYLE_TEXT)
        dash.set_cell(r, 8, pitch, style=STYLE_TEXT_WRAP)

    dash.set_cell(39, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(39, 2, formula="SUM(B35:B38)", style=STYLE_TOTAL_INT)
    dash.set_cell(39, 3, formula="SUM(C35:C38)", style=STYLE_TOTAL_PCT)
    dash.set_cell(39, 4, formula="SUM(D35:D38)", style=STYLE_TOTAL_INR)
    dash.set_cell(39, 5, formula="SUM(E35:E38)", style=STYLE_TOTAL_PCT)
    dash.set_cell(39, 6, formula=f'IFERROR(AVERAGE(Input_MF_Families!$F$2:$F${MAX_ROW}),0)', style=STYLE_TOTAL_INR)
    dash.set_cell(39, 7, "3-Product Goal", style=STYLE_TOTAL_LABEL)
    dash.set_cell(39, 8, "Deepen Wallet & Stickiness", style=STYLE_TOTAL_LABEL)

    dash.cond_formats.append(CondFormatRule("G35:G38", "containsText", "P1", DXF_RED))
    dash.cond_formats.append(CondFormatRule("G35:G38", "containsText", "P2", DXF_AMBER))
    dash.cond_formats.append(CondFormatRule("G35:G38", "containsText", "Retain", DXF_GREEN))

    # Chart 3: Horizontal Bar of MF AUM by Coverage Segment (Rows 41-55 -> 0-based 40..55)
    dash.add_chart(
        ChartSpec(
            title="MF AUM Exposure by Cross-Sell Coverage Segment (INR)",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$38",
            val_series=[("MF AUM (INR)", "$D$35:$D$38")],
            from_col=0, from_row=40, to_col=8, to_row=55, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        57,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Insurance Protection Gap",
                '="Only " & TEXT(G14,"0.0%") & " of MF families hold Insurance with Suvidha, leaving " & E14 & " families exposed to protection gaps and competitor cross-sell."',
                False,
            ),
            (
                "Single-Product Churn Risk",
                '="" & B35 & " SIP-Only families (" & TEXT(C35,"0.0%") & " of base) hold INR " & TEXT(D35,"#,##0") & " in MF AUM with zero Insurance or FD stickiness."',
                False,
            ),
            (
                "Multi-Product Depth",
                '="Average product depth is " & TEXT(H14,"0.0") & " products/family (target >= 2.2). Only " & B38 & " families (" & TEXT(C38,"0.0%") & ") are Fully Covered across all 3 lines."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Run a quarterly Protection & Fixed-Income Review starting with the " & B35 & " SIP-Only families (avg SIP INR " & TEXT(F35,"#,##0") & "/mo) to unlock warm commission revenue without new client acquisition cost."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total MF Families (RM Table)", f'COUNTIF(Input_MF_Families!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms all MF families reconcile across RMs."),
            ("Total MF Families (Segment Table)", "B14", "B39", STYLE_INT, "Confirms all 4 cross-sell segments partition 100% of families."),
            ("Total MF AUM Tie-Out (INR)", f"SUM(Input_MF_Families!$G$2:$G${MAX_ROW})", "D39", STYLE_INR, "Confirms segment AUM sums exactly to raw MF book."),
        ],
    )
    return wb.save(out_path)


def build_05_app_adoption(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-05",
        "Investwell Client App Adoption & Self-Service Dashboard",
        "Compares Investwell client app activation against inbound statement/valuation calls to quantify RM admin hours lost to manual servicing and pinpoint high-frequency inactive callers (>=3 requests/quarter) for guided onboarding.",
        [
            "Input_Service_Requests (Client_ID, RM_Name, Primary_Request_Type, Quarterly_Requests, Avg_Handling_Mins + Total_RM_Mins)",
            "Input_App_Usage (Client_ID, Family_Head, RM_Name, App_Status, Last_Login_Date, Monthly_Logins + SUMIF & Onboarding Priority)",
        ],
        [
            "SUMIF/SUMIFS",
            "COUNTIF/COUNTIFS",
            "SUMPRODUCT (Total RM Hours Audit)",
            "IF/AND Priority Tagging",
            "TODAY()",
            "TEXT() Dynamic Commentary",
            "Data Reconciliation",
            "Conditional Formatting",
            "3 Native Charts (Column, Pie, Horizontal Bar)",
        ],
        "Slide 1: Show Recoverable RM Hours KPI + Pie Chart of App Status Mix to quantify the operational ROI of digital onboarding. Slide 2: Present the Horizontal Bar Chart of Manual Requests by App Status proving that Inactive/Not Installed users drive disproportionate servicing load.",
    )

    sh_req = wb.add_sheet("Input_Service_Requests", freeze_row=1)
    sh_req.write_table(
        1,
        ["Client_ID", "RM_Name", "Primary_Request_Type", "Quarterly_Requests", "Avg_Handling_Mins"],
        records["05_inbound_service_requests"],
        col_styles={"Quarterly_Requests": STYLE_INT, "Avg_Handling_Mins": STYLE_INT},
        extra_formula_cols=[
            ("Total_RM_Mins", lambda r: f'IF(A{r}="","",D{r}*E{r})', STYLE_INT),
        ],
        formula_fill_to_row=MAX_ROW,
    )

    sh_app = wb.add_sheet("Input_App_Usage", freeze_row=1)
    sh_app.write_table(
        1,
        ["Client_ID", "Family_Head", "RM_Name", "App_Status", "Last_Login_Date", "Monthly_Logins"],
        records["05_app_usage_log"],
        col_styles={"Monthly_Logins": STYLE_INT},
        date_cols={"Last_Login_Date"},
        extra_formula_cols=[
            ("Quarterly_Requests", lambda r: f'IF(A{r}="","",SUMIF(Input_Service_Requests!$A$2:$A${MAX_ROW},A{r},Input_Service_Requests!$D$2:$D${MAX_ROW}))', STYLE_INT),
            ("RM_Mins_Spent", lambda r: f'IF(A{r}="","",SUMIF(Input_Service_Requests!$A$2:$A${MAX_ROW},A{r},Input_Service_Requests!$F$2:$F${MAX_ROW}))', STYLE_INT),
            ("Onboarding_Priority", lambda r: f'IF(A{r}="","",IF(AND(D{r}<>"Active",G{r}>=3),"High - Onboard Now",IF(D{r}<>"Active","Inactive","Self-Service Active")))', STYLE_TEXT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_app.cond_formats = [
        CondFormatRule("I2:I500", "containsText", "High", DXF_RED),
        CondFormatRule("I2:I500", "containsText", "Inactive", DXF_AMBER),
        CondFormatRule("I2:I500", "containsText", "Self-Service Active", DXF_GREEN),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [22, 15, 16, 16, 18, 17, 18, 18])
    dash.write_exec_banner(
        "SFS-MIS-05 | Investwell Client App Adoption & Self-Service Dashboard",
        "Business Goal: Free up RM advisory capacity by migrating high-frequency manual statement callers (>=3 req/qtr) onto Investwell self-service.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("OVERALL APP ADOPTION %", "D14", STYLE_KPI_VAL_PCT, "Share of client base actively logging into Investwell; target benchmark is 75%."),
            ("ACTIVE APP USERS", "C14", STYLE_KPI_VAL_INT, "Self-service enabled clients pulling valuations & tax statements independently."),
            ("HIGH-FREQ INACTIVE CALLERS", "E14", STYLE_KPI_VAL_INT, "Non-active users making >=3 manual requests/qtr — top onboarding quick wins."),
            ("RECOVERABLE RM HRS / QTR", "G14", STYLE_KPI_VAL_DEC, "Admin hours spent handling manual queries from non-active app users each quarter."),
        ],
    )

    # Table 1: RM App Adoption & Admin Time Leakage (Rows 9-14)
    dash.write_section_bar(9, "1. RM DIGITAL ADOPTION RATE & RECOVERABLE ADMIN HOURS", max_col=8)
    headers = [
        "RM_Name", "Total_Clients", "Active_App_Users", "Adoption_Rate_%",
        "High_Freq_Inactive", "Manual_Requests_Qtr", "RM_Hours_Recoverable", "Gap_to_75%_Target",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_App_Usage!$C$2:$C${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_App_Usage!$C$2:$C${MAX_ROW},A{idx},Input_App_Usage!$D$2:$D${MAX_ROW},"Active")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'IF(B{idx}=0,0,C{idx}/B{idx})', style=STYLE_PCT)
        dash.set_cell(idx, 5, formula=f'COUNTIFS(Input_App_Usage!$C$2:$C${MAX_ROW},A{idx},Input_App_Usage!$I$2:$I${MAX_ROW},"High - Onboard Now")', style=STYLE_INT)
        dash.set_cell(idx, 6, formula=f'SUMIF(Input_App_Usage!$C$2:$C${MAX_ROW},A{idx},Input_App_Usage!$G$2:$G${MAX_ROW})', style=STYLE_INT)
        dash.set_cell(idx, 7, formula=f'SUMIFS(Input_App_Usage!$H$2:$H${MAX_ROW},Input_App_Usage!$C$2:$C${MAX_ROW},A{idx},Input_App_Usage!$D$2:$D${MAX_ROW},"<>Active")/60', style=STYLE_DEC)
        dash.set_cell(idx, 8, formula=f"MAX(0,0.75-D{idx})", style=STYLE_PCT)

    dash.set_cell(14, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(14, 2, formula="SUM(B11:B13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 3, formula="SUM(C11:C13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 4, formula="IF(B14=0,0,C14/B14)", style=STYLE_TOTAL_PCT)
    dash.set_cell(14, 5, formula="SUM(E11:E13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 6, formula="SUM(F11:F13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 7, formula="SUM(G11:G13)", style=STYLE_TOTAL_DEC)
    dash.set_cell(14, 8, formula="MAX(0,0.75-D14)", style=STYLE_TOTAL_PCT)

    dash.cond_formats = [CondFormatRule("D11:D13", "lessThan", "0.6", DXF_AMBER)]

    # Charts 1 & 2 (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="Active App Users vs High-Freq Inactive Callers by RM",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Active App Users", "$C$11:$C$13"), ("High-Freq Inactive", "$E$11:$E$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Client Base by App Activation Status",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$37",
            val_series=[("Clients", "$B$35:$B$37")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="pie",
        )
    )

    # Table 2: App Status & Service Load Breakdown (Rows 33-38)
    dash.write_section_bar(33, "2. APP ACTIVATION STATUS VS MANUAL SERVICE WORKLOAD", max_col=8)
    st_headers = ["App_Status", "Clients_Count", "Client_Share_%", "Manual_Requests_Qtr", "Request_Share_%", "Total_RM_Hours", "Avg_Req_Per_Client", "Digital_Action_Plan"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(st_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    statuses = [
        ("Active", "Maintain engagement; send quarterly portfolio insights in-app"),
        ("Inactive", "Re-activate via password reset & 2-min WhatsApp video guide"),
        ("Not Installed", "Assisted 5-min install during next client call or office visit"),
    ]
    for offset, (st_name, plan) in enumerate(statuses):
        r = 35 + offset
        dash.row_heights[r] = 34
        dash.set_cell(r, 1, st_name, style=STYLE_TEXT)
        dash.set_cell(r, 2, formula=f'COUNTIF(Input_App_Usage!$D$2:$D${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 3, formula=f'IF($B$38=0,0,B{r}/$B$38)', style=STYLE_PCT)
        dash.set_cell(r, 4, formula=f'SUMIF(Input_App_Usage!$D$2:$D${MAX_ROW},A{r},Input_App_Usage!$G$2:$G${MAX_ROW})', style=STYLE_INT)
        dash.set_cell(r, 5, formula=f'IF($D$38=0,0,D{r}/$D$38)', style=STYLE_PCT)
        dash.set_cell(r, 6, formula=f'SUMIF(Input_App_Usage!$D$2:$D${MAX_ROW},A{r},Input_App_Usage!$H$2:$H${MAX_ROW})/60', style=STYLE_DEC)
        dash.set_cell(r, 7, formula=f'IF(B{r}=0,0,D{r}/B{r})', style=STYLE_DEC)
        dash.set_cell(r, 8, plan, style=STYLE_TEXT_WRAP)

    dash.set_cell(38, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(38, 2, formula="SUM(B35:B37)", style=STYLE_TOTAL_INT)
    dash.set_cell(38, 3, formula="SUM(C35:C37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 4, formula="SUM(D35:D37)", style=STYLE_TOTAL_INT)
    dash.set_cell(38, 5, formula="SUM(E35:E37)", style=STYLE_TOTAL_PCT)
    dash.set_cell(38, 6, formula="SUM(F35:F37)", style=STYLE_TOTAL_DEC)
    dash.set_cell(38, 7, formula="IF(B38=0,0,D38/B38)", style=STYLE_TOTAL_DEC)
    dash.set_cell(38, 8, "Drive 75%+ Self-Service", style=STYLE_TOTAL_LABEL)

    # Chart 3: Horizontal Bar of Manual Requests by App Status (Rows 40-54 -> 0-based 39..54)
    dash.add_chart(
        ChartSpec(
            title="Quarterly Manual Service Requests by App Status",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$37",
            val_series=[("Quarterly Requests", "$D$35:$D$37")],
            from_col=0, from_row=39, to_col=8, to_row=54, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        56,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Digital Adoption Gap",
                '="Current Investwell app adoption is " & TEXT(D14,"0.0%") & " (" & C14 & " of " & B14 & " clients), leaving a " & TEXT(H14,"0.0%") & " gap to the 75% self-service benchmark."',
                False,
            ),
            (
                "RM Admin Leakage",
                '="Non-active clients (Inactive + Not Installed) generate " & TEXT((D36+D37)/IF(D38=0,1,D38),"0.0%") & " of all manual statement requests, consuming " & TEXT(G14,"0.0") & " recoverable RM hours/quarter."',
                False,
            ),
            (
                "Quick-Win Cohort",
                '="" & TEXT(E14,"#,##0") & " high-frequency inactive callers (>=3 requests/qtr) are the highest-leverage onboarding cohort — converting them immediately cuts inbound desk noise."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Mandate a 5-minute Investwell app setup whenever any of the " & TEXT(E14,"#,##0") & " high-frequency inactive callers requests a Capital Gain or Valuation PDF — prioritize " & INDEX($A$11:$A$13,MATCH(MAX($E$11:$E$13),$E$11:$E$13,0)) & "\'s book (" & MAX($E$11:$E$13) & " callers)."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total Client Base", f'COUNTIF(Input_App_Usage!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms 100% of app usage records appear on Dashboard."),
            ("Total Quarterly Requests", f"SUM(Input_Service_Requests!$D$2:$D${MAX_ROW})", "F14", STYLE_INT, "Confirms RM request totals match raw service ticket log."),
            ("Total RM Servicing Hours (SUMPRODUCT)", f"SUMPRODUCT(Input_Service_Requests!$D$2:$D${MAX_ROW},Input_Service_Requests!$E$2:$E${MAX_ROW})/60", "F38", STYLE_DEC, "Uses SUMPRODUCT to audit total servicing hours end-to-end."),
        ],
    )
    return wb.save(out_path)


def build_06_renewal_calendar(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-06",
        "30/60/90-Day Renewal, Maturity & Idle-Cash Calendar",
        "Automated rolling cashflow calendar powered by TODAY() to bucket upcoming FD maturities, insurance renewals, and redemption/dividend idle cash into Overdue, 0-30, 31-60, 61-90, and 90+ day action windows.",
        [
            "Input_Calendar (Event_ID, Client_ID, Family_Head, RM_Name, Event_Type, Product_Provider, Amount_INR, Due_Date, Followup_Status + TODAY() horizon helpers)",
        ],
        [
            "TODAY() Dynamic Date Arithmetic",
            "Nested IF Horizon Bucketing",
            "COUNTIF/COUNTIFS",
            "SUMIF/SUMIFS",
            "TEXT() Dynamic Insights",
            "Data Reconciliation",
            "Conditional Formatting",
            "AutoFilter (PivotTable-Ready)",
            "3 Native Charts (Column, Line, Horizontal Bar)",
        ],
        "Slide 1: Show Urgent 0-30d + Overdue Pipeline KPI and the Cashflow Line Chart to highlight near-term maturity waves before funds leave Suvidha. Slide 2: Use the RM Ownership Horizontal Bar Chart to assign weekly renewal follow-up accountability.",
    )

    sh_cal = wb.add_sheet("Input_Calendar", freeze_row=1)
    sh_cal.write_table(
        1,
        ["Event_ID", "Client_ID", "Family_Head", "RM_Name", "Event_Type", "Product_Provider", "Amount_INR", "Due_Date", "Followup_Status"],
        records["06_renewal_maturity_calendar"],
        col_styles={"Amount_INR": STYLE_INR},
        date_cols={"Due_Date"},
        extra_formula_cols=[
            ("Days_Remaining", lambda r: f'IF(H{r}="","",H{r}-TODAY())', STYLE_INT),
            ("Horizon_Bucket", lambda r: f'IF(J{r}="","",IF(J{r}<0,"Overdue",IF(J{r}<=30,"0-30 Days",IF(J{r}<=60,"31-60 Days",IF(J{r}<=90,"61-90 Days","90+ Days")))))', STYLE_TEXT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_cal.cond_formats = [
        CondFormatRule("K2:K500", "containsText", "Overdue", DXF_RED),
        CondFormatRule("K2:K500", "containsText", "0-30 Days", DXF_AMBER),
        CondFormatRule("K2:K500", "containsText", "31-60 Days", DXF_GREEN),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [22, 14, 15, 17, 16, 16, 20, 16])
    dash.write_exec_banner(
        "SFS-MIS-06 | 30/60/90-Day Renewal, Maturity & Idle-Cash Calendar",
        "Business Goal: Retain maturing FD/Insurance/Idle-Cash inflows proactively via live TODAY() horizon buckets before funds leak to banks.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TOTAL TRACKED PIPELINE", "G16", STYLE_KPI_VAL_INR, "Combined INR value of upcoming FD maturities, insurance renewals & idle cash."),
            ("URGENT <=30D + OVERDUE", "G11+G12", STYLE_KPI_VAL_INR, "Immediate cashflow maturing within 30 days or already overdue — act this week."),
            ("OVERDUE EVENTS", "B11", STYLE_KPI_VAL_INT, "Past-due renewals or maturities requiring immediate RM escalation."),
            ("PENDING FOLLOW-UPS", "F16", STYLE_KPI_VAL_INT, "Open events with Followup_Status = 'Pending' across all horizons."),
        ],
    )

    # Table 1: Rolling 30/60/90-Day Horizon Breakdown (Rows 9-16)
    dash.write_section_bar(9, "1. ROLLING 30/60/90-DAY CASHFLOW & RENEWAL HORIZON MATRIX", max_col=8)
    headers = [
        "Horizon_Bucket", "Total_Events", "FD_Maturities", "Insurance_Renewals",
        "Idle_Cash_Events", "Pending_Followups", "Total_Amount_INR", "Share_of_Value_%",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    buckets = ["Overdue", "0-30 Days", "31-60 Days", "61-90 Days", "90+ Days"]
    for idx, bkt in enumerate(buckets, start=11):
        dash.set_cell(idx, 1, bkt, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_Calendar!$K$2:$K${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_Calendar!$K$2:$K${MAX_ROW},A{idx},Input_Calendar!$E$2:$E${MAX_ROW},"FD Maturity")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'COUNTIFS(Input_Calendar!$K$2:$K${MAX_ROW},A{idx},Input_Calendar!$E$2:$E${MAX_ROW},"Insurance Renewal")', style=STYLE_INT)
        dash.set_cell(idx, 5, formula=f'COUNTIFS(Input_Calendar!$K$2:$K${MAX_ROW},A{idx},Input_Calendar!$E$2:$E${MAX_ROW},"Redemption / Dividend Idle Cash")', style=STYLE_INT)
        dash.set_cell(idx, 6, formula=f'COUNTIFS(Input_Calendar!$K$2:$K${MAX_ROW},A{idx},Input_Calendar!$I$2:$I${MAX_ROW},"Pending")', style=STYLE_INT)
        dash.set_cell(idx, 7, formula=f'SUMIF(Input_Calendar!$K$2:$K${MAX_ROW},A{idx},Input_Calendar!$G$2:$G${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(idx, 8, formula=f"IF($G$16=0,0,G{idx}/$G$16)", style=STYLE_PCT)

    dash.set_cell(16, 1, "Total", style=STYLE_TOTAL_LABEL)
    for col_i in range(2, 7):
        col_l = col_letter(col_i)
        dash.set_cell(16, col_i, formula=f"SUM({col_l}11:{col_l}15)", style=STYLE_TOTAL_INT)
    dash.set_cell(16, 7, formula="SUM(G11:G15)", style=STYLE_TOTAL_INR)
    dash.set_cell(16, 8, formula="SUM(H11:H15)", style=STYLE_TOTAL_PCT)

    dash.cond_formats = [
        CondFormatRule("A11:A15", "containsText", "Overdue", DXF_RED),
        CondFormatRule("A11:A15", "containsText", "0-30", DXF_AMBER),
    ]

    # Charts 1 & 2 (Rows 18-33 -> 0-based 17..33)
    dash.add_chart(
        ChartSpec(
            title="Upcoming Events by Horizon Bucket (Product Mix)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$15",
            val_series=[("FD Maturities", "$C$11:$C$15"), ("Insurance Renewals", "$D$11:$D$15"), ("Idle Cash", "$E$11:$E$15")],
            from_col=0, from_row=17, to_col=4, to_row=33, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Cashflow Value Wave Across Horizon Buckets (INR)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$15",
            val_series=[("Maturity / Cashflow INR", "$G$11:$G$15")],
            from_col=4, from_row=17, to_col=8, to_row=33, chart_type="line",
        )
    )

    # Table 2: RM Renewal Ownership Breakdown (Rows 35-40)
    dash.write_section_bar(35, "2. RM RENEWAL & REINVESTMENT OWNERSHIP SCORECARD", max_col=8)
    rm_headers = ["RM_Name", "Total_Events", "Urgent_<=30d_Events", "Pending_Followups", "Completed_Events", "Completion_Rate_%", "Total_Pipeline_INR", "Urgent_<=30d_INR"]
    dash.row_heights[36] = 26
    for c_idx, h in enumerate(rm_headers, start=1):
        dash.set_cell(36, c_idx, h, style=STYLE_HEADER)

    for offset, rm in enumerate(RM_NAMES):
        r = 37 + offset
        dash.set_cell(r, 1, rm, style=STYLE_TEXT)
        dash.set_cell(r, 2, formula=f'COUNTIF(Input_Calendar!$D$2:$D${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 3, formula=f'COUNTIFS(Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$K$2:$K${MAX_ROW},"Overdue")+COUNTIFS(Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$K$2:$K${MAX_ROW},"0-30 Days")', style=STYLE_INT)
        dash.set_cell(r, 4, formula=f'COUNTIFS(Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$I$2:$I${MAX_ROW},"Pending")', style=STYLE_INT)
        dash.set_cell(r, 5, formula=f'COUNTIFS(Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$I$2:$I${MAX_ROW},"Renewed / Reinvested")', style=STYLE_INT)
        dash.set_cell(r, 6, formula=f"IF(B{r}=0,0,E{r}/B{r})", style=STYLE_PCT)
        dash.set_cell(r, 7, formula=f'SUMIF(Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$G$2:$G${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 8, formula=f'SUMIFS(Input_Calendar!$G$2:$G${MAX_ROW},Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$K$2:$K${MAX_ROW},"Overdue")+SUMIFS(Input_Calendar!$G$2:$G${MAX_ROW},Input_Calendar!$D$2:$D${MAX_ROW},A{r},Input_Calendar!$K$2:$K${MAX_ROW},"0-30 Days")', style=STYLE_INR)

    dash.set_cell(40, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    for col_i in range(2, 6):
        col_l = col_letter(col_i)
        dash.set_cell(40, col_i, formula=f"SUM({col_l}37:{col_l}39)", style=STYLE_TOTAL_INT)
    dash.set_cell(40, 6, formula="IF(B40=0,0,E40/B40)", style=STYLE_TOTAL_PCT)
    dash.set_cell(40, 7, formula="SUM(G37:G39)", style=STYLE_TOTAL_INR)
    dash.set_cell(40, 8, formula="SUM(H37:H39)", style=STYLE_TOTAL_INR)

    # Chart 3: Horizontal Bar of Urgent vs Total Pipeline by RM (Rows 42-56 -> 0-based 41..56)
    dash.add_chart(
        ChartSpec(
            title="RM Renewal Pipeline: Urgent (<=30d) vs Total Value (INR)",
            sheet_name="Dashboard",
            cat_range="$A$37:$A$39",
            val_series=[("Total Pipeline INR", "$G$37:$G$39"), ("Urgent <=30d INR", "$H$37:$H$39")],
            from_col=0, from_row=41, to_col=8, to_row=56, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        58,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Immediate Cashflow Wave",
                '="INR " & TEXT(G11+G12,"#,##0") & " (" & TEXT(H11+H12,"0.0%") & " of total pipeline) falls in Overdue or 0-30 Days — proactive outreach is critical to prevent outflows to savings accounts."',
                False,
            ),
            (
                "Overdue Escalation Alert",
                '="" & B11 & " events are currently Overdue (INR " & TEXT(G11,"#,##0") & ") and " & F16 & " total events remain Pending follow-up."',
                False,
            ),
            (
                "RM Reinvestment Focus",
                '="" & INDEX($A$37:$A$39,MATCH(MAX($H$37:$H$39),$H$37:$H$39,0)) & " holds the largest urgent <=30-day cashflow book at INR " & TEXT(MAX($H$37:$H$39),"#,##0") & "."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Hold a weekly Monday morning renewal huddle to close all " & TEXT(B11+B12,"#,##0") & " Overdue + 0-30d items; pitch FD rollovers or Liquid-to-Equity STP for idle cash before due dates."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total Calendar Events", f'COUNTIF(Input_Calendar!$A$2:$A${MAX_ROW},"<>")', "B16", STYLE_INT, "Confirms 100% of calendar events map into horizon buckets."),
            ("Total Pipeline Value (INR)", f"SUM(Input_Calendar!$G$2:$G${MAX_ROW})", "G16", STYLE_INR, "Confirms horizon value matches raw calendar export."),
            ("RM Ownership Tie-Out (INR)", "G16", "G40", STYLE_INR, "Confirms RM scorecard total equals Horizon table total."),
        ],
    )
    return wb.save(out_path)


def build_07_lead_funnel_kyc(records: Dict[str, List[Dict[str, Any]]], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _add_readme_sheet(
        wb,
        "SFS-MIS-07",
        "RM Lead-to-AUM Funnel & KYC Turnaround Scorecard",
        "Tracks CRM lead stages, RM conversion efficiency, closed AUM won, and KYC/NACH turnaround days (flagging SLA breaches > 5 days) to unblock revenue stuck in onboarding.",
        [
            "Input_Leads (Lead_ID, Prospect_Name, RM_Name, Lead_Source, Current_Stage, Proposal_Date, KYC_Approved_Date, Closed_Date, Expected_AUM_INR + KYC SLA helpers)",
        ],
        [
            "COUNTIF/COUNTIFS",
            "SUMIF/SUMIFS",
            "AVERAGEIFS/AVERAGEIF",
            "Date Turnaround & SLA Breach Logic",
            "TODAY()",
            "TEXT() Dynamic Insights",
            "Data Reconciliation",
            "Conditional Formatting",
            "3 Native Charts (Column, Doughnut, Horizontal Bar)",
        ],
        "Slide 1: Show Closed AUM Won + Avg KYC Turnaround KPIs alongside the RM Lead Pipeline Column Chart. Slide 2: Present the Sales Funnel Horizontal Bar Chart to pinpoint the exact stage ('KYC / NACH Pending') delaying AUM conversion.",
    )

    sh_ld = wb.add_sheet("Input_Leads", freeze_row=1)
    sh_ld.write_table(
        1,
        ["Lead_ID", "Prospect_Name", "RM_Name", "Lead_Source", "Current_Stage", "Proposal_Date", "KYC_Approved_Date", "Closed_Date", "Expected_AUM_INR"],
        records["07_lead_funnel_kyc"],
        col_styles={"Expected_AUM_INR": STYLE_INR},
        date_cols={"Proposal_Date", "KYC_Approved_Date", "Closed_Date"},
        extra_formula_cols=[
            ("KYC_Turnaround_Days", lambda r: f'IF(OR(F{r}="",G{r}=""),"",G{r}-F{r})', STYLE_INT),
            ("KYC_SLA_Status", lambda r: f'IF(A{r}="","",IF(J{r}="",IF(E{r}="KYC / NACH Pending","Pending KYC","Not Started"),IF(J{r}>5,"SLA Breach (>5d)","Within SLA")))', STYLE_TEXT),
        ],
        formula_fill_to_row=MAX_ROW,
    )
    sh_ld.cond_formats = [
        CondFormatRule("K2:K500", "containsText", "SLA Breach", DXF_RED),
        CondFormatRule("K2:K500", "containsText", "Pending KYC", DXF_AMBER),
        CondFormatRule("K2:K500", "containsText", "Within SLA", DXF_GREEN),
    ]

    dash = wb.add_sheet("Dashboard", freeze_row=2, show_gridlines=False)
    _setup_dashboard_columns(dash, [23, 14, 15, 15, 17, 15, 17, 20])
    dash.write_exec_banner(
        "SFS-MIS-07 | RM Lead-to-AUM Funnel & KYC Turnaround Scorecard",
        "Business Goal: Accelerate new AUM conversion by tracking RM close rates and eliminating >5-day KYC/NACH onboarding bottlenecks.",
        max_col=8,
    )

    dash.write_section_bar(4, "EXECUTIVE KPI SCORECARD — WHAT EACH METRIC MEASURES", max_col=8)
    dash.write_kpi_strip(
        5,
        [
            ("TOTAL ACTIVE LEADS", "B14", STYLE_KPI_VAL_INT, "All prospects tracked in the CRM funnel from inquiry to closed AUM."),
            ("CONVERSION RATE %", "E14", STYLE_KPI_VAL_PCT, "Percentage of tracked leads converted into Invested / Closed AUM."),
            ("AVG KYC TURNAROUND (DAYS)", "F14", STYLE_KPI_VAL_DEC, "Average days from Proposal to KYC Approval; SLA target is <= 5.0 days."),
            ("CLOSED AUM WON (INR)", "H14", STYLE_KPI_VAL_INR, "New client AUM successfully onboarded and invested across the team."),
        ],
    )

    # Table 1: RM Funnel & KYC SLA Scorecard (Rows 9-14)
    dash.write_section_bar(9, "1. RM CONVERSION FUNNEL & KYC SLA SCORECARD", max_col=8)
    headers = [
        "RM_Name", "Total_Leads", "KYC_Pending", "Closed_Deals",
        "Conversion_Rate_%", "Avg_KYC_Days", "SLA_Breaches_>5d", "Closed_AUM_INR",
    ]
    dash.row_heights[10] = 26
    for c_idx, h in enumerate(headers, start=1):
        dash.set_cell(10, c_idx, h, style=STYLE_HEADER)

    for idx, rm in enumerate(RM_NAMES, start=11):
        dash.set_cell(idx, 1, rm, style=STYLE_TEXT)
        dash.set_cell(idx, 2, formula=f'COUNTIF(Input_Leads!$C$2:$C${MAX_ROW},A{idx})', style=STYLE_INT)
        dash.set_cell(idx, 3, formula=f'COUNTIFS(Input_Leads!$C$2:$C${MAX_ROW},A{idx},Input_Leads!$E$2:$E${MAX_ROW},"KYC / NACH Pending")', style=STYLE_INT)
        dash.set_cell(idx, 4, formula=f'COUNTIFS(Input_Leads!$C$2:$C${MAX_ROW},A{idx},Input_Leads!$E$2:$E${MAX_ROW},"Invested / Closed")', style=STYLE_INT)
        dash.set_cell(idx, 5, formula=f"IF(B{idx}=0,0,D{idx}/B{idx})", style=STYLE_PCT)
        dash.set_cell(idx, 6, formula=f'IFERROR(AVERAGEIFS(Input_Leads!$J$2:$J${MAX_ROW},Input_Leads!$C$2:$C${MAX_ROW},A{idx},Input_Leads!$J$2:$J${MAX_ROW},">=0"),0)', style=STYLE_DEC)
        dash.set_cell(idx, 7, formula=f'COUNTIFS(Input_Leads!$C$2:$C${MAX_ROW},A{idx},Input_Leads!$K$2:$K${MAX_ROW},"SLA Breach (>5d)")', style=STYLE_INT)
        dash.set_cell(idx, 8, formula=f'SUMIFS(Input_Leads!$I$2:$I${MAX_ROW},Input_Leads!$C$2:$C${MAX_ROW},A{idx},Input_Leads!$E$2:$E${MAX_ROW},"Invested / Closed")', style=STYLE_INR)

    dash.set_cell(14, 1, "Total / Overall", style=STYLE_TOTAL_LABEL)
    dash.set_cell(14, 2, formula="SUM(B11:B13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 3, formula="SUM(C11:C13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 4, formula="SUM(D11:D13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 5, formula="IF(B14=0,0,D14/B14)", style=STYLE_TOTAL_PCT)
    dash.set_cell(14, 6, formula=f'IFERROR(AVERAGEIF(Input_Leads!$J$2:$J${MAX_ROW},">=0"),0)', style=STYLE_TOTAL_DEC)
    dash.set_cell(14, 7, formula="SUM(G11:G13)", style=STYLE_TOTAL_INT)
    dash.set_cell(14, 8, formula="SUM(H11:H13)", style=STYLE_TOTAL_INR)

    dash.cond_formats = [
        CondFormatRule("F11:F13", "greaterThan", "5", DXF_RED),
        CondFormatRule("G11:G13", "greaterThan", "4", DXF_AMBER),
    ]

    # Charts 1 & 2 (Rows 16-31 -> 0-based 15..31)
    dash.add_chart(
        ChartSpec(
            title="RM Lead Pipeline: Total Leads vs KYC Pending vs Closed",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Total Leads", "$B$11:$B$13"), ("KYC Pending", "$C$11:$C$13"), ("Closed Deals", "$D$11:$D$13")],
            from_col=0, from_row=15, to_col=4, to_row=31, chart_type="col",
        )
    )
    dash.add_chart(
        ChartSpec(
            title="Closed AUM Won Share by RM (INR)",
            sheet_name="Dashboard",
            cat_range="$A$11:$A$13",
            val_series=[("Closed AUM Won", "$H$11:$H$13")],
            from_col=4, from_row=15, to_col=8, to_row=31, chart_type="doughnut",
        )
    )

    # Table 2: Stage-by-Stage Sales Funnel (Rows 33-40)
    dash.write_section_bar(33, "2. LEAD-TO-AUM STAGE FUNNEL & PIPELINE VALUE", max_col=8)
    st_headers = ["Current_Stage", "Lead_Count", "Lead_Share_%", "Expected_AUM_INR", "Value_Share_%", "Avg_Deal_Size_INR", "Funnel_Role", "Stage_Action_Focus"]
    dash.row_heights[34] = 26
    for c_idx, h in enumerate(st_headers, start=1):
        dash.set_cell(34, c_idx, h, style=STYLE_HEADER)

    stages = [
        ("New Lead", "Top of Funnel", "Qualify AUM potential within 24 hours"),
        ("Proposal Shared", "Mid Funnel", "Follow up on asset allocation proposal"),
        ("KYC / NACH Pending", "Bottleneck Stage", "Ops desk to clear e-KYC & NACH within 5 days"),
        ("KYC Approved", "Ready to Close", "Collect initial cheque / SIP mandate immediately"),
        ("Invested / Closed", "Revenue Won", "Onboard to Investwell app & ask for referrals"),
    ]
    for offset, (stg, role, act) in enumerate(stages):
        r = 35 + offset
        dash.row_heights[r] = 32
        dash.set_cell(r, 1, stg, style=STYLE_TEXT)
        dash.set_cell(r, 2, formula=f'COUNTIF(Input_Leads!$E$2:$E${MAX_ROW},A{r})', style=STYLE_INT)
        dash.set_cell(r, 3, formula=f'IF($B$40=0,0,B{r}/$B$40)', style=STYLE_PCT)
        dash.set_cell(r, 4, formula=f'SUMIF(Input_Leads!$E$2:$E${MAX_ROW},A{r},Input_Leads!$I$2:$I${MAX_ROW})', style=STYLE_INR)
        dash.set_cell(r, 5, formula=f'IF($D$40=0,0,D{r}/$D$40)', style=STYLE_PCT)
        dash.set_cell(r, 6, formula=f"IF(B{r}=0,0,D{r}/B{r})", style=STYLE_INR)
        dash.set_cell(r, 7, role, style=STYLE_TEXT)
        dash.set_cell(r, 8, act, style=STYLE_TEXT_WRAP)

    dash.set_cell(40, 1, "Total Pipeline", style=STYLE_TOTAL_LABEL)
    dash.set_cell(40, 2, formula="SUM(B35:B39)", style=STYLE_TOTAL_INT)
    dash.set_cell(40, 3, formula="SUM(C35:C39)", style=STYLE_TOTAL_PCT)
    dash.set_cell(40, 4, formula="SUM(D35:D39)", style=STYLE_TOTAL_INR)
    dash.set_cell(40, 5, formula="SUM(E35:E39)", style=STYLE_TOTAL_PCT)
    dash.set_cell(40, 6, formula="IF(B40=0,0,D40/B40)", style=STYLE_TOTAL_INR)
    dash.set_cell(40, 7, "End-to-End Funnel", style=STYLE_TOTAL_LABEL)
    dash.set_cell(40, 8, "Unblock KYC Stage", style=STYLE_TOTAL_LABEL)

    dash.cond_formats.append(CondFormatRule("G35:G39", "containsText", "Bottleneck", DXF_RED))
    dash.cond_formats.append(CondFormatRule("G35:G39", "containsText", "Revenue Won", DXF_GREEN))

    # Chart 3: Horizontal Bar Sales Funnel (Rows 42-56 -> 0-based 41..56)
    dash.add_chart(
        ChartSpec(
            title="Sales Funnel: Lead Count by Pipeline Stage",
            sheet_name="Dashboard",
            cat_range="$A$35:$A$39",
            val_series=[("Leads in Stage", "$B$35:$B$39")],
            from_col=0, from_row=41, to_col=8, to_row=56, chart_type="bar",
        )
    )

    last_interp = _write_interpretation_panel(
        dash,
        58,
        "3. BUSINESS INTERPRETATION & RECOMMENDED COMPANY ACTIONS (AUTO-UPDATES WITH DATA)",
        [
            (
                "Funnel Conversion Health",
                '="Team closed " & D14 & " of " & B14 & " leads (" & TEXT(E14,"0.0%") & " conversion), winning INR " & TEXT(H14,"#,##0") & " in new AUM out of INR " & TEXT(D40,"#,##0") & " total pipeline."',
                False,
            ),
            (
                "KYC SLA Bottleneck",
                '="Average KYC turnaround is " & TEXT(F14,"0.0") & " days (SLA target <=5.0 days), with " & G14 & " completed KYCs breaching the 5-day SLA."',
                False,
            ),
            (
                "Stuck Revenue in KYC",
                '="" & B37 & " prospects holding INR " & TEXT(D37,"#,##0") & " in expected AUM are currently stuck in \'KYC / NACH Pending\', plus " & B38 & " KYC-Approved prospects ready to fund."',
                False,
            ),
            (
                "Recommended Action",
                '="ACTION: Assign ops support to clear all " & B37 & " KYC/NACH Pending prospects (INR " & TEXT(D37,"#,##0") & ") and immediately close the " & B38 & " KYC-Approved leads — fastest path to new AUM without extra marketing spend."',
                True,
            ),
        ],
    )

    _write_reconciliation_block(
        dash,
        last_interp + 2,
        [
            ("Total Active Leads (RM Table)", f'COUNTIF(Input_Leads!$A$2:$A${MAX_ROW},"<>")', "B14", STYLE_INT, "Confirms 100% of CRM leads reconcile across RMs."),
            ("Total Active Leads (Stage Funnel)", "B14", "B40", STYLE_INT, "Confirms all 5 pipeline stages partition 100% of leads."),
            ("Total Pipeline Expected AUM (INR)", f"SUM(Input_Leads!$I$2:$I${MAX_ROW})", "D40", STYLE_INR, "Confirms funnel value sums exactly to raw CRM export."),
        ],
    )
    return wb.save(out_path)


def build_all_excel_templates(output_dir: Path, reference_date: date | None = None, seed: int = 42) -> Dict[str, Path]:
    """Generate all 7 live-formula Excel templates into output_dir."""
    records = generate_all_records(reference_date=reference_date, seed=seed)
    output_dir.mkdir(parents=True, exist_ok=True)
    builders = {
        "01_RM_Workload_Allocation_Tracker.xlsx": build_01_rm_workload,
        "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx": build_02_sip_bounce,
        "03_External_CAS_Wallet_Share_Tracker.xlsx": build_03_cas_wallet_share,
        "04_Cross_Sell_Product_Gap_Matrix.xlsx": build_04_cross_sell_matrix,
        "05_Client_App_Adoption_Dashboard.xlsx": build_05_app_adoption,
        "06_30_60_90_Renewal_Maturity_Calendar.xlsx": build_06_renewal_calendar,
        "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx": build_07_lead_funnel_kyc,
    }
    paths: Dict[str, Path] = {}
    for filename, fn in builders.items():
        paths[filename] = fn(records, output_dir / filename)
    return paths


if __name__ == "__main__":
    out = _PROJECT_ROOT / "excel_templates"
    created = build_all_excel_templates(out)
    print(f"Built {len(created)} executive Excel templates in {out}")
