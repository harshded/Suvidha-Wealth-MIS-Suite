"""Suvidha Wealth Operations — 7-Dashboard Interactive MIS Suite (Portfolio Demo).

Uses 100% synthetic Indian wealth-operations data by default, and lets users
upload their own CSV/Excel files or download live Excel (.xlsx) templates.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from src.excel_builder import build_all_excel_templates
from src.mis_logic import (
    analyze_app_adoption,
    analyze_cas_wallet_share,
    analyze_cross_sell_gaps,
    analyze_lead_funnel,
    analyze_renewal_calendar,
    analyze_rm_workload,
    analyze_sip_bounces,
    compute_abc_analysis,
    reconcile_totals,
)
from src.synthetic_data import generate_all_datasets
from src.ui_helpers import (
    format_inr,
    render_abc_summary,
    render_business_commentary,
    render_data_toolbar,
    render_reconciliation_badge,
)

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
EXCEL_DIR = BASE_DIR / "excel_templates"

# Ensure live Excel templates exist (helpful on fresh cloud deploys)
if not EXCEL_DIR.exists() or len(list(EXCEL_DIR.glob("*.xlsx"))) < 7:
    build_all_excel_templates(EXCEL_DIR)

st.set_page_config(
    page_title="Wealth Operations MIS Suite — 7 Dashboards",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Clean, light, professional styling
st.markdown(
    """
    <style>
        .hero-box {
            background: linear-gradient(135deg, #1E3A5F 0%, #2B5C8F 100%);
            color: #FFFFFF;
            padding: 1.4rem 1.6rem;
            border-radius: 12px;
            margin-bottom: 1rem;
        }
        .hero-box h1 { margin: 0 0 0.35rem 0; font-size: 1.65rem; color: #FFFFFF; }
        .hero-box p { margin: 0; color: #E2E8F0; font-size: 0.95rem; }
        .rm-card {
            border: 1px solid #E5E7EB;
            border-radius: 10px;
            padding: 1rem 1.1rem;
            background: #FFFFFF;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
        }
        .pitch-card {
            border-left: 5px solid #1E3A5F;
            background: #F8FAFC;
            padding: 1rem 1.25rem;
            border-radius: 8px;
        }
        .urgent-banner {
            background: #FEF2F2;
            border-left: 5px solid #DC2626;
            padding: 0.9rem 1.1rem;
            border-radius: 8px;
            margin-bottom: 1rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data
def load_default_data() -> dict[str, pd.DataFrame]:
    """Load synthetic CSVs from data/ (or generate in memory if missing)."""
    tables: dict[str, pd.DataFrame] = {}
    generated = None
    expected_files = [
        "01_rm_aum_clients",
        "01_rm_crm_tasks",
        "02_sip_active_book",
        "02_sip_rta_bounces",
        "03_internal_mf_holdings",
        "03_external_cas_holdings",
        "04_mf_sip_families",
        "04_insurance_register",
        "04_corporate_fd_register",
        "05_app_usage_log",
        "05_inbound_service_requests",
        "06_renewal_maturity_calendar",
        "07_lead_funnel_kyc",
    ]
    for key in expected_files:
        csv_path = DATA_DIR / f"{key}.csv"
        if csv_path.exists():
            tables[key] = pd.read_csv(csv_path)
        else:
            if generated is None:
                generated = generate_all_datasets()
            tables[key] = generated[key]
    return tables


PAGES = [
    "Home — 7-Dashboard MIS Suite",
    "01 | RM Workload & Allocation",
    "02 | Daily SIP Bounce Alerts",
    "03 | External CAS Wallet-Share",
    "04 | Cross-Sell Product Gap Matrix",
    "05 | Client App Adoption",
    "06 | 30/60/90-Day Renewal Calendar",
    "07 | Lead-to-AUM & KYC Scorecard",
]

if "nav_radio" not in st.session_state:
    st.session_state["nav_radio"] = PAGES[0]


def go_to(page_name: str) -> None:
    st.session_state["nav_radio"] = page_name


# ---------------------------------------------------------------------------
# Sidebar Navigation
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### Wealth Operations MIS Suite")
    st.caption("7 Reusable Excel Templates + Interactive Demo")
    page = st.radio(
        "Choose a Dashboard",
        PAGES,
        key="nav_radio",
    )

    st.divider()
    st.info(
        "**Synthetic Demo Notice**\n\n"
        "All pre-loaded records use fictional demo names and masked IDs (`FAM-1001`, `DEMO0001A`). "
        "Upload your own CSV/Excel file on any dashboard to analyze custom data."
    )

datasets = load_default_data()


# ===========================================================================
# HOME PAGE — Suite Overview & Directory
# ===========================================================================
if page == PAGES[0]:
    st.markdown(
        """
        <div class="hero-box">
            <h1>Wealth Operations &amp; Advisory MIS Suite (7 Dashboards)</h1>
            <p>
                Interactive portfolio showcase built from a 9-month MIS Executive Internship workflow supporting
                3 Relationship Managers across Mutual Funds, Insurance, and Corporate FDs.
                Explore synthetic data or upload your own CSV/Excel files on any dashboard.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns(4)
    total_aum = datasets["01_rm_aum_clients"]["AUM_INR"].sum()
    c1.metric("Synthetic Families", f"{len(datasets['01_rm_aum_clients']):,}")
    c2.metric("Synthetic Book AUM", format_inr(total_aum))
    c3.metric("Live Excel Templates", "7 (.xlsx)")
    c4.metric("Interactive Dashboards", "7 Workflows")

    st.markdown("### How to Use With Your Own Data")
    s1, s2, s3 = st.columns(3)
    s1.success("**Step 1: Pick a Dashboard**\nChoose any of the 7 MIS modules from the sidebar or cards below.")
    s2.info("**Step 2: Download Template**\nGrab the live Excel (`.xlsx`) or sample CSV from the top expander.")
    s3.warning("**Step 3: Paste & Upload**\nPaste your rows and upload — filters, flags, and exports update immediately.")

    st.markdown("### 7 MIS Dashboards Directory")
    catalog = [
        ("01 | RM Workload & Allocation", "01_RM_Workload_Allocation_Tracker.xlsx",
         "Spots RM servicing bottlenecks (>40% family share) and simulates Mid-Tier account rebalancing."),
        ("02 | Daily SIP Bounce Alerts", "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx",
         "Flags repeat and high-value RTA SIP bounces into a prioritized same-day RM call queue."),
        ("03 | External CAS Wallet-Share", "03_External_CAS_Wallet_Share_Tracker.xlsx",
         "Matches external CAS holdings vs internal AUM to flag >60% external wallets and build pitch sheets."),
        ("04 | Cross-Sell Product Gap Matrix", "04_Cross_Sell_Product_Gap_Matrix.xlsx",
         "Maps family-head PANs across MF, Insurance, and Corporate FDs to surface warm cross-sell leads."),
        ("05 | Client App Adoption", "05_Client_App_Adoption_Dashboard.xlsx",
         "Compares app activation vs manual statement calls to target high-frequency callers for onboarding."),
        ("06 | 30/60/90-Day Renewal Calendar", "06_30_60_90_Renewal_Maturity_Calendar.xlsx",
         "Groups FD maturities, insurance renewals, and idle cash into Overdue, 0-30, 31-60, and 61-90 day windows."),
        ("07 | Lead-to-AUM & KYC Scorecard", "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx",
         "Tracks stage conversion, closed AUM, and KYC/NACH turnaround SLA breaches (>5 days)."),
    ]

    for idx in range(0, len(catalog), 2):
        row_cols = st.columns(2)
        for col_idx, item in enumerate(catalog[idx : idx + 2]):
            p_name, xlsx_file, desc = item
            with row_cols[col_idx]:
                with st.container(border=True):
                    st.markdown(f"**{p_name}**")
                    st.caption(desc)
                    b1, b2 = st.columns(2)
                    b1.button("Open Dashboard", key=f"open_{p_name}", on_click=go_to, args=(p_name,), use_container_width=True)
                    xlsx_path = EXCEL_DIR / xlsx_file
                    if xlsx_path.exists():
                        b2.download_button(
                            "Excel (.xlsx)",
                            data=xlsx_path.read_bytes(),
                            file_name=xlsx_file,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"home_dl_{xlsx_file}",
                            use_container_width=True,
                        )


# ===========================================================================
# 01 | RM WORKLOAD & ALLOCATION — Capacity Cards + What-If Rebalancing Simulator
# ===========================================================================
elif page == PAGES[1]:
    st.title("01 | 3-RM Workload & Client Allocation Tracker")
    st.caption("Capacity & Rebalancing Workbench — spot servicing bottlenecks and simulate Mid-Tier transfers.")

    data_01, _ = render_data_toolbar(
        "mis01",
        [
            ("clients", "AUM Clients", datasets["01_rm_aum_clients"], "Input_Clients"),
            ("tasks", "CRM Task Logs", datasets["01_rm_crm_tasks"], "Input_CRM_Tasks"),
        ],
        EXCEL_DIR / "01_RM_Workload_Allocation_Tracker.xlsx",
    )

    try:
        summary_df, candidates_df = analyze_rm_workload(data_01["clients"], data_01["tasks"])
        clients_abc, abc_sum_01 = compute_abc_analysis(data_01["clients"], "AUM_INR", id_col="Client_ID")
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_cli_aum = float(clients_abc["AUM_INR"].sum()) if not clients_abc.empty else 0.0
    recon_ok_01, recon_df_01 = reconcile_totals([
        ("Total Client Families", len(clients_abc), int(summary_df["Families"].sum()) if not summary_df.empty else 0),
        ("Total Managed AUM (INR)", raw_cli_aum, float(summary_df["Total_AUM_INR"].sum()) if not summary_df.empty else 0.0),
        ("ABC Class AUM Tie-Out (INR)", raw_cli_aum, float(abc_sum_01["Total_Value"].sum()) if not abc_sum_01.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_01, recon_df_01)

    # Executive KPI Scorecard with explanations
    total_fams_01 = int(summary_df["Families"].sum()) if not summary_df.empty else 0
    total_aum_01 = float(summary_df["Total_AUM_INR"].sum()) if not summary_df.empty else 0.0
    open_tkt_01 = int(summary_df["Open_Tickets"].sum()) if not summary_df.empty else 0
    raw_tat = pd.to_numeric(data_01["tasks"]["Turnaround_Hours"], errors="coerce").dropna()
    avg_tat_01 = round(float(raw_tat.mean()), 1) if not raw_tat.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Tracked Families", f"{total_fams_01:,}", help="Active client families across all RMs; baseline for capacity planning.")
    k2.metric("Total Managed AUM", format_inr(total_aum_01), help="Combined Investwell portfolio value requiring active RM oversight.")
    k3.metric("Open CRM Tickets", f"{open_tkt_01:,}", help="Unresolved client service queries; spikes indicate RM servicing overload.")
    k4.metric("Avg Ticket TAT", f"{avg_tat_01:.1f} hrs", help="Mean resolution time across all CRM tasks; target SLA is under 16 hours.")

    # Traffic-light RM Capacity Cards
    st.subheader("RM Capacity Scorecard")
    cards = st.columns(max(1, len(summary_df)))
    status_colors = {
        "OVERLOADED": ("#FEF2F2", "#B91C1C"),
        "BALANCED": ("#ECFDF5", "#047857"),
        "CAPACITY AVAILABLE": ("#FFFBEB", "#B45309"),
    }
    for col, (_, row) in zip(cards, summary_df.iterrows()):
        bg, fg = status_colors.get(row["Workload_Status"], ("#F3F4F6", "#374151"))
        col.markdown(
            f"""
            <div class="rm-card">
                <div style="display:flex;justify-content:space-between;align-items:center;">
                    <strong>{row['RM_Name']}</strong>
                    <span style="background:{bg};color:{fg};padding:2px 8px;border-radius:999px;font-size:0.75rem;font-weight:700;">
                        {row['Workload_Status']}
                    </span>
                </div>
                <p style="margin:8px 0 2px 0;font-size:1.35rem;font-weight:700;">{row['Families']} Families ({row['Family_Share_Pct']}%)</p>
                <p style="margin:0;color:#4B5563;font-size:0.88rem;">
                    AUM: <b>{format_inr(row['Total_AUM_INR'])}</b> | Open Tickets: <b>{row['Open_Tickets']}</b><br/>
                    Avg Turnaround: <b>{row['Avg_TAT_Hours']} hrs</b> | Mid-Tier Pool: <b>{row['MidTier_Count']}</b>
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.divider()
    # What-If Rebalancing Simulator
    st.subheader("What-If Mid-Tier Rebalancing Simulator")
    source_rm = summary_df.iloc[0]["RM_Name"] if not summary_df.empty else ""
    source_candidates = candidates_df[candidates_df["RM_Name"] == source_rm] if source_rm else candidates_df
    move_n = 0
    target_rm = ""
    if len(summary_df) >= 2 and not source_candidates.empty:
        sim_left, sim_right = st.columns([1, 2])
        with sim_left:
            max_move = len(source_candidates)
            move_n = st.slider("Mid-Tier Families to Reassign from Overloaded RM", 0, max_move, min(12, max_move))
            target_rms = [r for r in summary_df["RM_Name"].tolist() if r != source_rm]
            target_rm = st.selectbox("Target RM with Capacity", target_rms)
            st.caption(f"Simulates moving **{move_n}** Mid-Tier families from **{source_rm}** to **{target_rm}**.")

        sim_df = summary_df[["RM_Name", "Families"]].copy()
        sim_df["Scenario"] = "Current"
        after_df = summary_df[["RM_Name", "Families"]].copy()
        after_df.loc[after_df["RM_Name"] == source_rm, "Families"] -= move_n
        after_df.loc[after_df["RM_Name"] == target_rm, "Families"] += move_n
        after_df["Scenario"] = "After Rebalancing"
        comp_df = pd.concat([sim_df, after_df], ignore_index=True)

        fig = px.bar(
            comp_df, x="RM_Name", y="Families", color="Scenario", barmode="group",
            color_discrete_map={"Current": "#1E3A5F", "After Rebalancing": "#10B981"},
            title="Before vs After Rebalancing (Family Count per RM)",
            text="Families",
        )
        fig.update_layout(height=340, margin=dict(t=40, b=20, l=20, r=20))
        sim_right.plotly_chart(fig, use_container_width=True)
    else:
        st.info("No overloaded RM detected with the current dataset.")

    st.divider()
    render_abc_summary(
        abc_sum_01,
        title="ABC Analysis — Client AUM Concentration (Pareto 70% / 20% / 10%)",
        item_label="Families",
        value_label="Managed AUM",
        strategy_map={
            "A": "High-touch Senior RM monthly reviews",
            "B": "Quarterly RM portfolio check-ins",
            "C": "Digital self-service + annual review",
        },
    )

    if not summary_df.empty:
        top_rm = summary_df.iloc[0]
        min_rm = summary_df.iloc[-1]
        overloaded_cnt = int((summary_df["Workload_Status"] == "OVERLOADED").sum())
        cls_a_row = abc_sum_01[abc_sum_01["ABC_Class"] == "A"].iloc[0] if not abc_sum_01.empty else None
        abc_note = (
            f"Only {int(cls_a_row['Item_Count'])} Class-A families ({cls_a_row['Count_Share_Pct']:.1f}% of clients) "
            f"control {cls_a_row['Value_Share_Pct']:.1f}% of total AUM ({format_inr(cls_a_row['Total_Value'])}). "
            "Protecting Class-A retention is critical."
            if cls_a_row is not None
            else "No client AUM records available for ABC concentration."
        )
        if overloaded_cnt > 0 and len(summary_df) >= 2:
            action_01 = (
                f"Reassign {move_n if move_n > 0 else len(candidates_df)} Mid-Tier families from {top_rm['RM_Name']} "
                f"to {target_rm or min_rm['RM_Name']} ({min_rm['Family_Share_Pct']}% share) while keeping all Class-A HNI families with Senior RM."
            )
        elif overloaded_cnt > 0:
            action_01 = (
                f"{top_rm['RM_Name']} is the only active RM in this dataset ({int(top_rm['Families'])} families). "
                "Add a second RM or servicing associate to offload Mid-Tier accounts while protecting Class-A families."
            )
        else:
            action_01 = "Current RM allocation is balanced. Continue monthly workload reviews and focus Senior RM bandwidth on Class-A families."
        render_business_commentary(
            [
                (
                    "Workload Imbalance",
                    f"{top_rm['RM_Name']} carries {top_rm['Family_Share_Pct']}% of all families ({int(top_rm['Families'])} clients) "
                    f"with an average ticket TAT of {top_rm['Avg_TAT_Hours']} hrs vs team average {avg_tat_01:.1f} hrs.",
                ),
                ("ABC Pareto Concentration", abc_note),
                (
                    "Servicing SLA Signal",
                    f"{open_tkt_01} open CRM tickets across the desk with {overloaded_cnt} RM(s) flagged OVERLOADED (>40% family share).",
                ),
            ],
            action_01,
        )

    st.subheader("Mid-Tier Reassignment Candidate List")
    st.dataframe(candidates_df, use_container_width=True, hide_index=True)
    st.download_button(
        "Download Reassignment Candidate List (CSV)",
        data=candidates_df.to_csv(index=False).encode("utf-8"),
        file_name="01_midtier_reassignment_candidates.csv",
        mime="text/csv",
    )


# ===========================================================================
# 02 | DAILY SIP BOUNCE ALERTS — Morning Call-Desk Triage Queue
# ===========================================================================
elif page == PAGES[2]:
    st.title("02 | Daily SIP Bounce & Retention Alert Dashboard")
    st.caption("Morning Call-Desk Triage Queue — prioritize repeat and high-value SIP bounces for same-day RM calls.")

    data_02, _ = render_data_toolbar(
        "mis02",
        [
            ("sips", "Active SIP Book", datasets["02_sip_active_book"], "Input_SIP_Book"),
            ("bounces", "RTA Bounce Feed", datasets["02_sip_rta_bounces"], "Input_RTA_Bounces"),
        ],
        EXCEL_DIR / "02_Daily_SIP_Bounce_Retention_Dashboard.xlsx",
    )

    high_val_cutoff = st.slider("High-Value SIP Threshold (INR)", 10_000, 50_000, 25_000, step=5_000)

    try:
        merged_bnc, rm_bnc = analyze_sip_bounces(data_02["sips"], data_02["bounces"], high_value_inr=high_val_cutoff)
        sips_abc, abc_sum_02 = compute_abc_analysis(data_02["sips"], "Monthly_Amount_INR", id_col="SIP_ID")
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_bnc = data_02["bounces"][data_02["bounces"]["Bounce_ID"].notna() & (data_02["bounces"]["Bounce_ID"].astype(str).str.strip() != "")]
    raw_sip_sum = float(sips_abc["Monthly_Amount_INR"].sum()) if not sips_abc.empty else 0.0
    recon_ok_02, recon_df_02 = reconcile_totals([
        ("Total Bounced SIP Count", len(raw_bnc), int(rm_bnc["Total_Bounces"].sum()) if not rm_bnc.empty else 0),
        ("Monthly SIP at Risk (INR)", float(merged_bnc["Monthly_Amount_INR"].sum()) if not merged_bnc.empty else 0.0, float(rm_bnc["Monthly_SIP_At_Risk_INR"].sum()) if not rm_bnc.empty else 0.0),
        ("Active SIP Book ABC Tie-Out (INR)", raw_sip_sum, float(abc_sum_02["Total_Value"].sum()) if not abc_sum_02.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_02, recon_df_02)

    high_df = merged_bnc[merged_bnc["Alert_Priority"] == "High"] if not merged_bnc.empty else merged_bnc
    pending_all = merged_bnc[merged_bnc["Followup_Status"] == "Pending Call"] if not merged_bnc.empty else merged_bnc
    pending_high = high_df[high_df["Followup_Status"] == "Pending Call"] if not high_df.empty else high_df
    monthly_risk_02 = float(merged_bnc["Monthly_Amount_INR"].sum()) if not merged_bnc.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total SIP Bounces", f"{len(merged_bnc):,}", help="Failed SIP debit installments reported in the latest RTA bounce feed.")
    k2.metric("High-Priority Alerts", f"{len(high_df):,}", help=f"Repeat (>=2 consecutive) or high-ticket (>={format_inr(high_val_cutoff)}) bounces needing same-day calls.")
    k3.metric("Monthly SIP at Risk", format_inr(monthly_risk_02), help="Recurring monthly inflow threatened if bounced SIP mandates lapse.")
    k4.metric("Pending Retention Calls", f"{len(pending_all):,}", help="Uncontacted bounced clients; 3 consecutive bounces auto-cancel SIPs.")

    if merged_bnc.empty:
        st.info("No SIP bounce records found in the active dataset.")
        render_abc_summary(
            abc_sum_02,
            title="ABC Analysis — Active SIP Book Concentration (Pareto 70% / 20% / 10%)",
            item_label="Active SIPs",
            value_label="Monthly SIP Value",
            strategy_map={
                "A": "Same-day RM call on any debit failure",
                "B": "48-hour RM follow-up & mandate check",
                "C": "Automated WhatsApp/SMS reminder",
            },
        )
        cls_a_empty = abc_sum_02[abc_sum_02["ABC_Class"] == "A"].iloc[0] if not abc_sum_02.empty else None
        empty_sip_note = (
            f"Active SIP book has {int(cls_a_empty['Item_Count'])} Class-A SIPs ({cls_a_empty['Count_Share_Pct']:.1f}% of book) "
            f"driving {cls_a_empty['Value_Share_Pct']:.1f}% of monthly inflows ({format_inr(cls_a_empty['Total_Value'])}/mo)."
            if cls_a_empty is not None
            else "No active SIP records loaded."
        )
        render_business_commentary(
            [
                ("Bounce Status", "Zero SIP bounces recorded in the current RTA feed — ₹0 monthly inflow at risk."),
                ("Active Book ABC Focus", empty_sip_note),
            ],
            "Maintain proactive pre-debit reminders for Class-A SIPs ahead of upcoming monthly debit dates.",
        )
        st.stop()

    st.markdown(
        f"""
        <div class="urgent-banner">
            <strong>Morning Call-Desk Alert:</strong> <b>{len(high_df)}</b> High-Priority SIP bounces detected
            (<b>{len(pending_high)}</b> still awaiting a call), putting
            <b>{format_inr(monthly_risk_02)}/month</b> ({format_inr(monthly_risk_02 * 12)} annualized) of recurring SIP inflows at risk.
        </div>
        """,
        unsafe_allow_html=True,
    )

    ch1, ch2 = st.columns(2)
    reason_df = merged_bnc.groupby("Bounce_Reason", as_index=False)["Monthly_Amount_INR"].sum().sort_values("Monthly_Amount_INR")
    fig_r = px.bar(
        reason_df, x="Monthly_Amount_INR", y="Bounce_Reason", orientation="h",
        title="Monthly SIP Value at Risk by Bounce Reason",
        color_discrete_sequence=["#DC2626"],
    )
    fig_r.update_layout(height=320, margin=dict(t=40, b=20, l=20, r=20))
    ch1.plotly_chart(fig_r, use_container_width=True)

    prio_rm = merged_bnc.groupby(["RM_Name", "Alert_Priority"], as_index=False)["Bounce_ID"].count()
    fig_p = px.bar(
        prio_rm, x="RM_Name", y="Bounce_ID", color="Alert_Priority", barmode="stack",
        color_discrete_map={"High": "#DC2626", "Medium": "#F59E0B", "Low": "#10B981"},
        title="RM Daily Call Queue by Alert Priority",
    )
    fig_p.update_layout(height=320, margin=dict(t=40, b=20, l=20, r=20))
    ch2.plotly_chart(fig_p, use_container_width=True)

    st.divider()
    render_abc_summary(
        abc_sum_02,
        title="ABC Analysis — Active SIP Book Concentration (Pareto 70% / 20% / 10%)",
        item_label="Active SIPs",
        value_label="Monthly SIP Value",
        strategy_map={
            "A": "Same-day RM call on any debit failure",
            "B": "48-hour RM follow-up & mandate check",
            "C": "Automated WhatsApp/SMS reminder",
        },
    )

    # Filter bar
    f1, f2 = st.columns(2)
    rm_options_02 = sorted(merged_bnc["RM_Name"].dropna().astype(str).unique())
    status_options_02 = sorted(merged_bnc["Followup_Status"].dropna().astype(str).unique())
    rm_filter = f1.multiselect("Filter by RM", rm_options_02, default=rm_options_02)
    status_filter = f2.multiselect("Filter by Follow-up Status", status_options_02, default=status_options_02)
    view_bnc = merged_bnc[
        merged_bnc["RM_Name"].astype(str).isin(rm_filter)
        & merged_bnc["Followup_Status"].astype(str).isin(status_filter)
    ]

    # Dynamic Business Interpretation (updates with filters & threshold)
    v_risk = float(view_bnc["Monthly_Amount_INR"].sum()) if not view_bnc.empty else 0.0
    v_high = int((view_bnc["Alert_Priority"] == "High").sum()) if not view_bnc.empty else 0
    v_pend = int((view_bnc["Followup_Status"] == "Pending Call").sum()) if not view_bnc.empty else 0
    top_reason = view_bnc["Bounce_Reason"].value_counts().index[0] if not view_bnc.empty else "None"
    top_reason_cnt = int(view_bnc["Bounce_Reason"].value_counts().iloc[0]) if not view_bnc.empty else 0
    top_reason_pct = round(top_reason_cnt / len(view_bnc) * 100.0, 1) if not view_bnc.empty else 0.0
    top_pend_rm_series = view_bnc[view_bnc["Followup_Status"] == "Pending Call"]["RM_Name"].value_counts()
    top_pend_rm = f"{top_pend_rm_series.index[0]} ({int(top_pend_rm_series.iloc[0])} pending calls)" if not top_pend_rm_series.empty else "all RMs (0 pending)"
    cls_a_sip = abc_sum_02[abc_sum_02["ABC_Class"] == "A"].iloc[0] if not abc_sum_02.empty else None
    sip_abc_note = (
        f"In the active SIP book, {int(cls_a_sip['Item_Count'])} Class-A SIPs ({cls_a_sip['Count_Share_Pct']:.1f}% of book) "
        f"drive {cls_a_sip['Value_Share_Pct']:.1f}% of monthly recurring inflows ({format_inr(cls_a_sip['Total_Value'])}/mo)."
        if cls_a_sip is not None
        else "Active SIP book is empty."
    )
    render_business_commentary(
        [
            (
                "Annualized Revenue Risk (Filtered View)",
                f"{len(view_bnc)} bounces put {format_inr(v_risk)}/month ({format_inr(v_risk * 12)} annualized) of SIP inflows at risk; "
                f"{v_high} are flagged High Priority (cutoff >= {format_inr(high_val_cutoff)} or >=2 consecutive).",
            ),
            (
                "Top Root-Cause Driver",
                f"Primary bounce driver in the current view is '{top_reason}' accounting for {top_reason_pct:.1f}% of failures ({top_reason_cnt} cases).",
            ),
            ("Active Book ABC Focus", sip_abc_note),
        ],
        f"Clear all {v_pend} pending retention calls today — start with {top_pend_rm}, shift SIP debit dates for repeat Insufficient Funds clients, and re-trigger e-NACH links for mandate failures.",
    )

    t_high, t_med, t_all = st.tabs([
        f"High Priority ({len(view_bnc[view_bnc['Alert_Priority'] == 'High'])})",
        f"Medium Priority ({len(view_bnc[view_bnc['Alert_Priority'] == 'Medium'])})",
        f"All Bounces ({len(view_bnc)})",
    ])
    t_high.dataframe(view_bnc[view_bnc["Alert_Priority"] == "High"], use_container_width=True, hide_index=True)
    t_med.dataframe(view_bnc[view_bnc["Alert_Priority"] == "Medium"], use_container_width=True, hide_index=True)
    t_all.dataframe(view_bnc, use_container_width=True, hide_index=True)

    st.download_button(
        "Download Filtered Same-Day Call Sheet (CSV)",
        data=view_bnc.to_csv(index=False).encode("utf-8"),
        file_name="02_daily_sip_bounce_call_sheet.csv",
        mime="text/csv",
    )


# ===========================================================================
# 03 | EXTERNAL CAS WALLET-SHARE — Quadrant Opportunity + 1-Page Pitch Sheet
# ===========================================================================
elif page == PAGES[3]:
    st.title("03 | External CAS & MF Wallet-Share Opportunity Tracker")
    st.caption("Consolidation Pitch Builder — uncover families holding >60% of their mutual funds outside Suvidha.")

    data_03, _ = render_data_toolbar(
        "mis03",
        [
            ("internal", "Internal MF Holdings", datasets["03_internal_mf_holdings"], "Input_Internal_MF"),
            ("external", "External CAS Holdings", datasets["03_external_cas_holdings"], "Input_External_CAS"),
        ],
        EXCEL_DIR / "03_External_CAS_Wallet_Share_Tracker.xlsx",
    )

    thresh = st.slider("External Wallet-Share Priority Cutoff (%)", 30, 85, 60, step=5)

    try:
        wallet_df, amc_df = analyze_cas_wallet_share(data_03["internal"], data_03["external"], threshold_pct=float(thresh))
        _, abc_sum_03 = compute_abc_analysis(wallet_df, "External_MF_Value_INR", id_col="Client_ID")
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_int = data_03["internal"][data_03["internal"]["Client_ID"].notna() & (data_03["internal"]["Client_ID"].astype(str).str.strip() != "")]
    raw_ext = data_03["external"][data_03["external"]["Client_ID"].notna() & (data_03["external"]["Client_ID"].astype(str).str.strip() != "")]
    raw_int_sum = float(pd.to_numeric(raw_int["Internal_MF_Value_INR"], errors="coerce").fillna(0).sum())
    raw_ext_sum = float(pd.to_numeric(raw_ext["External_MF_Value_INR"], errors="coerce").fillna(0).sum())
    recon_ok_03, recon_df_03 = reconcile_totals([
        ("Tracked CAS Families", len(raw_int), len(wallet_df)),
        ("Internal MF AUM (INR)", raw_int_sum, float(wallet_df["Internal_MF_Value_INR"].sum()) if not wallet_df.empty else 0.0),
        ("External CAS AUM (INR)", raw_ext_sum, float(wallet_df["External_MF_Value_INR"].sum()) if not wallet_df.empty else 0.0),
        ("ABC External AUM Tie-Out (INR)", float(wallet_df["External_MF_Value_INR"].sum()) if not wallet_df.empty else 0.0, float(abc_sum_03["Total_Value"].sum()) if not abc_sum_03.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_03, recon_df_03)

    prio_df = wallet_df[wallet_df["External_Share_Pct"] > thresh]
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Tracked Families", len(wallet_df), help="Existing clients whose external CAMS/KFintech CAS statements were audited.")
    k2.metric(f"Priority Targets (>{thresh}%)", len(prio_df), help=f"Families holding over {thresh}% of their MF wallet outside Suvidha — highest ROI for consolidation pitches.")
    k3.metric("Priority External AUM", format_inr(prio_df["External_MF_Value_INR"].sum()), help="External mutual fund AUM sitting in Priority Target families ready for switch-in.")
    k4.metric("Total External CAS AUM", format_inr(wallet_df["External_MF_Value_INR"].sum()), help="Total mutual fund wealth currently held outside Suvidha — zero-CAC organic growth pool.")

    if not wallet_df.empty:
        left_c, right_c = st.columns([3, 2])
        plot_wallet = wallet_df.copy()
        plot_wallet["_bubble_size"] = plot_wallet["Total_MF_Wallet_INR"].clip(lower=1)
        fig_sc = px.scatter(
            plot_wallet,
            x="Internal_MF_Value_INR",
            y="External_MF_Value_INR",
            color="Consolidation_Flag",
            size="_bubble_size",
            hover_data=["Client_ID", "Family_Head", "RM_Name", "External_Share_Pct"],
            color_discrete_map={f"Priority (>{thresh}% External)": "#DC2626", "Standard": "#2563EB"},
            title="Internal vs External Mutual Fund Holdings (INR)",
        )
        fig_sc.update_layout(height=360, margin=dict(t=40, b=20, l=20, r=20))
        left_c.plotly_chart(fig_sc, use_container_width=True)

        if not amc_df.empty:
            fig_amc = px.bar(
                amc_df.head(8), x="External_MF_Value_INR", y="External_AMC", orientation="h",
                title="Top External AMCs Held Outside",
                color_discrete_sequence=["#1E3A5F"],
            )
            fig_amc.update_layout(height=360, margin=dict(t=40, b=20, l=20, r=20), yaxis=dict(autorange="reversed"))
            right_c.plotly_chart(fig_amc, use_container_width=True)

    st.divider()
    render_abc_summary(
        abc_sum_03,
        title="ABC Analysis — External AUM Capture Concentration (Pareto 70% / 20% / 10%)",
        item_label="Families",
        value_label="External CAS AUM",
        strategy_map={
            "A": "In-person portfolio overlap & tax-efficient switch-in review",
            "B": "Consolidated CAS review call + single-dashboard pitch",
            "C": "Include in quarterly email review & gradual consolidation",
        },
    )

    if not wallet_df.empty:
        tot_int_03 = float(wallet_df["Internal_MF_Value_INR"].sum())
        tot_ext_03 = float(wallet_df["External_MF_Value_INR"].sum())
        tot_wal_03 = tot_int_03 + tot_ext_03
        ext_share_03 = round(tot_ext_03 / tot_wal_03 * 100.0, 1) if tot_wal_03 > 0 else 0.0
        prio_ext_03 = float(prio_df["External_MF_Value_INR"].sum())
        rm_prio_pool = prio_df.groupby("RM_Name")["External_MF_Value_INR"].sum().sort_values(ascending=False) if not prio_df.empty else pd.Series(dtype=float)
        lead_rm_03 = f"{rm_prio_pool.index[0]} ({format_inr(rm_prio_pool.iloc[0])} priority pool)" if not rm_prio_pool.empty else "the RM team"
        cls_a_cas = abc_sum_03[abc_sum_03["ABC_Class"] == "A"].iloc[0] if not abc_sum_03.empty else None
        cas_abc_note = (
            f"Just {int(cls_a_cas['Item_Count'])} Class-A families ({cls_a_cas['Count_Share_Pct']:.1f}% of tracked clients) "
            f"hold {cls_a_cas['Value_Share_Pct']:.1f}% of all external AUM (avg {format_inr(cls_a_cas['Avg_Value'])}/family)."
            if cls_a_cas is not None
            else "No external CAS records available."
        )
        render_business_commentary(
            [
                (
                    "Wallet-Share Leakage",
                    f"Existing clients hold {ext_share_03:.1f}% of their mutual fund wealth externally "
                    f"({format_inr(tot_ext_03)} external vs {format_inr(tot_int_03)} internal) — warm, zero-CAC AUM.",
                ),
                (
                    "Priority Consolidation Pool",
                    f"{len(prio_df)} families hold >{thresh}% externally, representing {format_inr(prio_ext_03)} in high-propensity switch-in potential.",
                ),
                ("ABC Whale Concentration", cas_abc_note),
            ],
            f"Launch a 30-day CAS Consolidation Sprint led by {lead_rm_03}, prioritizing Class-A families with unified Investwell reporting and exit-load-free switch-ins.",
        )

    # Interactive 1-Page RM Pitch Sheet
    st.subheader("Interactive RM Switch-In Pitch Sheet")
    if not prio_df.empty:
        pitch_labels = [f"{r['Client_ID']} — {r['Family_Head']}" for _, r in prio_df.iterrows()]
        selected_label = st.selectbox("Select Priority Family to Generate Pitch Summary", pitch_labels)
        selected_idx = pitch_labels.index(selected_label)
        rec = prio_df.iloc[selected_idx]
        st.markdown(
            f"""
            <div class="pitch-card">
                <h4 style="margin:0 0 6px 0;">{rec['Family_Head']} ({rec['Client_ID']} | RM: {rec['RM_Name']})</h4>
                <p style="margin:0 0 6px 0;">
                    <b>Internal MF AUM:</b> {format_inr(rec['Internal_MF_Value_INR'])} &nbsp;|&nbsp;
                    <b>External MF AUM:</b> {format_inr(rec['External_MF_Value_INR'])} &nbsp;|&nbsp;
                    <b>External Wallet Share:</b> <span style="color:#DC2626;font-weight:700;">{rec['External_Share_Pct']}%</span>
                </p>
                <p style="margin:0 0 6px 0;"><b>External AMCs Held:</b> {rec['External_AMCs']}</p>
                <p style="margin:0;color:#334155;">
                    <b>Suggested RM Talking Point:</b> Offer a consolidated single-family portfolio review,
                    capital-gain tax harvesting check, and unified Investwell app tracking by migrating external folios.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.dataframe(prio_df, use_container_width=True, hide_index=True)
    st.download_button(
        "Download Priority Consolidation List (CSV)",
        data=prio_df.to_csv(index=False).encode("utf-8"),
        file_name="03_cas_consolidation_pitch_list.csv",
        mime="text/csv",
    )


# ===========================================================================
# 04 | CROSS-SELL PRODUCT GAP MATRIX — Penetration Bars + Heatmap + Lead Score
# ===========================================================================
elif page == PAGES[4]:
    st.title("04 | Cross-Sell Product Gap Matrix (MF, Insurance & FDs)")
    st.caption("3-Product Coverage Matrix — identify single-product SIP households lacking protection or fixed-income cover.")

    data_04, _ = render_data_toolbar(
        "mis04",
        [
            ("mf", "MF / SIP Families", datasets["04_mf_sip_families"], "Input_MF_Families"),
            ("ins", "Insurance Register", datasets["04_insurance_register"], "Input_Insurance_Register"),
            ("fd", "Corporate FD Register", datasets["04_corporate_fd_register"], "Input_Corporate_FD_Register"),
        ],
        EXCEL_DIR / "04_Cross_Sell_Product_Gap_Matrix.xlsx",
    )

    try:
        gap_df, pen = analyze_cross_sell_gaps(data_04["mf"], data_04["ins"], data_04["fd"])
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_mf = data_04["mf"][data_04["mf"]["PAN_Masked"].notna() & (data_04["mf"]["PAN_Masked"].astype(str).str.strip() != "")]
    raw_mf_aum = float(pd.to_numeric(raw_mf["MF_AUM_INR"], errors="coerce").fillna(0).sum())
    recon_ok_04, recon_df_04 = reconcile_totals([
        ("Total MF Families", len(raw_mf), len(gap_df)),
        ("Total MF AUM (INR)", raw_mf_aum, float(gap_df["MF_AUM_INR"].sum()) if not gap_df.empty else 0.0),
        ("Gap Segment Count Tie-Out", len(raw_mf), int(gap_df["Cross_Sell_Gap"].value_counts().sum()) if not gap_df.empty else 0),
    ])
    render_reconciliation_badge(recon_ok_04, recon_df_04)

    sip_only_df = gap_df[gap_df["Cross_Sell_Gap"] == "SIP-Only (Needs Ins + FD)"] if not gap_df.empty else gap_df
    avg_products_04 = (
        round(
            float(
                (1 + (gap_df["Has_Insurance"] == "Yes").astype(int) + (gap_df["Has_Corp_FD"] == "Yes").astype(int)).mean()
            ),
            2,
        )
        if not gap_df.empty
        else 0.0
    )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total MF Families", f"{len(gap_df):,}", help="Active mutual fund families audited across Insurance & Corporate FD books.")
    k2.metric("Insurance Penetration", f"{pen['ins_pct']:.1f}%", help="Share of MF families holding at least one Term/Health policy with Suvidha.")
    k3.metric("SIP-Only Hot Leads", f"{len(sip_only_df):,}", help="Single-product MF families lacking both Insurance & Corporate FD — highest churn risk.")
    k4.metric("Avg Products / Family", f"{avg_products_04:.2f}", help="Average product depth out of 3.0 max (MF + Insurance + FD); 2.0+ drives strong retention.")

    st.subheader("Portfolio Product Penetration")
    p1, p2, p3 = st.columns(3)
    p1.markdown(f"**Mutual Funds / SIP:** {pen['mf_pct']}%")
    p1.progress(min(1.0, pen["mf_pct"] / 100.0))
    p2.markdown(f"**Life / Health Insurance:** {pen['ins_pct']}%")
    p2.progress(min(1.0, pen["ins_pct"] / 100.0))
    p3.markdown(f"**Corporate Fixed Deposits:** {pen['fd_pct']}%")
    p3.progress(min(1.0, pen["fd_pct"] / 100.0))

    # RM x Gap Matrix Heatmap
    if not gap_df.empty:
        pivot = pd.crosstab(gap_df["RM_Name"], gap_df["Cross_Sell_Gap"])
        fig_hm = px.imshow(
            pivot, text_auto=True, color_continuous_scale="Blues",
            title="Cross-Sell Product Gap Matrix (Family Count by RM & Gap Type)",
            aspect="auto",
        )
        fig_hm.update_layout(height=300, margin=dict(t=45, b=20, l=20, r=20))
        st.plotly_chart(fig_hm, use_container_width=True)

    # Interactive Warm-Lead Filter
    st.subheader("Warm-Lead Outreach Filter")
    g1, g2 = st.columns(2)
    all_gaps = sorted(gap_df["Cross_Sell_Gap"].unique())
    non_covered = [g for g in all_gaps if g != "Fully Covered"]
    selected_gaps = g1.multiselect(
        "Filter by Product Gap",
        all_gaps,
        default=non_covered if non_covered else all_gaps,
    )
    min_sip = g2.slider("Minimum Monthly SIP (INR)", 0, 75_000, 15_000, step=5_000)

    filtered_gaps = gap_df[(gap_df["Cross_Sell_Gap"].isin(selected_gaps)) & (gap_df["Monthly_SIP_INR"] >= min_sip)]

    if not gap_df.empty:
        missing_ins_cnt = int((gap_df["Has_Insurance"] == "No").sum())
        fully_cov_cnt = int((gap_df["Cross_Sell_Gap"] == "Fully Covered").sum())
        sip_only_aum = float(sip_only_df["MF_AUM_INR"].sum())
        avg_filt_sip = float(filtered_gaps["Monthly_SIP_INR"].mean()) if not filtered_gaps.empty else 0.0
        render_business_commentary(
            [
                (
                    "Insurance Protection Gap",
                    f"Only {pen['ins_pct']:.1f}% of MF families hold Insurance with Suvidha, leaving {missing_ins_cnt} families exposed to protection gaps and competitor cross-sell.",
                ),
                (
                    "Single-Product Churn Risk",
                    f"{len(sip_only_df)} SIP-Only families ({round(len(sip_only_df) / len(gap_df) * 100.0, 1):.1f}% of base) hold {format_inr(sip_only_aum)} in MF AUM with zero Insurance or FD stickiness.",
                ),
                (
                    "Multi-Product Depth & Filtered Pipeline",
                    f"Average product depth is {avg_products_04:.2f}/3.0 (only {fully_cov_cnt} Fully Covered). Your current filter surfaces {len(filtered_gaps)} warm leads with an average SIP of {format_inr(avg_filt_sip)}/month.",
                ),
            ],
            f"Run a quarterly Protection & Fixed-Income Review targeting the {len(filtered_gaps)} filtered warm leads (starting with SIP-Only families) to unlock commission revenue at zero acquisition cost.",
        )

    st.dataframe(filtered_gaps, use_container_width=True, hide_index=True)
    st.download_button(
        "Download Warm-Lead Cross-Sell List (CSV)",
        data=filtered_gaps.to_csv(index=False).encode("utf-8"),
        file_name="04_cross_sell_warm_leads.csv",
        mime="text/csv",
    )


# ===========================================================================
# 05 | CLIENT APP ADOPTION — Adoption Donut + Time-Savings Calculator
# ===========================================================================
elif page == PAGES[5]:
    st.title("05 | Investwell Client App Adoption & Self-Service Dashboard")
    st.caption("App Onboarding & Time-Savings Calculator — target inactive high-frequency callers to free up RM admin hours.")

    data_05, _ = render_data_toolbar(
        "mis05",
        [
            ("app", "App Usage Log", datasets["05_app_usage_log"], "Input_App_Usage"),
            ("req", "Inbound Requests", datasets["05_inbound_service_requests"], "Input_Service_Requests"),
        ],
        EXCEL_DIR / "05_Client_App_Adoption_Dashboard.xlsx",
    )

    min_req = st.slider("High-Frequency Caller Cutoff (Manual Requests / Quarter)", 1, 6, 3)

    try:
        app_merged, kpis = analyze_app_adoption(data_05["app"], data_05["req"], min_quarterly_requests=min_req)
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_app = data_05["app"][data_05["app"]["Client_ID"].notna() & (data_05["app"]["Client_ID"].astype(str).str.strip() != "")]
    raw_req = data_05["req"][data_05["req"]["Client_ID"].notna() & (data_05["req"]["Client_ID"].astype(str).str.strip() != "")]
    raw_q_req = pd.to_numeric(raw_req["Quarterly_Requests"], errors="coerce").fillna(0)
    raw_mins = pd.to_numeric(raw_req["Avg_Handling_Mins"], errors="coerce").fillna(0)
    recon_ok_05, recon_df_05 = reconcile_totals([
        ("Total Client Base", len(raw_app), len(app_merged)),
        ("Total Quarterly Requests", float(raw_q_req.sum()), float(app_merged["Quarterly_Requests"].sum()) if not app_merged.empty else 0.0),
        ("Total RM Servicing Hours", round(float((raw_q_req * raw_mins).sum()) / 60.0, 2), round(float(app_merged["Total_RM_Mins"].sum()) / 60.0, 2) if not app_merged.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_05, recon_df_05)

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("App Adoption Rate", f"{kpis['adoption_pct']}%", help="Share of client base actively logging into Investwell; target benchmark is 75%.")
    m2.metric("High-Freq Inactive Callers", kpis["high_freq_callers"], help=f"Non-active app users making >={min_req} manual requests/quarter — top onboarding quick wins.")
    m3.metric("RM Hours Spent / Quarter", f"{kpis['recoverable_hours_qtr']} hrs", help="Recoverable RM admin hours spent handling manual queries from non-active app users each quarter.")
    m4.metric("Est. RM Hours / Week", f"{kpis['recoverable_hours_week']} hrs", help="Weekly RM advisory time recoverable by onboarding non-active app users to self-service.")

    if not app_merged.empty:
        c_left, c_right = st.columns([2, 3])
        status_counts = app_merged["App_Status"].value_counts().reset_index()
        status_counts.columns = ["App_Status", "Clients"]
        fig_donut = px.pie(
            status_counts, values="Clients", names="App_Status", hole=0.55,
            color="App_Status",
            color_discrete_map={"Active": "#10B981", "Inactive": "#F59E0B", "Not Installed": "#DC2626"},
            title="Client App Activation Mix",
        )
        fig_donut.update_layout(height=330, margin=dict(t=40, b=20, l=20, r=20))
        c_left.plotly_chart(fig_donut, use_container_width=True)

        req_plot = app_merged[app_merged["Quarterly_Requests"] > 0].copy()
        if not req_plot.empty:
            req_plot["User_Group"] = req_plot["App_Status"].apply(lambda s: "Active App User" if s == "Active" else "Inactive / Not Installed")
            req_grp = req_plot.groupby(["Primary_Request_Type", "User_Group"], as_index=False)["Quarterly_Requests"].sum()
            fig_req = px.bar(
                req_grp, x="Primary_Request_Type", y="Quarterly_Requests", color="User_Group", barmode="group",
                color_discrete_map={"Active App User": "#10B981", "Inactive / Not Installed": "#DC2626"},
                title="Manual Statement / Valuation Requests: Active vs Inactive Users",
            )
            fig_req.update_layout(height=330, margin=dict(t=40, b=20, l=20, r=20))
            c_right.plotly_chart(fig_req, use_container_width=True)

    onboard_df = app_merged[app_merged["Onboarding_Priority"] == "High - Onboard Now"]

    if not app_merged.empty:
        active_cnt_05 = int((app_merged["App_Status"] == "Active").sum())
        gap_75 = max(0.0, round(75.0 - kpis["adoption_pct"], 1))
        tot_req_05 = int(app_merged["Quarterly_Requests"].sum())
        non_active_req_05 = int(app_merged.loc[app_merged["App_Status"] != "Active", "Quarterly_Requests"].sum())
        non_active_req_pct = round(non_active_req_05 / tot_req_05 * 100.0, 1) if tot_req_05 > 0 else 0.0
        top_rm_onb_series = onboard_df["RM_Name"].value_counts() if not onboard_df.empty else pd.Series(dtype=int)
        top_rm_onb = f"{top_rm_onb_series.index[0]}'s book ({int(top_rm_onb_series.iloc[0])} callers)" if not top_rm_onb_series.empty else "the RM team"
        render_business_commentary(
            [
                (
                    "Digital Adoption Gap",
                    f"Current Investwell app adoption is {kpis['adoption_pct']}% ({active_cnt_05} of {len(app_merged)} clients), leaving a {gap_75:.1f}% gap to the 75% self-service benchmark.",
                ),
                (
                    "RM Admin Leakage",
                    f"Non-active clients (Inactive + Not Installed) generate {non_active_req_pct:.1f}% of all manual statement requests, consuming {kpis['recoverable_hours_qtr']} recoverable RM hours/quarter (~{kpis['recoverable_hours_week']} hrs/week).",
                ),
                (
                    "Quick-Win Cohort",
                    f"{kpis['high_freq_callers']} high-frequency inactive callers (>={min_req} requests/quarter) represent the fastest way to cut inbound desk noise.",
                ),
            ],
            f"Mandate a 5-minute Investwell app setup whenever any of the {kpis['high_freq_callers']} high-frequency inactive callers requests a Capital Gain or Valuation PDF — prioritize {top_rm_onb}.",
        )

    st.subheader("Priority Onboarding Call List (Sorted by RM Minutes Spent)")
    st.dataframe(onboard_df, use_container_width=True, hide_index=True)
    st.download_button(
        "Download App Onboarding Priority List (CSV)",
        data=onboard_df.to_csv(index=False).encode("utf-8"),
        file_name="05_app_onboarding_priority_list.csv",
        mime="text/csv",
    )


# ===========================================================================
# 06 | 30/60/90-DAY RENEWAL CALENDAR — Rolling Horizon Buckets & Checklist
# ===========================================================================
elif page == PAGES[6]:
    st.title("06 | 30/60/90-Day Renewal, Maturity & Idle-Cash Calendar")
    st.caption("Rolling Horizon Calendar — prevent insurance lapses and recapture maturing FD & idle-cash proceeds.")

    data_06, _ = render_data_toolbar(
        "mis06",
        [("calendar", "Renewal & Maturity Register", datasets["06_renewal_maturity_calendar"], "Input_Calendar")],
        EXCEL_DIR / "06_30_60_90_Renewal_Maturity_Calendar.xlsx",
    )

    ref_date = st.date_input("Reference Date (Acts like Excel TODAY())", value=date.today())

    try:
        cal_df, bkt_summary = analyze_renewal_calendar(data_06["calendar"], reference_date=ref_date)
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_cal = data_06["calendar"][data_06["calendar"]["Event_ID"].notna() & (data_06["calendar"]["Event_ID"].astype(str).str.strip() != "")]
    raw_cal_amt = float(pd.to_numeric(raw_cal["Amount_INR"], errors="coerce").fillna(0).sum())
    recon_ok_06, recon_df_06 = reconcile_totals([
        ("Total Calendar Events", len(raw_cal), int(bkt_summary["Event_Count"].sum()) if not bkt_summary.empty else 0),
        ("Total Pipeline Value (INR)", raw_cal_amt, float(bkt_summary["Total_Amount_INR"].sum()) if not bkt_summary.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_06, recon_df_06)

    # 4 Horizon Bucket KPI Cards with explanations
    bucket_names = ["Overdue", "0-30 Days", "31-60 Days", "61-90 Days"]
    bucket_helps = {
        "Overdue": "Past-due renewals or maturities requiring immediate RM escalation.",
        "0-30 Days": "Immediate cashflow maturing within 30 days — act this week to retain inflows.",
        "31-60 Days": "Upcoming renewals and maturities in the 31-60 day window for proactive pitch prep.",
        "61-90 Days": "Early visibility into 61-90 day maturities to plan FD rollovers or STP deployments.",
    }
    b_cols = st.columns(4)
    for col, b_name in zip(b_cols, bucket_names):
        sub = cal_df[cal_df["Horizon_Bucket"] == b_name]
        col.metric(b_name, f"{len(sub)} events", format_inr(sub["Amount_INR"].sum()), help=bucket_helps[b_name])

    # Stacked Horizon Timeline Chart
    chart_df = cal_df[cal_df["Horizon_Bucket"].isin(bucket_names + ["90+ Days"])]
    grp = chart_df.groupby(["Horizon_Bucket", "Event_Type"], as_index=False)["Amount_INR"].sum()
    if not grp.empty:
        fig_cal = px.bar(
            grp, x="Horizon_Bucket", y="Amount_INR", color="Event_Type", barmode="stack",
            category_orders={"Horizon_Bucket": bucket_names + ["90+ Days"]},
            color_discrete_map={
                "FD Maturity": "#1E3A5F",
                "Insurance Renewal": "#F59E0B",
                "Redemption / Dividend Idle Cash": "#10B981",
            },
            title="Upcoming Value by Horizon Window & Event Type (INR)",
        )
        fig_cal.update_layout(height=340, margin=dict(t=40, b=20, l=20, r=20))
        st.plotly_chart(fig_cal, use_container_width=True)

    # Checklist Filters
    st.subheader("RM Proactive Follow-Up Checklist")
    fc1, fc2, fc3 = st.columns(3)
    ev_options_06 = sorted(cal_df["Event_Type"].dropna().astype(str).unique())
    rm_options_06 = sorted(cal_df["RM_Name"].dropna().astype(str).unique())
    bkt_pick = fc1.multiselect("Horizon Bucket", bucket_names + ["90+ Days"], default=["Overdue", "0-30 Days"])
    ev_pick = fc2.multiselect("Event Type", ev_options_06, default=ev_options_06)
    rm_pick = fc3.multiselect("RM", rm_options_06, default=rm_options_06)

    checklist = cal_df[
        cal_df["Horizon_Bucket"].isin(bkt_pick)
        & cal_df["Event_Type"].astype(str).isin(ev_pick)
        & cal_df["RM_Name"].astype(str).isin(rm_pick)
    ].drop(columns=["Due_Date_Parsed"], errors="ignore")

    if not cal_df.empty:
        tot_pipe_06 = float(cal_df["Amount_INR"].sum())
        urgent_df_06 = cal_df[cal_df["Horizon_Bucket"].isin(["Overdue", "0-30 Days"])]
        overdue_df_06 = cal_df[cal_df["Horizon_Bucket"] == "Overdue"]
        urgent_amt_06 = float(urgent_df_06["Amount_INR"].sum())
        urgent_share_06 = round(urgent_amt_06 / tot_pipe_06 * 100.0, 1) if tot_pipe_06 > 0 else 0.0
        pending_06 = int((cal_df["Followup_Status"] == "Pending").sum())
        rm_urgent = urgent_df_06.groupby("RM_Name")["Amount_INR"].sum().sort_values(ascending=False) if not urgent_df_06.empty else pd.Series(dtype=float)
        lead_rm_06 = f"{rm_urgent.index[0]} ({format_inr(rm_urgent.iloc[0])})" if not rm_urgent.empty else "the RM team"
        render_business_commentary(
            [
                (
                    "Immediate Cashflow Wave",
                    f"{format_inr(urgent_amt_06)} ({urgent_share_06:.1f}% of total pipeline) falls in Overdue or 0-30 Days as of {ref_date.isoformat()} — proactive outreach prevents outflows to savings accounts.",
                ),
                (
                    "Overdue & Pending Escalation",
                    f"{len(overdue_df_06)} events are currently Overdue ({format_inr(overdue_df_06['Amount_INR'].sum())}) and {pending_06} total events remain Pending follow-up.",
                ),
                (
                    "RM Reinvestment Focus & Filtered View",
                    f"{lead_rm_06} holds the largest urgent <=30-day book. Your current checklist filter shows {len(checklist)} events worth {format_inr(checklist['Amount_INR'].sum())}.",
                ),
            ],
            f"Hold a weekly Monday renewal huddle to close all {len(urgent_df_06)} Overdue + 0-30d items; pitch FD rollovers or Liquid-to-Equity STPs for idle cash before due dates.",
        )

    st.dataframe(checklist, use_container_width=True, hide_index=True)
    st.download_button(
        "Download Follow-Up Checklist (CSV)",
        data=checklist.to_csv(index=False).encode("utf-8"),
        file_name="06_renewal_maturity_checklist.csv",
        mime="text/csv",
    )


# ===========================================================================
# 07 | LEAD-TO-AUM FUNNEL & KYC SCORECARD — Funnel + SLA Bottlenecks
# ===========================================================================
elif page == PAGES[7]:
    st.title("07 | RM Lead-to-AUM Funnel & KYC Turnaround Scorecard")
    st.caption("Conversion Funnel & SLA Bottleneck Monitor — expose NACH/KYC approval delays slowing down AUM closures.")

    data_07, _ = render_data_toolbar(
        "mis07",
        [("leads", "Lead Funnel & KYC Log", datasets["07_lead_funnel_kyc"], "Input_Leads")],
        EXCEL_DIR / "07_Lead_to_AUM_Funnel_KYC_Scorecard.xlsx",
    )

    sla_days = st.slider("KYC Turnaround SLA Limit (Days)", 2, 10, 5)

    try:
        leads_enriched, funnel_df, rm_score = analyze_lead_funnel(data_07["leads"], kyc_sla_days=sla_days)
    except ValueError as err:
        st.error(str(err))
        st.stop()

    raw_ld = data_07["leads"][data_07["leads"]["Lead_ID"].notna() & (data_07["leads"]["Lead_ID"].astype(str).str.strip() != "")]
    raw_ld_aum = float(pd.to_numeric(raw_ld["Expected_AUM_INR"], errors="coerce").fillna(0).sum())
    closed_aum_07 = float(leads_enriched.loc[leads_enriched["Current_Stage"] == "Invested / Closed", "Expected_AUM_INR"].sum()) if not leads_enriched.empty else 0.0
    recon_ok_07, recon_df_07 = reconcile_totals([
        ("Total Active Leads", len(raw_ld), int(rm_score["Total_Leads"].sum()) if not rm_score.empty else 0),
        ("Closed AUM Won (INR)", closed_aum_07, float(rm_score["Closed_AUM_INR"].sum()) if not rm_score.empty else 0.0),
        ("Total Pipeline Expected AUM (INR)", raw_ld_aum, float(leads_enriched["Expected_AUM_INR"].sum()) if not leads_enriched.empty else 0.0),
    ])
    render_reconciliation_badge(recon_ok_07, recon_df_07)

    total_leads_07 = len(leads_enriched)
    closed_cnt_07 = int((leads_enriched["Current_Stage"] == "Invested / Closed").sum()) if not leads_enriched.empty else 0
    conv_rate_07 = round(closed_cnt_07 / total_leads_07 * 100.0, 1) if total_leads_07 > 0 else 0.0
    valid_kyc = leads_enriched["KYC_Turnaround_Days"].dropna() if not leads_enriched.empty else pd.Series(dtype=float)
    avg_kyc_07 = round(float(valid_kyc.mean()), 1) if not valid_kyc.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Active Leads", f"{total_leads_07:,}", help="All prospects tracked in the CRM funnel from inquiry to closed AUM.")
    k2.metric("Conversion Rate", f"{conv_rate_07:.1f}%", help="Percentage of tracked leads converted into Invested / Closed AUM.")
    k3.metric("Avg KYC Turnaround", f"{avg_kyc_07:.1f} days", help=f"Average days from Proposal to KYC Approval; SLA target is <= {sla_days} days.")
    k4.metric("Closed AUM Won", format_inr(closed_aum_07), help="New client AUM successfully onboarded and invested across the team.")

    if not leads_enriched.empty:
        f_left, f_right = st.columns([1, 1])
        fig_fun = go.Figure(
            go.Funnel(
                y=funnel_df["Stage"],
                x=funnel_df["Leads_Reached"],
                textinfo="value+percent initial",
                marker={"color": ["#1E3A5F", "#2B5C8F", "#3B82F6", "#0EA5E9", "#10B981"]},
            )
        )
        fig_fun.update_layout(title="Lead-to-Investment Conversion Funnel", height=360, margin=dict(t=45, b=20, l=20, r=20))
        f_left.plotly_chart(fig_fun, use_container_width=True)

        fig_kyc = px.bar(
            rm_score, x="RM_Name", y="Avg_KYC_Days", color="RM_Name",
            title=f"Average KYC Turnaround Days by RM (SLA Target = {sla_days}d)",
            text="Avg_KYC_Days",
        )
        fig_kyc.add_hline(y=sla_days, line_dash="dash", line_color="#DC2626", annotation_text=f"SLA ({sla_days}d)")
        fig_kyc.update_layout(height=360, showlegend=False, margin=dict(t=45, b=20, l=20, r=20))
        f_right.plotly_chart(fig_kyc, use_container_width=True)

        breach_cnt_07 = int(leads_enriched["KYC_SLA_Status"].str.contains("Breach", na=False).sum())
        kyc_pend_df = leads_enriched[leads_enriched["Current_Stage"] == "KYC / NACH Pending"]
        kyc_appr_df = leads_enriched[leads_enriched["Current_Stage"] == "KYC Approved"]
        tot_pipe_aum_07 = float(leads_enriched["Expected_AUM_INR"].sum())
        render_business_commentary(
            [
                (
                    "Funnel Conversion Health",
                    f"Team closed {closed_cnt_07} of {total_leads_07} leads ({conv_rate_07:.1f}% conversion), winning {format_inr(closed_aum_07)} in new AUM out of {format_inr(tot_pipe_aum_07)} total pipeline.",
                ),
                (
                    "KYC SLA Bottleneck",
                    f"Average KYC turnaround is {avg_kyc_07:.1f} days (SLA target <= {sla_days} days), with {breach_cnt_07} completed KYCs breaching the {sla_days}-day SLA.",
                ),
                (
                    "Stuck Revenue in KYC",
                    f"{len(kyc_pend_df)} prospects holding {format_inr(kyc_pend_df['Expected_AUM_INR'].sum())} in expected AUM are stuck in 'KYC / NACH Pending', plus {len(kyc_appr_df)} KYC-Approved prospects ready to fund.",
                ),
            ],
            f"Assign ops support to clear all {len(kyc_pend_df)} KYC/NACH Pending prospects ({format_inr(kyc_pend_df['Expected_AUM_INR'].sum())}) and immediately close the {len(kyc_appr_df)} KYC-Approved leads — fastest path to new AUM.",
        )

    st.subheader("RM Performance Scorecard")
    st.dataframe(rm_score, use_container_width=True, hide_index=True)

    st.subheader("Stalled KYC / SLA Breach Action Table")
    stalled = leads_enriched[leads_enriched["KYC_SLA_Status"].str.contains("Breach|Pending", na=False)]
    st.dataframe(stalled, use_container_width=True, hide_index=True)
    st.download_button(
        "Download Stalled KYC Follow-Up List (CSV)",
        data=stalled.to_csv(index=False).encode("utf-8"),
        file_name="07_stalled_kyc_action_list.csv",
        mime="text/csv",
    )
