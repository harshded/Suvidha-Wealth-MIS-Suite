"""Pytest unit tests for all 7 MIS analytics modules (default synthetic + custom + edge cases)."""

from __future__ import annotations

from datetime import date

import pandas as pd
import pytest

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


@pytest.fixture(scope="module")
def default_data() -> dict[str, pd.DataFrame]:
    return generate_all_datasets(reference_date=date(2026, 1, 15), seed=42)


def test_01_rm_workload_default_and_custom(default_data):
    summary, candidates = analyze_rm_workload(default_data["01_rm_aum_clients"], default_data["01_rm_crm_tasks"])
    assert len(summary) == 3
    assert "OVERLOADED" in set(summary["Workload_Status"])
    assert not candidates.empty

    # Custom uploaded small dataset
    custom_cli = pd.DataFrame([
        {"Client_ID": "C1", "Family_Head": "Test A", "RM_Name": "RM1", "Client_Tier": "Mid-Tier", "AUM_INR": 1_000_000},
        {"Client_ID": "C2", "Family_Head": "Test B", "RM_Name": "RM1", "Client_Tier": "HNI", "AUM_INR": 5_000_000},
        {"Client_ID": "C3", "Family_Head": "Test C", "RM_Name": "RM2", "Client_Tier": "Mid-Tier", "AUM_INR": 2_000_000},
    ])
    custom_tsk = pd.DataFrame([
        {"Task_ID": "T1", "Client_ID": "C1", "RM_Name": "RM1", "Query_Category": "Valuation", "Ticket_Status": "Open", "Turnaround_Hours": 12.0},
    ])
    s2, c2 = analyze_rm_workload(custom_cli, custom_tsk)
    assert s2.loc[s2["RM_Name"] == "RM1", "Workload_Status"].iloc[0] == "OVERLOADED"
    assert len(c2) == 1


def test_02_sip_bounces_priority_rules(default_data):
    merged, rm_sum = analyze_sip_bounces(default_data["02_sip_active_book"], default_data["02_sip_rta_bounces"])
    assert not merged.empty
    assert set(merged["Alert_Priority"]).issubset({"High", "Medium", "Low"})
    assert not rm_sum.empty

    # Custom high-value & repeat bounce rule verification
    sips = pd.DataFrame([
        {"SIP_ID": "S1", "Client_ID": "C1", "Family_Head": "A", "RM_Name": "RM1", "AMC": "HDFC", "Scheme": "Flexi", "Monthly_Amount_INR": 30_000},
        {"SIP_ID": "S2", "Client_ID": "C2", "Family_Head": "B", "RM_Name": "RM1", "AMC": "SBI", "Scheme": "Contra", "Monthly_Amount_INR": 5_000},
    ])
    bounces = pd.DataFrame([
        {"Bounce_ID": "B1", "SIP_ID": "S1", "Bounce_Date": "2026-01-10", "Bounce_Reason": "Insufficient Funds", "Consecutive_Bounces": 1, "Followup_Status": "Pending Call"},
        {"Bounce_ID": "B2", "SIP_ID": "S2", "Bounce_Date": "2026-01-10", "Bounce_Reason": "Insufficient Funds", "Consecutive_Bounces": 2, "Followup_Status": "Pending Call"},
    ])
    m2, _ = analyze_sip_bounces(sips, bounces, high_value_inr=25_000)
    assert list(m2["Alert_Priority"]) == ["High", "High"]


def test_03_cas_wallet_share_threshold(default_data):
    wallet, amc = analyze_cas_wallet_share(default_data["03_internal_mf_holdings"], default_data["03_external_cas_holdings"], threshold_pct=60.0)
    assert not wallet.empty
    assert not amc.empty
    high_rows = wallet[wallet["External_Share_Pct"] > 60.0]
    assert all("Priority" in flag for flag in high_rows["Consolidation_Flag"])


def test_04_cross_sell_product_gaps(default_data):
    gaps, pen = analyze_cross_sell_gaps(
        default_data["04_mf_sip_families"],
        default_data["04_insurance_register"],
        default_data["04_corporate_fd_register"],
    )
    assert len(gaps) == len(default_data["04_mf_sip_families"])
    assert 0 <= pen["ins_pct"] <= 100
    assert 0 <= pen["fd_pct"] <= 100


def test_05_app_adoption_kpis(default_data):
    merged, kpis = analyze_app_adoption(default_data["05_app_usage_log"], default_data["05_inbound_service_requests"], min_quarterly_requests=3)
    assert not merged.empty
    assert 0 <= kpis["adoption_pct"] <= 100
    assert kpis["recoverable_hours_qtr"] >= 0


def test_06_renewal_calendar_buckets(default_data):
    cal, summary = analyze_renewal_calendar(default_data["06_renewal_maturity_calendar"], reference_date=date(2026, 1, 15))
    assert not cal.empty
    assert not summary.empty
    assert set(cal["Horizon_Bucket"]).issubset({"Overdue", "0-30 Days", "31-60 Days", "61-90 Days", "90+ Days"})


def test_07_lead_funnel_and_sla(default_data):
    enriched, funnel, rm_score = analyze_lead_funnel(default_data["07_lead_funnel_kyc"], kyc_sla_days=5)
    assert not enriched.empty
    assert len(funnel) == 5
    # Funnel counts must be non-increasing
    counts = list(funnel["Leads_Reached"])
    assert counts == sorted(counts, reverse=True)
    assert len(rm_score) == 3


def test_edge_cases_empty_and_missing_columns():
    empty_clients = pd.DataFrame(columns=["Client_ID", "Family_Head", "RM_Name", "Client_Tier", "AUM_INR"])
    empty_tasks = pd.DataFrame(columns=["Task_ID", "Client_ID", "RM_Name", "Query_Category", "Ticket_Status", "Turnaround_Hours"])
    s, c = analyze_rm_workload(empty_clients, empty_tasks)
    assert s.empty and c.empty

    # Empty DataFrame output schemas across modules 02-07
    m_bnc, rm_bnc = analyze_sip_bounces(
        pd.DataFrame(columns=["SIP_ID", "Client_ID", "Family_Head", "RM_Name", "AMC", "Scheme", "Monthly_Amount_INR"]),
        pd.DataFrame(columns=["Bounce_ID", "SIP_ID", "Bounce_Date", "Bounce_Reason", "Consecutive_Bounces", "Followup_Status"]),
    )
    assert "Alert_Priority" in m_bnc.columns and rm_bnc.empty

    m_cas, _ = analyze_cas_wallet_share(
        pd.DataFrame(columns=["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Internal_MF_Value_INR"]),
        pd.DataFrame(columns=["Client_ID", "External_AMC", "External_MF_Value_INR"]),
    )
    assert "External_Share_Pct" in m_cas.columns

    m_gap, _ = analyze_cross_sell_gaps(
        pd.DataFrame(columns=["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Client_Tier", "Monthly_SIP_INR", "MF_AUM_INR"]),
        pd.DataFrame(columns=["PAN_Masked"]),
        pd.DataFrame(columns=["PAN_Masked"]),
    )
    assert "Cross_Sell_Gap" in m_gap.columns

    m_app, app_kpis = analyze_app_adoption(
        pd.DataFrame(columns=["Client_ID", "Family_Head", "RM_Name", "App_Status", "Monthly_Logins"]),
        pd.DataFrame(columns=["Client_ID", "Primary_Request_Type", "Quarterly_Requests", "Avg_Handling_Mins"]),
    )
    assert "Onboarding_Priority" in m_app.columns and "recoverable_hours_week" in app_kpis

    m_cal, _ = analyze_renewal_calendar(
        pd.DataFrame(columns=["Event_ID", "Client_ID", "Family_Head", "RM_Name", "Event_Type", "Product_Provider", "Amount_INR", "Due_Date", "Followup_Status"])
    )
    assert "Horizon_Bucket" in m_cal.columns

    m_ld, _, rm_ld = analyze_lead_funnel(
        pd.DataFrame(columns=["Lead_ID", "Prospect_Name", "RM_Name", "Lead_Source", "Current_Stage", "Proposal_Date", "KYC_Approved_Date", "Closed_Date", "Expected_AUM_INR"])
    )
    assert "KYC_SLA_Status" in m_ld.columns and "KYC_Pending" in rm_ld.columns

    bad_df = pd.DataFrame([{"Wrong_Col": 1}])
    with pytest.raises(ValueError, match="missing required column"):
        analyze_renewal_calendar(bad_df)


def test_abc_analysis_synthetic_and_boundaries(default_data):
    # Verify on Dashboards 01, 02, and 03 default datasets
    cli_abc, cli_sum = compute_abc_analysis(default_data["01_rm_aum_clients"], "AUM_INR", id_col="Client_ID")
    assert set(cli_abc["ABC_Class"]).issubset({"A", "B", "C"})
    assert int(cli_sum["Item_Count"].sum()) == len(default_data["01_rm_aum_clients"])
    assert pytest.approx(cli_sum["Total_Value"].sum(), rel=1e-6) == default_data["01_rm_aum_clients"]["AUM_INR"].sum()

    sip_abc, sip_sum = compute_abc_analysis(default_data["02_sip_active_book"], "Monthly_Amount_INR", id_col="SIP_ID")
    assert int(sip_sum["Item_Count"].sum()) == len(default_data["02_sip_active_book"])
    assert pytest.approx(sip_sum["Total_Value"].sum(), rel=1e-6) == default_data["02_sip_active_book"]["Monthly_Amount_INR"].sum()

    wallet, _ = analyze_cas_wallet_share(default_data["03_internal_mf_holdings"], default_data["03_external_cas_holdings"])
    _, cas_sum = compute_abc_analysis(wallet, "External_MF_Value_INR", id_col="Client_ID")
    assert int(cas_sum["Item_Count"].sum()) == len(wallet)
    assert pytest.approx(cas_sum["Total_Value"].sum(), rel=1e-6) == wallet["External_MF_Value_INR"].sum()

    # Exact 70% / 90% boundary test (with ties matching Excel SUMIF >= logic)
    exact = pd.DataFrame([
        {"ID": "1", "Val": 50},  # 50% -> A
        {"ID": "2", "Val": 20},  # 70% -> A
        {"ID": "3", "Val": 10},  # 90% (tied with ID 4) -> B
        {"ID": "4", "Val": 10},  # 90% -> B
        {"ID": "5", "Val": 6},   # 96% -> C
        {"ID": "6", "Val": 4},   # 100% -> C
    ])
    enriched, summary = compute_abc_analysis(exact, "Val", id_col="ID")
    cls_by_id = dict(zip(enriched["ID"], enriched["ABC_Class"]))
    assert cls_by_id == {"1": "A", "2": "A", "3": "B", "4": "B", "5": "C", "6": "C"}
    assert list(summary["Item_Count"]) == [2, 2, 2]
    assert list(summary["Value_Share_Pct"]) == [70.0, 20.0, 10.0]


def test_abc_analysis_empty_and_zero_edge_cases():
    empty_df = pd.DataFrame(columns=["Client_ID", "AUM_INR"])
    enriched, summary = compute_abc_analysis(empty_df, "AUM_INR", id_col="Client_ID")
    assert enriched.empty and "ABC_Class" in enriched.columns and "Cumulative_Value_Pct" in enriched.columns
    assert summary.empty and "Value_Share_Pct" in summary.columns

    zero_df = pd.DataFrame([{"Client_ID": "C1", "AUM_INR": 0}, {"Client_ID": "C2", "AUM_INR": 0}])
    z_enr, z_sum = compute_abc_analysis(zero_df, "AUM_INR", id_col="Client_ID")
    assert len(z_enr) == 2
    assert z_sum["Value_Share_Pct"].sum() == 0.0

    # Non-numeric strings and blank ID rows should be coerced/dropped cleanly
    dirty_df = pd.DataFrame([
        {"Client_ID": "C1", "AUM_INR": "100"},
        {"Client_ID": "C2", "AUM_INR": "N/A"},
        {"Client_ID": "", "AUM_INR": "9999"},
    ])
    d_enr, d_sum = compute_abc_analysis(dirty_df, "AUM_INR", id_col="Client_ID")
    assert len(d_enr) == 2
    assert float(d_sum["Total_Value"].sum()) == 100.0

    with pytest.raises(ValueError, match="missing required column"):
        compute_abc_analysis(pd.DataFrame([{"X": 1}]), "AUM_INR")


def test_reconcile_totals_reconciled_and_check():
    ok, df_ok = reconcile_totals([
        ("Total Families", 100, 100),
        ("Total AUM", 1250000.00, 1250000.004),
        ("Zero/None Check", None, 0.0),
    ])
    assert ok is True
    assert list(df_ok["Status"]) == ["RECONCILED", "RECONCILED", "RECONCILED"]

    not_ok, df_bad = reconcile_totals([
        ("Total Families", 100, 100),
        ("Total AUM", 1250000.00, 1200000.00),
        ("Exact Tolerance Boundary", 100.00, 100.01),
    ])
    assert not_ok is False
    assert list(df_bad["Status"]) == ["RECONCILED", "CHECK", "CHECK"]
    assert df_bad.loc[1, "Variance"] == 50000.0

    empty_ok, empty_df = reconcile_totals([])
    assert empty_ok is True
    assert empty_df.empty and set(empty_df.columns) == {"Check", "Input_Total", "Summary_Total", "Variance", "Status"}
