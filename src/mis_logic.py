"""Core analytics and data-validation logic for all 7 Wealth MIS Dashboards.

Designed at a clean, intermediate Python/pandas level so every calculation
mirrors the corresponding Excel MIS template and can be tested independently.
"""

from __future__ import annotations

from datetime import date
from typing import Dict, Iterable, Tuple

import pandas as pd


def validate_columns(df: pd.DataFrame, required: Iterable[str], dataset_label: str) -> None:
    """Raise a user-friendly ValueError if any required columns are missing."""
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError(
            f"{dataset_label} is missing required column(s): {', '.join(missing)}. "
            f"Expected columns: {', '.join(required)}."
        )


def _drop_blank_rows(df: pd.DataFrame, key_col: str) -> pd.DataFrame:
    """Remove trailing blank or formula-only rows where the primary key column is empty."""
    if df.empty or key_col not in df.columns:
        return df.copy()
    mask = df[key_col].notna() & (df[key_col].astype(str).str.strip() != "")
    return df.loc[mask].reset_index(drop=True)


# ---------------------------------------------------------------------------
# Shared Helpers: ABC Analysis (70/20/10 Pareto) & Data Reconciliation
# ---------------------------------------------------------------------------
def compute_abc_analysis(
    df: pd.DataFrame,
    value_col: str,
    id_col: str | None = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Classify rows into ABC tiers (A <= 70%, B 70-90%, C > 90% cumulative value).

    Matches the Excel template formula:
        Cumulative_% = SUMIF(values, ">=" & row_val) / SUM(values)
        ABC_Class    = A if <= 0.70, B if <= 0.90, else C
    """
    required = [value_col] + ([id_col] if id_col else [])
    validate_columns(df, required, "ABC Analysis input")

    work = _drop_blank_rows(df, id_col) if id_col else df.copy()
    summary_cols = [
        "ABC_Class",
        "Item_Count",
        "Count_Share_Pct",
        "Total_Value",
        "Value_Share_Pct",
        "Avg_Value",
    ]
    if work.empty:
        empty_enriched = work.copy()
        empty_enriched["Cumulative_Value_Pct"] = pd.Series(dtype=float)
        empty_enriched["ABC_Class"] = pd.Series(dtype=object)
        return empty_enriched, pd.DataFrame(columns=summary_cols)

    work = work.copy()
    work[value_col] = pd.to_numeric(work[value_col], errors="coerce").fillna(0.0)
    total_val = float(work[value_col].sum())

    if total_val == 0.0:
        cum_ratio = pd.Series(0.0, index=work.index)
    else:
        # Exact equivalent of Excel SUMIF(range, ">=" & val) / SUM(range)
        val_sums = work.groupby(value_col)[value_col].sum().sort_index(ascending=False)
        cum_map = (val_sums.cumsum() / total_val).to_dict()
        cum_ratio = work[value_col].map(cum_map)

    work["Cumulative_Value_Pct"] = (cum_ratio * 100.0).round(1)
    work["ABC_Class"] = cum_ratio.apply(
        lambda r: "A" if r <= 0.70 else ("B" if r <= 0.90 else "C")
    )
    work = work.sort_values(value_col, ascending=False).reset_index(drop=True)

    total_count = len(work)
    rows = []
    for cls in ("A", "B", "C"):
        sub = work[work["ABC_Class"] == cls]
        cnt = int(len(sub))
        val = float(sub[value_col].sum())
        rows.append(
            {
                "ABC_Class": cls,
                "Item_Count": cnt,
                "Count_Share_Pct": round(cnt / total_count * 100.0, 1) if total_count else 0.0,
                "Total_Value": round(val, 2),
                "Value_Share_Pct": round(val / total_val * 100.0, 1) if total_val else 0.0,
                "Avg_Value": round(val / cnt, 2) if cnt else 0.0,
            }
        )
    summary_df = pd.DataFrame(rows, columns=summary_cols)
    return work, summary_df


def reconcile_totals(
    checks: Iterable[Tuple[str, float, float]],
    tolerance: float = 0.01,
) -> Tuple[bool, pd.DataFrame]:
    """Compare input grand totals against dashboard summary totals (RECONCILED / CHECK)."""
    rows = []
    for label, input_total, summary_total in checks:
        in_val = float(input_total or 0.0)
        sum_val = float(summary_total or 0.0)
        variance = round(abs(in_val - sum_val), 4)
        status = "RECONCILED" if variance < tolerance else "CHECK"
        rows.append(
            {
                "Check": label,
                "Input_Total": round(in_val, 2),
                "Summary_Total": round(sum_val, 2),
                "Variance": variance,
                "Status": status,
            }
        )

    cols = ["Check", "Input_Total", "Summary_Total", "Variance", "Status"]
    audit_df = pd.DataFrame(rows, columns=cols)
    all_ok = bool((audit_df["Status"] == "RECONCILED").all()) if not audit_df.empty else True
    return all_ok, audit_df


# ---------------------------------------------------------------------------
# 1. SFS-MIS-01: 3-RM Workload & Client Allocation Tracker
# ---------------------------------------------------------------------------
def analyze_rm_workload(
    clients_df: pd.DataFrame,
    tasks_df: pd.DataFrame,
    overload_share_pct: float = 40.0,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Compute per-RM workload scorecard and mid-tier rebalancing candidates."""
    validate_columns(clients_df, ["Client_ID", "Family_Head", "RM_Name", "Client_Tier", "AUM_INR"], "Clients table")
    validate_columns(tasks_df, ["Task_ID", "Client_ID", "RM_Name", "Query_Category", "Ticket_Status", "Turnaround_Hours"], "CRM Tasks table")

    cli = _drop_blank_rows(clients_df, "Client_ID")
    tsk = _drop_blank_rows(tasks_df, "Task_ID")

    if cli.empty:
        empty_summary = pd.DataFrame(
            columns=["RM_Name", "Families", "Family_Share_Pct", "Total_AUM_INR", "Open_Tickets", "Total_Tickets", "Avg_TAT_Hours", "MidTier_Count", "Workload_Status"]
        )
        return empty_summary, cli.copy()

    cli["AUM_INR"] = pd.to_numeric(cli["AUM_INR"], errors="coerce").fillna(0)
    tsk["Turnaround_Hours"] = pd.to_numeric(tsk["Turnaround_Hours"], errors="coerce")

    rm_cli = cli.groupby("RM_Name", as_index=False).agg(
        Families=("Client_ID", "count"),
        Total_AUM_INR=("AUM_INR", "sum"),
        MidTier_Count=("Client_Tier", lambda s: (s == "Mid-Tier").sum()),
    )
    total_fams = rm_cli["Families"].sum()
    rm_cli["Family_Share_Pct"] = (rm_cli["Families"] / total_fams * 100).round(1) if total_fams else 0.0

    if not tsk.empty:
        rm_tsk = tsk.groupby("RM_Name", as_index=False).agg(
            Total_Tickets=("Task_ID", "count"),
            Open_Tickets=("Ticket_Status", lambda s: (s == "Open").sum()),
            Avg_TAT_Hours=("Turnaround_Hours", "mean"),
        )
        rm_tsk["Avg_TAT_Hours"] = rm_tsk["Avg_TAT_Hours"].fillna(0).round(1)
    else:
        rm_tsk = pd.DataFrame(columns=["RM_Name", "Total_Tickets", "Open_Tickets", "Avg_TAT_Hours"])

    summary = rm_cli.merge(rm_tsk, on="RM_Name", how="left").fillna(
        {"Total_Tickets": 0, "Open_Tickets": 0, "Avg_TAT_Hours": 0.0}
    )
    summary["Total_Tickets"] = summary["Total_Tickets"].astype(int)
    summary["Open_Tickets"] = summary["Open_Tickets"].astype(int)

    def _status(share: float) -> str:
        if share > overload_share_pct:
            return "OVERLOADED"
        if share < 25.0:
            return "CAPACITY AVAILABLE"
        return "BALANCED"

    summary["Workload_Status"] = summary["Family_Share_Pct"].apply(_status)
    summary = summary.sort_values("Families", ascending=False).reset_index(drop=True)

    overloaded_rms = set(summary.loc[summary["Workload_Status"] == "OVERLOADED", "RM_Name"])
    candidates = cli[(cli["RM_Name"].isin(overloaded_rms)) & (cli["Client_Tier"] == "Mid-Tier")].copy()
    candidates = candidates.sort_values("AUM_INR", ascending=False).reset_index(drop=True)
    return summary, candidates


# ---------------------------------------------------------------------------
# 2. SFS-MIS-02: Daily SIP Bounce & Retention Alert Dashboard
# ---------------------------------------------------------------------------
def analyze_sip_bounces(
    sips_df: pd.DataFrame,
    bounces_df: pd.DataFrame,
    high_value_inr: int = 25_000,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Merge RTA bounce feed with active SIP book and assign High/Medium/Low priority."""
    validate_columns(sips_df, ["SIP_ID", "Client_ID", "Family_Head", "RM_Name", "AMC", "Scheme", "Monthly_Amount_INR"], "SIP Book")
    validate_columns(bounces_df, ["Bounce_ID", "SIP_ID", "Bounce_Date", "Bounce_Reason", "Consecutive_Bounces", "Followup_Status"], "RTA Bounces")

    sips_clean = _drop_blank_rows(sips_df, "SIP_ID")
    bnc_clean = _drop_blank_rows(bounces_df, "Bounce_ID")

    if bnc_clean.empty:
        empty_merged = pd.DataFrame(
            columns=[
                "Bounce_ID", "SIP_ID", "Bounce_Date", "Bounce_Reason",
                "Consecutive_Bounces", "Followup_Status", "Client_ID",
                "Family_Head", "RM_Name", "AMC", "Scheme",
                "Monthly_Amount_INR", "Alert_Priority",
            ]
        )
        return empty_merged, pd.DataFrame(columns=["RM_Name", "Total_Bounces", "High_Priority", "Pending_Calls", "Monthly_SIP_At_Risk_INR"])

    merged = bnc_clean.merge(
        sips_clean[["SIP_ID", "Client_ID", "Family_Head", "RM_Name", "AMC", "Scheme", "Monthly_Amount_INR"]],
        on="SIP_ID",
        how="left",
    )
    merged["RM_Name"] = merged["RM_Name"].fillna("Unmapped")
    merged["Monthly_Amount_INR"] = pd.to_numeric(merged["Monthly_Amount_INR"], errors="coerce").fillna(0)
    merged["Consecutive_Bounces"] = pd.to_numeric(merged["Consecutive_Bounces"], errors="coerce").fillna(1).astype(int)

    def _priority(row: pd.Series) -> str:
        if row["Consecutive_Bounces"] >= 2 or row["Monthly_Amount_INR"] >= high_value_inr:
            return "High"
        if row["Monthly_Amount_INR"] >= 15_000:
            return "Medium"
        return "Low"

    merged["Alert_Priority"] = merged.apply(_priority, axis=1)
    prio_rank = {"High": 0, "Medium": 1, "Low": 2}
    merged["_rank"] = merged["Alert_Priority"].map(prio_rank)
    merged = merged.sort_values(["_rank", "Monthly_Amount_INR"], ascending=[True, False]).drop(columns=["_rank"]).reset_index(drop=True)

    rm_summary = merged.groupby("RM_Name", as_index=False).agg(
        Total_Bounces=("Bounce_ID", "count"),
        High_Priority=("Alert_Priority", lambda s: (s == "High").sum()),
        Pending_Calls=("Followup_Status", lambda s: (s == "Pending Call").sum()),
        Monthly_SIP_At_Risk_INR=("Monthly_Amount_INR", "sum"),
    )
    return merged, rm_summary


# ---------------------------------------------------------------------------
# 3. SFS-MIS-03: External CAS & MF Wallet-Share Opportunity Tracker
# ---------------------------------------------------------------------------
def analyze_cas_wallet_share(
    internal_df: pd.DataFrame,
    external_df: pd.DataFrame,
    threshold_pct: float = 60.0,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Compare internal vs external MF AUM per family and flag >threshold_pct opportunities."""
    validate_columns(internal_df, ["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Internal_MF_Value_INR"], "Internal MF Holdings")
    validate_columns(external_df, ["Client_ID", "External_AMC", "External_MF_Value_INR"], "External CAS Holdings")

    int_clean = _drop_blank_rows(internal_df, "Client_ID")
    ext_clean = _drop_blank_rows(external_df, "Client_ID")

    if int_clean.empty:
        empty_wallet = pd.DataFrame(
            columns=[
                "Client_ID", "PAN_Masked", "Family_Head", "RM_Name",
                "Internal_MF_Value_INR", "External_MF_Value_INR", "External_AMCs",
                "Total_MF_Wallet_INR", "External_Share_Pct", "Consolidation_Flag",
            ]
        )
        return empty_wallet, pd.DataFrame(columns=["External_AMC", "External_MF_Value_INR"])

    int_clean["Internal_MF_Value_INR"] = pd.to_numeric(int_clean["Internal_MF_Value_INR"], errors="coerce").fillna(0)
    ext_clean["External_MF_Value_INR"] = pd.to_numeric(ext_clean["External_MF_Value_INR"], errors="coerce").fillna(0)

    ext_by_client = ext_clean.groupby("Client_ID", as_index=False).agg(
        External_MF_Value_INR=("External_MF_Value_INR", "sum"),
        External_AMCs=("External_AMC", lambda s: ", ".join(sorted(set(s.astype(str))))),
    )

    merged = int_clean.merge(ext_by_client, on="Client_ID", how="left")
    merged["External_MF_Value_INR"] = merged["External_MF_Value_INR"].fillna(0)
    merged["External_AMCs"] = merged["External_AMCs"].fillna("None")
    merged["Total_MF_Wallet_INR"] = merged["Internal_MF_Value_INR"] + merged["External_MF_Value_INR"]
    merged["External_Share_Pct"] = merged.apply(
        lambda r: round(r["External_MF_Value_INR"] / r["Total_MF_Wallet_INR"] * 100, 1) if r["Total_MF_Wallet_INR"] > 0 else 0.0,
        axis=1,
    )
    merged["Consolidation_Flag"] = merged["External_Share_Pct"].apply(
        lambda p: f"Priority (>{int(threshold_pct)}% External)" if p > threshold_pct else "Standard"
    )
    merged = merged.sort_values("External_MF_Value_INR", ascending=False).reset_index(drop=True)

    amc_summary = (
        ext_clean.groupby("External_AMC", as_index=False)["External_MF_Value_INR"]
        .sum()
        .sort_values("External_MF_Value_INR", ascending=False)
        .reset_index(drop=True)
    )
    return merged, amc_summary


# ---------------------------------------------------------------------------
# 4. SFS-MIS-04: Cross-Sell Product Gap Matrix
# ---------------------------------------------------------------------------
def analyze_cross_sell_gaps(
    mf_df: pd.DataFrame,
    ins_df: pd.DataFrame,
    fd_df: pd.DataFrame,
) -> Tuple[pd.DataFrame, Dict[str, float]]:
    """Map family-head PANs across MF, Insurance, and Corporate FD registers."""
    validate_columns(mf_df, ["Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Client_Tier", "Monthly_SIP_INR", "MF_AUM_INR"], "MF Families")
    validate_columns(ins_df, ["PAN_Masked"], "Insurance Register")
    validate_columns(fd_df, ["PAN_Masked"], "Corporate FD Register")

    df = _drop_blank_rows(mf_df, "PAN_Masked")
    if df.empty:
        empty_gaps = pd.DataFrame(
            columns=[
                "Client_ID", "PAN_Masked", "Family_Head", "RM_Name", "Client_Tier",
                "Monthly_SIP_INR", "MF_AUM_INR", "Has_MF_SIP", "Has_Insurance",
                "Has_Corp_FD", "Cross_Sell_Gap", "Warm_Lead_Score",
            ]
        )
        return empty_gaps, {"mf_pct": 0.0, "ins_pct": 0.0, "fd_pct": 0.0}

    df["Monthly_SIP_INR"] = pd.to_numeric(df["Monthly_SIP_INR"], errors="coerce").fillna(0)
    df["MF_AUM_INR"] = pd.to_numeric(df["MF_AUM_INR"], errors="coerce").fillna(0)

    ins_pans = set(ins_df["PAN_Masked"].dropna().astype(str).str.strip().str.upper())
    fd_pans = set(fd_df["PAN_Masked"].dropna().astype(str).str.strip().str.upper())

    df["Has_MF_SIP"] = "Yes"
    norm_pans = df["PAN_Masked"].astype(str).str.strip().str.upper()
    df["Has_Insurance"] = norm_pans.apply(lambda p: "Yes" if p in ins_pans else "No")
    df["Has_Corp_FD"] = norm_pans.apply(lambda p: "Yes" if p in fd_pans else "No")

    def _gap(row: pd.Series) -> str:
        if row["Has_Insurance"] == "No" and row["Has_Corp_FD"] == "No":
            return "SIP-Only (Needs Ins + FD)"
        if row["Has_Insurance"] == "No":
            return "Missing Insurance"
        if row["Has_Corp_FD"] == "No":
            return "Missing Corporate FD"
        return "Fully Covered"

    df["Cross_Sell_Gap"] = df.apply(_gap, axis=1)
    df["Warm_Lead_Score"] = (
        (df["Has_Insurance"] == "No").astype(int) * 50
        + (df["Has_Corp_FD"] == "No").astype(int) * 25
        + (df["Monthly_SIP_INR"] >= 25_000).astype(int) * 25
    )
    df = df.sort_values(["Warm_Lead_Score", "MF_AUM_INR"], ascending=[False, False]).reset_index(drop=True)

    n = len(df)
    penetration = {
        "mf_pct": 100.0,
        "ins_pct": round((df["Has_Insurance"] == "Yes").sum() / n * 100, 1),
        "fd_pct": round((df["Has_Corp_FD"] == "Yes").sum() / n * 100, 1),
    }
    return df, penetration


# ---------------------------------------------------------------------------
# 5. SFS-MIS-05: Client App Adoption & Self-Service Dashboard
# ---------------------------------------------------------------------------
def analyze_app_adoption(
    app_df: pd.DataFrame,
    requests_df: pd.DataFrame,
    min_quarterly_requests: int = 3,
) -> Tuple[pd.DataFrame, Dict[str, float]]:
    """Combine app activation logs with inbound manual statement/valuation requests."""
    validate_columns(app_df, ["Client_ID", "Family_Head", "RM_Name", "App_Status", "Monthly_Logins"], "App Usage Log")
    validate_columns(requests_df, ["Client_ID", "Primary_Request_Type", "Quarterly_Requests", "Avg_Handling_Mins"], "Inbound Requests Log")

    app_clean = _drop_blank_rows(app_df, "Client_ID")
    req = _drop_blank_rows(requests_df, "Client_ID")

    if app_clean.empty:
        empty_app = pd.DataFrame(
            columns=[
                "Client_ID", "Family_Head", "RM_Name", "App_Status", "Monthly_Logins",
                "Primary_Request_Type", "Quarterly_Requests", "Total_RM_Mins", "Onboarding_Priority",
            ]
        )
        return empty_app, {
            "adoption_pct": 0.0,
            "recoverable_hours_qtr": 0.0,
            "recoverable_hours_week": 0.0,
            "high_freq_callers": 0,
        }

    req["Quarterly_Requests"] = pd.to_numeric(req["Quarterly_Requests"], errors="coerce").fillna(0)
    req["Avg_Handling_Mins"] = pd.to_numeric(req["Avg_Handling_Mins"], errors="coerce").fillna(0)
    req["Total_RM_Mins"] = req["Quarterly_Requests"] * req["Avg_Handling_Mins"]

    req_agg = req.groupby("Client_ID", as_index=False).agg(
        Primary_Request_Type=("Primary_Request_Type", "first"),
        Quarterly_Requests=("Quarterly_Requests", "sum"),
        Total_RM_Mins=("Total_RM_Mins", "sum"),
    )

    merged = app_clean.merge(req_agg, on="Client_ID", how="left")
    merged["Primary_Request_Type"] = merged["Primary_Request_Type"].fillna("None")
    merged["Quarterly_Requests"] = merged["Quarterly_Requests"].fillna(0).astype(int)
    merged["Total_RM_Mins"] = merged["Total_RM_Mins"].fillna(0).astype(int)

    def _priority(row: pd.Series) -> str:
        if row["App_Status"] != "Active" and row["Quarterly_Requests"] >= min_quarterly_requests:
            return "High - Onboard Now"
        if row["App_Status"] != "Active":
            return "Inactive"
        return "Self-Service Active"

    merged["Onboarding_Priority"] = merged.apply(_priority, axis=1)
    merged = merged.sort_values("Total_RM_Mins", ascending=False).reset_index(drop=True)

    active_cnt = int((merged["App_Status"] == "Active").sum())
    inactive_mins = float(merged.loc[merged["App_Status"] != "Active", "Total_RM_Mins"].sum())
    kpis = {
        "adoption_pct": round(active_cnt / len(merged) * 100, 1),
        "recoverable_hours_qtr": round(inactive_mins / 60.0, 1),
        "recoverable_hours_week": round(inactive_mins / 60.0 / 13.0, 1),
        "high_freq_callers": int((merged["Onboarding_Priority"] == "High - Onboard Now").sum()),
    }
    return merged, kpis


# ---------------------------------------------------------------------------
# 6. SFS-MIS-06: 30/60/90-Day Renewal, Maturity & Idle-Cash Calendar
# ---------------------------------------------------------------------------
def analyze_renewal_calendar(
    calendar_df: pd.DataFrame,
    reference_date: date | None = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Compute days remaining and 30/60/90-day urgency buckets relative to reference_date."""
    validate_columns(
        calendar_df,
        ["Event_ID", "Client_ID", "Family_Head", "RM_Name", "Event_Type", "Product_Provider", "Amount_INR", "Due_Date", "Followup_Status"],
        "Renewal Calendar",
    )

    df = _drop_blank_rows(calendar_df, "Event_ID")
    if df.empty:
        empty_cal = pd.DataFrame(
            columns=[
                "Event_ID", "Client_ID", "Family_Head", "RM_Name", "Event_Type",
                "Product_Provider", "Amount_INR", "Due_Date", "Followup_Status",
                "Due_Date_Parsed", "Days_Remaining", "Horizon_Bucket",
            ]
        )
        return empty_cal, pd.DataFrame(columns=["Horizon_Bucket", "Event_Count", "Total_Amount_INR"])

    ref = pd.Timestamp(reference_date or date.today())
    df["Amount_INR"] = pd.to_numeric(df["Amount_INR"], errors="coerce").fillna(0)
    df["Due_Date_Parsed"] = pd.to_datetime(df["Due_Date"], errors="coerce")
    df["Days_Remaining"] = (df["Due_Date_Parsed"] - ref).dt.days

    def _bucket(days: float) -> str:
        if pd.isna(days):
            return "Invalid Date"
        if days < 0:
            return "Overdue"
        if days <= 30:
            return "0-30 Days"
        if days <= 60:
            return "31-60 Days"
        if days <= 90:
            return "61-90 Days"
        return "90+ Days"

    df["Horizon_Bucket"] = df["Days_Remaining"].apply(_bucket)
    df = df.sort_values("Days_Remaining", ascending=True).reset_index(drop=True)

    bucket_order = ["Overdue", "0-30 Days", "31-60 Days", "61-90 Days", "90+ Days"]
    summary = (
        df.groupby("Horizon_Bucket", as_index=False)
        .agg(Event_Count=("Event_ID", "count"), Total_Amount_INR=("Amount_INR", "sum"))
    )
    summary["Horizon_Bucket"] = pd.Categorical(summary["Horizon_Bucket"], categories=bucket_order, ordered=True)
    summary = summary.sort_values("Horizon_Bucket").dropna(subset=["Horizon_Bucket"]).reset_index(drop=True)
    return df, summary


# ---------------------------------------------------------------------------
# 7. SFS-MIS-07: RM Lead-to-AUM Funnel & KYC Turnaround Scorecard
# ---------------------------------------------------------------------------
FUNNEL_STAGES = [
    "New Lead",
    "Proposal Shared",
    "KYC / NACH Pending",
    "KYC Approved",
    "Invested / Closed",
]


def analyze_lead_funnel(
    leads_df: pd.DataFrame,
    kyc_sla_days: int = 5,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Compute KYC turnaround, SLA breach flags, stage funnel, and RM scorecard."""
    validate_columns(
        leads_df,
        ["Lead_ID", "Prospect_Name", "RM_Name", "Lead_Source", "Current_Stage", "Proposal_Date", "KYC_Approved_Date", "Closed_Date", "Expected_AUM_INR"],
        "Lead Funnel Table",
    )

    df = _drop_blank_rows(leads_df, "Lead_ID")
    if df.empty:
        empty_leads = pd.DataFrame(
            columns=[
                "Lead_ID", "Prospect_Name", "RM_Name", "Lead_Source", "Current_Stage",
                "Proposal_Date", "KYC_Approved_Date", "Closed_Date", "Expected_AUM_INR",
                "KYC_Turnaround_Days", "KYC_SLA_Status",
            ]
        )
        return (
            empty_leads,
            pd.DataFrame(columns=["Stage", "Leads_Reached"]),
            pd.DataFrame(columns=["RM_Name", "Total_Leads", "KYC_Pending", "Closed_Deals", "Conversion_Rate_Pct", "Avg_KYC_Days", "Closed_AUM_INR"]),
        )

    df["Expected_AUM_INR"] = pd.to_numeric(df["Expected_AUM_INR"], errors="coerce").fillna(0)
    prop_dt = pd.to_datetime(df["Proposal_Date"], errors="coerce")
    kyc_dt = pd.to_datetime(df["KYC_Approved_Date"], errors="coerce")
    df["KYC_Turnaround_Days"] = (kyc_dt - prop_dt).dt.days

    def _sla(row: pd.Series) -> str:
        days = row["KYC_Turnaround_Days"]
        if pd.isna(days):
            return "Pending KYC" if row["Current_Stage"] == "KYC / NACH Pending" else "Not Started"
        return f"SLA Breach (>{kyc_sla_days}d)" if days > kyc_sla_days else "Within SLA"

    df["KYC_SLA_Status"] = df.apply(_sla, axis=1)

    # Cumulative funnel (leads that reached at least each stage)
    stage_idx_map = {s: i for i, s in enumerate(FUNNEL_STAGES)}
    df["_stage_num"] = df["Current_Stage"].map(stage_idx_map).fillna(0)
    funnel_rows = [
        {"Stage": stage, "Leads_Reached": int((df["_stage_num"] >= i).sum())}
        for i, stage in enumerate(FUNNEL_STAGES)
    ]
    funnel_df = pd.DataFrame(funnel_rows)

    df["_closed_aum"] = df["Expected_AUM_INR"].where(df["Current_Stage"] == "Invested / Closed", 0)
    rm_score = df.groupby("RM_Name", as_index=False).agg(
        Total_Leads=("Lead_ID", "count"),
        KYC_Pending=("Current_Stage", lambda s: (s == "KYC / NACH Pending").sum()),
        Closed_Deals=("Current_Stage", lambda s: (s == "Invested / Closed").sum()),
        Avg_KYC_Days=("KYC_Turnaround_Days", "mean"),
        Closed_AUM_INR=("_closed_aum", "sum"),
    )
    rm_score["Conversion_Rate_Pct"] = (rm_score["Closed_Deals"] / rm_score["Total_Leads"] * 100).round(1)
    rm_score["Avg_KYC_Days"] = rm_score["Avg_KYC_Days"].fillna(0).round(1)
    rm_score = rm_score.sort_values("Conversion_Rate_Pct", ascending=False).reset_index(drop=True)

    df = df.drop(columns=["_stage_num", "_closed_aum"])
    return df, funnel_df, rm_score
