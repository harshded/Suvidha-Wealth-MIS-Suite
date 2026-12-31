"""Shared UI helpers for formatting INR values, reading uploads, and rendering data controls."""

from __future__ import annotations

import html
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st


def format_inr(amount: float) -> str:
    """Format an INR amount cleanly into Crores, Lakhs, or exact Rupees."""
    val = float(amount or 0)
    abs_val = abs(val)
    sign = "-" if val < 0 else ""
    if abs_val >= 1e7:
        return f"{sign}₹{abs_val / 1e7:,.2f} Cr"
    if abs_val >= 1e5:
        return f"{sign}₹{abs_val / 1e5:,.2f} L"
    return f"{sign}₹{abs_val:,.0f}"


def read_uploaded_table(uploaded_file, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """Load an uploaded CSV or Excel file into a cleaned pandas DataFrame."""
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    elif name.endswith((".xlsx", ".xls")):
        if sheet_name:
            try:
                df = pd.read_excel(uploaded_file, sheet_name=sheet_name)
            except ValueError:
                uploaded_file.seek(0)
                df = pd.read_excel(uploaded_file, sheet_name=0)
        else:
            df = pd.read_excel(uploaded_file, sheet_name=0)
    else:
        raise ValueError("Unsupported file type. Please upload a .csv or .xlsx file.")

    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how="all").reset_index(drop=True)


def render_data_toolbar(
    project_key: str,
    table_specs: List[Tuple[str, str, pd.DataFrame, Optional[str]]],
    excel_template_path: Path,
) -> Tuple[Dict[str, pd.DataFrame], bool]:
    """Render a clean, reusable 'Upload Your Own Data' & 'Download Templates' expander.

    Args:
        project_key: Unique key prefix for Streamlit widgets.
        table_specs: List of (key, display_label, default_df, preferred_excel_sheet).
        excel_template_path: Path to the live .xlsx template for 1-click download.

    Returns:
        (active_dfs_dict, using_custom_data_bool)
    """
    active: Dict[str, pd.DataFrame] = {}
    using_custom = False

    with st.expander("Upload Your Own Data (CSV / Excel) or Download Templates", expanded=False):
        st.caption(
            "Explore the pre-loaded synthetic demo data below, or download the sample CSV / live Excel template, "
            "paste your own rows, and upload it back to filter and analyze instantly."
        )
        dl_cols = st.columns(len(table_specs) + 1)
        if excel_template_path.exists():
            dl_cols[0].download_button(
                label="Download Live Excel (.xlsx)",
                data=excel_template_path.read_bytes(),
                file_name=excel_template_path.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{project_key}_dl_xlsx",
                use_container_width=True,
            )
        for idx, (t_key, label, default_df, _) in enumerate(table_specs, start=1):
            dl_cols[idx].download_button(
                label=f"Sample CSV: {label}",
                data=default_df.to_csv(index=False).encode("utf-8"),
                file_name=f"{project_key}_{t_key}.csv",
                mime="text/csv",
                key=f"{project_key}_dl_{t_key}",
                use_container_width=True,
            )

        up_cols = st.columns(len(table_specs))
        for idx, (t_key, label, default_df, sheet_hint) in enumerate(table_specs):
            uploaded = up_cols[idx].file_uploader(
                f"Upload {label} (CSV / XLSX)",
                type=["csv", "xlsx"],
                key=f"{project_key}_up_{t_key}",
            )
            if uploaded is not None:
                try:
                    active[t_key] = read_uploaded_table(uploaded, sheet_name=sheet_hint)
                    using_custom = True
                except Exception as exc:
                    st.error(f"Could not read {label}: {exc}")
                    active[t_key] = default_df.copy()
            else:
                active[t_key] = default_df.copy()

    badge_text = "Custom Uploaded Data Active" if using_custom else "Synthetic Demo Data (Zero Real Client PII)"
    badge_bg = "#DCFCE7" if using_custom else "#EFF6FF"
    badge_fg = "#166534" if using_custom else "#1E40AF"
    st.markdown(
        f'<div style="display:inline-block;padding:4px 12px;border-radius:999px;'
        f'background:{badge_bg};color:{badge_fg};font-size:0.82rem;font-weight:600;margin-bottom:8px;">'
        f"{badge_text}</div>",
        unsafe_allow_html=True,
    )
    return active, using_custom


def render_reconciliation_badge(all_ok: bool, audit_df: pd.DataFrame) -> None:
    """Render a live Data Reconciliation status badge (RECONCILED / CHECK) with audit details."""
    if all_ok:
        bg, fg, border = "#ECFDF5", "#047857", "#A7F3D0"
        label = "RECONCILED"
        note = "Input totals match dashboard summary totals with zero variance."
    else:
        bg, fg, border = "#FEF2F2", "#B91C1C", "#FECACA"
        label = "CHECK"
        note = "Variance detected between raw input totals and summarized dashboard totals."

    st.markdown(
        f"""
        <div style="display:flex;align-items:center;gap:10px;padding:8px 14px;border-radius:8px;
                    background:{bg};border:1px solid {border};margin:6px 0 12px 0;">
            <span style="background:{fg};color:#FFFFFF;padding:2px 10px;border-radius:999px;
                         font-size:0.75rem;font-weight:700;letter-spacing:0.4px;">{label}</span>
            <span style="color:{fg};font-size:0.86rem;font-weight:500;">
                Data Reconciliation: {html.escape(note)}
            </span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    with st.expander("View Data Reconciliation Audit Table", expanded=not all_ok):
        st.dataframe(audit_df, use_container_width=True, hide_index=True)


def render_abc_summary(
    abc_summary: pd.DataFrame,
    title: str,
    item_label: str,
    value_label: str,
    strategy_map: Dict[str, str],
) -> None:
    """Render a compact ABC Pareto (70% / 20% / 10%) visual chart and breakdown table."""
    st.subheader(title)
    if abc_summary.empty:
        st.info("No records available to compute ABC concentration tiers.")
        return

    tier_defs = {
        "A": "Class A (Top 70%)",
        "B": "Class B (Next 20%)",
        "C": "Class C (Bottom 10%)",
    }
    display_df = abc_summary.copy()
    display_df["Tier"] = display_df["ABC_Class"].map(tier_defs)
    display_df["Formatted_Value"] = display_df["Total_Value"].apply(format_inr)
    display_df["Avg_Formatted"] = display_df["Avg_Value"].apply(format_inr)
    display_df["Recommended_Focus"] = display_df["ABC_Class"].map(strategy_map)

    c_chart, c_tbl = st.columns([2, 3])
    fig = px.bar(
        display_df,
        x="Total_Value",
        y="Tier",
        orientation="h",
        color="ABC_Class",
        color_discrete_map={"A": "#1E3A5F", "B": "#3B82F6", "C": "#94A3B8"},
        text=display_df["Value_Share_Pct"].apply(lambda p: f"{p:.1f}%"),
        title=f"{value_label} by ABC Class",
    )
    fig.update_layout(
        height=240,
        showlegend=False,
        margin=dict(t=36, b=16, l=16, r=24),
        xaxis_title=value_label,
        yaxis_title="",
        yaxis=dict(autorange="reversed"),
    )
    c_chart.plotly_chart(fig, use_container_width=True)

    table_view = display_df[
        ["ABC_Class", "Item_Count", "Count_Share_Pct", "Formatted_Value", "Value_Share_Pct", "Avg_Formatted", "Recommended_Focus"]
    ].rename(
        columns={
            "ABC_Class": "Class",
            "Item_Count": item_label,
            "Count_Share_Pct": "Count %",
            "Formatted_Value": value_label,
            "Value_Share_Pct": "Value %",
            "Avg_Formatted": "Avg Value",
            "Recommended_Focus": "Servicing / Action Focus",
        }
    )
    c_tbl.dataframe(table_view, use_container_width=True, hide_index=True)


def render_business_commentary(
    insights: List[Tuple[str, str]],
    recommended_action: str,
) -> None:
    """Render a dynamic Business Interpretation & Recommended Company Action callout box."""
    bullet_html = "".join(
        f'<p style="margin:0 0 6px 0;color:#1F2937;font-size:0.9rem;">'
        f'<strong>{html.escape(label)}:</strong> {html.escape(text)}</p>'
        for label, text in insights
    )
    st.markdown(
        f"""
        <div style="border-left:5px solid #1E3A5F;background:#F8FAFC;border-radius:8px;
                    padding:1rem 1.2rem;margin:0.8rem 0 1rem 0;border-top:1px solid #E2E8F0;
                    border-right:1px solid #E2E8F0;border-bottom:1px solid #E2E8F0;">
            <div style="font-size:0.82rem;font-weight:700;color:#1E3A5F;text-transform:uppercase;
                        letter-spacing:0.5px;margin-bottom:8px;">
                Business Interpretation &amp; Recommended Company Action
            </div>
            {bullet_html}
            <div style="margin-top:10px;padding:8px 12px;background:#ECFDF5;border-left:4px solid #059669;
                        border-radius:6px;color:#065F46;font-size:0.9rem;">
                <strong>Recommended Action:</strong> {html.escape(recommended_action)}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
