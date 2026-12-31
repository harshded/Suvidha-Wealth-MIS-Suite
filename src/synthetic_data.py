"""Synthetic Indian wealth-operations dataset generator for the 7-Dashboard MIS Suite.

All records are 100% synthetic and deterministic (seed=42).
No real client names, PAN numbers, mobile numbers, or folio numbers are used.
"""

from __future__ import annotations

import csv
from datetime import date, timedelta
from pathlib import Path
import random
from typing import Any, Dict, List

RMS = [
    ("Rohan Kulkarni", "Senior RM"),
    ("Priya Deshmukh", "RM"),
    ("Amit Joshi", "RM"),
]

FIRST_NAMES = [
    "Aarav", "Ananya", "Vikram", "Sneha", "Rajesh", "Meera", "Nikhil", "Pooja",
    "Suresh", "Kavita", "Prashant", "Deepa", "Manish", "Swati", "Kiran", "Neha",
    "Sanjay", "Ritu", "Gaurav", "Shruti", "Vivek", "Pallavi", "Ashish", "Sunita",
    "Milind", "Archana", "Sachin", "Madhuri", "Nitin", "Varsha",
]

LAST_NAMES = [
    "Patil", "Kulkarni", "Joshi", "Deshpande", "Sharma", "Mehta", "Nair", "Iyer",
    "Kamble", "Bhatt", "Shah", "Verma", "Chavan", "Gokhale", "Rao", "Sawant",
    "Bhide", "Apte", "Khedkar", "More",
]

AMCS = [
    "HDFC Mutual Fund",
    "ICICI Prudential MF",
    "SBI Mutual Fund",
    "Parag Parikh MF",
    "Mirae Asset MF",
    "Nippon India MF",
    "Axis Mutual Fund",
    "Kotak Mahindra MF",
]

SCHEMES_BY_AMC = {
    "HDFC Mutual Fund": ["HDFC Mid-Cap Opportunities", "HDFC Balanced Advantage"],
    "ICICI Prudential MF": ["ICICI Pru Bluechip Fund", "ICICI Pru Equity & Debt"],
    "SBI Mutual Fund": ["SBI Contra Fund", "SBI Small Cap Fund"],
    "Parag Parikh MF": ["Parag Parikh Flexi Cap", "Parag Parikh ELSS Tax Saver"],
    "Mirae Asset MF": ["Mirae Asset Large Cap", "Mirae Asset ELSS"],
    "Nippon India MF": ["Nippon India Growth Fund", "Nippon India Multi Cap"],
    "Axis Mutual Fund": ["Axis Bluechip Fund", "Axis Midcap Fund"],
    "Kotak Mahindra MF": ["Kotak Emerging Equity", "Kotak Flexicap Fund"],
}

INSURERS = [
    "HDFC Life",
    "ICICI Prudential Life",
    "LIC of India",
    "Star Health",
    "HDFC ERGO Health",
    "Max Life Insurance",
]

FD_ISSUERS = [
    "Bajaj Finance FD",
    "Shriram Finance FD",
    "Mahindra Finance FD",
    "PNB Housing Finance FD",
    "ICICI Home Finance FD",
]

QUERY_CATEGORIES = [
    "Portfolio Valuation",
    "SIP Modification",
    "Capital Gain Statement",
    "KYC / Bank Update",
    "Redemption Request",
    "Nominee Update",
]

BOUNCE_REASONS = [
    "Insufficient Funds",
    "NACH Mandate Pending",
    "Bank Technical Error",
    "Account Frozen / Dormant",
    "Debit Limit Exceeded",
]

LEAD_SOURCES = [
    "Existing Client Referral",
    "Walk-in / Pune Office",
    "Website Inquiry",
    "Corporate Workshop",
    "CA / Tax Partner Referral",
]


def _make_family_directory(rng: random.Random, n: int = 90) -> List[Dict[str, Any]]:
    """Create a synthetic family directory with deliberate Senior RM workload skew."""
    families: List[Dict[str, Any]] = []
    rm_pool = ["Rohan Kulkarni"] * 47 + ["Priya Deshmukh"] * 23 + ["Amit Joshi"] * 20
    rng.shuffle(rm_pool)

    tier_choices = ["HNI", "Mid-Tier", "Mass Affluent"]
    tier_probs = [0.20, 0.55, 0.25]

    for i in range(1, n + 1):
        client_id = f"FAM-{1000 + i}"
        pan_masked = f"DEMO{1000 + i:04d}{chr(65 + (i % 26))}"
        name = f"{rng.choice(FIRST_NAMES)} {rng.choice(LAST_NAMES)} (Demo)"
        rm_name = rm_pool[i - 1]
        tier = rng.choices(tier_choices, weights=tier_probs, k=1)[0]

        if tier == "HNI":
            aum = rng.randint(60, 240) * 100_000
        elif tier == "Mid-Tier":
            aum = rng.randint(12, 55) * 100_000
        else:
            aum = rng.randint(2, 11) * 100_000

        families.append(
            {
                "Client_ID": client_id,
                "PAN_Masked": pan_masked,
                "Family_Head": name,
                "RM_Name": rm_name,
                "Client_Tier": tier,
                "AUM_INR": aum,
            }
        )
    return families


def generate_all_records(reference_date: date | None = None, seed: int = 42) -> Dict[str, List[Dict[str, Any]]]:
    """Generate all 13 synthetic tables as lists of dictionaries (pure Python, no external deps)."""
    rng = random.Random(seed)
    today = reference_date or date.today()
    families = _make_family_directory(rng, n=90)

    by_rm: Dict[str, List[Dict[str, Any]]] = {
        "Rohan Kulkarni": [f for f in families if f["RM_Name"] == "Rohan Kulkarni"],
        "Priya Deshmukh": [f for f in families if f["RM_Name"] == "Priya Deshmukh"],
        "Amit Joshi": [f for f in families if f["RM_Name"] == "Amit Joshi"],
    }

    # 1. RM Workload & Client Allocation
    clients_01 = [
        {
            "Client_ID": f["Client_ID"],
            "Family_Head": f["Family_Head"],
            "RM_Name": f["RM_Name"],
            "Client_Tier": f["Client_Tier"],
            "AUM_INR": f["AUM_INR"],
        }
        for f in families
    ]

    tasks_01: List[Dict[str, Any]] = []
    for t_idx in range(1, 151):
        r = rng.random()
        if r < 0.56:
            rm = "Rohan Kulkarni"
        elif r < 0.80:
            rm = "Priya Deshmukh"
        else:
            rm = "Amit Joshi"
        fam = rng.choice(by_rm[rm])
        open_dt = today - timedelta(days=rng.randint(1, 45))
        if rm == "Rohan Kulkarni":
            tat_hours = round(rng.uniform(18.0, 56.0), 1)
            status = rng.choices(["Open", "Closed"], weights=[0.42, 0.58])[0]
        elif rm == "Priya Deshmukh":
            tat_hours = round(rng.uniform(3.0, 14.0), 1)
            status = rng.choices(["Open", "Closed"], weights=[0.18, 0.82])[0]
        else:
            tat_hours = round(rng.uniform(2.5, 11.0), 1)
            status = rng.choices(["Open", "Closed"], weights=[0.15, 0.85])[0]

        close_dt = (open_dt + timedelta(days=max(1, int(tat_hours // 24)))).isoformat() if status == "Closed" else ""
        tasks_01.append(
            {
                "Task_ID": f"TSK-{2000 + t_idx}",
                "Client_ID": fam["Client_ID"],
                "RM_Name": rm,
                "Query_Category": rng.choice(QUERY_CATEGORIES),
                "Open_Date": open_dt.isoformat(),
                "Close_Date": close_dt,
                "Ticket_Status": status,
                "Turnaround_Hours": tat_hours,
            }
        )

    # 2. Daily SIP Bounce & Retention
    sips_02: List[Dict[str, Any]] = []
    for s_idx in range(1, 111):
        fam = rng.choice(families)
        amc = rng.choice(AMCS)
        scheme = rng.choice(SCHEMES_BY_AMC[amc])
        monthly_amt = rng.choice([5000, 10000, 15000, 20000, 25000, 35000, 50000, 75000])
        sips_02.append(
            {
                "SIP_ID": f"SIP-{3000 + s_idx}",
                "Client_ID": fam["Client_ID"],
                "Family_Head": fam["Family_Head"],
                "RM_Name": fam["RM_Name"],
                "AMC": amc,
                "Scheme": scheme,
                "Monthly_Amount_INR": monthly_amt,
                "SIP_Status": rng.choices(["Active", "Paused"], weights=[0.93, 0.07])[0],
            }
        )

    active_sips = [s for s in sips_02 if s["SIP_Status"] == "Active"]
    bounce_sample = rng.sample(active_sips, k=min(34, len(active_sips)))
    bounces_02: List[Dict[str, Any]] = []
    for b_idx, sip in enumerate(bounce_sample, start=1):
        consec = rng.choices([1, 2, 3], weights=[0.50, 0.30, 0.20])[0]
        b_date = today - timedelta(days=rng.randint(0, 6))
        bounces_02.append(
            {
                "Bounce_ID": f"BNC-{4000 + b_idx}",
                "SIP_ID": sip["SIP_ID"],
                "Bounce_Date": b_date.isoformat(),
                "Bounce_Reason": rng.choices(
                    BOUNCE_REASONS, weights=[0.48, 0.22, 0.14, 0.10, 0.06]
                )[0],
                "Consecutive_Bounces": consec,
                "Followup_Status": rng.choices(
                    ["Pending Call", "Callback Scheduled", "Resolved"],
                    weights=[0.58, 0.24, 0.18],
                )[0],
            }
        )

    # 3. External CAS & MF Wallet-Share
    internal_03: List[Dict[str, Any]] = []
    external_03: List[Dict[str, Any]] = []
    for fam in families[:65]:
        internal_val = int(fam["AUM_INR"] * rng.uniform(0.45, 0.85))
        internal_03.append(
            {
                "Client_ID": fam["Client_ID"],
                "PAN_Masked": fam["PAN_Masked"],
                "Family_Head": fam["Family_Head"],
                "RM_Name": fam["RM_Name"],
                "Internal_MF_Value_INR": internal_val,
            }
        )
        if rng.random() < 0.42:
            ext_total = int(internal_val * rng.uniform(1.65, 3.8))
        else:
            ext_total = int(internal_val * rng.uniform(0.15, 1.15))

        n_ext_amcs = rng.choice([1, 2, 3])
        picked_amcs = rng.sample(AMCS, k=n_ext_amcs)
        remaining = ext_total
        for idx_a, amc in enumerate(picked_amcs):
            if idx_a == n_ext_amcs - 1:
                val = max(50_000, remaining)
            else:
                val = max(50_000, int(remaining * rng.uniform(0.3, 0.6)))
                remaining -= val
            external_03.append(
                {
                    "Client_ID": fam["Client_ID"],
                    "PAN_Masked": fam["PAN_Masked"],
                    "External_AMC": amc,
                    "External_MF_Value_INR": val,
                }
            )

    # 4. Cross-Sell Product Gap Matrix
    mf_04: List[Dict[str, Any]] = []
    ins_04: List[Dict[str, Any]] = []
    fd_04: List[Dict[str, Any]] = []
    for fam in families:
        monthly_sip = rng.choice([10000, 15000, 25000, 35000, 50000, 75000])
        mf_04.append(
            {
                "Client_ID": fam["Client_ID"],
                "PAN_Masked": fam["PAN_Masked"],
                "Family_Head": fam["Family_Head"],
                "RM_Name": fam["RM_Name"],
                "Client_Tier": fam["Client_Tier"],
                "Monthly_SIP_INR": monthly_sip,
                "MF_AUM_INR": fam["AUM_INR"],
            }
        )
        if rng.random() < 0.48:
            ins_04.append(
                {
                    "Policy_ID": f"POL-{5000 + len(ins_04) + 1}",
                    "PAN_Masked": fam["PAN_Masked"],
                    "Insurer": rng.choice(INSURERS),
                    "Policy_Type": rng.choice(["Term Life", "Health Floater", "ULIP / Endowment"]),
                    "Annual_Premium_INR": rng.choice([18000, 25000, 36000, 50000, 85000]),
                }
            )
        if rng.random() < 0.36:
            fd_04.append(
                {
                    "FD_ID": f"CFD-{6000 + len(fd_04) + 1}",
                    "PAN_Masked": fam["PAN_Masked"],
                    "FD_Issuer": rng.choice(FD_ISSUERS),
                    "FD_Amount_INR": rng.choice([200000, 300000, 500000, 1000000, 1500000]),
                }
            )

    # 5. Client App Adoption & Self-Service
    app_05: List[Dict[str, Any]] = []
    req_05: List[Dict[str, Any]] = []
    req_types = [
        "Capital Gain Statement",
        "Portfolio Valuation",
        "SIP / Folio Summary",
        "Tax / ELSS Certificate",
    ]
    for fam in families:
        active = rng.random() < 0.54
        if active:
            status = "Active"
            last_login = (today - timedelta(days=rng.randint(1, 25))).isoformat()
            monthly_logins = rng.randint(2, 14)
            req_count = rng.choices([0, 1, 2], weights=[0.55, 0.35, 0.10])[0]
        else:
            status = rng.choice(["Inactive", "Not Installed"])
            last_login = "" if status == "Not Installed" else (today - timedelta(days=rng.randint(95, 240))).isoformat()
            monthly_logins = 0
            req_count = rng.choices([1, 2, 3, 4, 5, 6], weights=[0.12, 0.18, 0.25, 0.20, 0.15, 0.10])[0]

        app_05.append(
            {
                "Client_ID": fam["Client_ID"],
                "Family_Head": fam["Family_Head"],
                "RM_Name": fam["RM_Name"],
                "App_Status": status,
                "Last_Login_Date": last_login,
                "Monthly_Logins": monthly_logins,
            }
        )
        if req_count > 0:
            req_05.append(
                {
                    "Client_ID": fam["Client_ID"],
                    "RM_Name": fam["RM_Name"],
                    "Primary_Request_Type": rng.choice(req_types),
                    "Quarterly_Requests": req_count,
                    "Avg_Handling_Mins": rng.choice([10, 12, 15, 18, 20]),
                }
            )

    # 6. 30/60/90-Day Renewal, Maturity & Idle-Cash Calendar
    cal_06: List[Dict[str, Any]] = []
    event_types = [
        ("FD Maturity", FD_ISSUERS),
        ("Insurance Renewal", INSURERS),
        ("Redemption / Dividend Idle Cash", AMCS),
    ]
    for e_idx in range(1, 76):
        fam = rng.choice(families)
        ev_type, providers = rng.choices(event_types, weights=[0.42, 0.36, 0.22])[0]
        offset_days = rng.choices(
            [rng.randint(-8, -1), rng.randint(1, 30), rng.randint(31, 60), rng.randint(61, 90), rng.randint(91, 125)],
            weights=[0.08, 0.34, 0.28, 0.22, 0.08],
        )[0]
        due_dt = today + timedelta(days=offset_days)
        if ev_type == "FD Maturity":
            amt = rng.choice([200000, 350000, 500000, 750000, 1000000, 1500000])
        elif ev_type == "Insurance Renewal":
            amt = rng.choice([18000, 28000, 42000, 65000, 110000])
        else:
            amt = rng.choice([125000, 250000, 400000, 600000])

        status = (
            rng.choices(["Pending", "Contacted", "Renewed / Reinvested"], weights=[0.50, 0.32, 0.18])[0]
            if offset_days <= 30
            else rng.choices(["Pending", "Contacted"], weights=[0.78, 0.22])[0]
        )
        cal_06.append(
            {
                "Event_ID": f"EVT-{7000 + e_idx}",
                "Client_ID": fam["Client_ID"],
                "Family_Head": fam["Family_Head"],
                "RM_Name": fam["RM_Name"],
                "Event_Type": ev_type,
                "Product_Provider": rng.choice(providers),
                "Amount_INR": amt,
                "Due_Date": due_dt.isoformat(),
                "Followup_Status": status,
            }
        )

    # 7. Lead-to-AUM Funnel & KYC Turnaround Scorecard
    leads_07: List[Dict[str, Any]] = []
    stages = [
        "New Lead",
        "Proposal Shared",
        "KYC / NACH Pending",
        "KYC Approved",
        "Invested / Closed",
    ]
    stage_weights = [0.16, 0.20, 0.22, 0.14, 0.28]

    for l_idx in range(1, 86):
        rm = rng.choices(
            ["Rohan Kulkarni", "Priya Deshmukh", "Amit Joshi"],
            weights=[0.38, 0.32, 0.30],
        )[0]
        stage = rng.choices(stages, weights=stage_weights)[0]
        proposal_dt = today - timedelta(days=rng.randint(8, 75))
        expected_aum = rng.choice([300000, 500000, 800000, 1200000, 2000000, 3500000, 5000000])

        kyc_days_base = {"Rohan Kulkarni": (3, 11), "Priya Deshmukh": (2, 7), "Amit Joshi": (2, 8)}[rm]
        kyc_approved_dt = ""
        closed_dt = ""
        if stage in ("KYC Approved", "Invested / Closed"):
            kyc_tat = rng.randint(*kyc_days_base)
            kyc_dt = proposal_dt + timedelta(days=kyc_tat)
            kyc_approved_dt = kyc_dt.isoformat()
            if stage == "Invested / Closed":
                closed_dt = (kyc_dt + timedelta(days=rng.randint(1, 6))).isoformat()

        leads_07.append(
            {
                "Lead_ID": f"LD-{8000 + l_idx}",
                "Prospect_Name": f"{rng.choice(FIRST_NAMES)} {rng.choice(LAST_NAMES)} (Prospect)",
                "RM_Name": rm,
                "Lead_Source": rng.choice(LEAD_SOURCES),
                "Current_Stage": stage,
                "Proposal_Date": proposal_dt.isoformat(),
                "KYC_Approved_Date": kyc_approved_dt,
                "Closed_Date": closed_dt,
                "Expected_AUM_INR": expected_aum,
            }
        )

    return {
        "01_rm_aum_clients": clients_01,
        "01_rm_crm_tasks": tasks_01,
        "02_sip_active_book": sips_02,
        "02_sip_rta_bounces": bounces_02,
        "03_internal_mf_holdings": internal_03,
        "03_external_cas_holdings": external_03,
        "04_mf_sip_families": mf_04,
        "04_insurance_register": ins_04,
        "04_corporate_fd_register": fd_04,
        "05_app_usage_log": app_05,
        "05_inbound_service_requests": req_05,
        "06_renewal_maturity_calendar": cal_06,
        "07_lead_funnel_kyc": leads_07,
    }


def generate_all_datasets(reference_date: date | None = None, seed: int = 42):
    """Return all 13 synthetic tables as pandas DataFrames."""
    import pandas as pd

    records = generate_all_records(reference_date=reference_date, seed=seed)
    return {name: pd.DataFrame(rows) for name, rows in records.items()}


def save_all_csvs(output_dir: Path, reference_date: date | None = None, seed: int = 42) -> Dict[str, Path]:
    """Generate and save all 13 synthetic CSV files into output_dir (pure Python)."""
    output_dir.mkdir(parents=True, exist_ok=True)
    records = generate_all_records(reference_date=reference_date, seed=seed)
    saved: Dict[str, Path] = {}
    for name, rows in records.items():
        path = output_dir / f"{name}.csv"
        if rows:
            fieldnames = list(rows[0].keys())
            with path.open("w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(rows)
        saved[name] = path
    return saved


if __name__ == "__main__":
    base = Path(__file__).resolve().parent.parent / "data"
    written = save_all_csvs(base)
    print(f"Generated {len(written)} synthetic CSV files in {base}")
