"""
Bank Reconciliation Tool
CMA-Grade Smart Matching Engine with Manual Control Center
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import io
import plotly.graph_objects as go
import plotly.express as px
from thefuzz import fuzz
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Bank Reconciliation Tool",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# CUSTOM CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'IBM Plex Sans', sans-serif;
    }

    .main { background-color: #0f1117; }

    /* Header Banner */
    .recon-header {
        background: linear-gradient(135deg, #1a2332 0%, #0d1f35 50%, #162032 100%);
        border: 1px solid #2a4a6b;
        border-radius: 12px;
        padding: 28px 36px;
        margin-bottom: 28px;
        display: flex;
        align-items: center;
        gap: 20px;
        box-shadow: 0 4px 24px rgba(0,0,0,0.4);
    }
    .recon-header h1 {
        font-family: 'IBM Plex Mono', monospace;
        color: #e8f4fd;
        font-size: 1.8rem;
        font-weight: 600;
        margin: 0;
        letter-spacing: -0.5px;
    }
    .recon-header p {
        color: #7ab3d4;
        margin: 4px 0 0 0;
        font-size: 0.9rem;
        font-weight: 300;
    }
    .badge-cma {
        background: linear-gradient(135deg, #1e6fa0, #0d4f74);
        color: #a8d8f0;
        padding: 4px 12px;
        border-radius: 20px;
        font-size: 0.72rem;
        font-weight: 600;
        font-family: 'IBM Plex Mono', monospace;
        letter-spacing: 1px;
        border: 1px solid #2a7ab0;
    }

    /* Metric Cards */
    .metric-card {
        background: #151d2b;
        border-radius: 10px;
        padding: 20px 22px;
        border-left: 4px solid;
        margin-bottom: 12px;
    }
    .metric-card.green  { border-color: #22c55e; }
    .metric-card.yellow { border-color: #eab308; }
    .metric-card.red    { border-color: #ef4444; }
    .metric-card.blue   { border-color: #3b82f6; }
    .metric-card .val {
        font-family: 'IBM Plex Mono', monospace;
        font-size: 2rem;
        font-weight: 700;
        color: #e8f4fd;
        line-height: 1;
    }
    .metric-card .lbl {
        font-size: 0.78rem;
        color: #8899aa;
        text-transform: uppercase;
        letter-spacing: 1px;
        margin-top: 6px;
    }

    /* Status pills */
    .pill-exact     { background:#16532d; color:#4ade80; padding:3px 10px; border-radius:12px; font-size:0.75rem; font-weight:600; }
    .pill-suggested { background:#713f12; color:#fde047; padding:3px 10px; border-radius:12px; font-size:0.75rem; font-weight:600; }
    .pill-unmatched { background:#7f1d1d; color:#fca5a5; padding:3px 10px; border-radius:12px; font-size:0.75rem; font-weight:600; }
    .pill-approved  { background:#14532d; color:#86efac; padding:3px 10px; border-radius:12px; font-size:0.75rem; font-weight:600; }

    /* Tables */
    .styled-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 0.85rem;
        font-family: 'IBM Plex Sans', sans-serif;
    }
    .styled-table th {
        background: #1e2d3d;
        color: #7ab3d4;
        padding: 10px 14px;
        text-align: left;
        font-weight: 600;
        font-size: 0.75rem;
        text-transform: uppercase;
        letter-spacing: 0.8px;
        border-bottom: 2px solid #2a4a6b;
    }
    .styled-table td {
        padding: 9px 14px;
        border-bottom: 1px solid #1e2d3d;
        color: #c8d8e8;
    }
    .styled-table tr:hover td { background: #1a2535; }
    .row-green  td { background: rgba(34,197,94,0.07) !important; }
    .row-yellow td { background: rgba(234,179,8,0.07)  !important; }
    .row-red    td { background: rgba(239,68,68,0.07)  !important; }

    /* Confidence bar */
    .conf-bar-wrap { background: #1e2d3d; border-radius: 6px; height: 10px; width: 100%; }
    .conf-bar-fill { border-radius: 6px; height: 10px; }

    /* Section titles */
    .section-title {
        font-family: 'IBM Plex Mono', monospace;
        color: #7ab3d4;
        font-size: 0.85rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 1.5px;
        padding-bottom: 8px;
        border-bottom: 1px solid #1e2d3d;
        margin-bottom: 18px;
    }

    /* Sidebar */
    [data-testid="stSidebar"] {
        background: #0d1520 !important;
        border-right: 1px solid #1e2d3d;
    }
    [data-testid="stSidebar"] .stSlider > label,
    [data-testid="stSidebar"] .stNumberInput > label,
    [data-testid="stSidebar"] .stSelectbox > label {
        color: #7ab3d4 !important;
        font-size: 0.8rem;
        text-transform: uppercase;
        letter-spacing: 0.8px;
        font-weight: 600;
    }

    /* Buttons */
    .stButton > button {
        background: linear-gradient(135deg, #1e5f8a, #0d4166);
        color: #e0f0ff;
        border: 1px solid #2a7ab0;
        border-radius: 8px;
        font-weight: 600;
        font-family: 'IBM Plex Mono', monospace;
        font-size: 0.82rem;
        letter-spacing: 0.5px;
        transition: all 0.2s;
    }
    .stButton > button:hover {
        background: linear-gradient(135deg, #2570a0, #1a5580);
        border-color: #4a9ac0;
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(30,95,138,0.4);
    }

    /* Info boxes */
    .info-box {
        background: #0d1f35;
        border: 1px solid #1e4060;
        border-radius: 8px;
        padding: 14px 18px;
        color: #8ab8d8;
        font-size: 0.83rem;
        margin-bottom: 16px;
    }

    /* Divider */
    hr { border-color: #1e2d3d !important; margin: 24px 0; }

    /* Approval checkbox area */
    .approve-area {
        background: #101820;
        border: 1px solid #1e3050;
        border-radius: 10px;
        padding: 16px 20px;
        margin-bottom: 10px;
    }
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE
# ─────────────────────────────────────────────────────────────────────────────
if "approved_pairs" not in st.session_state:
    st.session_state.approved_pairs = set()
if "rejected_pairs" not in st.session_state:
    st.session_state.rejected_pairs = set()
if "company_df" not in st.session_state:
    st.session_state.company_df = None
if "bank_df" not in st.session_state:
    st.session_state.bank_df = None


# ─────────────────────────────────────────────────────────────────────────────
# RECONCILIATION HELPERS
# ─────────────────────────────────────────────────────────────────────────────
# Keywords used to auto-detect cash inflows (credits). Anything that doesn't
# match is treated as an outflow (debit). Designed to avoid false positives
# like "Payroll Direct Deposit" (which is actually an outflow).
CREDIT_KEYWORDS = [
    "interest earned", "interest received", "interest credit",
    "credit memo", "deposit received", "incoming wire",
    "incoming transfer", "rebate", "refund received",
    "dividend", "earned interest", "money market interest",
    "received interest", "loan disbursement", "customer payment received",
]


def is_credit_item(description):
    """True if the transaction description looks like a cash inflow."""
    desc = str(description).lower()
    return any(kw in desc for kw in CREDIT_KEYWORDS)


def signed_amount(row):
    """+amount for credits, -amount for debits."""
    return row["Amount"] if is_credit_item(row["Description"]) else -row["Amount"]


def compute_reconciliation(co_df, bk_df, results, ending_book, ending_bank,
                           approved_pairs):
    """Build a full bank reconciliation statement.

    `ending_book` is the closing cash balance per the company's books.
    `ending_bank` is the closing cash balance per the bank statement.
    The function applies reconciling items (bank-only fees & credits,
    company-only outstanding items, approved rounding differences) and
    returns the adjusted balances on each side plus the difference
    (which should be zero when every item is matched or explained).
    """
    closing_book = round(float(ending_book), 2)
    closing_bank = round(float(ending_bank), 2)

    # ── Identify finalized matches (exact + user-approved) ──────────────────
    finalized_co_idx = set()
    finalized_bk_idx = set()
    finalized_matches = []
    for r in results:
        is_finalized = (
            r["match_type"] == "exact"
            or (r["company_idx"], r["bank_idx"]) in approved_pairs
        )
        if is_finalized:
            finalized_co_idx.add(r["company_idx"])
            finalized_bk_idx.add(r["bank_idx"])
            finalized_matches.append(r)

    # Effective unmatched = items NOT in a finalized match
    eff_unmatched_co = co_df[~co_df.index.isin(finalized_co_idx)]
    eff_unmatched_bk = bk_df[~bk_df.index.isin(finalized_bk_idx)]

    # ── Rounding / recording errors on finalized matches ────────────────────
    # For debits: company - bank  (if company recorded MORE outflow than
    # actually paid, real cash is HIGHER → positive adj to books)
    # For credits: bank - company (opposite direction)
    rounding_items = []
    rounding_adj = 0.0
    for r in finalized_matches:
        diff = round(r["company_amount"] - r["bank_amount"], 4)
        if diff == 0:
            continue
        if is_credit_item(r["company_desc"]) or is_credit_item(r["bank_desc"]):
            diff = -diff
        rounding_adj += diff
        rounding_items.append({
            "desc":   r["company_desc"],
            "co_amt": r["company_amount"],
            "bk_amt": r["bank_amount"],
            "adj":    round(diff, 2),
        })
    rounding_adj = round(rounding_adj, 2)

    # ── Adjustments to BOOK balance (bank-only items: fees, interest…) ─────
    book_adj_items = []
    book_adj_total = 0.0
    for _, row in eff_unmatched_bk.iterrows():
        amt = float(row["Amount"])
        credit = is_credit_item(row["Description"])
        sign = +1 if credit else -1
        book_adj_total += sign * amt
        book_adj_items.append({
            "date":   row["Date"].strftime("%Y-%m-%d"),
            "desc":   row["Description"],
            "amount": amt,
            "type":   "Add (credit)" if credit else "Less (debit)",
            "effect": round(sign * amt, 2),
        })
    book_adj_total = round(book_adj_total + rounding_adj, 2)

    # ── Adjustments to BANK balance (company-only items: outstanding) ───────
    bank_adj_items = []
    bank_adj_total = 0.0
    for _, row in eff_unmatched_co.iterrows():
        amt = float(row["Amount"])
        credit = is_credit_item(row["Description"])
        sign = +1 if credit else -1  # deposit in transit adds, outstanding subtracts
        bank_adj_total += sign * amt
        bank_adj_items.append({
            "date":   row["Date"].strftime("%Y-%m-%d"),
            "desc":   row["Description"],
            "amount": amt,
            "type":   "Add (deposit in transit)" if credit else "Less (outstanding)",
            "effect": round(sign * amt, 2),
        })
    bank_adj_total = round(bank_adj_total, 2)

    # ── Final reconciled balances ───────────────────────────────────────────
    adjusted_book = round(closing_book + book_adj_total, 2)
    adjusted_bank = round(closing_bank + bank_adj_total, 2)
    difference    = round(adjusted_book - adjusted_bank, 2)

    return {
        "closing_book":     closing_book,
        "closing_bank":     closing_bank,
        "rounding_items":   rounding_items,
        "rounding_adj":     rounding_adj,
        "book_adj_items":   book_adj_items,
        "book_adj_total":   book_adj_total,
        "bank_adj_items":   bank_adj_items,
        "bank_adj_total":   bank_adj_total,
        "adjusted_book":    adjusted_book,
        "adjusted_bank":    adjusted_bank,
        "difference":       difference,
    }


# ─────────────────────────────────────────────────────────────────────────────
# SAMPLE DATA GENERATOR
# ─────────────────────────────────────────────────────────────────────────────
def generate_sample_data():
    """Built-in sample data — matches the test files in this folder.
    With the default ending balances ($74,811.66 / $75,849.36) and after
    approving the 3 suggested rounding matches, the reconciliation will
    show DIFFERENCE = $0.00.
    """
    base = datetime(2026, 3, 1)
    company_records = [
        {"Date": base + timedelta(days=0),  "Description": "Office Supplies - Staples",              "Amount": 245.00,  "Reference": "CHK-1001"},
        {"Date": base + timedelta(days=2),  "Description": "Payroll Direct Deposit",                 "Amount": 8500.00, "Reference": "ACH-2001"},
        {"Date": base + timedelta(days=4),  "Description": "Vendor Payment - Tech Corp",             "Amount": 1320.50, "Reference": "WR-3001"},
        {"Date": base + timedelta(days=6),  "Description": "Software License Renewal - Adobe",       "Amount": 599.99,  "Reference": "CHK-1002"},
        {"Date": base + timedelta(days=8),  "Description": "Client Refund - Invoice #4421",          "Amount": 150.00,  "Reference": "CHK-1003"},
        {"Date": base + timedelta(days=10), "Description": "Utilities - Electric Bill",              "Amount": 412.75,  "Reference": "ACH-2002"},
        {"Date": base + timedelta(days=13), "Description": "Marketing Agency Fee - BlueWave",        "Amount": 2200.00, "Reference": "WR-3002"},
        {"Date": base + timedelta(days=15), "Description": "Office Rent Payment - March",            "Amount": 3800.00, "Reference": "CHK-1004"},
        {"Date": base + timedelta(days=17), "Description": "Equipment Maintenance Services",         "Amount": 87.50,   "Reference": "CHK-1005"},
        {"Date": base + timedelta(days=19), "Description": "Internet & Phone Services",              "Amount": 215.00,  "Reference": "ACH-2003"},
        {"Date": base + timedelta(days=21), "Description": "Travel Expense Reimbursement - J. Smith","Amount": 634.20,  "Reference": "CHK-1006"},
        {"Date": base + timedelta(days=24), "Description": "Insurance Premium - Monthly",            "Amount": 1100.00, "Reference": "ACH-2004"},
        {"Date": base + timedelta(days=26), "Description": "Consulting Fee - Acme Partners",         "Amount": 4500.00, "Reference": "WR-3003"},
        {"Date": base + timedelta(days=27), "Description": "Office Cleaning Services",               "Amount": 320.00,  "Reference": "CHK-1007"},
        {"Date": base + timedelta(days=28), "Description": "Coffee & Pantry Supplies",               "Amount": 128.40,  "Reference": "CHK-1008"},
        {"Date": base + timedelta(days=29), "Description": "Outstanding Check #1099",                "Amount": 750.00,  "Reference": "CHK-1099"},
        {"Date": base + timedelta(days=30), "Description": "Outstanding Check #1100",                "Amount": 225.00,  "Reference": "CHK-1100"},
    ]

    bank_records = [
        {"Date": base + timedelta(days=1),  "Description": "STAPLES OFFICE SUPPLY STORE #421",       "Amount": 245.00,  "Reference": ""},
        {"Date": base + timedelta(days=2),  "Description": "Payroll ACH Deposit",                    "Amount": 8500.00, "Reference": "ACH-2001"},
        {"Date": base + timedelta(days=5),  "Description": "TECH CORP WIRE PAYMENT",                 "Amount": 1320.45, "Reference": ""},
        {"Date": base + timedelta(days=6),  "Description": "Software Lic Renewal ADOBE",             "Amount": 600.04,  "Reference": ""},
        {"Date": base + timedelta(days=9),  "Description": "CLIENT REFUND INV 4421",                 "Amount": 150.00,  "Reference": ""},
        {"Date": base + timedelta(days=11), "Description": "ELECTRIC CO UTILITY PMT",                "Amount": 412.75,  "Reference": ""},
        {"Date": base + timedelta(days=14), "Description": "MARKETING AGENCY PMT BLUEWAVE",          "Amount": 2200.00, "Reference": "WR-3002"},
        {"Date": base + timedelta(days=15), "Description": "OFFICE RENT MARCH",                      "Amount": 3800.00, "Reference": ""},
        {"Date": base + timedelta(days=18), "Description": "Equipment Maint Svc",                    "Amount": 87.55,   "Reference": ""},
        {"Date": base + timedelta(days=19), "Description": "INTERNET PHONE BILL",                    "Amount": 215.00,  "Reference": "ACH-2003"},
        {"Date": base + timedelta(days=22), "Description": "TRAVEL REIMB J SMITH",                   "Amount": 634.20,  "Reference": ""},
        {"Date": base + timedelta(days=25), "Description": "INSURANCE PREM MONTHLY",                 "Amount": 1100.00, "Reference": ""},
        {"Date": base + timedelta(days=26), "Description": "ACME PARTNERS CONSULTING FEE",           "Amount": 4500.00, "Reference": ""},
        {"Date": base + timedelta(days=28), "Description": "OFFICE CLEANING SVCS",                   "Amount": 320.00,  "Reference": ""},
        {"Date": base + timedelta(days=0),  "Description": "Bank Service Charge - Monthly",          "Amount": 35.00,   "Reference": "SVC-FEE"},
        {"Date": base + timedelta(days=7),  "Description": "NSF Fee - Returned Item",                "Amount": 25.00,   "Reference": "NSF-001"},
        {"Date": base + timedelta(days=14), "Description": "Wire Transfer Fee",                      "Amount": 15.00,   "Reference": "WTF-001"},
        {"Date": base + timedelta(days=30), "Description": "Interest Earned - Money Market",         "Amount": 12.85,   "Reference": "INT-001"},
        {"Date": base + timedelta(days=23), "Description": "ATM Withdrawal Fee",                     "Amount": 3.50,    "Reference": "ATM-FEE"},
    ]

    return pd.DataFrame(company_records), pd.DataFrame(bank_records)


# ─────────────────────────────────────────────────────────────────────────────
# MATCHING ENGINE
# ─────────────────────────────────────────────────────────────────────────────
def compute_confidence(amount_diff, max_amount_diff, date_diff, max_date_diff,
                       fuzzy_score, match_type):
    if match_type == "exact":
        return 100.0

    amount_score = max(0, 1 - (amount_diff / max(max_amount_diff, 0.01))) * 40
    date_score   = max(0, 1 - (date_diff  / max(max_date_diff,   1)))    * 30
    text_score   = (fuzzy_score / 100) * 30
    return round(min(99, amount_score + date_score + text_score), 1)


def run_matching(company_df, bank_df, date_tol, round_tol, fuzzy_threshold):
    results        = []
    used_company   = set()
    used_bank      = set()

    # ── Pass 1: Exact matches (amount 100% + date within tolerance) ───────────
    for ci, crow in company_df.iterrows():
        if ci in used_company:
            continue
        for bi, brow in bank_df.iterrows():
            if bi in used_bank:
                continue
            amount_diff = abs(crow["Amount"] - brow["Amount"])
            date_diff   = abs((crow["Date"] - brow["Date"]).days)
            if amount_diff == 0 and date_diff <= date_tol:
                fuzzy = fuzz.token_sort_ratio(
                    str(crow["Description"]), str(brow["Description"])
                )
                results.append({
                    "match_type":       "exact",
                    "status":           "Exact Match",
                    "company_idx":      ci,
                    "bank_idx":         bi,
                    "company_date":     crow["Date"].strftime("%Y-%m-%d"),
                    "bank_date":        brow["Date"].strftime("%Y-%m-%d"),
                    "company_desc":     crow["Description"],
                    "bank_desc":        brow["Description"],
                    "company_amount":   crow["Amount"],
                    "bank_amount":      brow["Amount"],
                    "company_ref":      crow.get("Reference", ""),
                    "bank_ref":         brow.get("Reference", ""),
                    "amount_diff":      0.00,
                    "date_diff_days":   date_diff,
                    "fuzzy_score":      fuzzy,
                    "confidence":       100.0,
                    "approved":         True,   # exact = auto approved
                })
                used_company.add(ci)
                used_bank.add(bi)
                break

    # ── Pass 2: Suggested matches (rounding + fuzzy) ─────────────────────────
    for ci, crow in company_df.iterrows():
        if ci in used_company:
            continue
        for bi, brow in bank_df.iterrows():
            if bi in used_bank:
                continue
            amount_diff = abs(crow["Amount"] - brow["Amount"])
            date_diff   = abs((crow["Date"] - brow["Date"]).days)

            if amount_diff > round_tol or date_diff > date_tol:
                continue

            fuzzy = fuzz.token_sort_ratio(
                str(crow["Description"]), str(brow["Description"])
            )
            if fuzzy < fuzzy_threshold:
                continue

            conf = compute_confidence(
                amount_diff, round_tol, date_diff, date_tol, fuzzy, "suggested"
            )
            pair_key = (ci, bi)
            results.append({
                "match_type":       "suggested",
                "status":           "Suggested Match",
                "company_idx":      ci,
                "bank_idx":         bi,
                "company_date":     crow["Date"].strftime("%Y-%m-%d"),
                "bank_date":        brow["Date"].strftime("%Y-%m-%d"),
                "company_desc":     crow["Description"],
                "bank_desc":        brow["Description"],
                "company_amount":   crow["Amount"],
                "bank_amount":      brow["Amount"],
                "company_ref":      crow.get("Reference", ""),
                "bank_ref":         brow.get("Reference", ""),
                "amount_diff":      round(amount_diff, 2),
                "date_diff_days":   date_diff,
                "fuzzy_score":      fuzzy,
                "confidence":       conf,
                "approved":         pair_key in st.session_state.approved_pairs
                                    and pair_key not in st.session_state.rejected_pairs,
            })
            used_company.add(ci)
            used_bank.add(bi)
            break

    matched_company = {r["company_idx"] for r in results}
    matched_bank    = {r["bank_idx"]    for r in results}

    unmatched_co  = company_df[~company_df.index.isin(matched_company)].copy()
    unmatched_bk  = bank_df[~bank_df.index.isin(matched_bank)].copy()

    return results, unmatched_co, unmatched_bk


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────
DARK_HEADER  = "1E2D3D"
GREEN_FILL   = "16532D"
YELLOW_FILL  = "422B00"
RED_FILL     = "4A0E0E"
GREEN_FONT   = "4ADE80"
YELLOW_FONT  = "FDE047"
RED_FONT     = "FCA5A5"
WHITE_FONT   = "E8F4FD"
HEADER_FONT  = "7AB3D4"

def style_cell(cell, bg_hex, font_hex, bold=False, center=False):
    cell.fill      = PatternFill("solid", start_color=bg_hex, end_color=bg_hex)
    cell.font      = Font(color=font_hex, bold=bold,
                          name="Arial", size=10)
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
    else:
        cell.alignment = Alignment(vertical="center", wrap_text=True)


thin = Side(style="thin", color="2A4A6B")
border = Border(left=thin, right=thin, top=thin, bottom=thin)


def export_excel(results, unmatched_co, unmatched_bk, recon=None):
    wb = Workbook()

    # ── Sheet 1: Summary ─────────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.sheet_view.showGridLines = False
    ws_sum["A1"] = "BANK RECONCILIATION REPORT"
    ws_sum["A1"].font = Font(name="Arial", size=16, bold=True, color=WHITE_FONT)
    ws_sum["A2"] = f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}"
    ws_sum["A2"].font = Font(name="Arial", size=10, color=HEADER_FONT)

    exact_list  = [r for r in results if r["match_type"] == "exact"]
    appr_list   = [r for r in results if r["match_type"] == "suggested" and r["approved"]]
    sugg_list   = [r for r in results if r["match_type"] == "suggested" and not r["approved"]]

    stats = [
        ("Exact Matches",      len(exact_list),          GREEN_FILL,  GREEN_FONT),
        ("Approved Matches",   len(appr_list),           GREEN_FILL,  GREEN_FONT),
        ("Pending Suggestions",len(sugg_list),           YELLOW_FILL, YELLOW_FONT),
        ("Unmatched - Company",len(unmatched_co),        RED_FILL,    RED_FONT),
        ("Unmatched - Bank",   len(unmatched_bk),        RED_FILL,    RED_FONT),
    ]
    for i, (label, val, bg, fg) in enumerate(stats, start=4):
        ws_sum.cell(i, 1, label).font   = Font(name="Arial", size=10, color=HEADER_FONT)
        cell_val = ws_sum.cell(i, 2, val)
        style_cell(cell_val, bg, fg, bold=True, center=True)
        cell_val.border = border

    ws_sum.column_dimensions["A"].width = 28
    ws_sum.column_dimensions["B"].width = 16

    # ── Sheet 2: All Matches ─────────────────────────────────────────────────
    ws_m = wb.create_sheet("Matches")
    ws_m.sheet_view.showGridLines = False
    headers = ["Status", "Co. Date", "Bank Date", "Co. Description", "Bank Description",
               "Co. Amount", "Bank Amount", "Diff", "Date Δ (days)",
               "Fuzzy Score", "Confidence %", "Co. Reference", "Bank Reference"]
    for col, h in enumerate(headers, 1):
        c = ws_m.cell(1, col, h)
        style_cell(c, DARK_HEADER, HEADER_FONT, bold=True, center=True)
        c.border = border

    ws_m.row_dimensions[1].height = 30

    for r in results:
        if r["match_type"] == "exact":
            bg, fg = GREEN_FILL, GREEN_FONT
        elif r["approved"]:
            bg, fg = "1A3D1F", GREEN_FONT
        else:
            bg, fg = YELLOW_FILL, YELLOW_FONT

        row = [
            r["status"], r["company_date"], r["bank_date"],
            r["company_desc"], r["bank_desc"],
            r["company_amount"], r["bank_amount"],
            r["amount_diff"], r["date_diff_days"],
            r["fuzzy_score"], r["confidence"],
            r["company_ref"], r["bank_ref"],
        ]
        rx = ws_m.max_row + 1
        for col, val in enumerate(row, 1):
            c = ws_m.cell(rx, col, val)
            style_cell(c, bg, fg)
            c.border = border

    col_widths = [18, 12, 12, 35, 35, 14, 14, 10, 12, 12, 14, 16, 16]
    for i, w in enumerate(col_widths, 1):
        ws_m.column_dimensions[get_column_letter(i)].width = w

    # ── Sheet 3: Unmatched Company ───────────────────────────────────────────
    ws_uc = wb.create_sheet("Unmatched - Company")
    ws_uc.sheet_view.showGridLines = False
    uc_headers = ["Date", "Description", "Amount", "Reference"]
    for col, h in enumerate(uc_headers, 1):
        c = ws_uc.cell(1, col, h)
        style_cell(c, DARK_HEADER, HEADER_FONT, bold=True, center=True)
        c.border = border

    for _, row in unmatched_co.iterrows():
        rx = ws_uc.max_row + 1
        vals = [row["Date"].strftime("%Y-%m-%d"), row["Description"],
                row["Amount"], row.get("Reference", "")]
        for col, val in enumerate(vals, 1):
            c = ws_uc.cell(rx, col, val)
            style_cell(c, RED_FILL, RED_FONT)
            c.border = border

    for i, w in enumerate([14, 40, 14, 18], 1):
        ws_uc.column_dimensions[get_column_letter(i)].width = w

    # ── Sheet 4: Unmatched Bank ───────────────────────────────────────────────
    ws_ub = wb.create_sheet("Unmatched - Bank")
    ws_ub.sheet_view.showGridLines = False
    for col, h in enumerate(uc_headers, 1):
        c = ws_ub.cell(1, col, h)
        style_cell(c, DARK_HEADER, HEADER_FONT, bold=True, center=True)
        c.border = border

    for _, row in unmatched_bk.iterrows():
        rx = ws_ub.max_row + 1
        vals = [row["Date"].strftime("%Y-%m-%d"), row["Description"],
                row["Amount"], row.get("Reference", "")]
        for col, val in enumerate(vals, 1):
            c = ws_ub.cell(rx, col, val)
            style_cell(c, RED_FILL, RED_FONT)
            c.border = border

    for i, w in enumerate([14, 40, 14, 18], 1):
        ws_ub.column_dimensions[get_column_letter(i)].width = w

    # ── Sheet 5: Bank Reconciliation Statement ───────────────────────────────
    if recon is not None:
        ws_r = wb.create_sheet("Reconciliation Statement")
        ws_r.sheet_view.showGridLines = False
        ws_r.column_dimensions["A"].width = 6
        ws_r.column_dimensions["B"].width = 55
        ws_r.column_dimensions["C"].width = 16
        ws_r.column_dimensions["D"].width = 18

        money_fmt = '#,##0.00;[Red](#,##0.00)'

        def _title(text, row):
            ws_r.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
            c = ws_r.cell(row=row, column=1, value=text)
            style_cell(c, DARK_HEADER, HEADER_FONT, bold=True)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            return row + 1

        def _row(label, amount=None, *, sign="", bold=False, fill=None, indent=False):
            r = ws_r.max_row + 1
            lbl_cell = ws_r.cell(r, 2, ("   " if indent else "") + label)
            lbl_cell.font = Font(name="Arial", size=10, bold=bold,
                                 color=WHITE_FONT if bold else HEADER_FONT)
            if sign:
                s_cell = ws_r.cell(r, 3, sign)
                s_cell.alignment = Alignment(horizontal="center")
                s_cell.font = Font(name="Arial", size=10, bold=bold, color=HEADER_FONT)
            if amount is not None:
                a_cell = ws_r.cell(r, 4, amount)
                a_cell.number_format = money_fmt
                a_cell.alignment = Alignment(horizontal="right")
                a_cell.font = Font(name="Arial", size=10, bold=bold,
                                   color=WHITE_FONT if bold else HEADER_FONT)
                if fill:
                    for col in (2, 3, 4):
                        ws_r.cell(r, col).fill = PatternFill(
                            "solid", start_color=fill, end_color=fill)
                a_cell.border = border

        ws_r["A1"] = "BANK RECONCILIATION STATEMENT"
        ws_r["A1"].font = Font(name="Arial", size=14, bold=True, color=WHITE_FONT)
        ws_r["A2"] = f"Generated: {datetime.now().strftime('%B %d, %Y  %H:%M')}"
        ws_r["A2"].font = Font(name="Arial", size=10, color=HEADER_FONT)

        ws_r.cell(4, 1, "")  # spacer

        # Section 1 — Adjustments to Books
        _title("1.  Adjustments to Company Books", 5)
        _row("Ending balance per Books", recon["closing_book"], bold=True)
        for it in recon["book_adj_items"]:
            sign = "(+)" if it["effect"] >= 0 else "(−)"
            _row(f"{it['date']}  ·  {it['desc']}  [{it['type']}]",
                 abs(it["effect"]), sign=sign, indent=True)
        if recon["rounding_items"]:
            _row("— Approved rounding / recording differences —",
                 indent=True)
            for it in recon["rounding_items"]:
                sign = "(+)" if it["adj"] >= 0 else "(−)"
                _row(
                    f"{it['desc']}   "
                    f"(Books ${it['co_amt']:,.2f} → Bank ${it['bk_amt']:,.2f})",
                    abs(it["adj"]), sign=sign, indent=True,
                )
        _row("Adjusted Book Balance", recon["adjusted_book"],
             bold=True, fill=GREEN_FILL)

        # Section 2 — Adjustments to Bank
        ws_r.cell(ws_r.max_row + 2, 1, "")
        _title("2.  Adjustments to Bank Balance", ws_r.max_row + 1)
        _row("Ending balance per Bank", recon["closing_bank"], bold=True)
        for it in recon["bank_adj_items"]:
            sign = "(+)" if it["effect"] >= 0 else "(−)"
            _row(f"{it['date']}  ·  {it['desc']}  [{it['type']}]",
                 abs(it["effect"]), sign=sign, indent=True)
        _row("Adjusted Bank Balance", recon["adjusted_bank"],
             bold=True, fill=GREEN_FILL)

        # Section 3 — Difference
        ws_r.cell(ws_r.max_row + 2, 1, "")
        _title("3.  Reconciliation Result", ws_r.max_row + 1)
        _row("Adjusted Book Balance", recon["adjusted_book"], bold=True)
        _row("Adjusted Bank Balance", recon["adjusted_bank"], bold=True)
        diff_fill = GREEN_FILL if abs(recon["difference"]) < 0.005 else RED_FILL
        _row("DIFFERENCE", recon["difference"], bold=True, fill=diff_fill)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# CONFIDENCE BAR HTML
# ─────────────────────────────────────────────────────────────────────────────
def conf_bar(score):
    color = "#22c55e" if score >= 85 else "#eab308" if score >= 60 else "#ef4444"
    return (
        f'<div class="conf-bar-wrap">'
        f'<div class="conf-bar-fill" style="width:{score}%; background:{color};"></div>'
        f'</div><small style="color:#8899aa;font-size:0.72rem;">{score}%</small>'
    )


# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR  ── Manual Control Center
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="padding:16px 0 8px 0;">
      <div style="font-family:'IBM Plex Mono',monospace;color:#7ab3d4;font-size:0.78rem;
                  font-weight:600;letter-spacing:2px;text-transform:uppercase;">
        ⚙️ Control Center
      </div>
      <div style="color:#3d6080;font-size:0.75rem;margin-top:4px;">
        CMA Manual Overrides
      </div>
    </div>
    <hr style="border-color:#1e2d3d;margin:0 0 16px 0;">
    """, unsafe_allow_html=True)

    st.markdown("**Date Tolerance**")
    date_tolerance = st.slider(
        "Max days difference allowed",
        min_value=0, max_value=30, value=3, step=1,
        help="Exact and suggested matches must fall within this date window."
    )

    st.markdown("**Rounding Tolerance**")
    rounding_tolerance = st.number_input(
        "Max $ amount difference allowed",
        min_value=0.00, max_value=50.00, value=0.10,
        step=0.05, format="%.2f",
        help="Suggested matches: amount difference must be ≤ this value. "
             "No rounding outside this limit is ever applied."
    )

    st.markdown("**Fuzzy Text Threshold**")
    fuzzy_threshold = st.slider(
        "Min text similarity score (0–100)",
        min_value=0, max_value=100, value=50, step=5,
        help="Descriptions below this similarity score will never be suggested."
    )

    st.markdown("---")

    st.markdown("""
    <div style="font-family:'IBM Plex Mono',monospace;color:#7ab3d4;font-size:0.75rem;
                letter-spacing:1.5px;text-transform:uppercase;margin-bottom:10px;">
      💼 Ending Balances
    </div>
    """, unsafe_allow_html=True)

    ending_book = st.number_input(
        "Per Company Books (ending)",
        min_value=0.00, value=74_811.66,
        step=1000.00, format="%.2f",
        help="Cash balance per the company's general ledger at the end of the period."
    )
    ending_bank = st.number_input(
        "Per Bank Statement (ending)",
        min_value=0.00, value=75_849.36,
        step=1000.00, format="%.2f",
        help="Cash balance per the bank statement at the end of the period."
    )

    st.markdown("---")

    st.markdown("""
    <div style="font-family:'IBM Plex Mono',monospace;color:#7ab3d4;font-size:0.75rem;
                letter-spacing:1.5px;text-transform:uppercase;margin-bottom:10px;">
      📂 Data Upload
    </div>
    """, unsafe_allow_html=True)

    use_sample = st.toggle("Use sample data", value=True)

    if not use_sample:
        co_file = st.file_uploader(
            "Company Records (CSV/Excel)",
            type=["csv", "xlsx"],
            key="co_upload"
        )
        bk_file = st.file_uploader(
            "Bank Statement (CSV/Excel)",
            type=["csv", "xlsx"],
            key="bk_upload"
        )
        st.markdown("""
        <div class="info-box">
          Required columns:<br>
          <code>Date, Description, Amount</code><br>
          Optional: <code>Reference</code>
        </div>
        """, unsafe_allow_html=True)
    else:
        co_file = None
        bk_file = None

    st.markdown("---")
    run_btn = st.button("▶️  RUN RECONCILIATION", use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="recon-header">
  <div>
    <span class="badge-cma">CMA TOOL</span>
    <h1>🏦 Bank Reconciliation Engine</h1>
    <p>Smart matching with manual control — every approval is yours.</p>
  </div>
</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# LOAD DATA
# ─────────────────────────────────────────────────────────────────────────────
def load_df(file_obj):
    if file_obj.name.endswith(".csv"):
        df = pd.read_csv(file_obj)
    else:
        df = pd.read_excel(file_obj)
    df.columns = [c.strip().title() for c in df.columns]
    df["Date"]   = pd.to_datetime(df["Date"])
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)
    if "Reference" not in df.columns:
        df["Reference"] = ""
    return df


if run_btn or st.session_state.company_df is not None:
    if run_btn:
        st.session_state.approved_pairs = set()
        st.session_state.rejected_pairs = set()

        if use_sample:
            co_df, bk_df = generate_sample_data()
        else:
            if co_file is None or bk_file is None:
                st.error("Please upload both Company Records and Bank Statement files.")
                st.stop()
            co_df = load_df(co_file)
            bk_df = load_df(bk_file)

        st.session_state.company_df = co_df
        st.session_state.bank_df    = bk_df

    co_df = st.session_state.company_df
    bk_df = st.session_state.bank_df

    results, unmatched_co, unmatched_bk = run_matching(
        co_df, bk_df, date_tolerance, rounding_tolerance, fuzzy_threshold
    )

    exact_list  = [r for r in results if r["match_type"] == "exact"]
    sugg_list   = [r for r in results if r["match_type"] == "suggested"]
    appr_list   = [r for r in results if r["match_type"] == "suggested" and r["approved"]]

    # ── KPI Row ───────────────────────────────────────────────────────────────
    k1, k2, k3, k4, k5 = st.columns(5)
    kpi_data = [
        (k1, len(exact_list),   "Exact Matches",       "green"),
        (k2, len(appr_list),    "Approved Matches",    "green"),
        (k3, len(sugg_list),    "Pending Review",      "yellow"),
        (k4, len(unmatched_co), "Unmatched — Company", "red"),
        (k5, len(unmatched_bk), "Unmatched — Bank",    "red"),
    ]
    for col, val, label, color in kpi_data:
        with col:
            st.markdown(f"""
            <div class="metric-card {color}">
              <div class="val">{val}</div>
              <div class="lbl">{label}</div>
            </div>
            """, unsafe_allow_html=True)

    # ── Active Controls Summary ───────────────────────────────────────────────
    st.markdown(f"""
    <div class="info-box">
      Active rules → <strong>Date Tolerance:</strong> ±{date_tolerance} days &nbsp;|&nbsp;
      <strong>Rounding Tolerance:</strong> ${rounding_tolerance:.2f} max &nbsp;|&nbsp;
      <strong>Fuzzy Threshold:</strong> {fuzzy_threshold}%
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")

    # ── Dashboard: Pie + Amount Balance ───────────────────────────────────────
    col_pie, col_bal = st.columns([1, 1])

    with col_pie:
        st.markdown('<div class="section-title">📊 Match Status Overview</div>',
                    unsafe_allow_html=True)
        labels  = ["Exact Match", "Approved", "Pending Review",
                   "Unmatched Co.", "Unmatched Bank"]
        values  = [len(exact_list), len(appr_list), len(sugg_list) - len(appr_list),
                   len(unmatched_co), len(unmatched_bk)]
        colors  = ["#22c55e", "#16a34a", "#eab308", "#ef4444", "#dc2626"]

        fig_pie = go.Figure(go.Pie(
            labels=labels, values=values, hole=0.55,
            marker=dict(colors=colors,
                        line=dict(color="#0f1117", width=2)),
            textinfo="label+percent",
            textfont=dict(size=11, family="IBM Plex Mono"),
            hovertemplate="%{label}: %{value}<extra></extra>",
        ))
        fig_pie.update_layout(
            paper_bgcolor="#0f1117", plot_bgcolor="#0f1117",
            font=dict(color="#c8d8e8", family="IBM Plex Sans"),
            showlegend=False,
            margin=dict(t=10, b=10, l=10, r=10),
            height=280,
            annotations=[dict(
                text=f"<b>{sum(values)}</b><br>items",
                x=0.5, y=0.5, font_size=16,
                font_color="#e8f4fd",
                font_family="IBM Plex Mono",
                showarrow=False
            )]
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    with col_bal:
        st.markdown('<div class="section-title">💰 Amount Reconciliation</div>',
                    unsafe_allow_html=True)

        matched_co_total  = sum(r["company_amount"] for r in results)
        matched_bk_total  = sum(r["bank_amount"]    for r in results)
        unmatch_co_total  = unmatched_co["Amount"].sum() if len(unmatched_co) > 0 else 0
        unmatch_bk_total  = unmatched_bk["Amount"].sum() if len(unmatched_bk) > 0 else 0

        cats   = ["Matched (Co.)", "Matched (Bank)", "Unmatched (Co.)", "Unmatched (Bank)"]
        amts   = [matched_co_total, matched_bk_total, unmatch_co_total, unmatch_bk_total]
        bcolors = ["#22c55e", "#16a34a", "#ef4444", "#dc2626"]

        fig_bar = go.Figure(go.Bar(
            x=cats, y=amts,
            marker=dict(color=bcolors, line=dict(color="#0f1117", width=1)),
            text=[f"${v:,.2f}" for v in amts],
            textposition="outside",
            textfont=dict(family="IBM Plex Mono", size=10, color="#c8d8e8"),
            hovertemplate="%{x}: $%{y:,.2f}<extra></extra>",
        ))
        fig_bar.update_layout(
            paper_bgcolor="#0f1117", plot_bgcolor="#151d2b",
            font=dict(color="#c8d8e8", family="IBM Plex Sans"),
            xaxis=dict(gridcolor="#1e2d3d", tickfont=dict(size=10)),
            yaxis=dict(gridcolor="#1e2d3d", tickprefix="$",
                       tickformat=",.0f", tickfont=dict(size=10)),
            margin=dict(t=30, b=10, l=10, r=10),
            height=280,
            showlegend=False,
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    st.markdown("---")

    # ─────────────────────────────────────────────────────────────────────────
    # SECTION 1 — EXACT MATCHES
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-title">✅ Exact Matches — Auto Approved</div>',
                unsafe_allow_html=True)

    if exact_list:
        rows_html = ""
        for r in exact_list:
            rows_html += f"""
            <tr class="row-green">
              <td><span class="pill-exact">Exact</span></td>
              <td>{r['company_date']}</td>
              <td>{r['bank_date']}</td>
              <td>{r['company_desc']}</td>
              <td>{r['bank_desc']}</td>
              <td style="font-family:'IBM Plex Mono',monospace">${r['company_amount']:,.2f}</td>
              <td style="font-family:'IBM Plex Mono',monospace">${r['bank_amount']:,.2f}</td>
              <td style="font-family:'IBM Plex Mono',monospace;color:#22c55e">$0.00</td>
              <td style="text-align:center">{r['date_diff_days']}d</td>
              <td>{conf_bar(r['confidence'])}</td>
            </tr>"""
        st.markdown(f"""
        <table class="styled-table">
          <thead><tr>
            <th>Status</th><th>Co. Date</th><th>Bank Date</th>
            <th>Co. Description</th><th>Bank Description</th>
            <th>Co. Amount</th><th>Bank Amount</th><th>Diff</th>
            <th>Date Δ</th><th style="width:120px">Confidence</th>
          </tr></thead>
          <tbody>{rows_html}</tbody>
        </table>""", unsafe_allow_html=True)
    else:
        st.info("No exact matches found with current tolerance settings.")

    st.markdown("---")

    # ─────────────────────────────────────────────────────────────────────────
    # SECTION 2 — SUGGESTED MATCHES (approval workflow)
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-title">🔍 Suggested Matches — Pending Your Approval</div>',
                unsafe_allow_html=True)

    if sugg_list:
        st.markdown("""
        <div class="info-box">
          Review each suggestion below. Nothing is final until you click
          <strong>Approve</strong>. Tick the checkbox, then click the button to confirm.
        </div>
        """, unsafe_allow_html=True)

        for r in sugg_list:
            pair_key   = (r["company_idx"], r["bank_idx"])
            is_approved = pair_key in st.session_state.approved_pairs
            is_rejected = pair_key in st.session_state.rejected_pairs
            status_pill = (
                '<span class="pill-approved">Approved</span>'  if is_approved else
                '<span class="pill-unmatched">Rejected</span>' if is_rejected else
                '<span class="pill-suggested">Pending</span>'
            )
            diff_color = "#eab308" if r["amount_diff"] > 0 else "#22c55e"

            with st.container():
                st.markdown(f"""
                <div class="approve-area">
                  <table class="styled-table" style="margin:0">
                    <thead><tr>
                      <th>Status</th><th>Co. Date</th><th>Bank Date</th>
                      <th>Co. Description</th><th>Bank Description</th>
                      <th>Co. Amount</th><th>Bank Amount</th>
                      <th>Amt Diff</th><th>Date Δ</th>
                      <th>Fuzzy</th><th>Confidence</th>
                    </tr></thead>
                    <tbody><tr class="row-yellow">
                      <td>{status_pill}</td>
                      <td>{r['company_date']}</td>
                      <td>{r['bank_date']}</td>
                      <td>{r['company_desc']}</td>
                      <td>{r['bank_desc']}</td>
                      <td style="font-family:'IBM Plex Mono',monospace">${r['company_amount']:,.2f}</td>
                      <td style="font-family:'IBM Plex Mono',monospace">${r['bank_amount']:,.2f}</td>
                      <td style="font-family:'IBM Plex Mono',monospace;color:{diff_color}">${r['amount_diff']:.2f}</td>
                      <td style="text-align:center">{r['date_diff_days']}d</td>
                      <td style="text-align:center">{r['fuzzy_score']}%</td>
                      <td>{conf_bar(r['confidence'])}</td>
                    </tr></tbody>
                  </table>
                </div>
                """, unsafe_allow_html=True)

                ba, bb, _ = st.columns([1, 1, 6])
                with ba:
                    if st.button(
                        "✅ Approve",
                        key=f"approve_{pair_key}",
                        disabled=is_approved,
                    ):
                        st.session_state.approved_pairs.add(pair_key)
                        st.session_state.rejected_pairs.discard(pair_key)
                        st.rerun()
                with bb:
                    if st.button(
                        "❌ Reject",
                        key=f"reject_{pair_key}",
                        disabled=is_rejected,
                    ):
                        st.session_state.rejected_pairs.add(pair_key)
                        st.session_state.approved_pairs.discard(pair_key)
                        st.rerun()
    else:
        st.info("No suggested matches found. Try increasing the rounding tolerance or loosening the fuzzy threshold.")

    st.markdown("---")

    # ─────────────────────────────────────────────────────────────────────────
    # SECTION 3 — UNMATCHED ITEMS
    # ─────────────────────────────────────────────────────────────────────────
    col_uco, col_ubk = st.columns(2)

    with col_uco:
        st.markdown('<div class="section-title">🔴 Unmatched — Company Records</div>',
                    unsafe_allow_html=True)
        if len(unmatched_co) > 0:
            rows = ""
            for _, row in unmatched_co.iterrows():
                rows += f"""<tr class="row-red">
                  <td>{row['Date'].strftime('%Y-%m-%d')}</td>
                  <td>{row['Description']}</td>
                  <td style="font-family:'IBM Plex Mono',monospace">${row['Amount']:,.2f}</td>
                  <td>{row.get('Reference','')}</td>
                </tr>"""
            st.markdown(f"""
            <table class="styled-table">
              <thead><tr><th>Date</th><th>Description</th>
                <th>Amount</th><th>Reference</th></tr></thead>
              <tbody>{rows}</tbody>
            </table>""", unsafe_allow_html=True)
            total_uco = unmatched_co["Amount"].sum()
            st.markdown(
                f'<div style="text-align:right;font-family:IBM Plex Mono,monospace;'
                f'color:#ef4444;font-size:0.85rem;margin-top:6px;">'
                f'Total: ${total_uco:,.2f}</div>',
                unsafe_allow_html=True
            )
        else:
            st.success("All company records matched.")

    with col_ubk:
        st.markdown('<div class="section-title">🔴 Unmatched — Bank Statement</div>',
                    unsafe_allow_html=True)
        if len(unmatched_bk) > 0:
            rows = ""
            for _, row in unmatched_bk.iterrows():
                rows += f"""<tr class="row-red">
                  <td>{row['Date'].strftime('%Y-%m-%d')}</td>
                  <td>{row['Description']}</td>
                  <td style="font-family:'IBM Plex Mono',monospace">${row['Amount']:,.2f}</td>
                  <td>{row.get('Reference','')}</td>
                </tr>"""
            st.markdown(f"""
            <table class="styled-table">
              <thead><tr><th>Date</th><th>Description</th>
                <th>Amount</th><th>Reference</th></tr></thead>
              <tbody>{rows}</tbody>
            </table>""", unsafe_allow_html=True)
            total_ubk = unmatched_bk["Amount"].sum()
            st.markdown(
                f'<div style="text-align:right;font-family:IBM Plex Mono,monospace;'
                f'color:#ef4444;font-size:0.85rem;margin-top:6px;">'
                f'Total: ${total_ubk:,.2f}</div>',
                unsafe_allow_html=True
            )
        else:
            st.success("All bank statement items matched.")

    st.markdown("---")

    # ─────────────────────────────────────────────────────────────────────────
    # BANK RECONCILIATION STATEMENT
    # ─────────────────────────────────────────────────────────────────────────
    recon = compute_reconciliation(
        co_df, bk_df, results,
        ending_book, ending_bank,
        st.session_state.approved_pairs,
    )

    st.markdown('<div class="section-title">📋 Bank Reconciliation Statement</div>',
                unsafe_allow_html=True)

    st.markdown("""
    <div class="info-box">
      Brings the <strong>per-books</strong> and <strong>per-bank</strong> balances together by
      adjusting for unmatched items on each side. The <strong>Difference</strong> at the bottom
      should be <strong>0.00</strong> when every item is matched or explained.
    </div>
    """, unsafe_allow_html=True)

    diff_color = "#22c55e" if abs(recon["difference"]) < 0.005 else "#ef4444"
    diff_label = "RECONCILED ✓" if abs(recon["difference"]) < 0.005 else "OUT OF BALANCE"

    # Two side-by-side columns: Per Books | Per Bank
    cb_col, bk_col = st.columns(2)

    # ── Per Books column ────────────────────────────────────────────────────
    with cb_col:
        rows_html = f"""
        <tr style="background:#1a2a3a;font-weight:600">
            <td>Ending balance per Books</td>
            <td style="font-family:'IBM Plex Mono',monospace;text-align:right;color:#7ab3d4">
                ${recon['closing_book']:,.2f}</td></tr>
        """
        for it in recon["book_adj_items"]:
            color = "#22c55e" if it["effect"] >= 0 else "#ef4444"
            sign = "+" if it["effect"] >= 0 else "−"
            rows_html += f"""
            <tr><td style="padding-left:18px;color:#a8c0d4">
                    <small>{it['date']}</small> · {it['desc']}
                    <br><small style="color:#5a7590">{it['type']}</small></td>
                <td style="font-family:'IBM Plex Mono',monospace;text-align:right;color:{color}">
                    {sign}${abs(it['effect']):,.2f}</td></tr>"""

        # Each approved rounding/recording difference as its own line
        if recon["rounding_items"]:
            rows_html += """
            <tr><td colspan="2" style="padding:6px 18px;color:#7ab3d4;
                    font-family:'IBM Plex Mono',monospace;font-size:0.72rem;
                    letter-spacing:1px;text-transform:uppercase;
                    border-top:1px dashed #2a4a6b;">
                Approved rounding / recording differences
            </td></tr>"""
        for it in recon["rounding_items"]:
            color = "#22c55e" if it["adj"] >= 0 else "#ef4444"
            sign = "+" if it["adj"] >= 0 else "−"
            rows_html += f"""
            <tr><td style="padding-left:18px;color:#a8c0d4">
                    {it['desc']}
                    <br><small style="color:#5a7590">
                        Books recorded ${it['co_amt']:,.2f} · Bank cleared ${it['bk_amt']:,.2f}
                    </small></td>
                <td style="font-family:'IBM Plex Mono',monospace;text-align:right;color:{color}">
                    {sign}${abs(it['adj']):,.2f}</td></tr>"""

        rows_html += f"""
        <tr style="background:#0d2818;font-weight:700;color:#22c55e">
            <td>Adjusted Book Balance</td>
            <td style="font-family:'IBM Plex Mono',monospace;text-align:right">
                ${recon['adjusted_book']:,.2f}</td></tr>
        """

        st.markdown(f"""
        <table class="styled-table">
          <thead><tr><th>Per Company Books</th><th style="width:140px;text-align:right">Amount</th></tr></thead>
          <tbody>{rows_html}</tbody>
        </table>
        """, unsafe_allow_html=True)

    # ── Per Bank column ─────────────────────────────────────────────────────
    with bk_col:
        rows_html = f"""
        <tr style="background:#1a2a3a;font-weight:600">
            <td>Ending balance per Bank</td>
            <td style="font-family:'IBM Plex Mono',monospace;text-align:right;color:#7ab3d4">
                ${recon['closing_bank']:,.2f}</td></tr>
        """
        for it in recon["bank_adj_items"]:
            color = "#22c55e" if it["effect"] >= 0 else "#ef4444"
            sign = "+" if it["effect"] >= 0 else "−"
            rows_html += f"""
            <tr><td style="padding-left:18px;color:#a8c0d4">
                    <small>{it['date']}</small> · {it['desc']}
                    <br><small style="color:#5a7590">{it['type']}</small></td>
                <td style="font-family:'IBM Plex Mono',monospace;text-align:right;color:{color}">
                    {sign}${abs(it['effect']):,.2f}</td></tr>"""

        rows_html += f"""
        <tr style="background:#0d2818;font-weight:700;color:#22c55e">
            <td>Adjusted Bank Balance</td>
            <td style="font-family:'IBM Plex Mono',monospace;text-align:right">
                ${recon['adjusted_bank']:,.2f}</td></tr>
        """

        st.markdown(f"""
        <table class="styled-table">
          <thead><tr><th>Per Bank Statement</th><th style="width:140px;text-align:right">Amount</th></tr></thead>
          <tbody>{rows_html}</tbody>
        </table>
        """, unsafe_allow_html=True)

    # ── Final difference banner ─────────────────────────────────────────────
    st.markdown(f"""
    <div style="margin-top:20px;padding:20px 28px;border-radius:10px;
                background:linear-gradient(135deg,#1a2332 0%,#0d1f35 100%);
                border:2px solid {diff_color};display:flex;
                justify-content:space-between;align-items:center;">
      <div>
        <div style="font-family:'IBM Plex Mono',monospace;color:{diff_color};
                    font-size:0.75rem;letter-spacing:2px;font-weight:600;">
          {diff_label}
        </div>
        <div style="color:#c8d8e8;font-size:1.05rem;margin-top:4px;">
          Adjusted Book ${recon['adjusted_book']:,.2f}
          &nbsp;−&nbsp;
          Adjusted Bank ${recon['adjusted_bank']:,.2f}
        </div>
      </div>
      <div style="font-family:'IBM Plex Mono',monospace;color:{diff_color};
                  font-size:2rem;font-weight:700;">
        ${recon['difference']:,.2f}
      </div>
    </div>
    """, unsafe_allow_html=True)

    if abs(recon["difference"]) >= 0.005:
        st.warning(
            "💡 Tip: Approve any pending suggested matches above so their amount "
            "differences are captured as rounding adjustments. Any remaining "
            "discrepancy may need a manual journal entry or a missing transaction."
        )

    st.markdown("---")

    # ─────────────────────────────────────────────────────────────────────────
    # EXPORT
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-title">📤 Export Reconciliation Report</div>',
                unsafe_allow_html=True)

    ec1, ec2 = st.columns([2, 5])
    with ec1:
        xlsx_buf = export_excel(results, unmatched_co, unmatched_bk, recon)
        st.download_button(
            label="⬇  Download Excel Report",
            data=xlsx_buf,
            file_name=f"bank_recon_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with ec2:
        approved_count = len(st.session_state.approved_pairs)
        st.markdown(f"""
        <div class="info-box" style="margin:0">
          Report includes: {len(exact_list)} exact matches, {approved_count} approved suggestions,
          {len(unmatched_co)} unmatched company items, {len(unmatched_bk)} unmatched bank items.
          Worksheets: <em>Summary · Matches · Unmatched - Company · Unmatched - Bank</em>
        </div>
        """, unsafe_allow_html=True)

else:
    # Welcome screen
    st.markdown("""
    <div style="text-align:center;padding:60px 20px;">
      <div style="font-size:3.5rem;margin-bottom:20px">🏦</div>
      <div style="font-family:'IBM Plex Mono',monospace;color:#7ab3d4;
                  font-size:1.1rem;font-weight:600;letter-spacing:1px;margin-bottom:12px;">
        Ready to reconcile
      </div>
      <div style="color:#4a6a84;font-size:0.9rem;max-width:480px;margin:0 auto;">
        Configure your matching rules in the Control Center sidebar, then click
        <strong style="color:#7ab3d4">RUN RECONCILIATION</strong>.
        Toggle "Use sample data" to try a demo with 17 company + 19 bank records
        that reconcile to <strong style="color:#22c55e">$0.00</strong> using the default ending balances.
      </div>
    </div>
    """, unsafe_allow_html=True)