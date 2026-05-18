"""
End-to-end test of the Bank Reconciliation app.

Simulates the full app flow:
  1. Load the company + bank statement files (same loader as the app)
  2. Run the matching engine
  3. Auto-approve every suggested match (as a user would)
  4. Compute the bank reconciliation using the ending balances
  5. Validate that Adjusted Books == Adjusted Bank   (difference = 0)
  6. Build the Excel export and verify all expected sheets exist
"""
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook

import app  # imports app.py (the Streamlit script as a module)


def load_like_app(path):
    """Mirror of `load_df` in app.py without needing a Streamlit upload object."""
    if path.lower().endswith(".csv"):
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    df.columns = [c.strip().title() for c in df.columns]
    df["Date"]   = pd.to_datetime(df["Date"])
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)
    if "Reference" not in df.columns:
        df["Reference"] = ""
    return df


def banner(text, ch="="):
    print(ch * 78)
    print(text)
    print(ch * 78)


# ─────────────────────────────────────────────────────────────────────────────
# Test parameters — these mirror the app's sidebar defaults
# ─────────────────────────────────────────────────────────────────────────────
DATE_TOL          = 3
ROUND_TOL         = 0.10
FUZZY_THRESHOLD   = 50
ENDING_BOOK       = 74_811.66
ENDING_BANK       = 75_849.36

COMPANY_FILE      = "company_statement.csv"
BANK_FILE         = "bank_statement.csv"
EXPORT_FILE       = f"e2e_export_{datetime.now().strftime('%H%M%S')}.xlsx"

failures = []


def check(label, condition, *, expected=None, actual=None):
    if condition:
        print(f"  PASS  {label}")
    else:
        msg = f"  FAIL  {label}"
        if expected is not None:
            msg += f"   expected={expected!r}  actual={actual!r}"
        print(msg)
        failures.append(label)


# ─────────────────────────────────────────────────────────────────────────────
# 1. Load files
# ─────────────────────────────────────────────────────────────────────────────
banner("STEP 1   LOAD STATEMENTS")
co_df = load_like_app(COMPANY_FILE)
bk_df = load_like_app(BANK_FILE)

print(f"  Company statement : {len(co_df):>2} transactions  "
      f"(total ${co_df['Amount'].sum():,.2f})")
print(f"  Bank statement    : {len(bk_df):>2} transactions  "
      f"(total ${bk_df['Amount'].sum():,.2f})")
print(f"  Ending per Books  : ${ENDING_BOOK:,.2f}")
print(f"  Ending per Bank   : ${ENDING_BANK:,.2f}")

check("Company statement loaded", len(co_df) > 0)
check("Bank statement loaded",    len(bk_df) > 0)
check("Required columns present (company)",
      set(["Date", "Description", "Amount", "Reference"]).issubset(co_df.columns))
check("Required columns present (bank)",
      set(["Date", "Description", "Amount", "Reference"]).issubset(bk_df.columns))


# ─────────────────────────────────────────────────────────────────────────────
# 2. Run the matching engine
# ─────────────────────────────────────────────────────────────────────────────
banner("STEP 2   RUN MATCHING ENGINE")
results, unmatched_co, unmatched_bk = app.run_matching(
    co_df, bk_df, DATE_TOL, ROUND_TOL, FUZZY_THRESHOLD
)
exact_list = [r for r in results if r["match_type"] == "exact"]
sugg_list  = [r for r in results if r["match_type"] == "suggested"]

print(f"  Exact matches     : {len(exact_list):>2}")
print(f"  Suggested matches : {len(sugg_list):>2}")
print(f"  Unmatched Company : {len(unmatched_co):>2}")
print(f"  Unmatched Bank    : {len(unmatched_bk):>2}")

print("\n  Exact matches:")
for r in exact_list:
    print(f"    [{r['company_date']}]  {r['company_desc']:<42}  "
          f"${r['company_amount']:>9,.2f}")

print("\n  Suggested matches (will be auto-approved below):")
for r in sugg_list:
    print(f"    [{r['company_date']}]  {r['company_desc']:<42}  "
          f"Books ${r['company_amount']:>8,.2f}  vs  "
          f"Bank ${r['bank_amount']:>8,.2f}  "
          f"(diff ${r['amount_diff']:.2f}, fuzzy {r['fuzzy_score']}%)")


# ─────────────────────────────────────────────────────────────────────────────
# 3. Auto-approve all suggested matches (simulating the user clicking Approve)
# ─────────────────────────────────────────────────────────────────────────────
banner("STEP 3   AUTO-APPROVE SUGGESTED MATCHES")
approved = {(r["company_idx"], r["bank_idx"]) for r in sugg_list}
print(f"  Approved {len(approved)} suggestions")


# ─────────────────────────────────────────────────────────────────────────────
# 4. Compute the reconciliation
# ─────────────────────────────────────────────────────────────────────────────
banner("STEP 4   BANK RECONCILIATION STATEMENT")
recon = app.compute_reconciliation(
    co_df, bk_df, results, ENDING_BOOK, ENDING_BANK, approved
)

print()
print("  PER COMPANY BOOKS")
print(f"    Ending balance per Books              ${recon['closing_book']:>12,.2f}")
for it in recon["book_adj_items"]:
    sign = "+" if it["effect"] >= 0 else "-"
    print(f"      {sign} {it['desc']:<38}  ${abs(it['effect']):>10,.2f}   "
          f"[{it['type']}]")
if recon["rounding_items"]:
    print(f"      --- approved rounding / recording diffs ---")
    for it in recon["rounding_items"]:
        sign = "+" if it["adj"] >= 0 else "-"
        print(f"      {sign} {it['desc'][:36]:<38}  ${abs(it['adj']):>10,.2f}   "
              f"(books ${it['co_amt']:.2f} -> bank ${it['bk_amt']:.2f})")
print(f"    {'Adjusted Book Balance':<38}        "
      f"${recon['adjusted_book']:>12,.2f}")

print()
print("  PER BANK STATEMENT")
print(f"    Ending balance per Bank               ${recon['closing_bank']:>12,.2f}")
for it in recon["bank_adj_items"]:
    sign = "+" if it["effect"] >= 0 else "-"
    print(f"      {sign} {it['desc']:<38}  ${abs(it['effect']):>10,.2f}   "
          f"[{it['type']}]")
print(f"    {'Adjusted Bank Balance':<38}        "
      f"${recon['adjusted_bank']:>12,.2f}")

print()
print(f"  DIFFERENCE  =  Adjusted Books - Adjusted Bank  =  "
      f"${recon['difference']:,.2f}")
print()

check("Adjusted balances are equal",
      recon["adjusted_book"] == recon["adjusted_bank"],
      expected=recon["adjusted_book"], actual=recon["adjusted_bank"])
check("Difference is zero",
      abs(recon["difference"]) < 0.005, expected=0.00, actual=recon["difference"])
check("All bank fees captured as adjustments to books",
      any("service charge" in i["desc"].lower() for i in recon["book_adj_items"]))
check("Interest captured as positive adjustment",
      any(i["effect"] > 0 and "interest" in i["desc"].lower()
          for i in recon["book_adj_items"]))
check("Outstanding checks captured as adjustments to bank",
      any("outstanding" in i["desc"].lower() for i in recon["bank_adj_items"]))
check("Rounding diff applied for Tech Corp",
      any("tech corp" in i["desc"].lower() for i in recon["rounding_items"]))


# ─────────────────────────────────────────────────────────────────────────────
# 5. Excel export
# ─────────────────────────────────────────────────────────────────────────────
banner("STEP 5   EXCEL EXPORT")
buf = app.export_excel(results, unmatched_co, unmatched_bk, recon)
with open(EXPORT_FILE, "wb") as f:
    f.write(buf.getvalue())

wb = load_workbook(EXPORT_FILE)
print(f"  Saved: {EXPORT_FILE}")
print(f"  Sheets: {wb.sheetnames}")

expected_sheets = ["Summary", "Matches", "Unmatched - Company",
                   "Unmatched - Bank", "Reconciliation Statement"]
for s in expected_sheets:
    check(f"Sheet '{s}' present", s in wb.sheetnames)

# Sanity-check the Reconciliation Statement sheet
ws = wb["Reconciliation Statement"]
all_text = " ".join(
    str(c.value) for row in ws.iter_rows() for c in row if c.value is not None
).lower()
check("Reconciliation sheet contains 'Adjusted Book Balance'",
      "adjusted book balance" in all_text)
check("Reconciliation sheet contains 'Adjusted Bank Balance'",
      "adjusted bank balance" in all_text)
check("Reconciliation sheet contains 'DIFFERENCE'",
      "difference" in all_text)


# ─────────────────────────────────────────────────────────────────────────────
# Summary
# ─────────────────────────────────────────────────────────────────────────────
banner("RESULT", "=")
if failures:
    print(f"  {len(failures)} test(s) FAILED:")
    for f in failures:
        print(f"    - {f}")
    raise SystemExit(1)
print("  ALL TESTS PASSED")
print(f"  Difference = ${recon['difference']:.2f}  (Adjusted balances match)")
