"""
Gromor Billing — Run Script
Usage:
    python run.py

Reads from inputs/ folder:
    - loan_details.xlsx
    - payments.xlsx
    - foreclosure_charges.xlsx  (optional)

Writes output to outputs/gromor_billing_<month>.xlsx
"""

import os
import sys
import pandas as pd
from datetime import datetime
from engine import load_inputs, build_daily_data, aggregate_daily, build_monthly_summary, detect_months
from report import write_report

INPUTS_DIR  = "inputs"
OUTPUTS_DIR = "outputs"

LOAN_FILE         = os.path.join(INPUTS_DIR, "loan_details.xlsx")
PAYMENTS_FILE     = os.path.join(INPUTS_DIR, "payments.xlsx")
FORECLOSURE_FILE  = os.path.join(INPUTS_DIR, "foreclosure_charges.xlsx")


def validate_inputs():
    missing = []
    for f in [LOAN_FILE, PAYMENTS_FILE]:
        if not os.path.exists(f):
            missing.append(f)
    if missing:
        print("ERROR: Missing required input files:")
        for f in missing:
            print(f"  - {f}")
        sys.exit(1)

    if not os.path.exists(FORECLOSURE_FILE):
        print("Note: foreclosure_charges.xlsx not found — foreclosure charges will be treated as zero.")
        return None
    return FORECLOSURE_FILE


def main():
    print("=" * 60)
    print("  Gromor Billing Engine")
    print("=" * 60)

    fc_path = validate_inputs()

    print("\nLoading inputs...")
    loans, payments, foreclosure = load_inputs(LOAN_FILE, PAYMENTS_FILE, fc_path)
    print(f"  Loans loaded:    {len(loans)}")
    print(f"  Payment rows:    {len(payments)}")
    if fc_path:
        print(f"  Foreclosure rows: {len(foreclosure)}")

    # Auto-detect months
    months = detect_months(payments)
    print(f"\nDetected months: {', '.join(months)}")

    print("\nBuilding daily POS data...")
    daily_df = build_daily_data(loans, payments, months)
    print(f"  Daily rows built: {len(daily_df):,}")

    print("\nAggregating by date...")
    agg_df = aggregate_daily(daily_df)

    print("\nCalculating monthly summary...")
    monthly_df = build_monthly_summary(agg_df, foreclosure, months)

    print("\n" + "=" * 60)
    print("  Monthly Results")
    print("=" * 60)
    for _, row in monthly_df.iterrows():
        print(f"\n  {row['Month']}:")
        print(f"    Avg daily POS:         ₹{row['Avg Daily Closing POS (₹)']:>15,.0f}")
        print(f"    Interest collected (Y): ₹{row['Interest Collected - Y (₹)']:>14,.2f}")
        print(f"    50% Foreclosure (F):    ₹{row['50% Foreclosure Charges - F (₹)']:>14,.2f}")
        print(f"    Hurdle charged (X):     ₹{row['Hurdle Charged @ 19.75% - X (₹)']:>14,.2f}")
        print(f"    Closing carry fwd:      ₹{row['Closing Carry Fwd - Memo (₹)']:>14,.2f}  (memo)")
        sign = "+" if row['Realised Income / Service Fee (₹)'] >= 0 else ""
        print(f"    Service Fee (Y+F-X):    ₹{sign}{row['Realised Income / Service Fee (₹)']:>13,.2f}  <<<")

    # Output filename
    os.makedirs(OUTPUTS_DIR, exist_ok=True)
    month_tag = "_".join(m.replace(" ", "") for m in months)
    output_path = os.path.join(OUTPUTS_DIR, f"gromor_billing_{month_tag}.xlsx")

    print(f"\nWriting report to {output_path}...")
    write_report(monthly_df, daily_df, output_path)

    print("\nDone.")


if __name__ == "__main__":
    main()
