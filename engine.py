"""
Gromor Billing Engine
Calculates monthly service fee based on Schedule III of the MSA:
    Service Fee = Y + F - X
    Y = Total interest collected (incl. delayed interest)
    F = 50% of foreclosure charges (excl. GST)
    X = Gromor hurdle @ 19.75% p.a. on daily closing POS
"""

import pandas as pd
from datetime import date, timedelta


HURDLE_RATE = 0.1975 / 365
EXCLUDE_LOAN_IDS = []  # add test/zero-rate loan IDs here if needed


def load_inputs(loan_path, payments_path, foreclosure_path=None):
    loans = pd.read_excel(loan_path)
    payments = pd.read_excel(payments_path)
    payments["Payment Date"] = pd.to_datetime(payments["Payment Date"], dayfirst=True)
    payments.rename(columns={"Interest Received (₹),": "Interest Received"}, inplace=True)

    foreclosure = pd.DataFrame(columns=["Date", "Amount"])
    if foreclosure_path:
        foreclosure = pd.read_excel(foreclosure_path)
        foreclosure.columns = ["Date", "Amount"]
        foreclosure["Date"] = pd.to_datetime(foreclosure["Date"], dayfirst=True)

    # Exclude zero-rate and test loans
    loans = loans[~loans["Loan ID"].isin(EXCLUDE_LOAN_IDS)]
    loans = loans[loans["Rate of Interest (%)"] > 0].reset_index(drop=True)

    return loans, payments, foreclosure


def build_contracted_schedule(principal, emi_start, emi, customer_rate):
    weekly_rate = customer_rate / 52
    con_pos = principal
    reductions = {}
    d = emi_start
    for _ in range(300):
        interest = round(con_pos * weekly_rate, 2)
        princ = round(emi - interest, 2)
        reductions[d] = princ
        con_pos = round(con_pos - princ, 2)
        if con_pos <= 0:
            break
        d += timedelta(weeks=1)
    return reductions


def get_month_ranges(months):
    ranges = []
    for m in months:
        dt = pd.to_datetime(m, format="%b %Y")
        first = dt.date().replace(day=1)
        last = (dt + pd.offsets.MonthEnd(0)).date()
        ranges.append((first, last, m))
    return ranges


def build_daily_data(loans, payments, months):
    month_ranges = get_month_ranges(months)
    end_date = max(r[1] for r in month_ranges)

    all_daily = []

    for _, loan in loans.iterrows():
        loan_id = loan["Loan ID"]
        principal = loan["Gross Amount Disbursed"]
        disburse = pd.to_datetime(loan["Disbursement Date"]).date()
        emi_start = pd.to_datetime(loan["EMI Start Date"]).date()
        emi = loan["Installment Amount"]
        customer_rate = loan["Rate of Interest (%)"]
        daily_rate_cust = customer_rate / 365

        if disburse > end_date:
            continue

        # Payment maps
        lp = payments[payments["Loan ID"] == loan_id]
        payment_map = {}
        interest_map = {}
        for _, row in lp.iterrows():
            d = row["Payment Date"].date()
            payment_map[d] = payment_map.get(d, 0) + row["Principal Received (₹)"]
            interest_map[d] = interest_map.get(d, 0) + row["Interest Received"]

        # Contracted schedule
        contracted_reductions = build_contracted_schedule(
            principal, emi_start, emi, customer_rate
        )

        # Last EMI per month for tail day detection
        last_emi_per_month = {}
        for m_start, m_end, m_label in month_ranges:
            emi_in_m = [d for d in contracted_reductions if m_start <= d <= m_end]
            last_emi_per_month[m_label] = max(emi_in_m) if emi_in_m else None

        actual_pos = principal
        contracted_pos = principal
        current = disburse

        while current <= end_date:
            month_label = current.strftime("%b %Y")
            if month_label not in [r[2] for r in month_ranges]:
                # advance past months not in scope
                if current in contracted_reductions:
                    contracted_pos = round(contracted_pos - contracted_reductions[current], 2)
                actual_pos = round(actual_pos - payment_map.get(current, 0), 2)
                current += timedelta(days=1)
                continue

            princ_paid = payment_map.get(current, 0)
            int_collected = interest_map.get(current, 0)
            act_close = round(actual_pos - princ_paid, 2)
            hurdle_charge = round(act_close * HURDLE_RATE, 2)
            con_int = round(contracted_pos * daily_rate_cust, 2)
            unrealised = round(con_int - hurdle_charge, 2)

            last_emi = last_emi_per_month.get(month_label)
            is_tail = (last_emi is None) or (current > last_emi)

            all_daily.append({
                "loan_id": loan_id,
                "date": current,
                "month": month_label,
                "act_close": act_close,
                "con_pos": contracted_pos,
                "princ_paid": princ_paid,
                "int_collected": int_collected,
                "hurdle": hurdle_charge,
                "con_int": con_int,
                "unrealised": unrealised,
                "is_tail": is_tail,
            })

            actual_pos = act_close
            if current in contracted_reductions:
                contracted_pos = round(contracted_pos - contracted_reductions[current], 2)
            current += timedelta(days=1)

    return pd.DataFrame(all_daily)


def aggregate_daily(daily_df):
    agg = daily_df.groupby(["date", "month"]).agg(
        total_act_close=("act_close", "sum"),
        total_con_pos=("con_pos", "sum"),
        total_princ=("princ_paid", "sum"),
        total_int_collected=("int_collected", "sum"),
        total_hurdle=("hurdle", "sum"),
        total_con_int=("con_int", "sum"),
        total_unrealised=("unrealised", "sum"),
    ).reset_index()

    tail_by_date = daily_df.groupby("date")["is_tail"].any().reset_index()
    agg = agg.merge(tail_by_date.rename(columns={"is_tail": "any_tail"}), on="date")
    return agg


def build_monthly_summary(agg_df, foreclosure_df, months):
    monthly = []

    for month in months:
        mdf = agg_df[agg_df["month"] == month]
        if len(mdf) == 0:
            continue

        int_collected = round(mdf["total_int_collected"].sum(), 2)
        hurdle_charged = round(mdf["total_hurdle"].sum(), 2)
        con_int = round(mdf["total_con_int"].sum(), 2)
        avg_pos = round(mdf["total_act_close"].mean(), 0)

        # Closing carry forward (memo only)
        closing_carry = round(
            mdf[mdf["any_tail"]]["total_unrealised"].sum(), 2
        )

        # 50% foreclosure charges for this month
        if len(foreclosure_df) > 0:
            fc_month = foreclosure_df[
                foreclosure_df["Date"].dt.strftime("%b %Y") == month
            ]["Amount"].sum()
            fees_50pct = round(fc_month * 0.5, 2)
        else:
            fees_50pct = 0.0

        # Service Fee = Y + F - X
        realised = round(int_collected + fees_50pct - hurdle_charged, 2)

        monthly.append({
            "Month": month,
            "Avg Daily Closing POS (₹)": avg_pos,
            "Interest Collected - Y (₹)": int_collected,
            "50% Foreclosure Charges - F (₹)": fees_50pct,
            "Hurdle Charged @ 19.75% - X (₹)": hurdle_charged,
            "Contracted Interest (₹)": con_int,
            "Closing Carry Fwd - Memo (₹)": closing_carry,
            "Realised Income / Service Fee (₹)": realised,
        })

    return pd.DataFrame(monthly)


def detect_months(payments_df):
    """Auto-detect months from payment dates."""
    months = (
        payments_df["Payment Date"]
        .dt.to_period("M")
        .drop_duplicates()
        .sort_values()
    )
    return [str(m.strftime("%b %Y")) for m in months.dt.to_timestamp()]
