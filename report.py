"""
Generates the Excel output report.
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def _font(bold=False, color="000000", size=10):
    return Font(name="Arial", bold=bold, color=color, size=size)

def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

def _align(h="right", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _set_hdr(ws, row, col, val, w=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = _font(bold=True, color="FFFFFF", size=10)
    c.fill = _fill("1F4E79")
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if w:
        ws.column_dimensions[get_column_letter(col)].width = w

NUM_FMT  = "#,##0.00"
DATE_FMT = "DD-MMM-YY"
HDR_FILL = _fill("1F4E79")
TOT_FILL = _fill("D6E4F0")
ALT_FILL = _fill("F5F9FF")
PAY_FILL = _fill("E2EFDA")
TAIL_FILL = _fill("EEF4FB")
MEMO_FILL = _fill("FFF2CC")


def write_report(monthly_df, daily_df, output_path):
    wb = Workbook()

    _write_monthly_summary(wb, monthly_df)

    months = monthly_df["Month"].tolist()
    for month in months:
        mdf = daily_df[daily_df["month"] == month].copy()
        if len(mdf) == 0:
            continue
        agg = _aggregate_for_sheet(mdf, daily_df)
        _write_daily_sheet(wb, agg, month)

    wb.save(output_path)
    print(f"Report saved to: {output_path}")


def _write_monthly_summary(wb, monthly_df):
    ws = wb.active
    ws.title = "Monthly Summary"
    ws.freeze_panes = "B4"

    ncols = len(monthly_df.columns)
    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    ws["A1"].value = "Gromor Billing Summary"
    ws["A1"].font = _font(bold=True, color="1F4E79", size=12)
    ws["A1"].alignment = _align("center")

    ws.merge_cells(f"A2:{get_column_letter(ncols)}2")
    ws["A2"].value = (
        "Service Fee = Y + F − X  |  Y = Interest collected  |  "
        "F = 50% Foreclosure charges  |  X = Hurdle @ 19.75% p.a. on daily closing POS  |  "
        "Closing CF = memo only"
    )
    ws["A2"].font = _font(color="595959", size=9)
    ws["A2"].alignment = _align("center")

    col_widths = [12, 20, 20, 20, 20, 18, 20, 22]
    for i, (col, w) in enumerate(zip(monthly_df.columns, col_widths), 1):
        _set_hdr(ws, 3, i, col, w)
    ws.row_dimensions[3].height = 32

    for ri, row in monthly_df.iterrows():
        r = ri + 4
        ws.row_dimensions[r].height = 18
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = _font(size=10)
            c.alignment = _align("right" if ci > 1 else "left")
            if ci > 1:
                c.number_format = NUM_FMT
            if ci == 7:
                c.fill = MEMO_FILL
            elif ri % 2 == 1:
                c.fill = ALT_FILL
            if ci == 8:
                realised = row.iloc[7]
                c.font = _font(color="375623" if realised >= 0 else "A32D2D", size=10)

    # Totals
    tr = len(monthly_df) + 4
    numeric_cols = [2, 3, 4, 5, 6, 8]
    for ci in range(1, len(monthly_df.columns) + 1):
        if ci == 1:
            v = "Total"
        elif ci in numeric_cols:
            v = monthly_df.iloc[:, ci - 1].sum()
        else:
            v = ""
        c = ws.cell(row=tr, column=ci, value=v)
        c.fill = TOT_FILL
        c.alignment = _align("right" if ci > 1 else "left")
        if ci in numeric_cols:
            c.number_format = NUM_FMT
        realised_total = monthly_df.iloc[:, 7].sum()
        c.font = _font(
            bold=True,
            color="375623" if (ci == 8 and realised_total >= 0) else (
                "A32D2D" if (ci == 8 and realised_total < 0) else "000000"
            ),
            size=10,
        )
        c.border = Border(top=Side(style="medium"))


def _aggregate_for_sheet(mdf, full_daily_df):
    agg = mdf.groupby("date").agg(
        total_act_close=("act_close", "sum"),
        total_con_pos=("con_pos", "sum"),
        total_princ=("princ_paid", "sum"),
        total_int_collected=("int_collected", "sum"),
        total_hurdle=("hurdle", "sum"),
        total_con_int=("con_int", "sum"),
        total_unrealised=("unrealised", "sum"),
    ).reset_index()

    tail_by_date = mdf.groupby("date")["is_tail"].any().reset_index()
    agg = agg.merge(
        tail_by_date.rename(columns={"is_tail": "any_tail"}), on="date"
    )
    return agg


def _write_daily_sheet(wb, agg, month):
    ws = wb.create_sheet(month.replace(" ", "_"))
    ws.freeze_panes = "A4"

    ws.merge_cells("A1:I1")
    ws["A1"].value = f"Daily Billing Detail — {month}"
    ws["A1"].font = _font(bold=True, color="1F4E79", size=12)
    ws["A1"].alignment = _align("center")

    ws.merge_cells("A2:I2")
    ws["A2"].value = (
        "Hurdle = Closing POS × 19.75%/365  |  Contracted = Contracted POS × customer rate/365  |  "
        "Unrealised = Contracted − Hurdle  |  Green = payment day  |  Blue = tail day"
    )
    ws["A2"].font = _font(color="595959", size=9)
    ws["A2"].alignment = _align("center")

    d_headers = [
        ("Date", 13), ("Total Closing POS (₹)", 20), ("Total Contracted POS (₹)", 20),
        ("Principal Received (₹)", 20), ("Interest Collected (₹)", 20),
        ("Contracted Interest (₹)", 20), ("Hurdle Charged @ 19.75% (₹)", 22),
        ("Unrealised Income (₹)", 20), ("Tail Day", 9),
    ]
    for i, (h, w) in enumerate(d_headers, 1):
        _set_hdr(ws, 3, i, h, w)
    ws.row_dimensions[3].height = 30

    for ri, row in agg.reset_index(drop=True).iterrows():
        r = ri + 4
        is_tail = row["any_tail"]
        has_payment = row["total_int_collected"] > 0 or row["total_princ"] > 0
        vals = [
            row["date"], row["total_act_close"], row["total_con_pos"],
            row["total_princ"], row["total_int_collected"],
            row["total_con_int"], row["total_hurdle"],
            row["total_unrealised"], "Yes" if is_tail else "",
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = _font(size=9)
            c.alignment = _align("right" if ci > 1 else "left")
            if ci == 1:
                c.number_format = DATE_FMT
            if ci in range(2, 9):
                c.number_format = NUM_FMT
            if has_payment:
                c.fill = PAY_FILL
            elif is_tail:
                c.fill = TAIL_FILL
            elif ri % 2 == 0:
                c.fill = ALT_FILL

    tr = len(agg) + 4
    tot_vals = [
        "Total",
        agg["total_act_close"].sum(), agg["total_con_pos"].sum(),
        agg["total_princ"].sum(), agg["total_int_collected"].sum(),
        agg["total_con_int"].sum(), agg["total_hurdle"].sum(),
        agg["total_unrealised"].sum(), "",
    ]
    for ci, v in enumerate(tot_vals, 1):
        c = ws.cell(row=tr, column=ci, value=v)
        c.font = _font(bold=True, size=10)
        c.fill = TOT_FILL
        c.alignment = _align("right" if ci > 1 else "left")
        if ci in range(2, 9):
            c.number_format = NUM_FMT
        c.border = Border(top=Side(style="medium"))
