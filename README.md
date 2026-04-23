# Gromor Billing Engine

Calculates monthly service fee for Shiprocket's lending partnership with Gromor Finance.

## Formula (Schedule III of MSA)

```
Service Fee = Y + F − X
```

| Variable | Description |
|---|---|
| **Y** | Total interest collected (incl. delayed interest) |
| **F** | 50% of foreclosure charges (excl. GST) |
| **X** | Gromor hurdle @ 19.75% p.a. on daily closing POS |

## Setup

```bash
pip install -r requirements.txt
```

## Usage

1. Place your input files in the `inputs/` folder:

| File | Required | Description |
|---|---|---|
| `loan_details.xlsx` | ✅ Yes | Loan master with disbursement date, EMI start, rate, tenure |
| `payments.xlsx` | ✅ Yes | Day-wise actual payments with principal + interest breakup |
| `foreclosure_charges.xlsx` | ❌ Optional | Two columns: `Date` and `Amount` (excl. GST) |

2. Run the script:

```bash
python run.py
```

3. Output is saved to `outputs/gromor_billing_<months>.xlsx`

## Output

The Excel report contains:
- **Monthly Summary** sheet — service fee breakdown per month
- **Daily Detail** sheet per month — day-by-day POS, hurdle, contracted interest, unrealised income

## Notes

- Hurdle is calculated on **closing POS** (after principal received on payment day)
- Contracted POS reduces on the EMI due date
- **Closing carry forward** is a memo item only — shows unrealised spread on tail days (days between last EMI of month and month end)
- Loans with 0% interest rate are automatically excluded
- Month is auto-detected from the payments file — no manual date selection needed

## Input File Format

### loan_details.xlsx
Required columns: `Loan ID`, `Gross Amount Disbursed`, `Disbursement Date`, `EMI Start Date`, `Installment Amount`, `Rate of Interest (%)`, `Tenure (Total installments)`

### payments.xlsx
Required columns: `Loan ID`, `Payment Date`, `Principal Received (₹)`, `Interest Received (₹),`

### foreclosure_charges.xlsx
Two columns: `Date`, `Amount`
