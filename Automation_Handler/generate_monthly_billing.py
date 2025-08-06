import os
from Loan import Loan
from Rate_Calculation import *
from excel_adjustments import create_new_workbook, append_row

# --- your loan setup ---
loan = Loan('10000000', '3%', '4.327%', '2025-07-15', '50%')

interest_period_val = interest_period(loan.closing_date)
all_in_rate        = calc_all_in_rate(loan.rate_spread, loan.sofr_rate)
total_interest_due = calc_tid(all_in_rate, interest_period_val, loan.loan_amount)
pik_interest_due   = calc_pik_interest(total_interest_due, loan.pik_interest)
cash_interest_due  = calc_cash_interest(total_interest_due, loan.cash_interest)

# --- file/worksheet settings ---
file_path = "C://Users//Connor Boos//Documents//Test.xlsx"
sheet_name = "Test"

# header row (only needed on first creation)
headers = [
    "Transaction Type"
    "Transaction Date",
    "Days",
    "Transaction Amount",
    "Principal"
    "Interest",
    "PIK"
    "All in Interest Rate",
    "Accrued Interest",
    "Beginning Principal"
    "Ending Principal"
    "Rate Spread",
    "SOFR Rate",
    "Total Interest Due",
    "Cash Interest",
    "PIK Interest"
]

# the row you’ll always append
new_row = [
    loan.closing_date,
    interest_period_val,
    f"{loan.rate_spread}",  # keep as string or convert to float if desired
    f"{loan.sofr_rate}",
    total_interest_due,
    cash_interest_due,
    pik_interest_due
]

if __name__ == "__main__":
    if not os.path.exists(file_path):
        # first run: create workbook with header
        create_new_workbook(file_path, sheet_name, [headers])
    # append this month’s data
    append_row(file_path, sheet_name, new_row, 
               formats={
                   0: "mm/dd/yyyy",
                   4: '"$"#,##0.00',
                   5: '"$"#,##0.00',
                   6: '"$"#,##0.00'
               }
               )
    print(f"Appended row for period ending {interest_period_val} to {file_path}")