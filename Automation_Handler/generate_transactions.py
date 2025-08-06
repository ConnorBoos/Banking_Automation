import os
import re
import sys
import argparse
from datetime import datetime
from Rate_Calculation import *
from excel_adjustments import create_new_workbook, append_row
from load_work_book import append_transaction
from Transaction import Transaction
from load_work_book import load_transactions_from_excel

_MONEY_RE = re.compile(r'[^\d\.\-]')

COLS_IN_ORDER = [
    "Transaction Type",
    "Transaction Date",
    "Days",
    "Transaction Amount",
    "Principal",
    "Interest",
    "PIK",
    "All in Interest Rate",
    "Accrued Interest",
    "Beginning Principal",
    "Ending Principal",
    "Unpaid Accrued Interest",
    "SOFR",
    "Rounded SOFR",
    "SOFR Date",
    "Cash Rate",
    "Floor",
    "PIK rate",
    "Spread",
    "Cash Spread",
    "Unused Fee Rate",
    "Reserve",
    "Escrow",
    "Reserve Rate",
]


def clean_money_regex(s) -> float:
    # … your existing helper …
    if isinstance(s, (int, float)):
        return float(s)
    cleaned = _MONEY_RE.sub('', str(s))
    if cleaned in ("", "-"):
        return 0.0
    return float(cleaned)

def parse_args(argv=None):
    p = argparse.ArgumentParser(
        description="Generate and append transactions to an Excel sheet"
    )
    p.add_argument("--file",   "-f", required=True,
                   help="Path to your Excel workbook")
    p.add_argument("--date",   "-d", required=True,
                   help="Transaction date in MM/DD/YYYY")
    p.add_argument("--type",   "-t", required=True,
                   choices=["Initial Funding", "Draw", "Interest accural"],
                   help="Transaction Type")
    p.add_argument("--amount", "-a", default="0",
                help="Transaction amount (for Draw or Initial Funding)")
    p.add_argument("--sofr",   "-s", default="0%",
                   help="SOFR Rate as percent (e.g. 4.32887%%)")
    p.add_argument("--pik",    "-p", default="0%",
                   help="PIK  Rate as percent (e.g. 0.0000%%)")
    p.add_argument('--sheet', "-sh", default="Spreadsheet",
                   help="Sheet name for transaction details")
    p.add_argument('--cashrate', "--cr", help = "Cash rate for Initial Funding")
    p.add_argument('--floor',    '-fl', help="Floor rate for Initial Funding")
    p.add_argument('--spread', '-sp', help="Spread Rate for Initial Funding")

    # if argv is None, parse_args() will default to sys.argv[1:]
    return p.parse_args(argv)

def main(argv=None):

    args = parse_args(argv)

    file_path = args.file
    if not os.path.exists(file_path):
        print(f"ERROR: Workbook not found at {file_path}", file=sys.stderr)
        sys.exit(1)

    # pull existing transactions
    existing_txs = load_transactions_from_excel(file_path, args.sheet)

    # compute the new row
    # parse args.date into a datetime.date
    try:
        tx_date = datetime.strptime(args.date, "%m/%d/%Y").date()
    except ValueError:
        print("ERROR: --date must be in MM/DD/YYYY format", file=sys.stderr)
        sys.exit(1)

    # compute days since last transaction
    if args.type == "Initial Funding":
        days = ""
        all_in_rate        = calc_all_in_rate(
                                args.spread, 
                                args.sofr
                            )
        total_interest_due = calc_tid(
                                all_in_rate, 
                                0, 
                                clean_money_regex(0)
                            )
        pik_str = args.pik.rstrip('%')     
        pik_val = float(pik_str) / 100 
        pik_interest_due   = calc_pik_interest(
                                total_interest_due, 
                                pik_val
                            )
        cash_str = args.cashrate.rstrip('%')     
        cash_val = float(cash_str) / 100 
        cash_interest_due  = calc_cash_interest(
                                total_interest_due, 
                                cash_val
                            )
    else:
        last_tx = existing_txs[-1]
        days = (tx_date - getattr(last_tx.transaction_date, "date", lambda: last_tx.transaction_date)()).days
        # all‐in rate, total interest, etc.
        all_in_rate        = calc_all_in_rate(
                                f"{last_tx.spread * 100:.5f}%", 
                                args.sofr
                            )
        total_interest_due = calc_tid(
                                all_in_rate, 
                                days, 
                                clean_money_regex(last_tx.ending_principal)
                            )
        pik_interest_due   = calc_pik_interest(
                                total_interest_due, 
                                last_tx.pik_rate
                            )
        cash_interest_due  = calc_cash_interest(
                                total_interest_due, 
                                last_tx.cash_rate
                            )

        # handle transaction amount
    if args.type in ("Draw", "Initial Funding"):
        tx_amount = clean_money_regex(args.amount)  # or pass an extra arg if needed
        principal = ""
        interest = ""
        pik_interest_due = ""
    if args.type == "Initial Funding":
        tx_amount = clean_money_regex(args.amount)
        principal = clean_money_regex(args.amount)
        days = ""
        interest = ""
        pik_interest_due = ""
        beginning_principal = 0
        cash_rate = args.cashrate
        floor = args.floor
        pik_rate = args.pik
        spread = args.spread
        unpaid_accrued_interest = ""
        cash_spread = ""
        unused_fee_rate = ""
        reserve = ""
        escrow = ""
        reserve_rate = ""
        ending_principle = clean_money_regex(args.amount)


    else:
        tx_amount = 0.0
        principal = last_tx.ending_principal
        interest = total_interest_due + clean_money_regex(last_tx.accrued_interest)
        beginning_principal = last_tx.ending_principal
        cash_rate = last_tx.cash_rate
        floor = last_tx.floor
        pik_rate = args.pik
        spread = last_tx.spread
        unpaid_accrued_interest = last_tx.unpaid_accrued_interest
        cash_spread = last_tx.cash_spread
        unused_fee_rate = last_tx.unused_fee_rate
        reserve = last_tx.reserve
        escrow = last_tx.escrow
        reserve_rate = last_tx.reserve_rate
        ending_principle = clean_money_regex(last_tx.ending_principal) + tx_amount + total_interest_due + clean_money_regex(last_tx.accrued_interest)




    if(pik_interest_due == 0):
        pik_interest_due = ""
    if(tx_amount == 0):
        tx_amount = ""

    # build the row in the same order as your headers
    new_row = [
        args.type,
        args.date,
        days,
        tx_amount,
        principal,
        interest,
        pik_interest_due,
        all_in_rate,
        total_interest_due,
        beginning_principal,
        ending_principle,
        unpaid_accrued_interest,
        args.sofr,
        cash_rate,
        floor,
        pik_rate,
        spread,
        cash_spread,
        unused_fee_rate,
        reserve,
        escrow,
        reserve_rate
    ]

    header_formats = {
        "Transaction Type" : "0",
        "Transaction Date" : "mm/dd/yyyy",
        "Days" : "0",
        "Transaction Amount" : '"$"#,##0.00',
        "Principal" : '"$"#,##0.00',
        "Interest" : '"$"#,##0.00',
        "PIK": '"$"#,##0.00', 
        "All in Interest Rate": "0.00000%",
        "Beginning Principal" : '"$"#,##0.00',
        "Ending Principal" : '"$"#,##0.00',
        "Unpaid Accrued Interest" : '"$"#,##0.00',            
        "SOFR Date" : "mm/dd/yyyy",
        "Cash Rate" : "0.00%",
            "Floor" : "0.00%",
        "PIK rate" : "0.00000%",
        "Spread" : "0.00%",


    }

    # append under your headers
    append_transaction(
        file_path,
        args.sheet,
        new_row,
        formats=header_formats
    )

    print(f"Appended row for {args.type} on {args.date} to {file_path}")

if __name__ == "__main__":
    main()