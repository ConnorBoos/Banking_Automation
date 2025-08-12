import os
import re
import sys
import argparse
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from Rate_Calculation import (
    calc_all_in_rate,
    calc_tid,
    calc_pik_interest,
    calc_cash_interest,
)
from load_work_book import (
    append_transaction,
    load_transactions_from_excel,
    find_header_row_and_anchor,
    build_header_map,
)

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
    p.add_argument("--file",   "-f", required=True, help="Path to your Excel workbook")
    p.add_argument("--date",   "-d", required=True, help="Transaction date in MM/DD/YYYY")
    p.add_argument("--type",   "-t", required=True,
                   choices=["Initial Funding", "Draw", "Interest accural"],
                   help="Transaction Type")
    p.add_argument("--amount", "-a", default="0", help="Transaction amount (for Draw or Initial Funding)")
    p.add_argument("--sofr",   "-s", default="0%", help="SOFR Rate as percent (e.g. 4.32887%%)")
    p.add_argument("--pik",    "-p", default="0%", help="PIK Rate as percent (e.g. 0.0000%%)")
    p.add_argument("--sheet",  "-sh", default="Spreadsheet", help="Sheet name for transaction details")
    p.add_argument("--cashrate", "--cr", help="Cash rate for Initial Funding")
    p.add_argument("--floor",    "-fl", help="Floor rate for Initial Funding")
    p.add_argument("--spread",   "-sp", help="Spread rate for Initial Funding")
    p.add_argument("--formulas", action="store_true",
                   help="Write Excel formulas instead of computed values")
    return p.parse_args(argv)

def cell(header_map: dict, header: str, row: int) -> str:
    """Return Excel A1 ref for a header at given row."""
    col_idx = header_map[header]  # 1-based col index
    return f"{get_column_letter(col_idx)}{row}"

def main(argv=None):
    args = parse_args(argv)

    file_path = args.file
    if not os.path.exists(file_path):
        print(f"ERROR: Workbook not found at {file_path}", file=sys.stderr)
        sys.exit(1)

    # Parse date argument
    try:
        tx_date = datetime.strptime(args.date, "%m/%d/%Y").date()
    except ValueError:
        print("ERROR: --date must be in MM/DD/YYYY format", file=sys.stderr)
        sys.exit(1)

    # Load existing transactions (normalized to your Transaction objects)
    existing_txs = load_transactions_from_excel(file_path, args.sheet)

    # Open workbook to compute header map and the target row for formulas
    wb = load_workbook(file_path, data_only=False)
    ws = wb[args.sheet]
    header_row, _ = find_header_row_and_anchor(ws, "Transaction Type")
    header_map = build_header_map(ws, header_row)

    # Find the next empty row in the table (by anchor column)
    anchor_col = header_map["Transaction Type"]
    new_row_idx = header_row + 1
    while ws.cell(row=new_row_idx, column=anchor_col).value not in (None, ""):
        new_row_idx += 1
    prev_row_idx = new_row_idx - 1

    # Compute days and numeric values (value-mode defaults)
    if args.type == "Initial Funding":
        days = ""
        beginning_principal = 0.0
        tx_amount_val = clean_money_regex(args.amount)
        principal = tx_amount_val  # principal column for initial funding
        ending_principal_val = tx_amount_val
        unpaid_accrued_interest = ""
        cash_spread = ""
        unused_fee_rate = ""
        reserve = ""
        escrow = ""
        reserve_rate = ""
        last_tx = existing_txs[-1] if existing_txs else None
    else:
        last_tx = existing_txs[-1]
        days = (tx_date - getattr(last_tx.transaction_date, "date", lambda: last_tx.transaction_date)()).days
        beginning_principal = clean_money_regex(last_tx.ending_principal)
        tx_amount_val = clean_money_regex(args.amount) if args.type == "Draw" else 0.0
        principal = beginning_principal  # keep current value-mode behavior
        unpaid_accrued_interest = last_tx.unpaid_accrued_interest
        cash_spread = last_tx.cash_spread
        unused_fee_rate = last_tx.unused_fee_rate
        reserve = last_tx.reserve
        escrow = last_tx.escrow
        reserve_rate = last_tx.reserve_rate

    # Rates coming from args (strings with '%')
    cash_rate_str = args.cashrate if args.cashrate else (getattr(last_tx, "cash_rate", "0%") if last_tx else "0%")
    floor_str     = args.floor    if args.floor    else (getattr(last_tx, "floor", "0%")     if last_tx else "0%")
    pik_rate_str  = args.pik      if args.pik      else (getattr(last_tx, "pik_rate", "0%")  if last_tx else "0%")
    spread_str    = args.spread   if args.spread   else (f"{getattr(last_tx, 'spread', 0)*100:.5f}%" if last_tx else "0%")

    # ----- VALUE MODE (default) -----
    if not args.formulas:
        if args.type == "Initial Funding":
            # All-in, interest, etc. are trivial/zero at funding per your prior flow
            air = calc_all_in_rate(spread_str, args.sofr)
            tid = calc_tid(air if air is not None else 0.0, 0, 0.0)
            # pik/cash based on zero interest → 0
            pik_due = ""
            cash_due = ""
            interest = ""
            accrued_interest = tid
            ending_principal = ending_principal_val
        else:
            air = calc_all_in_rate(f"{last_tx.spread * 100:.5f}%", args.sofr)
            tid = calc_tid(air if air is not None else 0.0, days, beginning_principal)
            pik_due = calc_pik_interest(tid, last_tx.pik_rate)
            cash_due = calc_cash_interest(tid, last_tx.cash_rate)
            interest = tid + clean_money_regex(last_tx.accrued_interest)
            accrued_interest = tid
            ending_principal = beginning_principal + tx_amount_val + tid + clean_money_regex(last_tx.accrued_interest)

        # Make the zero-to-empty adjustments you wanted
        tx_amount_cell = "" if tx_amount_val == 0 else tx_amount_val
        pik_due_cell = "" if (pik_due == 0 or pik_due == "") else pik_due

        new_row = [
            args.type,
            args.date,
            days,
            tx_amount_cell,
            principal,
            cash_due if cash_due != 0 else "",        # "Interest" column used for cash interest due per your spec
            pik_due_cell,                              # "PIK" column
            air,
            accrued_interest,
            beginning_principal,
            ending_principal,
            unpaid_accrued_interest,
            args.sofr,
            "",                 # Rounded SOFR  (or provide a rounded value)
            "",                 # SOFR Date     (or provide a date)
            cash_rate_str,
            floor_str,
            pik_rate_str,
            spread_str,
            cash_spread,
            unused_fee_rate,
            reserve,
            escrow,
            reserve_rate,
        ]

    # ----- FORMULA MODE -----
    else:
        print('Formulas are enabled')
        # Build A1 refs for THIS row
        this_spread   = cell(header_map, "Spread", new_row_idx)
        this_sofr     = cell(header_map, "SOFR", new_row_idx)
        this_days     = cell(header_map, "Days", new_row_idx)
        this_begin_pr = cell(header_map, "Beginning Principal", new_row_idx)
        this_air      = cell(header_map, "All in Interest Rate", new_row_idx)
        this_pik_rate = cell(header_map, "PIK rate", new_row_idx)
        this_cash_rate= cell(header_map, "Cash Rate", new_row_idx)
        this_tx_amt   = cell(header_map, "Transaction Amount", new_row_idx)
        this_pik_cell = cell(header_map, "PIK", new_row_idx)
        this_interest = cell(header_map, "Interest", new_row_idx)
        this_end_pr   = cell(header_map, "Ending Principal", new_row_idx)

        # Beginning Principal for non-initial rows = prior Ending Principal
        if args.type == "Initial Funding" or prev_row_idx <= header_row:
            beginning_principal_cell = 0
        else:
            beginning_principal_cell = f"={cell(header_map, 'Ending Principal', prev_row_idx)}"

        # All in Rate = Spread + SOFR
        air_formula = calc_all_in_rate(None, None, as_formula=True,
                                       cell_spread=this_spread, cell_sofr=this_sofr)
        

        # Accrued Interest (period interest) = (AIR/360) * Days * Beginning Principal
        tid_formula = calc_tid(None, None, None, as_formula=True,
                               cell_air=this_air, cell_days=this_days, cell_principal=this_begin_pr)

        # Cash Interest Due = Cash Rate * Beginning Principal * Days / 360
        cash_formula = calc_cash_interest(None, None, as_formula=True,
                                          cell_cash_rate=this_cash_rate,
                                          cell_prev_principal=this_begin_pr,
                                          cell_days=this_days)

        # PIK Interest Due = PIK Rate * Beginning Principal * Days / 360
        pik_formula = calc_pik_interest(None, None, as_formula=True,
                                        cell_pik=this_pik_rate,
                                        cell_principal=this_begin_pr,
                                        cell_days=this_days)

        # Ending Principal = Beginning Principal + PIK Interest Due (+ optional Tx Amount)
        # If you want EXACTLY "Prev Principal + PIK", use the first line only.
        end_pr_formula = f"={this_begin_pr}+{this_pik_cell}+IFERROR({this_tx_amt},0)"

        # For Initial Funding row, Days empty string, Beginning Principal = 0, other formula cells still OK.
        days_cell = "" if args.type == "Initial Funding" else days

        # Transaction amount cell content (empty string if zero)
        tx_amount_cell = "" if (args.type != "Initial Funding" and args.type != "Draw") else ("" if clean_money_regex(args.amount) == 0 else clean_money_regex(args.amount))

        new_row = [
            args.type,           # Transaction Type
            args.date,           # Transaction Date
            days_cell,           # Days
            tx_amount_cell,      # Transaction Amount
            principal if args.type == "Initial Funding" else "",  # Principal column (you’ve used for IF funding)
            cash_formula,        # Interest (your spec: total cash due)
            pik_formula,         # PIK
            air_formula,         # All in Interest Rate
            tid_formula,         # Accrued Interest (period interest)
            beginning_principal_cell,  # Beginning Principal (0 or =prev Ending Principal)
            end_pr_formula,      # Ending Principal
            unpaid_accrued_interest,
            args.sofr,
            "",                 # Rounded SOFR  (or provide a rounded value)
            "",                 # SOFR Date     (or provide a date)
            cash_rate_str,
            floor_str,
            pik_rate_str,
            spread_str,
            cash_spread,
            unused_fee_rate,
            reserve,
            escrow,
            reserve_rate,
        ]
        print(new_row)

    # Number formats by header (applied by append_transaction’s header map)
    header_formats = {
        "Transaction Date": "mm/dd/yyyy",
        "Days": "0",
        "Transaction Amount": '"$"#,##0.00',
        "Principal": '"$"#,##0.00',
        "Interest": '"$"#,##0.00',
        "PIK": '"$"#,##0.00',
        "All in Interest Rate": "0.00000%",
        "Accrued Interest": '"$"#,##0.00',
        "Beginning Principal": '"$"#,##0.00',
        "Ending Principal": '"$"#,##0.00',
        "Unpaid Accrued Interest": '"$"#,##0.00',
        "SOFR": "0.00000%",
        "Rounded SOFR": "0.00000%",
        "SOFR Date": "mm/dd/yyyy",
        "Cash Rate": "0.00%",
        "Floor": "0.00%",
        "PIK rate": "0.00000%",
        "Spread": "0.00%",
    }

    # Write the row
    append_transaction(
        file_path,
        args.sheet,
        new_row,
        formats=header_formats
    )

    wb2 = load_workbook(file_path, data_only=False)
    ws2 = wb2[args.sheet]
    print("Last 3 rows:")
    for r in range(max(1, ws2.max_row-2), ws2.max_row+1):
        print([ws2.cell(row=r, column=c).value for c in range(1, ws2.max_column+1)])

    print(f"Appended row for {args.type} on {args.date} to {file_path}")

if __name__ == "__main__":
    main()