from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from Transaction import Transaction
from datetime import datetime

def find_header_row_and_anchor(ws, anchor_header: str) -> tuple[int,int]:
    """
    Scan every cell for anchor_header; return (header_row, anchor_col).
    """
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if cell.value == anchor_header:
                return cell.row, cell.column
    raise ValueError(f"Header {anchor_header!r} not found")

def build_header_map(ws, header_row: int) -> dict[str,int]:
    """
    On header_row, map each non-blank header text → its column index.
    Blank/spacer columns are skipped automatically.
    """
    header_map: dict[str,int] = {}
    for cell in ws[header_row]:
        text = cell.value
        if text is not None and str(text).strip():
            header_map[str(text).strip()] = cell.column
    return header_map

def load_transactions_from_excel(path: str, sheet_name: str) -> list[Transaction]:
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet_name]

    # 1) Locate your anchor header
    header_row, _ = find_header_row_and_anchor(ws, "Transaction Type")
    # 2) Build the full header→col map
    hm = build_header_map(ws, header_row)

    txs: list[Transaction] = []
    # 3) For each data row below the header...
    for r in range(header_row + 1, ws.max_row + 1):
        # stop/skips rows where anchor column is blank
        if ws.cell(row=r, column=hm["Transaction Type"]).value is None:
            continue

        # 4) Pull out exactly the columns in the order your ctor needs
        raw_vals = []
        # Note: match this list to your Transaction.__init__ signature
        cols_in_order = [
            "Transaction Type", "Transaction Date", "Days",
            "Transaction Amount", "Principal", "Interest", "PIK",
            "All in Interest Rate", "Accrued Interest",
            "Beginning Principal", "Ending Principal",
            "Unpaid Accrued Interest", "SOFR", "Cash Rate",
            "Floor", "PIK rate", "Spread", "Cash Spread",
            "Unused Fee Rate", "Reserve", "Escrow", "Reserve Rate"
        ]

        for hdr in cols_in_order:
            val = ws.cell(row=r, column=hm[hdr]).value
            # If it’s a datetime, stringify it back for your ctor
            if hdr == "Transaction Date" and isinstance(val, datetime):
                raw_vals.append(val.strftime("%m/%d/%Y"))
            else:
                raw_vals.append(val)

        txs.append(Transaction(*raw_vals))

    return txs

def append_transaction(
    path: str,
    sheet_name: str,
    new_values: list,
    formats: dict[int,str] = None
):
    wb = load_workbook(path)
    ws = wb[sheet_name]

    # Rebuild header map so we know where each column really is
    header_row, _ = find_header_row_and_anchor(ws, "Transaction Type")
    hm = build_header_map(ws, header_row)

    # Find the next empty row under the table
    first_col = hm["Transaction Type"]
    new_r = header_row + 1
    while ws.cell(row=new_r, column=first_col).value is not None:
        new_r += 1

    # Write each new value under its header column
    cols_in_order = [
        "Transaction Type", "Transaction Date", "Days",
        "Transaction Amount", "Principal", "Interest", "PIK",
        "All in Interest Rate", "Accrued Interest",
        "Beginning Principal", "Ending Principal",
        "Unpaid Accrued Interest", "SOFR", "Cash Rate",
        "Floor", "PIK rate", "Spread", "Cash Spread",
        "Unused Fee Rate", "Reserve", "Escrow", "Reserve Rate"
    ]

    for idx, hdr in enumerate(cols_in_order):
        col = hm[hdr]
        cell = ws.cell(row=new_r, column=col, value=new_values[idx])
        if formats and idx in formats:
            cell.number_format = formats[idx]

    wb.save(path)