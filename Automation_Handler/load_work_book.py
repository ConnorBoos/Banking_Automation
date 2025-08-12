from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from Transaction import Transaction
from datetime import datetime
import os
from datetime import datetime, date
from openpyxl.utils.datetime import from_excel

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

def _normalize_excel_date(value, wb) -> str:
    """Return MM/DD/YYYY string from a variety of Excel/Tk/py types."""
    if isinstance(value, datetime):
        return value.strftime("%m/%d/%Y")
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day).strftime("%m/%d/%Y")
    if isinstance(value, (int, float)):  # Excel serial number
        dt = from_excel(value, wb.epoch)  # respect workbook epoch (1900/1904)
        return dt.strftime("%m/%d/%Y")
    if isinstance(value, str):
        return value  # assume already formatted
    raise TypeError(f"Unexpected date type: {type(value)}")

def load_transactions_from_excel(path: str, sheet_name: str) -> list[Transaction]:

    wb = load_workbook(path, data_only=True)
    ws = wb[sheet_name]

    # 1) Locate your anchor header
    header_row, _ = find_header_row_and_anchor(ws, "Transaction Type")
    # 2) Build the full header→col map
    hm = build_header_map(ws, header_row)

    txs: list[Transaction] = []

    cols_in_order = [
        "Transaction Type", "Transaction Date", "Days",
        "Transaction Amount", "Principal", "Interest", "PIK",
        "All in Interest Rate", "Accrued Interest",
        "Beginning Principal", "Ending Principal",
        "Unpaid Accrued Interest", "SOFR", "Cash Rate",
        "Floor", "PIK rate", "Spread", "Cash Spread",
        "Unused Fee Rate", "Reserve", "Escrow", "Reserve Rate"
    ]

    # 3) For each data row below the header...
    anchor_col = hm.get("Transaction Type")
    if anchor_col is None:
        raise ValueError("Could not find 'Transaction Type' in header map.")

    for r in range(header_row + 1, ws.max_row + 1):
        # skip rows where anchor column is blank
        if ws.cell(row=r, column=anchor_col).value is None:
            continue

        raw_vals = []
        for hdr in cols_in_order:
            col_idx = hm.get(hdr)
            val = ws.cell(row=r, column=col_idx).value if col_idx is not None else None
            if hdr == "Transaction Date":
                val = _normalize_excel_date(val, wb)
            raw_vals.append(val)

        try:
            txs.append(Transaction(*raw_vals))
        except Exception as e:
            raise RuntimeError(f"Failed to parse row {r}: {e}") from e

    return txs

def append_transaction(
    path: str,
    sheet_name: str,
    new_values: list,
    formats: dict[str, str] = None
):
    """
    Append a row under the table in `sheet_name`, then apply number formats.

    :param path:        Path to the .xlsx/.xlsm file
    :param sheet_name:  Worksheet name
    :param new_values:  List of values in the SAME order as the headers appear in the sheet
    :param formats:     Dict mapping header name -> Excel number_format string
    """
    # Keep VBA if needed; do NOT use read_only or data_only for writing
    ext = os.path.splitext(path)[1].lower()
    keep_vba = (ext == ".xlsm")

    wb = load_workbook(filename=path, keep_vba=keep_vba, data_only=False)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in {path!r}")
    ws = wb[sheet_name]

    # --- 1) Find header row and anchor ---
    header_row, _ = find_header_row_and_anchor(ws, "Transaction Type")

    # Build a map of header text -> column index, using the ACTUAL sheet order.
    header_names_in_sheet_order = []
    header_map = {}
    for col in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=col).value
        if v is None:
            continue
        name = str(v).strip()
        if not name:
            continue
        header_names_in_sheet_order.append(name)
        header_map[name] = col

    if not header_names_in_sheet_order:
        raise ValueError("Could not determine headers on the header row")

    # --- 2) Find the next empty data row under the anchor column ---
    anchor_col = header_map["Transaction Type"]
    new_r = header_row + 1
    while ws.cell(row=new_r, column=anchor_col).value not in (None, ""):
        new_r += 1

    # --- 3) Write values in the sheet's header order ---
    # If new_values is longer/shorter than headers, zip will safely bound it.
    for hdr, val in zip(header_names_in_sheet_order, new_values):
        col = header_map[hdr]
        c = ws.cell(row=new_r, column=col, value=val)
        if formats and hdr in formats:
            c.number_format = formats[hdr]

    # --- 4) Force Excel to recalc on open (so formulas show values) ---
    try:
        wb.calculation_properties.fullCalcOnLoad = True
    except Exception:
        try:
            wb.calcProperties.fullCalcOnLoad = True  # older openpyxl
        except Exception:
            pass

    print(f"Appending at row {new_r} on sheet {ws.title}")
    wb.save(path)
    wb.close()