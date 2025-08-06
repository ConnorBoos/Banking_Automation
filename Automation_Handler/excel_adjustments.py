from openpyxl import Workbook, load_workbook


def add_new_sheet(path: str, sheet_name: str, position: int | None = None) -> None:
    """
    Open the workbook at `path`, add a new sheet named `sheet_name`, 
    optionally at index `position`, and save it back.

    - position: 0 for first, None (default) for last, or any valid sheet index.
    """
    try:
        wb = load_workbook(path)
    except FileNotFoundError:
        # If the file doesn’t exist yet, create a new one
        wb = Workbook()

    # create_sheet: title is required; index is optional (inserts at that position)
    if position is None:
        new_ws = wb.create_sheet(title=sheet_name)
    else:
        new_ws = wb.create_sheet(title=sheet_name, index=position)

    # (Optional) write something to the new sheet
    new_ws["A1"] = f"This is sheet '{sheet_name}'"

    # Save changes
    wb.save(path)

def append_row(path, sheet_name, row_data, formats=None):
    """
    formats: dict mapping zero-based column idx → number_format string
    e.g. {0: "yyyy-mm-dd", 3: "0.00%"}
    """
    wb = load_workbook(path)
    ws = wb[sheet_name]
    ws.append(row_data)
    if formats:
        new_row = ws.max_row
        for col_idx, fmt in formats.items():
            cell = ws.cell(row=new_row, column=col_idx + 1)
            cell.number_format = fmt
    wb.save(path)


def insert_row(path: str, sheet_name: str, row_idx: int, row_data: list):
    """
    Open the workbook at `path`, insert a blank row at index `row_idx`
    (1-based), write `row_data` into that row, and save.
    """
    wb = load_workbook(path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet {sheet_name!r} not found in workbook.")
    ws = wb[sheet_name]

    # Shift existing rows downward starting at row_idx
    ws.insert_rows(row_idx)

    # Populate the newly inserted row
    for col, value in enumerate(row_data, start=1):
        ws.cell(row=row_idx, column=col, value=value)

    wb.save(path)


def create_new_workbook(path: str, sheet_name: str = "Sheet1", data: list[list] | None = None):
    """
    Creates a new Excel file at `path`, with one sheet named `sheet_name`.
    Optionally pre-populates it with `data`, which should be a list of rows.
    """
    # 1) Create a new workbook (automatically contains one sheet)
    wb = Workbook()

    # 2) Grab the default sheet and rename it
    ws = wb.active
    ws.title = sheet_name

    # 3) If provided, write in your data row by row
    if data:
        for row in data:
            ws.append(row)

    # 4) Save to disk
    wb.save(path)


if __name__ == "__main__":
    filepath = "example_workbook.xlsx"
    add_new_sheet(filepath, "MyNewSheet")         # adds at end
    add_new_sheet(filepath, "FirstSheet", 0)      # adds at position 0 (before all others)
