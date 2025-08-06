import os
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkcalendar import DateEntry
from openpyxl import Workbook, load_workbook

import generate_transactions  # your existing script

class TransactionApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("🏦 Transaction Generator")
        self.geometry("700x550")
        self.configure(bg='#E7E7E7')

        self.style = ttk.Style(self)
        self.style.theme_use('clam')
        self._configure_styles()

        self._build_ui()

    def _configure_styles(self):
        self.style.configure('TFrame', background='#E7E7E7')
        self.style.configure('TLabelframe', background='#C5E3EC', bordercolor='#AADDEC')
        self.style.configure('TLabelframe.Label', background='#C5E3EC')
        self.style.configure('TLabel', background='#E7E7E7', foreground='#333333')
        self.style.configure('TButton', background='#4B97C9', foreground='#333333')
        self.style.map('TButton', background=[('active', '#4B97C9')])
        self.style.configure('Accent.TButton', background='#4B97C9', foreground='#333333')
        self.style.map('Accent.TButton', background=[('active', '#4B97C9')])
        self.style.configure('TEntry', fieldbackground='#FFFFFF', background='#FFFFFF')
        self.style.configure('TCombobox', fieldbackground='#FFFFFF', background='#FFFFFF')

    def _build_ui(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)

        # Transaction tab
        self.tab_tx = ttk.Frame(notebook)
        notebook.add(self.tab_tx, text='Transaction Module')
        self._build_transaction_tab(self.tab_tx)

        # Log tab
        self.tab_log = ttk.Frame(notebook)
        notebook.add(self.tab_log, text='Log')
        self._build_log_tab(self.tab_log)

    def _build_transaction_tab(self, parent):
        container = ttk.Frame(parent, padding=10)
        container.pack(fill='both', expand=True)

        # --- File selection ---
        file_frame = ttk.Labelframe(container, text="Excel File", padding=10)
        file_frame.pack(fill='x', pady=5)
        frame_bg = '#C5E3EC'

        # File Path label
        tk.Label(file_frame, text="File Path:", bg=frame_bg).pack(
            anchor='w', padx=5, pady=(0,2)
        )

        # Path + buttons row
        path_row = tk.Frame(file_frame, bg=frame_bg)
        path_row.pack(fill='x')

        self.file_path_var = tk.StringVar()
        ttk.Entry(
            path_row,
            textvariable=self.file_path_var,
            state='readonly'
        ).pack(side='left', fill='x', expand=True)

        btn_col = tk.Frame(path_row, bg=frame_bg)
        btn_col.pack(side='right', padx=5)
        ttk.Button(btn_col, text="Browse", command=self.browse_file) \
            .pack(fill='x', pady=(0,2))
        ttk.Button(btn_col, text="New File", command=self.create_new_file) \
            .pack(fill='x')

        # Sheet Selection label
        tk.Label(file_frame, text="Sheet Selection:", bg=frame_bg).pack(
            anchor='w', padx=5, pady=(10,2)
        )

        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(
            file_frame,
            textvariable=self.sheet_var,
            values=[],
            state='disabled',
            width=30
        )
        self.sheet_combo.pack(anchor='w', padx=5)

        # --- Date & Type ---
        dt_frame = ttk.Frame(container)
        dt_frame.pack(fill='x', pady=5)
        ttk.Label(dt_frame, text="Date:").grid(row=0, column=0, padx=5, sticky='w')
        self.date_entry = DateEntry(
            dt_frame, width=15, background='#AADDEC',
            foreground='#333333', borderwidth=2
        )
        self.date_entry.grid(row=0, column=1, padx=5)

        ttk.Label(dt_frame, text="Type:").grid(row=0, column=2, padx=5, sticky='w')
        self.type_var = tk.StringVar()
        type_combo = ttk.Combobox(
            dt_frame, textvariable=self.type_var,
            state='readonly', width=18
        )
        type_combo['values'] = ("Interest accural", "Draw", "Initial Funding")
        type_combo.grid(row=0, column=3, padx=5)
        self.type_var.set("Interest accural")
        self.type_var.trace('w', self.toggle_fields)

        # --- Amount ---
        amt_frame = ttk.Frame(container)
        amt_frame.pack(fill='x', pady=5)
        self.amt_label = ttk.Label(amt_frame, text="Amount:")
        self.amt_label.pack(side='left', padx=5)
        self.amt_var = tk.StringVar(value="$0.00")
        self.amt_var.trace_add('write', self._on_amt_change)
        self.amt_entry = ttk.Entry(amt_frame, textvariable=self.amt_var, width=15)
        self.amt_entry.pack(side='left', padx=5)

        # --- Rates (%) ---
        rates_frame = ttk.Labelframe(container, text="Rates (%)", padding=10)
        rates_frame.pack(fill='x', pady=5)
        ttk.Label(rates_frame, text="SOFR:").grid(row=0, column=0, padx=5)
        self.sofr_var = tk.StringVar(value="4.32887%")
        self.sofr_var.trace_add('write', self._on_sofr_change)
        ttk.Entry(rates_frame, textvariable=self.sofr_var, width=10)\
            .grid(row=0, column=1, padx=5)

        ttk.Label(rates_frame, text="PIK:").grid(row=0, column=2, padx=5)
        self.pik_var = tk.StringVar(value="0.0000%")
        self.pik_var.trace_add('write', self._on_pik_change)
        ttk.Entry(rates_frame, textvariable=self.pik_var, width=10)\
            .grid(row=0, column=3, padx=5)

        # --- Funding Details (hidden by default) ---
        self.funding_frame = ttk.Labelframe(container, text="Funding Details", padding=10)

        ttk.Label(self.funding_frame, text="Cash Rate:")\
            .grid(row=0, column=0, padx=5, sticky='w')
        self.cash_var = tk.StringVar(value="0.00%")
        self.cash_var.trace_add('write', self._on_cash_change)
        ttk.Entry(self.funding_frame, textvariable=self.cash_var, width=10)\
            .grid(row=0, column=1, padx=5)

        ttk.Label(self.funding_frame, text="Floor:")\
            .grid(row=0, column=2, padx=5, sticky='w')
        self.floor_var = tk.StringVar(value="0.00%")
        self.floor_var.trace_add('write', self._on_floor_change)
        ttk.Entry(self.funding_frame, textvariable=self.floor_var, width=10)\
            .grid(row=0, column=3, padx=5)

        ttk.Label(self.funding_frame, text="Spread:")\
            .grid(row=0, column=4, padx=5, sticky='w')
        self.spread_var = tk.StringVar(value="0.00%")
        self.spread_var.trace_add('write', self._on_spread_change)
        ttk.Entry(self.funding_frame, textvariable=self.spread_var, width=10)\
            .grid(row=0, column=5, padx=5)

        # --- Generate button ---
        self.generate_btn = ttk.Button(
            container,
            text="Generate Transactions",
            style="Accent.TButton",
            command=self.generate
        )
        self.generate_btn.pack(pady=15)

        # initial toggle to set correct visibility
        self.toggle_fields()

    def _build_log_tab(self, parent):
        log_frame = ttk.Frame(parent, padding=10)
        log_frame.pack(fill='both', expand=True)
        self.log_text = tk.Text(log_frame, wrap='word',
                                 state='disabled', bg='#F5F5F5')
        self.log_text.pack(fill='both', expand=True)

    def _log(self, message: str):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', message + '\n')
        self.log_text.configure(state='disabled')
        self.log_text.see('end')

    # --- formatting callbacks ---
    def _on_amt_change(self, *args):
        val = self.amt_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.amt_var.set(f"${num}")

    def _on_sofr_change(self, *args):
        val = self.sofr_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.sofr_var.set(f"{num}%")

    def _on_pik_change(self, *args):
        val = self.pik_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.pik_var.set(f"{num}%")

    def _on_cash_change(self, *args):
        val = self.cash_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.cash_var.set(f"{num}%")

    def _on_floor_change(self, *args):
        val = self.floor_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.floor_var.set(f"{num}%")

    def _on_spread_change(self, *args):
        val = self.spread_var.get()
        num = ''.join(ch for ch in val if ch.isdigit() or ch == '.')
        self.spread_var.set(f"{num}%")

    # --- show/hide fields based on transaction type ---
    def toggle_fields(self, *args):
        tx_type = self.type_var.get()

        # Amount field for Funding/Draw
        if tx_type in ("Initial Funding", "Draw"):
            self.amt_label.pack(side='left', padx=5)
            self.amt_entry.pack(side='left', padx=5)
        else:
            self.amt_label.pack_forget()
            self.amt_entry.pack_forget()

        # Funding Details only for Initial Funding
        if tx_type == "Initial Funding":
        # insert right above the Generate button:
            self.funding_frame.pack(
                fill='x',
                pady=5,
                before=self.generate_btn
            )
        else:
            self.funding_frame.pack_forget()

    # --- file / sheet logic ---
    def browse_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx;*.xlsm")],
            title="Select an Excel file"
        )
        if not path:
            return

        self.file_path_var.set(path)
        self._log(f"Selected file: {path}")

        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            sheets = wb.sheetnames
            self.sheet_combo.config(values=sheets, state='readonly')
            self.sheet_var.set(sheets[0])
            self._log(f"Available sheets: {sheets}")
        except Exception as e:
            self._log(f"Error reading sheets: {e}")
            messagebox.showerror("Error", f"Could not read sheets:\n{e}")

    def create_new_file(self):
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Create new Excel file..."
        )
        if not save_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            # initialize headers
            ws.append([
                "Transaction Type", "Transaction Date", "Days",
                "Transaction Amount", "Principal", "Interest", "PIK",
                "All in Interest Rate", "Accrued Interest",
                "Beginning Principal", "Ending Principal",
                "Unpaid Accrued Interest", "SOFR", "Cash Rate",
                "Floor", "PIK rate", "Spread", "Cash Spread",
                "Unused Fee Rate", "Reserve", "Escrow", "Reserve Rate"
            ])
            wb.save(save_path)

            self.file_path_var.set(save_path)
            self._log(f"Created new file: {save_path}")
            messagebox.showinfo("Success", f"New Excel file created:\n{save_path}")
        except Exception as e:
            self._log(f"Error creating file: {e}")
            messagebox.showerror("Error", f"Failed to create file:\n{e}")

    # --- generate call ---
    def generate(self):
        path = self.file_path_var.get()
        if not path:
            self._log("Error: No file selected.")
            messagebox.showerror("Error", "Please select an Excel file before generating.")
            return
        if not os.path.exists(path):
            self._log(f"Error: File not found at {path}")
            messagebox.showerror("Error", f"File not found: {path}")
            return

        try:
            date_str = self.date_entry.get_date().strftime("%m/%d/%Y")
            tx_type  = self.type_var.get()

            raw_amt = self.amt_var.get().lstrip('$') if tx_type in ("Initial Funding","Draw") else "0"
            amt_val = float(raw_amt) if raw_amt else 0.0
            tx_amt  = "" if amt_val == 0.0 else raw_amt

            sofr_num = self.sofr_var.get().rstrip('%')
            sof_val  = float(sofr_num) if sofr_num else 0.0
            sofr_arg = "" if sof_val == 0.0 else f"{sofr_num}%"

            pik_num = self.pik_var.get().rstrip('%')
            pik_val = float(pik_num) if pik_num else 0.0
            pik_arg = "" if pik_val == 0.0 else f"{pik_num}%"

            sheet_name = self.sheet_var.get()

            cmd = [
                sys.executable, "generate_transactions.py",
                "--file", path,
                "--date", date_str,
                "--type", tx_type
            ]
            if tx_amt:
                cmd += ["--amount", tx_amt]
            if sofr_arg:
                cmd += ["--sofr", sofr_arg]
            if pik_arg:
                cmd += ["--pik", pik_arg]
            if sheet_name:
                cmd += ["--sheet", sheet_name]

            if tx_type == "Initial Funding":
                cash_num   = self.cash_var.get().rstrip('%')
                floor_num  = self.floor_var.get().rstrip('%')
                spread_num = self.spread_var.get().rstrip('%')

                if cash_num:
                    cmd += ["--cashrate", f"{cash_num}%"]
                if floor_num:
                    cmd += ["--floor", f"{floor_num}%"]
                if spread_num:
                    cmd += ["--spread", f"{spread_num}%"]

            self._log(f"Running: {' '.join(cmd)}")
            subprocess.run(cmd, check=True)
            self._log("Transactions generated successfully.")
            messagebox.showinfo("Success", "Transactions generated successfully.")
        except Exception as e:
            self._log(f"Error: {e}")
            messagebox.showerror("Error", f"{e}")

if __name__ == "__main__":
    app = TransactionApp()
    app.mainloop()