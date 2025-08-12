import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import tkinter.font as tkfont
from tkcalendar import DateEntry
import configparser
from openpyxl import Workbook, load_workbook
import json, csv

from ScrollableFrame import ScrollableFrame  # your scrollable helper

CONFIG_FILE = 'settings.ini'

class TransactionApp(tk.Tk):
    def __init__(self):
        super().__init__()
        # font
        default_font = tkfont.nametofont("TkDefaultFont")
        default_font.configure(family="Segoe UI", size=10)

        self.title("🏦 Transaction Generator")
        self.geometry("700x550")
        self.configure(bg='#E7E7E7')

        # Load or create settings
        self.cfg = configparser.ConfigParser()
        if os.path.exists(CONFIG_FILE):
            self.cfg.read(CONFIG_FILE)
            # make sure FEATURES exists with correct keys
            if 'FEATURES' not in self.cfg:
                self.cfg['FEATURES'] = {}
            if 'EnableFormulas' not in self.cfg['FEATURES']:
                self.cfg['FEATURES']['EnableFormulas'] = 'False'
            if 'EnableSOFRDatabase' not in self.cfg['FEATURES']:
                self.cfg['FEATURES']['EnableSOFRDatabase'] = 'False'
            # ensure HEADERS/DATABASE sections exist too
            if 'HEADERS' not in self.cfg:
                self.cfg['HEADERS'] = {}
            if 'DATABASE' not in self.cfg:
                self.cfg['DATABASE'] = {'ConnectionString': '', 'Username': '', 'Password': ''}
            # persist any backfills
            with open(CONFIG_FILE, 'w') as f:
                self.cfg.write(f)
        else:
            self.cfg['HEADERS'] = {
                'Transaction Type': 'Transaction Type',
                'Transaction Date': 'Transaction Date',
                'Days': 'Days',
                'Transaction Amount': 'Transaction Amount',
                'Principal': 'Principal',
                'Interest': 'Interest',
                'PIK': 'PIK',
                'All in Interest Rate': 'All in Interest Rate',
                'Accrued Interest': 'Accrued Interest',
                'Beginning Principal': 'Beginning Principal',
                'Ending Principal' : 'Ending Principal',
                'Unpaid Accrued Interest': 'Unpaid Accrued Interest',
                'SOFR' : 'SOFR',
                'Rounded SOFR' : 'Rounded SOFR',
                'SOFR Date' : 'SOFR Date',
                'Cash Rate': 'Cash Rate',
                'Floor' : 'Floor',
                'PIK rate': 'PIK rate',
                'Spread' : 'Spread',
                'Cash Spread' : 'Cash Spread',
                'Unused Fee Rate': 'Unused Fee Rate',
                'Reserve': 'Reserve',
                'Escrow' : 'Escrow',
                'Reserve Rate' : 'Reserve Rate'
            }
            self.cfg['DATABASE'] = {'ConnectionString': '', 'Username': '', 'Password': ''}
            self.cfg['FEATURES'] = {'EnableFormulas': 'False', 'EnableSOFRDatabase': 'False'}
            with open(CONFIG_FILE, 'w') as f:
                self.cfg.write(f)

        # Styles
        self.style = ttk.Style(self)
        self.style.theme_use('clam')
        self._configure_styles()

        # Menu
        self._build_menu()

        # Main UI
        self._build_ui()

    def _build_menu(self):
        menubar = tk.Menu(self)
        options = tk.Menu(menubar, tearoff=0)
        options.add_command(label='Settings', command=self.open_settings_window)
        menubar.add_cascade(label='Options', menu=options)
        self.config(menu=menubar)

    def _configure_styles(self):
        self.style.configure('TFrame', background='#C5E3EC')
        self.style.configure('TLabelframe', background='#C5E3EC', borderwidth=0, relief='flat')
        self.style.configure('TLabelframe.Label', background='#C5E3EC')
        self.style.configure('TLabel', background='#C5E3EC', foreground='#333333')
        self.style.configure('TButton', background='#0DBFF5', foreground='#333333')
        self.style.map('TButton', background=[('active', "#0DBFF5")])
        self.style.configure('Accent.TButton', background='#0DBFF5', foreground='#333333')
        self.style.map('Accent.TButton', background=[('active', '#0DBFF5')])
        self.style.configure('TEntry', fieldbackground='#FFFFFF', background='#FFFFFF')
        self.style.configure('TCombobox', fieldbackground='#FFFFFF', background='#FFFFFF')
        self.style.configure('TCheckbutton', background='#C5E3EC')

    def _build_ui(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)

        # Transaction Module Tab
        tab_tx = ttk.Frame(notebook)
        notebook.add(tab_tx, text='Transaction Module')
        self._build_transaction_tab(tab_tx)

        # Log Tab
        tab_log = ttk.Frame(notebook)
        notebook.add(tab_log, text='Log')
        self._build_log_tab(tab_log)

    def open_settings_window(self):
        win = tk.Toplevel(self)
        win.title('Settings')
        win.geometry('600x480')

        notebook = ttk.Notebook(win)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)

        # Main Settings (feature flags)
        tab_main = ttk.Frame(notebook)
        notebook.add(tab_main, text='Main Settings')
        self._build_main_settings_tab(tab_main, win)

        # Column Headers tab
        tab_hdr = ttk.Frame(notebook)
        notebook.add(tab_hdr, text='Column Headers')
        self._build_column_headers_settings_tab(tab_hdr, win)

        # Database Connection tab
        tab_db = ttk.Frame(notebook)
        notebook.add(tab_db, text='DB Connection')
        self._build_database_connection_settings_tab(tab_db, win)

    def _build_main_settings_tab(self, parent, window):
        frm = ttk.Frame(parent, padding=20)
        frm.pack(fill='both', expand=True)

        self.enable_formulas = tk.BooleanVar(
            value=self.cfg.getboolean('FEATURES', 'EnableFormulas', fallback=False)
        )
        self.enable_sofrdb  = tk.BooleanVar(
            value=self.cfg.getboolean('FEATURES', 'EnableSOFRDatabase', fallback=False)
        )

        ttk.Checkbutton(frm, text="Enable Formulas", variable=self.enable_formulas)\
            .grid(row=0, column=0, sticky='w', pady=5)
        ttk.Checkbutton(frm, text="Enable SOFR Database", variable=self.enable_sofrdb)\
            .grid(row=1, column=0, sticky='w', pady=5)

        ttk.Button(frm, text="Save Settings", command=lambda: self._save_features(window))\
            .grid(row=2, column=0, pady=20, sticky='w')

    def _build_column_headers_settings_tab(self, parent, window):
        sf = ScrollableFrame(parent)
        sf.pack(fill='both', expand=True, padx=10, pady=10)

        hdr_frame = ttk.Labelframe(sf.interior, text='Column Headers', padding=10)
        hdr_frame.pack(fill='x', pady=5)

        keys = list(self.cfg['HEADERS'].keys())
        self.header_vars = {}
        for i, key in enumerate(keys):
            ttk.Label(hdr_frame, text=key + ":").grid(row=i, column=0, sticky='w', padx=5, pady=2)
            var = tk.StringVar(value=self.cfg['HEADERS'][key])
            ttk.Entry(hdr_frame, textvariable=var, width=30).grid(row=i, column=1, padx=5, pady=2)
            self.header_vars[key] = var

        btns = ttk.Frame(sf.interior)
        btns.pack(fill='x', pady=8)

        ttk.Button(btns, text='Import JSON…',
                   command=lambda: self._import_headers_json(keys)).pack(side='left', padx=4)
        ttk.Button(btns, text='Import CSV…',
                   command=lambda: self._import_headers_csv(keys)).pack(side='left', padx=4)

        ttk.Button(btns, text='Save Settings', style='Accent.TButton',
                   command=lambda: self._save_settings(window)).pack(side='right')

    def _import_headers_json(self, expected_keys):
        path = filedialog.askopenfilename(
            title="Select header mapping (JSON)",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                tmp = {}
                for item in data:
                    if isinstance(item, dict):
                        k = item.get("key") or item.get("name") or item.get("header")
                        v = item.get("value")
                        if k is not None and v is not None:
                            tmp[str(k)] = str(v)
                data = tmp
            if not isinstance(data, dict):
                raise ValueError("Invalid JSON format. Expected an object mapping header→value.")
            for k in expected_keys:
                if k in data:
                    self.header_vars[k].set(str(data[k]))
            messagebox.showinfo("Import", "Headers imported from JSON.")
        except Exception as e:
            messagebox.showerror("Import failed", str(e))

    def _import_headers_csv(self, expected_keys):
        path = filedialog.askopenfilename(
            title="Select header mapping (CSV)",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            mapping = {}
            with open(path, "r", encoding="utf-8", newline="") as f:
                reader = csv.reader(f)
                for row in reader:
                    if not row or len(row) < 2:
                        continue
                    k = row[0].strip()
                    v = row[1].strip()
                    if k:
                        mapping[k] = v
            for k in expected_keys:
                if k in mapping:
                    self.header_vars[k].set(mapping[k])
            messagebox.showinfo("Import", "Headers imported from CSV.")
        except Exception as e:
            messagebox.showerror("Import failed", str(e))

    def _build_database_connection_settings_tab(self, parent, window):
        container = ttk.Frame(parent, padding=10)
        container.pack(fill='both', expand=True)
        db_frame = ttk.Labelframe(container, text='Database', padding=10)
        db_frame.pack(fill='x', pady=5)

        ttk.Label(db_frame, text='Connection String:').grid(row=0, column=0, sticky='w', padx=5)
        self.db_var = tk.StringVar(value=self.cfg['DATABASE'].get('ConnectionString', ''))
        ttk.Entry(db_frame, textvariable=self.db_var, width=40).grid(row=0, column=1, padx=5)

        ttk.Label(db_frame, text='Username').grid(row=1, column=0, sticky='w', padx=5)
        self.db_user = tk.StringVar(value=self.cfg['DATABASE'].get('Username', ''))
        ttk.Entry(db_frame, textvariable=self.db_user, width=40).grid(row=1, column=1, padx=5)

        ttk.Label(db_frame, text='Password').grid(row=2, column=0, sticky='w', padx=5)
        self.db_pass = tk.StringVar(value=self.cfg['DATABASE'].get('Password', ''))
        ttk.Entry(db_frame, textvariable=self.db_pass, show='*', width=40).grid(row=2, column=1, padx=5)

        ttk.Button(container, text='Save Settings',
                   command=lambda: self._save_settings(window)).pack(pady=10)

    def _save_settings(self, window=None):
        # save headers
        if hasattr(self, 'header_vars'):
            for key, var in self.header_vars.items():
                self.cfg['HEADERS'][key] = var.get()
        # save db
        if 'DATABASE' not in self.cfg:
            self.cfg['DATABASE'] = {}
        if hasattr(self, 'db_var'):
            self.cfg['DATABASE']['ConnectionString'] = self.db_var.get()
        if hasattr(self, 'db_user'):
            self.cfg['DATABASE']['Username'] = self.db_user.get()
        if hasattr(self, 'db_pass'):
            self.cfg['DATABASE']['Password'] = self.db_pass.get()

        with open(CONFIG_FILE, 'w') as f:
            self.cfg.write(f)
        messagebox.showinfo('Settings', f'Settings saved to {CONFIG_FILE}')
        if window:
            window.destroy()

    def _save_features(self, window):
        if 'FEATURES' not in self.cfg:
            self.cfg['FEATURES'] = {}
        self.cfg['FEATURES']['EnableFormulas']     = str(self.enable_formulas.get())
        self.cfg['FEATURES']['EnableSOFRDatabase'] = str(self.enable_sofrdb.get())
        with open(CONFIG_FILE, 'w') as f:
            self.cfg.write(f)
        messagebox.showinfo("Settings", "Features saved.")
        window.destroy()

    def _build_transaction_tab(self, parent):
        container = ttk.Frame(parent, padding=10)
        container.pack(fill='both', expand=True)

        # File selection
        file_frame = ttk.Labelframe(container, text="Excel File", padding=10)
        file_frame.pack(fill='x', pady=5)
        frame_bg = '#C5E3EC'

        tk.Label(file_frame, text="File Path:", bg=frame_bg).pack(anchor='w', padx=5, pady=(0,2))
        path_row = tk.Frame(file_frame, bg=frame_bg)
        path_row.pack(fill='x')
        self.file_path_var = tk.StringVar()
        ttk.Entry(path_row, textvariable=self.file_path_var, state='readonly').pack(side='left', fill='x', expand=True)
        btn_col = tk.Frame(path_row, bg=frame_bg)
        btn_col.pack(side='right', padx=5)
        ttk.Button(btn_col, text="Browse", command=self.browse_file).pack(fill='x', pady=(0,2))
        ttk.Button(btn_col, text="New File", command=self.create_new_file).pack(fill='x')

        tk.Label(file_frame, text="Sheet Selection:", bg=frame_bg).pack(anchor='w', padx=5, pady=(10,2))
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(file_frame, textvariable=self.sheet_var, values=[], state='disabled', width=30)
        self.sheet_combo.pack(anchor='w', padx=5)

        # Date & Type
        dt_frame = ttk.Frame(container)
        dt_frame.pack(fill='x', pady=5)
        ttk.Label(dt_frame, text="Date:").grid(row=0, column=0, padx=5, sticky='w')
        self.date_entry = DateEntry(dt_frame, width=15, background='#AADDEC', foreground='#333333', borderwidth=2)
        self.date_entry.grid(row=0, column=1, padx=5)
        ttk.Label(dt_frame, text="Type:").grid(row=0, column=2, padx=5, sticky='w')
        self.type_var = tk.StringVar()
        type_combo = ttk.Combobox(dt_frame, textvariable=self.type_var, state='readonly', width=18)
        type_combo['values'] = ("Interest accural", "Draw", "Initial Funding")
        type_combo.grid(row=0, column=3, padx=5)
        self.type_var.set("Interest accural")
        self.type_var.trace('w', self.toggle_fields)

        # Amount
        amt_frame = ttk.Frame(container)
        amt_frame.pack(fill='x', pady=5)
        self.amt_label = ttk.Label(amt_frame, text="Amount:")
        self.amt_label.pack(side='left', padx=5)
        self.amt_var = tk.StringVar(value="$0.00")
        self.amt_var.trace_add('write', self._on_amt_change)
        self.amt_entry = ttk.Entry(amt_frame, textvariable=self.amt_var, width=15)
        self.amt_entry.pack(side='left', padx=5)

        # Rates (%)
        rates_frame = ttk.Labelframe(container, text="Rates (%)", padding=10)
        rates_frame.pack(fill='x', pady=5)
        ttk.Label(rates_frame, text="SOFR:").grid(row=0, column=0, padx=5)
        self.sofr_var = tk.StringVar(value="4.32887%")
        self.sofr_var.trace_add('write', self._on_sofr_change)
        ttk.Entry(rates_frame, textvariable=self.sofr_var, width=10).grid(row=0, column=1, padx=5)
        ttk.Label(rates_frame, text="PIK:").grid(row=0, column=2, padx=5)
        self.pik_var = tk.StringVar(value="0.0000%")
        self.pik_var.trace_add('write', self._on_pik_change)
        ttk.Entry(rates_frame, textvariable=self.pik_var, width=10).grid(row=0, column=3, padx=5)

        # Funding Details placeholder (pack when Initial Funding)
        self.funding_frame = ttk.Labelframe(container, text="Funding Details", padding=10)

        # Generate
        self.generate_btn = ttk.Button(container, text="Generate Transactions", style="Accent.TButton", command=self.generate)
        self.generate_btn.pack(pady=15)
        self.toggle_fields()

    def _build_log_tab(self, parent):
        frame = ttk.Frame(parent, padding=10)
        frame.pack(fill='both', expand=True)
        self.log_text = tk.Text(frame, wrap='word', state='disabled', bg='#F5F5F5')
        self.log_text.pack(fill='both', expand=True)

    # --- callbacks and helpers ---
    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xlsm")])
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
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if not save_path:
            return
        wb = Workbook()
        ws = wb.active
        ws.append(list(self.cfg['HEADERS'].values()))
        wb.save(save_path)
        self.file_path_var.set(save_path)
        self.sheet_combo.config(values=[ws.title], state='readonly')
        self.sheet_var.set(ws.title)
        self._log(f"Created new file: {save_path}")
        messagebox.showinfo("Success", f"New Excel file created:\n{save_path}")

    def toggle_fields(self, *args):
        t = self.type_var.get()
        if t in ("Initial Funding", "Draw"):
            self.amt_label.pack(side='left', padx=5)
            self.amt_entry.pack(side='left', padx=5)
        else:
            self.amt_label.pack_forget()
            self.amt_entry.pack_forget()
        if t == "Initial Funding":
            self.funding_frame.pack(fill='x', pady=5, before=self.generate_btn)
        else:
            self.funding_frame.pack_forget()

    def _on_amt_change(self, *args):
        v = ''.join(ch for ch in self.amt_var.get() if ch.isdigit() or ch == '.')
        self.amt_var.set(f"${v}")

    def _on_sofr_change(self, *args):
        v = ''.join(ch for ch in self.sofr_var.get() if ch.isdigit() or ch == '.')
        self.sofr_var.set(f"{v}%")

    def _on_pik_change(self, *args):
        v = ''.join(ch for ch in self.pik_var.get() if ch.isdigit() or ch == '.')
        self.pik_var.set(f"{v}%")

    def generate(self):
        # quick validation
        if not self.file_path_var.get():
            messagebox.showerror("Error", "Please select an Excel file.")
            return
        if not self.sheet_var.get():
            messagebox.showerror("Error", "Please select a sheet.")
            return

        argv = [
            "--file", self.file_path_var.get(),
            "--date", self.date_entry.get_date().strftime("%m/%d/%Y"),
            "--type", self.type_var.get(),
            "--sheet", self.sheet_var.get()
        ]

        # amount only for Draw or Initial Funding
        if self.type_var.get() in ("Initial Funding", "Draw"):
            raw_amt = self.amt_var.get().lstrip('$').strip()
            if raw_amt:
                argv += ["--amount", raw_amt]

        # SOFR / PIK if present
        sofr = self.sofr_var.get().rstrip('%').strip()
        if sofr:
            argv += ["--sofr", f"{sofr}%"]
        pik = self.pik_var.get().rstrip('%').strip()
        if pik:
            argv += ["--pik", f"{pik}%"]

        # formulas flag only when enabled
        if self.cfg.getboolean('FEATURES', 'EnableFormulas', fallback=False):
            argv.append("--formulas")

        self._log(f"Running in-process: generate_transactions.main({argv})")
        try:
            import generate_transactions
            generate_transactions.main(argv)
            self._log("Transactions generated successfully.")
            messagebox.showinfo("Success", "Transactions generated successfully.")
        except Exception as e:
            self._log(f"Error: {e}")
            messagebox.showerror("Error", str(e))

    def _log(self, msg):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', msg + '\n')
        self.log_text.configure(state='disabled')
        self.log_text.see('end')


if __name__ == '__main__':
    app = TransactionApp()
    app.mainloop()