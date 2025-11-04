"""
budget_tracker_compact.py

Compact, responsive Budget Tracker (single-file)
- Tkinter GUI (responsive grid)
- Excel storage using pandas/openpyxl
- Monthly budgets per category (sheet 'budgets')
- Alerts when spending >= 80% (warning) or >100% (danger)
- Transaction history, edit, export, graphs

Author: ChatGPT (GPT-5 Thinking mini)
"""

import os
import sys
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# ---------- CONFIG ----------
DATA_FILE = Path("budget_data.xlsx")
TX_SHEET = "transactions"
BUDGET_SHEET = "budgets"
EXCEL_ENGINE = "openpyxl"

DEFAULT_CATEGORIES = [
    "Salary", "Food", "Transport", "Rent", "Utilities", "Shopping",
    "Entertainment", "Health", "Education", "Other"
]

WARN_THRESHOLD = 0.80  # 80% warning
DANGER_THRESHOLD = 1.00  # >100% danger


# ---------- DATA HELPERS ----------
def ensure_data_file_and_sheets():
    """Create the Excel file and sheets if missing."""
    if not DATA_FILE.exists():
        tx_df = pd.DataFrame(columns=["Date", "Type", "Category", "Account", "Amount", "Description", "SavedAt"])
        bud_df = pd.DataFrame(columns=["Category", "MonthlyBudget"])
        with pd.ExcelWriter(DATA_FILE, engine=EXCEL_ENGINE) as writer:
            tx_df.to_excel(writer, sheet_name=TX_SHEET, index=False)
            bud_df.to_excel(writer, sheet_name=BUDGET_SHEET, index=False)
        return

    # If file exists, ensure sheets exist. Read all sheets and rewrite if some missing.
    try:
        sheets = pd.read_excel(DATA_FILE, sheet_name=None, engine=EXCEL_ENGINE)
    except Exception:
        # If read fails (corrupt), recreate minimal structure
        tx_df = pd.DataFrame(columns=["Date", "Type", "Category", "Account", "Amount", "Description", "SavedAt"])
        bud_df = pd.DataFrame(columns=["Category", "MonthlyBudget"])
        with pd.ExcelWriter(DATA_FILE, engine=EXCEL_ENGINE) as writer:
            tx_df.to_excel(writer, sheet_name=TX_SHEET, index=False)
            bud_df.to_excel(writer, sheet_name=BUDGET_SHEET, index=False)
        return

    changed = False
    if TX_SHEET not in sheets:
        sheets[TX_SHEET] = pd.DataFrame(columns=["Date", "Type", "Category", "Account", "Amount", "Description", "SavedAt"])
        changed = True
    if BUDGET_SHEET not in sheets:
        sheets[BUDGET_SHEET] = pd.DataFrame(columns=["Category", "MonthlyBudget"])
        changed = True
    if changed:
        with pd.ExcelWriter(DATA_FILE, engine=EXCEL_ENGINE) as writer:
            for name, df in sheets.items():
                df.to_excel(writer, sheet_name=name, index=False)


def read_transactions():
    ensure_data_file_and_sheets()
    try:
        df = pd.read_excel(DATA_FILE, sheet_name=TX_SHEET, engine=EXCEL_ENGINE)
        if not df.empty:
            df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        return df
    except Exception as e:
        messagebox.showerror("Read Error", f"Could not read transactions: {e}")
        return pd.DataFrame(columns=["Date", "Type", "Category", "Account", "Amount", "Description", "SavedAt"])


def append_transaction(row: dict):
    df = read_transactions()
    new_row = pd.DataFrame([row])
    combined = pd.concat([df, new_row], ignore_index=True)
    try:
        combined.to_excel(DATA_FILE, sheet_name=TX_SHEET, index=False, engine=EXCEL_ENGINE)
    except Exception as e:
        messagebox.showerror("Save Error", f"Could not save transaction: {e}")


def read_budgets():
    ensure_data_file_and_sheets()
    try:
        bdf = pd.read_excel(DATA_FILE, sheet_name=BUDGET_SHEET, engine=EXCEL_ENGINE)
        if 'MonthlyBudget' in bdf.columns:
            bdf['MonthlyBudget'] = pd.to_numeric(bdf['MonthlyBudget'], errors='coerce').fillna(0.0)
        else:
            bdf['MonthlyBudget'] = 0.0
        if 'Category' not in bdf.columns:
            bdf['Category'] = ""
        return bdf
    except Exception as e:
        messagebox.showerror("Read Error", f"Could not read budgets: {e}")
        return pd.DataFrame(columns=["Category", "MonthlyBudget"])


def write_budgets(bdf):
    ensure_data_file_and_sheets()
    try:
        # Read transactions to preserve them, then write both sheets
        tx = read_transactions()
        with pd.ExcelWriter(DATA_FILE, engine=EXCEL_ENGINE) as writer:
            tx.to_excel(writer, sheet_name=TX_SHEET, index=False)
            bdf.to_excel(writer, sheet_name=BUDGET_SHEET, index=False)
    except Exception as e:
        messagebox.showerror("Write Error", f"Could not save budgets: {e}")


# ---------- CALCULATIONS ----------
def calculate_summary(df):
    if df.empty:
        return 0.0, 0.0, 0.0, 0.0
    df = df.copy()
    df['Amount'] = pd.to_numeric(df['Amount'], errors='coerce').fillna(0.0)
    total_income = float(df[df['Type'].str.lower() == 'income']['Amount'].sum())
    total_expense = float(df[df['Type'].str.lower() == 'expense']['Amount'].sum())
    bank_bal = 0.0
    credit_bal = 0.0
    for _, r in df.iterrows():
        acc = str(r.get('Account') or '').strip().lower()
        ttype = str(r.get('Type') or '').strip().lower()
        amt = float(r.get('Amount') or 0.0)
        if acc == 'bank':
            bank_bal += amt if ttype == 'income' else -amt
        elif acc == 'credit':
            credit_bal += amt if ttype == 'income' else -amt
        else:
            bank_bal += amt if ttype == 'income' else -amt
    return total_income, total_expense, bank_bal, credit_bal


def get_monthly_category_spend(df, year=None, month=None):
    if df.empty:
        return pd.Series(dtype=float)
    df = df.copy()
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    if year is None or month is None:
        today = datetime.now()
        year, month = today.year, today.month
    mask = (df['Date'].dt.year == year) & (df['Date'].dt.month == month) & (df['Type'].str.lower() == 'expense')
    month_df = df[mask]
    if month_df.empty:
        return pd.Series(dtype=float)
    cat_sum = month_df.groupby('Category')['Amount'].sum().sort_values(ascending=False)
    return cat_sum


# ---------- GUI ----------
class CompactBudgetApp:
    def __init__(self, master):
        self.master = master
        master.title("Budget Tracker (Compact)")
        master.geometry("1000x650")
        master.columnconfigure(0, weight=1)
        master.columnconfigure(1, weight=0)
        master.rowconfigure(1, weight=1)

        header = ttk.Frame(master, padding=(8, 6))
        header.grid(row=0, column=0, columnspan=2, sticky="nsew")
        ttk.Label(header, text="Budget Tracker", font=("Segoe UI", 18, "bold")).pack(side=tk.LEFT)
        self.status_var = tk.StringVar(value="")
        self.status_lbl = ttk.Label(header, textvariable=self.status_var, foreground="gray")
        self.status_lbl.pack(side=tk.RIGHT)

        main = ttk.Frame(master, padding=(8, 6))
        main.grid(row=1, column=0, sticky="nsew")
        main.columnconfigure(0, weight=1)

        dash = ttk.Frame(main)
        dash.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        for i in range(4):
            dash.columnconfigure(i, weight=1)

        self.card_income = self._make_small_card(dash, "Total Income")
        self.card_expense = self._make_small_card(dash, "Total Expense")
        self.card_bank = self._make_small_card(dash, "Bank Balance")
        self.card_credit = self._make_small_card(dash, "Credit Balance")
        self.card_income.grid(row=0, column=0, padx=4, sticky="ew")
        self.card_expense.grid(row=0, column=1, padx=4, sticky="ew")
        self.card_bank.grid(row=0, column=2, padx=4, sticky="ew")
        self.card_credit.grid(row=0, column=3, padx=4, sticky="ew")

        form_frame = ttk.Labelframe(main, text="Add Transaction", padding=(8, 8))
        form_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 6))
        form_frame.columnconfigure(1, weight=1)
        form_frame.columnconfigure(3, weight=1)

        ttk.Label(form_frame, text="Amount:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        self.amount_var = tk.StringVar()
        ttk.Entry(form_frame, textvariable=self.amount_var).grid(row=0, column=1, sticky="ew", padx=4, pady=4)

        ttk.Label(form_frame, text="Type:").grid(row=0, column=2, sticky="w", padx=4, pady=4)
        self.type_var = tk.StringVar(value="Expense")
        ttk.Combobox(form_frame, textvariable=self.type_var, values=["Income", "Expense"], state="readonly").grid(row=0, column=3, sticky="ew", padx=4, pady=4)

        ttk.Label(form_frame, text="Category:").grid(row=1, column=0, sticky="w", padx=4, pady=4)
        self.category_var = tk.StringVar()
        self.cat_cb = ttk.Combobox(form_frame, textvariable=self.category_var, values=DEFAULT_CATEGORIES)
        self.cat_cb.grid(row=1, column=1, sticky="ew", padx=4, pady=4)

        ttk.Label(form_frame, text="Account:").grid(row=1, column=2, sticky="w", padx=4, pady=4)
        self.account_var = tk.StringVar(value="Bank")
        ttk.Combobox(form_frame, textvariable=self.account_var, values=["Bank", "Credit"], state="readonly").grid(row=1, column=3, sticky="ew", padx=4, pady=4)

        ttk.Label(form_frame, text="Description:").grid(row=2, column=0, sticky="w", padx=4, pady=4)
        self.desc_var = tk.StringVar()
        ttk.Entry(form_frame, textvariable=self.desc_var).grid(row=2, column=1, columnspan=3, sticky="ew", padx=4, pady=4)

        ttk.Label(form_frame, text="Date (YYYY-MM-DD):").grid(row=3, column=0, sticky="w", padx=4, pady=6)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        ttk.Entry(form_frame, textvariable=self.date_var).grid(row=3, column=1, sticky="ew", padx=4, pady=6)

        btn_frame = ttk.Frame(form_frame)
        btn_frame.grid(row=3, column=2, columnspan=2, sticky="e", padx=4, pady=6)
        ttk.Button(btn_frame, text="Add", command=self.on_add).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Clear", command=self.clear_form).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="History", command=self.open_history_window).pack(side=tk.LEFT, padx=4)

        preview_frame = ttk.Frame(main)
        preview_frame.grid(row=2, column=0, sticky="nsew")
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)
        self.preview_holder = ttk.Frame(preview_frame)
        self.preview_holder.grid(row=0, column=0, sticky="nsew")

        side = ttk.Labelframe(master, text="Budgets & Tools", padding=(8, 8))
        side.grid(row=1, column=1, sticky="nsew", padx=(6, 8), pady=(6, 8))
        side.columnconfigure(0, weight=1)

        ttk.Label(side, text="Monthly Budgets (per category)").grid(row=0, column=0, sticky="w")
        self.bud_tree = ttk.Treeview(side, columns=("cat", "limit"), show="headings", height=8)
        self.bud_tree.heading("cat", text="Category")
        self.bud_tree.heading("limit", text="Monthly Limit")
        self.bud_tree.column("cat", width=120)
        self.bud_tree.column("limit", width=80, anchor="e")
        self.bud_tree.grid(row=1, column=0, sticky="nsew", pady=6)
        side.rowconfigure(1, weight=1)

        bud_ctrl = ttk.Frame(side)
        bud_ctrl.grid(row=2, column=0, sticky="ew", pady=(4, 0))
        ttk.Label(bud_ctrl, text="Category:").grid(row=0, column=0, sticky="w")
        self.bud_cat_var = tk.StringVar()
        ttk.Combobox(bud_ctrl, textvariable=self.bud_cat_var, values=DEFAULT_CATEGORIES).grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Label(bud_ctrl, text="Limit:").grid(row=1, column=0, sticky="w")
        self.bud_limit_var = tk.StringVar()
        ttk.Entry(bud_ctrl, textvariable=self.bud_limit_var).grid(row=1, column=1, sticky="ew", padx=4)

        bud_btns = ttk.Frame(side)
        bud_btns.grid(row=3, column=0, sticky="ew", pady=6)
        ttk.Button(bud_btns, text="Set/Update", command=self.set_budget).pack(side=tk.LEFT, padx=4)
        ttk.Button(bud_btns, text="Delete", command=self.delete_budget).pack(side=tk.LEFT, padx=4)
        ttk.Button(bud_btns, text="Refresh", command=self.load_budgets).pack(side=tk.LEFT, padx=4)

        tools = ttk.Frame(side)
        tools.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(tools, text="Show Graphs", command=self.show_graphs_window).pack(fill="x", pady=3)
        ttk.Button(tools, text="Open Excel", command=self.open_data_file).pack(fill="x", pady=3)
        ttk.Button(tools, text="Export CSV", command=self.export_csv).pack(fill="x", pady=3)

        self.alert_var = tk.StringVar(value="")
        self.alert_lbl = ttk.Label(side, textvariable=self.alert_var, foreground="gray")
        self.alert_lbl.grid(row=5, column=0, sticky="ew", pady=(10, 0))

        self.load_and_update_dashboard()
        self.load_budgets()
        self.preview_monthly_spend_preview()

    # ---------- UI helpers ----------
    def _make_small_card(self, parent, title):
        frm = ttk.Frame(parent, relief="ridge", padding=(8, 8))
        ttk.Label(frm, text=title, font=("Segoe UI", 9)).pack(anchor="w")
        val = ttk.Label(frm, text="₹ 0.00", font=("Segoe UI", 12, "bold"))
        val.pack(anchor="w")
        frm.value_label = val
        return frm

    # ---------- Form handlers ----------
    def on_add(self):
        amt_text = self.amount_var.get().strip()
        try:
            if amt_text == "":
                raise ValueError("Amount empty")
            amt_text_clean = amt_text.replace(",", "").strip()
            allowed = set("0123456789.+-")
            if not all(ch in allowed for ch in amt_text_clean):
                raise ValueError("Invalid characters")
            amount = float(amt_text_clean)
        except Exception as e:
            messagebox.showerror("Invalid Amount", f"Enter valid amount. {e}")
            return

        ttype = self.type_var.get().strip()
        category = self.category_var.get().strip() or "Other"
        account = self.account_var.get().strip() or "Bank"
        desc = self.desc_var.get().strip()
        date_text = self.date_var.get().strip()
        try:
            date_val = datetime.strptime(date_text, "%Y-%m-%d").date()
        except Exception:
            messagebox.showerror("Invalid Date", "Date must be YYYY-MM-DD")
            return

        row = {
            "Date": date_val.isoformat(),
            "Type": ttype,
            "Category": category,
            "Account": account,
            "Amount": amount,
            "Description": desc,
            "SavedAt": datetime.now().isoformat(timespec='seconds')
        }

        append_transaction(row)
        self.status_var.set(f"Added: {ttype} ₹{amount:.2f} ({category}) to {account}")
        self.clear_form()
        self.load_and_update_dashboard()
        self.check_and_show_budget_alert(category)
        self.preview_monthly_spend_preview()

    def clear_form(self):
        self.amount_var.set("")
        self.desc_var.set("")
        self.category_var.set("")
        self.date_var.set(datetime.now().strftime("%Y-%m-%d"))

    # ---------- Dashboard & Budgets ----------
    def load_and_update_dashboard(self):
        df = read_transactions()
        total_inc, total_exp, bank_bal, credit_bal = calculate_summary(df)
        self.card_income.value_label.config(text=f"₹ {total_inc:,.2f}")
        self.card_expense.value_label.config(text=f"₹ {total_exp:,.2f}")
        self.card_bank.value_label.config(text=f"₹ {bank_bal:,.2f}")
        self.card_credit.value_label.config(text=f"₹ {credit_bal:,.2f}")

    def load_budgets(self):
        bdf = read_budgets()
        for i in self.bud_tree.get_children():
            self.bud_tree.delete(i)
        for _, r in bdf.iterrows():
            self.bud_tree.insert("", tk.END, values=(r.get('Category', ''), float(r.get('MonthlyBudget') or 0.0)))
        existing = set((r.get('Category', '') for _, r in bdf.iterrows()))
        for c in DEFAULT_CATEGORIES:
            if c not in existing:
                self.bud_tree.insert("", tk.END, values=(c, 0.0))

    def set_budget(self):
        cat = self.bud_cat_var.get().strip()
        if not cat:
            messagebox.showerror("Missing Category", "Enter a category to set budget.")
            return
        try:
            limit = float(self.bud_limit_var.get().replace(",", "").strip())
        except Exception:
            messagebox.showerror("Invalid Limit", "Enter a valid numeric limit.")
            return
        bdf = read_budgets()
        mask = bdf['Category'].astype(str).str.strip().str.lower() == cat.lower()
        if mask.any():
            bdf.loc[mask, 'MonthlyBudget'] = limit
        else:
            bdf = pd.concat([bdf, pd.DataFrame([{"Category": cat, "MonthlyBudget": limit}])], ignore_index=True)
        write_budgets(bdf)
        self.load_budgets()
        self.status_var.set(f"Budget set: {cat} = ₹{limit:.2f}")
        self.preview_monthly_spend_preview()

    def delete_budget(self):
        sel = self.bud_tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select a budget row to delete (from left list).")
            return
        vals = self.bud_tree.item(sel[0])['values']
        cat = vals[0]
        bdf = read_budgets()
        bdf = bdf[bdf['Category'].astype(str).str.strip().str.lower() != cat.lower()]
        write_budgets(bdf)
        self.load_budgets()
        self.status_var.set(f"Deleted budget for {cat}")
        self.preview_monthly_spend_preview()

    # ---------- Alerts ----------
    def check_and_show_budget_alert(self, category):
        df = read_transactions()
        today = datetime.now()
        cat_spend = get_monthly_category_spend(df, today.year, today.month).get(category, 0.0)
        bdf = read_budgets()
        match = bdf[bdf['Category'].astype(str).str.lower() == category.lower()]
        if match.empty:
            self.alert_var.set(f"No budget set for {category}.")
            self.alert_lbl.config(foreground="gray")
            return
        limit = float(match.iloc[0]['MonthlyBudget'] or 0.0)
        if limit <= 0:
            self.alert_var.set(f"Budget for {category} not set (or zero).")
            self.alert_lbl.config(foreground="gray")
            return
        ratio = cat_spend / limit if limit else 0.0
        if ratio >= DANGER_THRESHOLD:
            self.alert_var.set(f"ALERT: {category} exceeded budget! Spent ₹{cat_spend:.2f} / ₹{limit:.2f}")
            self.alert_lbl.config(foreground="red")
        elif ratio >= WARN_THRESHOLD:
            self.alert_var.set(f"Warning: {category} reached {ratio*100:.0f}% of budget (₹{cat_spend:.2f}/₹{limit:.2f})")
            self.alert_lbl.config(foreground="orange")
        else:
            self.alert_var.set(f"{category}: ₹{cat_spend:.2f} / ₹{limit:.2f} ({ratio*100:.0f}%)")
            self.alert_lbl.config(foreground="green")

    # ---------- Preview (compact) ----------
    def preview_monthly_spend_preview(self):
        for child in self.preview_holder.winfo_children():
            child.destroy()
        df = read_transactions()
        bdf = read_budgets()
        today = datetime.now()
        cat_spend = get_monthly_category_spend(df, today.year, today.month)
        if cat_spend.empty:
            ttk.Label(self.preview_holder, text="No monthly expenses yet").pack()
            return
        top = cat_spend.head(8)
        cats = list(top.index)
        spends = top.values
        budgets = []
        for c in cats:
            match = bdf[bdf['Category'].astype(str).str.lower() == str(c).lower()]
            budgets.append(float(match.iloc[0]['MonthlyBudget']) if not match.empty else 0.0)

        fig, ax = plt.subplots(figsize=(6, 2.5))
        x = range(len(cats))
        ax.bar(x, spends, label='Spent', alpha=0.7)
        ax.plot(x, budgets, marker='o', linestyle='--', label='Budget')
        ax.set_xticks(x)
        ax.set_xticklabels(cats, rotation=45, ha='right')
        ax.set_ylabel("Amount")
        ax.set_title(f"Top category spend for {today.strftime('%b %Y')}")
        ax.legend()
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.preview_holder)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        for item in self.bud_tree.get_children():
            vals = self.bud_tree.item(item)['values']
            cat = vals[0]
            limit = float(vals[1] or 0.0)
            spent = float(cat_spend.get(cat, 0.0))
            tag = "no"
            if limit > 0:
                ratio = spent / limit
                if ratio >= DANGER_THRESHOLD:
                    tag = "danger"
                elif ratio >= WARN_THRESHOLD:
                    tag = "warn"
                else:
                    tag = "ok"
            self.bud_tree.item(item, tags=(tag,))
        self.bud_tree.tag_configure("danger", foreground="red")
        self.bud_tree.tag_configure("warn", foreground="orange")
        self.bud_tree.tag_configure("ok", foreground="green")
        self.bud_tree.tag_configure("no", foreground="gray")

    # ---------- History ----------
    def open_history_window(self):
        df = read_transactions()
        win = tk.Toplevel(self.master)
        win.title("Transactions")
        win.geometry("900x500")
        cols = ["Date", "Type", "Category", "Account", "Amount", "Description", "SavedAt"]
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=110 if c != "Description" else 220, anchor="center")
        tree.pack(fill="both", expand=True)
        vsb = ttk.Scrollbar(tree, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        for _, r in df.iterrows():
            tree.insert("", tk.END, values=(
                str(r.get("Date"))[:10], r.get("Type"), r.get("Category"),
                r.get("Account"), float(r.get("Amount") or 0.0), r.get("Description") or "", r.get("SavedAt") or ""
            ))
        tree.bind("<Double-1>", lambda e: self.open_edit_row_window(tree))

    def open_edit_row_window(self, tree):
        sel = tree.selection()
        if not sel:
            return
        vals = tree.item(sel[0])['values']
        edit = tk.Toplevel(self.master)
        edit.title("Edit Transaction")
        edit.geometry("420x320")
        frm = ttk.Frame(edit, padding=8)
        frm.pack(fill="both", expand=True)
        dvar = tk.StringVar(value=str(vals[0])[:10])
        tvar = tk.StringVar(value=str(vals[1]))
        cvar = tk.StringVar(value=str(vals[2]))
        avar = tk.StringVar(value=str(vals[3]))
        amvar = tk.StringVar(value=str(vals[4]))
        descvar = tk.StringVar(value=str(vals[5]))
        ttk.Label(frm, text="Date (YYYY-MM-DD):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=dvar).grid(row=0, column=1, sticky="ew")
        ttk.Label(frm, text="Type:").grid(row=1, column=0, sticky="w")
        ttk.Combobox(frm, textvariable=tvar, values=["Income", "Expense"]).grid(row=1, column=1, sticky="ew")
        ttk.Label(frm, text="Category:").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=cvar).grid(row=2, column=1, sticky="ew")
        ttk.Label(frm, text="Account:").grid(row=3, column=0, sticky="w")
        ttk.Combobox(frm, textvariable=avar, values=["Bank", "Credit"]).grid(row=3, column=1, sticky="ew")
        ttk.Label(frm, text="Amount:").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=amvar).grid(row=4, column=1, sticky="ew")
        ttk.Label(frm, text="Description:").grid(row=5, column=0, sticky="w")
        ttk.Entry(frm, textvariable=descvar).grid(row=5, column=1, sticky="ew")

        def save_edit():
            df = read_transactions()
            saved_at = vals[6]
            mask = df['SavedAt'].astype(str) == str(saved_at)
            if not mask.any():
                messagebox.showerror("Edit Error", "Transaction not found (it may have changed).")
                edit.destroy()
                return
            idx = df[mask].index[0]
            try:
                df.at[idx, 'Date'] = pd.to_datetime(dvar.get().strip(), format="%Y-%m-%d").date()
            except Exception:
                messagebox.showerror("Invalid Date", "Date must be YYYY-MM-DD")
                return
            df.at[idx, 'Type'] = tvar.get().strip()
            df.at[idx, 'Category'] = cvar.get().strip()
            df.at[idx, 'Account'] = avar.get().strip()
            try:
                df.at[idx, 'Amount'] = float(amvar.get().replace(",", ""))
            except Exception:
                messagebox.showerror("Invalid Amount", "Enter a valid number")
                return
            df.at[idx, 'Description'] = descvar.get().strip()
            try:
                with pd.ExcelWriter(DATA_FILE, engine=EXCEL_ENGINE) as writer:
                    df.to_excel(writer, sheet_name=TX_SHEET, index=False)
                    read_budgets().to_excel(writer, sheet_name=BUDGET_SHEET, index=False)
            except Exception as e:
                messagebox.showerror("Save Error", f"Could not save: {e}")
                return
            messagebox.showinfo("Saved", "Transaction updated.")
            edit.destroy()
            self.load_and_update_dashboard()
            self.preview_monthly_spend_preview()

        ttk.Button(frm, text="Save", command=save_edit).grid(row=6, column=0, columnspan=2, pady=8)
        for c in range(2):
            frm.columnconfigure(c, weight=1)

    # ---------- GRAPHS ----------
    def show_graphs_window(self):
        df = read_transactions()
        if df.empty:
            messagebox.showinfo("No Data", "No transactions to plot.")
            return
        win = tk.Toplevel(self.master)
        win.title("Detailed Graphs")
        win.geometry("1000x600")
        left = ttk.Frame(win)
        left.pack(side=tk.LEFT, fill="both", expand=True)
        right = ttk.Frame(win)
        right.pack(side=tk.RIGHT, fill="both", expand=True)
        self._plot_expense_by_category(df, left)
        self._plot_income_vs_expenses(df, right)

    def _plot_expense_by_category(self, df, container):
        df = df.copy()
        df['Amount'] = pd.to_numeric(df['Amount'], errors='coerce').fillna(0.0)
        expenses = df[df['Type'].str.lower() == 'expense']
        if expenses.empty:
            ttk.Label(container, text="No expense data to plot.").pack()
            return
        cat_sum = expenses.groupby('Category')['Amount'].sum().sort_values(ascending=False)
        fig1, ax1 = plt.subplots(figsize=(5, 4))
        ax1.pie(cat_sum.values, labels=cat_sum.index, autopct='%1.1f%%', startangle=140)
        ax1.axis('equal')
        ax1.set_title("Expenses by Category")
        canvas = FigureCanvasTkAgg(fig1, master=container)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def _plot_income_vs_expenses(self, df, container):
        df = df.copy()
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        df['Month'] = df['Date'].dt.to_period('M')
        monthly = df.groupby(['Month', 'Type'])['Amount'].sum().unstack(fill_value=0)
        if 'Income' not in monthly.columns:
            monthly['Income'] = 0.0
        if 'Expense' not in monthly.columns:
            monthly['Expense'] = 0.0
        monthly = monthly.sort_index()
        fig2, ax2 = plt.subplots(figsize=(5, 4))
        idx = monthly.index.astype(str)
        ax2.bar(idx, monthly['Expense'], label='Expense', alpha=0.7)
        ax2.plot(idx, monthly['Income'], marker='o', label='Income')
        ax2.set_xlabel("Month")
        ax2.set_ylabel("Amount")
        ax2.set_title("Income vs Expense (monthly)")
        ax2.legend()
        plt.xticks(rotation=45)
        canvas = FigureCanvasTkAgg(fig2, master=container)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ---------- UTILITIES ----------
    def open_data_file(self):
        ensure_data_file_and_sheets()
        try:
            if sys.platform.startswith('darwin'):
                os.system(f"open '{DATA_FILE}'")
            elif os.name == 'nt':
                os.startfile(DATA_FILE)
            elif os.name == 'posix':
                os.system(f"xdg-open '{DATA_FILE}'")
            else:
                messagebox.showinfo("Open File", f"Open the file manually: {DATA_FILE}")
        except Exception as e:
            messagebox.showerror("Open Error", f"Could not open file: {e}")

    def export_csv(self):
        df = read_transactions()
        if df.empty:
            messagebox.showinfo("No Data", "No data to export.")
            return
        fpath = filedialog.asksaveasfilename(defaultextension=".csv",
                                             filetypes=[("CSV files", "*.csv")], title="Export to CSV")
        if not fpath:
            return
        try:
            df.to_csv(fpath, index=False, encoding='utf-8')
            messagebox.showinfo("Exported", f"Exported to {fpath}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not export: {e}")


# ---------- MAIN ----------
def main():
    ensure_data_file_and_sheets()
    root = tk.Tk()
    try:
        style = ttk.Style()
        style.theme_use('clam')
    except Exception:
        pass
    app = CompactBudgetApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

