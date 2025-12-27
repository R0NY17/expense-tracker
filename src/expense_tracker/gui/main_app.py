from __future__ import annotations

import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from uuid import uuid4
from typing import Any

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

from expense_tracker.core.schema import (
    DEFAULT_CATEGORIES,
    DEFAULT_CURRENCY,
    DEFAULT_PAYMENT_METHODS,
)
from expense_tracker.storage.excel_store import ExcelStore
from expense_tracker.analytics.aggregations import build_analytics


class ExpenseTrackerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()

        self.title("Expense Tracker")
        self.geometry("820x620")
        self.resizable(False, False)

        self.store = ExcelStore()
        self.store.ensure_ready()
        self.editing_transaction_id: str | None = None

        # Analytics UI state
        self._analytics_monthly_frame: ttk.Frame | None = None
        self._analytics_weekly_frame: ttk.Frame | None = None
        self._analytics_category_frame: ttk.Frame | None = None
        self._analytics_canvas_monthly: FigureCanvasTkAgg | None = None
        self._analytics_canvas_weekly: FigureCanvasTkAgg | None = None
        self._analytics_canvas_category: FigureCanvasTkAgg | None = None

        self._build_vars()
        self._build_ui()
        self._refresh_category_options()
        self._refresh_recent_table()

    def _build_vars(self) -> None:
        today = datetime.now().strftime("%Y-%m-%d")

        self.var_date = tk.StringVar(value=today)
        self.var_type = tk.StringVar(value="expense")
        self.var_amount = tk.StringVar(value="")
        self.var_category = tk.StringVar(value="")
        self.var_payment = tk.StringVar(value=DEFAULT_PAYMENT_METHODS[0])
        self.var_short_desc = tk.StringVar(value="")
        self.var_notes = tk.StringVar(value="")
        self.var_total_income = tk.StringVar(value="Income: 0.00")
        self.var_total_expense = tk.StringVar(value="Expense: 0.00")
        self.var_total_net = tk.StringVar(value="Net: 0.00")


    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=16)
        root.pack(fill="both", expand=True)

        # Notebook (Transactions + Analytics)
        notebook = ttk.Notebook(root)
        notebook.pack(fill="both", expand=True)

        tab_transactions = ttk.Frame(notebook, padding=16)
        tab_analytics = ttk.Frame(notebook, padding=16)

        notebook.add(tab_transactions, text="Transactions")
        notebook.add(tab_analytics, text="Analytics")

        # ----------------------------
        # Transactions tab (existing UI)
        # ----------------------------
        tab_transactions.columnconfigure(0, weight=1)
        tab_transactions.columnconfigure(1, weight=1)
        tab_transactions.columnconfigure(2, weight=1)
        tab_transactions.columnconfigure(3, weight=1)
        tab_transactions.rowconfigure(13, weight=1)

        title = ttk.Label(tab_transactions, text="Add Transaction", font=("Segoe UI", 16, "bold"))
        title.grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 12))

        # Row 1: Date + Type
        ttk.Label(tab_transactions, text="Date (YYYY-MM-DD)").grid(row=1, column=0, sticky="w")
        date_entry = ttk.Entry(tab_transactions, textvariable=self.var_date, width=18)
        date_entry.grid(row=2, column=0, sticky="w", pady=(2, 10))

        ttk.Label(tab_transactions, text="Type").grid(row=1, column=1, sticky="w")
        type_combo = ttk.Combobox(
            tab_transactions,
            textvariable=self.var_type,
            values=["expense", "income"],
            state="readonly",
            width=16,
        )
        type_combo.grid(row=2, column=1, sticky="w", pady=(2, 10))
        type_combo.bind("<<ComboboxSelected>>", self.on_type_changed)

        # Row 2: Amount + Currency (fixed for now)
        ttk.Label(tab_transactions, text="Amount").grid(row=3, column=0, sticky="w")
        amount_entry = ttk.Entry(tab_transactions, textvariable=self.var_amount, width=18)
        amount_entry.grid(row=4, column=0, sticky="w", pady=(2, 10))

        ttk.Label(tab_transactions, text="Currency").grid(row=3, column=1, sticky="w")
        currency_label = ttk.Label(tab_transactions, text=DEFAULT_CURRENCY)
        currency_label.grid(row=4, column=1, sticky="w", pady=(2, 10))

        # Row 3: Category + Payment
        ttk.Label(tab_transactions, text="Category").grid(row=5, column=0, sticky="w")
        self.category_combo = ttk.Combobox(
            tab_transactions,
            textvariable=self.var_category,
            values=[],
            state="readonly",
            width=18,
        )
        self.category_combo.grid(row=6, column=0, sticky="w", pady=(2, 10))

        ttk.Label(tab_transactions, text="Payment Method").grid(row=5, column=1, sticky="w")
        payment_combo = ttk.Combobox(
            tab_transactions,
            textvariable=self.var_payment,
            values=DEFAULT_PAYMENT_METHODS,
            state="readonly",
            width=16,
        )
        payment_combo.grid(row=6, column=1, sticky="w", pady=(2, 10))

        # Row 4: Short description
        ttk.Label(tab_transactions, text="Short Description").grid(row=7, column=0, sticky="w")
        short_entry = ttk.Entry(tab_transactions, textvariable=self.var_short_desc, width=40)
        short_entry.grid(row=8, column=0, columnspan=2, sticky="w", pady=(2, 10))

        # Row 5: Notes
        ttk.Label(tab_transactions, text="Notes (optional)").grid(row=9, column=0, sticky="w")
        notes_entry = ttk.Entry(tab_transactions, textvariable=self.var_notes, width=40)
        notes_entry.grid(row=10, column=0, columnspan=2, sticky="w", pady=(2, 14))

        # Buttons
        add_btn = ttk.Button(tab_transactions, text="Add", command=self.on_add)
        add_btn.grid(row=11, column=0, sticky="w")

        open_btn = ttk.Button(tab_transactions, text="Open Excel File", command=self.on_open_excel)
        open_btn.grid(row=11, column=1, sticky="w")

        delete_btn = ttk.Button(tab_transactions, text="Delete Selected", command=self.on_delete_selected)
        delete_btn.grid(row=11, column=2, sticky="w")

        edit_btn = ttk.Button(tab_transactions, text="Edit Selected", command=self.on_edit_selected)
        edit_btn.grid(row=11, column=3, sticky="w")

        self.update_btn = ttk.Button(
            tab_transactions,
            text="Save Update",
            command=self.on_save_update,
            state="disabled",
        )
        self.update_btn.grid(row=11, column=4, sticky="w")

        self.cancel_btn = ttk.Button(
            tab_transactions,
            text="Cancel Edit",
            command=self.on_cancel_edit,
            state="disabled",
        )
        self.cancel_btn.grid(row=11, column=5, sticky="w")

        # Recent transactions table (Last 5)
        recent_label = ttk.Label(tab_transactions, text="Recent Transactions (Last 5)", font=("Segoe UI", 11, "bold"))
        recent_label.grid(row=12, column=0, columnspan=4, sticky="w", pady=(18, 6))

        columns = ("id", "date", "type", "amount", "category", "short_description")

        self.recent_tree = ttk.Treeview(tab_transactions, columns=columns, show="headings", height=5)
        self.recent_tree.heading("date", text="Date")
        self.recent_tree.heading("type", text="Type")
        self.recent_tree.heading("amount", text="Amount")
        self.recent_tree.heading("category", text="Category")
        self.recent_tree.heading("short_description", text="Short Description")
        self.recent_tree.heading("id", text="ID")

        # Column widths (simple, readable)
        self.recent_tree.column("date", width=100, anchor="w")
        self.recent_tree.column("type", width=80, anchor="w")
        self.recent_tree.column("amount", width=90, anchor="e")
        self.recent_tree.column("category", width=130, anchor="w")
        self.recent_tree.column("short_description", width=260, anchor="w")
        self.recent_tree.column("id", width=0, stretch=False)

        self.recent_tree.grid(row=13, column=0, columnspan=4, sticky="we")

        # Add a vertical scrollbar
        scrollbar = ttk.Scrollbar(tab_transactions, orient="vertical", command=self.recent_tree.yview)
        self.recent_tree.grid(row=13, column=0, columnspan=4, sticky="nsew")
        scrollbar.grid(row=13, column=4, sticky="ns")

        # Expand spacing
        tab_transactions.columnconfigure(4, weight=0)

        # ----------------------------
        # Analytics tab (Monthly + Weekly)
        # ----------------------------
        analytics_controls = ttk.Frame(tab_analytics)
        analytics_controls.pack(fill="x")

        refresh_analytics_btn = ttk.Button(analytics_controls, text="Refresh", command=self._refresh_analytics)
        refresh_analytics_btn.pack(side="left")

        totals_row = ttk.Frame(tab_analytics)
        totals_row.pack(fill="x", pady=(10, 0))

        ttk.Label(totals_row, textvariable=self.var_total_income, font=("Segoe UI", 11, "bold")).pack(side="left", padx=(0, 20))
        ttk.Label(totals_row, textvariable=self.var_total_expense, font=("Segoe UI", 11, "bold")).pack(side="left", padx=(0, 20))
        ttk.Label(totals_row, textvariable=self.var_total_net, font=("Segoe UI", 11, "bold")).pack(side="left")

        analytics_notebook = ttk.Notebook(tab_analytics)
        analytics_notebook.pack(fill="both", expand=True, pady=(10, 0))

        monthly_tab = ttk.Frame(analytics_notebook, padding=8)
        weekly_tab = ttk.Frame(analytics_notebook, padding=8)
        category_tab = ttk.Frame(analytics_notebook, padding=8)

        analytics_notebook.add(monthly_tab, text="Monthly")
        analytics_notebook.add(weekly_tab, text="Weekly")
        analytics_notebook.add(category_tab, text="Expense by Category")

        self._analytics_monthly_frame = ttk.Frame(monthly_tab)
        self._analytics_monthly_frame.pack(fill="both", expand=True)

        self._analytics_weekly_frame = ttk.Frame(weekly_tab)
        self._analytics_weekly_frame.pack(fill="both", expand=True)

        self._analytics_category_frame = ttk.Frame(category_tab)
        self._analytics_category_frame.pack(fill="both", expand=True)

        self._analytics_monthly_frame = ttk.Frame(monthly_tab)
        self._analytics_monthly_frame.pack(fill="both", expand=True)

        self._analytics_weekly_frame = ttk.Frame(weekly_tab)
        self._analytics_weekly_frame.pack(fill="both", expand=True)

        self._refresh_analytics()

    def _refresh_analytics(self) -> None:
        if self._analytics_monthly_frame is None or self._analytics_weekly_frame is None:
            return

        rows = self.store.list_transactions()
        res = build_analytics(rows)

        total_income = float(res.monthly["income"].sum()) if not res.monthly.empty else 0.0
        total_expense = float(res.monthly["expense"].sum()) if not res.monthly.empty else 0.0
        total_net = total_income - total_expense

        self.var_total_income.set(f"Income: {DEFAULT_CURRENCY} {total_income:.2f}")
        self.var_total_expense.set(f"Expense: {DEFAULT_CURRENCY} {total_expense:.2f}")
        self.var_total_net.set(f"Net: {DEFAULT_CURRENCY} {total_net:.2f}")

        # ----- MONTHLY -----
        for child in self._analytics_monthly_frame.winfo_children():
            child.destroy()

        fig_m = Figure(figsize=(8, 4.5), dpi=100)
        ax_m = fig_m.add_subplot(111)

        df_m = res.monthly
        if df_m.empty:
            ax_m.set_title("Monthly Income vs Expense (no data)")
        else:
            x = list(df_m.index)
            ax_m.plot(x, df_m["income"], marker="o", label="Income")
            ax_m.plot(x, df_m["expense"], marker="o", label="Expense")
            ax_m.set_title("Monthly Income vs Expense")
            ax_m.set_xlabel("Month")
            ax_m.set_ylabel("Amount")
            ax_m.grid(True, linestyle="--", alpha=0.4)
            ax_m.legend()
            ax_m.set_xticks(range(len(x)))
            ax_m.set_xticklabels(x, rotation=45, ha="right")

        fig_m.tight_layout()
        canvas_m = FigureCanvasTkAgg(fig_m, master=self._analytics_monthly_frame)
        canvas_m.draw()
        canvas_m.get_tk_widget().pack(fill="both", expand=True)
        self._analytics_canvas_monthly = canvas_m

        # ----- WEEKLY -----
        for child in self._analytics_weekly_frame.winfo_children():
            child.destroy()

        fig_w = Figure(figsize=(8, 4.5), dpi=100)
        ax_w = fig_w.add_subplot(111)

        df_w = res.weekly
        if df_w.empty:
            ax_w.set_title("Weekly Income vs Expense (no data)")
        else:
            xw = list(df_w.index)
            ax_w.plot(xw, df_w["income"], marker="o", label="Income")
            ax_w.plot(xw, df_w["expense"], marker="o", label="Expense")
            ax_w.set_title("Weekly Income vs Expense")
            ax_w.set_xlabel("Week (ISO)")
            ax_w.set_ylabel("Amount")
            ax_w.grid(True, linestyle="--", alpha=0.4)
            ax_w.legend()
            ax_w.set_xticks(range(len(xw)))
            ax_w.set_xticklabels(xw, rotation=45, ha="right")

        fig_w.tight_layout()
        canvas_w = FigureCanvasTkAgg(fig_w, master=self._analytics_weekly_frame)
        canvas_w.draw()
        canvas_w.get_tk_widget().pack(fill="both", expand=True)
        self._analytics_canvas_weekly = canvas_w

        # ----- EXPENSE BY CATEGORY -----
        for child in self._analytics_category_frame.winfo_children():
            child.destroy()

        fig_c = Figure(figsize=(8, 4.5), dpi=100)
        ax_c = fig_c.add_subplot(111)

        df_c = res.category_expense
        if df_c.empty:
            ax_c.set_title("Expense by Category (no data)")
        else:
            ax_c.bar(df_c["category"], df_c["total"])
            ax_c.set_title("Expense by Category")
            ax_c.set_xlabel("Category")
            ax_c.set_ylabel("Total Amount")
            ax_c.grid(True, axis="y", linestyle="--", alpha=0.4)
            ax_c.set_xticks(range(len(df_c)))
            ax_c.set_xticklabels(df_c["category"], rotation=45, ha="right")

        fig_c.tight_layout()
        canvas_c = FigureCanvasTkAgg(fig_c, master=self._analytics_category_frame)
        canvas_c.draw()
        canvas_c.get_tk_widget().pack(fill="both", expand=True)
        self._analytics_canvas_category = canvas_c

    def _refresh_category_options(self) -> None:
        tx_type = self.var_type.get().strip().lower()
        categories = DEFAULT_CATEGORIES.get(tx_type, [])
        self.category_combo["values"] = categories
        if categories:
            # set first category if current is empty or invalid
            if self.var_category.get() not in categories:
                self.var_category.set(categories[0])

    def _refresh_recent_table(self) -> None:
        # Clear existing rows
        for item in self.recent_tree.get_children():
            self.recent_tree.delete(item)

        try:
            rows = self.store.list_transactions()
        except Exception:
            # Table is not critical; show error once if needed
            return

        if not rows:
            return

        # Sort by created_at then date (best-effort), newest first
        def sort_key(r: dict[str, Any]) -> str:
            created = r.get("created_at")
            if created:
                return str(created)
            return str(r.get("date", ""))

        rows_sorted = sorted(rows, key=sort_key, reverse=True)
        recent = rows_sorted[:5]

        for r in recent:
            tx_id = r.get("id", "")
            date = r.get("date", "")
            tx_type = r.get("type", "")
            amount = r.get("amount", "")
            category = r.get("category", "")
            short_desc = r.get("short_description", "")

            self.recent_tree.insert(
                "",
                "end",
                values=(tx_id, date, tx_type, amount, category, short_desc),
            )

    def _maybe_refresh_analytics(self) -> None:
        # Analytics frames exist only after UI is built; refresh only when available.
        try:
            self._refresh_analytics()
        except Exception:
            # Analytics should never break core transaction actions.
            return


    def _validate(self) -> tuple[bool, str]:
        # Validate date
        date_str = self.var_date.get().strip()
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
        except ValueError:
            return False, "Date must be in YYYY-MM-DD format."

        # Validate amount
        amt_str = self.var_amount.get().strip().replace(",", ".")
        if not amt_str:
            return False, "Amount is required."
        try:
            amount = float(amt_str)
        except ValueError:
            return False, "Amount must be a number."
        if amount <= 0:
            return False, "Amount must be greater than 0."

        # Validate short description
        if not self.var_short_desc.get().strip():
            return False, "Short description is required."

        # Validate type/category
        tx_type = self.var_type.get().strip().lower()
        if tx_type not in ("expense", "income"):
            return False, "Type must be 'expense' or 'income'."

        if not self.var_category.get().strip():
            return False, "Category is required."

        return True, ""

    def on_add(self) -> None:
        if self.editing_transaction_id:
            messagebox.showwarning(
                "Editing in progress",
                "You are editing a transaction. Click 'Save Update' or re-open the app to add a new one.",
            )
            return

        ok, msg = self._validate()
        if not ok:
            messagebox.showerror("Validation error", msg)
            return

        now = datetime.now()

        row = {
            "id": str(uuid4()),
            "date": self.var_date.get().strip(),
            "type": self.var_type.get().strip().lower(),
            "amount": float(self.var_amount.get().strip().replace(",", ".")),
            "currency": DEFAULT_CURRENCY,
            "category": self.var_category.get().strip(),
            "payment_method": self.var_payment.get().strip(),
            "short_description": self.var_short_desc.get().strip(),
            "notes": self.var_notes.get().strip() or None,
            "created_at": now.isoformat(timespec="seconds"),
        }

        try:
            self.store.add_transaction(row)
        except Exception as e:
            messagebox.showerror("Save failed", str(e))
            return

        # Clear inputs for fast entry
        self.var_amount.set("")
        self.var_short_desc.set("")
        self.var_notes.set("")
        self._refresh_recent_table()
        self._maybe_refresh_analytics()
        messagebox.showinfo("Saved", "Transaction added to Excel successfully.")

    def on_edit_selected(self) -> None:
        sel = self.recent_tree.selection()
        if not sel:
            messagebox.showwarning("No selection", "Please select a transaction to edit.")
            return

        values = self.recent_tree.item(sel[0], "values")
        if not values or len(values) < 6:
            messagebox.showerror("Edit failed", "Could not read selected transaction.")
            return

        tx_id, date, tx_type, amount, category, short_desc = values

        self.editing_transaction_id = str(tx_id).strip() or None
        if not self.editing_transaction_id:
            messagebox.showerror("Edit failed", "Selected transaction has no ID.")
            return

        # Populate the form fields
        self.var_date.set(str(date))
        self.var_type.set(str(tx_type))
        self.var_amount.set(str(amount))
        self.var_category.set(str(category))
        self.var_short_desc.set(str(short_desc))

        # Notes are not in the recent table. Best-effort: clear for now.
        full = self.store.get_transaction_by_id(self.editing_transaction_id)
        if full:
            self.var_notes.set(str(full.get("notes") or ""))
            pm = full.get("payment_method")
            if pm:
                self.var_payment.set(str(pm))
        else:
            self.var_notes.set("")

        # Update category options after setting type, then ensure category is valid
        self._refresh_category_options()
        if self.var_category.get() != str(category):
            self.var_category.set(str(category))

        self.update_btn.config(state="normal")
        self.cancel_btn.config(state="normal")

    def on_cancel_edit(self) -> None:
        # Exit edit mode
        self.editing_transaction_id = None

        # Disable edit-only buttons
        self.update_btn.config(state="disabled")
        self.cancel_btn.config(state="disabled")

        # Clear inputs (keep date default as today, and reset type/category)
        today = datetime.now().strftime("%Y-%m-%d")
        self.var_date.set(today)
        self.var_type.set("expense")
        self._refresh_category_options()

        self.var_amount.set("")
        self.var_short_desc.set("")
        self.var_notes.set("")

    def on_save_update(self) -> None:
        if not self.editing_transaction_id:
            messagebox.showwarning("Not editing", "Click 'Edit Selected' first.")
            return

        ok, msg = self._validate()
        if not ok:
            messagebox.showerror("Validation error", msg)
            return

        # Build an updated row WITHOUT creating a new id
        updated_row = {
            "id": self.editing_transaction_id,  # keep same id
            "date": self.var_date.get().strip(),
            "type": self.var_type.get().strip().lower(),
            "amount": float(self.var_amount.get().strip().replace(",", ".")),
            "currency": DEFAULT_CURRENCY,
            "category": self.var_category.get().strip(),
            "payment_method": self.var_payment.get().strip(),
            "short_description": self.var_short_desc.get().strip(),
            "notes": self.var_notes.get().strip() or None,
            # keep created_at as-is (we do not change it on edit)
        }

        try:
            self.store.update_transaction(self.editing_transaction_id, updated_row)
        except KeyError as e:
            messagebox.showerror("Update failed", str(e))
            return
        except Exception as e:
            messagebox.showerror("Update failed", f"Unexpected error: {e}")
            return

        # Exit edit mode + clear form
        self.editing_transaction_id = None
        self.update_btn.config(state="disabled")
        self.cancel_btn.config(state="disabled")

        self.var_amount.set("")
        self.var_short_desc.set("")
        self.var_notes.set("")

        self._refresh_recent_table()
        self._maybe_refresh_analytics()
        messagebox.showinfo("Updated", "Transaction updated successfully.")

    def on_delete_selected(self) -> None:
        sel = self.recent_tree.selection()
        if not sel:
            messagebox.showwarning("No selection", "Please select a transaction to delete.")
            return

        values = self.recent_tree.item(sel[0], "values")
        if not values or len(values) < 1:
            messagebox.showerror("Delete failed", "Could not read selected transaction.")
            return

        tx_id = str(values[0]).strip()
        if not tx_id:
            messagebox.showerror("Delete failed", "Selected transaction has no ID.")
            return

        if not messagebox.askyesno("Confirm delete", "Delete the selected transaction?"):
            return

        try:
            self.store.delete_transaction(tx_id)
        except KeyError as e:
            messagebox.showerror("Delete failed", str(e))
            return
        except Exception as e:
            messagebox.showerror("Delete failed", f"Unexpected error: {e}")
            return

        self._refresh_recent_table()
        self._maybe_refresh_analytics()
        messagebox.showinfo("Deleted", "Transaction deleted successfully.")

    def on_type_changed(self, _event: object | None = None) -> None:
        # Refresh category list based on the selected type
        self._refresh_category_options()

        # Ensure currently selected category is valid for the new type
        tx_type = self.var_type.get().strip().lower()
        valid = DEFAULT_CATEGORIES.get(tx_type, [])
        if valid and self.var_category.get() not in valid:
            self.var_category.set(valid[0])

    def on_open_excel(self) -> None:
        # Windows: open file with default program (Excel)
        path = self.store.config.path
        try:
            import os
            os.startfile(path)  # type: ignore[attr-defined]
        except Exception as e:
            messagebox.showerror("Open failed", str(e))


def main() -> None:
    app = ExpenseTrackerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
