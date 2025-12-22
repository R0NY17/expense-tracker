from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Any, Dict, List

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

from expense_tracker.analytics.aggregations import build_analytics
from expense_tracker.storage.excel_store import ExcelStore


class AnalyticsWindow(tk.Toplevel):
    def __init__(self, master: tk.Misc, store: ExcelStore) -> None:
        super().__init__(master)
        self.title("Analytics")
        self.geometry("900x600")

        self._store = store

        container = ttk.Frame(self, padding=10)
        container.pack(fill="both", expand=True)

        # Top controls row (keep minimal for now)
        controls = ttk.Frame(container)
        controls.pack(fill="x")

        refresh_btn = ttk.Button(controls, text="Refresh", command=self._refresh)
        refresh_btn.pack(side="left")

        # Chart area
        self._chart_frame = ttk.Frame(container)
        self._chart_frame.pack(fill="both", expand=True, pady=(10, 0))

        self._canvas: FigureCanvasTkAgg | None = None

        self._refresh()

    def _refresh(self) -> None:
        rows = self._store.list_transactions()
        res = build_analytics(rows)

        # Clear old chart
        for child in self._chart_frame.winfo_children():
            child.destroy()

        fig = Figure(figsize=(8, 4.5), dpi=100)
        ax = fig.add_subplot(111)

        df = res.monthly
        if df.empty:
            ax.set_title("Monthly Income vs Expense (no data)")
        else:
            # Use index (YYYY-MM) on x-axis
            x = list(df.index)
            ax.plot(x, df["income"], marker="o", label="Income")
            ax.plot(x, df["expense"], marker="o", label="Expense")
            ax.set_title("Monthly Income vs Expense")
            ax.set_xlabel("Month")
            ax.set_ylabel("Amount")
            ax.grid(True, linestyle="--", alpha=0.4)
            ax.legend()

            # rotate x labels
            ax.set_xticks(range(len(x)))
            ax.set_xticklabels(x, rotation=45, ha="right")

        fig.tight_layout()

        self._canvas = FigureCanvasTkAgg(fig, master=self._chart_frame)
        self._canvas.draw()
        self._canvas.get_tk_widget().pack(fill="both", expand=True)
