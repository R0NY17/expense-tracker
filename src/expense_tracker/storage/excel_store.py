# src/expense_tracker/storage/excel_store.py

from __future__ import annotations

import pandas as pd

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from expense_tracker.core.schema import (
    CATEGORIES_SHEET,
    DEFAULT_CATEGORIES,
    DEFAULT_CURRENCY,
    TRANSACTIONS_SHEET,
    TRANSACTION_COLUMNS,
)


@dataclass(frozen=True)
class ExcelStoreConfig:
    path: Path = Path("data/expenses.xlsx")


class ExcelStore:
    """
    Excel-backed storage for transactions.
    - Creates the workbook if missing
    - Ensures required sheets and headers exist
    """

    def __init__(self, config: Optional[ExcelStoreConfig] = None) -> None:
        self.config = config or ExcelStoreConfig()

    def ensure_ready(self) -> None:
        """Create workbook + required sheets/headers if they don't exist."""
        self.config.path.parent.mkdir(parents=True, exist_ok=True)

        if not self.config.path.exists():
            wb = Workbook()
            # Default sheet created by openpyxl; replace it with our structure
            default_sheet = wb.active
            wb.remove(default_sheet)

            self._create_transactions_sheet(wb)
            self._create_categories_sheet(wb)

            wb.save(self.config.path)
            return

        # If file exists, ensure sheets/headers exist
        wb = load_workbook(self.config.path)

        if TRANSACTIONS_SHEET not in wb.sheetnames:
            self._create_transactions_sheet(wb)
        else:
            self._ensure_transactions_headers(wb[TRANSACTIONS_SHEET])

        if CATEGORIES_SHEET not in wb.sheetnames:
            self._create_categories_sheet(wb)

        wb.save(self.config.path)

    def add_transaction(self, row: Dict[str, object]) -> None:
        """
        Append a transaction row.
        Expects keys matching TRANSACTION_COLUMNS.
        """
        self.ensure_ready()
        wb = load_workbook(self.config.path)
        ws = wb[TRANSACTIONS_SHEET]

        values = [row.get(col, "") for col in TRANSACTION_COLUMNS]
        ws.append(values)

        wb.save(self.config.path)

    def list_transactions(self) -> List[Dict[str, object]]:
        """Read all transactions into list of dicts."""
        self.ensure_ready()
        wb = load_workbook(self.config.path)
        ws = wb[TRANSACTIONS_SHEET]

        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []

        header = list(rows[0])
        data_rows = rows[1:]

        result: List[Dict[str, object]] = []
        for r in data_rows:
            item = {header[i]: r[i] for i in range(len(header))}
            result.append(item)

        return result
    
    def get_transaction_by_id(self, transaction_id: str) -> Optional[Dict[str, object]]:
        rows = self.list_transactions()
        tid = str(transaction_id)
        for r in rows:
            if str(r.get("id", "")) == tid:
                return r
        return None


    # ---------- internal helpers ----------

    def _create_transactions_sheet(self, wb: Workbook) -> None:
        ws = wb.create_sheet(TRANSACTIONS_SHEET)
        ws.append(TRANSACTION_COLUMNS)

        # Optional: freeze header row
        ws.freeze_panes = "A2"

    def _ensure_transactions_headers(self, ws: Worksheet) -> None:
        existing = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        if existing != TRANSACTION_COLUMNS:
            # If headers are wrong, we won't auto-migrate silently.
            # We'll raise so user can fix manually rather than corrupting data.
            raise ValueError(
                f"Unexpected headers in '{TRANSACTIONS_SHEET}'. "
                f"Expected {TRANSACTION_COLUMNS} but found {existing}"
            )

    def _create_categories_sheet(self, wb: Workbook) -> None:
        ws = wb.create_sheet(CATEGORIES_SHEET)
        ws.append(["type", "category"])
        ws.freeze_panes = "A2"

        for t, cats in DEFAULT_CATEGORIES.items():
            for c in cats:
                ws.append([t, c])

    def _load_df(self) -> pd.DataFrame:
        self.ensure_ready()
        df = pd.read_excel(self.config.path, sheet_name=TRANSACTIONS_SHEET, dtype=str)

        # Ensure expected headers exist (and correct order)
        missing = [c for c in TRANSACTION_COLUMNS if c not in df.columns]
        if missing:
            raise ValueError(f"Missing columns in '{TRANSACTIONS_SHEET}': {missing}")

        # Normalize id to string for stable comparison
        df["id"] = df["id"].astype(str)

        return df

    def _save_df(self, df: pd.DataFrame) -> None:
        # Keep only expected columns + order
        df = df[TRANSACTION_COLUMNS].copy()

        # Overwrite only the transactions sheet
        with pd.ExcelWriter(
            self.config.path,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace",
        ) as writer:
            df.to_excel(writer, sheet_name=TRANSACTIONS_SHEET, index=False)


    def delete_transaction(self, transaction_id: str) -> None:
        df = self._load_df()
        if df.empty:
            raise KeyError(f"Transaction not found: {transaction_id}")

        before = len(df)
        df = df[df["id"] != str(transaction_id)].copy()
        after = len(df)

        if before == after:
            raise KeyError(f"Transaction not found: {transaction_id}")

        self._save_df(df)


    def update_transaction(self, transaction_id: str, updated_row: Dict[str, object]) -> None:
        df = self._load_df()
        if df.empty:
            raise KeyError(f"Transaction not found: {transaction_id}")

        mask = df["id"] == str(transaction_id)
        if not mask.any():
            raise KeyError(f"Transaction not found: {transaction_id}")

        # Keep same id; update remaining fields
        for col in TRANSACTION_COLUMNS:
            if col == "id":
                continue
            if col in updated_row:
                df.loc[mask, col] = str(updated_row[col])

        self._save_df(df)

