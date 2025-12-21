# src/expense_tracker/storage/excel_store.py

from __future__ import annotations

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
