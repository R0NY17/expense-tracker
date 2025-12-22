from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, date
from typing import Any, Dict, Iterable, List, Tuple

import pandas as pd


@dataclass(frozen=True)
class AnalyticsResult:
    monthly: pd.DataFrame
    weekly: pd.DataFrame
    category_expense: pd.DataFrame
    category_income: pd.DataFrame


def _parse_date(value: Any) -> date:
    # Expect YYYY-MM-DD, but keep error readable
    if value is None:
        raise ValueError("Transaction date is missing")
    s = str(value).strip()
    return datetime.strptime(s, "%Y-%m-%d").date()


def _parse_amount(value: Any) -> float:
    if value is None or str(value).strip() == "":
        raise ValueError("Transaction amount is missing")
    s = str(value).strip().replace(",", ".")
    return float(s)


def build_analytics(rows: Iterable[Dict[str, Any]]) -> AnalyticsResult:
    """
    Build analytics tables from raw transaction dicts returned by ExcelStore.list_transactions().

    Returns DataFrames:
      - monthly: index = month (YYYY-MM), columns = income, expense, net
      - weekly:  index = ISO week label (YYYY-Www), columns = income, expense, net
      - category_expense: columns = category, total
      - category_income:  columns = category, total
    """
    normalized: List[Dict[str, Any]] = []
    for r in rows:
        tx_type = str(r.get("type", "")).strip().lower()
        if tx_type not in ("income", "expense"):
            # skip invalid rows rather than crashing
            continue

        dt = _parse_date(r.get("date"))
        amt = _parse_amount(r.get("amount"))
        cat = str(r.get("category", "")).strip() or "Uncategorized"

        normalized.append(
            {
                "date": dt,
                "type": tx_type,
                "amount": amt,
                "category": cat,
            }
        )

    df = pd.DataFrame(normalized)
    if df.empty:
        # Return empty but well-shaped tables
        empty_ie = pd.DataFrame(columns=["income", "expense", "net"])
        empty_cat = pd.DataFrame(columns=["category", "total"])
        return AnalyticsResult(
            monthly=empty_ie,
            weekly=empty_ie,
            category_expense=empty_cat,
            category_income=empty_cat,
        )

    # Monthly (YYYY-MM)
    df["month"] = df["date"].apply(lambda d: f"{d.year:04d}-{d.month:02d}")
    monthly_pivot = (
        df.pivot_table(index="month", columns="type", values="amount", aggfunc="sum", fill_value=0.0)
        .rename_axis(None, axis=1)
        .sort_index()
    )
    for col in ("income", "expense"):
        if col not in monthly_pivot.columns:
            monthly_pivot[col] = 0.0
    monthly_pivot = monthly_pivot[["income", "expense"]]
    monthly_pivot["net"] = monthly_pivot["income"] - monthly_pivot["expense"]

    # Weekly (ISO week: YYYY-Www)
    def iso_week_label(d: date) -> str:
        iso_year, iso_week, _ = d.isocalendar()
        return f"{iso_year:04d}-W{iso_week:02d}"

    df["week"] = df["date"].apply(iso_week_label)
    weekly_pivot = (
        df.pivot_table(index="week", columns="type", values="amount", aggfunc="sum", fill_value=0.0)
        .rename_axis(None, axis=1)
        .sort_index()
    )
    for col in ("income", "expense"):
        if col not in weekly_pivot.columns:
            weekly_pivot[col] = 0.0
    weekly_pivot = weekly_pivot[["income", "expense"]]
    weekly_pivot["net"] = weekly_pivot["income"] - weekly_pivot["expense"]

    # Category totals (separate for expense/income)
    cat_exp = (
        df[df["type"] == "expense"]
        .groupby("category", as_index=False)["amount"]
        .sum()
        .rename(columns={"amount": "total"})
        .sort_values("total", ascending=False)
        .reset_index(drop=True)
    )
    cat_inc = (
        df[df["type"] == "income"]
        .groupby("category", as_index=False)["amount"]
        .sum()
        .rename(columns={"amount": "total"})
        .sort_values("total", ascending=False)
        .reset_index(drop=True)
    )

    return AnalyticsResult(
        monthly=monthly_pivot,
        weekly=weekly_pivot,
        category_expense=cat_exp,
        category_income=cat_inc,
    )
