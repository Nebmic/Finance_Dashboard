from __future__ import annotations

from datetime import datetime
import pandas as pd


def months_in(transactions: pd.DataFrame) -> list[datetime]:
    if transactions.empty:
        return []
    dates = pd.to_datetime(transactions["Date"], errors="coerce").dropna()
    unique = sorted({(int(value.year), int(value.month)) for value in dates})
    return [datetime(year, month, 1) for year, month in unique]


def category_names(transactions: pd.DataFrame) -> list[str]:
    if "Category" not in transactions or transactions.empty:
        return []
    return sorted(str(value) for value in transactions["Category"].dropna().unique())


def top_merchants(transactions: pd.DataFrame, limit: int = 10) -> list[tuple[str, float]]:
    if transactions.empty:
        return []
    spending = transactions.copy()
    spending["Amount_Out"] = pd.to_numeric(spending["Amount_Out"], errors="coerce").fillna(0)
    spending = spending[spending["Amount_Out"] > 0]
    key_column = "Merchant_Keyword" if "Merchant_Keyword" in spending else "Description"
    return [(str(name), float(amount)) for name, amount in
            spending.groupby(key_column)["Amount_Out"].sum().sort_values(ascending=False).head(limit).items()]
