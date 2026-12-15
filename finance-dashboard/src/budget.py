from __future__ import annotations

from pathlib import Path
import re
import pandas as pd
import yaml

BASE_DIR = Path(__file__).resolve().parents[1]
SETTINGS_PATH = BASE_DIR / "config" / "settings.yaml"


def load_monthly_budgets(path: str | Path = SETTINGS_PATH) -> dict[str, float]:
    try:
        settings = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as exc:
        raise ValueError(f"Could not read settings file {path}: {exc}") from exc
    budgets = settings.get("monthly_budgets", {})
    if budgets is None:
        return {}
    if not isinstance(budgets, dict):
        raise ValueError("monthly_budgets in settings.yaml must be a category-to-limit mapping.")
    result = {}
    for category, value in budgets.items():
        try:
            limit = float(value)
        except (TypeError, ValueError) as exc:
            raise ValueError(f"Budget limit for {category!r} must be a number.") from exc
        if limit < 0:
            raise ValueError(f"Budget limit for {category!r} cannot be negative.")
        result[str(category)] = limit
    return result


def add_loan_fee_amount(transactions: pd.DataFrame) -> pd.DataFrame:
    """Mark explicit loan fees and fees linked to Fuliza or loan repayments."""
    result = transactions.copy().reset_index(drop=True)
    fee_amounts = [0.0] * len(result)
    for index, row in result.iterrows():
        description = str(row.get("Description", ""))
        lowered = description.casefold()
        amount_out = pd.to_numeric(row.get("Amount_Out", 0), errors="coerce")
        amount_out = 0.0 if pd.isna(amount_out) else float(amount_out)
        is_fee = bool(row.get("Is_Fee", False))
        explicit_loan_fee = ("fuliza" in lowered or "loan" in lowered) and any(word in lowered for word in ("fee", "charge", "interest"))
        if explicit_loan_fee:
            fee_amounts[index] = amount_out
            continue
        if not is_fee:
            continue
        linked_row = row.get("Fee_For_Row")
        if pd.isna(linked_row):
            continue
        try:
            parent_index = int(linked_row)
        except (TypeError, ValueError):
            continue
        if not 0 <= parent_index < len(result):
            continue
        parent = result.iloc[parent_index]
        parent_description = str(parent.get("Description", "")).casefold()
        parent_category = str(parent.get("Category", "")).casefold()
        if "fuliza" in parent_description or "loan" in parent_description or "loan" in parent_category or "fuliza" in parent_category:
            fee_amounts[index] = amount_out
    result["Loan_Fee_Amount"] = fee_amounts
    return result
