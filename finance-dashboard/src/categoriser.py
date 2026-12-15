from __future__ import annotations

import re
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

DEFAULT_RULES = Path(__file__).resolve().parents[1] / "config" / "categories.xlsx"
UNCATEGORISED = "Uncategorised"
FEE_PATTERN = re.compile(r"transaction charge|withdrawal charge", re.IGNORECASE)
PHONE_PATTERN = re.compile(r"(?<!\d)(?:\+?254|0)\d{8,9}(?!\d)")


def load_category_rules(path: str | Path = DEFAULT_RULES) -> pd.DataFrame:
    try:
        rules = pd.read_excel(path)
    except (OSError, ValueError, ImportError) as exc:
        raise ValueError(f"Could not read category rules at {path}: {exc}") from exc
    required = {"Keyword", "Category", "Match type", "Priority"}
    missing = required - set(rules.columns)
    if missing:
        raise ValueError("Category rules are missing columns: " + ", ".join(sorted(missing)))
    rules = rules.dropna(subset=["Keyword", "Category"]).copy()
    rules["Keyword"] = rules["Keyword"].astype(str).str.strip()
    rules["Category"] = rules["Category"].astype(str).str.strip()
    rules["Match type"] = rules["Match type"].fillna("contains").astype(str).str.strip().str.lower()
    invalid = ~rules["Match type"].isin(["contains", "starts with"])
    if invalid.any():
        raise ValueError("Match type must be 'contains' or 'starts with'.")
    rules["Priority"] = pd.to_numeric(rules["Priority"], errors="coerce").fillna(0)
    return rules.sort_values("Priority", ascending=False, kind="stable").reset_index(drop=True)


def _merchant_keyword(description: object) -> str:
    text = str(description or "").strip()
    if re.search(r"send money|customer transfer", text, re.I):
        return "Customer Transfer" if re.search(r"customer transfer", text, re.I) else "Send Money"
    text = PHONE_PATTERN.sub("", text)
    text = re.sub(r"\b(?:Q[A-Z0-9]{7,}|KES\s*[\d,.]+)\b", "", text, flags=re.I)
    text = re.sub(r"^(?:buy goods|merchant payment|pay bill|customer transfer)\s*[-:]?\s*", "", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip(" -:;,.\t")
    return text[:80]


def _match(description: object, rules: pd.DataFrame) -> tuple[str, str]:
    text = str(description or "").casefold()
    for _, rule in rules.iterrows():
        keyword = str(rule["Keyword"]).strip()
        lowered = keyword.casefold()
        if not lowered:
            continue
        matched = text.startswith(lowered) if str(rule["Match type"]).casefold() == "starts with" else lowered in text
        if matched:
            return str(rule["Category"]), keyword
    return UNCATEGORISED, ""


def categorise_transactions(transactions: pd.DataFrame, rules_path: str | Path = DEFAULT_RULES) -> pd.DataFrame:
    rules = load_category_rules(rules_path)
    result = transactions.copy().reset_index(drop=True)
    categories, subcategories = [], []
    for description in result.get("Description", pd.Series("", index=result.index)):
        category, keyword = _match(description, rules)
        categories.append(category)
        subcategories.append(keyword or _merchant_keyword(description))
    result["Category"] = categories
    result["Subcategory"] = subcategories
    result["Merchant_Keyword"] = result.get("Description", pd.Series("", index=result.index)).map(_merchant_keyword)
    result["Is_Fee"] = result.get("Description", pd.Series("", index=result.index)).astype(str).str.contains(FEE_PATTERN)
    result["Fee_For_Row"] = pd.Series([pd.NA] * len(result), dtype="object")
    result["Linked_Fee_Amount"] = 0.0
    previous_transaction = None
    for index, row in result.iterrows():
        if bool(row["Is_Fee"]):
            if previous_transaction is not None:
                result.at[index, "Fee_For_Row"] = previous_transaction
                result.at[previous_transaction, "Linked_Fee_Amount"] += float(row.get("Amount_Out", 0) or 0)
        else:
            previous_transaction = index
    return result


def save_review_categories(review_rows: pd.DataFrame, rules_path: str | Path = DEFAULT_RULES) -> int:
    """Remember user-entered Review categories using the safe merchant keyword column."""
    path = Path(rules_path)
    updates = []
    if "Category" not in review_rows.columns:
        return 0
    for row in review_rows.to_dict("records"):
        category = str(row.get("Category", "")).strip()
        keyword = str(row.get("Merchant_Keyword", "")).strip()
        if not category or category.casefold() == UNCATEGORISED.casefold() or not keyword:
            continue
        if PHONE_PATTERN.search(keyword):
            keyword = PHONE_PATTERN.sub("", keyword).strip()
        if keyword:
            updates.append((keyword, category))
    if not updates:
        return 0
    workbook = load_workbook(path)
    sheet = workbook["Categories"] if "Categories" in workbook.sheetnames else workbook.active
    headers = {str(cell.value).strip(): cell.column for cell in sheet[1] if cell.value is not None}
    required = ["Keyword", "Category", "Match type", "Priority"]
    if any(name not in headers for name in required):
        raise ValueError("Category workbook must have Keyword, Category, Match type, and Priority columns.")
    existing = {(str(sheet.cell(r, headers["Keyword"]).value or "").casefold(),
                  str(sheet.cell(r, headers["Category"]).value or "").casefold())
                for r in range(2, sheet.max_row + 1)}
    priorities = [pd.to_numeric(sheet.cell(r, headers["Priority"]).value, errors="coerce")
                  for r in range(2, sheet.max_row + 1)]
    next_priority = max([float(value) for value in priorities if pd.notna(value)] or [0]) + 1
    added = 0
    for keyword, category in updates:
        key = (keyword.casefold(), category.casefold())
        if key in existing:
            continue
        new_row = sheet.max_row + 1
        sheet.cell(new_row, headers["Keyword"], keyword)
        sheet.cell(new_row, headers["Category"], category)
        sheet.cell(new_row, headers["Match type"], "contains")
        sheet.cell(new_row, headers["Priority"], next_priority)
        next_priority += 1
        existing.add(key)
        added += 1
    if added:
        workbook.save(path)
    return added
