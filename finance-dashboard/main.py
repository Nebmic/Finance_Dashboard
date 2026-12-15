from __future__ import annotations

import argparse
from pathlib import Path
import pandas as pd
from src.parsers.mpesa_pdf import parse_mpesa_pdf
from src.parsers.mpesa_csv import parse_mpesa_spreadsheet
from src.parsers.bank_csv import parse_bank_csv
from src.categoriser import categorise_transactions, save_review_categories, UNCATEGORISED, load_category_rules
from src.builder import build_workbook, read_review_categories, OUTPUT_PATH
from src.budget import add_loan_fee_amount, load_monthly_budgets

BASE_DIR = Path(__file__).resolve().parent
RULES_PATH = BASE_DIR / "config" / "categories.xlsx"
REVIEW_PATH = BASE_DIR / "output" / "Review.csv"


def _parse(path: Path):
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return parse_mpesa_pdf(path)
    if suffix == ".xlsx":
        return parse_mpesa_spreadsheet(path)
    if suffix == ".csv":
        columns = {str(c).strip().lower() for c in pd.read_csv(path, nrows=0).columns}
        if "posting date" in columns or "narrative" in columns:
            return parse_bank_csv(path)
        return parse_mpesa_spreadsheet(path)
    raise ValueError("Supported inputs are .pdf, .xlsx, and .csv")


def main():
    parser = argparse.ArgumentParser(description="Parse, categorise, and build a local finance dashboard.")
    parser.add_argument("statement", help="Path to a PDF, XLSX, or CSV statement")
    args = parser.parse_args()
    path = Path(args.statement)
    if not path.is_absolute():
        path = (Path.cwd() / path).resolve()
    if not path.is_file():
        parser.error(f"File not found: {path}")
    try:
        old_review = read_review_categories(OUTPUT_PATH)
        if not old_review.empty:
            added = save_review_categories(old_review, RULES_PATH)
            if added:
                print(f"Saved {added} new category rule(s) from the workbook Review sheet.")
        # Continue to accept the Stage 2 CSV review while migrating to the workbook.
        if REVIEW_PATH.is_file():
            csv_review = pd.read_csv(REVIEW_PATH).fillna("")
            added = save_review_categories(csv_review, RULES_PATH)
            if added:
                print(f"Saved {added} new category rule(s) from Review.csv.")
        transactions, excluded = _parse(path)
        if transactions.empty:
            raise ValueError("The statement has no completed transactions.")
        categorised = categorise_transactions(transactions, RULES_PATH)
        categorised = add_loan_fee_amount(categorised)
        review = categorised[categorised["Category"] == UNCATEGORISED].copy()
        rules = load_category_rules(RULES_PATH)
        category_options = sorted(set(rules["Category"].astype(str)))
        output = build_workbook(categorised, review, OUTPUT_PATH, BASE_DIR / "backups", category_options, load_monthly_budgets(BASE_DIR / "config" / "settings.yaml"))
        # Keep a CSV copy available for users who prefer editing CSV in Excel.
        REVIEW_PATH.parent.mkdir(parents=True, exist_ok=True)
        review.to_csv(REVIEW_PATH, index=False)
        dates = pd.to_datetime(categorised["Date"])
        print(f"Completed row count: {len(categorised)}")
        print(f"Date range: {dates.min().date()} to {dates.max().date()}")
        print(f"Total in: KES {categorised['Amount_In'].sum():,.2f}")
        print(f"Total out: KES {categorised['Amount_Out'].sum():,.2f}")
        print(f"Failed rows excluded: {excluded['FAILED']}; reversed rows excluded: {excluded['REVERSED']}")
        print(f"Uncategorised rows to review: {len(review)}")
        print(f"Linked fee total: KES {categorised['Linked_Fee_Amount'].sum():,.2f}")
        print(f"Workbook created: {output}")
    except PermissionError as exc:
        raise SystemExit(str(exc)) from None
    except (ValueError, OSError) as exc:
        raise SystemExit(f"Could not process statement: {exc}") from None


if __name__ == "__main__":
    main()
