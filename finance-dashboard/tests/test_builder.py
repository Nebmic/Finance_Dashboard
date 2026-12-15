import pandas as pd
from openpyxl import load_workbook
from src.builder import build_workbook


def sample_transactions():
    return pd.DataFrame([
        {"Date": pd.Timestamp("2026-01-05"), "Time": "10:00", "Description": "Salary", "Amount_In": 50000.0,
         "Amount_Out": 0.0, "Balance": 50000.0, "Source": "mpesa", "Receipt": "ABC123", "Status": "COMPLETED",
         "Category": "Income", "Subcategory": "Salary", "Merchant_Keyword": "Salary", "Is_Fee": False,
         "Fee_For_Row": None, "Linked_Fee_Amount": 0.0},
        {"Date": pd.Timestamp("2026-01-06"), "Time": "11:00", "Description": "Naivas", "Amount_In": 0.0,
         "Amount_Out": 2400.0, "Balance": 47600.0, "Source": "mpesa", "Receipt": "ABC124", "Status": "COMPLETED",
         "Category": "Groceries", "Subcategory": "Naivas", "Merchant_Keyword": "Naivas", "Is_Fee": False,
         "Fee_For_Row": None, "Linked_Fee_Amount": 0.0},
    ])


def test_workbook_has_requested_sheets_and_transaction_totals(tmp_path):
    output = tmp_path / "finance_dashboard.xlsx"
    build_workbook(sample_transactions(), pd.DataFrame(), output, tmp_path / "backups")
    workbook = load_workbook(output, data_only=False)
    assert workbook.sheetnames[:6] == ["Transactions", "Monthly Summary", "By Category", "Budget", "Charts", "Review"]
    rows = list(workbook["Transactions"].iter_rows(min_row=2, values_only=True))
    headers = [cell.value for cell in workbook["Transactions"][1]]
    assert sum(row[headers.index("Amount_In")] for row in rows) == 50000.0
    assert sum(row[headers.index("Amount_Out")] for row in rows) == 2400.0
    assert workbook["Monthly Summary"]["B2"].value.startswith("=SUMIFS")
    assert len(workbook["Charts"]._charts) >= 1


def test_existing_workbook_is_backed_up_before_rebuild(tmp_path):
    output = tmp_path / "finance_dashboard.xlsx"
    backups = tmp_path / "backups"
    build_workbook(sample_transactions(), pd.DataFrame(), output, backups)
    build_workbook(sample_transactions(), pd.DataFrame(), output, backups)
    assert len(list(backups.glob("finance_dashboard_*.xlsx"))) == 1
