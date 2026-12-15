import pandas as pd
from src.budget import add_loan_fee_amount, load_monthly_budgets
from src.builder import build_workbook
from openpyxl import load_workbook


def test_linked_fee_for_fuliza_is_counted(tmp_path):
    tx = pd.DataFrame([
        {"Date": pd.Timestamp("2026-01-05"), "Description": "Fuliza repayment", "Category": "Loans & Fuliza", "Amount_Out": 1000, "Is_Fee": False, "Fee_For_Row": None},
        {"Date": pd.Timestamp("2026-01-05"), "Description": "Transaction Charge", "Category": "Fees & Charges", "Amount_Out": 25, "Is_Fee": True, "Fee_For_Row": 0},
    ])
    result = add_loan_fee_amount(tx)
    assert result["Loan_Fee_Amount"].tolist() == [0.0, 25.0]


def test_budget_limits_load_from_yaml(tmp_path):
    settings = tmp_path / "settings.yaml"
    settings.write_text("monthly_budgets:\n  Groceries: 25000\n  Transport: 8000\n", encoding="utf-8")
    assert load_monthly_budgets(settings) == {"Groceries": 25000.0, "Transport": 8000.0}


def test_budget_sheet_has_formulas_and_loan_fee_section(tmp_path):
    tx = pd.DataFrame([
        {"Date": pd.Timestamp("2026-01-05"), "Time": "10:00", "Description": "Naivas", "Amount_In": 0.0, "Amount_Out": 2400.0,
         "Balance": 47600.0, "Source": "mpesa", "Receipt": "ABC", "Status": "COMPLETED", "Category": "Groceries",
         "Subcategory": "Naivas", "Merchant_Keyword": "Naivas", "Is_Fee": False, "Fee_For_Row": None,
         "Linked_Fee_Amount": 0.0, "Loan_Fee_Amount": 0.0},
    ])
    output = tmp_path / "dashboard.xlsx"
    build_workbook(tx, pd.DataFrame(), output, tmp_path / "backups", budgets={"Groceries": 2000})
    budget = load_workbook(output, data_only=False)["Budget"]
    assert budget["D2"].value.startswith("=SUMIFS")
    assert budget["F2"].value.startswith("=IF")
    assert budget["A5"].value == "Fuliza / Loan Fee Tracking"
    assert budget.conditional_formatting
