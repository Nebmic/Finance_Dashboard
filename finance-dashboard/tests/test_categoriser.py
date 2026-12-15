import pandas as pd
from src.categoriser import categorise_transactions


def test_higher_priority_rule_wins(tmp_path):
    rules = tmp_path / "rules.xlsx"
    pd.DataFrame([
        {"Keyword": "Pay Bill", "Category": "Bills", "Match type": "contains", "Priority": 1},
        {"Keyword": "KPLC", "Category": "Electricity", "Match type": "contains", "Priority": 5},
    ]).to_excel(rules, index=False)
    tx = pd.DataFrame([{"Description": "Pay Bill - KPLC Prepaid", "Amount_Out": 150.0}])
    result = categorise_transactions(tx, rules)
    assert result.loc[0, "Category"] == "Electricity"
    assert result.loc[0, "Subcategory"] == "KPLC"


def test_fee_is_linked_to_previous_transaction(tmp_path):
    rules = tmp_path / "rules.xlsx"
    pd.DataFrame([
        {"Keyword": "Transaction Charge", "Category": "Fees & Charges", "Match type": "contains", "Priority": 10},
    ]).to_excel(rules, index=False)
    tx = pd.DataFrame([
        {"Description": "Send Money to Sample Person", "Amount_Out": 500.0},
        {"Description": "Transaction Charge", "Amount_Out": 15.0},
    ])
    result = categorise_transactions(tx, rules)
    assert bool(result.loc[1, "Is_Fee"])
    assert result.loc[1, "Fee_For_Row"] == 0
    assert result.loc[0, "Linked_Fee_Amount"] == 15.0
