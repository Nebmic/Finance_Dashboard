from pathlib import Path
import pandas as pd
from .common import COLUMNS, parse_date, parse_money


def parse_bank_csv(path: str | Path) -> tuple[pd.DataFrame, dict[str, int]]:
    try:
        raw = pd.read_csv(path)
    except Exception as exc:
        raise ValueError(f"Could not read bank CSV: {exc}") from exc
    lookup = {str(c).strip().lower(): c for c in raw.columns}
    def col(*names):
        return next((lookup[n] for n in names if n in lookup), None)
    date_c, desc_c = col("posting date", "date", "transaction date"), col("narrative", "description", "details")
    debit_c, credit_c = col("debit", "withdrawn", "amount out"), col("credit", "paid in", "amount in")
    balance_c = col("running balance", "balance")
    if not date_c or not desc_c or not debit_c or not credit_c:
        raise ValueError("Bank CSV needs date, description/narrative, debit, and credit columns.")
    records = []
    for _, row in raw.iterrows():
        stamp = parse_date(row[date_c])
        records.append({"Date": stamp.date(), "Time": stamp.strftime("%H:%M:%S") if stamp.time().isoformat() != "00:00:00" else "",
                        "Description": str(row[desc_c]), "Amount_In": parse_money(row[credit_c]),
                        "Amount_Out": parse_money(row[debit_c]), "Balance": parse_money(row[balance_c]) if balance_c else 0.0,
                        "Source": "bank", "Receipt": "", "Status": "COMPLETED"})
    return pd.DataFrame(records, columns=COLUMNS), {"FAILED": 0, "REVERSED": 0}
