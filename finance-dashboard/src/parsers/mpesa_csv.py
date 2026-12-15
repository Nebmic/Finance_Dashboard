from pathlib import Path
import pandas as pd
from .common import clean_table, completed_only


def parse_mpesa_spreadsheet(path: str | Path):
    try:
        raw = pd.read_excel(path, header=None) if str(path).lower().endswith(".xlsx") else pd.read_csv(path, header=None)
    except Exception as exc:
        raise ValueError(f"Could not read the M-Pesa spreadsheet/CSV: {exc}") from exc
    rows = raw.fillna("").values.tolist()
    if rows and any("receipt" in str(cell).lower() for cell in rows[0]):
        rows = rows[1:]
    all_rows = clean_table(rows, "mpesa")
    if all_rows.empty:
        raise ValueError("No M-Pesa transactions found. Confirm the export has the expected columns.")
    return completed_only(all_rows)
