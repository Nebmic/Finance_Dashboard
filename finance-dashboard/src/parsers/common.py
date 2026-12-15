from __future__ import annotations

import re
from datetime import datetime
from dateutil import parser as date_parser
import pandas as pd

COLUMNS = ["Date", "Time", "Description", "Amount_In", "Amount_Out", "Balance", "Source", "Receipt", "Status"]


def parse_money(value) -> float:
    if value is None or pd.isna(value):
        return 0.0
    raw = str(value).strip().replace(",", "").replace("KES", "").replace("KSh", "")
    if not raw or raw in {"-", "—", "–"}:
        return 0.0
    raw = re.sub(r"[^0-9.()-]", "", raw)
    negative = raw.startswith("(") and raw.endswith(")")
    raw = raw.strip("()")
    try:
        amount = float(raw)
    except ValueError as exc:
        raise ValueError(f"Unrecognised amount: {value!r}") from exc
    return -amount if negative else amount


def parse_date(value) -> datetime:
    try:
        return pd.Timestamp(date_parser.parse(str(value), dayfirst=True)).to_pydatetime()
    except (ValueError, TypeError, OverflowError) as exc:
        raise ValueError(f"Unknown date format: {value!r}") from exc


def clean_table(rows, source: str) -> pd.DataFrame:
    """Map common M-Pesa table rows to the shared transaction shape."""
    records = []
    for row in rows:
        cells = [str(cell).strip() if cell is not None else "" for cell in row]
        cells += [""] * max(0, 7 - len(cells))
        receipt, completion, details, status, paid_in, withdrawn, balance = cells[:7]
        if not any(cells) or receipt.lower().replace(" ", "") in {"receiptno", "receipt", "receiptnumber"}:
            continue
        if completion.lower() in {"completion time", "date", "transaction date"}:
            continue
        status_clean = status.strip().upper() or "COMPLETED"
        try:
            stamp = parse_date(completion)
        except ValueError:
            # Skip page furniture and malformed non-transaction rows.
            continue
        records.append({"Date": stamp.date(), "Time": stamp.strftime("%H:%M:%S"), "Description": details,
                        "Amount_In": parse_money(paid_in), "Amount_Out": parse_money(withdrawn),
                        "Balance": parse_money(balance), "Source": source, "Receipt": receipt,
                        "Status": status_clean})
    return pd.DataFrame(records, columns=COLUMNS)


def completed_only(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    statuses = df["Status"].astype(str).str.upper().str.strip()
    counts = {name: int(statuses.str.contains(name, na=False).sum()) for name in ("FAILED", "REVERSED")}
    good = statuses.isin(["COMPLETED", "COMPLETE", "SUCCESS", "SUCCESSFUL"])
    return df.loc[good].reset_index(drop=True), counts
