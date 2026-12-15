from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
import pandas as pd
import streamlit as st

from src.parsers.mpesa_pdf import parse_mpesa_pdf
from src.parsers.mpesa_csv import parse_mpesa_spreadsheet
from src.parsers.bank_csv import parse_bank_csv
from src.categoriser import categorise_transactions, save_review_categories, UNCATEGORISED, load_category_rules
from src.builder import build_workbook, read_review_categories, OUTPUT_PATH
from src.budget import add_loan_fee_amount, load_monthly_budgets

BASE_DIR = Path(__file__).resolve().parent
RULES_PATH = BASE_DIR / "config" / "categories.xlsx"
REVIEW_PATH = BASE_DIR / "output" / "Review.csv"
WORKBOOK_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Personal Finance Dashboard (KES)", layout="wide")

if st.session_state.pop("_clear_pdf_password", False):
    st.session_state["mpesa_pdf_password"] = ""

st.title("Personal Finance Dashboard (KES)", icon=":material/account_balance_wallet:")
st.caption("Statements are processed on this computer. Temporary upload files are deleted after parsing; the password is never saved to a file.")
last_error = st.session_state.pop("finance_error", None)
if last_error:
    st.error(last_error)

uploaded = st.file_uploader("Choose an M-Pesa or bank statement", type=["pdf", "xlsx", "csv"], max_upload_size=50)
password = None
if uploaded is not None and Path(uploaded.name).suffix.lower() == ".pdf":
    password = st.text_input("M-Pesa PDF password", type="password", key="mpesa_pdf_password")

if st.button("Process statement", type="primary", disabled=uploaded is None, icon=":material/analytics:"):
    try:
        suffix = Path(uploaded.name).suffix.lower()
        if suffix not in {".pdf", ".xlsx", ".csv"}:
            raise ValueError("Choose a PDF, XLSX, or CSV statement.")
        with st.spinner("Processing statement locally..."):
            # Use a generated temporary filename, never the user's statement filename,
            # and remove the temporary copy as soon as parsing finishes.
            with TemporaryDirectory(prefix="finance_dashboard_") as temporary_dir:
                statement_path = Path(temporary_dir) / f"statement{suffix}"
                statement_path.write_bytes(uploaded.getvalue())
                if suffix == ".pdf":
                    transactions, excluded = parse_mpesa_pdf(statement_path, password=password or "")
                elif suffix == ".xlsx":
                    transactions, excluded = parse_mpesa_spreadsheet(statement_path)
                else:
                    csv_columns = {str(column).strip().lower() for column in pd.read_csv(statement_path, nrows=0).columns}
                    if "posting date" in csv_columns or "narrative" in csv_columns:
                        transactions, excluded = parse_bank_csv(statement_path)
                    else:
                        transactions, excluded = parse_mpesa_spreadsheet(statement_path)
            if transactions.empty:
                raise ValueError("The statement has no completed transactions.")

            # Remember Review edits from the previous dashboard before rebuilding it.
            prior_review = read_review_categories(OUTPUT_PATH)
            if not prior_review.empty:
                save_review_categories(prior_review, RULES_PATH)
            if REVIEW_PATH.is_file():
                save_review_categories(pd.read_csv(REVIEW_PATH).fillna(""), RULES_PATH)

            categorised = categorise_transactions(transactions, RULES_PATH)
            categorised = add_loan_fee_amount(categorised)
            review = categorised[categorised["Category"] == UNCATEGORISED].copy()
            categories = sorted(set(load_category_rules(RULES_PATH)["Category"].astype(str)))
            workbook_path = build_workbook(
                categorised,
                review,
                OUTPUT_PATH,
                BASE_DIR / "backups",
                categories,
                load_monthly_budgets(BASE_DIR / "config" / "settings.yaml"),
            )
            REVIEW_PATH.parent.mkdir(parents=True, exist_ok=True)
            review.to_csv(REVIEW_PATH, index=False)
            st.session_state["finance_transactions"] = categorised
            st.session_state["finance_excluded"] = excluded
            st.session_state["finance_workbook"] = str(workbook_path)
            st.session_state["finance_message"] = f"Processed {len(categorised)} completed transactions."
            st.session_state["_clear_pdf_password"] = True
            st.rerun()
    except PermissionError as exc:
        st.session_state["finance_error"] = str(exc)
        st.session_state["_clear_pdf_password"] = True
        st.rerun()
    except (ValueError, OSError) as exc:
        st.session_state["finance_error"] = f"Could not process this statement: {exc}"
        st.session_state["_clear_pdf_password"] = True
        st.rerun()
    except Exception:
        # Avoid displaying tracebacks or file contents that could expose private data.
        st.session_state["finance_error"] = "Something went wrong while processing the statement. Check the file format and try again."
        st.session_state["_clear_pdf_password"] = True
        st.rerun()

transactions = st.session_state.get("finance_transactions")
if transactions is None:
    st.info("Upload a statement and select **Process statement** to build your dashboard.")
    st.stop()

if st.session_state.get("finance_message"):
    st.success(st.session_state["finance_message"])
excluded = st.session_state.get("finance_excluded", {"FAILED": 0, "REVERSED": 0})
st.caption(f"Excluded non-completed rows: {excluded.get('FAILED', 0)} failed and {excluded.get('REVERSED', 0)} reversed.")

data = transactions.copy()
data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
data["Month"] = data["Date"].dt.strftime("%Y-%m")
month_options = sorted(data["Month"].dropna().unique().tolist())
selected_month = st.selectbox("Month filter", ["All months", *month_options])
view = data if selected_month == "All months" else data[data["Month"] == selected_month]

income = float(view["Amount_In"].sum())
spending = float(view["Amount_Out"].sum())
net = income - spending
with st.container(horizontal=True):
    st.metric("Income (KES)", f"KES {income:,.2f}", border=True)
    st.metric("Spending (KES)", f"KES {spending:,.2f}", border=True)
    st.metric("Net (KES)", f"KES {net:,.2f}", border=True)
    st.metric("Transactions", f"{len(view):,}", border=True)

st.subheader("Spending by category")
category_data = (view[view["Amount_Out"] > 0].groupby("Category", as_index=False)["Amount_Out"].sum()
                 .rename(columns={"Amount_Out": "Spending"}).sort_values("Spending", ascending=False))
if not category_data.empty:
    st.echarts_chart(
        {
            "dataset": {"source": category_data},
            "tooltip": {"trigger": "axis"},
            "xAxis": {"type": "value", "name": "KES"},
            "yAxis": {"type": "category"},
            "series": [{"type": "bar", "encode": {"x": "Spending", "y": "Category"}, "label": {"show": True, "position": "right", "formatter": "{c}"}}],
        },
        alt=f"Spending by category for {selected_month.lower()}",
    )
else:
    st.info("No spending rows are available for this month.")

st.subheader("Monthly income and spending")
monthly = (data.groupby("Month", as_index=False)[["Amount_In", "Amount_Out"]].sum()
           .rename(columns={"Amount_In": "Income", "Amount_Out": "Spending"}))
if not monthly.empty:
    st.echarts_chart(
        {
            "legend": {},
            "tooltip": {"trigger": "axis"},
            "dataset": {"source": monthly},
            "xAxis": {"type": "category", "name": "Month"},
            "yAxis": {"type": "value", "name": "KES"},
            "series": [
                {"type": "bar", "name": "Income", "encode": {"x": "Month", "y": "Income"}},
                {"type": "bar", "name": "Spending", "encode": {"x": "Month", "y": "Spending"}},
            ],
        },
        alt="Monthly income compared with spending across the statement period",
    )

st.subheader("Top merchants")
merchant_data = (view[view["Amount_Out"] > 0].groupby("Merchant_Keyword", as_index=False)["Amount_Out"].sum()
                 .rename(columns={"Merchant_Keyword": "Merchant", "Amount_Out": "Spending"})
                 .sort_values("Spending", ascending=False).head(10))
if not merchant_data.empty:
    st.echarts_chart(
        {
            "dataset": {"source": merchant_data},
            "tooltip": {"trigger": "axis"},
            "xAxis": {"type": "value", "name": "KES"},
            "yAxis": {"type": "category"},
            "series": [{"type": "bar", "encode": {"x": "Spending", "y": "Merchant"}}],
        },
        alt=f"Top merchants by spending for {selected_month.lower()}",
    )

st.subheader("Transactions")
display_columns = [column for column in ["Date", "Description", "Amount_In", "Amount_Out", "Category", "Source"] if column in view.columns]
st.dataframe(
    view[display_columns],
    hide_index=True,
    column_config={
        "Date": st.column_config.DatetimeColumn("Date", format="DD MMM YYYY"),
        "Amount_In": st.column_config.NumberColumn("Amount in (KES)", format="%.2f"),
        "Amount_Out": st.column_config.NumberColumn("Amount out (KES)", format="%.2f"),
    },
    alt="Transactions for the selected statement period",
)

workbook_path = Path(st.session_state.get("finance_workbook", OUTPUT_PATH))
if workbook_path.is_file():
    st.download_button(
        "Download Excel workbook",
        data=workbook_path.read_bytes(),
        file_name="finance_dashboard.xlsx",
        mime=WORKBOOK_MIME,
        icon=":material/download:",
        width="stretch",
    )
