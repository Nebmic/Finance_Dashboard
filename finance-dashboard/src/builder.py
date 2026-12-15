from __future__ import annotations

from datetime import datetime
from pathlib import Path
import shutil
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from src.summary import months_in, category_names, top_merchants

BASE_DIR = Path(__file__).resolve().parents[1]
OUTPUT_PATH = BASE_DIR / "output" / "finance_dashboard.xlsx"
BACKUP_DIR = BASE_DIR / "backups"
MONEY_FORMAT = '"KES" #,##0.00;[Red]("KES" #,##0.00)'


def _prepare_value(value):
    if pd.isna(value):
        return None
    if hasattr(value, "to_pydatetime"):
        return value.to_pydatetime()
    return value


def _style_header(sheet):
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="176B5B")
        cell.alignment = Alignment(horizontal="center")
    sheet.row_dimensions[1].height = 24


def _write_transactions(sheet, transactions):
    columns = list(transactions.columns)
    sheet.append(columns)
    for row in transactions.itertuples(index=False, name=None):
        sheet.append([_prepare_value(value) for value in row])
    _style_header(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    header_index = {name: index + 1 for index, name in enumerate(columns)}
    for name in ("Amount_In", "Amount_Out", "Balance", "Linked_Fee_Amount", "Loan_Fee_Amount"):
        if name in header_index:
            col = header_index[name]
            for row in range(2, sheet.max_row + 1):
                sheet.cell(row, col).number_format = MONEY_FORMAT
    if "Date" in header_index:
        for row in range(2, sheet.max_row + 1):
            sheet.cell(row, header_index["Date"]).number_format = "dd mmm yyyy"
    widths = {"Description": 42, "Source": 16, "Receipt": 16, "Category": 22, "Subcategory": 24, "Merchant_Keyword": 28}
    for name, width in widths.items():
        if name in header_index:
            sheet.column_dimensions[get_column_letter(header_index[name])].width = width
    for col in range(1, sheet.max_column + 1):
        if sheet.column_dimensions[get_column_letter(col)].width == 13.0:
            sheet.column_dimensions[get_column_letter(col)].width = 16


def _write_monthly_summary(sheet, transactions, months):
    headers = ["Month", "Income (KES)", "Spending (KES)", "Net (KES)", "Savings Rate"]
    sheet.append(headers)
    tx_last = max(2, len(transactions) + 1)
    for month in months:
        row = sheet.max_row + 1
        sheet.cell(row, 1, month).number_format = "mmm yyyy"
        date_range = f"Transactions!$A$2:$A${tx_last}"
        amount_in = f"Transactions!$D$2:$D${tx_last}"
        amount_out = f"Transactions!$E$2:$E${tx_last}"
        sheet.cell(row, 2, f'=SUMIFS({amount_in},{date_range},">="&A{row},{date_range},"<"&DATE(YEAR(A{row}),MONTH(A{row})+1,1))')
        sheet.cell(row, 3, f'=SUMIFS({amount_out},{date_range},">="&A{row},{date_range},"<"&DATE(YEAR(A{row}),MONTH(A{row})+1,1))')
        sheet.cell(row, 4, f"=B{row}-C{row}")
        sheet.cell(row, 5, f'=IFERROR(D{row}/B{row},0)')
        for col in (2, 3, 4):
            sheet.cell(row, col).number_format = MONEY_FORMAT
        sheet.cell(row, 5).number_format = "0.0%"
    _style_header(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    for col, width in enumerate((18, 22, 22, 20, 18), start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width


def _write_by_category(sheet, transactions, months, categories):
    sheet.append(["Category", *months, "Total (KES)"])
    for col in range(2, len(months) + 2):
        sheet.cell(1, col).number_format = "mmm yyyy"
    tx_last = max(2, len(transactions) + 1)
    date_range = f"Transactions!$A$2:$A${tx_last}"
    amount_range = f"Transactions!$E$2:$E${tx_last}"
    category_range = f"Transactions!$J$2:$J${tx_last}" if "Category" in transactions.columns else f"Transactions!$A$2:$A${tx_last}"
    for category in categories:
        row = sheet.max_row + 1
        sheet.cell(row, 1, category)
        for col in range(2, len(months) + 2):
            sheet.cell(row, col, f'=SUMIFS({amount_range},{category_range},$A{row},{date_range},">="&{get_column_letter(col)}$1,{date_range},"<"&DATE(YEAR({get_column_letter(col)}$1),MONTH({get_column_letter(col)}$1)+1,1))')
            sheet.cell(row, col).number_format = MONEY_FORMAT
        total_col = len(months) + 2
        sheet.cell(row, total_col, f"=SUM(B{row}:{get_column_letter(total_col - 1)}{row})" if months else "=0")
        sheet.cell(row, total_col).number_format = MONEY_FORMAT
    _style_header(sheet)
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 26
    for col in range(2, sheet.max_column + 1):
        sheet.column_dimensions[get_column_letter(col)].width = 18
    if categories and months:
        sheet.conditional_formatting.add(
            f"B2:{get_column_letter(len(months) + 1)}{sheet.max_row}",
            ColorScaleRule(start_type="min", start_color="E7F4E4", mid_type="percentile", mid_value=50,
                           mid_color="FFF2CC", end_type="max", end_color="F4CCCC"))


def _write_charts(sheet, monthly, by_category, transactions):
    sheet.sheet_view.showGridLines = False
    if monthly.max_row > 1:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Monthly Income vs Spending"
        chart.y_axis.title = "KES"
        chart.x_axis.title = "Month"
        chart.add_data(Reference(monthly, min_col=2, max_col=3, min_row=1, max_row=monthly.max_row), titles_from_data=True)
        chart.set_categories(Reference(monthly, min_col=1, min_row=2, max_row=monthly.max_row))
        chart.height, chart.width = 8, 15
        sheet.add_chart(chart, "A1")
    if by_category.max_row > 1 and by_category.max_column > 2:
        chart = BarChart()
        chart.type = "bar"
        chart.style = 11
        chart.title = "Spending by Category"
        chart.x_axis.title = "KES"
        chart.add_data(Reference(by_category, min_col=by_category.max_column, min_row=1, max_row=by_category.max_row), titles_from_data=True)
        chart.set_categories(Reference(by_category, min_col=1, min_row=2, max_row=by_category.max_row))
        chart.height, chart.width = 8, 15
        sheet.add_chart(chart, "I1")
    merchants = top_merchants(transactions)
    if merchants:
        start = 2
        sheet.cell(20, 14, "Merchant")
        sheet.cell(20, 15, "Spending (KES)")
        for index, (merchant, amount) in enumerate(merchants, start=21):
            sheet.cell(index, 14, merchant)
            sheet.cell(index, 15, amount).number_format = MONEY_FORMAT
        chart = BarChart()
        chart.type = "bar"
        chart.style = 12
        chart.title = "Top 10 Merchants by Spending"
        chart.x_axis.title = "KES"
        chart.add_data(Reference(sheet, min_col=15, min_row=20, max_row=20 + len(merchants)), titles_from_data=True)
        chart.set_categories(Reference(sheet, min_col=14, min_row=21, max_row=20 + len(merchants)))
        chart.height, chart.width = 8, 15
        sheet.add_chart(chart, "A18")
        sheet.column_dimensions["N"].hidden = True
        sheet.column_dimensions["O"].hidden = True


def _write_budget(sheet, transactions, months, budgets):
    sheet.append(["Month", "Category", "Budget Limit (KES)", "Actual Spending (KES)", "Remaining (KES)", "Status"])
    category_col = list(transactions.columns).index("Category") + 1 if "Category" in transactions.columns else None
    tx_last = max(2, len(transactions) + 1)
    date_range = f"Transactions!$A$2:$A${tx_last}"
    amount_range = f"Transactions!$E$2:$E${tx_last}"
    category_range = f"Transactions!${get_column_letter(category_col)}$2:${get_column_letter(category_col)}${tx_last}" if category_col else None
    categories = sorted(budgets)
    if not categories:
        sheet.cell(2, 1, "No monthly budgets set. Add category limits under monthly_budgets in config/settings.yaml.")
    else:
        for month in months:
            for category in categories:
                row = sheet.max_row + 1
                sheet.cell(row, 1, month).number_format = "mmm yyyy"
                sheet.cell(row, 2, category)
                sheet.cell(row, 3, float(budgets[category])).number_format = MONEY_FORMAT
                if category_range:
                    month_start = f"A{row}"
                    actual_formula = f'=SUMIFS({amount_range},{category_range},$B{row},{date_range},">="&{month_start},{date_range},"<"&DATE(YEAR({month_start}),MONTH({month_start})+1,1))'
                else:
                    actual_formula = "=0"
                sheet.cell(row, 4, actual_formula).number_format = MONEY_FORMAT
                sheet.cell(row, 5, f"=C{row}-D{row}").number_format = MONEY_FORMAT
                sheet.cell(row, 6, f'=IF(D{row}>C{row},"Over budget","Within budget")')
    _style_header(sheet)
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False
    for col, width in enumerate((18, 24, 24, 24, 22, 20), start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    if categories and months and sheet.max_row >= 2:
        sheet.conditional_formatting.add(f"D2:D{sheet.max_row}", FormulaRule(formula=["D2>C2"], fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(color="9C0006", bold=True)))
        sheet.conditional_formatting.add(f"F2:F{sheet.max_row}", FormulaRule(formula=['F2="Over budget"'], fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(color="9C0006", bold=True)))
    loan_title_row = sheet.max_row + 3
    sheet.cell(loan_title_row, 1, "Fuliza / Loan Fee Tracking")
    sheet.cell(loan_title_row, 1).font = Font(bold=True, size=12, color="176B5B")
    sheet.cell(loan_title_row + 1, 1, "Month")
    sheet.cell(loan_title_row + 1, 2, "Fees Paid (KES)")
    for cell in sheet[loan_title_row + 1][:2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="176B5B")
    loan_col = list(transactions.columns).index("Loan_Fee_Amount") + 1 if "Loan_Fee_Amount" in transactions.columns else None
    loan_range = f"Transactions!${get_column_letter(loan_col)}$2:${get_column_letter(loan_col)}${tx_last}" if loan_col else None
    for month_index, month in enumerate(months, start=loan_title_row + 2):
        sheet.cell(month_index, 1, month).number_format = "mmm yyyy"
        if loan_range:
            formula = f'=SUMIFS({loan_range},{date_range},">="&A{month_index},{date_range},"<"&DATE(YEAR(A{month_index}),MONTH(A{month_index})+1,1))'
        else:
            formula = "=0"
        sheet.cell(month_index, 2, formula).number_format = MONEY_FORMAT


def _write_review(sheet, review, category_options):
    columns = list(review.columns)
    sheet.append(columns)
    for row in review.itertuples(index=False, name=None):
        sheet.append([_prepare_value(value) for value in row])
    _style_header(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    for index, name in enumerate(columns, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = 36 if name == "Description" else 20
    if "Category" in columns and category_options:
        list_sheet = sheet.parent.create_sheet("_Lists")
        list_sheet.sheet_state = "hidden"
        list_sheet.append(["Categories"])
        for category in category_options:
            list_sheet.append([category])
        col = get_column_letter(columns.index("Category") + 1)
        validation = DataValidation(type="list", formula1=f"=INDIRECT(\"'_Lists'!$A$2:$A${len(category_options)+1}\")", allow_blank=True)
        validation.showErrorMessage = False
        validation.errorTitle = "Custom category"
        validation.error = "You may select a category or type a new one."
        sheet.add_data_validation(validation)
        if sheet.max_row >= 2:
            validation.add(f"{col}2:{col}{sheet.max_row}")


def build_workbook(transactions: pd.DataFrame, review: pd.DataFrame | None = None,
                   output_path: str | Path = OUTPUT_PATH, backup_dir: str | Path = BACKUP_DIR,
                   category_options: list[str] | None = None, budgets: dict[str, float] | None = None) -> Path:
    output_path, backup_dir = Path(output_path), Path(backup_dir)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    backup_dir.mkdir(parents=True, exist_ok=True)
    if output_path.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup = backup_dir / f"{output_path.stem}_{stamp}{output_path.suffix}"
        shutil.copy2(output_path, backup)
    months = months_in(transactions)
    categories = category_names(transactions)
    options = sorted(set(category_options or categories) | set(categories) | {"Uncategorised"})
    wb = Workbook()
    ws_transactions = wb.active
    ws_transactions.title = "Transactions"
    _write_transactions(ws_transactions, transactions)
    ws_monthly = wb.create_sheet("Monthly Summary")
    _write_monthly_summary(ws_monthly, transactions, months)
    ws_category = wb.create_sheet("By Category")
    _write_by_category(ws_category, transactions, months, categories)
    ws_budget = wb.create_sheet("Budget")
    _write_budget(ws_budget, transactions, months, budgets or {})
    ws_charts = wb.create_sheet("Charts")
    _write_charts(ws_charts, ws_monthly, ws_category, transactions)
    ws_review = wb.create_sheet("Review")
    _write_review(ws_review, review if review is not None else transactions.iloc[0:0].copy(), options)
    try:
        wb.save(output_path)
    except PermissionError:
        raise PermissionError(f"{output_path} appears to be open in Excel. Close it and run the command again.") from None
    return output_path


def read_review_categories(workbook_path: str | Path) -> pd.DataFrame:
    path = Path(workbook_path)
    if not path.exists():
        return pd.DataFrame()
    try:
        return pd.read_excel(path, sheet_name="Review").fillna("")
    except (ValueError, OSError, ImportError):
        return pd.DataFrame()
