# Personal Finance Dashboard (KES)

A local Python project for importing M-Pesa and bank statements, cleaning and categorising transactions, and building an Excel finance dashboard. Development uses invented sample data only. The Excel dashboard and category editing arrive in later stages.

## Setup (Windows / VS Code)

Open this folder in VS Code. In its terminal, run:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

If PowerShell blocks activation, run `.venv\Scripts\python.exe` directly.

## Generate safe sample data

```powershell
python generate_fake_statement.py
```

This creates an encrypted sample PDF (password `12345678`), an XLSX fallback, and a bank CSV in `input/`. These generated files are disposable; the project never needs a real statement for development.

## Parse a statement

```powershell
python main.py input/fake_mpesa_statement.pdf
python main.py input/fake_mpesa_statement.xlsx
python main.py input/fake_bank_export.csv
```

For the sample PDF, set `MPESA_PDF_PASSWORD` to `12345678` in the terminal, or enter the password at the hidden prompt. Do not put a real password in source code or share terminal output containing it.

## Getting an M-Pesa statement

Request a statement by email from the M-Pesa menu. The PDF password arrives by SMS. Enter it only when prompted or through a local environment variable for that terminal session.

## Categories and Review (Stage 2)

Edit the keyword rules in `config/categories.xlsx`; the highest priority match wins. Unmatched rows appear in the `Review` sheet of `output/finance_dashboard.xlsx`. Fill in a category and rerun the statement; the project adds a rule using the safe merchant keyword so future runs can categorise it. Fee rows are linked to the preceding transaction and remain visible as their own transactions. A CSV copy is also saved to `output/Review.csv`.

## Budgets (Stage 4)

Set monthly limits by category in `config/settings.yaml`, for example `monthly_budgets: {Groceries: 25000, Transport: 8000}`. Rerun the statement to refresh the Budget sheet. Over-limit actuals are highlighted red. The sheet also totals fees linked to Fuliza and loan repayments by month.

## Streamlit interface (Stage 5)

Install dependencies with `python -m pip install -r requirements.txt`, then run `streamlit run web_interface.py`. The app accepts one PDF, XLSX, or CSV statement, supports a hidden password field for PDFs, filters by month, shows charts, and provides the Excel workbook download. It binds to `127.0.0.1`, disables Streamlit usage statistics, and parses a temporary local copy that is deleted after processing. The password is passed directly to the PDF parser and is not written or logged.

## Privacy

Everything runs locally. Real statements belong in `input/`, which Git ignores. Outputs and backups are also ignored. Never commit real statements, exported workbooks, passwords, or `.env` files. The PDF password is read from the environment or a hidden prompt and is never printed or saved by this project.

## Stage 1

Stage 1 provides fake data generation and statement parsers. Stage 2 adds keyword categorisation and linked fee markers. Stage 3 builds `output/finance_dashboard.xlsx` with Transactions, Monthly Summary, By Category, Charts, and Review sheets. Existing dashboard workbooks are copied to `backups/` before replacement. Stage 4 adds a Budget sheet and monthly Fuliza / loan fee totals. Stage 5 adds an optional local Streamlit upload interface.
