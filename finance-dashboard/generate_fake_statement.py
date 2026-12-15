"""Create invented local M-Pesa and bank sample statements for parser practice."""
from __future__ import annotations

import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
from faker import Faker
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

BASE = Path(__file__).resolve().parent
INPUT = BASE / "input"
PDF_PASSWORD = "12345678"  # Synthetic sample password only.
fake = Faker("en_KE")
random.seed(21)
Faker.seed(21)


def build_transactions():
    rows = []
    balance = 18_000.0
    start = datetime.now().replace(hour=8, minute=15, second=0, microsecond=0) - timedelta(days=180)
    merchants = ["Buy Goods - Naivas", "Buy Goods - Quickmart", "Buy Goods - Carrefour", "Merchant Payment - Java House", "Merchant Payment - Uber", "Merchant Payment - Bolt", "KPLC Prepaid", "Safaricom Data", "School Fees", "Church Offering", "Pharmacy", "Airtime Purchase", "M-Shwari Lock Savings"]
    for day in range(180):
        date = start + timedelta(days=day)
        if date.weekday() == 0:
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=9), "Salary - Example Co", "COMPLETED", 72_000, 0])
        if date.day in (2, 16):
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=10), "Business Payment - Sample Client", "COMPLETED", random.randint(2500, 9000), 0])
        if random.random() < 0.48:
            desc = random.choice(merchants)
            amount = random.choice([150, 250, 420, 800, 1250, 2300, 4500])
            if desc in ("KPLC Prepaid", "Safaricom Data", "School Fees", "Church Offering"):
                desc = {"KPLC Prepaid": "Pay Bill - KPLC Prepaid", "Safaricom Data": "Pay Bill - Safaricom Data", "School Fees": "Pay Bill - School Fees", "Church Offering": "Pay Bill - Church Offering"}[desc]
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=random.randint(8, 21)), desc, "COMPLETED", 0, amount])
        if random.random() < 0.20:
            person = fake.first_name() + " " + fake.last_name()
            transfer = "Customer Transfer" if random.random() < 0.35 else "Send Money to"
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=random.randint(9, 20)), f"{transfer} {person} {fake.phone_number()[-9:]}", "COMPLETED", 0, random.choice([500, 1000, 2000, 3500])])
        if random.random() < 0.035:
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=14), "Withdraw at agent", "COMPLETED", 0, random.choice([1000, 3000, 5000])])
        if random.random() < 0.025:
            rows.append([fake.bothify(text="Q??#####"), date.replace(hour=16), "Fuliza repayment", "COMPLETED", 0, random.choice([300, 700, 1500])])
    rows.sort(key=lambda r: r[1])
    with_fees = []
    for r in rows:
        charge = random.choice([0, 0, 0, 15, 25, 35]) if r[5] else 0
        balance += float(r[4]) - float(r[5])
        r.append(round(balance, 2))
        with_fees.append(r)
        if charge:
            balance -= charge
            fee_time = r[1] + timedelta(seconds=2)
            with_fees.append([fake.bothify(text="Q??#####"), fee_time, "Transaction Charge", "COMPLETED", 0, charge, round(balance, 2)])
    # A few non-completed records are included to exercise status filtering.
    for status in ("FAILED", "REVERSED", "FAILED"):
        date = start + timedelta(days=random.randint(2, 170))
        with_fees.append([fake.bothify(text="Q??#####"), date, "Send Money to Sample Person", status, 0, 900, round(balance, 2)])
    return sorted(with_fees, key=lambda r: r[1])


def main():
    INPUT.mkdir(exist_ok=True)
    rows = build_transactions()
    headers = ["Receipt No", "Completion Time", "Details", "Transaction Status", "Paid In", "Withdrawn", "Balance"]
    sheet = pd.DataFrame([[r[0], r[1], r[2], r[3], r[4], r[5], r[6]] for r in rows], columns=headers)
    sheet.to_excel(INPUT / "fake_mpesa_statement.xlsx", index=False)
    pdf_rows = [headers] + [[r[0], r[1].strftime("%d/%m/%Y %H:%M:%S"), r[2], r[3], f"{r[4]:,.2f}" if r[4] else "-", f"{r[5]:,.2f}" if r[5] else "-", f"{r[6]:,.2f}"] for r in rows]
    styles = getSampleStyleSheet()
    story = [Paragraph("SAMPLE M-PESA STATEMENT (INVENTED DATA)", styles["Title"]), Spacer(1, 8)]
    table = Table(pdf_rows, repeatRows=1, colWidths=[62, 100, 190, 70, 55, 60, 65])
    table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#d9ead3")), ("GRID", (0, 0), (-1, -1), .25, colors.grey), ("FONTSIZE", (0, 0), (-1, -1), 6), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    story.append(table)
    doc = SimpleDocTemplate(str(INPUT / "fake_mpesa_statement.pdf"), pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=20, bottomMargin=20, encrypt=PDF_PASSWORD)
    doc.build(story)

    bank = []
    for month in range(3):
        date = datetime.now().date() - timedelta(days=month * 30)
        bank.extend([[date.replace(day=1).isoformat(), "Salary Example Co", 0, 68000, 95000],
                     [(date.replace(day=4)).isoformat(), "Rent Payment", 22000, 0, 73000],
                     [(date.replace(day=7)).isoformat(), "Supermarket Card Naivas", 4500, 0, 68500],
                     [(date.replace(day=18)).isoformat(), "ATM Withdrawal", 5000, 0, 63500]])
    with (INPUT / "fake_bank_export.csv").open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Posting Date", "Narrative", "Debit", "Credit", "Running Balance"])
        writer.writerows(bank)
    print("Created invented sample statements in input/.")
    print("PDF password: 12345678 (for this synthetic sample only).")


if __name__ == "__main__":
    main()
