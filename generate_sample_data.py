"""Creates the messy input files a small business would export each month.

Fictional company: Atlas Coffee Roasters. Three months of sales invoices,
supplier bills, and a bank statement in the bank's own export format
(French number formatting, debit/credit columns, free-text descriptions).
A few real-world problems are planted on purpose: a short payment,
bank fees missing from the books, a duplicate charge and an unpaid invoice.

Run: python3 generate_sample_data.py
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(7)
OUT = Path(__file__).parent / "input"
OUT.mkdir(exist_ok=True)

CUSTOMERS = ["Café Riad", "Hotel Majorelle", "Bistro Oasis", "Le Comptoir", "Green Bean Co", "Marina Lounge"]
START, END = date(2026, 9, 1), date(2026, 11, 30)
VAT = 0.20


def days(start, end):
    d = start
    while d <= end:
        yield d
        d += timedelta(days=1)


def fr_amount(x):
    """1234.5 -> '1 234,50', the way many European banks export amounts."""
    return f"{x:,.2f}".replace(",", " ").replace(".", ",")


# --- Sales invoices -------------------------------------------------------
invoices, n = [], 1001
for d in days(START, END):
    if d.weekday() < 5 and random.random() < 0.85:
        net = round(random.uniform(1500, 6500), 2)
        invoices.append({
            "invoice_id": f"INV-{n}", "date": d.isoformat(),
            "customer": random.choice(CUSTOMERS),
            "net_amount": net, "vat": round(net * VAT, 2), "total": round(net * (1 + VAT), 2),
        })
        n += 1

# --- Supplier bills -------------------------------------------------------
bills, b = [], 501
recurring = [("Rent", "Immobilière Agdal", 9000), ("Salaries", "Payroll", 24000),
             ("Software", "CloudBooks SaaS", 450), ("Utilities", "Lydec", 1300)]
for m in (9, 10, 11):
    for cat, sup, amt in recurring:
        day = 5 if cat != "Salaries" else 28
        bills.append({"bill_id": f"BILL-{b}", "date": date(2026, m, day).isoformat(), "supplier": sup,
                      "category": cat, "amount": round(amt * random.uniform(0.97, 1.03), 2)})
        b += 1
    for _ in range(random.randint(5, 7)):
        cat, sup = random.choice([("Green coffee", "Ethiopia Imports"), ("Green coffee", "Brazil Direct"),
                                  ("Packaging", "PackMaroc"), ("Marketing", "Meta Ads")])
        lo, hi = (3000, 9000) if cat == "Green coffee" else (300, 1800)
        bills.append({"bill_id": f"BILL-{b}", "date": date(2026, m, random.randint(1, 26)).isoformat(),
                      "supplier": sup, "category": cat, "amount": round(random.uniform(lo, hi), 2)})
        b += 1

# --- Bank statement (what actually happened) ------------------------------
bank = []
for i, inv in enumerate(invoices):
    if i == 3:                                   # forgotten invoice: never paid
        continue
    paid = date.fromisoformat(inv["date"]) + timedelta(days=random.randint(3, 20))
    if paid > END:                              # paid after month-end: still open
        continue
    amount = inv["total"]
    if i == 7:                                  # customer short-paid
        amount = round(amount - 150, 2)
    bank.append((paid, f"VIR RECU {inv['customer'].upper()} REF {inv['invoice_id']}", "", fr_amount(amount)))

for i, bill in enumerate(bills):
    paid = min(date.fromisoformat(bill["date"]) + timedelta(days=random.randint(0, 4)), END)
    line = (paid, f"PRLV {bill['supplier'].upper()}", fr_amount(bill["amount"]), "")
    bank.append(line)
    if i == 12:                                 # duplicate direct debit
        bank.append((paid + timedelta(days=1), line[1], line[2], ""))

for m in (9, 10, 11):                           # bank fees nobody recorded
    bank.append((date(2026, m, 30 if m != 9 else 30), "FRAIS TENUE DE COMPTE", fr_amount(85.0), ""))

bank.sort(key=lambda r: r[0])


def write(name, rows, header, delimiter=","):
    with open(OUT / name, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=delimiter)
        w.writerow(header)
        w.writerows(rows)


write("sales_invoices.csv", [list(r.values()) for r in invoices], list(invoices[0]))
write("supplier_bills.csv", [list(r.values()) for r in bills], list(bills[0]))
write("bank_statement.csv", [(d.strftime("%d/%m/%Y"), desc, deb, cred) for d, desc, deb, cred in bank],
      ["Date opération", "Libellé", "Débit", "Crédit"], delimiter=";")
print(f"{len(invoices)} invoices, {len(bills)} bills, {len(bank)} bank lines -> {OUT}")
