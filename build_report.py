"""Turns the monthly exports into a finished Excel report in one command.

    python3 build_report.py            # reads input/, writes output/monthly_report.xlsx

What it does, in the order an accountant would:
  1. Cleans the bank export (French dates and amounts, debit/credit columns).
  2. Reconciles every bank line against the sales invoices and supplier bills,
     and flags what does not match: short payments, duplicates, unrecorded fees.
  3. Lists unpaid invoices with days outstanding.
  4. Builds a monthly P&L and cash position.
  5. Writes a formatted workbook with live Excel formulas and native charts.
"""
import re
import sys
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
OPENING_CASH = 50_000.00
COGS = ["Green coffee", "Packaging"]
OPEX = ["Salaries", "Rent", "Utilities", "Software", "Marketing"]
MATCH_WINDOW_DAYS = 5


# ---------------------------------------------------------------- 1. Clean
def parse_amount(s) -> float:
    """'1 234,50' -> 1234.5 ; '' or NaN -> 0.0"""
    if pd.isna(s) or str(s).strip() == "":
        return 0.0
    return float(str(s).replace(" ", "").replace(" ", "").replace(",", "."))


def load_bank(path) -> pd.DataFrame:
    raw = pd.read_csv(path, sep=";", dtype=str)
    raw.columns = ["date", "description", "debit", "credit"]
    df = pd.DataFrame({
        "date": pd.to_datetime(raw["date"], format="%d/%m/%Y"),
        "description": raw["description"].str.strip(),
        "amount": raw["credit"].map(parse_amount) - raw["debit"].map(parse_amount),
    })
    return df.sort_values("date", kind="stable").reset_index(drop=True)


def load_books(folder):
    inv = pd.read_csv(folder / "sales_invoices.csv", parse_dates=["date"])
    bills = pd.read_csv(folder / "supplier_bills.csv", parse_dates=["date"])
    return inv, bills


# ------------------------------------------------------------ 2. Reconcile
def reconcile(bank: pd.DataFrame, inv: pd.DataFrame, bills: pd.DataFrame) -> pd.DataFrame:
    """Adds status, matched_to and difference to every bank line."""
    totals = inv.set_index("invoice_id")["total"].to_dict()
    open_bills = bills.copy()
    open_bills["used"] = False
    matched_desc_amount = set()
    out = []

    for row in bank.itertuples():
        status, ref, diff = "Not in books", "", 0.0
        if row.amount > 0:                                    # money in: look for an invoice reference
            m = re.search(r"INV-\d+", row.description)
            if m and m[0] in totals:
                ref, diff = m[0], round(row.amount - totals[m[0]], 2)
                status = "Matched" if abs(diff) < 0.01 else "Amount mismatch"
            else:
                status = "Unidentified receipt"
        else:                                                 # money out: same amount, bill date just before
            cand = open_bills[(~open_bills["used"])
                              & ((open_bills["amount"] + row.amount).abs() < 0.01)
                              & ((row.date - open_bills["date"]).dt.days.between(0, MATCH_WINDOW_DAYS))]
            if len(cand):
                i = cand.index[0]
                open_bills.at[i, "used"] = True
                ref, status = open_bills.at[i, "bill_id"], "Matched"
                matched_desc_amount.add((row.description, row.amount))
            elif (row.description, row.amount) in matched_desc_amount:
                status = "Possible duplicate"
        out.append((status, ref, diff))

    res = bank.copy()
    res[["status", "matched_to", "difference"]] = pd.DataFrame(out, index=bank.index)
    return res


def unpaid_invoices(recon: pd.DataFrame, inv: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    paid = set(recon["matched_to"])
    open_ = inv[~inv["invoice_id"].isin(paid)].copy()
    open_["days_outstanding"] = (as_of - open_["date"]).dt.days
    return open_.sort_values("days_outstanding", ascending=False)


# ------------------------------------------------------------- 4. P&L
def monthly_pnl(inv, bills, recon) -> pd.DataFrame:
    month = lambda s: s.dt.to_period("M")
    rev = inv.groupby(month(inv["date"]))["net_amount"].sum().rename("Revenue")
    costs = bills.pivot_table(index=month(bills["date"]), columns="category", values="amount", aggfunc="sum")
    fees = recon[recon["status"] == "Not in books"]
    fees = (-fees.groupby(month(fees["date"]))["amount"].sum()).rename("Bank fees (unrecorded)")
    pnl = pd.concat([rev, costs, fees], axis=1).fillna(0.0)
    cash = recon.groupby(month(recon["date"]))["amount"].sum().cumsum() + OPENING_CASH
    pnl["Closing cash"] = cash
    return pnl


# ------------------------------------------------------------- 5. Excel
NAVY, LIGHT = "1F3A5F", "EEF2F7"
FILL = {"Matched": "E3F4E8", "Amount mismatch": "FDECC8", "Possible duplicate": "FAD4D4",
        "Not in books": "FAD4D4", "Unidentified receipt": "FDECC8"}
MONEY = '#,##0.00;[Red]-#,##0.00'
thin = Side(style="thin", color="D0D7E2")


def header(ws, row, values, start_col=1):
    for j, v in enumerate(values, start_col):
        c = ws.cell(row, j, v)
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = x


def write_workbook(path, pnl, recon, unpaid):
    wb = Workbook()
    months = [p.strftime("%b %Y") for p in pnl.index]
    n = len(months)
    last = get_column_letter(1 + n)
    tot = get_column_letter(2 + n)

    # ---- P&L with live formulas
    ws = wb.active
    ws.title = "P&L"
    ws["A1"], ws["A1"].font = "Profit and loss by month", Font(bold=True, size=14, color=NAVY)
    header(ws, 3, ["", *months, "Total"])
    r = 4
    rows = {}

    def line(label, values, bold=False, fmt=MONEY, formula=None):
        nonlocal r
        ws.cell(r, 1, label).font = Font(bold=bold)
        for j in range(n):
            col = get_column_letter(2 + j)
            c = ws.cell(r, 2 + j, formula(col) if formula else float(values[j]))
            c.number_format, c.font = fmt, Font(bold=bold)
        if fmt == MONEY:
            ws.cell(r, 2 + n, f"=SUM(B{r}:{last}{r})").number_format = MONEY
            ws.cell(r, 2 + n).font = Font(bold=True)
        if bold:
            for j in range(1, 3 + n):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=LIGHT)
                ws.cell(r, j).border = Border(top=thin)
        rows[label] = r
        r += 1

    col = lambda c: pnl[c].values if c in pnl else [0.0] * n
    line("Revenue", col("Revenue"), bold=True)
    r += 1
    first_cogs = r
    for c in COGS:
        line(c, col(c))
    line("Gross profit", None, bold=True,
         formula=lambda L: f"={L}{rows['Revenue']}-SUM({L}{first_cogs}:{L}{r - 1})")
    line("Gross margin %", None, fmt="0.0%",
         formula=lambda L: f"=IF({L}{rows['Revenue']}=0,0,{L}{rows['Gross profit']}/{L}{rows['Revenue']})")
    ws.cell(rows["Gross margin %"], 2 + n, f"=IF({tot}{rows['Revenue']}=0,0,{tot}{rows['Gross profit']}/{tot}{rows['Revenue']})").number_format = "0.0%"
    r += 1
    first_opex = r
    for c in OPEX + ["Bank fees (unrecorded)"]:
        line(c, col(c))
    line("Operating profit", None, bold=True,
         formula=lambda L: f"={L}{rows['Gross profit']}-SUM({L}{first_opex}:{L}{r - 1})")
    r += 1
    line("Closing cash", col("Closing cash"), bold=True)
    ws.cell(rows["Closing cash"], 2 + n).value = f"={last}{rows['Closing cash']}"
    widths(ws, [28] + [15] * (n + 1))
    ws.freeze_panes = "B4"

    # ---- Reconciliation
    rc = wb.create_sheet("Bank reconciliation")
    rc["A1"], rc["A1"].font = "Every bank line, checked against the books", Font(bold=True, size=14, color=NAVY)
    header(rc, 3, ["Date", "Bank description", "Amount", "Status", "Matched to", "Difference"])
    for i, x in enumerate(recon.itertuples(), 4):
        vals = [x.date.date(), x.description, x.amount, x.status, x.matched_to, x.difference or None]
        for j, v in enumerate(vals, 1):
            c = rc.cell(i, j, v)
            c.fill = PatternFill("solid", fgColor=FILL[x.status])
        rc.cell(i, 1).number_format = "DD/MM/YYYY"
        rc.cell(i, 3).number_format = rc.cell(i, 6).number_format = MONEY
    rc.auto_filter.ref = f"A3:F{3 + len(recon)}"
    rc.freeze_panes = "A4"
    widths(rc, [12, 46, 14, 22, 13, 12])

    # ---- Receivables
    ar = wb.create_sheet("Unpaid invoices")
    ar["A1"], ar["A1"].font = "Invoices not yet paid", Font(bold=True, size=14, color=NAVY)
    header(ar, 3, ["Invoice", "Date", "Customer", "Total due", "Days outstanding"])
    for i, x in enumerate(unpaid.itertuples(), 4):
        for j, v in enumerate([x.invoice_id, x.date.date(), x.customer, x.total, x.days_outstanding], 1):
            ar.cell(i, j, v)
        ar.cell(i, 2).number_format, ar.cell(i, 4).number_format = "DD/MM/YYYY", MONEY
        if x.days_outstanding > 30:
            ar.cell(i, 5).font = Font(bold=True, color="B42318")
    widths(ar, [12, 12, 20, 14, 16])

    # ---- Summary (first tab)
    s = wb.create_sheet("Summary", 0)
    s["A1"], s["A1"].font = "Atlas Coffee Roasters: monthly report", Font(bold=True, size=16, color=NAVY)
    s["A2"] = f"{months[0]} to {months[-1]} · generated {date.today():%d %b %Y}"
    s["A2"].font = Font(italic=True, color="667085")
    P = "'P&L'!"
    kpis = [("Revenue", f"={P}{tot}{rows['Revenue']}", MONEY),
            ("Gross margin", f"={P}{tot}{rows['Gross margin %']}", "0.0%"),
            ("Operating profit", f"={P}{tot}{rows['Operating profit']}", MONEY),
            ("Closing cash", f"={P}{tot}{rows['Closing cash']}", MONEY)]
    for j, (label, f, fmt) in enumerate(kpis):
        c0 = 1 + 2 * j
        s.cell(4, c0, label).font = Font(color="667085")
        c = s.cell(5, c0, f)
        c.font, c.number_format = Font(bold=True, size=16, color=NAVY), fmt

    issues = recon[recon["status"] != "Matched"]
    s["A8"], s["A8"].font = f"{len(issues) + len(unpaid)} items need your attention", Font(bold=True, size=12, color="B42318")
    header(s, 9, ["Date", "Issue", "Detail", "Amount"])
    rr = 10
    for x in issues.itertuples():
        detail = x.description + (f" (expected {x.amount - x.difference:,.2f})" if x.status == "Amount mismatch" else "")
        for j, v in enumerate([x.date.date(), x.status, detail, x.amount], 1):
            s.cell(rr, j, v).fill = PatternFill("solid", fgColor=FILL[x.status])
        s.cell(rr, 1).number_format, s.cell(rr, 4).number_format = "DD/MM/YYYY", MONEY
        rr += 1
    for x in unpaid.itertuples():
        for j, v in enumerate([x.date.date(), "Unpaid invoice", f"{x.invoice_id} · {x.customer} · {x.days_outstanding} days", x.total], 1):
            s.cell(rr, j, v)
        s.cell(rr, 1).number_format, s.cell(rr, 4).number_format = "DD/MM/YYYY", MONEY
        rr += 1
    widths(s, [14, 22, 52, 16, 16, 4, 16, 4])

    # charts, fed from the P&L sheet so they update with it
    chart = BarChart()
    chart.title, chart.y_axis.title, chart.height, chart.width = "Revenue vs operating profit", None, 7.5, 16
    cats = Reference(ws, min_col=2, max_col=1 + n, min_row=3)
    for key in ("Revenue", "Operating profit"):
        chart.add_data(Reference(ws, min_col=1, max_col=1 + n, min_row=rows[key]), from_rows=True, titles_from_data=True)
    chart.set_categories(cats)
    s.add_chart(chart, f"A{rr + 2}")
    cash = LineChart()
    cash.title, cash.height, cash.width = "Closing cash", 7.5, 12
    cash.add_data(Reference(ws, min_col=1, max_col=1 + n, min_row=rows["Closing cash"]), from_rows=True, titles_from_data=True)
    cash.set_categories(cats)
    s.add_chart(cash, f"D{rr + 2}")

    path.parent.mkdir(exist_ok=True)
    wb.save(path)


def main(input_dir=HERE / "input", out=HERE / "output" / "monthly_report.xlsx"):
    bank = load_bank(input_dir / "bank_statement.csv")
    inv, bills = load_books(input_dir)
    period_end = max(inv["date"].max(), bills["date"].max()).to_period("M").to_timestamp("M")
    later = bank["date"] > period_end
    if later.any():
        print(f"Note: {later.sum()} bank lines after {period_end:%d %b %Y} left for next month's report")
        bank = bank[~later].reset_index(drop=True)
    recon = reconcile(bank, inv, bills)
    unpaid = unpaid_invoices(recon, inv, period_end)
    pnl = monthly_pnl(inv, bills, recon)
    write_workbook(out, pnl, recon, unpaid)

    counts = recon["status"].value_counts()
    print(f"{len(bank)} bank lines: " + ", ".join(f"{v} {k.lower()}" for k, v in counts.items()))
    print(f"{len(unpaid)} unpaid invoices · report written to {out}")
    return recon, unpaid, pnl


if __name__ == "__main__":
    main(*(Path(a) for a in sys.argv[1:]))
