"""Run: python3 -m pytest -q"""
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).parents[1]))
import build_report as b


def test_parse_amount_handles_french_format():
    assert b.parse_amount("1 234,50") == 1234.5
    assert b.parse_amount("") == 0.0
    assert b.parse_amount(float("nan")) == 0.0


def books():
    inv = pd.DataFrame({"invoice_id": ["INV-1", "INV-2"], "date": pd.to_datetime(["2026-09-01"] * 2),
                        "customer": ["A", "B"], "net_amount": [100.0, 200.0], "vat": [20.0, 40.0],
                        "total": [120.0, 240.0]})
    bills = pd.DataFrame({"bill_id": ["BILL-1"], "date": pd.to_datetime(["2026-09-02"]),
                          "supplier": ["X"], "category": ["Rent"], "amount": [500.0]})
    return inv, bills


def bank(rows):
    return pd.DataFrame(rows, columns=["date", "description", "amount"]).assign(date=lambda d: pd.to_datetime(d["date"]))


def test_reconcile_flags_every_exception_type():
    inv, bills = books()
    r = b.reconcile(bank([
        ("2026-09-05", "VIR RECU A REF INV-1", 120.0),     # exact
        ("2026-09-06", "VIR RECU B REF INV-2", 200.0),     # short by 40
        ("2026-09-03", "PRLV X", -500.0),                  # matches bill
        ("2026-09-04", "PRLV X", -500.0),                  # same debit again
        ("2026-09-30", "FRAIS", -85.0),                    # not in books
        ("2026-09-10", "VIR RECU UNKNOWN", 50.0),          # no reference
    ]), inv, bills)
    assert list(r["status"]) == ["Matched", "Amount mismatch", "Matched", "Possible duplicate",
                                 "Not in books", "Unidentified receipt"]
    assert r.loc[1, "difference"] == pytest.approx(-40.0)


def test_bill_outside_window_is_not_matched():
    inv, bills = books()
    r = b.reconcile(bank([("2026-09-20", "PRLV X", -500.0)]), inv, bills)
    assert r.loc[0, "status"] == "Not in books"


def test_unpaid_invoices():
    inv, bills = books()
    r = b.reconcile(bank([("2026-09-05", "VIR RECU A REF INV-1", 120.0)]), inv, bills)
    u = b.unpaid_invoices(r, inv, pd.Timestamp("2026-09-30"))
    assert list(u["invoice_id"]) == ["INV-2"] and u.iloc[0]["days_outstanding"] == 29


def test_full_run_writes_workbook(tmp_path):
    root = Path(__file__).parents[1]
    recon, unpaid, pnl = b.main(root / "input", tmp_path / "r.xlsx")
    assert (tmp_path / "r.xlsx").exists()
    assert pnl["Closing cash"].iloc[-1] == pytest.approx(b.OPENING_CASH + recon["amount"].sum())
