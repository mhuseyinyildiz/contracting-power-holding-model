"""Model integrity tests: run with `pytest` from the repository root."""
from pathlib import Path
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
import holding_model as hm  # noqa: E402

EXCEL = ROOT / "excel" / "Contracting_Power_Holding_Model.xlsx"


@pytest.mark.parametrize("case", ["base", "best", "worst"])
def test_balance_sheet_balances(case):
    bs = hm.run(case)["BS"]
    assert (bs.loc["check"].abs() < 1e-6).all()


def test_backlog_roll_forward():
    con = hm.run("base")["contracting"]
    for y in hm.YEARS:
        assert con.loc["end", y] == pytest.approx(con.loc["beg", y] + con.loc["new_orders", y] - con.loc["revenue", y])


def test_power_does_not_dispatch_at_negative_spread():
    plants = hm.run("worst")["plants"]
    off = plants[(plants["spread"] <= 0)]
    assert not off.empty and (off["gen_gwh"] == 0).all()


def test_scenario_ordering():
    eq = {c: hm.run(c)["valuation"]["equity_private"] for c in ["best", "base", "worst"]}
    assert eq["best"] > eq["base"] > eq["worst"]


def test_reconciles_with_excel():
    rec = hm.reconcile_with_excel(str(EXCEL), hm.run("base"))
    assert rec["diff"].abs().max() < 1e-6
