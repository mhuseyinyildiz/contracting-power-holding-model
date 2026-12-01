"""
Contracting & Power Holding – Python model (Enka-based private-company case)
===========================================================================

A line-by-line Python implementation of the Excel model
(excel/Contracting_Power_Holding_Model.xlsx). Each Excel tab maps to one function:

    Assumptions  -> Assumptions dataclass
    Scenarios    -> SCENARIOS + build_drivers()
    Contracting  -> contracting()
    Power        -> power()
    Other        -> other_segments()
    Financials   -> financials()      (IS, CF, BS year by year, with balance check)
    Valuation    -> valuation()       (segment WACC, DCF'ler, SOTP, DLOM)
                    sensitivity_wacc_g()

Usage:
    python holding_model.py                        # base case + scenario comparison
    python holding_model.py --case worst           # run another scenario
    python holding_model.py --excel ../excel/Contracting_Power_Holding_Model.xlsx --plot

Requirements: pandas, numpy, openpyxl (matplotlib optional for the chart).
Units: USD millions unless stated. Valuation date 31-Dec-2025; forecast FY2026E–FY2030E.

DISCLAIMER
----------
Educational modelling exercise. Historical figures come from Enka İnşaat ve Sanayi A.Ş.'s public
disclosures. The company is listed on Borsa İstanbul but is deliberately valued here AS IF it were
private. Many operating inputs and all valuation inputs are illustrative assumptions (marked [I]).
Nothing in this repository is investment advice or a price target.

DATA SOURCES ([A] inputs)
-------------------------
- Enka 4Q 2025 investor presentation (segment revenue/EBITDA 2023-25, plant list & capacities):
  https://www.enka.com/wp-content/uploads/2026/03/ENKA_PRESENTATION_4Q_2025.pdf
- Enka consolidated IFRS financial statements FY2025, USD (balance sheet, PBT, tax, NCI, D&A):
  https://www.enka.com/wp-content/uploads/2026/03/ENKAI_IAS_REPORT_311225.pdf
- Is Yatirim ENKAI 4Q25 results note, 5-Mar-2026 (backlog, 2025 awards, 2026E order intake):
  https://www.isyatirim.com.tr/tr-tr/analiz/arastirma-raporlari/ArastirmaRaporlari/2_20260305093149218_1.pdf
- Enka power generation web page (2025 generation 6.8 bn kWh; merchant operation since 2019):
  https://www.enka.com/what-we-do/enka-power/
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field, replace
from datetime import date

import numpy as np
import pandas as pd

YEARS = [2026, 2027, 2028, 2029, 2030]          # forecast columns (Excel K..O)
BASE_YEAR = 2025                                 # last actual year (Excel column J)


# ---------------------------------------------------------------------------
# 1) ASSUMPTIONS – every input in one place (Excel: Assumptions tab)
#    [A] = from company disclosures, [I] = illustrative assumption to be defended
# ---------------------------------------------------------------------------
@dataclass
class Assumptions:
    # General
    shares: float = 5862.7            # MM shares [A]
    ref_mcap: float = 11_000.0        # listed company's market cap, reference only [A]
    # Tax, minorities, dividends
    etr: float = 0.23                 # effective tax rate [A ~22.9%]
    nci: float = 0.064                # NCI share of net income [A]
    payout: float = 0.60              # dividend paid in year t = 60% of parent NI of year t-1 [A]
    # Contracting
    burn_beg: float = 0.33            # share of opening backlog recognised as revenue in the year [I]
    burn_new: float = 0.08            # share of new orders recognised in the same year [I]
    con_da: float = 0.02              # D&A / revenue [I]
    con_capex: float = 0.025          # capex / revenue [I]
    con_elim: float = 0.038           # inter-segment elimination / contracting revenue [A]
    ca_days: float = 10.6             # contract assets, days of contracting revenue [A]
    adv_pct: float = 0.114            # contract liabilities & advances / closing backlog [A]
    # Power – plant data: (MW, net efficiency) [A capacity / I efficiency]
    plants: dict = field(default_factory=lambda: {
        "Gebze":      (1600, 0.52),
        "Izmir":      (1580, 0.52),
        "Adapazari":  (820, 0.52),
        "Kirklareli": (850, 0.60),    # new, efficient; COD April 2026
    })
    sol_mw: float = 45.0              # Kameno solar PV [A]
    kirk_frac: float = 0.75           # Kırklareli operates for 75% of 2026 [A/I]
    gas_om: float = 15.0              # fixed O&M, $000/MW/yr [I, calibrated to 2025A EBITDA]
    mothball: float = 0.30            # share of O&M kept when a plant is mothballed [I]
    sol_om: float = 12.0              # $000/MW/yr [I]
    sol_px: float = 80.0              # $/MWh [I]
    maint: float = 8.0                # maintenance capex, $000/MW/yr [I]
    da_exist: float = 55.0            # D&A of the existing fleet, $MM/yr [I]
    kirk_cost: float = 600.0          # Kırklareli gross PP&E at COD [I]
    kirk_life: float = 25.0           # years [I]
    cf_old: list = field(default_factory=lambda: [0.194, 0.19, 0.19, 0.19, 0.19])  # [A 2025 ~19.4%]
    cf_kirk: list = field(default_factory=lambda: [0.50] * 5)                      # [I]
    cf_sol: list = field(default_factory=lambda: [0.16] * 5)                       # [A ~63 GWh]
    p_growth_capex: list = field(default_factory=lambda: [120, 0, 0, 0, 0])        # [I]
    # Real estate & trade
    re_g: float = 0.03; re_m: float = 0.60; re_capex: float = 50.0
    tr_g: float = 0.03; tr_m: float = 0.24; tr_da: float = 0.03; tr_capex: float = 0.03
    # Treasury & working capital
    yield_: float = 0.04              # yield on cash & financial investments (USD) [I]
    kd_debt: float = 0.065            # interest rate on borrowings [I]
    ar_days: float = 48.2; inv_days: float = 36.5; oca_pct: float = 0.0726
    ap_days: float = 40.8; ocl_pct: float = 0.046
    debt_chg: list = field(default_factory=lambda: [0] * 5)
    # Valuation inputs (Excel: top of Valuation tab)
    rf: float = 0.042; erp: float = 0.055; dv: float = 0.10; kd: float = 0.07
    bu_c: float = 1.00; crp_c: float = 0.030      # contracting: E&C peer beta, country risk premium
    bu_p: float = 0.75; crp_p: float = 0.050      # power: utility beta, TR merchant CRP
    mid: int = 1                                  # mid-year convention
    g_c: float = 0.025                            # contracting terminal growth
    x_c: float = 5.0                              # contracting exit multiple (cross-check)
    n_p: int = 15                                 # power: remaining fleet life after 2030 (years)
    cap: float = 0.09                             # real estate cap rate
    x_t: float = 6.0                              # trade EV/EBITDA
    hd: float = 0.0                               # holding discount
    dlom: float = 0.20                            # discount for lack of marketability


# ---------------------------------------------------------------------------
# 2) HISTORICALS – 2025A opening balances (Excel column J)
# ---------------------------------------------------------------------------
HIST = {
    "backlog_2025": 8800.0,
    "cnwc_2025": 78.0 - 999.3,            # contract assets - advances
    "con_rev_2025": 2686.0, "pow_rev_2025": 674.0, "re_rev_2025": 400.0, "tr_rev_2025": 308.0,
    "ebitda_2025": 858.0, "da_2025": 127.5, "oth_fin_2025": 540.2,  # PBT - EBIT plug
    "tax_2025": 291.4, "nci_ni_2025": 62.4,
    # Balance sheet 31-Dec-2025 (condensed)
    "bs_2025": dict(liq=5724.7, ar=523.7, ca=78.0, inv=396.2, oca=288.0, ppe=2019.4, ip=2403.4, onca=74.4,
                    debt=161.2, ap=443.7, adv=999.3, taxp=88.7, ocl=182.3, dtl=715.1, oncl=59.2,
                    eq=8710.5, nci_eq=147.8),
}
HIST["pni_2025"] = (HIST["ebitda_2025"] - HIST["da_2025"] + HIST["oth_fin_2025"]
                    - HIST["tax_2025"] - HIST["nci_ni_2025"])           # = 916.9


# ---------------------------------------------------------------------------
# 3) SCENARIOS – base case + best/worst adjustments (Excel: Scenarios tab)
# ---------------------------------------------------------------------------
SCENARIOS = {
    #            new orders ($MM)              contracting EBITDA margin             power price ($/MWh)     gas ($/MWh th)
    "base": dict(no=[4300, 4000, 3800, 3800, 3800], cm=[0.18, 0.185, 0.185, 0.18, 0.18],
                 px=[95, 93, 92, 92, 92], gas=[43, 42, 41, 41, 41]),
}
ADJ = {  # (new orders %, margin +pp, price %, gas %)
    "best":  dict(no=+0.20, cm=+0.02, px=+0.10, gas=-0.10),
    "worst": dict(no=-0.30, cm=-0.04, px=-0.10, gas=+0.10),
}


def build_drivers(case: str) -> pd.DataFrame:
    """Live-case drivers – the Python equivalent of Excel's =CHOOSE(case, base, best, worst)."""
    b = pd.DataFrame(SCENARIOS["base"], index=YEARS).T
    if case == "base":
        return b
    a = ADJ[case]
    d = b.copy()
    d.loc["no"] = b.loc["no"] * (1 + a["no"])
    d.loc["cm"] = b.loc["cm"] + a["cm"]          # margin: additive (percentage points)
    d.loc["px"] = b.loc["px"] * (1 + a["px"])
    d.loc["gas"] = b.loc["gas"] * (1 + a["gas"])
    return d


def days_in_year(y: int) -> int:
    return (date(y, 12, 31) - date(y - 1, 12, 31)).days   # 2028 → 366


# ---------------------------------------------------------------------------
# 4) CONTRACTING – backlog engine
# ---------------------------------------------------------------------------
def contracting(a: Assumptions, drv: pd.DataFrame) -> pd.DataFrame:
    rows = {}
    beg, cnwc_prev = HIST["backlog_2025"], HIST["cnwc_2025"]
    for i, y in enumerate(YEARS):
        no = drv.loc["no", y]
        rev = beg * a.burn_beg + no * a.burn_new           # POC revenue
        end = beg + no - rev                               # backlog roll-forward
        ebitda = rev * drv.loc["cm", y]
        da, capex = rev * a.con_da, rev * a.con_capex
        ca = rev / days_in_year(y) * a.ca_days             # contract assets
        adv = end * a.adv_pct                              # advances scale with backlog
        cnwc = ca - adv
        rows[y] = dict(beg=beg, new_orders=no, revenue=rev, end=end, book_to_bill=no / rev,
                       ebitda=ebitda, da=da, ebit=ebitda - da, capex=capex,
                       contract_assets=ca, advances=adv, cnwc=cnwc,
                       d_cnwc=cnwc_prev - cnwc)            # + = cash inflow
        beg, cnwc_prev = end, cnwc
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# 5) POWER – plant by plant, with a dispatch rule
# ---------------------------------------------------------------------------
def power(a: Assumptions, drv: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    seg, plant_rows = {}, []
    total_mw = sum(mw for mw, _ in a.plants.values()) + a.sol_mw
    for i, y in enumerate(YEARS):
        px, gas = drv.loc["px", y], drv.loc["gas", y]
        frac_k = a.kirk_frac if y == YEARS[0] else 1.0
        tot = dict(gen=0.0, revenue=0.0, ebitda=0.0)
        for name, (mw, eff) in a.plants.items():
            frac = frac_k if name == "Kirklareli" else 1.0
            cf = a.cf_kirk[i] if name == "Kirklareli" else a.cf_old[i]
            fuel = gas / eff                                # $/MWh of electricity
            spread = px - fuel                              # spark spread
            run = spread > 0                                # no dispatch at a negative spread (embedded option)
            gen = mw * 8.76 * cf * frac * run               # GWh
            rev, fuel_cost = gen * px / 1000, gen * fuel / 1000
            om = mw * a.gas_om / 1000 * frac * (1 if run else a.mothball)
            ebitda = rev - fuel_cost - om
            plant_rows.append(dict(year=y, plant=name, spread=spread, gen_gwh=gen, revenue=rev, ebitda=ebitda))
            tot["gen"] += gen; tot["revenue"] += rev; tot["ebitda"] += ebitda
        # solar
        sgen = a.sol_mw * 8.76 * a.cf_sol[i]
        srev, som = sgen * a.sol_px / 1000, a.sol_mw * a.sol_om / 1000
        plant_rows.append(dict(year=y, plant="Kameno PV", spread=np.nan, gen_gwh=sgen, revenue=srev, ebitda=srev - som))
        tot["gen"] += sgen; tot["revenue"] += srev; tot["ebitda"] += srev - som
        da = a.da_exist + a.kirk_cost / a.kirk_life * frac_k
        capex = total_mw * a.maint / 1000 + a.p_growth_capex[i]
        seg[y] = dict(gen_gwh=tot["gen"], revenue=tot["revenue"], realised_px=tot["revenue"] / tot["gen"] * 1000 if tot["gen"] else 0,
                      ebitda=tot["ebitda"], da=da, ebit=tot["ebitda"] - da, capex=capex,
                      growth_capex=a.p_growth_capex[i])
    return pd.DataFrame(seg), pd.DataFrame(plant_rows)


# ---------------------------------------------------------------------------
# 6) OTHER SEGMENTS – real estate, trade, eliminations
# ---------------------------------------------------------------------------
def other_segments(a: Assumptions, con: pd.DataFrame) -> pd.DataFrame:
    rows, re_rev, tr_rev = {}, HIST["re_rev_2025"], HIST["tr_rev_2025"]
    for y in YEARS:
        re_rev *= 1 + a.re_g
        tr_rev *= 1 + a.tr_g
        rows[y] = dict(re_revenue=re_rev, re_ebitda=re_rev * a.re_m, re_capex=a.re_capex,
                       tr_revenue=tr_rev, tr_ebitda=tr_rev * a.tr_m, tr_da=tr_rev * a.tr_da,
                       tr_capex=tr_rev * a.tr_capex,
                       elim_revenue=-con.loc["revenue", y] * a.con_elim, elim_ebitda=0.0)
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# 7) FINANCIALS – IS → CF → BS, year by year (year t uses t-1 balances)
# ---------------------------------------------------------------------------
def financials(a: Assumptions, con, pw, oth) -> dict[str, pd.DataFrame]:
    IS, CF, BS = {}, {}, {}
    prev = dict(HIST["bs_2025"])
    prev_nwc = prev["ar"] + prev["ca"] + prev["inv"] + prev["oca"] - prev["ap"] - prev["adv"] - prev["ocl"]
    prev_pni, prev_nci_ni = HIST["pni_2025"], HIST["nci_ni_2025"]

    for i, y in enumerate(YEARS):
        d = days_in_year(y)
        # --- Income statement
        rev = con.loc["revenue", y] + pw.loc["revenue", y] + oth.loc["re_revenue", y] + oth.loc["tr_revenue", y] + oth.loc["elim_revenue", y]
        ebitda = con.loc["ebitda", y] + pw.loc["ebitda", y] + oth.loc["re_ebitda", y] + oth.loc["tr_ebitda", y] + oth.loc["elim_ebitda", y]
        da = con.loc["da", y] + pw.loc["da", y] + oth.loc["tr_da", y]
        ebit = ebitda - da
        inv_inc = prev["liq"] * a.yield_                     # opening balance → no circular reference
        int_exp = -prev["debt"] * a.kd_debt
        pbt = ebit + inv_inc + int_exp
        tax = -pbt * a.etr
        ni = pbt + tax
        nci_ni = ni * a.nci
        pni = ni - nci_ni
        IS[y] = dict(revenue=rev, ebitda=ebitda, ebitda_margin=ebitda / rev, da=da, ebit=ebit,
                     investment_income=inv_inc, interest_expense=int_exp, pbt=pbt, tax=tax,
                     net_profit=ni, nci_ni=nci_ni, parent_ni=pni, eps=pni / a.shares)

        # --- Working capital (days / % of revenue)
        bs = dict(ar=rev / d * a.ar_days, ca=con.loc["contract_assets", y], inv=rev / d * a.inv_days,
                  oca=rev * a.oca_pct, ap=rev / d * a.ap_days, adv=con.loc["advances", y], ocl=rev * a.ocl_pct)
        nwc = bs["ar"] + bs["ca"] + bs["inv"] + bs["oca"] - bs["ap"] - bs["adv"] - bs["ocl"]
        d_nwc = prev_nwc - nwc

        # --- Cash flow
        cfo = ni + da + d_nwc
        capex_ppe = -(con.loc["capex", y] + pw.loc["capex", y] + oth.loc["tr_capex", y])
        capex_ip = -oth.loc["re_capex", y]
        div_p, div_n = -prev_pni * a.payout, -prev_nci_ni * a.payout   # paid out of last year's profit
        debt_chg = a.debt_chg[i]
        d_liq = cfo + capex_ppe + capex_ip + debt_chg + div_p + div_n
        CF[y] = dict(net_profit=ni, da=da, change_nwc=d_nwc, cfo=cfo, capex_ppe=capex_ppe, capex_ip=capex_ip,
                     cfi=capex_ppe + capex_ip, debt=debt_chg, div_parent=div_p, div_nci=div_n,
                     cff=debt_chg + div_p + div_n, change_liquidity=d_liq, fcf=cfo + capex_ppe + capex_ip)

        # --- Balance sheet roll-forward
        bs.update(liq=prev["liq"] + d_liq, ppe=prev["ppe"] - capex_ppe - da, ip=prev["ip"] - capex_ip,
                  onca=prev["onca"], debt=prev["debt"] + debt_chg, taxp=prev["taxp"], dtl=prev["dtl"],
                  oncl=prev["oncl"], eq=prev["eq"] + pni + div_p, nci_eq=prev["nci_eq"] + nci_ni + div_n)
        ta = sum(bs[k] for k in ["liq", "ar", "ca", "inv", "oca", "ppe", "ip", "onca"])
        tl = sum(bs[k] for k in ["debt", "ap", "adv", "taxp", "ocl", "dtl", "oncl"])
        bs.update(total_assets=ta, total_liabilities=tl, total_l_and_e=tl + bs["eq"] + bs["nci_eq"],
                  check=round(ta - (tl + bs["eq"] + bs["nci_eq"]), 6), nwc=nwc, net_cash=bs["liq"] - bs["debt"])
        assert abs(bs["check"]) < 1e-6, f"Balance sheet does not balance in {y}: {bs['check']}"
        BS[y] = bs

        prev, prev_nwc, prev_pni, prev_nci_ni = bs, nwc, pni, nci_ni

    return {"IS": pd.DataFrame(IS), "CF": pd.DataFrame(CF), "BS": pd.DataFrame(BS)}


# ---------------------------------------------------------------------------
# 8) VALUATION – SOTP as a private company
# ---------------------------------------------------------------------------
def wacc(a: Assumptions, bu: float, crp: float) -> dict:
    de = a.dv / (1 - a.dv)
    bl = bu * (1 + (1 - a.etr) * de)                          # Hamada relever
    ke = a.rf + bl * a.erp + crp                              # CAPM + country risk premium
    w = (1 - a.dv) * ke + a.dv * a.kd * (1 - a.etr)
    return dict(beta_l=bl, ke=ke, wacc=w)


def discount_periods(a: Assumptions) -> np.ndarray:
    t = np.array(YEARS) - BASE_YEAR                           # 1..5
    return t - 0.5 * a.mid                                    # mid-year: 0.5..4.5


def contracting_ev(a, con, w, g):
    """DCF: FCFF + Gordon TV on a normalised basis (2030 NOPAT + D&A - capex, no working-capital swing)."""
    fcff = con.loc["ebitda"] - con.loc["ebit"] * a.etr - con.loc["capex"] + con.loc["d_cnwc"]
    per = discount_periods(a)
    pv = (fcff.values / (1 + w) ** per).sum()
    y = YEARS[-1]
    tvb = con.loc["ebit", y] * (1 - a.etr) + con.loc["da", y] - con.loc["capex", y]
    tv = tvb * (1 + g) / (w - g)
    return pv + tv / (1 + w) ** per[-1], dict(fcff=fcff, pv_fcff=pv, tv=tv, tv_basis=tvb)


def valuation(a: Assumptions, con, pw, oth, fin) -> dict:
    wc, wp = wacc(a, a.bu_c, a.crp_c), wacc(a, a.bu_p, a.crp_p)
    per = discount_periods(a)
    y_last, y_first = YEARS[-1], YEARS[0]

    # Contracting – DCF + exit multiple cross-check
    ev_c, c = contracting_ev(a, con, wc["wacc"], a.g_c)
    ev_c_exit = c["pv_fcff"] + con.loc["ebitda", y_last] * a.x_c / (1 + wc["wacc"]) ** (y_last - BASE_YEAR)

    # Power – life-of-asset DCF: 5 years of FCFF + annuity for the remaining life (no Gordon growth)
    p_fcff = pw.loc["ebitda"] - pw.loc["ebit"] * a.etr - pw.loc["capex"]
    p_pv = (p_fcff.values / (1 + wp["wacc"]) ** per).sum()
    p_tvb = pw.loc["ebit", y_last] * (1 - a.etr) + pw.loc["da", y_last] - (pw.loc["capex", y_last] - pw.loc["growth_capex", y_last])
    annuity = (1 - (1 + wp["wacc"]) ** -a.n_p) / wp["wacc"]
    p_tv = max(0.0, p_tvb) * annuity
    ev_p = p_pv + p_tv / (1 + wp["wacc"]) ** per[-1]

    # Real estate (NOI / cap rate) and trade (multiple)
    ev_re = oth.loc["re_ebitda", y_first] / a.cap
    ev_tr = oth.loc["tr_ebitda", y_first] * a.x_t

    # SOTP bridge
    bs0 = HIST["bs_2025"]
    sotp = pd.Series({
        "Contracting (DCF)": ev_c,
        "Power (life-of-asset DCF, floor 0)": max(0.0, ev_p),   # abandonment option
        "Real estate (NOI / cap rate)": ev_re,
        "Trade (EV/EBITDA)": ev_tr,
    })
    gav = sotp.sum()
    bridge = pd.Series({
        "Gross asset value": gav,
        "Holding discount": -gav * a.hd,
        "+ Cash & financial investments": bs0["liq"],
        "- Borrowings": -bs0["debt"],
        "- Non-controlling interests": -bs0["nci_eq"],
    })
    eq_mkt = bridge.sum()
    eq_priv = eq_mkt * (1 - a.dlom)
    return dict(wacc_contracting=wc, wacc_power=wp, ev_contracting=ev_c, ev_contracting_exit=ev_c_exit,
                ev_power=ev_p, ev_re=ev_re, ev_trade=ev_tr, sotp=sotp, bridge=bridge,
                equity_marketable=eq_mkt, dlom=-eq_mkt * a.dlom, equity_private=eq_priv,
                per_share=eq_priv / a.shares, vs_listed=eq_priv / a.ref_mcap - 1,
                contracting_fcff=c["fcff"], power_fcff=p_fcff)


def sensitivity_wacc_g(a, con, val, steps=(-0.01, -0.005, 0, 0.005, 0.01)) -> pd.DataFrame:
    """Private equity value: contracting WACC (rows) × terminal growth (columns)."""
    w0 = val["wacc_contracting"]["wacc"]
    other_ev = val["sotp"].iloc[1:].sum()
    tail = val["bridge"].iloc[2:].sum()
    out = {}
    for dg in steps:
        g = a.g_c + dg
        col = {}
        for dw in steps:
            w = w0 + dw
            ev_c, _ = contracting_ev(a, con, w, g)
            col[f"{w:.1%}"] = ((ev_c + other_ev) * (1 - a.hd) + tail) * (1 - a.dlom)
        out[f"g={g:.1%}"] = col
    return pd.DataFrame(out)


# ---------------------------------------------------------------------------
# 9) RUN
# ---------------------------------------------------------------------------
def run(case: str = "base", a: Assumptions | None = None) -> dict:
    a = a or Assumptions()
    drv = build_drivers(case)
    con = contracting(a, drv)
    pw, plants = power(a, drv)
    oth = other_segments(a, con)
    fin = financials(a, con, pw, oth)
    val = valuation(a, con, pw, oth, fin)
    return dict(assumptions=a, drivers=drv, contracting=con, power=pw, plants=plants,
                other=oth, **fin, valuation=val)


def scenario_table() -> pd.DataFrame:
    rows = {}
    for case in ["best", "base", "worst"]:
        r = run(case); v = r["valuation"]
        rows[case.title()] = {
            "Backlog 2030E": r["contracting"].loc["end", 2030],
            "EBITDA 2026E": r["IS"].loc["ebitda", 2026],
            "Power EBITDA 2026E": r["power"].loc["ebitda", 2026],
            "Power generation 2026E (GWh)": r["power"].loc["gen_gwh", 2026],
            "Parent NI 2026E": r["IS"].loc["parent_ni", 2026],
            "Contracting EV": v["ev_contracting"],
            "Power EV": v["ev_power"],
            "Equity – private": v["equity_private"],
            "vs listed mcap (%)": v["vs_listed"] * 100,
        }
    return pd.DataFrame(rows)


def reconcile_with_excel(path: str, res: dict) -> pd.DataFrame:
    """Compare Python results with the values saved in the Excel model (saved in Base case)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    def find(sheet, label):
        ws = wb[sheet]
        for row in ws.iter_rows(min_col=3, max_col=3):
            if row[0].value and str(row[0].value).strip().startswith(label):
                return row[0].row
        raise KeyError(label)
    checks = [
        ("Contracting", "Closing backlog", res["contracting"].loc["end"]),
        ("Power", "Power EBITDA", res["power"].loc["ebitda"]),
        ("Financials", "EBITDA", res["IS"].loc["ebitda"]),
        ("Financials", "Attributable to parent", res["IS"].loc["parent_ni"]),
        ("Financials", "Cash & financial investments", res["BS"].loc["liq"]),
    ]
    out = []
    for sh, lab, s in checks:
        r = find(sh, lab)
        for col, y in zip("KLMNO", YEARS):
            xl = wb[sh][f"{col}{r}"].value
            out.append(dict(item=f"{sh}: {lab}", year=y, excel=xl, python=s[y], diff=s[y] - xl))
    r = find("Valuation", "EQUITY VALUE – PRIVATE")
    xl = wb["Valuation"][f"F{r}"].value
    out.append(dict(item="Equity value – private", year=2025, excel=xl, python=res["valuation"]["equity_private"],
                    diff=res["valuation"]["equity_private"] - xl))
    return pd.DataFrame(out)


def plot_sotp(val: dict, path: str = "sotp.png"):
    import matplotlib.pyplot as plt
    steps = list(val["sotp"].items()) + [("Net cash – NCI", val["bridge"].iloc[2:].sum()), ("DLOM", val["dlom"])]
    fig, ax = plt.subplots(figsize=(10, 5))
    cum = 0
    for i, (lab, v) in enumerate(steps):
        ax.bar(i, v, bottom=cum if v >= 0 else cum + v, color="#2F5597" if v >= 0 else "#C00000")
        ax.text(i, cum + v + 100 if v >= 0 else cum + v - 500, f"{v:,.0f}", ha="center", fontsize=9)
        cum += v
    ax.bar(len(steps), cum, color="#548235"); ax.text(len(steps), cum + 100, f"{cum:,.0f}", ha="center", fontsize=9, fontweight="bold")
    ax.set_xticks(range(len(steps) + 1), [s[0].split(" (")[0] for s in steps] + ["Equity (private)"], rotation=20, ha="right")
    ax.set_ylabel("$ MM"); ax.set_title("SOTP bridge – Base case (31-Dec-2025)")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout(); fig.savefig(path, dpi=150)
    return path


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--case", default="base", choices=["base", "best", "worst"])
    p.add_argument("--excel", help="path to the Excel model for reconciliation")
    p.add_argument("--out", default="holding_model_output.xlsx")
    p.add_argument("--plot", action="store_true")
    args = p.parse_args()

    pd.set_option("display.float_format", lambda x: f"{x:,.1f}")
    pd.set_option("display.width", 160)
    res = run(args.case)
    v = res["valuation"]

    print(f"\n=== CASE: {args.case.upper()} ===\n")
    print("Contracting\n", res["contracting"].loc[["beg", "new_orders", "revenue", "end", "ebitda", "d_cnwc"]], "\n")
    print("Power\n", res["power"].loc[["gen_gwh", "revenue", "realised_px", "ebitda", "capex"]], "\n")
    print("Income statement\n", res["IS"].loc[["revenue", "ebitda", "ebit", "pbt", "net_profit", "parent_ni"]], "\n")
    print("Balance sheet (check = 0)\n", res["BS"].loc[["liq", "ppe", "total_assets", "total_l_and_e", "check", "net_cash"]], "\n")
    print(f"WACC contracting {v['wacc_contracting']['wacc']:.2%} | power {v['wacc_power']['wacc']:.2%}")
    print("\nSOTP\n", v["sotp"].to_string(), "\n\nBridge\n", v["bridge"].to_string())
    print(f"\nEquity – marketable {v['equity_marketable']:,.0f} | DLOM {v['dlom']:,.0f} | "
          f"Equity – private {v['equity_private']:,.0f} | ${v['per_share']:.3f}/share | vs listed {v['vs_listed']:+.1%}")
    print("\nSensitivity (private equity, $MM): contracting WACC × g\n", sensitivity_wacc_g(res["assumptions"], res["contracting"], v).round(0))
    print("\nScenarios\n", scenario_table())

    if args.excel:
        rec = reconcile_with_excel(args.excel, res)
        print("\nReconciliation vs Excel (max |diff|):", f"{rec['diff'].abs().max():.6f}")
    with pd.ExcelWriter(args.out) as xw:
        for k in ["drivers", "contracting", "power", "plants", "other", "IS", "CF", "BS"]:
            res[k].to_excel(xw, sheet_name=k)
        scenario_table().to_excel(xw, sheet_name="scenarios")
        sensitivity_wacc_g(res["assumptions"], res["contracting"], v).to_excel(xw, sheet_name="sensitivity")
    print(f"\nTables written to {args.out}")
    if args.plot:
        print("Chart:", plot_sotp(v))
