"""
Corporate bonds vs market-linked debentures: after-tax return model
Term paper, Taxation of Financial Instruments (BM60201), Topic 7

Run order:  python model/fetch_data.py   (once; caches market data)
            python model/model.py        (this file -> results.json, figures, Excel)
            python model/validate.py     (checks -> validation.json, Validation sheet)

Instruments (Rs 10 lakh each, held 1 Dec 2026 - 1 Dec 2029, resident individual, new regime)
  A  Muthoot Fincorp secured NCD, Tranche I (Oct 2026), Series VI   - 36m, 9.10% annual
  B  Same issue, Series X                                          - 36m cumulative, Rs 1,298.91
  C  NHAI 7.39% tax-free bond 2031 (INE906B07EO8), bought and sold in the secondary market
  D  3-year principal-protected Nifty 50 MLD; final level = average of the 30- and 36-month
     closes (as in InCred's term sheets); participation set at fair value from issuer pricing
Back-tests on two real InCred Nifty MLDs (2021-24 and 2024-26).
All inputs and their sources are in inputs.py / data/sources.csv.
"""
import csv, json, math, os, sys
from datetime import date, timedelta
import numpy as np
from scipy.optimize import brentq
from scipy.stats import norm

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from inputs import *                       # noqa: F401,F403
import inputs as I
from tax import incremental_tax, marginal_rates, RULES, LTCG_RATE, LTCG_RATE_OLD

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
FIG = os.path.join(ROOT, "figures")
os.makedirs(FIG, exist_ok=True)
SCALE = INVEST / FV                      # Rs 10 lakh = 1,000 units of Rs 1,000
REGIMES = {"s76": "Current law: s.76 (slab rates)",
           "ltcg125": "Counterfactual: 12.5% (s.197 rate)",
           "ltcg10": "Counterfactual: 10% (pre-2023 rate)"}
REG_RATE = {"ltcg125": LTCG_RATE, "ltcg10": LTCG_RATE_OLD}


# ============================================================== data
def load_series(name):
    d, c = [], []
    with open(os.path.join(ROOT, "data", "raw", name)) as f:
        for r in csv.DictReader(f):
            d.append(date.fromisoformat(r["date"])); c.append(float(r["close"]))
    return np.array(d), np.array(c)


ND, NC = load_series("nifty50_daily.csv")
VD, VC = load_series("indiavix_daily.csv")
NIFTY_ON = dict(zip(ND, NC))


def close_on(d):
    """Official close on d (or the last trading day before d)."""
    i = np.searchsorted(ND, d, side="right") - 1
    return float(NC[i]), ND[i]


# ============================================================== generic helpers
def yf(d, d0=VAL_DATE):
    return (d - d0).days / 365.0


def xirr(flows):
    d0 = flows[0][0]
    f = lambda r: sum(c / (1 + r) ** ((d - d0).days / 365.0) for d, c in flows)
    return brentq(f, -0.99, 2.0)


def fy_start(d):
    return d.year if d.month >= 4 else d.year - 1


def after_tax(events, base, timing="paid", tds=0.10, rules_by_fy=None):
    """events: list of (date, cash, taxable_normal, taxable_special, special_rate).
    One taxable event per tax year (true for every instrument here).
    timing 'paid': tax paid on the event date.
    timing 'tds' : 10% TDS withheld on interest/MLD payouts on the event date, balance (or refund)
                   settled on 31 July after the tax year ends."""
    flows = []
    for d, cash, n, s, srate in events:
        rules = (rules_by_fy or {}).get(fy_start(d), RULES["2026-27"])
        tax = incremental_tax(base, add_normal=n, add_special=s, special_rate=srate or LTCG_RATE, rules=rules) \
            if (n or s) else 0.0
        if timing == "paid":
            flows.append((d, cash - tax))
        else:
            w = tds * n if n > 10_000 else 0.0
            flows.append((d, cash - w))
            settle = date(fy_start(d) + 1, 7, 31)
            flows.append((settle, -(tax - w)))
    flows.sort()
    return flows


# ============================================================== instruments (per Rs 10 lakh)
def ncd_annual_events():
    ev, c = [], NCD_COUPON * INVEST
    for k in (1, 2, 3):
        d = date(VAL_DATE.year + k, VAL_DATE.month, VAL_DATE.day)
        ev.append((d, c + (INVEST if k == 3 else 0), c, 0.0, None))
    return ev


def ncd_cum_events(accrual=False):
    m = NCD_CUM_MATURITY * SCALE
    if not accrual:
        return [(END_DATE, m, m - INVEST, 0.0, None)]
    y = (NCD_CUM_MATURITY / FV) ** (1 / 3) - 1          # accrual basis: tax the accretion each year
    ev, prev = [], INVEST
    for k in (1, 2, 3):
        d = date(VAL_DATE.year + k, VAL_DATE.month, VAL_DATE.day)
        val = INVEST * (1 + y) ** k
        ev.append((d, m if k == 3 else 0.0, val - prev, 0.0, None)); prev = val
    return ev


def tfb_flows(after, conv="oct"):
    md = TFB_MATURITY
    out, cpn = [], TFB_COUPON * FV
    if conv == "oct":
        mo, dy = TFB_COUPON_MONTH_DAY
        for y in range(after.year, md.year):
            d = date(y, mo, dy)
            if d > after:
                out.append((d, cpn))
        out.append((md, FV + cpn * (md - date(md.year - 1, mo, dy)).days / 365.0))
    else:                                               # 9 March convention (sensitivity)
        for y in range(after.year, md.year + 1):
            d = date(y, md.month, md.day)
            if d > after:
                out.append((d, cpn + (FV if d == md else 0.0)))
    return out


def tfb_accrued(on, conv="oct"):
    if conv == "oct":
        mo, dy = TFB_COUPON_MONTH_DAY
        last = date(on.year if on >= date(on.year, mo, dy) else on.year - 1, mo, dy)
    else:
        md = TFB_MATURITY
        last = date(on.year if on >= date(on.year, md.month, md.day) else on.year - 1, md.month, md.day)
    return TFB_COUPON * FV * (on - last).days / 365.0


def tfb_dirty(on, ytm, conv="oct"):
    return sum(c / (1 + ytm) ** ((d - on).days / 365.0) for d, c in tfb_flows(on, conv))


def tfb_clean(on, ytm, conv="oct"):
    return tfb_dirty(on, ytm, conv) - tfb_accrued(on, conv)


def tfb_after_tax(base, y_buy=TFB_YTM, y_sell=TFB_YTM, conv="oct", offset=False):
    """Buy dirty at VAL_DATE, sell dirty at END_DATE. Coupons exempt. The capital gain/loss is
    computed on clean prices (accrued interest is part of the exempt coupon), is long-term
    (held > 12 months, listed) and taxed at 12.5% under s.197; a loss is set off against the
    investor's other long-term gains if offset=True."""
    pb, ps = tfb_dirty(VAL_DATE, y_buy, conv), tfb_dirty(END_DATE, y_sell, conv)
    units = math.floor(INVEST / pb)                     # whole bonds bought with Rs 10 lakh
    cash = INVEST - units * pb                          # residual cash, held uninvested
    gain = (tfb_clean(END_DATE, y_sell, conv) - tfb_clean(VAL_DATE, y_buy, conv)) * units
    flows = [(VAL_DATE, -INVEST)]
    flows += [(d, c * units) for d, c in tfb_flows(VAL_DATE, conv) if d <= END_DATE]
    if gain >= 0:
        tax = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE)
    else:
        tax = -(-gain) * marginal_rates(base)[1] if offset else 0.0
    flows.append((END_DATE, ps * units + cash - tax))
    return xirr(flows), pb, ps, gain


# ---------------------------------------------------------------- D: the MLD
def mld_value(R_avg, part):
    """Redemption per Rs 10 lakh; R_avg = averaged final level / initial - 1."""
    return INVEST * (1 + part * max(0.0, R_avg))


def mld_tax(gain, base, regime):
    if gain <= 0:
        return 0.0
    if regime == "s76":
        return incremental_tax(base, add_normal=gain)
    return incremental_tax(base, add_special=gain, special_rate=REG_RATE[regime])


YRS = (END_DATE - VAL_DATE).days / 365.0


def mld_irr(R_avg, part, base, regime):
    v = mld_value(R_avg, part)
    net = v - mld_tax(v - INVEST, base, regime)
    return (net / INVEST) ** (1 / YRS) - 1


def irr_events(events, base, timing="paid"):
    return xirr([(VAL_DATE, -INVEST)] + after_tax(events, base, timing))


# ============================================================== market calibration
logr = np.diff(np.log(NC))
mu_d, sd_d = logr.mean(), logr.std(ddof=1)
HIST = dict(start=str(ND[0]), end=str(ND[-1]), n=int(len(logr)),
            mu_log_ann=float(mu_d * 252), vol_ann=float(sd_d * math.sqrt(252)),
            cagr=float((NC[-1] / NC[0]) ** (365 / (ND[-1] - ND[0]).days) - 1))
cut = ND[-1] - timedelta(days=365 * VOL_WINDOW_YEARS)
w = logr[ND[1:] > cut]
VOL10 = float(w.std(ddof=1) * math.sqrt(252))
VIX_NOW = float(VC[-1]); VIX_AVG10 = float(VC[VD > cut].mean())
NIFTY_NOW, NIFTY_NOW_DATE = float(NC[-1]), ND[-1]

# ---------------------------------------------------------------- issuer pricing (risk-neutral)
R_CONT = math.log(1 + GSEC3)
Q_CONT = math.log(1 + DIV_YIELD)
T_OBS = [m / 12 for m in MLD_OBS_MONTHS]
rng = np.random.default_rng(SEED)


def rn_avg_call(sigma, r=R_CONT, q=Q_CONT, n=400_000, seed=SEED):
    """Value (per 1 of notional) of max(0, avg(S_t1, S_t2)/S0 - 1) under GBM, with standard error."""
    g = np.random.default_rng(seed)
    t1, t2 = T_OBS
    z1, z2 = g.standard_normal(n), g.standard_normal(n)
    x1 = (r - q - 0.5 * sigma ** 2) * t1 + sigma * math.sqrt(t1) * z1
    x2 = x1 + (r - q - 0.5 * sigma ** 2) * (t2 - t1) + sigma * math.sqrt(t2 - t1) * z2
    pay = np.maximum(0.5 * (np.exp(x1) + np.exp(x2)) - 1.0, 0.0) * math.exp(-r * t2)
    return float(pay.mean()), float(pay.std(ddof=1) / math.sqrt(n))


def bs_call(S, K, r, q, s, t):
    d1 = (math.log(S / K) + (r - q + 0.5 * s * s) * t) / (s * math.sqrt(t))
    return S * math.exp(-q * t) * norm.cdf(d1) - K * math.exp(-r * t) * norm.cdf(d1 - s * math.sqrt(t))


def fair_participation(sigma, funding, fee=STRUCT_FEE):
    zcb = 1 / (1 + funding) ** 3
    c, _ = rn_avg_call(sigma)
    return (1 - zcb - fee) / c, zcb, c


SIGMA = VOL10
PART, ZCB, CALL_AVG = fair_participation(SIGMA, AA3)
issuer = {"sigma": SIGMA, "r_cont": R_CONT, "q_cont": Q_CONT, "funding_AA3": AA3, "zcb": ZCB,
          "avg_call": CALL_AVG, "atm_call_bs_3y": bs_call(1, 1, R_CONT, Q_CONT, SIGMA, 3),
          "fee": STRUCT_FEE, "budget": 1 - ZCB - STRUCT_FEE, "participation": PART,
          "participation_gross": (1 - ZCB) / CALL_AVG}
issuer["grid"] = [{"sigma": s, **{k: fair_participation(s, f)[0] for k, f in
                                  (("AAA", AAA3), ("AA", AA3), ("A", A3))}}
                  for s in (0.13, 0.16, SIGMA, 0.19, 0.22)]

# ============================================================== 1. deterministic grid by investor
SCEN = [-0.20, 0.0, 0.10, 0.25, 0.40, 0.60]
grid = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    slab, l125, l10 = marginal_rates(base)
    row = {"investor": lab, "base": base, "mr_slab": slab, "mr_ltcg125": l125, "mr_ltcg10": l10,
           "A": irr_events(ncd_annual_events(), base),
           "B": irr_events(ncd_cum_events(), base),
           "C": tfb_after_tax(base)[0]}
    for R in SCEN:
        for g in REGIMES:
            row[f"D_{g}_{R:+.0%}"] = mld_irr(R, PART, base, g)
    grid.append(row)
pretax = {"A": irr_events(ncd_annual_events(), 0), "B": (NCD_CUM_MATURITY / FV) ** (1 / YRS) - 1,
          "C": tfb_after_tax(0, offset=False)[0],
          "D": {f"{R:+.0%}": mld_irr(R, PART, 0, "s76") for R in SCEN}}
# for a zero-tax reference use an investor with no other income
pretax["A"] = xirr([(VAL_DATE, -INVEST)] + [(d, c) for d, c, *_ in ncd_annual_events()])
pretax["C"] = xirr([(VAL_DATE, -tfb_dirty(VAL_DATE, TFB_YTM) * SCALE)] +
                   [(d, c * SCALE) for d, c in tfb_flows(VAL_DATE) if d <= END_DATE] +
                   [(END_DATE, tfb_dirty(END_DATE, TFB_YTM) * SCALE)])
_, TFB_PB, TFB_PS, TFB_GAIN = tfb_after_tax(INVESTORS[2])

# ============================================================== 2. break-even averaged Nifty return vs A
be = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    target = irr_events(ncd_annual_events(), base)
    row = {"investor": lab, "ncd_at": target}
    for g in REGIMES:
        row[g] = brentq(lambda R: mld_irr(R, PART, base, g) - target, 0.0, 5.0)
    be.append(row)

wedge = [{"investor": lab, **{g: (mld_irr(0.25, PART, b, g) - irr_events(ncd_annual_events(), b)) * 1e4
                              for g in REGIMES}} for b, lab in zip(INVESTORS, INVESTOR_LABELS)]

# ---- break-even against the cumulative NCD (same payment date as the MLD)
for base, b in zip(INVESTORS, be):
    tB = irr_events(ncd_cum_events(), base)
    b["ncd_cum_at"] = tB
    for g in REGIMES:
        b["vsB_" + g] = brentq(lambda R: mld_irr(R, PART, base, g) - tB, 0.0, 5.0)

# ---- NHAI: after-tax IRR under yield scenarios, and the yield at which C matches A and B
tfb_scen = []
for y in TFB_YTM_SCEN:
    tfb_scen.append({"ytm": y, **{lab: tfb_after_tax(b, y_buy=y, y_sell=y)[0] for b, lab in zip(INVESTORS, INVESTOR_LABELS)}})
tfb_thr = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    tA, tB = irr_events(ncd_annual_events(), base), irr_events(ncd_cum_events(), base)
    f = lambda y, t: tfb_after_tax(base, y_buy=y, y_sell=y)[0] - t
    tfb_thr.append({"investor": lab, "A": tA, "B": tB,
                    "y_vs_A": brentq(lambda y: f(y, tA), 0.02, 0.15),
                    "y_vs_B": brentq(lambda y: f(y, tB), 0.02, 0.15)})

# ---- terminal wealth on 1 Dec 2029: interim cash reinvested at the 3-year G-sec yield, taxed at the slab rate
def terminal(flows, base):
    r = GSEC3 * (1 - marginal_rates(base)[0])
    return sum(c * (1 + r) ** ((END_DATE - d).days / 365.0) for d, c in flows if d > VAL_DATE)


def tfb_flows_after_tax(base, y=TFB_YTM):
    pb, ps = tfb_dirty(VAL_DATE, y), tfb_dirty(END_DATE, y)
    units = math.floor(INVEST / pb); cash = INVEST - units * pb
    gain = (tfb_clean(END_DATE, y) - tfb_clean(VAL_DATE, y)) * units
    tax = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE) if gain > 0 else 0.0
    fl = [(d, c * units) for d, c in tfb_flows(VAL_DATE) if d <= END_DATE]
    fl.append((END_DATE, ps * units + cash - tax))
    return fl


wealth = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    v = mld_value(0.25, PART)
    wealth.append({"investor": lab, "reinvest_rate": GSEC3 * (1 - marginal_rates(base)[0]),
                   "A": terminal(after_tax(ncd_annual_events(), base), base),
                   "B": terminal(after_tax(ncd_cum_events(), base), base),
                   "C": terminal(tfb_flows_after_tax(base), base),
                   "D25": v - mld_tax(v - INVEST, base, "s76")})

# ============================================================== 3. Monte Carlo (real-world)
N = N_SIM
blocks_needed = int(round(MLD_OBS_MONTHS[-1] / 12 * 252 / BLOCK_DAYS))       # 12 blocks of 63 days
blk_obs1 = int(round(MLD_OBS_MONTHS[0] / 12 * 252 / BLOCK_DAYS))             # 10 blocks
cs = np.concatenate([[0.0], np.cumsum(logr)])
starts = rng.integers(0, len(logr) - BLOCK_DAYS, size=(N, blocks_needed))
bsum = cs[starts + BLOCK_DAYS] - cs[starts]
x1, x2 = bsum[:, :blk_obs1].sum(1), bsum.sum(1)
R_boot = 0.5 * (np.exp(x1) + np.exp(x2)) - 1
z1, z2 = rng.standard_normal(N), rng.standard_normal(N)
t1, t2 = T_OBS
g1 = mu_d * 252 * t1 + sd_d * math.sqrt(252 * t1) * z1
g2 = g1 + mu_d * 252 * (t2 - t1) + sd_d * math.sqrt(252 * (t2 - t1)) * z2
R_gbm = 0.5 * (np.exp(g1) + np.exp(g2)) - 1
# overlapping historical 3-year (point-to-point and averaged) returns, for the figure
lag36, lag30 = 756, 630
R_hist = NC[lag36:] / NC[:-lag36] - 1
R_hist_avg = 0.5 * (NC[lag30:len(NC) - (lag36 - lag30)] + NC[lag36:]) / NC[:-lag36] - 1

# tax lookup tables (tax is piecewise linear in the gain) -> fast vectorised after-tax values
GAIN_GRID = np.linspace(0, INVEST * PART * 4, 4001)
default_flag = rng.random(N) < CDR3["AA"]
default_t = rng.uniform(0.25, 3.0, N)


def mc_stats(R, base, regime):
    tax_tab = np.array([mld_tax(gv, base, regime) for gv in GAIN_GRID])
    v = INVEST * (1 + PART * np.maximum(R, 0))
    net = v - np.interp(v - INVEST, GAIN_GRID, tax_tab)
    at = (net / INVEST) ** (1 / YRS) - 1
    at_d = np.where(default_flag, RECOVERY ** (1 / default_t) - 1, at)      # issuer default
    return at, at_d


def ncd_default_adjusted(events_fn, base, cdr, rec=RECOVERY):
    """IRR of expected after-tax cash flows with constant hazard (CRISIL 3-yr CDR) and recovery
    of rec x face at the next payment date. No tax relief is assumed on the credit loss."""
    lam = -math.log(1 - cdr) / 3
    flows = after_tax(events_fn(), base)
    out, prev_t = [(VAL_DATE, -INVEST)], 0.0
    for d, c in flows:
        t = yf(d)
        s_prev, s = math.exp(-lam * prev_t), math.exp(-lam * t)
        out.append((d, s * c + (s_prev - s) * rec * INVEST)); prev_t = t
    return xirr(out)


mc = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    a_at = irr_events(ncd_annual_events(), base)
    a_def = ncd_default_adjusted(ncd_annual_events, base, CDR3["AA"])
    for src, R in (("bootstrap", R_boot), ("gbm", R_gbm)):
        for g in REGIMES:
            at, at_d = mc_stats(R, base, g)
            mc.append({"investor": lab, "model": src, "regime": g, "ncd_at": a_at, "ncd_at_def": a_def,
                       "mean": float(at.mean()), "median": float(np.median(at)), "p5": float(np.percentile(at, 5)),
                       "p95": float(np.percentile(at, 95)), "prob_beats_ncd": float((at > a_at).mean()),
                       "mean_def": float(at_d.mean()), "prob_beats_ncd_def": float((at_d > a_def).mean())})
mc_summary = {"boot_median_R": float(np.median(R_boot)), "boot_p_nonpos": float((R_boot <= 0).mean()),
              "gbm_median_R": float(np.median(R_gbm)), "gbm_p_nonpos": float((R_gbm <= 0).mean()),
              "hist_median_R": float(np.median(R_hist_avg)), "hist_p_nonpos": float((R_hist_avg <= 0).mean()),
              "hist_windows": int(len(R_hist_avg)), "n_sim": N, "default_rate_sim": float(default_flag.mean())}
for b in be:
    b["p_hist_above_s76"] = float((R_hist_avg > b["s76"]).mean())
    b["p_hist_above_ltcg10"] = float((R_hist_avg > b["ltcg10"]).mean())

# default-adjusted fixed income
credit = []
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    credit.append({"investor": lab,
                   "A": irr_events(ncd_annual_events(), base),
                   "A_def": ncd_default_adjusted(ncd_annual_events, base, CDR3["AA"]),
                   "B_def": ncd_default_adjusted(ncd_cum_events, base, CDR3["AA"]),
                   "C": tfb_after_tax(base)[0]})

# ============================================================== 4. back-test 1: InCred MLD 2021-24
def rounded_avg(dates, step):
    lv = []
    for d in dates:
        c, actual = close_on(d)
        lv.append((str(d), str(actual), c, math.ceil(c / step) * step))
    return lv, sum(x[3] for x in lv) / len(lv)


b1 = I.BT1
ini_lv, ini = rounded_avg(b1["initial_dates"], b1["round_up"])
fin_lv, fin = rounded_avg(b1["final_dates"], b1["round_up"])
perf = fin / ini - 1
rules_2425 = {2024: RULES["2024-25"]}
bt1 = {"initial_levels": ini_lv, "final_levels": fin_lv, "initial": ini, "final": fin, "nifty_perf": perf,
       "years": (b1["maturity"] - b1["allot"]).days / 365.0, "rows": []}
for pr in b1["pr"]:
    coupon = pr * perf if fin > (1 + b1["min_coupon"]) * ini else b1["min_coupon"]
    gain = coupon * INVEST
    bt1[f"coupon_pr{int(pr*100)}"] = coupon
    for base, lab in zip(INVESTORS, INVESTOR_LABELS):
        r = RULES["2024-25"]
        t_exp = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE_OLD, rules=r)
        t_125 = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE, rules=r)
        t_act = incremental_tax(base, add_normal=gain, rules=r)
        x = lambda tax: xirr([(b1["allot"], -INVEST), (b1["maturity"], INVEST + gain - tax)])
        bt1["rows"].append({"pr": pr, "investor": lab, "gain": gain, "tax_expected_10": t_exp,
                            "tax_ltcg125": t_125, "tax_actual_50AA": t_act, "extra_tax": t_act - t_exp,
                            "xirr_pretax": x(0), "xirr_expected": x(t_exp), "xirr_actual": x(t_act)})
bt1["min_coupon_xirr"] = xirr([(b1["allot"], -INVEST), (b1["maturity"], INVEST * (1 + b1["min_coupon"]))])

# ============================================================== 5. back-test 2: InCred 1.5x Accelerator 2024-26
b2 = I.BT2


def accel(initial_dates, final_dates):
    i_ = [close_on(d) for d in initial_dates]
    f_ = [close_on(d) for d in final_dates]
    ini_, fin_ = float(np.mean([c for c, _ in i_])), float(np.mean([c for c, _ in f_]))
    perf_ = fin_ / ini_ - 1
    return i_, f_, ini_, fin_, perf_, min(b2["cap"], b2["part"] * max(0.0, perf_))


i2, f2, ini2, fin2, perf2, pay2 = accel(b2["initial_dates"], b2["final_dates"])           # KID: single dates
_, _, ini2b, fin2b, perf2b, pay2b = accel(b2["brochure_initial"], b2["brochure_final"])  # brochure: averages
nc = I.BT2_NCD
bt2 = {"initial_levels": [(str(d), c) for c, d in i2], "final_levels": [(str(d), c) for c, d in f2],
       "initial": ini2, "final": fin2, "nifty_perf": perf2, "payoff": pay2,
       "brochure": {"initial": ini2b, "final": fin2b, "nifty_perf": perf2b, "payoff": pay2b},
       "ncd": nc, "years": (b2["maturity"] - b2["allot"]).days / 365.0, "rows": []}
for base, lab in zip(INVESTORS, INVESTOR_LABELS):
    row = {"investor": lab}
    for key, pay in (("", pay2), ("_brochure", pay2b)):
        gain = pay * INVEST
        t_act = incremental_tax(base, add_normal=gain)
        t_10 = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE_OLD)
        t_125 = incremental_tax(base, add_special=gain, special_rate=LTCG_RATE)
        x = lambda tax: xirr([(b2["allot"], -INVEST), (b2["maturity"], INVEST + gain - tax)])
        row.update({"xirr_pretax" + key: x(0), "xirr_s76" + key: x(t_act), "xirr_ltcg10" + key: x(t_10),
                    "xirr_ltcg125" + key: x(t_125), "tax_s76" + key: t_act})
    # Muthoot Series VII: cumulative, taxed in FY 2025-26; proceeds reinvested to the MLD's payment date
    m = nc["maturity_amount"] * SCALE
    t_n = incremental_tax(base, add_normal=m - INVEST)
    r_after = nc["reinvest"] * (1 - marginal_rates(base)[0])
    final = (m - t_n) * (1 + r_after) ** ((b2["maturity"] - nc["maturity"]).days / 365.0)
    row["ncd_pretax"] = xirr([(nc["allot"], -INVEST), (nc["maturity"], m)])
    row["ncd_at"] = xirr([(nc["allot"], -INVEST), (b2["maturity"], final)])
    row["ncd_at_own_dates"] = xirr([(nc["allot"], -INVEST), (nc["maturity"], m - t_n)])
    bt2["rows"].append(row)

# ============================================================== 6. sensitivities
sens = {}
mid = INVESTORS[2]                                                 # Rs 30 L investor (30% slab)
sens["tfb_exit_yield"] = [{"exit_ytm": y, "irr_30L": tfb_after_tax(mid, y_sell=y)[0],
                           "irr_30L_offset": tfb_after_tax(mid, y_sell=y, offset=True)[0]}
                          for y in (TFB_YTM - 0.01, TFB_YTM, TFB_YTM + 0.01)]
sens["tfb_buy_yield"] = [{"ytm": y, **{lab: tfb_after_tax(b, y_buy=y, y_sell=y)[0]
                                       for b, lab in zip(INVESTORS, INVESTOR_LABELS)}}
                         for y in (0.0525, TFB_YTM, 0.0665)]
sens["tfb_march_convention"] = {lab: tfb_after_tax(b, conv="mar")[0] for b, lab in zip(INVESTORS, INVESTOR_LABELS)}
sens["cum_accrual"] = {lab: {"receipt": irr_events(ncd_cum_events(), b), "accrual": irr_events(ncd_cum_events(True), b)}
                       for b, lab in zip(INVESTORS, INVESTOR_LABELS)}
sens["tds_timing"] = {lab: {"A_paid": irr_events(ncd_annual_events(), b),
                            "A_tds": irr_events(ncd_annual_events(), b, "tds"),
                            "D25_s76_paid": mld_irr(0.25, PART, b, "s76")}
                      for b, lab in zip(INVESTORS, INVESTOR_LABELS)}
sens["participation"] = [{"part": pt, **{lab: brentq(lambda R: mld_irr(R, pt, b, "s76")
                                                      - irr_events(ncd_annual_events(), b), 0, 9)
                                         for b, lab in zip(INVESTORS, INVESTOR_LABELS)}}
                         for pt in (1.0, round(PART, 2), 1.5)]
# lumpy-income effect: Rs 10 L investor, rebate cliff
sens["rebate_cliff"] = {"mld_gain_at_25": INVEST * PART * 0.25,
                        "tax_lump": incremental_tax(INVESTORS[0], add_normal=INVEST * PART * 0.25),
                        "tax_if_spread": 3 * incremental_tax(INVESTORS[0], add_normal=INVEST * PART * 0.25 / 3)}

# ============================================================== 7. worked example (Rs 30 L investor) for the paper
def worked_example(base=INVESTORS[2], R=0.25):
    ex = {"base": base}
    rows = []
    for d, cash, n, s, _ in ncd_annual_events():
        t = incremental_tax(base, add_normal=n)
        rows.append([str(d), cash, n, t, cash - t])
    ex["A"] = {"rows": rows, "irr": irr_events(ncd_annual_events(), base)}
    d, cash, n, s, _ = ncd_cum_events()[0]
    t = incremental_tax(base, add_normal=n)
    ex["B"] = {"rows": [[str(d), cash, n, t, cash - t]], "irr": irr_events(ncd_cum_events(), base)}
    irr_c, pb, ps, gain = tfb_after_tax(base)          # all-slab investor: loss not set off immediately
    units = math.floor(INVEST / pb); cash = INVEST - units * pb
    rows = [[str(VAL_DATE), -INVEST, 0.0, 0.0, -INVEST]]
    rows += [[str(dd), c * units, 0.0, 0.0, c * units] for dd, c in tfb_flows(VAL_DATE) if dd <= END_DATE]
    rows.append([str(END_DATE), ps * units + cash, gain, 0.0, ps * units + cash])
    ex["C"] = {"rows": rows, "irr": irr_c, "clean_buy": tfb_clean(VAL_DATE, TFB_YTM), "clean_sell": tfb_clean(END_DATE, TFB_YTM),
               "accrued_buy": tfb_accrued(VAL_DATE), "accrued_sell": tfb_accrued(END_DATE), "units": units, "cash": cash,
               "dirty_buy": pb, "irr_offset": tfb_after_tax(base, offset=True)[0]}
    v = mld_value(R, PART)
    t = mld_tax(v - INVEST, base, "s76")
    ex["D"] = {"R": R, "rows": [[str(END_DATE), v, v - INVEST, t, v - t]], "irr": mld_irr(R, PART, base, "s76"),
               "irr_ltcg10": mld_irr(R, PART, base, "ltcg10"), "tax_ltcg10": mld_tax(v - INVEST, base, "ltcg10")}
    return ex


worked = worked_example()

# ============================================================== write results
out = {"inputs": {k: (str(v["value"]) if isinstance(v["value"], (date, dict, tuple, list)) else v["value"])
                  for k, v in I.P.items()},
       "market": {"hist": HIST, "vol10": VOL10, "vix_now": VIX_NOW, "vix_avg10": VIX_AVG10,
                  "nifty_now": NIFTY_NOW, "nifty_now_date": str(NIFTY_NOW_DATE)},
       "issuer": issuer, "part": PART, "grid": grid, "pretax": pretax,
       "tfb": {"ytm": TFB_YTM, "dirty_buy": TFB_PB, "dirty_sell": TFB_PS,
               "clean_buy": tfb_clean(VAL_DATE, TFB_YTM), "clean_sell": tfb_clean(END_DATE, TFB_YTM),
               "cap_gain_per_10L": TFB_GAIN},
       "breakeven": be, "wedge_bp_at_plus25": wedge, "monte_carlo": mc, "mc_summary": mc_summary,
       "credit": credit, "backtest1": bt1, "backtest2": bt2, "sensitivity": sens, "worked": worked,
       "tfb_scen": tfb_scen, "tfb_thr": tfb_thr, "wealth": wealth, "yrs": YRS}
with open(os.path.join(HERE, "results.json"), "w") as f:
    json.dump(out, f, indent=1, default=str)
with open(os.path.join(ROOT, "data", "parameters.csv"), "w", newline="", encoding="utf-8") as f:
    wtr = csv.writer(f); wtr.writerow(["parameter", "value", "unit", "source_id", "note"])
    for k, v in I.P.items():
        wtr.writerow([k, v["value"], v["unit"], v["source"], v["note"]])

# ============================================================== figures
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
# palette of the BTP report: forest, moss, sage, grey, charcoal
C = ["#2B5748", "#618764", "#9CB080", "#8C8C8C", "#273338", "#7D8F69"]
# Georgia is a per-glyph fallback: macOS Times New Roman has no ₹ (the Windows one does).
plt.rcParams.update({"font.family": ["Times New Roman", "Georgia"], "font.serif": ["Times New Roman"], "font.size": 9.5, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.edgecolor": "#888", "axes.grid": True,
                     "grid.color": "#DDE3D6", "grid.linewidth": 0.6, "axes.axisbelow": True})
labs = [l.replace("Rs ", "₹") for l in INVESTOR_LABELS]
x = np.arange(len(labs))

fig, ax = plt.subplots(figsize=(7.2, 3.4))
series = [("A  NCD, annual (9.10%)", [r["A"] for r in grid]), ("B  NCD, cumulative", [r["B"] for r in grid]),
          ("C  NHAI tax-free bond", [r["C"] for r in grid]), ("D  MLD, Nifty +25%, s.76", [r["D_s76_+25%"] for r in grid])]
wd = 0.19
for i, (n, v) in enumerate(series):
    ax.bar(x + (i - 1.5) * wd, np.array(v) * 100, wd - 0.02, label=n, color=C[[0, 1, 3, 4][i]], zorder=3)
ax.set_xticks(x, labs); ax.set_xlabel("Investor's other taxable income (per year)")
ax.set_ylabel("After-tax IRR (% p.a.)"); ax.set_ylim(0, 13)
ax.legend(frameon=False, ncol=2, fontsize=8, loc="upper right")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig1_irr_by_investor.png"), dpi=220); plt.close(fig)

fig, ax = plt.subplots(figsize=(7.2, 3.2))
for i, g in enumerate(["ltcg10", "ltcg125", "s76"]):
    ax.bar(x + (i - 1) * 0.26, [r[g] * 100 for r in be], 0.24, color=[C[3], C[2], C[0]][i], label=REGIMES[g], zorder=3)
ax.set_xticks(x, labs); ax.set_ylabel("Break-even 3-yr Nifty return (%)")
ax.set_xlabel("Investor's other taxable income (per year)")
ax.set_ylim(0, max(r["s76"] for r in be) * 100 * 1.35)
ax.legend(frameon=False, fontsize=8, loc="upper center", ncol=2)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig2_breakeven.png"), dpi=220); plt.close(fig)

b = INVESTORS[4]
Rs = np.linspace(-0.3, 0.8, 200)
fig, ax = plt.subplots(figsize=(7.2, 3.4))
for i, g in enumerate(["ltcg10", "ltcg125", "s76"]):
    ax.plot(Rs * 100, [mld_irr(r, PART, b, g) * 100 for r in Rs], lw=2, color=[C[3], C[2], C[0]][i],
            label="MLD: " + REGIMES[g])
ax.axhline(irr_events(ncd_annual_events(), b) * 100, color=C[4], lw=1.8, ls="--", label="A  NCD annual, after tax")
ax.axhline(tfb_after_tax(b)[0] * 100, color="#555", lw=1.4, ls=":", label="C  NHAI tax-free bond")
ax.set_xlabel("Nifty 50 return over 3 years, averaged final fixing (%)"); ax.set_ylabel("After-tax IRR (% p.a.)")
ax.legend(frameon=False, fontsize=8, loc="upper left")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig3_mld_payoff.png"), dpi=220); plt.close(fig)

fig, ax = plt.subplots(figsize=(7.2, 3.2))
ax.hist(R_hist_avg * 100, bins=70, color=C[2], edgecolor="white", linewidth=0.3, zorder=3,
        label=f"Historical 3-yr Nifty returns ({len(R_hist_avg):,} overlapping windows, {ND[0].year}-{ND[-1].year})")
s76_be = np.mean([r["s76"] for r in be]) * 100
ax.axvline(s76_be, color=C[0], lw=2, label=f"Break-even, current law (~{s76_be:.0f}%)")
ax.axvline(be[-1]["ltcg10"] * 100, color=C[3], lw=2, ls="--", label=f"Break-even, counterfactual 10%, ₹3 Cr investor ({be[-1]['ltcg10']*100:.0f}%)")
ax.axvline(0, color="#555", lw=1, ls=":")
ax.set_xlabel("3-year Nifty 50 price return, averaged final fixing (%)"); ax.set_ylabel("Number of windows")
ax.set_ylim(0, ax.get_ylim()[1] * 1.55)
ax.legend(frameon=False, fontsize=7.5, loc="upper right")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig4_hist_returns.png"), dpi=220); plt.close(fig)

fig, ax = plt.subplots(figsize=(7.2, 3.2))
rows100 = [r for r in bt1["rows"] if r["pr"] == 1.0]
ax.bar(x - 0.2, [r["xirr_expected"] * 100 for r in rows100], 0.38, color=C[3], label="Tax expected at purchase (10%)", zorder=3)
ax.bar(x + 0.2, [r["xirr_actual"] * 100 for r in rows100], 0.38, color=C[0], label="Tax actually due (s.50AA, slab)", zorder=3)
ax.axhline(rows100[0]["xirr_pretax"] * 100, color="#555", lw=1, ls=":", label="Pre-tax XIRR")
ax.set_xticks(x, labs); ax.set_ylabel("After-tax XIRR (% p.a.)"); ax.set_xlabel("Investor's other taxable income (per year)")
ax.set_ylim(0, rows100[0]["xirr_pretax"] * 100 * 1.3)
ax.legend(frameon=False, fontsize=8, loc="upper center", ncol=3, bbox_to_anchor=(0.5, 1.0))
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig5_backtest_incred2021.png"), dpi=220); plt.close(fig)

for old in ("fig1_irr_by_bracket.png",):
    p_old = os.path.join(FIG, old)
    if os.path.exists(p_old):
        os.remove(p_old)

# ============================================================== Excel workbook
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
wb = Workbook(); ws = wb.active; ws.title = "Inputs"
ws.append(["Parameter", "Value", "Unit", "Source id", "Note"])
for k, v in I.P.items():
    val = v["value"]
    ws.append([k, val if isinstance(val, (int, float)) else str(val), v["unit"], v["source"], v["note"]])
src = wb.create_sheet("Sources")
with open(os.path.join(ROOT, "data", "sources.csv"), encoding="utf-8") as f:
    for r in csv.reader(f):
        src.append(r)


def sheet(name, rows):
    s = wb.create_sheet(name)
    if not rows:
        return s
    s.append(list(rows[0].keys()))
    for r in rows:
        s.append([v if isinstance(v, (int, float, str)) else str(v) for v in r.values()])
    return s


sheet("After-tax IRR grid", grid)
sheet("Breakeven", be)
sheet("Monte Carlo", mc)
sheet("Credit-adjusted", credit)
sheet("Backtest InCred 2021", bt1["rows"])
sheet("Backtest Accelerator", bt2["rows"])
sheet("Issuer pricing", issuer["grid"])
s = wb.create_sheet("Market data")
for k, v in {**HIST, "vol10": VOL10, "vix_now": VIX_NOW, "vix_avg10": VIX_AVG10, "nifty_now": NIFTY_NOW}.items():
    s.append([k, v])
for k, v in {k: v for k, v in issuer.items() if k != "grid"}.items():
    s.append([k, v])
for s in wb.worksheets:
    for c in s[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DCE6F1")
    for col in s.columns:
        s.column_dimensions[col[0].column_letter].width = 20
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, float):
                c.number_format = "0.00%" if abs(c.value) < 5 else "#,##0.00"
wb.save(os.path.join(HERE, "Model_Results.xlsx"))

print(f"participation {PART:.3f} (gross {issuer['participation_gross']:.3f}), sigma {SIGMA:.4f}, "
      f"avg call {CALL_AVG:.4f}, zcb {ZCB:.4f}")
print("hist", json.dumps(HIST)); print("VIX now", VIX_NOW, "avg10", round(VIX_AVG10, 2))
for r in grid:
    print(f"{r['investor']:>9} A {r['A']:.4f} B {r['B']:.4f} C {r['C']:.4f} D+25 {r['D_s76_+25%']:.4f} "
          f"mr {r['mr_slab']:.4f}/{r['mr_ltcg125']:.4f}")
for r in be:
    print(f"BE {r['investor']:>9} s76 {r['s76']:.4f} l125 {r['ltcg125']:.4f} l10 {r['ltcg10']:.4f} "
          f"p_hist {r['p_hist_above_s76']:.3f}/{r['p_hist_above_ltcg10']:.3f}")
print("mc", json.dumps(mc_summary))
for m in mc:
    if m["model"] == "bootstrap" and m["regime"] in ("s76", "ltcg10"):
        print(f"MC {m['investor']:>9} {m['regime']:7} med {m['median']:.4f} P {m['prob_beats_ncd']:.3f} "
              f"Pdef {m['prob_beats_ncd_def']:.3f} p5 {m['p5']:.4f}")
print("bt1", bt1["initial"], bt1["final"], round(bt1["nifty_perf"], 4), "minXIRR", round(bt1["min_coupon_xirr"], 4))
for r in bt1["rows"]:
    if r["pr"] == 1.0:
        print("  ", r["investor"], round(r["xirr_pretax"], 4), round(r["xirr_expected"], 4), round(r["xirr_actual"], 4), round(r["extra_tax"]))
print("bt2", round(ini2, 2), round(fin2, 2), round(perf2, 4), "payoff", round(pay2, 4))
for r in bt2["rows"]:
    print("  ", r["investor"], round(r["xirr_pretax"], 4), round(r["xirr_s76"], 4), round(r["xirr_ltcg10"], 4))
print("credit", json.dumps(credit[2])); print("tfb", json.dumps(out["tfb"]))
print("sens", json.dumps(sens, default=str)[:1500])
