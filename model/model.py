"""
Corporate Bonds vs Market-Linked Debentures: after-tax yield model
Term paper - Taxation of Financial Instruments (Topic 7)

Reproducible: `python model.py` writes results.json, Model_Results.xlsx and the
figures used in the paper. All assumptions are in the INPUTS block below.

Instruments (per Rs 1,000 invested, common 3-year horizon, resident individual):
  A  Listed secured NCD, annual coupon  - Muthoot Fincorp Tranche V (Apr-2025), Series 6
  B  Listed secured NCD, cumulative     - Muthoot Fincorp Tranche V (Apr-2025), Series 10
  C  Listed tax-free PSU bond           - NHAI 7.39% 09-Mar-2031 (INE906B07EO8), bought/sold
                                          in the secondary market
  D  Principal-protected Nifty-50 MLD   - 130% participation, structure modelled on the
                                          InCred Financial Services 1.3x Nifty MLD (2021)
"""
import json, math, os
from datetime import date
import numpy as np
from scipy.stats import norm
from scipy.optimize import brentq

HERE = os.path.dirname(os.path.abspath(__file__))
FIG = os.path.join(HERE, "..", "figures")
os.makedirs(FIG, exist_ok=True)

# ----------------------------------------------------------------------------- INPUTS
FV = 1000.0
T = 3                                    # common horizon, years
NCD_COUPON = 0.0965                      # Series 6, 36m, annual (term sheet)
NCD_CUM_MATURITY = 1318.67               # Series 10, 36m, cumulative (term sheet)
TFB_COUPON = 0.0739                      # NHAI tax-free bond coupon (term sheet)
TFB_YIELD_BUY = 0.0560                   # ASSUMPTION: secondary-market YTM at purchase
TFB_YIELD_SELL = 0.0560                  # ASSUMPTION: YTM at exit (base case unchanged)
BUY, SELL = date(2026, 10, 1), date(2029, 10, 1)   # just after the 1-Oct coupon
TFB_MATURITY = date(2031, 3, 9)
MLD_PART = 1.30                          # participation rate (InCred-style term)
NIFTY_SCEN = [-0.20, 0.00, 0.10, 0.25, 0.40, 0.60]  # 3-year Nifty 50 price return

# Marginal rates incl. 4% cess, new regime, tax year 2026-27 (Income-tax Act, 2025).
# slab: interest / s.76 MLD gains; ltcg125: s.197 @12.5%; ltcg10: pre-July-2024 s.112 @10%.
# Surcharge on s.197 gains capped at 15%.
BRACKETS = [
    ("Nil",                    0.0000, 0.0000, 0.0000),
    ("10% slab",               0.1040, 0.1300, 0.1040),
    ("20% slab",               0.2080, 0.1300, 0.1040),
    ("30% slab",               0.3120, 0.1300, 0.1040),
    ("30% + 15% SC (>1 Cr)",   0.3588, 0.1495, 0.1196),
    ("30% + 25% SC (>2 Cr)",   0.3900, 0.1495, 0.1196),
]
REGIMES = {"s76": "Current law: s.76 ITA 2025 (slab)",
           "ltcg125": "Counterfactual: listed-debenture LTCG 12.5%",
           "ltcg10": "Pre-2023 law: LTCG 10% (s.112)"}

# Issuer-side pricing check (Black-Scholes, Nifty price index)
RF_CONT = 0.063        # ASSUMPTION: ~3y G-sec, continuous
DIV_YIELD = 0.013      # ASSUMPTION: Nifty dividend yield
SIGMA = 0.16           # ASSUMPTION: implied vol, 3y ATM
ISSUER_FUNDING = NCD_COUPON   # issuer funds at its own NCD cost
DIST_FEE = 0.02        # ASSUMPTION: upfront distribution/structuring margin

# Monte Carlo (Nifty price index, GBM)
MU, MC_SIGMA, N_SIM, SEED = 0.10, 0.16, 200_000, 7

# Real back-test: InCred 1.3x Nifty MLD (allotted 01-Jun-2021, matured 04-Oct-2024)
BT_START, BT_END = date(2021, 6, 1), date(2024, 10, 4)
BT_NIFTY_INITIAL, BT_NIFTY_FINAL = 15733.0, 22950.0   # averaged fixings (see paper)
BT_FACE = 100000.0

# ----------------------------------------------------------------------------- helpers
def irr(cfs):
    """IRR for annual cash flows cfs[0..n]."""
    f = lambda r: sum(c / (1 + r) ** i for i, c in enumerate(cfs))
    return brentq(f, -0.99, 1.0)

def xirr(flows):
    d0 = flows[0][0]
    f = lambda r: sum(c / (1 + r) ** ((d - d0).days / 365.0) for d, c in flows)
    return brentq(f, -0.99, 1.0)

def tfb_cashflows(after):
    """NHAI 7.39% cash flows strictly after `after` (per Rs 1,000 face)."""
    cfs, y = [], after.year
    while True:
        d = date(y, 10, 1)
        if d > after and d < TFB_MATURITY:
            cfs.append((d, FV * TFB_COUPON))
        if d >= TFB_MATURITY:
            break
        y += 1
    last = max([date(TFB_MATURITY.year - 1, 10, 1)])
    broken = FV * TFB_COUPON * (TFB_MATURITY - last).days / 365.0
    cfs.append((TFB_MATURITY, FV + broken))
    return cfs

def tfb_price(on, ytm):
    return sum(c / (1 + ytm) ** ((d - on).days / 365.0) for d, c in tfb_cashflows(on))

# ----------------------------------------------------------------------------- instruments
def ncd_annual(slab):
    c = FV * NCD_COUPON
    cfs = [-FV] + [c * (1 - slab)] * (T - 1) + [FV + c * (1 - slab)]
    return irr(cfs)

def ncd_cumulative(slab):
    interest = NCD_CUM_MATURITY - FV
    return ((NCD_CUM_MATURITY - slab * interest) / FV) ** (1 / T) - 1

def ncd_cumulative_pretax():
    return (NCD_CUM_MATURITY / FV) ** (1 / T) - 1

def tfb(ltcg_rate, y_sell=TFB_YIELD_SELL):
    p0, p1 = tfb_price(BUY, TFB_YIELD_BUY), tfb_price(SELL, y_sell)
    gain = p1 - p0                      # negative = long-term capital loss
    tax = ltcg_rate * gain              # loss assumed set off against other LTCG
    flows = [(BUY, -p0)]
    for d, c in tfb_cashflows(BUY):
        if d <= SELL:
            flows.append((d, c))        # coupons exempt
    flows.append((SELL, p1 - tax))
    return xirr(flows), p0, p1

def mld_value(R):
    return FV * (1 + MLD_PART * max(0.0, R))

def mld_after_tax(R, rate):
    v = mld_value(R)
    return ((v - rate * (v - FV)) / FV) ** (1 / T) - 1

def regime_rate(b, regime):
    _, slab, l125, l10 = b
    return {"s76": slab, "ltcg125": l125, "ltcg10": l10}[regime]

def breakeven_nifty(target_irr, rate):
    """Nifty 3y return at which MLD after-tax IRR equals target."""
    return ((1 + target_irr) ** T - 1) / (MLD_PART * (1 - rate))

# ----------------------------------------------------------------------------- run
out = {"inputs": {k: v for k, v in globals().items()
                  if k.isupper() and isinstance(v, (int, float, list, str))}}

# 1. scenario grid
grid = []
for b in BRACKETS:
    name, slab, l125, l10 = b
    row = {"bracket": name, "slab": slab,
           "A_ncd_annual": ncd_annual(slab),
           "B_ncd_cumulative": ncd_cumulative(slab),
           "C_taxfree": tfb(l125)[0]}
    for R in NIFTY_SCEN:
        for g in REGIMES:
            row[f"D_mld_{g}_{R:+.0%}"] = mld_after_tax(R, regime_rate(b, g))
    grid.append(row)
out["grid"] = grid

_, p0, p1 = tfb(0.13)
out["tfb_prices"] = {"buy": p0, "sell": p1}
out["pretax"] = {"A": NCD_COUPON, "B": ncd_cumulative_pretax(),
                 "C": tfb(0.0)[0],
                 "D": {f"{R:+.0%}": mld_after_tax(R, 0.0) for R in NIFTY_SCEN}}

# 2. break-even Nifty returns vs NCD (annual) after tax
be = []
for b in BRACKETS:
    target = ncd_annual(b[1])
    be.append({"bracket": b[0], "ncd_at": target,
               **{g: breakeven_nifty(target, regime_rate(b, g)) for g in REGIMES}})
out["breakeven"] = be

# 3. tax wedge: MLD (Nifty +25%) vs NCD, after-tax IRR difference in bp
wedge = []
for b in BRACKETS:
    w = {"bracket": b[0]}
    for g in REGIMES:
        w[g] = (mld_after_tax(0.25, regime_rate(b, g)) - ncd_annual(b[1])) * 1e4
    wedge.append(w)
out["wedge_bp_at_nifty_plus25"] = wedge

# 4. issuer economics: fair participation
def bs_call(S, K, r, q, s, t):
    d1 = (math.log(S / K) + (r - q + 0.5 * s * s) * t) / (s * math.sqrt(t))
    d2 = d1 - s * math.sqrt(t)
    return S * math.exp(-q * t) * norm.cdf(d1) - K * math.exp(-r * t) * norm.cdf(d2)

zcb = FV / (1 + ISSUER_FUNDING) ** T
call = bs_call(FV, FV, RF_CONT, DIV_YIELD, SIGMA, T)
budget = FV - zcb
budget_net = FV * (1 - DIST_FEE) - zcb
out["issuer"] = {"zcb_pv": zcb, "option_budget": budget, "atm_call": call,
                 "fair_participation_gross": budget / call,
                 "fair_participation_net_fee": budget_net / call,
                 "implied_margin_at_130pct": budget - MLD_PART * call}

# 5. Monte Carlo
rng = np.random.default_rng(SEED)
Z = rng.standard_normal(N_SIM)
R = np.exp((MU - 0.5 * MC_SIGMA ** 2) * T + MC_SIGMA * math.sqrt(T) * Z) - 1
mc = []
for b in BRACKETS:
    ncd = ncd_annual(b[1])
    for g in REGIMES:
        rate = regime_rate(b, g)
        v = FV * (1 + MLD_PART * np.maximum(R, 0))
        at = ((v - rate * (v - FV)) / FV) ** (1 / T) - 1
        mc.append({"bracket": b[0], "regime": g, "mean_irr": float(at.mean()),
                   "median_irr": float(np.median(at)),
                   "p5": float(np.percentile(at, 5)),
                   "prob_beats_ncd": float((at > ncd).mean()),
                   "ncd_at": ncd})
out["monte_carlo"] = mc
out["mc_prob_nifty_nonpositive"] = float((R <= 0).mean())
out["mc_nifty_median_3y"] = float(np.median(R))

# 6. Real back-test: InCred MLD (legacy holder caught by s.50AA)
yrs = (BT_END - BT_START).days / 365.0
gross_ret = MLD_PART * (BT_NIFTY_FINAL / BT_NIFTY_INITIAL - 1)
gain = BT_FACE * gross_ret
bt = {"years": yrs, "nifty_ret": BT_NIFTY_FINAL / BT_NIFTY_INITIAL - 1,
      "gross_ret": gross_ret, "gain": gain,
      "gross_cagr": (1 + gross_ret) ** (1 / yrs) - 1, "rows": []}
for b in BRACKETS[1:]:
    exp_tax, act_tax = b[3] * gain, b[1] * gain
    bt["rows"].append({
        "bracket": b[0], "expected_tax_10pct": exp_tax, "actual_tax_50AA": act_tax,
        "extra_tax": act_tax - exp_tax,
        "cagr_expected": ((BT_FACE + gain - exp_tax) / BT_FACE) ** (1 / yrs) - 1,
        "cagr_actual": ((BT_FACE + gain - act_tax) / BT_FACE) ** (1 / yrs) - 1})
out["backtest"] = bt

# 7. Sensitivity: tax-free bond exit yield
out["tfb_sens"] = [{"exit_yield": y, "irr_13pct": tfb(0.13, y)[0],
                    "price_exit": tfb_price(SELL, y)} for y in (0.050, 0.056, 0.065, 0.075)]

with open(os.path.join(HERE, "results.json"), "w") as f:
    json.dump(out, f, indent=2, default=str)

# ----------------------------------------------------------------------------- figures
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
C = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac"]
plt.rcParams.update({"font.family": "serif", "font.size": 9, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.edgecolor": "#888",
                     "axes.grid": True, "grid.color": "#e6e6e6", "grid.linewidth": 0.6})

# Fig 1: after-tax IRR by bracket (MLD at Nifty +25%, current law)
labs = ["Nil", "10% slab", "20% slab", "30% slab", "30% + 15% SC\n(> Rs 1 Cr)", "30% + 25% SC\n(> Rs 2 Cr)"]
series = [("A  NCD annual (9.65%)", [r["A_ncd_annual"] for r in grid]),
          ("B  NCD cumulative", [r["B_ncd_cumulative"] for r in grid]),
          ("C  NHAI tax-free bond", [r["C_taxfree"] for r in grid]),
          ("D  MLD, Nifty +25%, s.76", [r["D_mld_s76_+25%"] for r in grid])]
fig, ax = plt.subplots(figsize=(7.2, 3.4))
x = np.arange(len(labs)); w = 0.19
for i, (n, v) in enumerate(series):
    ax.bar(x + (i - 1.5) * w, np.array(v) * 100, w - 0.02, label=n, color=C[i], zorder=3)
ax.set_xticks(x, labs); ax.set_ylabel("After-tax IRR (% p.a.)")
ax.set_ylim(0, 12.5)
ax.legend(frameon=False, ncol=2, fontsize=8, loc="upper right")
ax.set_title("Figure 1. After-tax IRR by investor bracket, 3-year horizon", loc="left", fontsize=10)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig1_irr_by_bracket.png"), dpi=220); plt.close(fig)

# Fig 2: MLD after-tax IRR vs Nifty return, 30%+15% SC investor
b = BRACKETS[4]
Rs = np.linspace(-0.3, 0.8, 200)
fig, ax = plt.subplots(figsize=(7.2, 3.4))
for i, g in enumerate(["ltcg10", "ltcg125", "s76"]):
    ax.plot(Rs * 100, [mld_after_tax(r, regime_rate(b, g)) * 100 for r in Rs], lw=2,
            color=C[[3, 2, 1][i]], label="MLD - " + REGIMES[g])
ax.axhline(ncd_annual(b[1]) * 100, color=C[0], lw=2, ls="--", label="NCD annual, after tax")
ax.axhline(tfb(b[2])[0] * 100, color="#666", lw=1.5, ls=":", label="NHAI tax-free bond")
ax.set_xlabel("Nifty 50 price return over 3 years (%)"); ax.set_ylabel("After-tax IRR (% p.a.)")
ax.legend(frameon=False, fontsize=8, loc="upper left")
ax.set_title("Figure 3. MLD payoff after tax vs fixed income - investor with income > Rs 1 crore",
             loc="left", fontsize=10)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig3_mld_payoff.png"), dpi=220); plt.close(fig)

# Fig 3: break-even Nifty return
fig, ax = plt.subplots(figsize=(7.2, 3.2))
for i, g in enumerate(["ltcg10", "ltcg125", "s76"]):
    ax.bar(x + (i - 1) * 0.26, [r[g] * 100 for r in be], 0.24, color=C[[3, 2, 1][i]],
           label=REGIMES[g], zorder=3)
ax.set_xticks(x, labs); ax.set_ylabel("Break-even Nifty 3y return (%)")
ax.set_ylim(0, 34)
ax.legend(frameon=False, fontsize=8, loc="upper center", ncol=2)
ax.set_title("Figure 2. Nifty return an MLD needs to match the NCD after tax", loc="left", fontsize=10)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig2_breakeven.png"), dpi=220); plt.close(fig)

# ----------------------------------------------------------------------------- Excel
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
wb = Workbook(); ws = wb.active; ws.title = "Inputs"
hdr = Font(bold=True); fill = PatternFill("solid", fgColor="DDEBF7")
ws.append(["Parameter", "Value", "Source / note"]); [setattr(c, "font", hdr) for c in ws[1]]
for k, v, s in [
    ("NCD coupon (Series 6, 36m annual)", NCD_COUPON, "Muthoot Fincorp Tranche V prospectus, Apr-2025"),
    ("NCD cumulative maturity (Series 10)", NCD_CUM_MATURITY, "Same, per Rs 1,000"),
    ("NHAI tax-free coupon", TFB_COUPON, "NHAI Tranche II term sheet, ISIN INE906B07EO8"),
    ("NHAI YTM at purchase / exit", TFB_YIELD_BUY, "Assumption"),
    ("MLD participation", MLD_PART, "InCred 1.3x Nifty MLD (2021)"),
    ("Horizon (years)", T, "Common horizon"),
    ("Risk-free (cont.)", RF_CONT, "Assumption"), ("Nifty dividend yield", DIV_YIELD, "Assumption"),
    ("Volatility", SIGMA, "Assumption"), ("MC drift", MU, "Assumption"),
    ("Distribution fee", DIST_FEE, "Assumption")]:
    ws.append([k, v, s])
ws2 = wb.create_sheet("Brackets")
ws2.append(["Bracket", "Slab incl. cess", "LTCG 12.5% eff.", "LTCG 10% eff."])
for b in BRACKETS: ws2.append(list(b))
ws3 = wb.create_sheet("After-tax IRR grid")
keys = list(grid[0].keys()); ws3.append(keys)
for r in grid: ws3.append([r[k] for k in keys])
ws4 = wb.create_sheet("Breakeven"); ws4.append(list(be[0].keys()))
for r in be: ws4.append(list(r.values()))
ws5 = wb.create_sheet("Monte Carlo"); ws5.append(list(mc[0].keys()))
for r in mc: ws5.append(list(r.values()))
ws6 = wb.create_sheet("InCred backtest"); ws6.append(list(bt["rows"][0].keys()))
for r in bt["rows"]: ws6.append(list(r.values()))
ws6.append([]); ws6.append(["Nifty avg initial", BT_NIFTY_INITIAL]); ws6.append(["Nifty avg final", BT_NIFTY_FINAL])
ws6.append(["Gross return", gross_ret]); ws6.append(["Years", yrs]); ws6.cell(ws6.max_row, 2).number_format = "0.00"
ws7 = wb.create_sheet("Issuer pricing")
for k, v in out["issuer"].items(): ws7.append([k, v])
for s in wb.worksheets:
    for c in s[1]: c.font = hdr; c.fill = fill
    for col in s.columns: s.column_dimensions[col[0].column_letter].width = 22
    for row in s.iter_rows(min_row=2):
        for c in row:
            if c.number_format == "0.00": continue
            if isinstance(c.value, float) and abs(c.value) < 5: c.number_format = "0.00%"
            elif isinstance(c.value, float): c.number_format = "#,##0.00"
wb.save(os.path.join(HERE, "Model_Results.xlsx"))
print(json.dumps({k: out[k] for k in ("pretax", "tfb_prices", "breakeven", "wedge_bp_at_nifty_plus25",
                                     "issuer", "backtest", "tfb_sens")}, indent=1, default=str))
print("grid", json.dumps(grid, indent=0)[:3000])
print("mc", json.dumps([m for m in mc if m["bracket"] in ("20% slab", "30% + 15% SC (>1 Cr)")], indent=0))
print("P(R<=0)", out["mc_prob_nifty_nonpositive"], "median", out["mc_nifty_median_3y"])
