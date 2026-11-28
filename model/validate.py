"""
Validation checks for the data and the model. Run after model.py:
    python model/validate.py
Writes model/validation.json and adds a 'Validation' sheet to Model_Results.xlsx.
Each check compares a model output with an independent number (an issuer document,
an exchange-reported trade, a closed-form formula or a hand calculation).
"""
import io, json, math, os, sys, contextlib
from datetime import date
import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
with contextlib.redirect_stdout(io.StringIO()):          # model.py prints a long summary
    import model as M
from inputs import BT1, BT2, NCD_CUM_MATURITY, NCD_CUM_EFF_YIELD, NCD_COUPON, NCD_EFF_YIELD_VI, TFB_LAST_TRADE, TFB_LAST_TRADE_NOV
from tax import total_tax, incremental_tax, RULES

checks = []


def check(cid, name, model_value, reference, tol, unit, source, note="", upper=False):
    """upper=True: pass if model_value <= reference (reference is a limit)."""
    err = abs(model_value - reference)
    ok = model_value <= reference if upper else err <= tol
    checks.append(dict(id=cid, check=name, model=model_value, reference=reference, abs_error=err,
                       tolerance=tol, unit=unit, passed=bool(ok), source=source, note=note))


# ---------------------------------------------------------------- V1 term sheets (issuer documents)
y_x = (NCD_CUM_MATURITY / 1000) ** (1 / 3) - 1
check("V1a", "Series X redemption Rs 1,298.91 implies the stated 9.10% effective yield",
      y_x, NCD_CUM_EFF_YIELD, 0.0001, "yield", "S01")
check("V1b", "Series VI cash flows give the stated 9.09% effective yield (coupon 9.10%)",
      M.pretax["A"], NCD_EFF_YIELD_VI, 0.0002, "yield", "S01", "difference = issuer's day count")
d0, mat = BT1["allot"], BT1["maturity"]
for cid, red, x_ref in (("V1c", 1.1585, 0.0450), ("V1d", 1.20, 0.0560), ("V1e", 1.30, 0.0816), ("V1f", 1.60, 0.1508)):
    check(cid, f"InCred 2021 note: redemption {red:.4f} x face gives the issuer's scenario XIRR",
          M.xirr([(d0, -1.0), (mat, red)]), x_ref, 0.0005, "XIRR", "S05", "Disclosure Document p.85-86 scenario table")
check("V1g", "InCred Accelerator: 33% cap over 26 months gives the stated max IRR of 14.05%",
      1.33 ** (12 / 26) - 1, 0.1405, 0.0005, "IRR", "S06")

# ---------------------------------------------------------------- V2 bond pricing vs exchange trade
dt, px, ytm = TFB_LAST_TRADE
check("V2a", "NHAI 7.39% 2031: model clean price at the reported YTM (5.25%) vs reported price",
      M.tfb_clean(dt, ytm) / 10, px, 0.05, "% of face", "S04", "price is clean; coupon-date convention does not change it")
from scipy.optimize import brentq
y_impl = brentq(lambda y: M.tfb_clean(dt, y) - px * 10, 0.0, 0.2)
check("V2b", "NHAI 7.39% 2031: yield implied by the reported price vs reported YTM", y_impl, ytm, 0.0002, "yield", "S04")
dn, pxn, yn = TFB_LAST_TRADE_NOV
check("V2d", "NHAI 7.39% 2031: model clean price at the 20 Nov 2026 trade yield (4.78%) vs traded price ₹1,099.50",
      M.tfb_clean(dn, yn) / 10, pxn, 0.05, "% of face", "S27")
check("V2c", "Coupon date (1 Oct vs 9 Mar) changes the after-tax IRR of C by less than 1 bp",
      M.sens["tfb_march_convention"]["Rs 30 L"], M.grid[2]["C"], 0.0001, "IRR", "S03")

# ---------------------------------------------------------------- V3 market data
ini, fin = M.bt1["initial"], M.bt1["final"]
check("V3a", "Nifty closes on the 3 initial fixing dates (rounded up to 100) reproduce the published average 15,733.33",
      ini, 15733.33, 0.01, "index", "S10,S05", "independent post-maturity case study (BiddEasy) reports 15,733")
check("V3b", "Nifty closes on the 2 final fixing dates (rounded up to 100) reproduce the published average 22,950",
      fin, 22950.0, 0.01, "index", "S10,S05")
dates = M.ND
dups = len(dates) - len(set(dates))
check("V3c", "No duplicate dates in the Nifty series", dups, 0, 0, "count", "S10")
gaps = np.diff(np.array(dates, dtype="datetime64[D]")).astype(int)
check("V3d", "Largest gap between Nifty observations (calendar days) is within normal holiday breaks",
      int(gaps.max()), 7, 4, "days", "S10", "tolerance allows long holiday weekends")
big = np.abs(M.logr) > 0.12
big_dates = [str(dates[i + 1]) for i in np.where(big)[0]]
known = {"2008-10-24", "2009-05-18", "2020-03-23", "2008-01-22", "2008-10-10", "2020-03-13", "2020-03-12",
         "2020-03-16", "2020-03-24", "2020-03-25"}
check("V3e", "Daily moves above 12% occur only on known crash/rally dates", len([d for d in big_dates if d not in known]),
      0, 0, "count", "S10", "dates: " + ", ".join(big_dates))
check("V3f", "10-year realised Nifty volatility is consistent with India VIX (10-year average)",
      M.VOL10, M.VIX_AVG10 / 100, 0.02, "vol", "S10,S11")
check("V3g", "3-year AAA minus G-sec spread equals the tracker's reported spread (90 bp)",
      (M.AAA3 - M.GSEC3) * 1e4, 90.0, 0.5, "bp", "S12")

# ---------------------------------------------------------------- V4 option pricing
r, q, s = M.R_CONT, M.Q_CONT, M.SIGMA
g = np.random.default_rng(11)
n = 1_000_000
z = g.standard_normal(n)
ST = np.exp((r - q - 0.5 * s * s) * 3 + s * math.sqrt(3) * z)
call = np.maximum(ST - 1, 0) * math.exp(-r * 3)
put = np.maximum(1 - ST, 0) * math.exp(-r * 3)
se = call.std(ddof=1) / math.sqrt(n)
bs = M.bs_call(1, 1, r, q, s, 3)
check("V4a", "Monte Carlo ATM 3-year call vs Black-Scholes (within 2 standard errors)", float(call.mean()), bs,
      2 * se, "per 1 notional", "S19")
check("V4b", "Put-call parity: C - P = S e^-qT - K e^-rT (Monte Carlo)", float(call.mean() - put.mean()),
      math.exp(-q * 3) - math.exp(-r * 3), 3 * float((call - put).std(ddof=1) / math.sqrt(n)), "per 1 notional", "S19")
c_avg, se_avg = M.rn_avg_call(s)
check("V4c", "Averaged-fixing call is cheaper than the point-to-point call (averaging lowers option value)",
      float(c_avg < bs), 1.0, 0, "boolean", "theory")
c1, _ = M.rn_avg_call(s, seed=1)
c2, _ = M.rn_avg_call(s, seed=2)
check("V4d", "Averaged call value stable across random seeds", c1, c2, 3 * se_avg * math.sqrt(2), "per 1 notional", "MC")

# ---------------------------------------------------------------- V5 tax engine vs hand calculations
cur, old = RULES["2026-27"], RULES["2024-25"]
hand = [
    ("V5a", "Rs 18 L, 2026-27: 20k+40k+60k+40k = 1,60,000 + 4% cess", total_tax(1_800_000), 166_400),
    ("V5b", "Rs 12 L, 2026-27: slab tax 60,000 fully rebated (s.156)", total_tax(1_200_000), 0),
    ("V5c", "Rs 12.1 L, 2026-27: marginal relief limits tax to 10,000 + cess", total_tax(1_210_000), 10_400),
    ("V5d", "Rs 30 L, 2026-27: 4,80,000 + cess", total_tax(3_000_000), 499_200),
    ("V5e", "Rs 50.1 L: surcharge marginal relief, tax <= tax at 50 L + 10,000", total_tax(5_010_000), (1_080_000 + 10_000) * 1.04),
    ("V5f", "Rs 1.5 Cr: LTCG s.197 marginal rate = 12.5% x 1.15 (capped surcharge) x 1.04",
     incremental_tax(15_000_000, add_special=1000) / 1000, 0.125 * 1.15 * 1.04),
    ("V5g", "Rs 3 Cr: slab marginal rate = 30% x 1.25 x 1.04", incremental_tax(30_000_000, add_normal=1000) / 1000, 0.39),
    ("V5h", "Rs 18 L, FY 2024-25 rules: 20k+30k+30k+60k+90k = 2,30,000 + cess", total_tax(1_800_000, rules=old), 239_200),
    ("V5i", "Rs 10 L + Rs 1 L LTCG, 2026-27: rebate not available against special-rate tax",
     incremental_tax(1_000_000, add_special=100_000), 12_500 * 1.04),   # slab tax 40k rebated; 12.5% x 1 L taxed
]
for cid, name, mv, ref in hand:
    is_rate = 0 < ref < 1
    check(cid, name, mv, ref, 1e-9 if is_rate else 0.5, "rate" if is_rate else "Rs", "S07,S08", "hand calculation")

# ---------------------------------------------------------------- V6 Monte Carlo convergence and robustness
mc30 = [m for m in M.mc if m["investor"] == "Rs 30 L" and m["regime"] == "s76"]
boot, gbm = (m for m in mc30)
p = boot["prob_beats_ncd"]
check("V6a", "Bootstrap P(MLD beats NCD), Rs 30 L investor: standard error at most 0.5 pp (limit)",
      math.sqrt(p * (1 - p) / M.N), 0.005, 0.0, "probability", "MC", upper=True)
check("V6b", "Bootstrap and calibrated-GBM models agree on P(MLD beats NCD) within 5 pp",
      boot["prob_beats_ncd"], gbm["prob_beats_ncd"], 0.05, "probability", "MC", "model-risk check")
check("V6c", "Simulated issuer default frequency matches the CRISIL 3-year AA CDR (0.41%)",
      M.mc_summary["default_rate_sim"], 0.0041, 3 * math.sqrt(0.0041 * 0.9959 / M.N), "probability", "S14")
check("V6d", "Break-even range across taxed investors under s.76 is at most 1.5 pp (limit)",
      max(b["s76"] for b in M.be[1:]) - min(b["s76"] for b in M.be[1:]), 0.015, 0.0, "return", "model", upper=True)

passed = sum(c["passed"] for c in checks)
out = {"passed": passed, "total": len(checks), "checks": checks}
with open(os.path.join(HERE, "validation.json"), "w") as f:
    json.dump(out, f, indent=1, default=str)

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
xl = os.path.join(HERE, "Model_Results.xlsx")
wb = load_workbook(xl)
if "Validation" in wb.sheetnames:
    del wb["Validation"]
ws = wb.create_sheet("Validation", 2)
ws.append(list(checks[0].keys()))
for c in checks:
    ws.append([c[k] for k in checks[0]])
for c in ws[1]:
    c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DCE6F1")
ws.column_dimensions["B"].width = 80
wb.save(xl)

for c in checks:
    print(("PASS" if c["passed"] else "FAIL"), c["id"], c["check"][:90], f"model={c['model']:.6g} ref={c['reference']:.6g}")
print(f"{passed}/{len(checks)} checks passed")
sys.exit(0 if passed == len(checks) else 1)
