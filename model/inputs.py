"""
Every number the model uses, with the id of its source in data/sources.csv.
'ASSUMPTION' marks a judgement call; each one is tested in the sensitivity analysis.
"""
from datetime import date

P = {}          # key -> dict(value, unit, source, note)


def p(key, value, unit, source, note=""):
    P[key] = dict(value=value, unit=unit, source=source, note=note)
    return value


# ------------------------------------------------------------------ common set-up
VAL_DATE = p("val_date", date(2026, 12, 1), "date", "ASSUMPTION", "Investment date (after S01 allotment)")
END_DATE = p("end_date", date(2029, 12, 1), "date", "ASSUMPTION", "Common 3-year horizon")
INVEST = p("invest", 1_000_000.0, "Rs", "ASSUMPTION", "Amount invested in each instrument")
FV = 1000.0
INVESTORS = p("investors", [1_000_000, 1_800_000, 3_000_000, 7_500_000, 15_000_000, 30_000_000],
              "Rs/yr", "ASSUMPTION", "Other (slab) income of six representative investors")
INVESTOR_LABELS = ["Rs 10 L", "Rs 18 L", "Rs 30 L", "Rs 75 L", "Rs 1.5 Cr", "Rs 3 Cr"]

# ------------------------------------------------------------------ A, B: Muthoot Fincorp NCD (Tranche I, Oct 2026)
NCD_COUPON = p("ncd_coupon", 0.0910, "p.a.", "S01", "Series VI: 36 months, annual, coupon 9.10%")
NCD_EFF_YIELD_VI = p("ncd_eff_yield_vi", 0.0909, "p.a.", "S01", "Series VI effective yield as stated")
NCD_CUM_MATURITY = p("ncd_cum_maturity", 1298.91, "Rs per 1,000", "S01", "Series X: 36 months, cumulative")
NCD_CUM_EFF_YIELD = p("ncd_cum_eff_yield", 0.0910, "p.a.", "S01", "Series X effective yield as stated")
NCD_RATING = p("ncd_rating", "CRISIL AA/Stable; BWR AA+/Stable", "", "S01")

# ------------------------------------------------------------------ C: NHAI 7.39% tax-free bond 2031
TFB_COUPON = p("tfb_coupon", 0.0739, "p.a.", "S02,S03", "Series IIA, ISIN INE906B07EO8, tax-exempt interest")
TFB_MATURITY = p("tfb_maturity", date(2031, 3, 9), "date", "S03")
TFB_COUPON_MONTH_DAY = p("tfb_coupon_date", (10, 1), "(month, day)", "S03",
                         "Interest on 1 October each year (FY2015-16 NHAI issues); aggregators show 9 March - tested in validation")
TFB_LAST_TRADE = p("tfb_last_trade", (date(2026, 2, 16), 109.2402, 0.0525), "(date, price %, YTM)", "S04",
                   "Last reported exchange trade")
GSEC5_FEB26 = p("gsec5_feb26", 0.0654, "p.a. annualised", "S13", "5-year G-sec, 13 Feb 2026")
GSEC5_NOV26 = p("gsec5_nov26", 0.0724, "p.a. annualised", "S12", "5-year G-sec, 26 Nov 2026")
# Estimated current YTM: last traded YTM + change in the 5-year G-sec since that trade
TFB_LAST_TRADE_NOV = p("tfb_last_trade_nov", (date(2026, 11, 20), 109.950, 0.0478), "(date, clean price %, YTM)", "S27",
                       "Last BSE trade before the valuation date (RetailBonds trade record)")
TFB_YTM = p("tfb_ytm", 0.0478, "p.a.", "S27", "Observed YTM of the 20 Nov 2026 trade; 5.95% (Feb trade + G-sec move) tested as sensitivity")

# ------------------------------------------------------------------ market inputs (26 Nov 2026)
GSEC3 = p("gsec3", 0.0709, "p.a. annualised", "S12", "3-year G-sec yield")
AAA3 = p("aaa3", 0.0799, "p.a.", "S12", "3-year AAA corporate bond yield")
AA3 = p("aa3", 0.0874, "p.a.", "S12", "3-year AA corporate bond yield (MLD issuer funding cost)")
A3 = p("a3", 0.1005, "p.a.", "S12", "3-year A corporate bond yield")
DIV_YIELD = p("div_yield", 0.0143, "p.a.", "S16", "Nifty 50 dividend yield, 27 Oct 2026")
STRUCT_FEE = p("struct_fee", 0.02, "of notional", "ASSUMPTION", "Upfront distribution + structuring margin")

# ------------------------------------------------------------------ D: forward 3-year PP-MLD on Nifty 50
MLD_OBS_MONTHS = p("mld_obs_months", [30, 36], "months", "S05,S06",
                   "Final level = average of two observations, as in both InCred term sheets")
# participation is solved from issuer pricing in model.py (fair value, net of STRUCT_FEE)

# ------------------------------------------------------------------ credit risk
CDR3 = p("cdr3", {"AAA": 0.0014, "AA": 0.0041, "A": 0.0077}, "3-yr cumulative", "S14",
         "CRISIL long-run average CDRs FY15-25, SEBI method (Table A1)")
RECOVERY = p("recovery", 0.331, "of claim", "S15",
             "IBBI: realisation 33.10% of admitted claims in non-defunct CIRPs to Sep 2026")

# ------------------------------------------------------------------ Monte Carlo
N_SIM = p("n_sim", 200_000, "paths", "ASSUMPTION")
SEED = p("seed", 2026, "", "ASSUMPTION")
BLOCK_DAYS = p("block_days", 63, "trading days", "ASSUMPTION", "Block length for the block bootstrap (~1 quarter)")
TRADING_DAYS = 252
VOL_WINDOW_YEARS = p("vol_window", 10, "years", "ASSUMPTION", "Window for realised Nifty volatility")

# ------------------------------------------------------------------ back-test 1: InCred MLD 2021 (INE945W07282)
BT1 = p("bt1", dict(isin="INE945W07282", allot=date(2021, 6, 1), maturity=date(2024, 10, 4), face=1_000_000,
                    min_coupon=0.1585, pr=(0.95, 1.00),
                    initial_dates=[date(2021, 6, 1), date(2021, 6, 24), date(2021, 7, 29)],
                    final_dates=[date(2023, 12, 28), date(2024, 6, 27)], round_up=100),
        "", "S05", "Coupon = PR x (Final/Initial - 1) if Final > 115.85% x Initial, else 15.85%; "
                   "levels rounded up to next hundred; PR 95-100% fixed at allotment (not published)")

# ------------------------------------------------------------------ back-test 2: InCred 1.5x Nifty Accelerator MLD Apr'26
BT2 = p("bt2", dict(isin="INE321N07384", allot=date(2024, 2, 1), maturity=date(2026, 4, 2), face=100_000, part=1.5, cap=0.33,
                    initial_dates=[date(2024, 2, 29)], final_dates=[date(2026, 2, 26)],          # KID: single fixing dates
                    brochure_initial=[date(2024, 2, 29), date(2024, 3, 28)],
                    brochure_final=[date(2026, 1, 29), date(2026, 2, 26)]),
        "", "S06,S21,S22", "Allotment 1 Feb 2024 (IndiaBonds); due 3 Apr 2026, paid 2 Apr 2026 (Catalyst Trusteeship); "
                           "payoff and averaged fixings from the issuer brochure (estimate)")
# Same-period NCD benchmark: Muthoot Fincorp public NCD, Tranche III (12-25 Jan 2024), CRISIL AA-/Stable;
# effective yields 9.26%-9.75% across options; the low end is used for the shortest (24-month) tenor.
BT2_NCD = p("bt2_ncd", dict(series="VII", allot=date(2024, 2, 1), maturity=date(2026, 2, 1), eff_yield=0.0925,
                              maturity_amount=round(1000 * 1.0925 ** 2, 2), reinvest=0.0573),
              "", "S23,S28,S13", "Muthoot Fincorp Jan 2024 Series VII: 24-month cumulative, effective yield 9.25%; allotment assumed "
                                 "1 Feb 2024 (issue closed 25 Jan 2024); proceeds reinvested to 2 Apr 2026 at the 1-yr G-sec (5.73%)")
TFB_YTM_SCEN = p("tfb_ytm_scen", [0.0478, 0.0525, 0.0595, 0.0665], "p.a.", "S04,S27,ASSUMPTION",
                 "4.78% = 20 Nov 2026 trade (base); 5.25% = 16 Feb 2026 trade; 5.95% = Feb trade + G-sec move")
