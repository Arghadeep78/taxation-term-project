"""
Personal income-tax engine: resident individual, new regime, tax year 2026-27
(Income-tax Act, 2025, as amended by the Finance Act, 2026).

Statutory sources (ids refer to data/sources.csv):
  s.202(1)  slab rates (new regime)                                        S07
  s.156     rebate: 100% of slab tax, max Rs 60,000, if total income
            <= Rs 12 lakh; marginal relief just above Rs 12 lakh; not
            available against tax on special-rate income                   S07
  s.197     12.5% on long-term capital gains on non-equity assets          S07
  Finance Act 2026 rates: surcharge 10% (> Rs 50 L), 15% (> Rs 1 Cr),
            25% (> Rs 2 Cr, new-regime cap); surcharge on special-rate
            capital gains capped at 15%; marginal relief; 4% cess          S08

Our interpretations (disclosed in the paper):
  * MLD gains under s.76 and NCD interest are taxed as normal (slab) income.
  * The rates are assumed unchanged for tax years 2027-28 to 2029-30.
  * FY 2024-25 rules (1961 Act, default new regime) are used only for the 2021 MLD back-test.
"""

RULES = {
    # Income-tax Act, 2025 s.202(1) / s.156 (Finance Act 2026), tax years 2026-27 onwards
    "2026-27": dict(slabs=[(400_000, 0.00), (800_000, 0.05), (1_200_000, 0.10), (1_600_000, 0.15),
                           (2_000_000, 0.20), (2_400_000, 0.25), (float("inf"), 0.30)],
                    rebate_limit=1_200_000, rebate_max=60_000),
    # Income-tax Act, 1961 s.115BAC / s.87A (Finance (No. 2) Act 2024), FY 2024-25 - used for back-test 1
    "2024-25": dict(slabs=[(300_000, 0.00), (700_000, 0.05), (1_000_000, 0.10), (1_200_000, 0.15),
                           (1_500_000, 0.20), (float("inf"), 0.30)],
                    rebate_limit=700_000, rebate_max=25_000),
}
CUR = RULES["2026-27"]
SURCHARGE = [(5_000_000, 0.10), (10_000_000, 0.15), (20_000_000, 0.25)]
CG_SURCHARGE_CAP = 0.15
CESS = 0.04
LTCG_RATE = 0.125        # s.197, transfers on or after 23 Jul 2024
LTCG_RATE_OLD = 0.10     # s.112 of the 1961 Act before 23 Jul 2024 (counterfactual)


def slab_tax(x, rules=CUR):
    tax, lo = 0.0, 0.0
    for hi, r in rules["slabs"]:
        if x > lo:
            tax += (min(x, hi) - lo) * r
        lo = hi
    return tax


def _basic(normal, special, special_rate, rules):
    """Income-tax before surcharge and cess, after the rebate (s.156 / old s.87A)."""
    ti = normal + special
    t_norm = slab_tax(normal, rules)
    if ti <= rules["rebate_limit"]:
        t_norm -= min(t_norm, rules["rebate_max"])
    else:                                   # marginal relief just above the rebate limit
        t_norm = min(t_norm, ti - rules["rebate_limit"])
    return t_norm, special * special_rate


def _sc_rate(ti):
    rate = 0.0
    for th, r in SURCHARGE:
        if ti > th:
            rate = r
    return rate


def _with_surcharge(normal, special, special_rate, rules):
    t_norm, t_spec = _basic(normal, special, special_rate, rules)
    r = _sc_rate(normal + special)
    return t_norm * (1 + r) + t_spec * (1 + min(r, CG_SURCHARGE_CAP))


def tax_before_cess(normal, special=0.0, special_rate=LTCG_RATE, rules=CUR):
    ti = normal + special
    tax = _with_surcharge(normal, special, special_rate, rules)
    # surcharge marginal relief: crossing a threshold may not cost more than the excess income
    below = [th for th, _ in SURCHARGE if ti > th]
    if below:
        th = below[-1]
        cut = ti - th                                   # remove excess from normal income first
        n_th = max(0.0, normal - cut)
        s_th = special - max(0.0, cut - normal)
        tax = min(tax, _with_surcharge(n_th, s_th, special_rate, rules) + (ti - th))
    return tax


def total_tax(normal, special=0.0, special_rate=LTCG_RATE, rules=CUR):
    """Total tax incl. 4% health and education cess."""
    return tax_before_cess(normal, special, special_rate, rules) * (1 + CESS)


def incremental_tax(base_income, add_normal=0.0, add_special=0.0, special_rate=LTCG_RATE, rules=CUR):
    """Extra tax from adding income to an investor whose other income (all slab) is base_income."""
    return (total_tax(base_income + add_normal, add_special, special_rate, rules)
            - total_tax(base_income, rules=rules))


def marginal_rates(base_income, h=1_000.0, rules=CUR):
    """Effective marginal rates (incl. surcharge and cess) on the next Rs h of income."""
    slab = incremental_tax(base_income, add_normal=h, rules=rules) / h
    ltcg = incremental_tax(base_income, add_special=h, special_rate=LTCG_RATE, rules=rules) / h
    ltcg_old = incremental_tax(base_income, add_special=h, special_rate=LTCG_RATE_OLD, rules=rules) / h
    return slab, ltcg, ltcg_old
