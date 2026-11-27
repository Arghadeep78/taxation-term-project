// Builds Term_Paper_Topic7.docx from text below + model/results.json
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow,
  TableCell, WidthType, ShadingType, BorderStyle, ImageRun, Footer, Header, PageNumber,
  LevelFormat, PageBreak, TableOfContents,
} = require("docx");

const R = JSON.parse(fs.readFileSync(path.join(__dirname, "model/results.json"), "utf8"));
const pct = (v, d = 2) => (v * 100).toFixed(d) + "%";
const inr = (v) => "₹" + Math.round(v).toLocaleString("en-IN");

const FONT = "Cambria";
const ACCENT = "1F4E79";

// --- inline markup: **bold**, *italic*
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...base }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t), spacing: { after: 120, line: 288 }, alignment: AlignmentType.JUSTIFIED, ...o });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)], spacing: { before: 280, after: 120 } });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)], spacing: { before: 200, after: 100 } });
const B = (t, lvl = 0) => new Paragraph({ numbering: { reference: "bul", level: lvl }, children: runs(t), spacing: { after: 60, line: 276 }, alignment: AlignmentType.JUSTIFIED });
const N = (t, inst = 1) => new Paragraph({ numbering: { reference: "num", level: 0, instance: inst }, children: runs(t), spacing: { after: 60, line: 276 }, alignment: AlignmentType.JUSTIFIED });
const Cap = (t) => new Paragraph({ children: runs(t, { size: 18, italics: false }), spacing: { before: 60, after: 200 }, alignment: AlignmentType.LEFT });
const TCap = (t) => new Paragraph({ children: [new TextRun({ text: t, bold: true, size: 20, color: ACCENT })], spacing: { before: 160, after: 80 }, keepNext: true });

const TABLE_W = 9026; // A4 with 1" margins
const border = { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(head, rows, widths, opts = {}) {
  const sum = widths.reduce((a, b) => a + b, 0);
  const w = widths.map((x) => Math.round((x / sum) * TABLE_W));
  w[w.length - 1] += TABLE_W - w.reduce((a, b) => a + b, 0);
  const cell = (txt, i, isHead, shade) => new TableCell({
    width: { size: w[i], type: WidthType.DXA }, borders,
    shading: isHead ? { type: ShadingType.CLEAR, fill: "DCE6F1", color: "auto" } : shade ? { type: ShadingType.CLEAR, fill: "F7F9FC", color: "auto" } : undefined,
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    children: [new Paragraph({ alignment: i === 0 || opts.leftAll ? AlignmentType.LEFT : AlignmentType.CENTER,
      children: runs(String(txt), { size: 17, bold: isHead || undefined }) })],
  });
  return new Table({
    width: { size: TABLE_W, type: WidthType.DXA }, columnWidths: w,
    rows: [new TableRow({ tableHeader: true, children: head.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r, ri) => new TableRow({ children: r.map((c, i) => cell(c, i, false, ri % 2 === 1)) }))],
  });
}
function fig(file, wIn = 6.2, ratio) {
  const buf = fs.readFileSync(path.join(__dirname, "figures", file));
  return new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, children: [new ImageRun({ type: "png", data: buf,
    transformation: { width: wIn * 96, height: wIn * 96 * ratio } })] });
}

// ---------------------------------------------------------------- data-driven tables
const G = R.grid;
const brShort = ["Nil", "10% slab", "20% slab", "30% slab", "30% + 15% SC (> ₹1 Cr)", "30% + 25% SC (> ₹2 Cr)"];
const t3 = G.map((g, i) => [brShort[i], pct(g.A_ncd_annual), pct(g.B_ncd_cumulative), pct(g.C_taxfree),
  pct(g["D_mld_s76_+10%"]), pct(g["D_mld_s76_+25%"]), pct(g["D_mld_s76_+40%"])]);
const t4 = R.breakeven.map((b, i) => [brShort[i], pct(b.ncd_at), pct(b.ltcg10, 1), pct(b.ltcg125, 1), pct(b.s76, 1),
  (R.wedge_bp_at_nifty_plus25[i].ltcg10).toFixed(0) + " bp", (R.wedge_bp_at_nifty_plus25[i].s76).toFixed(0) + " bp"]);
const mcBy = (br, g) => R.monte_carlo.find((m) => m.bracket === br && m.regime === g);
const t5 = R.grid.map((g, i) => {
  const s = mcBy(g.bracket, "s76"), l = mcBy(g.bracket, "ltcg10");
  return [brShort[i], pct(s.ncd_at), pct(s.median_irr), pct(s.prob_beats_ncd, 1), pct(l.median_irr), pct(l.prob_beats_ncd, 1)];
});
const BT = R.backtest;
const t6 = BT.rows.map((r, i) => [brShort[i + 1], inr(r.expected_tax_10pct), inr(r.actual_tax_50AA), inr(r.extra_tax),
  pct(r.cagr_expected), pct(r.cagr_actual)]);
const I = R.issuer;
const tfbS = R.tfb_sens;

// ---------------------------------------------------------------- content
const groupRows = [1, 2, 3, 4].map((n) => [String(n), "[Name]", "[Roll number]", "[Email]"]);

const titlePage = [
  new Paragraph({ spacing: { before: 1400 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "TAXATION OF FINANCIAL INSTRUMENTS", size: 22, color: "595959", bold: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [new TextRun({ text: "Term Paper: Topic 7", size: 22, color: "595959" })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: "Corporate Bonds versus Market-Linked Debentures", size: 40, bold: true, color: ACCENT })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 800 }, children: [new TextRun({ text: "How Does Taxation Change Investor Returns?", size: 30, color: ACCENT })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [new TextRun({ text: "Group members", bold: true, size: 22 })] }),
  table(["#", "Name", "Roll number", "Email"], groupRows, [6, 34, 26, 34]),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 600 }, children: [new TextRun({ text: "Submitted: 30 November 2026", size: 22 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Tax law as applicable for tax year 2026-27 under the Income-tax Act, 2025", size: 20, italics: true, color: "595959" })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Supporting files: model/model.py, model/Model_Results.xlsx, model/results.json", size: 20, italics: true, color: "595959" })] }),
  new Paragraph({ children: [new PageBreak()] }),
];

const body = [
  H1("Abstract"),
  P("Until March 2023, a listed market-linked debenture (MLD) let a high-income investor turn what was economically a fixed-income return into a long-term capital gain taxed at 10% (about 12% with surcharge and cess), while the coupon on an ordinary non-convertible debenture (NCD) was taxed at slab rates of up to 42.7%. The Finance Act, 2023 closed this gap with section 50AA, which the Income-tax Act, 2025 continues as **section 76**: gains on an MLD are now short-term capital gains taxed at slab rates, whatever the holding period. We use real term sheets (a Muthoot Fincorp listed NCD issue of April 2025, the NHAI 7.39% tax-free bond of 2031, and the InCred 1.3x Nifty MLD of 2021) to build a three-year after-tax yield model for six investor brackets, three tax regimes and a range of Nifty outcomes. We add a Monte Carlo simulation, an issuer-side pricing check and a back-test of an actual matured MLD."),
  P("We find that under current law, an MLD needs the Nifty to rise about **24% over three years** just to match the NCD after tax, and this threshold is almost the same in every bracket. Under the old rule, a top-bracket investor needed only about **16–17%**. At a +25% Nifty outcome, the MLD's after-tax advantage over the NCD for an investor earning over ₹2 crore falls from about 286 basis points a year to about 33. The tax change did not make MLDs worse investments before tax. It removed a tax subsidy that mainly benefited the highest-income investors, so the choice now turns on market view, credit quality and liquidity rather than on tax."),

  H1("1. The financial decision"),
  P("Consider a resident individual with ₹10 lakh to place for three years in a listed debt instrument. Three families of listed instruments are realistically available."),
  B("**Plain listed bonds and NCDs.** Public issues by NBFCs and PSUs pay a fixed coupon, annually or on maturity (\"cumulative\"), and trade on BSE/NSE."),
  B("**Listed tax-free PSU bonds.** These were last issued in 2015–16 but still trade in the secondary market. Their coupons are exempt from tax."),
  B("**Principal-protected market-linked debentures (PP-MLDs).** These are debentures whose redemption amount depends on an equity index, usually the Nifty 50. The principal is repaid at maturity, subject to issuer credit risk, and the upside is a multiple (the *participation rate*) of the index return."),
  P("Before tax, these instruments differ in risk and payoff shape. After tax, until 2023, they also differed sharply in how the return was characterised: as **interest** (taxed at slab rates every year), as an **exempt** receipt, or as a **capital gain** (taxed at a concessional rate on exit). For a wealthy investor, that characterisation was often worth more than the difference in pre-tax yield. MLDs were sold mainly to high-net-worth investors and family offices with minimum tickets of ₹10 lakh, and they were marketed largely on this tax arbitrage. The decision we study is therefore: **given an investor's tax bracket and market view, which instrument maximises after-tax return over a common horizon, and how much of the answer is driven by tax rather than economics?**"),

  H1("2. Instruments and term sheets"),
  P("We use actual term sheets wherever possible. Table 1 lists the instruments and the source of each parameter. All amounts are per ₹1,000 invested, and the horizon is fixed at three years so that every instrument is compared over an identical period."),
  TCap("Table 1. Instruments modelled"),
  table(["", "Instrument", "Key terms (source)", "Risk / liquidity"], [
    ["A", "Listed secured NCD, annual interest", "Muthoot Fincorp Ltd public NCD, Tranche V (open 29 Apr–13 May 2025), **Series 6**: 36 months, 9.65% p.a. annual, face value ₹1,000, listed on BSE", "CRISIL AA-/Stable; NBFC credit risk; thin secondary market"],
    ["B", "Listed secured NCD, cumulative", "Same issue, **Series 10**: 36 months cumulative, ₹1,318.67 on maturity (effective yield 9.65%)", "As A; no interim cash flow"],
    ["C", "Listed tax-free bond", "NHAI 7.39% bonds, ISIN INE906B07EO8, allotted 9 Mar 2016, maturity 9 Mar 2031, annual interest on 1 October. Bought on 1 Oct 2026 and sold on 1 Oct 2029 at an **assumed** 5.60% YTM", "AAA (sovereign-owned); exchange-traded but illiquid"],
    ["D", "PP-MLD on Nifty 50", "Structure of InCred Financial Services' 1.3x Nifty MLD (allotted 1 Jun 2021, matured 4 Oct 2024): 100% principal protection, **130% participation** in Nifty 50 price return. Payoff = 1,000 × [1 + 1.3 × max(0, R)], where R is the 3-year Nifty return", "Issuer (NBFC) credit risk; valuation by SEBI-mandated agency; very limited liquidity"],
  ], [4, 20, 48, 28]),
  P("Two points about the data. First, the Muthoot Fincorp series show directly that the *pre-tax* yield of the annual and cumulative options is identical (9.65%), so any difference between A and B after tax is purely a tax-timing effect. Second, we could not obtain the InCred MLD's original key information document. Its fixing dates and averaged Nifty levels (initial ≈ 15,733 from three observations in June–July 2021; final ≈ 22,950 from observations on 28 Dec 2023 and 27 Jun 2024) are taken from a published post-maturity case study. We treat them as a reconstruction rather than an audited payout, and use them only for the back-test in Section 5.5."),

  H1("3. Tax provisions that drive the decision"),
  P("The Income-tax Act, 2025 replaced the Income-tax Act, 1961 from 1 April 2026, and introduced the single \"tax year\" in place of the previous-year/assessment-year pair. For transactions in tax year 2026-27 we apply the 2025 Act. Because most of the case law and commentary uses the old numbering, Table 2 shows both. The rates are statutory. The column \"Our reading\" separates our interpretation from the text of the law."),
  TCap("Table 2. Provisions applied (resident individual, new regime, tax year 2026-27)"),
  table(["Item", "Income-tax Act, 2025", "1961 Act equivalent", "Treatment / rate", "Our reading / assumption"], [
    ["Interest on NCD", "Income from other sources", "s.56", "Slab rates; surcharge up to 25% (new regime); 4% cess", "Cumulative NCD premium taxed on receipt (cash basis); accrual basis tested in 5.6"],
    ["TDS on interest", "s.393(1), Table Sl. 5(i)", "s.193", "10% where interest exceeds ₹10,000 a year; listed demat debentures no longer exempt (since 1 Apr 2023)", "Credit against final tax; ignored except as cash-flow timing"],
    ["MLD gains", "**s.76**", "**s.50AA** (Finance Act 2023)", "Gain on transfer, redemption or maturity treated as **short-term capital gain**, irrespective of holding period; no indexation; slab rates", "Applies to all MLDs redeemed on or after 1 Apr 2023, whatever the date of acquisition"],
    ["Gains on listed bonds held > 12 months", "s.197", "s.112", "12.5% without indexation (transfers on or after 23 Jul 2024); 10% earlier; surcharge capped at 15%", "Used for the tax-free bond and the counterfactual regimes"],
    ["Unlisted bonds/debentures", "s.76", "s.50AA as amended 2024", "Always short-term from 23 Jul 2024", "Not modelled; supports the policy reading in Section 6"],
    ["Tax-free PSU bond interest", "Exempt-income schedule", "s.10(15)(iv)(h)", "Exempt", "Capital loss on sale set off against other long-term gains"],
  ], [16, 16, 14, 28, 26]),
  P("The effective marginal rates (including surcharge and cess) for the six brackets are: Nil; 10.40% (10% slab); 20.80% (20% slab); 31.20% (30% slab); 35.88% (income above ₹1 crore, 15% surcharge); and 39.00% (above ₹2 crore, where the new-regime surcharge is capped at 25%). The matching long-term capital gains rates are 13.00% (12.5% plus cess) and 14.95% once the 15% surcharge cap applies. Under the pre-July-2024 10% rate they are 10.40% and 11.96%. We use marginal rates because the investment is an increment to the investor's existing income. Rebates and the basic exemption are ignored. In particular, under the new regime a resident whose total income stays within ₹12 lakh pays no tax because of the rebate (s.87A of the 1961 Act, carried into the 2025 Act). That rebate does not cover tax on special-rate capital gains, so our 10%-slab row applies only to investors whose income exceeds ₹12 lakh."),
  P("**Why section 76 matters.** Before 2023, a listed MLD held for more than 12 months produced a long-term capital gain taxed at 10% without indexation. The issuer, meanwhile, could deduct the redemption premium as an interest-like financing cost. The instrument therefore converted ordinary income into a capital gain. Section 50AA, now section 76, ends this by treating the gain as short-term. Two features are important. First, it uses a **non-obstante** override, so the 12-month holding-period test does not apply. Second, the condition \"acquired on or after 1 April 2023\" applies only to specified mutual funds, not to MLDs. **Legacy MLDs bought in 2020–22 and redeemed after 1 April 2023 were therefore taxed at slab rates**, contrary to what investors expected when they bought them. We quantify this in Section 5.5."),

  H1("4. Model and assumptions"),
  P("The model (model/model.py) computes the after-tax internal rate of return of each instrument from its dated cash flows. Taxes are paid in the year the income arises: every year for the annual NCD, and at maturity for the cumulative NCD and the MLD. The main equations are:"),
  B("Annual NCD: cash flows −1,000; 96.5(1−t) in years 1 and 2; 1,000 + 96.5(1−t) in year 3, where t is the slab rate."),
  B("Cumulative NCD: −1,000 at the start; 1,318.67 − t × 318.67 at year 3."),
  B("Tax-free bond: the dirty price is computed from the actual remaining cash flows (coupons on 1 October and a broken-period coupon at maturity on 9 Mar 2031), discounted at the assumed YTM. Purchase price is ₹" + R.tfb_prices.buy.toFixed(2) + " and sale price ₹" + R.tfb_prices.sell.toFixed(2) + ". Coupons are exempt. The ₹" + (R.tfb_prices.buy - R.tfb_prices.sell).toFixed(2) + " capital loss is long-term and, we assume, set off against the investor's other long-term gains."),
  B("MLD: maturity value V = 1,000 × [1 + 1.3 × max(0, R)]. After-tax IRR = [(V − τ(V − 1,000))/1,000]^(1/3) − 1, where τ is the slab rate under s.76, or the LTCG rate under the counterfactual regimes."),
  P("**Break-even.** We solve for the three-year Nifty return R* at which the MLD's after-tax IRR equals the annual NCD's after-tax IRR r: R* = [(1 + r)³ − 1] / [1.3 × (1 − τ)]."),
  P("**Monte Carlo.** The Nifty 50 price index follows geometric Brownian motion with drift 10% and volatility 16% a year (200,000 paths). This is a real-world distribution, so it includes an equity risk premium. **Issuer pricing check.** We price the MLD the way an issuer hedges it: a zero-coupon bond at the issuer's own funding cost (9.65%, the NCD yield) plus an at-the-money three-year call priced with Black–Scholes (risk-free rate 6.3%, dividend yield 1.3%, volatility 16%). Every assumption is listed in the INPUTS block of the script and in the \"Inputs\" sheet of the workbook."),

  H1("5. Results"),
  H2("5.1 After-tax yields by bracket"),
  P("Table 3 and Figure 1 show the base case. Before tax (the Nil row), the NCD earns 9.65% and the tax-free bond 5.60%, and the MLD earns from 0% to about 15% a year across the Nifty outcomes shown. Tax narrows the gaps. For investors in the 30% slab and above, the NCD's after-tax yield (5.9–6.6%) falls to within about one percentage point of the tax-free NHAI bond (5.8%), which carries AAA rather than AA- credit risk. For an investor earning over ₹2 crore, the difference is only about 9 basis points."),
  TCap("Table 3. After-tax IRR (% p.a.), 3-year horizon, current law"),
  table(["Bracket", "A: NCD annual", "B: NCD cumulative", "C: NHAI tax-free", "D: MLD, Nifty +10%", "D: MLD, Nifty +25%", "D: MLD, Nifty +40%"], t3, [22, 13, 13, 13, 13, 13, 13]),
  fig("fig1_irr_by_bracket.png", 6.2, 3.4 / 7.2),
  Cap("Figure 1. After-tax IRR by bracket (MLD shown at a +25% Nifty outcome, taxed under s.76). Source: model/model.py."),
  P("The cumulative NCD beats the annual series by 9–21 basis points in every taxed bracket, even though both have the same pre-tax yield. The only reason is **deferral**: tax on three years of interest is paid at maturity instead of yearly. The MLD has the same deferral advantage, and under s.76 deferral is its **only** remaining tax advantage over a fixed-coupon NCD."),

  H2("5.2 Break-even market return and the size of the tax wedge"),
  TCap("Table 4. Break-even 3-year Nifty return for the MLD to match the annual NCD after tax, and MLD advantage at +25%"),
  table(["Bracket", "NCD after-tax IRR", "R*: LTCG 10% (pre-2023)", "R*: LTCG 12.5%", "R*: s.76 (current)", "MLD advantage at +25%, pre-2023", "MLD advantage at +25%, s.76"], t4, [22, 12, 13, 12, 12, 15, 14]),
  fig("fig2_breakeven.png", 6.2, 3.2 / 7.2),
  Cap("Figure 2. Break-even Nifty return by bracket and tax regime. Source: model/model.py."),
  P("Table 4 contains the main finding. **Under current law, the break-even is about 24% in every bracket.** Because the MLD gain and the NCD interest are now taxed at the same slab rate, tax scales both returns by roughly the same factor (1 − t) and has almost no effect on which one is better. The small decline from 24.5% to 23.6% comes from deferral alone. **Under the pre-2023 rule, the break-even fell steeply with income**: from 24.5% for a non-taxpayer to 16.4% for an investor above ₹2 crore. The old rule effectively gave the MLD a head start of about 7 percentage points of index return in the top bracket, worth roughly 286 basis points a year at a +25% outcome, and this head start grew with the investor's tax rate. For a 10%-slab investor, the old regime made almost no difference, because 10% LTCG is close to a 10% slab. **Most of the pre-2023 MLD advantage therefore went to the highest-income investors.**"),
  fig("fig3_mld_payoff.png", 6.2, 3.4 / 7.2),
  Cap("Figure 3. After-tax MLD return against the Nifty outcome, investor with income above ₹1 crore. Source: model/model.py."),
  P("Figure 3 shows the same result as a payoff diagram. The kinked MLD line pivots at zero. Taxing the gain at slab rates instead of 10% flattens its slope by about 27%, which moves the point where it crosses the NCD line from about 17% to about 24%. Below a zero Nifty return the regimes give the same result, because a principal-protected MLD returning only par has no gain to tax and no loss to deduct. The investor still loses three years of time value, which is the cost of the protection."),

  H2("5.3 Probability-weighted outcomes (Monte Carlo)"),
  TCap("Table 5. Monte Carlo: median after-tax MLD IRR and probability of beating the annual NCD"),
  table(["Bracket", "NCD after tax", "MLD median IRR, s.76", "P(MLD > NCD), s.76", "MLD median IRR, pre-2023", "P(MLD > NCD), pre-2023"], t5, [24, 14, 16, 15, 16, 15]),
  P("With a 10% real-world equity drift, the median three-year Nifty return is " + pct(R.mc_nifty_median_3y, 1) + ", and in " + pct(R.mc_prob_nifty_nonpositive, 1) + " of paths it is zero or negative, so the MLD returns only principal. Under s.76 the MLD beats the NCD in about **56–57% of paths in every bracket**. Under the old rule the probability rose with income, to about **65%** for the top bracket. The median after-tax IRR of the MLD for a >₹1 crore investor falls from " + pct(mcBy("30% + 15% SC (>1 Cr)", "ltcg10").median_irr) + " to " + pct(mcBy("30% + 15% SC (>1 Cr)", "s76").median_irr) + ". Note that a higher median does not make the MLD the better investment. It carries equity risk that the NCD does not, and the 5th-percentile outcome is 0% in every case."),

  H2("5.4 What the investor pays for the structure (issuer view)"),
  P("At the issuer's 9.65% funding cost, a three-year zero-coupon bond paying ₹1,000 costs ₹" + I.zcb_pv.toFixed(2) + ". This leaves ₹" + I.option_budget.toFixed(2) + " per ₹1,000 to buy Nifty upside. An at-the-money three-year call costs about ₹" + I.atm_call.toFixed(2) + " (17.96% of notional). The fair participation is therefore about **" + pct(I.fair_participation_gross, 0) + "**, or about **" + pct(I.fair_participation_net_fee, 0) + "** after a 2% distribution fee. The traded 130% leaves an implied structuring margin of about ₹" + I.implied_margin_at_130pct.toFixed(0) + " per ₹1,000 (0.8%) on top of any fee. So the MLD is economically a **bond plus a call option**, and its pre-tax pricing was not unreasonable. Because the protection is funded at the NBFC's own credit spread, **the investor bears the same issuer default risk as an NCD holder** of that issuer, while also giving up the fixed coupon."),

  H2("5.5 Back-test: a real MLD caught by the rule change"),
  P("The InCred 1.3x Nifty MLD was allotted on 1 June 2021, when listed MLDs held for more than 12 months were taxed at 10%, and it matured on 4 October 2024, after s.50AA applied. On the reconstructed fixings, the Nifty rose " + pct(BT.nifty_ret, 1) + " and the MLD paid " + pct(BT.gross_ret, 1) + " gross over " + BT.years.toFixed(2) + " years (" + pct(BT.gross_cagr, 1) + " CAGR). That is a successful structured product before tax. Table 6 compares the tax the investor expected to pay at purchase with the tax actually due, per ₹1 lakh invested."),
  TCap("Table 6. InCred 1.3x Nifty MLD (2021–24), per ₹1,00,000: expected vs actual tax"),
  table(["Bracket", "Tax expected (LTCG 10%)", "Tax due (s.50AA, slab)", "Extra tax", "After-tax CAGR expected", "After-tax CAGR actual"], t6, [24, 15, 15, 14, 16, 16]),
  P("For a 30%-slab investor, the change in law tripled the tax bill and cut the after-tax CAGR by about 2.8 percentage points. For an investor above ₹2 crore it cut the CAGR by about 3.7 points. The statute is prospective (it applies to transfers from 1 April 2023), but for holders of long-dated instruments it worked **retrospectively in economic effect**: their after-tax return depended on a law passed after they bought. This is a material, and often overlooked, risk of buying an instrument mainly for its tax treatment."),

  H2("5.6 Sensitivity to alternative assumptions"),
  B("**Accrual versus receipt basis for the cumulative NCD.** If the interest is taxed as it accrues, Series 10 has the same after-tax yield as an annually compounding coupon. Its advantage over Series 6 (up to 21 bp a year) disappears. The MLD keeps its deferral advantage, because a contingent index-linked gain cannot accrue before the final fixing, so under the accrual basis the MLD's tax edge over both NCD series becomes slightly larger."),
  B("**Tax-free bond exit yield.** If yields rise to 6.5% or 7.5% at exit, the NHAI bond's after-tax IRR (13% LTCG bracket) falls from " + pct(tfbS[1].irr_13pct) + " to " + pct(tfbS[2].irr_13pct) + " and " + pct(tfbS[3].irr_13pct) + ". If the investor has no other long-term gains to absorb the capital loss, the base case falls to 5.60%. Holding the bond to its 2031 maturity removes this price risk."),
  B("**Credit risk.** A 1% annual default probability with 50% recovery reduces the expected yield of both the AA- NCD and the NBFC-issued MLD by about 50 bp. This leaves their comparison almost unchanged but narrows their lead over the AAA NHAI bond."),
  B("**TDS.** At 10%, TDS on NCD interest is only a timing difference for slab taxpayers. For Nil-bracket investors who do not file Form 121 (formerly 15G/15H), it means cash is held until a refund."),

  H1("6. What should investors, issuers and policymakers do?"),
  H2("Investors"),
  N("**Choose an MLD for its market view, not for tax.** Under s.76 the tax treatment of an MLD and an NCD from the same issuer is essentially the same. Buy the MLD only if you expect the Nifty to rise more than about 24% over three years *and* you are comfortable holding equity risk with an NBFC's credit risk. Otherwise, a cumulative NCD from the same issuer gives the same deferral with a certain return."),
  N("**Investors in the 30% slab and above should look at tax-free bonds in the secondary market.** After tax, an AAA NHAI bond yielding about 5.6–5.8% is within about 10–90 bp of an AA- NCD for these investors (87 bp in the 30% slab, 9 bp above ₹2 crore). For lower-bracket investors, the NCD's higher pre-tax yield wins."),
  N("**Prefer cumulative options when taxed on receipt**, and confirm the method of accounting with your tax adviser, since the advantage depends on it."),
  N("**Treat tax-motivated structures as carrying regulatory risk.** The InCred back-test shows that a change in law can remove 3–4 percentage points a year of return from an instrument already held."),
  H2("Issuers"),
  P("Issuers can no longer sell MLDs on the strength of tax arbitrage. They must compete on participation and payoff design. Since our pricing check shows that fair participation at current funding costs is about 123–134%, issuers of lower credit quality with high funding costs actually have *more* option budget. Investors should therefore read a high participation rate as a sign of a **higher credit spread**, not as generosity. Commentators describe the MLD market after 2023 as having largely collapsed, and NBFCs moved back to plain NCDs, which is consistent with our finding that the tax wedge was the product's main selling point."),
  H2("Policymakers"),
  P("Section 76 brought the tax treatment in line with the economics. An MLD is a debt contract whose return replaces interest, and taxing that return as a long-term capital gain mainly benefited investors in the highest brackets. The 2024 extension of s.50AA to unlisted bonds follows the same logic. Two inconsistencies remain. First, a listed plain bond bought at a discount in the secondary market can still turn part of its yield into a long-term gain taxed at 12.5% under s.197, so the line between \"interest\" and \"gain\" now depends on how an instrument is labelled and where it was bought. Second, applying s.76 to MLDs bought before the change created the legacy-holder losses shown in Table 6. Grandfathering existing holdings, as was done for land and buildings in 2024, would have protected investor confidence at little revenue cost. A consistent principle would tax the **yield component** of any debt instrument at slab rates and only genuine market-value changes as capital gains."),

  H1("7. Conclusion"),
  P("We asked whether tax, rather than the economics of the instruments, decides the choice between a plain corporate bond and a market-linked debenture. The answer has three parts."),
  N("**Before April 2023, tax decided the choice for wealthy investors.** Taxing MLD gains at 10% instead of slab rates lowered the Nifty return an MLD needed to beat an NCD from about 24% to about 16% for the top bracket. At a +25% Nifty outcome this was worth about 2.9 percentage points a year, and the benefit grew with income.", 2),
  N("**Today tax is almost neutral.** Under s.76, MLD gains and NCD interest are both taxed at slab rates, so the break-even is about 24% in every bracket. The MLD's only remaining tax advantage is that tax is paid at maturity, and a cumulative NCD offers the same deferral.", 2),
  N("**The choice now rests on risk, not tax.** An MLD is an NCD plus a Nifty call option and carries the same issuer credit risk. It suits only investors with a strong positive view on equities. High-bracket investors who want safety should instead compare NCDs with secondary-market tax-free bonds, which are now nearly as good after tax.", 2),
  P("For policymakers, s.76 correctly taxes the yield on a debt instrument as income. The InCred case shows, however, that future changes of this kind should protect investors who already hold the instruments."),
  H1("8. Limitations"),
  P("Our MLD is a stylised three-year version of a real 40-month term sheet, and the back-test uses fixing levels from a secondary source. The tax-free bond's market yield is assumed, not quoted. We use marginal rates, which ignores the ₹12 lakh rebate and the basic exemption for lower brackets. The Monte Carlo uses a single-factor lognormal index with no stochastic volatility. Credit risk is treated only as a sensitivity. Where we read the law (the receipt basis for cumulative interest, the scope of s.76 for legacy MLDs, and the set-off of long-term capital losses), we have said so in Table 2."),

  H1("References"),
  ...[
    "Income-tax Act, 2025 (in force 1 April 2026): ss. 76, 196–198, 393; and s. 536 (repeal and savings). Income Tax Department, incometaxindia.gov.in.",
    "Income-tax Act, 1961: ss. 2(42A), 10(15)(iv)(h), 50AA, 56, 112, 193 (as amended by the Finance Act, 2023 and the Finance (No. 2) Act, 2024).",
    "Finance Act, 2023, s. 50AA inserted, effective AY 2024-25; withdrawal of the TDS exemption for listed demat debentures.",
    "Finance (No. 2) Act, 2024: capital gains rates for transfers on or after 23 July 2024; s. 50AA extended to unlisted bonds and debentures.",
    "Muthoot Fincorp Ltd, Tranche V Prospectus, Public Issue of Secured Redeemable NCDs (April 2025), series terms as reported by Chittorgarh.com and InvestorGain.",
    "National Highways Authority of India, Tax-Free Secured Redeemable Non-Convertible Bonds, Tranche II (2015–16), term sheet; ISIN INE906B07EO8 (CRISIL AAA).",
    "InCred Financial Services Ltd, 1.3x Nifty 50 Principal Protected MLD (allotted 1 Jun 2021, matured 4 Oct 2024), as reconstructed in BiddEasy, \"1.3x InCred Nifty MLD\" case study.",
    "Vinod Kothari Consultants (2021), \"Market-Linked Debentures: Real or Illusory?\" and (2023), \"Shorn of tax benefit, MLDs now face tax deduction on payouts\".",
    "Taxmann (2023), \"Market-Linked Debentures Investment: Impact of Finance Act 2023\".",
    "SEBI, Master Circular for Issue and Listing of Non-convertible Securities, Securitised Debt Instruments, Security Receipts, Municipal Debt Securities and Commercial Paper (as amended), which consolidates the earlier operational circulars: framework for principal-protected MLDs (PP-MLD rating prefix, valuation agencies, minimum ticket).",
    "Black, F. and Scholes, M. (1973), \"The Pricing of Options and Corporate Liabilities\", *Journal of Political Economy*, 81(3), 637–654.",
    "TaxGuru, \"Section 50AA: Judicial Interpretations vs Legislative Clarity in Income Tax Bill 2025\"; ITAct2025.org, \"Section 197: Tax on long-term capital gains\".",
  ].map((t) => new Paragraph({ numbering: { reference: "ref", level: 0 }, children: runs(t, { size: 19 }), spacing: { after: 60 } })),

  H1("Appendix A. Reproducing the results"),
  P("All numbers in the tables are generated by **model/model.py** (Python 3, with numpy, scipy, matplotlib and openpyxl). Running `python model.py` rewrites **results.json**, the Excel workbook **Model_Results.xlsx** (sheets: Inputs, Brackets, After-tax IRR grid, Breakeven, Monte Carlo, InCred backtest, Issuer pricing) and the three figures. The tables in this paper are filled in directly from results.json by build_paper.js. Changing any assumption in the INPUTS block, such as the participation rate, the tax-free bond yield or the slab rates, and re-running reproduces the whole analysis."),
  H1("Appendix B. Disclosure of AI use"),
  P("As permitted by the course guidelines, the group used an AI assistant (Claude, by Anthropic) to search for and summarise public sources on the tax provisions and term sheets, to draft the Python model and the first draft of the text, and to format the document. The group chose the topic, the instruments and the scenarios. The group checked the statutory provisions against the Income-tax Act, 2025 and 1961 texts, checked the cash flows and results, and takes full responsibility for the analysis, interpretations and any errors."),
];

const doc = new Document({
  creator: "Term paper group",
  title: "Corporate Bonds versus Market-Linked Debentures",
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 28, bold: true, color: ACCENT, font: FONT }, paragraph: { outlineLevel: 0, keepNext: true } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 24, bold: true, color: "2E75B6", font: FONT }, paragraph: { outlineLevel: 1, keepNext: true } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] },
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 300 } } } }] },
    { reference: "ref", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "[%1]", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 540 } } } }] },
  ] },
  sections: [
    { properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: titlePage },
    {
      properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 }, pageNumbers: { start: 1 } } },
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Corporate Bonds vs Market-Linked Debentures: Taxation and Investor Returns", size: 16, color: "808080", italics: true })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "808080" })] })] }) },
      children: body,
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, "Term_Paper_Topic7.docx"), buf);
  console.log("written");
});
