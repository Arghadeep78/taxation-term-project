// Builds Term_Paper_Topic7.docx from the text below + model/results.json + model/validation.json
// Run after: python model/model.py && python model/validate.py
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, ImageRun, Footer, Header, PageNumber, LevelFormat, PageBreak,
  TableOfContents, VerticalAlign,
} = require("docx");

const R = JSON.parse(fs.readFileSync(path.join(__dirname, "model/results.json"), "utf8"));
const V = JSON.parse(fs.readFileSync(path.join(__dirname, "model/validation.json"), "utf8"));

// ---------------------------------------------------------------- formatting helpers
const pct = (v, d = 2) => (v * 100).toFixed(d) + "%";
const num = (v, d = 1) => (v * 100).toFixed(d);
const inr = (v) => "₹" + Math.round(v).toLocaleString("en-IN");
const bps = (v) => { const r = Math.round(v); return (r < 0 ? "−" : "") + Math.abs(r) + " bp"; };
const idx = (v) => v.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
// Word puts no space after a table, so the next paragraph sits on its bottom border; add a small gap.
const spaceTables = (xs) => xs.flatMap((x, i) => x instanceof Table && !(xs[i + 1] instanceof Table) ? [x, new Paragraph({ spacing: { before: 0, after: 120, line: 240 }, children: [new TextRun({ text: "", size: 8 })] })] : [x]);
const rs = (s) => s.replace(/^Rs /, "₹");
const FONT = "Times New Roman";
const ACCENT = "000000";
const HEAD_FILL = "2B5748";   // table header fill used in the BTP report

// Sources in data/sources.csv that the paper no longer cites; they are left out of the reference list and the rest renumbered.
const DROPPED_REFS = [13];
const refNo = (n) => { if (DROPPED_REFS.includes(n)) throw new Error("cites dropped source S" + n); return n - DROPPED_REFS.filter((d) => d < n).length; };
function runs(text, base = {}) {
  text = text.replace(/\[(S\d{2}(?:,\s*S\d{2})*)\]/g, (m, g) => "[" + g.split(/,\s*/).map((x) => refNo(parseInt(x.slice(1), 10))).join(", ") + "]");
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
const BODY = [];
const BODY_LINE = Number(process.env.BODY_LINE || 300);   // 1.25 line spacing
const BODY_SIZE = Number(process.env.BODY_SIZE || 24);   // 12 pt                       // collects body text for the word count
const P = (t, o = {}) => { BODY.push(t); return new Paragraph({ children: runs(t), spacing: { after: 160, line: BODY_LINE }, alignment: AlignmentType.JUSTIFIED, ...o }); };
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)], spacing: { before: 280, after: 120 },
  pageBreakBefore: /^[1-8]\. |^References/.test(t) });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)], spacing: { before: 200, after: 100 } });
const B = (t) => { BODY.push(t); return new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(t), spacing: { after: 100, line: BODY_LINE }, alignment: AlignmentType.JUSTIFIED }); };
const N = (t, inst = 1) => { BODY.push(t); return new Paragraph({ numbering: { reference: "num", level: 0, instance: inst }, children: runs(t), spacing: { after: 120, line: BODY_LINE }, alignment: AlignmentType.JUSTIFIED }); };
const Cap = (t) => new Paragraph({ children: runs(t.replace(/^(Figure \d+)\.\s/, "$1: "), { size: 21 }), spacing: { before: 100, after: 280 }, alignment: AlignmentType.CENTER });
const TCap = (t) => new Paragraph({ children: [new TextRun({ text: t.replace(/^(Table [A-Z]?\d+)\.\s/, "$1: "), size: 21 })], alignment: AlignmentType.CENTER, spacing: { before: 240, after: 120 }, keepNext: true });
const Note = (t) => new Paragraph({ children: runs(t, { size: 16, color: "595959" }), spacing: { before: 40, after: 180 } });

const TABLE_W = 9026;
const border = { style: BorderStyle.SINGLE, size: 4, color: "8C8C8C" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(head, rows, widths, opts = {}) {
  const sum = widths.reduce((a, b) => a + b, 0);
  const w = widths.map((x) => Math.round((x / sum) * TABLE_W));
  w[w.length - 1] += TABLE_W - w.reduce((a, b) => a + b, 0);
  const size = opts.size || 19;
  const cell = (txt, i, isHead, shade) => new TableCell({
    width: { size: w[i], type: WidthType.DXA }, borders, verticalAlign: VerticalAlign.CENTER,
    shading: isHead ? { type: ShadingType.CLEAR, fill: HEAD_FILL, color: "auto" } : undefined,
    margins: { top: 70, bottom: 70, left: 100, right: 100 },
    children: [new Paragraph({ alignment: i === 0 || opts.leftAll ? AlignmentType.LEFT : AlignmentType.CENTER, keepNext: !!opts.keep,
      children: runs(String(txt), isHead ? { size, bold: true, color: "FFFFFF" } : { size }) })],
  });
  return new Table({
    width: { size: TABLE_W, type: WidthType.DXA }, columnWidths: w,
    rows: [new TableRow({ tableHeader: true, cantSplit: true, children: head.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false, ri % 2 === 1)) }))],
  });
}
function fig(file, ratio, wIn = 6.3) {
  const buf = fs.readFileSync(path.join(__dirname, "figures", file));
  return new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120 },
    children: [new ImageRun({ type: "png", data: buf, transformation: { width: wIn * 96, height: wIn * 96 * ratio } })] });
}
function parseCSV(text) {
  const rows = []; let row = [], f = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) { if (c === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true;
    else if (c === ",") { row.push(f); f = ""; }
    else if (c === "\n") { row.push(f); rows.push(row); row = []; f = ""; }
    else if (c !== "\r") f += c;
  }
  if (f || row.length) { row.push(f); rows.push(row); }
  return rows;
}

// ---------------------------------------------------------------- numbers used in the text
const G = R.grid, BE = R.breakeven, W = R.wedge_bp_at_plus25, I = R.issuer, M = R.market, T = R.tfb;
const L = G.map((g) => rs(g.investor));
const PART = R.part;
const taxed = BE.slice(1);
const beLo = Math.min(...taxed.map((b) => b.s76)), beHi = Math.max(...taxed.map((b) => b.s76));
const mcB = (inv, reg, model = "bootstrap") => R.monte_carlo.find((m) => m.investor === inv && m.regime === reg && m.model === model);
const S = R.mc_summary;
const bt1 = R.backtest1, bt2 = R.backtest2;
const b1 = (inv, pr = 1.0) => bt1.rows.find((r) => r.investor === inv && r.pr === pr);
const b2 = (inv) => bt2.rows.find((r) => r.investor === inv);
const sens = R.sensitivity;
const vchk = (id) => V.checks.find((c) => c.id === id);
const pS76 = taxed.map((b, i) => mcB(G[i + 1].investor, "s76").prob_beats_ncd);
const grid30 = G[2], grid3c = G[5];
const credit30 = R.credit[2];
const tdsD = G.map((g) => (sens.tds_timing[g.investor].A_tds - sens.tds_timing[g.investor].A_paid) * 1e4);
const tdsLo = Math.min(...tdsD.slice(1)).toFixed(0), tdsHi = Math.max(...tdsD.slice(1)).toFixed(0), tdsNil = (-tdsD[0]).toFixed(0);
const bt1Loss = G.slice(1).map((g) => b1(g.investor).xirr_expected - b1(g.investor).xirr_actual);

// ---------------------------------------------------------------- tables
const tInstr = table(["", "Instrument", "Terms used (source)", "Credit / liquidity"], [
  ["A", "Listed secured NCD, annual interest", "Muthoot Fincorp Ltd public issue, Tranche I (prospectus dated 19 Oct 2026; open 23 Oct–5 Nov 2026), **Series VI**: 36 months, 9.10% coupon paid annually (effective yield 9.09%), face value ₹1,000, listed on BSE [S01, S24]", "CRISIL AA/Stable, BWR AA+/Stable; thin secondary market"],
  ["B", "Listed secured NCD, cumulative", "Same issue, **Series X**: 36 months, ₹1,298.91 on maturity per ₹1,000 (effective yield 9.10%) [S01, S24]", "As A; no interim cash flow"],
  ["C", "Listed tax-free PSU bond", "NHAI 7.39% Series IIA, ISIN INE906B07EO8, allotted 9 Mar 2016, matures 9 Mar 2031, interest paid on 1 October and exempt [S02, S03]. Priced at the yield of its last trade, 4.78% on 20 Nov 2026 [S26]: ₹10 lakh buys " + R.worked.C.units + " bonds at a dirty price of ₹" + R.worked.C.dirty_buy.toFixed(2) + ", leaving ₹" + Math.round(R.worked.C.cash) + " in cash", "AAA from four agencies; exchange-traded but illiquid"],
  ["D", "Principal-protected Nifty 50 MLD (3 years, modelled)", "Redemption = 1,000 × [1 + p × max(0, Ā/S₀ − 1)], where Ā is the average of the Nifty 50 closes at 30 and 36 months (the observation design of InCred's term sheets [S05, S06]). Participation p = **" + pct(PART, 1) + "**, solved from issuer pricing at today's market data (Section 3.3)", "Issuer (NBFC, AA) credit risk; listed, very limited liquidity"],
], [4, 18, 52, 26]);

const tProv = table(["Item", "Income-tax Act, 2025", "1961 Act", "Treatment (statute)", "Our reading / assumption"], [
  ["NCD interest", "Income from other sources; slab rates s.202", "s.56, s.115BAC", "Slab rates; surcharge up to 25%; 4% cess", "Taxed on receipt, including the cumulative premium; accrual basis tested in 5.3"],
  ["TDS on interest", "s.393(1), Table entry 5(i)", "s.193", "10% where interest exceeds ₹10,000 a year; listed demat debentures not exempt since 1 Apr 2023", "Timing only; tested in 5.3"],
  ["MLD gains", "**s.76**", "**s.50AA** (Finance Act 2023)", "Gain on transfer, redemption or maturity deemed **short-term**, whatever the holding period; slab rates", "Applies to every MLD redeemed on or after 1 Apr 2023; no grandfathering"],
  ["Long-term gains on listed bonds", "s.197", "s.112", "12.5% without indexation (transfers from 23 Jul 2024; 10% earlier); surcharge capped at 15%", "Tax-free bond sale; counterfactual regimes for D"],
  ["Unlisted bonds", "s.76(2)(b)", "s.50AA as amended 2024", "Always short-term from 23 Jul 2024", "Context for Section 6"],
  ["Tax-free bond interest", "Schedule of exempt income (successor to s.10(15)(iv)(h))", "s.10(15)(iv)(h)", "Exempt for bonds notified under that provision", "Capital loss usable only against other capital gains; immediate set-off tested"],
  ["Rebate", "s.156", "s.87A", "Slab tax rebated up to ₹60,000 if total income ≤ ₹12 lakh; marginal relief above; not available against special-rate tax", "Creates a 'rebate cliff' for lump-sum income (4.1)"],
], [15, 18, 14, 30, 23]);

const mk = M;
const tData = table(["Input", "Value", "Date", "Source"], [
  ["Nifty 50 daily closes", "4,709 trading days", "17 Sep 2007 – 27 Nov 2026", "NSE Indices via Yahoo Finance [S10]"],
  ["Nifty 50 level; India VIX", mk.nifty_now.toLocaleString("en-IN") + "; " + mk.vix_now.toFixed(2) + " (10-yr mean " + mk.vix_avg10.toFixed(2) + ")", "27 Nov 2026", "NSE [S10, S11]"],
  ["Realised Nifty volatility (10 years)", pct(mk.vol10), "Dec 2016 – Nov 2026", "Computed from [S10]"],
  ["G-sec yield, 3 years (5 years)", "7.09% (7.24%)", "26 Nov 2026", "ICRA Analytics, via ABSL tracker [S12]"],
  ["Corporate bond yields, 3 years: AAA / AA / A", "7.99% / 8.74% / 10.05%", "26 Nov 2026", "ICRA Analytics, via ABSL tracker [S12]"],
  ["Nifty 50 dividend yield", "1.43%", "27 Oct 2026", "NSE Indices, as reproduced by Tapetide [S16]"],
  ["3-year cumulative default rate: AAA / AA / A", "0.14% / 0.41% / 0.77%", "FY2015–25", "CRISIL default study, Table A1 [S14]"],
  ["Recovery on default", "33.1% of admitted claims", "to Sep 2026", "IBBI Quarterly Newsletter [S15]"],
  ["NHAI 7.39% 2031: last trade before the valuation date", "₹1,099.50 clean (YTM 4.78%)", "20 Nov 2026", "BSE trade record via RetailBonds [S26]"],
  ["NHAI 7.39% 2031: earlier trade (sensitivity)", "₹1,092.40 clean (YTM 5.25%)", "16 Feb 2026", "BondsIndia [S04]"],
], [34, 24, 18, 24]);

const pick = ["V1d", "V2a", "V3a", "V3f", "V4a", "V5c", "V6c"];
const fmtv = (c, v) => ({ Rs: () => inr(v), index: () => v.toFixed(2), "% of face": () => v.toFixed(3), bp: () => v.toFixed(1) + " bp",
  days: () => v + " days", count: () => String(v), boolean: () => (v ? "true" : "false"), "per 1 notional": () => v.toFixed(4) }[c.unit] || (() => pct(v, 3)))();
const tVal = table(["Check", "Model", "Independent value", "Result"],
  pick.map((id) => { const c = vchk(id); return [c.check, fmtv(c, c.model), fmtv(c, c.reference), c.passed ? "Pass" : "Fail"]; }),
  [58, 14, 16, 12], { size: 16 });

const tGrid = table(["Investor's other income", "Marginal slab rate", "A: NCD annual", "B: NCD cumulative", "C: NHAI tax-free", "D: Nifty +10%", "D: Nifty +25%", "D: Nifty +40%"],
  G.map((g, i) => [L[i], pct(g.mr_slab, 1), pct(g.A), pct(g.B), pct(g.C), pct(g["D_s76_+10%"]), pct(g["D_s76_+25%"]), pct(g["D_s76_+40%"])]),
  [16, 12, 12, 12, 12, 12, 12, 12]);

const tBE = table(["Investor's other income", "R* vs A: counterfactual 10%", "R* vs A: counterfactual 12.5%", "R* vs A: s.76 (current)", "R* vs B: s.76 (current)", "Edge vs A at +25%: 10%", "Edge vs A at +25%: s.76"],
  BE.map((b, i) => [L[i], pct(b.ltcg10, 1), pct(b.ltcg125, 1), pct(b.s76, 1), pct(b.vsB_s76, 1), bps(W[i].ltcg10), bps(W[i].s76)]),
  [18, 14, 14, 13, 13, 14, 14]);

const tMC = table(["Investor's other income", "NCD after tax", "MLD median, s.76", "P(MLD > NCD), s.76", "MLD median, pre-2023", "P(MLD > NCD), pre-2023", "P(MLD > NCD), s.76, GBM"],
  G.map((g, i) => { const s = mcB(g.investor, "s76"), o = mcB(g.investor, "ltcg10"), gb = mcB(g.investor, "s76", "gbm");
    return [L[i], pct(s.ncd_at), pct(s.median), pct(s.prob_beats_ncd, 1), pct(o.median), pct(o.prob_beats_ncd, 1), pct(gb.prob_beats_ncd, 1)]; }),
  [18, 12, 14, 14, 14, 14, 14], { keep: true });

const tIss = table(["Volatility σ", "Funding: AAA (7.99%)", "Funding: AA (8.74%)", "Funding: A (10.05%)"],
  I.grid.map((g) => [pct(g.sigma, 1) + (Math.abs(g.sigma - I.sigma) < 1e-9 ? " (base)" : ""), pct(g.AAA, 0), pct(g.AA, 0), pct(g.A, 0)]),
  [28, 24, 24, 24]);

const tBT1 = table(["Investor's other income", "Extra tax (PR 100%)", "XIRR expected, PR 95%", "XIRR actual, PR 95%", "XIRR expected, PR 100%", "XIRR actual, PR 100%"],
  G.map((g, i) => { const r9 = b1(g.investor, 0.95), r1 = b1(g.investor); return [L[i], inr(r1.extra_tax), pct(r9.xirr_expected), pct(r9.xirr_actual), pct(r1.xirr_expected), pct(r1.xirr_actual)]; }),
  [20, 16, 16, 16, 16, 16]);

const tBT2 = table(["Investor's other income", "MLD pre-tax XIRR", "MLD after tax (s.76)", "MLD after tax, brochure fixings", "MLD after tax, counterfactual 10%", "NCD Series VII after tax"],
  G.map((g, i) => { const r = b2(g.investor); return [L[i], pct(r.xirr_pretax), pct(r.xirr_s76), pct(r.xirr_s76_brochure), pct(r.xirr_ltcg10), pct(r.ncd_at)]; }),
  [20, 14, 16, 17, 17, 16]);
// NHAI thresholds and scenarios; terminal wealth
const tThr = table(["Investor's other income", "A: NCD annual", "B: NCD cumulative", "Yield C needs to beat A", "Yield C needs to beat B", "C at 4.78% (base)", "C at 5.95%"],
  R.tfb_thr.map((t, i) => [L[i], pct(t.A), pct(t.B), pct(t.y_vs_A), pct(t.y_vs_B), pct(R.tfb_scen[0][t.investor]), pct(R.tfb_scen[2][t.investor])]),
  [18, 13, 13, 15, 15, 13, 13]);
const tWealth = table(["Investor's other income", "Reinvestment rate after tax", "A: NCD annual", "B: NCD cumulative", "C: NHAI tax-free", "D: MLD, Nifty +25%"],
  R.wealth.map((w, i) => [L[i], pct(w.reinvest_rate), inr(w.A), inr(w.B), inr(w.C), inr(w.D25)]),
  [20, 16, 16, 16, 16, 16]);
// ---------------------------------------------------------------- appendix tables
const src = parseCSV(fs.readFileSync(path.join(__dirname, "data/sources.csv"), "utf8")).filter((r) => r.length > 3).slice(1);
const tSrc = table(["Id", "Document / data and web address", "Publisher", "Type", "Used for"],
  src.map((r) => [r[0], r[1] + ". " + r[3], r[2], r[5], r[6]]), [7, 46, 17, 13, 17], { size: 13, leftAll: true });

// Appendix C: assumptions, tax rules and a worked computation (Rs 30 L investor)
const tAssume = table(["Assumption", "Value used", "Basis / test"], [
  ["Horizon and amount", "Standardised start 1 Dec 2026, end 1 Dec 2029 (1,096 days); ₹10 lakh in each instrument", "Identical horizon required by the brief; NCD schedule shifted from its allotment date (amounts unchanged)"],
  ["Investors", "Resident individuals, new regime; other income ₹10 L, 18 L, 30 L, 75 L, 1.5 Cr, 3 Cr (all slab income)", "Covers every slab and surcharge band"],
  ["Tax rules", "2026-27 rates held constant to 2029-30", "Finance Act 2026; no announced change"],
  ["Tax timing", "Tax paid on the date the income arises", "TDS-and-refund timing illustrated (5.3)"],
  ["NCDs (A, B)", "Bought at par on allotment; coupons on anniversaries; cumulative interest taxed on receipt", "Prospectus [S01]; accrual basis tested (5.3)"],
  ["NHAI bond (C)", "YTM " + pct(T.ytm) + " (20 Nov 2026 trade) at purchase and sale; whole bonds plus residual cash; capital loss not set off (all-slab investors)", "Observed trade [S26]; 5.25–6.65% and set-off tested (Tables 9, 16)"],
  ["MLD (D)", "100% protection; final level = average of 30- and 36-month closes; participation " + pct(PART, 1), "InCred term sheets [S05, S06]; fair-value pricing (3.3); 100–150% tested"],
  ["Issuer pricing", "AA funding 8.74%; r = 7.09%; dividend yield 1.43%; σ = " + pct(I.sigma, 1) + "; 2% margin", "ICRA Analytics [S12]; σ close to 10-yr mean India VIX; grid in Table 12"],
  ["Nifty distribution", "Block bootstrap, 63-day blocks, 200,000 paths; GBM as a check", "NSE data 2007–2026 [S10]"],
  ["Credit risk", "Constant hazard matching CRISIL 3-yr CDR (AA 0.41%, AAA 0.14%); recovery 33.1% at the next payment date; no tax relief on credit losses", "CRISIL [S14]; IBBI [S15]; conservative"],
  ["Back-tests", "InCred 2021: PR 95% and 100% both shown. Accelerator: allotted 1 Feb 2024, paid 2 Apr 2026, fixings on 29 Feb 2024 and 26 Feb 2026. Benchmark: Muthoot Series VII, allotment assumed 1 Feb 2024, proceeds reinvested at the 1-year G-sec (5.73%) to 2 Apr 2026", "PR not published [S05]; dates and single-date fixings from the KID [S28], payment [S22]; participation and cap from the brochure [S06]; benchmark Series VII [S27]"],
], [18, 47, 35], { leftAll: true });

const tRules = table(["Rule", "Tax year 2026-27 (Income-tax Act, 2025)", "FY 2024-25 (1961 Act; back-test 1 only)"], [
  ["Slab rates (new regime)", "0–4 L nil; 4–8 L 5%; 8–12 L 10%; 12–16 L 15%; 16–20 L 20%; 20–24 L 25%; above 24 L 30% (s.202)", "0–3 L nil; 3–7 L 5%; 7–10 L 10%; 10–12 L 15%; 12–15 L 20%; above 15 L 30% (s.115BAC)"],
  ["Rebate", "Up to ₹60,000 if total income ≤ ₹12 L; marginal relief above; not against special-rate tax (s.156)", "Up to ₹25,000 if total income ≤ ₹7 L; marginal relief (s.87A)"],
  ["Surcharge", "10% above ₹50 L; 15% above ₹1 Cr; 25% above ₹2 Cr (cap); max 15% on special-rate capital gains; marginal relief", "Same"],
  ["Special rates", "Long-term gains on listed bonds 12.5% (s.197); MLD gains at slab (s.76)", "10% before 23 Jul 2024, 12.5% after (s.112); MLD gains at slab (s.50AA)"],
  ["Cess", "4% of tax plus surcharge", "Same"],
], [16, 44, 40], { leftAll: true });

const Wk = R.worked;
const cf = (v) => (v < 0 ? "−" : "") + inr(Math.abs(v));
const fdate = (d) => new Date(d).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric" });
const wkRows = [];
const addInstr = (label, irr, rows, firstOut) => {
  wkRows.push([label, "1 Dec 2026", cf(firstOut), "–", "–", cf(firstOut), pct(irr)]);
  rows.forEach((r) => wkRows.push(["", fdate(r[0]), cf(r[1]), r[2] ? cf(r[2]) : "exempt", r[3] ? cf(-r[3]) : "–", cf(r[4]), ""]));
};
addInstr("A  NCD annual", Wk.A.irr, Wk.A.rows, -1000000);
addInstr("B  NCD cumulative", Wk.B.irr, Wk.B.rows, -1000000);
addInstr("C  NHAI tax-free", Wk.C.irr, Wk.C.rows.slice(1), Wk.C.rows[0][1]);
addInstr("D  MLD, Nifty +25%", Wk.D.irr, Wk.D.rows, -1000000);
const tWorked = table(["Instrument", "Date", "Gross cash flow", "Taxable income", "Tax (−) / saving (+)", "Net cash flow", "After-tax IRR"],
  wkRows, [19, 13, 15, 14, 14, 14, 11], { keep: true });
const tValAll = table(["Id", "Check", "Model", "Reference", "Source", "Result"],
  V.checks.map((c) => [c.id, c.check, fmtv(c, c.model), fmtv(c, c.reference), c.source, c.passed ? "Pass" : "Fail"]),
  [6, 50, 12, 12, 10, 10], { size: 14 });

// ---------------------------------------------------------------- title page
const members = [["1", "Debanshu Ghosh", "23CH3FP56"], ["2", "Arghadeep Ghosh", "23CH3FP53"], ["3", "Jatin Sharma", "23CH3FP52"]];
const centre = (text, o = {}, sp = {}) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: sp, children: [new TextRun({ text, ...o })] });
const logo = fs.readFileSync(path.join(__dirname, "figures", "iitkgp_logo.png"));
const memTable = new Table({
  alignment: AlignmentType.CENTER, width: { size: 5200, type: WidthType.DXA }, columnWidths: [3000, 2200],
  borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE }, insideHorizontal: { style: BorderStyle.NONE }, insideVertical: { style: BorderStyle.NONE } },
  rows: members.map((m) => new TableRow({ children: [
    new TableCell({ width: { size: 3000, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.LEFT, spacing: { after: 60 }, children: [new TextRun({ text: m[1], size: 26 })] })] }),
    new TableCell({ width: { size: 2200, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 60 }, children: [new TextRun({ text: m[2], size: 26 })] })] }),
  ] })),
});
const titlePage = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 240 },
    children: [new ImageRun({ type: "png", data: logo, transformation: { width: 140, height: Math.round(140 * 478 / 695) } })] }),
  centre("INDIAN INSTITUTE OF TECHNOLOGY, KHARAGPUR", { bold: true, size: 28 }, { after: 100 }),
  centre("Autumn Semester 2026", { size: 26 }, { after: 900 }),
  centre("BM60201 Taxation of Financial Instruments", { bold: true, size: 30 }, { after: 500 }),
  centre("Corporate Bonds versus Market-Linked Debentures:", { size: 36, bold: true }, { after: 60, line: 360 }),
  centre("How Does Taxation Change Investor Returns?", { size: 36, bold: true }, { after: 900, line: 360 }),
  centre("Term paper by", { italics: true, size: 24 }, { after: 240 }),
  memTable,
  centre("Tax law as applicable for tax year 2026-27 under the Income-tax Act, 2025 (as amended by the Finance Act, 2026)", { italics: true, size: 20 }, { before: 900 }),
  new Paragraph({ children: [new PageBreak()] }),
];
const tocPage = [
  new Paragraph({ children: [new TextRun({ text: "Contents", bold: true, size: 32 })], spacing: { after: 200 } }),
  new TableOfContents("Contents", { hyperlink: true, headingStyleRange: "1-2" }),
  new Paragraph({ children: [new PageBreak()] }),
];

// ---------------------------------------------------------------- body
const be1 = BE[1], beTop = BE[5];
const QL = (t) => new Paragraph({ children: [new TextRun({ text: t, italics: true })], spacing: { after: 160, line: BODY_LINE }, alignment: AlignmentType.LEFT });
const thr = (lab) => R.tfb_thr.find((t) => t.investor === lab);
const wk = R.worked;
const beVsB = BE[2].vsB_s76;

// validation summary, grouped by type of check
const vGroup = (pre) => V.checks.filter((c) => c.id.startsWith(pre));
const vRow = (pre, what, kind, evidence) => { const g = vGroup(pre); return [what, kind, evidence, g.filter((c) => c.passed).length + " of " + g.length]; };
const tValSum = table(["Type of check", "Kind", "What the model was compared with", "Passed"], [
  vRow("V1", "Term sheets", "Independent", "Muthoot Series VI and X effective yields; the InCred 2021 issuer scenario table (4.50%, 5.60%, 8.16%, 15.08% XIRR) and the Accelerator's stated maximum IRR (14.05%)"),
  vRow("V2", "Bond pricing", "Independent", "NHAI trades of 20 Nov 2026 (model ₹1,099.31 vs ₹1,099.50 at 4.78%) and 16 Feb 2026 (₹1,092.72 vs ₹1,092.40 at 5.25%); coupon-date convention changes the IRR by < 1 bp"),
  vRow("V3", "Market data", "Independent / integrity", "Official closes reproduce the published InCred fixings (15,733.33 and 22,950); no duplicate dates or unexplained gaps; realised volatility 16.3% vs 10-year India VIX 16.4%"),
  vRow("V4", "Option pricing", "Closed form", "Monte Carlo call vs Black–Scholes within two standard errors; put–call parity; averaged call cheaper than vanilla; seed stability"),
  vRow("V5", "Tax engine", "Hand calculation", "Nine hand calculations, including s.156 marginal relief at ₹12 lakh, surcharge relief at ₹50 lakh, the 15% capital-gains surcharge cap and FY 2024-25 slabs"),
  vRow("V6", "Simulation", "Internal cross-check", "Sampling error < 0.12 pp; bootstrap vs GBM within 5 pp; simulated default rate 0.43% vs CRISIL 0.41%"),
], [15, 15, 58, 12], { leftAll: true });

// sensitivity table (Rs 30 L investor unless stated)
const s30 = (k) => sens[k]["Rs 30 L"];
const tSens = table(["Assumption changed", "Base case", "Alternative", "Effect on result"], [
  ["NHAI purchase and sale yield", pct(T.ytm) + " (20 Nov 2026 trade)", "5.25% / 5.95% / 6.65%", "C: " + pct(G[2].C) + " → " + pct(R.tfb_scen[1]["Rs 30 L"]) + " / " + pct(R.tfb_scen[2]["Rs 30 L"]) + " / " + pct(R.tfb_scen[3]["Rs 30 L"])],
  ["NHAI exit yield", pct(T.ytm), "+100 bp", "C: " + pct(G[2].C) + " → " + pct(sens.tfb_exit_yield[2].irr_30L)],
  ["Set-off of NHAI capital loss", "None (all income at slab)", "Investor has other long-term gains", "C: " + pct(wk.C.irr) + " → " + pct(wk.C.irr_offset)],
  ["NHAI interest date", "1 October", "9 March", "Less than 1 bp"],
  ["Taxation of cumulative interest", "On receipt", "On accrual", "B: " + pct(s30("cum_accrual").receipt) + " → " + pct(s30("cum_accrual").accrual) + "; ₹10 L investor " + pct(sens.cum_accrual["Rs 10 L"].receipt) + " → " + pct(sens.cum_accrual["Rs 10 L"].accrual)],
  ["Timing of tax (illustration)", "Paid when income arises", "10% TDS, balance at filing (ignores advance tax)", "A: +" + tdsLo + " to +" + tdsHi + " bp for taxed investors; −" + tdsNil + " bp for ₹10 L investor"],
  ["Credit risk", "Ignored", "CRISIL AA default rate, IBBI recovery", "A: " + pct(credit30.A) + " → " + pct(credit30.A_def) + "; P(MLD > NCD) unchanged"],
  ["Accelerator fixing rule (Table 13)", "KID: single closes", "Brochure: two-date averages", "MLD after tax (₹30 L): " + pct(b2("Rs 30 L").xirr_s76) + " → " + pct(b2("Rs 30 L").xirr_s76_brochure)],
  ["MLD participation", pct(PART, 1), "100% / 150%", "Break-even vs A: " + num(sens.participation[1]["Rs 30 L"], 0) + "% → " + num(sens.participation[0]["Rs 30 L"], 0) + "% / " + num(sens.participation[2]["Rs 30 L"], 0) + "%"],
  ["Volatility used in pricing", pct(I.sigma, 1), "13% / 22%", "Fair participation: " + pct(I.grid[2].AA, 0) + " → " + pct(I.grid[0].AA, 0) + " / " + pct(I.grid[4].AA, 0)],
], [24, 20, 24, 32], { leftAll: true, keep: true });

const tAnswers = table(["Question in the brief", "Our answer", "Section"], [
  ["1. What is the financial decision?", "Where a resident investor should place ₹10 lakh of listed debt for three years (a fixed-coupon NCD, a tax-free PSU bond or a principal-protected Nifty MLD) and how much of that choice is driven by tax.", "1"],
  ["2. Which tax provisions matter?", "s.76 (MLD gains always short-term, at slab rates), slab rates and surcharge (s.202), the s.156 rebate, 12.5% long-term gains (s.197), the exemption of tax-free bond interest, and TDS (s.393).", "2"],
  ["3. What do the data reveal?", "Under current law the NCD and the MLD are taxed alike. A real 2024–26 MLD beat a same-period NCD after tax because the Nifty rose, not because of tax. In the bootstrap the modelled MLD beats the annual NCD in about half of outcomes. At its latest traded yield the tax-free bond trails both NCDs for every investor.", "3, 4"],
  ["4. How do results change?", "With a counterfactual 10% rate the MLD's break-even falls to " + num(beTop.ltcg10, 0) + "% for the top investor (" + num(beTop.s76, 0) + "% today). The law change cut a 2021 buyer's return by " + num(Math.min(...bt1Loss), 1) + "–" + num(Math.max(...bt1Loss), 1) + " pp a year (PR 100%). The tax-free bond would need a yield above about 5.6–6.0% to overtake the NCDs for top earners; the other results are robust.", "5"],
  ["5. What should be done?", "Investors: buy MLDs only for a market view; at current yields prefer NCDs to tax-free bonds unless credit quality is the priority; avoid lump sums near ₹12 lakh. Issuers: compete on design and disclose the credit link. Policymakers: tax the yield on any debt at slab rates; consider grandfathering when changing rules.", "6"],
], [24, 64, 12], { leftAll: true });

const body = [
  H1("Abstract"),
  P("Until March 2023 a listed market-linked debenture (MLD) let an investor turn a largely debt-like return into a long-term capital gain taxed at 10% (plus surcharge and cess), while interest on an ordinary non-convertible debenture (NCD) was taxed at slab rates of up to 42.74%. Section 50AA, inserted by the Finance Act, 2023 and carried into the Income-tax Act, 2025 as **section 76**, now deems every MLD gain short-term and taxes it at slab rates. We measure how much this changes the choice between a plain listed bond and an MLD for six representative resident investors under the full new-regime tax rules. The paper compares real term sheets: a 2024–26 InCred Nifty MLD against a same-period Muthoot Fincorp NCD, a 2021–24 InCred MLD caught by the law change, and, over a standardised three-year horizon from December 2026, the current Muthoot Fincorp NCD issue, the NHAI 7.39% tax-free bond of 2031 and a principal-protected Nifty MLD priced from current market data."),
  P("Under current law the modelled MLD needs an **averaged three-year Nifty return of about " + num(beLo, 0) + "–" + num(beHi, 0) + "%** to match the annual-coupon NCD after tax for every investor except the ₹10 lakh profile (" + num(BE[0].s76, 0) + "%, because of the rebate), and about **" + num(beVsB, 1) + "% for everyone** against the cumulative NCD, which pays on the same date. Under a counterfactual 10% rate the threshold falls with income, to " + num(beTop.ltcg10, 0) + "% for the top investor. The change cut a 2021 buyer's after-tax return by 2.2–3.0 percentage points a year. At its latest traded yield (4.78%) the tax-free NHAI bond trails both NCDs for every investor. Tax no longer favours MLDs; the choice now turns on market view, credit risk and liquidity."),

  H1("1. Introduction: The Financial Decision"),
  QL("Question 1: What is the real-world financial decision or problem?"),
  P("Consider a resident individual with ₹10 lakh to place for about three years in listed debt. Three families of instruments are realistically available."),
  B("**Plain listed bonds and NCDs.** Public issues by NBFCs and PSUs pay a fixed coupon, either annually or on maturity (\"cumulative\"), and are listed on BSE or NSE."),
  B("**Listed tax-free PSU bonds.** These were last issued in 2015–16 but still trade in the secondary market. Their interest is exempt from tax."),
  B("**Principal-protected market-linked debentures (PP-MLDs).** Debentures whose redemption amount depends on an index, usually the Nifty 50 [S17]. The principal is repaid at maturity, subject to the issuer's credit, and the investor receives a multiple (the *participation rate*) of the index gain."),
  P("Before tax the three differ in risk and payoff shape. Until 2023 they also differed in how the return was characterised: as **interest**, taxed at slab rates every year; as an **exempt** receipt; or as a **capital gain**, taxed at a concessional rate on exit. For a wealthy investor this characterisation was often worth more than any difference in pre-tax yield, and MLDs were sold mainly to high-net-worth investors on the strength of it [S18]."),
  P("The decision we study is therefore: **given an investor's income and market view, which instrument gives the higher after-tax return over the same horizon, and how much of the answer comes from tax rather than from the economics of the instrument?** We also ask what an issuer gives the investor for the structure. Sections 1 to 6 answer the five questions of the brief in turn."),

  H1("2. Tax Provisions That Drive the Decision"),
  QL("Question 2: Which tax provisions materially affect that decision?"),
  H2("2.1 Statutory provisions"),
  P("The Income-tax Act, 2025 replaced the 1961 Act from 1 April 2026 and introduced the single \"tax year\" [S07]. Table 1 lists the provisions we apply, with their 1961 equivalents, since most commentary still uses the old numbering. The last column separates our reading from the statute."),
  TCap("Table 1. Provisions applied (resident individual, new regime, tax year 2026-27)"),
  tProv,
  H2("2.2 Why section 76 matters"),
  P("Before 2023 a listed MLD held for more than 12 months produced a long-term capital gain taxed at 10%, while the issuer deducted the redemption premium as a financing cost, converting ordinary income into a capital gain. Section 76 removes this in two ways. It overrides the holding-period definition (s.2(101)) with a non-obstante clause, so the 12-month test never applies. And the condition \"acquired on or after 1 April 2023\" attaches only to specified mutual funds, not to MLDs, so **MLDs bought in 2020–22 and redeemed later were taxed at slab rates**, contrary to what their buyers expected [S09]. Section 5.2 measures this on a real note."),
  H2("2.3 How the tax is computed"),
  P("We do not use flat marginal rates. For each tax year the investor's total tax is computed with and without the instrument's income, and the difference is charged to the instrument: tax = T(Y + x) − T(Y), where Y is the investor's other income and x the instrument's taxable income in that year. The rules in Table 2 [S07, S08] are applied in full, including both marginal reliefs. The six representative investors have other income of ₹10 lakh to ₹3 crore, all taxed at slab rates, which gives marginal slab rates (with surcharge and cess) of 0%, 20.8%, 31.2%, 34.3%, 35.9% and 39.0%. The highest of these is the new-regime maximum; under the old regime the top rate before 2023 was 42.74%."),
  TCap("Table 2. Tax rules applied"),
  tRules,

  H1("3. Data and Methodology"),
  H2("3.1 Instruments and term sheets"),
  P("For the forward-looking comparison, all instruments are held over the same standardised horizon, from 1 December 2026 to 1 December 2029 (1,096 days), for ₹10 lakh each (Table 3). The Muthoot Fincorp issue closed on 5 November 2026; we treat the investor as buying at the issue price and shift its schedule to the common start date. The amounts are unchanged, but the dates are a standardisation, not the issue's actual allotment schedule."),
  TCap("Table 3. Instruments modelled"),
  tInstr,
  P("Series VI and Series X have almost identical stated yields (9.09% and 9.10%), so most of the after-tax difference between A and B comes from tax timing. For the NHAI bond we use its last trade before the valuation date: on 20 November 2026 it traded on BSE at ₹1,099.50 (clean) per ₹1,000, a yield of 4.78% [S26]. The bond trades rarely (two sessions in the previous 30 days), so we also report results at the February 2026 trade (5.25%) and at 5.95%, and Section 4.1 gives the yield at which it would beat each NCD. For D we do not copy a participation rate from a brochure but solve for the rate an issuer could offer at today's prices (Section 3.3)."),
  P("Two real MLDs are used to test the conclusions against history. The first is InCred Financial Services' Nifty 50 note IFSL/2021-2022/MLD/004 (ISIN INE945W07282) [S05]. It ran from 1 June 2021 to 4 October 2024, when the trustee records payment [S25], and paid **the higher of 15.85% and PR × (Final/Initial − 1)**. PR (95–100%) was fixed at allotment and not published. Initial is the average of the official Nifty closes on 1 June, 24 June and 29 July 2021, and Final the average of 28 December 2023 and 27 June 2024, each level rounded up to the next hundred before averaging. The 15.85% floor alone guaranteed a 4.50% XIRR."),
  P("The second is InCred's **1.5x Nifty Accelerator MLD April '26** (ISIN INE321N07384) [S21]. Its Key Information Document of 30 January 2024 gives a deemed allotment date of 1 February 2024, an Initial Fixing Level equal to the official Nifty close on 29 February 2024 and a Final Fixing Level equal to the close on 26 February 2026, with maturity on 3 April 2026 [S28]; the trustee records payment of principal on 2 April 2026 [S22]. The 150% participation and the 33% cap on total return come from the issuer's brochure [S06], which describes two-date averages instead of single closes; we use the KID's single dates and show the brochure version as a sensitivity. The amount actually paid is not published, so the result is an estimate. The note was issued after s.50AA, so it was taxed at slab rates from the start. We compare it with **Series VII** of Muthoot Fincorp's public NCD issue of 12–25 January 2024: a 24-month cumulative NCD with an effective yield of 9.25%, rated CRISIL AA- [S23, S27]. At that yield it repays ₹1,193.56 per ₹1,000; the distributor's table prints ₹1,188 for institutional categories, which is inconsistent with the stated yield."),
  H2("3.2 Market data and sources"),
  P("We used a strict sourcing rule: every number comes from an issuer document, a statute, exchange or trustee data, a regulator, a rating agency or ICRA Analytics market data (Table 4). In a few cases no primary copy could be reached, and we used a secondary source that reproduces the data: the NHAI trade price, the Nifty dividend yield and the January 2024 NCD series table. Each is tested in Section 5.3 or flagged in Section 8."),
  TCap("Table 4. Market inputs and their sources"),
  tData,
  H2("3.3 Model"),
  P("The model builds dated cash flows for each instrument and computes the after-tax internal rate of return (XIRR), solving Σ CFₜ / (1 + r)^(daysₜ/365) = 0. Tax is paid on the date the income arises. The cash flows per ₹10 lakh are:"),
  B("**A** (annual NCD): −10,00,000 at the start; 91,000 less tax in years 1 and 2; 10,91,000 less tax in year 3."),
  B("**B** (cumulative NCD): −10,00,000; then 12,98,910 less the tax on 2,98,910 of interest at maturity."),
  B("**C** (tax-free bond): ₹10 lakh buys " + wk.C.units + " whole bonds at the dirty price; exempt coupons on 1 October; sold at the dirty price at the same yield; the residual cash is held. The capital loss on the clean price is long-term; for investors whose other income is all slab income it cannot be set off immediately."),
  B("**D** (MLD): V = 10,00,000 × [1 + p × max(0, R)], where R is the averaged three-year Nifty return; the gain is taxed at slab rates under s.76, or at 12.5% or 10% in the counterfactuals."),
  P("**Break-even.** For each investor and regime we solve numerically for the averaged Nifty return R* at which D's after-tax IRR equals A's (and B's). The tax rules are non-linear (rebate, surcharge), so there is no closed form."),
  P("**Issuer pricing.** An issuer hedges a PP-MLD with a zero-coupon bond plus a call option [S19]. The bond costs 1/(1 + y)³ at the issuer's three-year funding cost; for an AA NBFC, y = 8.74%, giving ₹" + (I.zcb * 1000).toFixed(1) + " per ₹1,000. The averaged-fixing call is valued by risk-neutral Monte Carlo, with r = 7.09%, dividend yield 1.43% and volatility " + pct(I.sigma, 1) + " (the ten-year realised Nifty volatility, close to the ten-year average India VIX of " + mk.vix_avg10.toFixed(1) + "), and costs ₹" + (I.avg_call * 1000).toFixed(1) + " per ₹1,000. After a 2% structuring and distribution margin, the fair participation is p = (1,000 − " + (I.zcb * 1000).toFixed(1) + " − 20) / " + (I.avg_call * 1000).toFixed(1) + " = **" + pct(PART, 1) + "**."),
  P("**Distribution of Nifty returns.** The base case is a block bootstrap [S20]: 63-day blocks drawn from the " + M.hist.n.toLocaleString("en-IN") + " actual daily Nifty log returns between 2007 and 2026, over 200,000 paths, which keeps fat tails and crises such as 2008 and 2020. A geometric Brownian motion calibrated to the same data (drift " + pct(M.hist.mu_log_ann, 1) + ", volatility " + pct(M.hist.vol_ann, 1) + ") is used as a check. **Credit risk** uses a constant default intensity matched to CRISIL's three-year default rates [S14], with IBBI's 33.1% recovery [S15]."),
  H2("3.4 Assumptions"),
  P("Table 5 lists every assumption that is not taken directly from a source, with the reason for it and where it is tested."),
  TCap("Table 5. Assumptions"),
  tAssume,
  H2("3.5 Validation"),
  P("We ran " + V.total + " checks on the model; all " + V.passed + " pass (Table 6). Most compare a model output with an independent value: an issuer document, an exchange-reported trade, a closed-form formula or a hand calculation. The simulation checks are internal cross-checks rather than independent observations. The most useful checks tie the model to primary documents: our payoff and XIRR functions reproduce the InCred issuer's own scenario table exactly, and official Nifty closes, rounded as the term sheet requires, reproduce its published fixing levels. Every input is listed in Tables 2–5 with its source, and Table 7 works through one investor step by step, so the main results can be recomputed from this paper alone. The Python scripts, input data and the full list of checks (expected value, computed value and tolerance) are available from the authors on request."),
  TCap("Table 6. Validation of the model"),
  tValSum,
  H2("3.6 Worked example"),
  P("Table 7 traces every cash flow and tax payment for one investor, with other income of ₹30 lakh (marginal slab rate 31.2%). Each NCD coupon of ₹91,000 adds ₹28,392 of tax. The cumulative NCD's ₹2,98,910 of interest is taxed once, at maturity. ₹10 lakh buys " + wk.C.units + " NHAI bonds at ₹" + wk.C.dirty_buy.toFixed(2) + " each (clean ₹" + wk.C.clean_buy.toFixed(2) + " plus ₹" + wk.C.accrued_buy.toFixed(2) + " accrued), leaving ₹" + Math.round(wk.C.cash) + "; the bonds are sold at a clean price of ₹" + wk.C.clean_sell.toFixed(2) + ", and the capital loss of " + inr(-wk.C.rows[wk.C.rows.length - 1][2]) + " is carried forward rather than used. At a +25% averaged Nifty return the MLD repays " + inr(wk.D.rows[0][1]) + "; under the counterfactual 10% rate its tax would have been " + inr(wk.D.tax_ltcg10) + " instead of " + inr(wk.D.rows[0][3]) + "."),
  TCap("Table 7. Worked computation, investor with other income of ₹30 lakh"),
  tWorked,

  H1("4. What the Data Reveal"),
  QL("Question 3: What do actual data, disclosures or transaction terms reveal?"),
  H2("4.1 After-tax returns by investor"),
  TCap("Table 8. After-tax IRR (% a year), 1 Dec 2026 – 1 Dec 2029, current law"),
  tGrid,
  fig("fig1_irr_by_investor.png", 3.4 / 7.2, 6.0),
  Cap("Figure 1. After-tax IRR by investor (MLD at a +25% averaged Nifty return, taxed under s.76)."),
  P("Table 8 and Figure 1 give the after-tax returns. Before tax, the NCD earns about 9.1%, the NHAI bond " + pct(G[0].C) + " at its traded yield and the MLD between 0% and " + pct(R.pretax.D["+40%"], 1) + " a year across the Nifty outcomes shown. For investors in the 30% slab and above, the cumulative series B beats the annual series A by about " + ((G[2].B - G[2].A) * 1e4).toFixed(0) + " basis points, because tax is deferred to maturity. Lower down, bunching works against B. The ₹10 lakh investor pays no tax on annual coupons of ₹91,000, but a cumulative payout of ₹2.99 lakh in one year crosses the ₹12 lakh rebate limit and cuts the return to " + pct(G[0].B) + ". An MLD paying a lump sum is hit in the same way: at +25% its gain of " + inr(sens.rebate_cliff.mld_gain_at_25) + " costs " + inr(sens.rebate_cliff.tax_lump) + " in tax, against nothing if the same income had been spread over three years."),
  P("At its traded yield of 4.78% the tax-free bond **trails both NCDs for every investor**: its exempt coupons cannot make up for a pre-tax yield more than four percentage points lower. Even an investor with other long-term gains to absorb its capital loss earns only " + pct(wk.C.irr_offset) + ". Table 9 shows how high its yield would have to be. For the ₹3 crore investor it would beat the annual NCD above " + pct(thr("Rs 3 Cr").y_vs_A) + " and the cumulative NCD above " + pct(thr("Rs 3 Cr").y_vs_B) + "; for the ₹1.5 crore investor the thresholds are " + pct(thr("Rs 1.5 Cr").y_vs_A) + " and " + pct(thr("Rs 1.5 Cr").y_vs_B) + ". The bond's case today rests on its AAA credit, not on its return."),
  TCap("Table 9. NHAI tax-free bond: yield needed to beat each NCD, and after-tax IRR at two yields"),
  tThr,
  P("Because IRR alone can mislead when cash arrives at different times, Table 10 also reports terminal wealth on 1 December 2029, with interim coupons reinvested at the three-year G-sec yield after the investor's own tax. One ranking changes. For the ₹18 lakh investor the annual NCD has the higher IRR (" + pct(G[1].A) + " against " + pct(G[1].B) + "), yet the cumulative NCD ends " + inr(R.wealth[1].B - R.wealth[1].A) + " richer. The annual coupons can only be reinvested at " + pct(R.wealth[1].reinvest_rate) + " after tax, below the NCD's own yield, whereas the cumulative series compounds at 9.10% inside the instrument."),
  TCap("Table 10. Terminal wealth on 1 Dec 2029 from ₹10 lakh (base case, current law)"),
  tWealth,
  H2("4.2 How likely is the MLD to win?"),
  TCap("Table 11. Monte Carlo (block bootstrap, 200,000 paths): median after-tax MLD IRR and probability of beating the annual NCD"),
  tMC,
  P("In the bootstrap the median averaged three-year Nifty return is " + pct(S.boot_median_R, 1) + ", and in " + pct(S.boot_p_nonpos, 0) + " of paths it is zero or negative, so the MLD repays only principal. Under s.76 the MLD beats the annual NCD in **" + num(Math.min(...pS76), 0) + "–" + num(Math.max(...pS76), 0) + "% of bootstrap paths for every taxed investor**, close to a coin toss; the calibrated GBM gives probabilities about three points higher. These probabilities are conditional on the 63-day block bootstrap of 2007–26 returns. Even when the MLD wins on the median, it carries equity risk that the NCD does not: the 5th-percentile outcome is a 0% return in every case."),
  fig("fig4_hist_returns.png", 3.2 / 7.2, 6.0),
  Cap("Figure 2. Distribution of overlapping 3-year Nifty returns since 2007, with the break-even returns."),
  P("Figure 2 shows why the historical record can mislead. Of the " + S.hist_windows.toLocaleString("en-IN") + " overlapping three-year windows since 2007, " + pct(BE[2].p_hist_above_s76, 0) + " beat today's break-even and only " + pct(S.hist_p_nonpos, 1) + " were negative. But they come from one 19-year path with only about six independent three-year periods, dominated by the 2020–24 rally; the bootstrap gives a more honest probability of loss."),
  H2("4.3 What the investor pays for the structure"),
  TCap("Table 12. Fair participation rate by issuer funding cost and volatility (after a 2% margin)"),
  tIss,
  P("An AAA issuer can offer only about " + pct(I.grid[2].AAA, 0) + " participation at today's volatility, while an A-rated issuer, which pays more for its funding, can offer " + pct(I.grid[2].A, 0) + ". A high participation rate therefore usually signals **higher credit risk**, not generosity."),
  H2("4.4 A real MLD against a real NCD, 2024–26"),
  P("The most direct test of the topic uses two real term sheets over the same period: the InCred Accelerator (1 February 2024 to 2 April 2026) and Muthoot Fincorp's Series VII NCD, allotted in the same week. On the KID's fixing dates the Nifty closed at " + idx(bt2.initial) + " on 29 February 2024 and " + idx(bt2.final) + " on 26 February 2026, a rise of " + pct(bt2.nifty_perf, 2) + ", so the MLD's estimated payout is 1.5 × " + pct(bt2.nifty_perf, 2) + " = " + pct(bt2.payoff, 2) + ", below the 33% cap: " + pct(b2("Rs 30 L").xirr_pretax) + " a year before tax. The NCD repays ₹1,193.56 per ₹1,000 on 1 February 2026 (" + pct(b2("Rs 30 L").ncd_pretax) + " before tax); its interest is taxed in tax year 2025-26, and the proceeds are reinvested at the one-year G-sec yield (5.73%) until 2 April 2026 so that both investments end on the same date."),
  P("Both payouts are taxed at slab rates, so the comparison isolates the market outcome. For a 30%-slab investor the MLD kept " + pct(b2("Rs 30 L").xirr_s76) + " after tax against " + pct(b2("Rs 30 L").ncd_at) + " for the NCD (Table 13). The MLD won this period because the Nifty rose about 16%, not because of tax. Under the brochure's averaged fixings it would have kept " + pct(b2("Rs 30 L").xirr_s76_brochure) + ", and under the counterfactual 10% rate " + pct(b2("Rs 30 L").xirr_ltcg10) + "."),
  TCap("Table 13. InCred 1.5x Nifty Accelerator MLD vs Muthoot Fincorp NCD Series VII (1 Feb 2024 – 2 Apr 2026), estimated XIRR"),
  tBT2,

  H1("5. Alternative Tax Treatments and Assumptions"),
  QL("Question 4: How do the results change under alternative tax treatments or assumptions?"),
  H2("5.1 Three tax regimes compared"),
  P("We tax the MLD's gain three ways, holding every other rule fixed: at slab rates under s.76 (current law); at 12.5% under s.197, as a listed debenture would be taxed without s.76; and at 10%, the rate that applied before 2023. The 12.5% and 10% cases are counterfactuals, not the law at any single date. Table 14 and Figure 3 give the averaged Nifty return the MLD needs to match each NCD after tax."),
  TCap("Table 14. Break-even averaged 3-year Nifty return (R*) and MLD edge over the annual NCD at a +25% outcome"),
  tBE,
  fig("fig2_breakeven.png", 3.2 / 7.2, 6.0),
  Cap("Figure 3. Break-even Nifty return against the annual NCD, by investor and tax regime."),
  P("This is the main finding. **Under current law the break-even against the annual NCD is " + num(beLo, 1) + "–" + num(beHi, 1) + "% for every investor except the ₹10 lakh profile** (" + num(BE[0].s76, 1) + "%, because a lump-sum gain loses the rebate). Against the cumulative NCD, which pays on the same date and is taxed the same way, it is **" + num(beVsB, 1) + "% for every investor**: at that return the MLD's gain equals the NCD's ₹2,98,910 of interest, so the two are identical after tax. **Under the counterfactual 10% rate the break-even fell with income**, from " + pct(be1.ltcg10, 1) + " for the ₹18 lakh investor to " + pct(beTop.ltcg10, 1) + " for the ₹3 crore investor. At a +25% outcome it gave the top investor a " + W[5].ltcg10.toFixed(0) + " basis-point annual advantage over the annual NCD; under s.76 it is " + W[5].s76.toFixed(0) + " basis points. **Most of the old benefit went to the highest incomes.**"),
  fig("fig3_mld_payoff.png", 3.4 / 7.2, 6.0),
  Cap("Figure 4. After-tax MLD return against the Nifty outcome, investor with other income of ₹1.5 crore."),
  P("Figure 4 shows the same result as a payoff diagram. Taxing the gain at 35.9% instead of 12.0% flattens the MLD's slope by about 27%, which moves its crossing with the annual-NCD line from about " + num(BE[4].ltcg10, 0) + "% to about " + num(BE[4].s76, 0) + "%. Below zero the regimes coincide: a principal-protected MLD that returns only par has no gain to tax, and its cost is three years of lost interest. In probability terms (Table 11), the counterfactual 10% rate raises the top investor's chance of beating the annual NCD from " + pct(mcB("Rs 3 Cr", "s76").prob_beats_ncd, 0) + " to " + pct(mcB("Rs 3 Cr", "ltcg10").prob_beats_ncd, 0) + "."),
  H2("5.2 A change of law in practice: the legacy holder"),
  P("The 2021 InCred note was bought when such gains were taxed at 10% and redeemed in October 2024, after s.50AA applied. On official closes the Nifty rose " + pct(bt1.nifty_perf, 1) + " between the averaged fixings, so the note paid " + pct(bt1.coupon_pr95, 1) + " at PR 95% or " + pct(bt1.coupon_pr100, 1) + " at PR 100%, a pre-tax XIRR of " + pct(b1("Rs 30 L", 0.95).xirr_pretax) + " to " + pct(b1("Rs 30 L").xirr_pretax) + " over " + bt1.years.toFixed(2) + " years. Because the actual PR and redemption amount were not published, Table 15 reports both ends, comparing the tax the investor expected (10%) with the tax actually due under FY 2024-25 rules; Figure 5 shows the PR 100% case."),
  TCap("Table 15. InCred Nifty MLD INE945W07282 (2021–24), per ₹10 lakh: expected vs actual after-tax XIRR"),
  tBT1,
  fig("fig5_backtest_incred2021.png", 3.2 / 7.2, 6.0),
  Cap("Figure 5. After-tax XIRR of the 2021 InCred MLD at PR 100%: tax expected at purchase vs tax actually due."),
  P("For a 30%-slab investor the change cut the after-tax return from " + pct(b1("Rs 30 L", 0.95).xirr_expected) + " to " + pct(b1("Rs 30 L", 0.95).xirr_actual) + " at PR 95%, or from " + pct(b1("Rs 30 L").xirr_expected) + " to " + pct(b1("Rs 30 L").xirr_actual) + " at PR 100%. For the ₹3 crore investor the fall at PR 100% was from " + pct(b1("Rs 3 Cr").xirr_expected) + " to " + pct(b1("Rs 3 Cr").xirr_actual) + ". The note also shows why the law changed: its 15.85% floor was a guaranteed debt return of 4.50% a year, yet under the old rule even that floor would have been taxed as a 10% capital gain."),
  H2("5.3 Sensitivity to other assumptions"),
  P("Table 16 changes one assumption at a time. The break-even under s.76 stays almost the same across taxed investors in every case. Two inputs do change rankings. The NHAI bond would need a yield of roughly 5.6–6.0% to overtake the NCDs for top earners (Table 9); at its traded 4.78% it does not. The taxation of cumulative interest also matters: on an accrual basis B loses its deferral gain, and the ₹10 lakh investor no longer loses the rebate. That basis depends on the investor's regularly employed method of accounting and on the instrument's terms."),
  TCap("Table 16. Sensitivity of results (investor with ₹30 lakh of other income unless stated)"),
  tSens,

  H1("6. Recommendations"),
  QL("Question 5: What should the investor, company or policymaker do, and why?"),
  H2("6.1 Investors"),
  N("**Buy an MLD for its market view, not for tax.** Under s.76 an MLD and an NCD from the same issuer are taxed alike. Against a cumulative NCD the MLD wins only if the averaged Nifty return exceeds about " + num(beVsB, 1) + "% over three years, and the investor also takes equity and NBFC credit risk. Without a strong positive market view, a cumulative NCD gives the same tax deferral with a certain return."),
  N("**At current yields, prefer the NCD to the tax-free bond unless credit quality is the priority.** The NHAI bond trades at 4.78% and trails both NCDs for every investor. It would overtake them for top earners only above roughly 5.6–6.0% (Table 9), so the comparison should be redone at the actual traded yield before buying."),
  N("**Investors near the ₹12 lakh rebate limit should avoid lump-sum income**, unless their accounting method taxes interest as it accrues. Annual-coupon NCDs keep each year's income below the limit, while cumulative NCDs and MLDs can lose the whole rebate in their maturity year."),
  N("**Treat tax-driven structures as carrying regulatory risk.** The 2021 InCred note lost 2.2–3.0 percentage points a year of after-tax return for investors in the 20% slab and above because of a law passed after purchase."),
  H2("6.2 Issuers"),
  P("Issuers can no longer sell MLDs on tax arbitrage and must compete on payoff design, as InCred did with leverage and a cap. Because participation depends mainly on the issuer's own credit spread, issuers should disclose that link, and investors should read high participation as a sign of credit risk."),
  H2("6.3 Policymakers"),
  P("Section 76 brought the tax treatment into line with the economics: an MLD is a debt contract whose return replaces interest, and taxing that return as a long-term gain mainly benefited the highest brackets. Two inconsistencies remain. A listed plain bond bought below par can still convert part of its yield into a 12.5% long-term gain under s.197, so the line between interest and gain still depends on labels. And applying s.76 to MLDs bought before 2023 produced the legacy losses in Table 15. Grandfathering existing holdings would have protected investors who relied on the earlier law; we have not estimated its revenue cost. A consistent principle would tax the **yield component** of any debt instrument at slab rates, and only genuine market-value changes as capital gains."),

  H1("7. Conclusion"),
  P("We asked whether tax, rather than the economics of the instruments, decides the choice between a plain corporate bond and a market-linked debenture. The answer has three parts."),
  N("**Before April 2023, tax decided the choice for wealthy investors.** Under a 10% rate on MLD gains, the averaged Nifty return an MLD needed to beat the annual NCD fell with income, from " + num(BE[1].ltcg10, 1) + "% for the ₹18 lakh investor to " + num(beTop.ltcg10, 1) + "% for the ₹3 crore investor, against " + num(beTop.s76, 1) + "% under today's law. At a +25% outcome this was worth " + Math.round(W[5].ltcg10) + " basis points a year to the top investor, against " + Math.round(W[5].s76) + " basis points now, so most of the benefit went to the highest incomes. The 2021 InCred note shows the cost of losing it: its holders gave up 2.2–3.0 percentage points a year of after-tax return because the law changed after they bought.", 2),
  N("**Today tax is almost neutral.** Under s.76, MLD gains and NCD interest are both taxed at slab rates, so the break-even against the annual NCD is " + num(beLo, 1) + "–" + num(beHi, 1) + "% for every taxed investor and " + num(beVsB, 1) + "% for everyone against the cumulative NCD. The MLD's only remaining tax advantage is that tax is paid at maturity, and a cumulative NCD offers the same deferral. The one place tax still matters is the ₹12 lakh rebate limit, where any lump-sum payout can cost the whole rebate.", 2),
  N("**The choice now rests on market view and credit risk, not tax.** An MLD is an NCD plus a Nifty call option and carries the same issuer credit risk. In the bootstrap it beats the annual NCD in only " + num(Math.min(...pS76), 0) + "–" + pct(Math.max(...pS76), 0) + " of paths for every taxed investor, close to a coin toss. In the real 2024–26 comparison the Accelerator MLD gave a 30%-slab investor " + pct(b2("Rs 30 L").xirr_s76) + " after tax against " + pct(b2("Rs 30 L").ncd_at) + " for the Muthoot NCD, but it won because the Nifty rose, not because of tax. At current yields the tax-free NHAI bond trails both NCDs for every investor, so its case today rests on AAA credit rather than return.", 2),
  P("For policymakers, s.76 correctly taxes the yield on a debt instrument as income, but two inconsistencies remain: a listed bond bought below par can still turn part of its yield into a 12.5% long-term gain, and legacy MLD holders were not grandfathered. A consistent rule would tax the yield component of any debt instrument at slab rates, and future changes of this kind should protect investors who already hold the instruments."),

  H1("8. Limitations"),
  P("The forward MLD is a representative structure priced at fair value, not a live term sheet; we know of no comparable three-year issue open today. The NHAI yield is taken from a single thinly traded session (20 November 2026), so we also report thresholds and alternative yields. The December 2026 start is a standardisation of the Muthoot issue's schedule. The Accelerator's participation and cap come from its brochure and its redemption amount was not published, so its result is an estimate; the Muthoot Series VII allotment date is assumed and its proceeds are reinvested at an assumed rate for the final two months. The InCred 2021 participation ratio was not published, so we report both ends. Tax rates are assumed unchanged to 2029-30. Where we interpret the law (cash basis for cumulative interest, the scope of s.76 for legacy MLDs, the use of capital losses), Table 1 says so."),

  H1("9. Use of AI Tools"),
  P("As permitted by the course, the group used AI assistants, mainly to search for and screen credible public sources (term sheets, statutes, trustee, rating-agency and market data) and to summarise research on the topic. They were also used as coding and drafting aids and to check the draft against the brief. The group chose the topic, instruments and scenarios, checked every source, figure and calculation, and takes full responsibility for the paper."),

  H1("10. Contributions"),
  P("All three members contributed to the research design, discussed every result and reviewed the final paper. The main responsibilities were divided as follows."),
  B("**Debanshu Ghosh (23CH3FP56):** tax provisions and their reading under the Income-tax Act, 2025 and the 1961 Act, the alternative tax regimes and the recommendations."),
  B("**Arghadeep Ghosh (23CH3FP53):** the after-tax cash-flow model, tax engine, Monte Carlo and issuer pricing, the validation checks and the figures."),
  B("**Jatin Sharma (23CH3FP52):** term sheets, market data and the source register, the two MLD back-tests and the sensitivity analysis."),
];

// ---------------------------------------------------------------- references
const refs = [
  "Muthoot Fincorp Ltd (2026). Public Issue of Secured Redeemable Non-Convertible Debentures, Tranche I: Terms of the Issue (Tranche I Prospectus dated 19 October 2026). https://www.muthootfincorp.com/ncds",
  "SBI Capital Markets Ltd (2018). National Highways Authority of India Tax-free Bonds, Tranche II FY2015-16: Post-issue Report. https://www.sbicaps.com/wp-content/uploads/2024/04/NHAI_Tranche_2_FY2015-16.pdf",
  "IndiaBonds (2026). National Highways Authority of India 7.39% Tax-free Bonds, Series IIA, ISIN INE906B07EO8: security details (interest on 1 October, maturity 9 March 2031). https://www.indiabonds.com/bond-directory/INE906B07EO8-national-highways-authority-of-india",
  "BondsIndia (2026). NHAI 7.39% 2031 (INE906B07EO8): last traded price and yield, 16 February 2026. https://www.bondsindia.com/bond-directory/bonddetail/INE906B07EO8",
  "InCred Financial Services Ltd (2021). Disclosure Document dated 27 May 2021: Nifty 50 Linked Principal Protected Market Linked Debentures, Series IFSL/2021-2022/MLD/004 (ISIN INE945W07282), pp. 46–47 and 84–86. https://assets.indiabonds.com/vendor/3ebce3c2-43de-40c0-904b-0ee0d1fe96e5/imfiles/INE945W07282-imfile-1633332211.pdf",
  "InCred Money (2024). InCred 1.5x Nifty Accelerator MLD Apr'26: Product Presentation (indicative terms). https://forum.valuepickr.com/uploads/short-url/9j91UzqdjTxhRugvFMu2qpLDVHI.pdf",
  "Government of India (2025). Income-tax Act, 2025 (as amended up to the Finance Act, 2026). Income Tax Department. https://www.incometaxindia.gov.in/documents/20117/43006/Income-tax-Act-2025_2026_2026-08-25_10-41-45_a1d3cd_en.pdf",
  "Government of India (2026). Finance Act, 2026, First Schedule: Rates of Income-tax for Tax Year 2026-27. https://www.indiabudget.gov.in",
  "Government of India. Finance Act, 2023 (insertion of section 50AA) and Finance (No. 2) Act, 2024. https://www.indiabudget.gov.in",
  "NSE Indices Ltd. Nifty 50 Index: daily closing values, 2007–2026 (retrieved through Yahoo Finance). https://finance.yahoo.com/quote/%5ENSEI/history",
  "National Stock Exchange of India. India VIX: daily values, 2008–2026 (retrieved through Yahoo Finance). https://finance.yahoo.com/quote/%5EINDIAVIX/history",
  "Aditya Birla Sun Life AMC (2026). Daily Fixed Income Tracker, 27 November 2026, p. 1 (data: ICRA Analytics, Refinitiv, CCIL, RBI). https://mutualfund.adityabirlacapital.com/-/media/knowledgecenter/pdf/all-about-market/daily-fixed-income-tracker-27-nov-2026.pdf",
  "Aditya Birla Sun Life AMC (2026). Daily Fixed Income Tracker, 16 February 2026, p. 1 (data: ICRA Analytics, Refinitiv). https://mutualfund.adityabirlacapital.com/-/media/knowledgecenter/pdf/all-about-market/daily-fixed-income-tracker-16-feb-2026.pdf",
  "Crisil Ratings Ltd (2025). Default and Rating Transition Study up to Fiscal 2025, Table A1, p. 20. https://www.crisil.com/content/dam/crisil/our-analysis/publications/default-study/crisil-ratings-annual-default-and-ratings-transition-study-fy-2025.pdf",
  "Insolvency and Bankruptcy Board of India (2026). Quarterly Newsletter, July–September 2026, section C.4. https://ibbi.gov.in/uploads/publication/569a1b0753992d5cd0838e19f5038ecf.pdf",
  "Tapetide (2026). Nifty 50 valuation history: P/E, P/B and dividend yield (reproducing NSE Indices data). https://tapetide.com/insight/market-valuation/nifty-pe-ratio-history",
  "Securities and Exchange Board of India. Master Circular for Issue and Listing of Non-convertible Securities (as amended): framework for principal-protected MLDs. https://www.sebi.gov.in",
  "Vinod Kothari Consultants (2023). Melt-down of market-linked debentures; debt mutual funds get fatal blow. https://vinodkothari.com/2023/03/melt-down-of-market-linked-debentures-debt-mutual-funds-get-fatal-blow/",
  "Black, F. and Scholes, M. (1973). The pricing of options and corporate liabilities. *Journal of Political Economy*, 81(3), 637–654. https://doi.org/10.1086/260062",
  "Efron, B. and Tibshirani, R. J. (1993). *An Introduction to the Bootstrap*. New York: Chapman & Hall.",
  "IndiaBonds (2026). InCred Financial Services Ltd, Nifty 50 Index Linked Principal Protected MLD, ISIN INE321N07384: allotment 1 February 2024, maturity 3 April 2026, CRISIL PP-MLD AA-. https://www.indiabonds.com/bond-directory/INE321N07384-incred-financial-services-limited",
  "Catalyst Trusteeship Ltd (2026). Status of Payment of Interest/Principal, FY 2026-27 (as on 25 November 2026), rows 119–120 (INE321N07384). https://catalysttrustee.com/wp-content/uploads/2026/11/Status-of-payment-of-interest-principal-FY2026-2027-as-on-Nov-25-2026.pdf",
  "Business Today (2024). Muthoot Fincorp to offer NCD yielding 9.75% for 8 years; subscription window open till January 25 (12 January 2024). https://www.businesstoday.in/personal-finance/news/story/muthoot-fincorp-to-offer-ncd-yielding-975-for-8-years-subscription-window-open-till-january-25-412993-2024-01-12",
  "Chittorgarh (2026). Muthoot Fincorp Tranche I NCD, October 2026: coupon and effective-yield table. https://www.chittorgarh.com/bond/muthoot-fincorp-tranche-i-ncd-october-2026/399/",
  "Catalyst Trusteeship Ltd (2024). Status of Payment of Interest/Principal, FY 2024-25 (up to 17 November 2024): INE945W07282 paid 4 October 2024. https://catalysttrustee.com/wp-content/uploads/2024/11/Status-of-payment-of-interest-principal-FY-2024-2025-up-to-November-17-2024.pdf",
  "RetailBonds (2026). National Highways Authority of India 7.39% Mar 2031 (INE906B07EO8): last BSE trade 20 November 2026, ₹1,099.50 clean, YTM 4.78%. https://retailbonds.in/bond/INE906B07EO8/detail",
  "RR Investors Capital Services (2024). Muthoot Fincorp Ltd NCD, January 2024: specific terms for each series (Series I–X). https://www.rrfinance.com/OurProducts/PublicIssues/MUTHOOT-FINCORP-LIMITED-NCD-2024.aspx?sch_code=SCH-665",
  "InCred Financial Services Ltd (2024). Key Information Document dated 30 January 2024: InCred 1.5x Nifty Accelerator MLD April'26 (IFSL/2023-24/MLD/002), Section 1 (definitions) and Section 2.11 (issue details). https://marketing.incredmoney.com/Assets/webAssets/IFS/KID%26GID.pdf",
];

const after = [
  H1("References"),
  new Paragraph({ children: runs("All web sources were accessed between 28 and 29 November 2026.", { italics: true, size: 21 }), spacing: { after: 140 } }),
  ...refs.filter((_, i) => !DROPPED_REFS.includes(i + 1)).map((t) => new Paragraph({ numbering: { reference: "ref", level: 0 }, children: runs(t, { size: 21 }), spacing: { after: 100, line: 264 }, alignment: AlignmentType.LEFT })),
];

// word count of the prose (abstract to section 9), excluding tables, captions, headings, references and front matter
const wordNote = () => {
  const n = BODY.join(" ").replace(/\*/g, "").split(/\s+/).filter(Boolean).length;
  return centre("Word count: " + (Math.round(n / 10) * 10).toLocaleString("en-IN") + " words of prose (Abstract to Section 9; excluding tables, captions, headings, references and front matter)", { italics: true, size: 20 }, { before: 120 });
};
// ---------------------------------------------------------------- document
const doc = new Document({
  creator: "Debanshu Ghosh, Arghadeep Ghosh, Jatin Sharma",
  title: "Corporate Bonds versus Market-Linked Debentures: How Does Taxation Change Investor Returns?",
  description: "BM60201 Taxation of Financial Instruments, Term Paper Topic 7",
  styles: {
    default: { document: { run: { font: FONT, size: BODY_SIZE } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 30, bold: true, color: "000000", font: FONT }, paragraph: { outlineLevel: 0, keepNext: true, spacing: { before: 280, after: 120 } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 25, bold: true, color: "000000", font: FONT }, paragraph: { outlineLevel: 1, keepNext: true, spacing: { before: 180, after: 80 } } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } }, run: { font: FONT } } }] },
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 300 } }, run: { font: FONT } } }] },
    { reference: "ref", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "[%1]", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 540 } }, run: { font: FONT, size: 19 } } }] },
  ] },
  sections: [
    { properties: { page: { margin: { top: 1300, bottom: 1300, left: 1440, right: 1440 } } }, children: [...titlePage, ...tocPage] },
    {
      properties: { page: { margin: { top: 1417, bottom: 1417, left: 1417, right: 1417 }, pageNumbers: { start: 1 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 22 })] })] }) },
      children: spaceTables([...body, ...after]),
    },
  ],
});

const words = BODY.join(" ").replace(/\*/g, "").split(/\s+/).filter(Boolean).length;
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, "Term_Paper_Topic7.docx"), buf);
  console.log("written Term_Paper_Topic7.docx; body words (abstract to limitations, excl. tables):", words);
});
