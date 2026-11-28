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
const rs = (s) => s.replace(/^Rs /, "₹");
const FONT = "Times New Roman";
const ACCENT = "000000";
const HEAD_FILL = "2B5748";   // table header fill used in the BTP report

function runs(text, base = {}) {
  text = text.replace(/\[(S\d{2}(?:,\s*S\d{2})*)\]/g, (m, g) => "[" + g.split(/,\s*/).map((x) => parseInt(x.slice(1), 10)).join(", ") + "]");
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
  pageBreakBefore: /^[1-7]\. |^References/.test(t) });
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
    children: [new Paragraph({ alignment: i === 0 || opts.leftAll ? AlignmentType.LEFT : AlignmentType.CENTER,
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
  ["A", "Listed secured NCD, annual interest", "Muthoot Fincorp Ltd public issue, Tranche I (prospectus dated 19 Oct 2026; open 23 Oct–5 Nov 2026), **Series VI**: 36 months, 9.10% p.a. paid annually, face value ₹1,000, listed on BSE [S01]", "CRISIL AA/Stable, BWR AA+/Stable; thin secondary market"],
  ["B", "Listed secured NCD, cumulative", "Same issue, **Series X**: 36 months, ₹1,298.91 on maturity per ₹1,000 (effective yield 9.10%) [S01]", "As A; no interim cash flow"],
  ["C", "Listed tax-free PSU bond", "NHAI 7.39% Series IIA, ISIN INE906B07EO8, allotted 9 Mar 2016, matures 9 Mar 2031, interest exempt [S02, S03]. Bought on 1 Dec 2026 and sold on 1 Dec 2029 at an estimated YTM of " + pct(T.ytm) + " (dirty price ₹" + T.dirty_buy.toFixed(2) + " per ₹1,000)", "AAA from four agencies; exchange-traded but illiquid"],
  ["D", "Principal-protected Nifty 50 MLD (3 years)", "Redemption = 1,000 × [1 + p × max(0, Ā/S₀ − 1)], where Ā is the average of the Nifty 50 closes at 30 and 36 months (the observation design of InCred's term sheets [S05, S06]). Participation p = **" + pct(PART, 0) + "**, solved from issuer pricing at today's market data (Section 3.3)", "Issuer (NBFC, AA) credit risk; listed, very limited liquidity"],
], [4, 18, 52, 26]);

const tProv = table(["Item", "Income-tax Act, 2025", "1961 Act", "Treatment (statute)", "Our reading / assumption"], [
  ["NCD interest", "Income from other sources; slab rates s.202", "s.56, s.115BAC", "Slab rates; surcharge up to 25%; 4% cess", "Taxed on receipt, including the cumulative premium; accrual basis tested in 5.3"],
  ["TDS on interest", "s.393(1), Table entry 5(i)", "s.193", "10% where interest exceeds ₹10,000 a year; listed demat debentures not exempt since 1 Apr 2023", "Timing only; tested in 5.3"],
  ["MLD gains", "**s.76**", "**s.50AA** (Finance Act 2023)", "Gain on transfer, redemption or maturity deemed **short-term**, whatever the holding period; slab rates", "Applies to every MLD redeemed on or after 1 Apr 2023; no grandfathering"],
  ["Long-term gains on listed bonds", "s.197", "s.112", "12.5% without indexation (transfers from 23 Jul 2024; 10% earlier); surcharge capped at 15%", "Tax-free bond sale; counterfactual regimes for D"],
  ["Unlisted bonds", "s.76(2)(b)", "s.50AA as amended 2024", "Always short-term from 23 Jul 2024", "Context for Section 6"],
  ["Tax-free bond interest", "Exempt-income schedule", "s.10(15)(iv)(h)", "Exempt", "Capital loss set off against other long-term gains"],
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
  ["NHAI 7.39% 2031: last reported trade", "₹109.24 (YTM 5.25%)", "16 Feb 2026", "BondsIndia [S04]; 5-yr G-sec move +70 bp [S12, S13]"],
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

const tBE = table(["Investor's other income", "NCD after tax", "R*: pre-2023 (10%)", "R*: LTCG 12.5%", "R*: s.76 (current)", "Edge at +25%: pre-2023", "Edge at +25%: s.76"],
  BE.map((b, i) => [L[i], pct(b.ncd_at), pct(b.ltcg10, 1), pct(b.ltcg125, 1), pct(b.s76, 1), W[i].ltcg10.toFixed(0) + " bp", W[i].s76.toFixed(0) + " bp"]),
  [18, 13, 14, 13, 13, 15, 14]);

const tMC = table(["Investor's other income", "NCD after tax", "MLD median, s.76", "P(MLD > NCD), s.76", "MLD median, pre-2023", "P(MLD > NCD), pre-2023", "P(MLD > NCD), s.76, GBM"],
  G.map((g, i) => { const s = mcB(g.investor, "s76"), o = mcB(g.investor, "ltcg10"), gb = mcB(g.investor, "s76", "gbm");
    return [L[i], pct(s.ncd_at), pct(s.median), pct(s.prob_beats_ncd, 1), pct(o.median), pct(o.prob_beats_ncd, 1), pct(gb.prob_beats_ncd, 1)]; }),
  [18, 12, 14, 14, 14, 14, 14]);

const tIss = table(["Volatility σ", "Funding: AAA (7.99%)", "Funding: AA (8.74%)", "Funding: A (10.05%)"],
  I.grid.map((g) => [pct(g.sigma, 1) + (Math.abs(g.sigma - I.sigma) < 1e-9 ? " (base)" : ""), pct(g.AAA, 0), pct(g.AA, 0), pct(g.A, 0)]),
  [28, 24, 24, 24]);

const tBT1 = table(["Investor's other income", "Tax expected (LTCG 10%)", "Tax due (s.50AA, slab)", "Extra tax", "XIRR expected", "XIRR actual"],
  G.map((g, i) => { const r = b1(g.investor); return [L[i], inr(r.tax_expected_10), inr(r.tax_actual_50AA), inr(r.extra_tax), pct(r.xirr_expected), pct(r.xirr_actual)]; }),
  [20, 17, 17, 14, 16, 16]);

const tBT2 = table(["Investor's other income", "Pre-tax XIRR", "After tax: s.76 (actual)", "After tax: LTCG 12.5%", "After tax: pre-2023 LTCG 10%"],
  G.map((g, i) => { const r = b2(g.investor); return [L[i], pct(r.xirr_pretax), pct(r.xirr_s76), pct(r.xirr_ltcg125), pct(r.xirr_ltcg10)]; }),
  [24, 16, 20, 20, 20]);

// ---------------------------------------------------------------- appendix tables
const src = parseCSV(fs.readFileSync(path.join(__dirname, "data/sources.csv"), "utf8")).filter((r) => r.length > 3).slice(1);
const tSrc = table(["Id", "Document / data and web address", "Publisher", "Type", "Used for"],
  src.map((r) => [r[0], r[1] + ". " + r[3], r[2], r[5], r[6]]), [7, 46, 17, 13, 17], { size: 13, leftAll: true });

// Appendix C: assumptions, tax rules and a worked computation (Rs 30 L investor)
const tAssume = table(["Assumption", "Value used", "Basis / test"], [
  ["Horizon and amount", "1 Dec 2026 – 1 Dec 2029; ₹10 lakh in each instrument", "Identical horizon required by the brief"],
  ["Investors", "Resident individuals, new regime; other income ₹10 L, 18 L, 30 L, 75 L, 1.5 Cr, 3 Cr (all slab income)", "Covers every slab and surcharge band"],
  ["Tax rules", "2026-27 rates held constant to 2029-30", "Finance Act 2026; no announced change"],
  ["Tax timing", "Tax paid on the date the income arises", "TDS-and-refund timing tested (5.3)"],
  ["NCDs (A, B)", "Bought at par on allotment; coupons on anniversaries; cumulative interest taxed on receipt", "Prospectus [S01]; accrual basis tested (5.3)"],
  ["NHAI bond (C)", "YTM " + pct(T.ytm) + " at purchase and sale; interest on 1 October; capital loss set off against other long-term gains", "Last trade + G-sec move [S04, S12, S13]; 5.25–6.65%, 9 March date and no set-off tested"],
  ["MLD (D)", "100% protection; final level = average of 30- and 36-month closes; participation " + pct(PART, 1), "InCred term sheets [S05, S06]; fair-value pricing (3.3); 100–150% tested"],
  ["Issuer pricing", "AA funding 8.74%; r = 7.09%; dividend yield 1.43%; σ = " + pct(I.sigma, 1) + "; 2% margin", "ICRA Analytics [S12]; σ close to 10-yr mean India VIX; grid in Table 10"],
  ["Nifty distribution", "Block bootstrap, 63-day blocks, 200,000 paths; GBM as a check", "NSE data 2007–2026 [S10]"],
  ["Credit risk", "Constant hazard matching CRISIL 3-yr CDR (AA 0.41%, AAA 0.14%); recovery 33.1% at the next payment date; no tax relief on credit losses", "CRISIL [S14]; IBBI [S15]; conservative"],
  ["Back-tests", "InCred 2021: PR 100% (95% also shown). Accelerator: allotted 29 Feb 2024, matured 29 Apr 2026", "PR not published [S05]; brochure gives Apr 2026 and 26 months [S06]"],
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
  wkRows, [19, 13, 15, 14, 14, 14, 11]);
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
  centre("Submitted: 30 November 2026", { size: 24 }, { before: 900, after: 120 }),
  centre("Tax law as applicable for tax year 2026-27 under the Income-tax Act, 2025 (as amended by the Finance Act, 2026)", { italics: true, size: 20 }),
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

// validation summary, grouped by type of check
const vGroup = (pre) => V.checks.filter((c) => c.id.startsWith(pre));
const vRow = (pre, what, evidence) => { const g = vGroup(pre); return [what, evidence, g.filter((c) => c.passed).length + " of " + g.length]; };
const tValSum = table(["Type of check", "What the model was compared with", "Passed"], [
  vRow("V1", "Term sheets", "Muthoot Series VI and X effective yields (within 0.9 bp); InCred 2021 issuer scenario table (4.50%, 5.60%, 8.16%, 15.08% XIRR) and Accelerator maximum IRR (14.05%), all reproduced"),
  vRow("V2", "Bond pricing", "Reported NHAI trade: model price ₹109.27 vs ₹109.24; implied yield 5.257% vs 5.25%; coupon-date convention changes the IRR by < 1 bp"),
  vRow("V3", "Market data", "Official closes reproduce the published InCred fixings (15,733.33 and 22,950) exactly; no duplicate dates or unexplained gaps; realised volatility 16.3% vs 10-year India VIX 16.4%"),
  vRow("V4", "Option pricing", "Monte Carlo call vs Black–Scholes within two standard errors; put–call parity; averaged call cheaper than vanilla; seed stability"),
  vRow("V5", "Tax engine", "Nine hand calculations, including s.156 marginal relief at ₹12 lakh, surcharge relief at ₹50 lakh, the 15% capital-gains surcharge cap and FY 2024-25 slabs, matched to the rupee"),
  vRow("V6", "Simulation", "Sampling error of probabilities < 0.12 pp; bootstrap vs GBM within 5 pp; simulated default rate 0.43% vs CRISIL 0.41%"),
], [18, 68, 14], { leftAll: true });

// sensitivity table (Rs 30 L investor unless stated)
const s30 = (k) => sens[k]["Rs 30 L"];
const tSens = table(["Assumption changed", "Base case", "Alternative", "Effect on result"], [
  ["NHAI purchase and sale yield", pct(T.ytm), "5.25% / 6.65%", "C: " + pct(G[2].C) + " → " + pct(sens.tfb_buy_yield[0]["Rs 30 L"]) + " / " + pct(sens.tfb_buy_yield[2]["Rs 30 L"])],
  ["NHAI exit yield", pct(T.ytm), "+100 bp", "C: " + pct(G[2].C) + " → " + pct(sens.tfb_exit_yield[2].irr_30L)],
  ["Set-off of NHAI capital loss", "Against other long-term gains", "No gains to set off", "C: " + pct(G[2].C) + " → " + pct(sens.tfb_exit_yield[1].irr_30L_no_offset)],
  ["NHAI interest date", "1 October", "9 March", "Less than 1 bp"],
  ["Taxation of cumulative interest", "On receipt", "On accrual", "B: " + pct(s30("cum_accrual").receipt) + " → " + pct(s30("cum_accrual").accrual) + "; ₹10 L investor " + pct(sens.cum_accrual["Rs 10 L"].receipt) + " → " + pct(sens.cum_accrual["Rs 10 L"].accrual)],
  ["Timing of tax", "Paid when income arises", "10% TDS, balance at filing", "A: +" + tdsLo + " to +" + tdsHi + " bp for taxed investors; −" + tdsNil + " bp for ₹10 L investor"],
  ["Credit risk", "Ignored", "CRISIL AA default rate, IBBI recovery", "A: " + pct(credit30.A) + " → " + pct(credit30.A_def) + "; P(MLD > NCD) unchanged"],
  ["MLD participation", pct(PART, 0), "100% / 150%", "Break-even: " + num(sens.participation[1]["Rs 30 L"], 0) + "% → " + num(sens.participation[0]["Rs 30 L"], 0) + "% / " + num(sens.participation[2]["Rs 30 L"], 0) + "%"],
  ["Volatility used in pricing", pct(I.sigma, 1), "13% / 22%", "Fair participation: " + pct(I.grid[2].AA, 0) + " → " + pct(I.grid[0].AA, 0) + " / " + pct(I.grid[4].AA, 0)],
], [24, 20, 22, 34], { leftAll: true });

const tAnswers = table(["Question in the brief", "Our answer", "Section"], [
  ["1. What is the financial decision?", "Where a resident investor should place ₹10 lakh of listed debt for three years: a fixed-coupon NCD, a tax-free PSU bond or a principal-protected Nifty MLD, and how much of that choice is driven by tax.", "1"],
  ["2. Which tax provisions matter?", "s.76 (MLD gains always short-term, at slab rates), slab rates and surcharge (s.202), the s.156 rebate, 12.5% long-term gains (s.197), exemption of tax-free bond interest, and TDS (s.393).", "2"],
  ["3. What do the data reveal?", "Under current law the NCD and the MLD are taxed alike; the MLD wins in only about half of simulated outcomes; tax-free bonds beat the NCD for incomes above ₹75 lakh; participation rates reflect issuer credit.", "3, 4"],
  ["4. How do results change?", "Under the pre-2023 rule the MLD's break-even fell from about " + num(beHi, 0) + "% to " + num(beTop.ltcg10, 0) + "% for the top investor; the law change cut a 2021 buyer's return by " + num(Math.min(...bt1Loss), 1) + "–" + num(Math.max(...bt1Loss), 1) + " pp a year; results are robust to yield, timing, credit and pricing assumptions.", "5"],
  ["5. What should be done?", "Investors: buy MLDs only for a market view; high earners should consider tax-free bonds; avoid lump sums near ₹12 lakh. Issuers: compete on design. Policymakers: tax the yield on any debt at slab rates and grandfather existing holdings.", "6"],
], [24, 64, 12], { leftAll: true });

const body = [
  H1("Abstract"),
  P("Until March 2023 a listed market-linked debenture (MLD) let a high-income investor turn a largely debt-like return into a long-term capital gain taxed at 10%, while the coupon on an ordinary non-convertible debenture (NCD) was taxed at slab rates of up to 39%. Section 50AA, inserted by the Finance Act, 2023 and carried into the Income-tax Act, 2025 as **section 76**, now deems every MLD gain short-term and taxes it at slab rates. We measure how much this changes the choice between a plain listed bond and an MLD. Our model follows a ₹10 lakh, three-year investment from 1 December 2026 in a live Muthoot Fincorp NCD issue, the NHAI 7.39% tax-free bond of 2031 and a principal-protected Nifty 50 MLD priced from current market data, for six representative investors under the full new-regime tax rules. All inputs come from issuer documents, statutes, exchange data, ICRA Analytics yields, the CRISIL default study and IBBI recovery data, and the model passes " + V.total + " validation checks."),
  P("Under current law an MLD needs the Nifty to rise about **" + num(beLo, 0) + "–" + num(beHi, 0) + "% over three years** to match the NCD after tax, almost regardless of income. Under the pre-2023 rule the threshold fell with income, to **" + num(beTop.ltcg10, 0) + "%** for the top investor. A back-test of a real 2021 InCred MLD shows that the change cut a 30%-bracket buyer's after-tax return from " + pct(b1("Rs 30 L").xirr_expected, 1) + " to " + pct(b1("Rs 30 L").xirr_actual, 1) + " a year. Tax no longer favours MLDs; the choice now turns on market view, credit risk and liquidity."),

  H1("1. Introduction: The Financial Decision"),
  QL("Question 1: What is the real-world financial decision or problem?"),
  P("Consider a resident individual with ₹10 lakh to place for three years in listed debt. Three families of instruments are realistically available."),
  B("**Plain listed bonds and NCDs.** Public issues by NBFCs and PSUs pay a fixed coupon, either annually or on maturity (\"cumulative\"), and are listed on BSE or NSE."),
  B("**Listed tax-free PSU bonds.** These were last issued in 2015–16 but still trade in the secondary market. Their interest is exempt from tax."),
  B("**Principal-protected market-linked debentures (PP-MLDs).** Debentures whose redemption amount depends on an index, usually the Nifty 50. The principal is repaid at maturity, subject to the issuer's credit, and the investor receives a multiple (the *participation rate*) of the index gain."),
  P("Before tax the three differ in risk and payoff shape. Until 2023 they also differed in how the return was characterised: as **interest**, taxed at slab rates every year; as an **exempt** receipt; or as a **capital gain**, taxed at a concessional rate on exit. For a wealthy investor this characterisation was often worth more than any difference in pre-tax yield, and MLDs were sold mainly to high-net-worth investors on the strength of it [S18]."),
  P("The decision we study is therefore: **given an investor's income and market view, which instrument maximises after-tax wealth over an identical horizon, and how much of the answer comes from tax rather than from the economics of the instrument?** We also ask what an issuer gives the investor for the structure, since that decides whether an MLD is worth buying at all. Sections 1 to 6 answer the five questions of the brief in turn, and Section 7 summarises the answers."),

  H1("2. Tax Provisions That Drive the Decision"),
  QL("Question 2: Which tax provisions materially affect that decision?"),
  H2("2.1 Statutory provisions"),
  P("The Income-tax Act, 2025 replaced the 1961 Act from 1 April 2026 and introduced the single \"tax year\" [S07]. Table 1 lists the provisions we apply, with their 1961 equivalents, since most commentary still uses the old numbering. The last column separates our reading from the statute."),
  TCap("Table 1. Provisions applied (resident individual, new regime, tax year 2026-27)"),
  tProv,
  H2("2.2 Why section 76 matters"),
  P("Before 2023 a listed MLD held for more than 12 months produced a long-term capital gain taxed at 10% without indexation, while the issuer deducted the redemption premium as a financing cost. The instrument therefore converted ordinary income into a capital gain. Section 76 removes this in two ways. It overrides the holding-period definition (s.2(101)) with a non-obstante clause, so the 12-month test never applies. And the condition \"acquired on or after 1 April 2023\" attaches only to specified mutual funds, not to MLDs, so **MLDs bought in 2020–22 and redeemed later were taxed at slab rates**, contrary to what their buyers expected [S09]. Section 5.2 measures this on a real note."),
  H2("2.3 How the tax is computed"),
  P("We do not use flat marginal rates. For each tax year the investor's total tax is computed with and without the instrument's income, and the difference is charged to the instrument: tax = T(Y + x) − T(Y), where Y is the investor's other income and x the instrument's taxable income in that year. The rules in Table 2 are applied in full, including both marginal reliefs. The six representative investors have other income of ₹10 lakh to ₹3 crore, which gives marginal slab rates (with surcharge and cess) of 0%, 20.8%, 31.2%, 34.3%, 35.9% and 39.0%, and marginal rates on long-term gains of 13.0% to 14.95%."),
  TCap("Table 2. Tax rules applied"),
  tRules,

  H1("3. Data and Methodology"),
  H2("3.1 Instruments and term sheets"),
  P("All instruments are compared over the same three years, from 1 December 2026 to 1 December 2029, for ₹10 lakh (Table 3)."),
  TCap("Table 3. Instruments modelled"),
  tInstr,
  P("The Muthoot Fincorp issue is current, so A and B are what an investor can actually buy today. Their pre-tax yields are identical (9.10%), so any after-tax difference between them is pure tax timing. For the NHAI bond, the last reported trade (16 February 2026) was at ₹109.24, a yield of 5.25%; since then the five-year G-sec yield has risen by 70 basis points, so we estimate today's yield at " + pct(T.ytm) + ". For D we do not copy a participation rate from a brochure but solve for the rate an issuer could offer at today's prices (Section 3.3)."),
  P("Two real MLDs are used to test the model against history. The first is InCred Financial Services' Nifty 50 note IFSL/2021-2022/MLD/004 (ISIN INE945W07282), from its disclosure document of 27 May 2021 [S05]. It ran 1,221 days, from 1 June 2021 to 4 October 2024, and paid **the higher of 15.85% and PR × (Final/Initial − 1)**, where PR (95–100%) was fixed at allotment and Initial and Final are averages of official Nifty closes, each rounded up to the next hundred. The 15.85% floor alone guaranteed a 4.50% XIRR. The second is InCred's **1.5x Nifty Accelerator MLD** (February 2024 to April 2026), with 150% participation capped at a 33% total return [S06]; it was issued after s.50AA, so it was taxed at slab rates from the start."),
  H2("3.2 Market data and sources"),
  P("We used a strict sourcing rule: every number comes from an issuer document, a statute, exchange data, a regulator, a rating agency or ICRA Analytics market data (Table 4). In three cases no primary copy could be reached, and we used a secondary source that reproduces the data: the NHAI trade price, the NHAI interest date and the Nifty dividend yield. Each is tested in Section 5.3."),
  TCap("Table 4. Market inputs and their sources"),
  tData,
  H2("3.3 Model"),
  P("The model builds dated cash flows for each instrument and computes the after-tax internal rate of return (XIRR), solving Σ CFₜ / (1 + r)^(daysₜ/365) = 0. Tax is paid on the date the income arises. The cash flows per ₹10 lakh are:"),
  B("**A** (annual NCD): −10,00,000 at the start; 91,000 less tax in years 1 and 2; 10,91,000 less tax in year 3."),
  B("**B** (cumulative NCD): −10,00,000; then 12,98,910 less the tax on 2,98,910 of interest at maturity."),
  B("**C** (tax-free bond): bought at the dirty price; exempt coupons on 1 October; sold at the dirty price at the same yield; the capital loss on the clean price is long-term and set off against other long-term gains."),
  B("**D** (MLD): V = 10,00,000 × [1 + p × max(0, R)], where R is the averaged three-year Nifty return; the gain is taxed at slab rates under s.76, or at 12.5% or 10% under the counterfactual regimes."),
  P("**Break-even.** For each investor and regime we solve numerically for the Nifty return R* at which D's after-tax IRR equals A's. The tax rules are non-linear (rebate, surcharge), so there is no closed form."),
  P("**Issuer pricing.** An issuer hedges a PP-MLD with a zero-coupon bond plus a call option [S19]. The bond costs 1/(1 + y)³ at the issuer's three-year funding cost; for an AA NBFC, y = 8.74%, giving ₹" + (I.zcb * 1000).toFixed(1) + " per ₹1,000. The averaged-fixing call is valued by risk-neutral Monte Carlo, with r = 7.09%, dividend yield 1.43% and volatility " + pct(I.sigma, 1) + " (the ten-year realised Nifty volatility, close to the ten-year average India VIX of " + mk.vix_avg10.toFixed(1) + "), and costs ₹" + (I.avg_call * 1000).toFixed(1) + " per ₹1,000. After a 2% structuring and distribution margin, the fair participation is p = (1,000 − " + (I.zcb * 1000).toFixed(1) + " − 20) / " + (I.avg_call * 1000).toFixed(1) + " = **" + pct(PART, 1) + "**."),
  P("**Distribution of Nifty returns.** The base case is a block bootstrap [S20]: 63-day blocks drawn from the " + M.hist.n.toLocaleString("en-IN") + " actual daily Nifty log returns between 2007 and 2026, over 200,000 paths, which keeps fat tails and crises such as 2008 and 2020. A geometric Brownian motion calibrated to the same data (drift " + pct(M.hist.mu_log_ann, 1) + ", volatility " + pct(M.hist.vol_ann, 1) + ") is used as a check. **Credit risk** uses a constant default intensity matched to CRISIL's three-year default rates [S14], with IBBI's 33.1% recovery [S15]."),
  H2("3.4 Assumptions"),
  P("Table 5 lists every assumption that is not taken directly from a source, with the reason for it and where it is tested."),
  TCap("Table 5. Assumptions"),
  tAssume,
  H2("3.5 Validation"),
  P("Before using the model we checked it against " + V.total + " independent numbers: issuer documents, an exchange-reported trade, closed-form formulas and hand calculations. All " + V.passed + " checks pass (Table 6). The most useful checks tie the model to primary documents: our payoff and XIRR functions reproduce the InCred issuer's own scenario table exactly, and official Nifty closes, rounded as the term sheet requires, reproduce its published fixing levels."),
  TCap("Table 6. Validation of the model"),
  tValSum,
  H2("3.6 Worked example"),
  P("Table 7 traces every cash flow and tax payment for one investor, with other income of ₹30 lakh (marginal slab rate 31.2%). Each NCD coupon of ₹91,000 adds ₹28,392 of tax. The cumulative NCD's ₹2,98,910 of interest is taxed once, at maturity. The NHAI bond is bought at a clean price of ₹" + R.worked.C.clean_buy.toFixed(2) + " plus ₹" + R.worked.C.accrued_buy.toFixed(2) + " of accrued interest per ₹1,000 and sold at ₹" + R.worked.C.clean_sell.toFixed(2) + "; the capital loss saves 13.0% in tax on other long-term gains. At a +25% averaged Nifty return the MLD repays " + inr(R.worked.D.rows[0][1]) + "; under the pre-2023 rule its tax would have been " + inr(R.worked.D.tax_ltcg10) + " instead of " + inr(R.worked.D.rows[0][3]) + "."),
  TCap("Table 7. Worked computation, investor with other income of ₹30 lakh"),
  tWorked,

  H1("4. What the Data Reveal"),
  QL("Question 3: What do actual data, disclosures or transaction terms reveal?"),
  H2("4.1 After-tax returns by investor"),
  TCap("Table 8. After-tax IRR (% a year), 1 Dec 2026 – 1 Dec 2029, current law"),
  tGrid,
  fig("fig1_irr_by_investor.png", 3.4 / 7.2, 6.0),
  Cap("Figure 1. After-tax IRR by investor (MLD at a +25% averaged Nifty return, taxed under s.76)."),
  P("Before tax, the NCD earns " + pct(R.pretax.A) + "–" + pct(R.pretax.B) + ", the NHAI bond " + pct(R.pretax.C) + " and the MLD between 0% and " + pct(R.pretax.D["+40%"], 1) + " a year across the Nifty outcomes shown. Tax changes the ranking. For investors with other income of **₹75 lakh or more**, the AAA, tax-exempt NHAI bond (" + pct(G[3].C) + ") beats the AA-rated NCD (" + pct(G[3].A) + " falling to " + pct(grid3c.A) + "). For those in the 20–30% slabs the NCD still leads, by " + ((G[2].A - G[2].C) * 1e4).toFixed(0) + "–" + ((G[1].A - G[1].C) * 1e4).toFixed(0) + " basis points."),
  P("For investors in the 30% slab and above, the cumulative series B beats the annual series A by about " + ((G[2].B - G[2].A) * 1e4).toFixed(0) + " basis points, purely because tax is deferred to maturity. Lower down, bunching works against B. The ₹10 lakh investor pays no tax on annual coupons of ₹91,000, but a cumulative payout of ₹2.99 lakh in one year crosses the ₹12 lakh rebate limit and cuts the return to " + pct(G[0].B) + ". An MLD paying a lump sum is hit in the same way: at +25% its gain of " + inr(sens.rebate_cliff.mld_gain_at_25) + " costs " + inr(sens.rebate_cliff.tax_lump) + " in tax, against nothing if the same income had been spread over three years."),
  H2("4.2 How likely is the MLD to win?"),
  TCap("Table 9. Monte Carlo (block bootstrap, 200,000 paths): median after-tax MLD IRR and probability of beating the annual NCD"),
  tMC,
  P("In the bootstrap the median averaged three-year Nifty return is " + pct(S.boot_median_R, 1) + ", and in " + pct(S.boot_p_nonpos, 0) + " of paths it is zero or negative, so the MLD repays only principal. Under s.76 the MLD beats the NCD in **" + num(Math.min(...pS76), 0) + "–" + num(Math.max(...pS76), 0) + "% of paths for every taxed investor**, close to a coin toss; the calibrated GBM gives probabilities about three points higher. Even when the MLD wins on the median, it carries equity risk that the NCD does not: the 5th-percentile outcome is a 0% return in every case."),
  fig("fig4_hist_returns.png", 3.2 / 7.2, 6.0),
  Cap("Figure 2. Distribution of overlapping 3-year Nifty returns since 2007, with the break-even returns."),
  P("Figure 2 shows why the historical record can mislead. Of the " + S.hist_windows.toLocaleString("en-IN") + " overlapping three-year windows since 2007, " + pct(BE[2].p_hist_above_s76, 0) + " beat today's break-even and only " + pct(S.hist_p_nonpos, 1) + " were negative. But these windows come from one 19-year path, contain only about six independent three-year periods and are dominated by the 2020–24 rally. The bootstrap, which reshuffles the same returns, gives a more honest probability of loss."),
  H2("4.3 What the investor pays for the structure"),
  TCap("Table 10. Fair participation rate by issuer funding cost and volatility (after a 2% margin)"),
  tIss,
  P("An AAA issuer can offer only about " + pct(I.grid[2].AAA, 0) + " participation at today's volatility, while an A-rated issuer, which pays more for its funding, can offer " + pct(I.grid[2].A, 0) + ". A high participation rate therefore usually signals **higher credit risk**, not generosity. The MLD investor bears the same issuer default risk as an NCD holder of that issuer, while giving up the fixed coupon."),
  H2("4.4 A post-reform MLD in practice"),
  P("InCred's 1.5x Accelerator was bought after s.50AA, so its buyers knew the rules. The averaged Nifty rose " + pct(bt2.nifty_perf, 1) + " (" + bt2.initial.toFixed(0) + " to " + bt2.final.toFixed(0) + "), so the note paid 1.5 × " + pct(bt2.nifty_perf, 1) + " = " + pct(bt2.payoff, 1) + ", below the cap: " + pct(b2("Rs 30 L").xirr_pretax) + " a year before tax (Table 11). Taxed at slab rates, a 30%-slab investor kept " + pct(b2("Rs 30 L").xirr_s76) + "; the pre-2023 rule would have left " + pct(b2("Rs 30 L").xirr_ltcg10) + ". The product was redesigned with leverage and a cap to stay attractive before tax."),
  TCap("Table 11. InCred 1.5x Nifty Accelerator MLD (Feb 2024 – Apr 2026): realised after-tax XIRR"),
  tBT2,

  H1("5. Alternative Tax Treatments and Assumptions"),
  QL("Question 4: How do the results change under alternative tax treatments or assumptions?"),
  H2("5.1 Three tax regimes compared"),
  P("We tax the MLD's gain three ways: at slab rates under s.76 (current law); at 12.5% under s.197, as a listed debenture would be taxed without s.76; and at 10%, the rule before 2023. Table 12 gives the Nifty return the MLD needs to match the NCD after tax under each regime."),
  TCap("Table 12. Break-even averaged 3-year Nifty return (R*) and MLD edge over the NCD at a +25% outcome"),
  tBE,
  fig("fig2_breakeven.png", 3.2 / 7.2, 6.0),
  Cap("Figure 3. Break-even Nifty return by investor and tax regime."),
  P("This is the main finding. **Under current law the break-even is " + num(beLo, 1) + "–" + num(beHi, 1) + "% for every taxed investor.** MLD gains and NCD interest are taxed at the same slab rate, so tax scales both returns by roughly (1 − t) and barely affects which is better. **Under the pre-2023 rule the break-even fell with income**, from " + pct(be1.ltcg10, 1) + " for the ₹18 lakh investor to " + pct(beTop.ltcg10, 1) + " for the ₹3 crore investor. At a +25% outcome the old rule gave the top investor a " + W[5].ltcg10.toFixed(0) + " basis-point annual advantage over the NCD; today it is " + W[5].s76.toFixed(0) + " basis points. **Most of the old benefit went to the highest incomes.**"),
  fig("fig3_mld_payoff.png", 3.4 / 7.2, 6.0),
  Cap("Figure 4. After-tax MLD return against the Nifty outcome, investor with other income of ₹1.5 crore."),
  P("Figure 4 shows the same result as a payoff diagram. Taxing the gain at 35.9% instead of 12.0% flattens the MLD's slope by about 27%, which moves its crossing with the NCD line from about " + num(BE[4].ltcg10, 0) + "% to about " + num(BE[4].s76, 0) + "%. Below zero the regimes coincide: a principal-protected MLD that returns only par has no gain to tax, and its cost is three years of lost interest. In probability terms (Table 9), the old rule raised the top investor's chance of beating the NCD from " + pct(mcB("Rs 3 Cr", "s76").prob_beats_ncd, 0) + " to " + pct(mcB("Rs 3 Cr", "ltcg10").prob_beats_ncd, 0) + "."),
  H2("5.2 A change of law in practice: the legacy holder"),
  P("The 2021 InCred note was bought when such gains were taxed at 10% and redeemed in October 2024, after s.50AA applied. On official closes the Nifty rose " + pct(bt1.nifty_perf, 1) + " between the averaged fixings, so the note paid " + pct(bt1.coupon_pr100, 1) + " (" + pct(bt1.coupon_pr95, 1) + " at PR 95%), a pre-tax XIRR of " + pct(b1("Rs 30 L").xirr_pretax) + " over " + bt1.years.toFixed(2) + " years. Table 13 compares the tax the investor expected with the tax actually due, under FY 2024-25 rules."),
  TCap("Table 13. InCred Nifty MLD INE945W07282 (2021–24), per ₹10 lakh: expected vs actual tax"),
  tBT1,
  fig("fig5_backtest_incred2021.png", 3.2 / 7.2, 6.0),
  Cap("Figure 5. After-tax XIRR of the 2021 InCred MLD: tax expected at purchase vs tax actually due."),
  P("For a 30%-slab investor the change raised the tax bill by " + inr(b1("Rs 30 L").extra_tax) + " per ₹10 lakh and cut the after-tax return from " + pct(b1("Rs 30 L").xirr_expected) + " to " + pct(b1("Rs 30 L").xirr_actual) + "; for the ₹3 crore investor it fell from " + pct(b1("Rs 3 Cr").xirr_expected) + " to " + pct(b1("Rs 3 Cr").xirr_actual) + ". The note also shows why the law changed: its 15.85% floor was a guaranteed debt return of 4.50% a year, yet under the old rule even that floor would have been taxed as a 10% capital gain."),
  H2("5.3 Sensitivity to other assumptions"),
  P("Table 14 changes one assumption at a time. None of the changes alters the main conclusions: the break-even under s.76 stays almost the same across taxed investors, and the ranking of the instruments for each investor holds, except that taxing cumulative interest on accrual removes both B's deferral gain and the ₹10 lakh investor's rebate problem."),
  TCap("Table 14. Sensitivity of results (investor with ₹30 lakh of other income unless stated)"),
  tSens,

  H1("6. Recommendations"),
  QL("Question 5: What should the investor, company or policymaker do, and why?"),
  H2("6.1 Investors"),
  N("**Buy an MLD for its market view, not for tax.** Under s.76 an MLD and an NCD from the same issuer are taxed alike. An MLD makes sense only for an investor who expects the Nifty to rise more than about " + num(beLo, 0) + "% over three years and who accepts both equity risk and NBFC credit risk. Otherwise a cumulative NCD from the same issuer gives the same tax deferral with a certain return."),
  N("**Investors with income above about ₹75 lakh should consider secondary-market tax-free bonds.** At today's yields an AAA NHAI bond earns more after tax than an AA NCD for them, with far less credit risk. For investors in the 20–30% slabs, the NCD's higher pre-tax yield still wins."),
  N("**Investors near the ₹12 lakh rebate limit should avoid lump-sum income.** Annual-coupon NCDs keep each year's income below the limit, while cumulative NCDs and MLDs can lose the whole rebate in their maturity year."),
  N("**Treat tax-driven structures as carrying regulatory risk.** The 2021 InCred note lost " + num(Math.min(...bt1Loss), 1) + "–" + num(Math.max(...bt1Loss), 1) + " percentage points a year of after-tax return for investors in the 20% slab and above because of a law passed after purchase."),
  H2("6.2 Issuers"),
  P("Issuers can no longer sell MLDs on tax arbitrage and must compete on payoff design, as InCred did with leverage and a cap. Because the participation an issuer can offer depends mainly on its own credit spread, issuers should disclose that link clearly, and investors should read a high participation rate as a sign of credit risk."),
  H2("6.3 Policymakers"),
  P("Section 76 brought the tax treatment into line with the economics: an MLD is a debt contract whose return replaces interest, and taxing that return as a long-term gain mainly benefited the highest brackets. Two inconsistencies remain. A listed plain bond bought below par can still convert part of its yield into a 12.5% long-term gain under s.197, so the line between interest and gain still depends on labels. And applying s.76 to MLDs bought before 2023 produced the legacy losses in Table 13; grandfathering existing holdings would have cost little revenue. A consistent principle would tax the **yield component** of any debt instrument at slab rates and only genuine market-value changes as capital gains."),

  H1("7. Conclusion"),
  P("We asked whether tax, rather than economics, decides the choice between a plain corporate bond and an MLD. Before April 2023 it did for wealthy investors: the 10% rate cut the Nifty return an MLD needed from about " + num(BE[5].s76, 0) + "% to about " + num(beTop.ltcg10, 0) + "% for the top investor. Today tax is almost neutral, the MLD's only remaining tax advantage is deferral, and the choice rests on market view and credit risk. Table 15 summarises our answers to the five questions of the brief."),
  TCap("Table 15. Answers to the five questions"),
  tAnswers,

  H1("8. Limitations"),
  P("The forward MLD is a representative structure priced at fair value, not a live term sheet; we know of no comparable three-year issue open today. The NHAI yield is estimated from the last reported trade and the G-sec move, and the bond's interest date and the Nifty dividend yield come from secondary sources (both are tested). The InCred 2021 participation ratio was fixed at allotment and not published, so we report both ends of its range, and the Accelerator's dates are approximated from its brochure. Tax rates are assumed unchanged to 2029-30. Where we interpret the law (cash basis for cumulative interest, the scope of s.76 for legacy MLDs, set-off of the bond's capital loss), Table 1 says so."),

  H1("9. Use of AI Tools"),
  P("As permitted by the course, the group used an AI assistant (Claude, by Anthropic), mainly to search for and screen credible public sources (term sheets, statutes, rating-agency and market data) and to summarise research on the topic. It was also used as a coding and drafting aid. The group chose the topic, instruments and scenarios, checked every source, figure and calculation, and takes full responsibility for the paper."),
];

// ---------------------------------------------------------------- references
const refs = [
  "Muthoot Fincorp Ltd (2026). Public Issue of Secured Redeemable Non-Convertible Debentures, Tranche I: Terms of the Issue (Tranche I Prospectus dated 19 October 2026). https://www.muthootfincorp.com/ncds",
  "SBI Capital Markets Ltd (2018). National Highways Authority of India Tax-free Bonds, Tranche II FY2015-16: Post-issue Report. https://www.sbicaps.com/wp-content/uploads/2024/04/NHAI_Tranche_2_FY2015-16.pdf",
  "NHAI 7.39% Tax-free Bonds 2031 (ISIN INE906B07EO8): security master data, as displayed by Jiraaf. https://www.jiraaf.com/bonds/isin/INE906B07EO8",
  "BondsIndia (2026). NHAI 7.39% 2031 (INE906B07EO8): last traded price and yield. https://www.bondsindia.com/bond-directory/bonddetail/INE906B07EO8",
  "InCred Financial Services Ltd (2021). Disclosure Document dated 27 May 2021: Nifty 50 Linked Principal Protected Market Linked Debentures, Series IFSL/2021-2022/MLD/004 (ISIN INE945W07282). https://assets.indiabonds.com/vendor/3ebce3c2-43de-40c0-904b-0ee0d1fe96e5/imfiles/INE945W07282-imfile-1633332211.pdf",
  "InCred Money (2024). InCred 1.5x Nifty Accelerator MLD Apr'26: Product Presentation. https://forum.valuepickr.com/uploads/short-url/9j91UzqdjTxhRugvFMu2qpLDVHI.pdf",
  "Government of India (2025). Income-tax Act, 2025, as amended by the Finance Act, 2026. Income Tax Department. https://www.incometaxindia.gov.in",
  "Government of India (2026). Finance Act, 2026: Rates of Income-tax for Tax Year 2026-27. https://www.indiabudget.gov.in",
  "Government of India. Finance Act, 2023 (section 50AA) and Finance (No. 2) Act, 2024. https://www.indiabudget.gov.in",
  "NSE Indices Ltd. Nifty 50 Index: daily closing values, 2007–2026 (retrieved through Yahoo Finance). https://finance.yahoo.com/quote/%5ENSEI/history",
  "National Stock Exchange of India. India VIX: daily values, 2008–2026 (retrieved through Yahoo Finance). https://finance.yahoo.com/quote/%5EINDIAVIX/history",
  "Aditya Birla Sun Life AMC (2026). Daily Fixed Income Tracker, 27 November 2026 (data: ICRA Analytics, Refinitiv, CCIL, RBI). https://mutualfund.adityabirlacapital.com/-/media/knowledgecenter/pdf/all-about-market/daily-fixed-income-tracker-27-nov-2026.pdf",
  "Aditya Birla Sun Life AMC (2026). Daily Fixed Income Tracker, 16 February 2026 (data: ICRA Analytics, Refinitiv). https://mutualfund.adityabirlacapital.com/-/media/knowledgecenter/pdf/all-about-market/daily-fixed-income-tracker-16-feb-2026.pdf",
  "Crisil Ratings Ltd (2025). Default and Rating Transition Study up to Fiscal 2025. https://www.crisil.com/content/dam/crisil/our-analysis/publications/default-study/crisil-ratings-annual-default-and-ratings-transition-study-fy-2025.pdf",
  "Insolvency and Bankruptcy Board of India (2026). Quarterly Newsletter, July–September 2026. https://ibbi.gov.in/uploads/publication/569a1b0753992d5cd0838e19f5038ecf.pdf",
  "Tapetide (2026). Nifty 50 valuation history: P/E, P/B and dividend yield (reproducing NSE Indices data). https://tapetide.com/insight/market-valuation/nifty-pe-ratio-history",
  "Securities and Exchange Board of India. Master Circular for Issue and Listing of Non-convertible Securities (as amended). https://www.sebi.gov.in",
  "Vinod Kothari Consultants (2023). Melt-down of market-linked debentures; debt mutual funds get fatal blow. https://vinodkothari.com/2023/03/melt-down-of-market-linked-debentures-debt-mutual-funds-get-fatal-blow/",
  "Black, F. and Scholes, M. (1973). The pricing of options and corporate liabilities. *Journal of Political Economy*, 81(3), 637–654. https://doi.org/10.1086/260062",
  "Efron, B. and Tibshirani, R. J. (1993). *An Introduction to the Bootstrap*. New York: Chapman & Hall.",
];

const after = [
  H1("References"),
  new Paragraph({ children: runs("All web sources were accessed on 28 November 2026.", { italics: true, size: 21 }), spacing: { after: 140 } }),
  ...refs.map((t) => new Paragraph({ numbering: { reference: "ref", level: 0 }, children: runs(t, { size: 21 }), spacing: { after: 100, line: 264 }, alignment: AlignmentType.LEFT })),
];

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
      children: [...body, ...after],
    },
  ],
});

const words = BODY.join(" ").replace(/\*/g, "").split(/\s+/).filter(Boolean).length;
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, "Term_Paper_Topic7.docx"), buf);
  console.log("written Term_Paper_Topic7.docx; body words (abstract to limitations, excl. tables):", words);
});
