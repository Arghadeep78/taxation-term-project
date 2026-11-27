# Term Paper – Topic 7: Corporate Bonds vs Market-Linked Debentures

| File | What it is |
|---|---|
| `Term_Paper_Topic7.docx` | The paper (~3,700 words, abstract to appendix). Fill in group members on the title page. |
| `model/model.py` | Numerical model: after-tax IRR grid, break-even, Monte Carlo, issuer pricing, InCred back-test. All assumptions are in the INPUTS block. |
| `model/results.json` | Raw output of the model. The paper's tables are filled in from this file. |
| `model/Model_Results.xlsx` | The same results as a spreadsheet (supporting material for submission). |
| `figures/` | The three charts used in the paper. |
| `build_paper.js` | Regenerates the .docx from `results.json` (needs the `docx` npm package). |

Re-run: `python model/model.py` (needs numpy, scipy, matplotlib, openpyxl), then `node build_paper.js`.

Before submitting:
1. Add names, roll numbers and emails to the title page.
2. Export to PDF from Word (File → Save As → PDF) if you're submitting a PDF.
3. Check the flagged assumptions: the NHAI bond's 5.60% YTM (use a live NSE/BSE quote if you can) and the InCred fixing levels (taken from a secondary source).
4. Email the paper and the supporting files to sigmuphi01@gmail.com by 30 Nov 2026.
