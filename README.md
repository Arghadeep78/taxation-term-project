# Term Paper – Topic 7: Corporate Bonds vs Market-Linked Debentures

BM60201 Taxation of Financial Instruments, IIT Kharagpur (Autumn 2026).
Group: Debanshu Ghosh (23CH3FP56), Arghadeep Ghosh (23CH3FP53), Jatin Sharma (23CH3FP52).

| File | What it is |
|---|---|
| `Term_Paper_Topic7.pdf` | **The report to submit** (self-contained: inputs, sources, validation and a worked computation are inside). |
| `Term_Paper_Topic7.docx` | Editable version of the same report. |
| `model/inputs.py` | Every input with its source id. |
| `model/tax.py` | New-regime tax engine (slabs, s.156 rebate, surcharge, marginal relief, cess; 2026-27 and FY 2024-25 rules). |
| `model/model.py` | After-tax IRR grid, break-evens, Monte Carlo (block bootstrap + GBM), issuer pricing, credit adjustment, two MLD back-tests, sensitivities, figures, Excel. |
| `model/validate.py` | 35 checks against issuer documents, exchange data, closed forms and hand calculations. |
| `model/fetch_data.py` | Downloads and caches Nifty 50 and India VIX data. |
| `data/sources.csv` | Source register (URL, publisher, access date, type). `data/raw/docs/` holds copies of the documents. |
| `build_paper.js`, `export_pdf.ps1` | Build the .docx from the results and export the PDF through Word. |

Rerun everything (Python 3 with numpy, scipy, matplotlib, openpyxl, pymupdf; Node; Microsoft Word for the PDF):

```
python model/fetch_data.py     # optional: refresh market data (changes results)
python model/model.py
python model/validate.py
npm install && node build_paper.js
powershell -ExecutionPolicy Bypass -File export_pdf.ps1
```

Email the PDF by 30 Nov 2026.
