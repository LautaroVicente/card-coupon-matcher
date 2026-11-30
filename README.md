[English](README.md) | [Español](README.es.md)

# Card Coupon Extractor & ERP Cross-Matcher (`card-coupon-matcher`)

Automated PDF/TXT card settlement extraction and ERP cross-matching pipeline with strict total-balance blocking checks for **Visa, Mastercard, Cabal, Fiserv, and Mercado Pago**.

---

## 1. Context & Problem
Monthly card processor statements arrived as multi-page PDFs or unstructured text exports with shifted columns, mixed summary lines, and occasional negative adjustments (POS fees, chargebacks, international surcharges). Accounting staff had to manually copy coupons into Excel and cross-match them line-by-line against ERP sales records (`Sistema.xlsx`).

- **Bottleneck:** Manual extraction and ERP matching took **3 to 4 working days (24–32 hours/month)** per cycle, with high risk of missing shifted rows or mis-marking duplicate amounts.

---

## 2. Solution & Implementation
Built a two-stage pipeline governed by strict financial balance invariants (`docs/UNIFIED_WORKFLOW.md`):

1. **Statement Extraction (`extract_coupons.py`, `extract_coupons_cabal.py`, `extract_coupons_mp.py`):**
   - Extracts text from `.pdf` (`pdfplumber`) or `.txt` files, validates Argentine currency formats (`12.500,00`), parses dates/batches/coupons, and uses conservative fallback parsing for column-shifted PDF rows.
   - Detects anomalies upfront (`MONTO_NEGATIVO`, `CARGO POSNET`, `DEVOLUCION`, `REVERSO / AJUSTE`) and enforces that extracted coupon totals match the statement's reported total before proceeding.
   - Outputs `*_CUPONES_LIMPIOS.xlsx`, `*_CUPONES_UNICOS.txt`, and `*_INFORME.txt`.

2. **Hierarchical ERP Matching (`match_coupons_system.py` + `legacy/match_fiserv_bank_legacy.py`):**
   - Matches extracted coupons 1-to-1 against `Sistema.xlsx` without ever altering or matching differing amounts, following strict priority rules:
     1. `EXACTO` (Exact date, batch, coupon, amount)
     2. `FECHA_CERCANA` (Exact amount & coupon within ±5 days)
     3. `LOTE_DISTINTO` (Exact amount, coupon & near date with unique candidate)
     4. `PROBABLE_MISMA_TARJETA` / `PROBABLE_OTRA_TARJETA`
   - Flags ambiguous multi-candidate ties instead of guessing, colors matched rows in Excel, generates a `No Encontrados` audit sheet, and enforces the invariant: `Extracted Total == Matched Total + Unmatched Total`.

- **Stack:** Python 3.10+, `pandas`, `openpyxl`, `pdfplumber`, `re`.

---

## 3. Impact & Results
- **Time Saved:** Reduced manual card statement reconciliation from **3–4 working days (24–32 hours/month)** to minutes per cycle.
- **Scale & Auditability:** Proven on real monthly runs of **3,683 matched system records** (and single-card batches of 245+ PDF records) with automated zero-discrepancy balance checks.

---

## 4. How to Use

### Project Structure
```text
card-coupon-matcher/
├── extract_coupons.py           # Visa / Mastercard PDF & TXT parser
├── extract_coupons_cabal.py     # Cabal PDF & TXT parser
├── extract_coupons_mp.py        # Mercado Pago settlement extractor
├── match_coupons_system.py      # Hierarchical 1-to-1 ERP matcher
├── legacy/
│   ├── match_fiserv_bank_legacy.py
│   └── check_card_sheets.py
├── docs/
│   └── UNIFIED_WORKFLOW.md
├── sample_data/
│   └── generate_sample_data.py
├── requirements.txt
└── .gitignore
```

### Installation & Demo Run
```bash
pip install -r requirements.txt

# 1. Generate anonymized sample statement & ERP workbook
python sample_data/generate_sample_data.py

# 2. Extract coupons from synthetic TXT statement
python extract_coupons.py sample_data/sample_visa_statement.txt

# 3. Cross-match extracted coupons against sample ERP workbook
python match_coupons_system.py sample_visa_statement_CUPONES_LIMPIOS.xlsx sample_data/sample_system.xlsx VISA
```
