# NGX Tier-1 Banks (FUGAZ): 9M 2026 Post-Recapitalisation ROE, Earnings Quality & Macro Stress Analysis

[![Verify Model & Reconciliation](https://github.com/kodyworks/ngx-tier1-banking-9m2026-roe-analysis/actions/workflows/verify.yml/badge.svg)](https://github.com/kodyworks/ngx-tier1-banking-9m2026-roe-analysis/actions/workflows/verify.yml)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-1B365D)
![License: MIT / CC BY 4.0](https://img.shields.io/badge/license-MIT%20%2F%20CC%20BY%204.0-0D9488)
![Reconciliation: 0.000 Diff](https://img.shields.io/badge/IS%20%26%20DuPont%20audit-0.000%20diff-0F766E)

An institutional-style, fully reproducible equity research project dissecting Nigeria's five Tier-1 banks (**First HoldCo, Zenith Bank, GTCO, Access Holdings, and UBA — "FUGAZ"**) across their Q3 / 9M 2026 unaudited filings, benchmarked against Nigeria's **23.00% MPR**, **17.85% 364-day NTB stop rate** (**21.72% effective true yield**), **13.92% YoY November CPI**, and official **Tuesday, 22 December 2026 NGX closing prices**.

> **Deliverables included:** A 5-sheet live Excel model (424 formulas, 0 errors), a label-indexed Python analytics & charting pipeline, an automated reconciliation test suite (7/7 passing), 3 publication-grade 300-DPI charts, and a dynamically compiled **2-page A4 Research Memo PDF**.

---

## Executive Thesis & Headline Findings

- **Only 3 of 5 Tier-1 banks clear the 17.85% risk-free NTB stop rate** on annualised 9M 2026 equity returns: **First HoldCo (27.7%)**, **GTCO (23.8%)**, and **Zenith Bank (18.0%)**. **Access Holdings (14.1%)** barely clears headline inflation (+18 bps), while **UBA (12.4%)** delivers negative real ROE (−153 bps vs. Nov CPI).
- **Margin efficiency vs. leverage divergence:** **GTCO** posts the cohort's highest net margin (**37.0%**) and lowest pre-impairment CIR (**31.4%**) at just **5.2x** leverage, whereas **Access Holdings** carries **11.6x** leverage to offset an **11.9%** net margin.
- **Impairment quality matters beneath the headline:** **GTCO's −0.30% net Cost of Risk** stems from **₦36.01bn** of other-asset/contingent ECL reversals (Note 11) offsetting a **₦29.02bn** loan charge (**+1.26% loan-only CoR**). **Parent-basis (ex-NCI) ROAE** preserves peer rankings identically (max delta ±36 bps).
- **Fundamentals explain 90.8% of valuation dispersion:** Cross-sectional OLS of Trailing P/B on Annualised ROAE yields **R² = 0.908** (slope **+0.062x P/B per +1% ROAE**, intercept −0.425x, n = 5).
- **True-yield valuation compression:** At stop-rate cost of equity (**kₑ = 24.35%, g = 10.0%**), cohort trailing P/B (**0.74x**) trades above equity-weighted implied P/B (**0.61x, −17.2%**). Re-anchoring to the 364-day NTB effective true yield (**kₑ = 28.22%**) compresses fair multiples by ~21%, placing every peer above implied value.

---

## Summary Table (9M 2026 Annualised | NGX Close: 22 Dec 2026)

| Bank | Price (₦) | Mkt Cap (₦ bn) | Net Margin | Asset Turn. | Equity Mult. | ROAE (Total) | ROAE (Parent) | CoR (Tot / Loan-Only) | Pre-Imp. CIR | Trail. P/B | Imp. P/B (24.35%) | Up/(Dn) Base | Imp. P/B (28.22%) |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **First HoldCo** | 101.00 | 4,593 | 26.0% | 12.9% | 8.30x | **27.7%** | 28.0% | 3.01% / 2.94% | 43.7% | 1.19x | 1.23x | **+3.8%** | 0.97x |
| **GTCO** | 107.50 | 3,929 | 37.0% | 12.2% | 5.24x | **23.8%** | 23.7% | −0.30% / 1.26% | 31.4% | 1.13x | 0.96x | −14.9% | 0.76x |
| **Zenith Bank** | 103.00 | 4,230 | 23.6% | 11.6% | 6.59x | **18.0%** | 18.0% | 2.64% | 43.8% | 0.83x | 0.56x | −32.9% | 0.44x |
| **Access Holdings** | 23.50 | 1,278 | 11.9% | 10.2% | 11.64x | **14.1%** | 14.1% | 0.90% | 63.1% | 0.28x | 0.29x | **+0.4%** | 0.23x |
| **UBA** | 36.80 | 1,626 | 15.8% | 9.9% | 7.88x | **12.4%** | 12.0% | 5.02% / 4.70% | 53.6% | 0.37x | 0.17x | −55.1% | 0.13x |
| **Cohort / Avg*** | — | **15,657** | 22.9% | 11.4% | 7.93x | **18.6%** | 19.2% | 2.25% / 2.49% | 47.1% | **0.74x** | **0.61x** | **−17.2%** | **0.48x** |

*\*Aggregate ratio for Trailing P/B (`₦15,657bn / ₦21,298bn = 0.74x`), equity-weighted mean for Implied P/B (`0.61x` vs. `0.60x` cohort-ROAE-implied), cohort `PAT_ann / Avg. Equity` for Total ROAE (`18.6%`), and simple means elsewhere. Combined FUGAZ market cap equals ~7.1% of NGX's ₦220.10T equity market cap at 22 Dec 2026 close.*

---

## Visual Highlights

### 1. Annualised ROAE vs. Risk-Free & Inflation Hurdles (DuPont Annotated)
![Annualised ROAE vs Risk-Free Hurdle](outputs/figures/chart1_dupont_roae.png)

### 2. Earnings Quality: Core NII Reliance vs. Annualised Cost of Risk
![Earnings Quality Chart](outputs/figures/chart2_earnings_quality.png)

### 3. Trailing P/B vs. Annualised ROAE & Residual-Income Benchmark (R² = 0.908)
![P/B vs ROAE Scatter](outputs/figures/chart3_pb_vs_roae.png)

---

## FY2027E Macro Stress Test Snapshot

Using the dimensionally consistent proportional policy shock formula from `Macro_Stress`:

`ΔPAT = [((MPR_scen − MPR₀) / MPR₀) × NII_ann × 0.35 − ΔCoR × Avg_Loans] × (1 − ETR)`

| Bank | Base PAT / ROAE (MPR 23%, +0 bps) | Bear PAT / ROAE (MPR 20%, +150 bps) | Bear ΔPAT vs. Base | Bull PAT / ROAE (MPR 25%, +0 bps) |
| --- | :---: | :---: | :---: | :---: |
| **First HoldCo** | ₦992.8bn / 27.7% | ₦817.6bn / 22.8% | −17.6% | ₦1,034.6bn / 28.9% |
| **Zenith Bank** | ₦901.1bn / 18.0% | ₦688.4bn / 13.8% | −23.6% | ₦958.0bn / 19.2% |
| **GTCO** | ₦819.4bn / 23.8% | ₦747.5bn / 21.7% | −8.8% | ₦846.0bn / 24.5% |
| **Access Holdings** | ₦632.2bn / 14.1% | ₦428.9bn / 9.6% | −32.2% | ₦669.5bn / 14.9% |
| **UBA** | ₦535.5bn / 12.4% | ₦390.9bn / 9.0% | −27.0% | ₦574.1bn / 13.3% |

**GTCO** exhibits the lowest earnings beta to combined rate cuts and credit stress (**−8.8% Bear ΔPAT**), while **Access Holdings** absorbs the sharpest shock (**−32.2%**) due to thinner net margins and a ₦13.8T average loan base.

---

## Repository Structure

```text
ngx-tier1-banking-9m2026-roe-analysis/
├── README.md                                  # Project overview, findings & visuals
├── LICENSE                                    # MIT (code) + CC BY 4.0 (memo & figures)
├── CITATION.cff                               # GitHub citation metadata
├── requirements.txt                           # Python dependencies
├── .gitignore                                 # Excludes raw PDFs, temp files & caches
├── .github/workflows/verify.yml               # CI: runs pipeline + audit tests on push
├── data/
│   ├── README.md                              # Source URLs, snapshot dates & CSV schema
│   └── processed/
│       └── tier1_banks_summary_9m2026.csv     # 52-column reconciled output dataset
├── model/
│   └── NGX_Tier1_Banking_9M2026_Model.xlsx    # 5-sheet dynamic model (424 formulas, 0 errors)
├── src/
│   └── tier1_dupont_valuation.py              # Label-indexed DuPont, OLS & 300-DPI chart engine
├── tests/
│   └── test_reconciliation.py                 # 7 automated reconciliation & parity checks
├── outputs/
│   └── figures/
│       ├── chart1_dupont_roae.png
│       ├── chart2_earnings_quality.png
│       └── chart3_pb_vs_roae.png
└── memo/
    ├── build_memo.py                          # Dynamically renders PDF from Excel/CSV/PNGs
    ├── research_memo.html                     # Print-ready HTML/CSS source
    └── NGX_Tier1_Banks_9M2026_Research_Memo.pdf
```

---

## Quick Start: Reproduce Everything

```bash
git clone https://github.com/kodyworks/ngx-tier1-banking-9m2026-roe-analysis.git
cd ngx-tier1-banking-9m2026-roe-analysis

python -m venv .venv
# Windows: .venv\Scripts\activate   |   macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt

# 1. Regenerate data/processed/tier1_banks_summary_9m2026.csv & all 3 PNG charts
python src/tier1_dupont_valuation.py

# 2. Verify all 7 audit, DuPont, Excel-error & Macro_Stress parity checks
pytest -v tests/test_reconciliation.py

# 3. (Optional) Rebuild the 2-page PDF memo (requires WeasyPrint)
# pip install weasyprint
# python memo/build_memo.py
```

---

## Methodology & Limitations

- **Annualisation & Seasonality:** `9M × 4/3` ignores Q4 audit adjustments, year-end stage-3 ECL reviews, and festive OpEx seasonality.
- **Cross-Peer Basis Differences:** Full IFRS statements (First HoldCo, GTCO, UBA) separate parent-attributable equity/PAT and loan-only impairments; Zenith and Access Q3 press releases report Shareholders' Funds and (for Zenith) Gross Loans only. All nuances are documented in `data/README.md` and `Peer_Spreads` Section E.
- **Linear Stress Simplification:** The FY2027E matrix excludes duration MTM gains/losses on FGN bond books, deposit beta repricing lags, FX translation swings, and balance-sheet growth.
- **Small Sample OLS (n = 5):** R² = 0.908 is a descriptive valuation diagnostic across Tier-1 peers rather than a target-price forecast.

## Disclaimer & Author

Prepared by **Sodiq Kayode Wahab** (Lagos, Nigeria) strictly for independent equity research, quantitative analysis, and portfolio demonstration. Nothing in this repository constitutes investment advice, a price target, or a solicitation to buy or sell any security.

