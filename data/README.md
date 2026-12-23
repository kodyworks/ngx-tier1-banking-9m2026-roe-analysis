# Data Provenance & Dictionary

This repository intentionally **does not redistribute third-party copyrighted filing PDFs**.
All raw inputs extracted from public statutory filings, central bank publications, and market-data
feeds are stored transparently inside `model/NGX_Tier1_Banking_9M2026_Model.xlsx` (`Peer_Spreads`
and `Macro_Market` sheets), with the full 52-column processed output exported to
`data/processed/tier1_banks_summary_9m2026.csv`.

## 1. Primary Filing Sources (9M / Q3 2026 Unaudited Results)

| Bank (NGX Ticker) | Filing Reference | Basis / Units | Share Count Source | Key Extraction & Audit Notes |
| --- | --- | --- | --- | --- |
| **First HoldCo** (`FIRSTHOLDCO`) | `FIRST_HOLDCO_PLC-_QUARTER_3_-_FINANCIAL_STATEMENT_FOR_2026.pdf` (46 pp., approved 21 Oct 2026) | Full IFRS FS (₦ millions) | 45,475,028,000 (Note 36) | Continuing PAT ₦744.612bn vs. total PAT ₦744.450bn (−₦0.162bn disc. ops) & parent PAT ₦737.925bn. Loan-only imp. ₦202.716bn (Note 6) vs. total ₦207.096bn. Recoveries: ₦94.31bn (Note 12). |
| **Zenith Bank** (`ZENITHBANK`) | `zenith-bank-group-q3-2026-press-release.pdf` (3 pp., 30 Oct 2026) + Nairametrics Net Fees (30 Oct 2026) | Press Release (₦ millions) | 41.07bn (FY25 AR / Kobo Terminal) | Discloses Gross Loans only: ₦12,256.313bn (Sep 2026) / ₦11,063.866bn (Dec 2025). Post-impairment CIR (49.3%) reconciles PR exactly. Reported CAR 24.5%, NPL 3.80%, coverage 123.2%. |
| **GTCO** (`GTCO`) | `48178_GUARANTY_TRUST_HOLDING_COMPANY_PLC-_QUARTER_3_-_FINANCIAL_STATEMENT_FOR_2026...pdf` (90 pp., 27 Oct 2026) | Full IFRS FS (₦ thousands) | 36,550,230,000 (Note 34; ₦18,275.1m / ₦0.50) | Interest income = ₦1,250.573bn EIM + ₦41.309bn FVTPL (Note 4). Note 10 embeds −₦87.856bn unrealised FV loss inside Other Income. Net imp. −₦6.986bn = +₦29.024bn loan charge (Note 6) − ₦36.010bn other-asset reversal (Note 11). |
| **Access Holdings** (`ACCESSCORP`) | `Access_Holdings_Plc_Nine_Months_2026_Group_Unaudited_Results_Press_Release_.pdf` (6 pp., 2 Nov 2026) | Press Release (₦ millions) | 54,375,796,458 (NGX Bulletin, 8 Apr 2026) | Tax derived as PBT − PAT = ₦193.196bn (PR discloses PBT & PAT). Banking PBT 82.2% ex-Nigeria (Int'l 43.7%, RoA 38.5%). BOFIA Sec. 19(8)(c) capital recalls underway. |
| **UBA** (`UBA`) | `48424_UNITED_BANK_FOR_AFRICA_PLC-_QUARTER_3_-_FINANCIAL_STATEMENT_FOR_2026...pdf` (23 pp., 30 Oct 2026) | Condensed FS (₦ millions) | 44,196,000,000 (Note 16/31) | Loan-only imp. ₦255.092bn (Note 11a) + other ₦17.024bn (Note 11b) = ₦272.116bn. Total equity ₦4,393.789bn vs. parent ₦4,274.966bn; parent PAT ₦378.682bn (parent ROAE 12.03%). |

To retrieve the primary PDFs locally, search the Nigerian Exchange (NGX) Issuer Filings Portal (`ngxgroup.com`) or each bank's Investor Relations website for Q3 / Nine Months 2026 unaudited financial statements. Place downloaded PDFs inside `data/raw/` (excluded from Git via `.gitignore`).

## 2. Macroeconomic & Market-Data Snapshot

| Indicator | Value | Effective Date | Source |
| --- | --- | --- | --- |
| Monetary Policy Rate (MPR) | 23.00% | 24 Nov 2026 | CBN MPC Communiqué No. 165 (308th meeting) |
| DMB Cash Reserve Requirement (CRR) | 45.00% | 24 Nov 2026 | CBN MPC Communiqué No. 165 |
| 91d / 182d / 364d NTB Stop Rates (Discount) | 16.49% / 16.66% / 17.85% | 16 Dec 2026 | CBN Primary Market Auction (Wed 23 Dec auction pending at cutoff) |
| 364d NTB Effective True Yield | 21.72% | Derived | Money-market conversion: `d / (1 - d × 364/365)` |
| Headline / Food / Core CPI (YoY, Rebased) | 13.92% / 17.94% / 11.49% | Nov 2026 | NBS / CBN CPI |
| Equity Prices & Market Caps | Official Close | 22 Dec 2026 | NGX close via Investing.com, MyStocks.africa, Daba Finance, StockAnalysis & Kobo Terminal |
| Total NGX Equities Market Cap | ₦220.10 trillion | 22 Dec 2026 | Nairametrics daily market recap (up from ₦219.87T on 21 Dec 2026) |

## 3. Valuation & Stress Assumptions (`Macro_Market` Section B)

- **Equity Risk Premium (ERP):** 6.50% (editable in workbook).
- **Cost of Equity (`ke`):** 24.35% (stop-rate base: 17.85% + 6.50%) | 28.22% (true-yield sensitivity: 21.72% + 6.50%).
- **Sustainable Nominal Growth (`g`):** 10.0% (~4% real GDP + ~6% long-run inflation proxy).
- **NII Repricing Beta to Proportional `ΔMPR/MPR₀`:** 0.35x over 12 months.
- **Annualisation Factor:** `4/3` (`1.3333x`, scaling 9M flows to 12-month run-rate).

## 4. Processed CSV Schema (`data/processed/tier1_banks_summary_9m2026.csv`)

5 rows (one per FUGAZ bank) × 52 columns (index + 51 numeric metrics):

- **Income Statement (9M 2026, ₦ bn):** `gross_earnings_9m`, `int_income_9m`, `int_expense_9m`, `nii_9m`, `net_fees_9m`, `non_int_9m`, `impairment_9m`, `opex_9m`, `pbt_9m`, `tax_9m`, `pat_9m`.
- **Balance Sheet (30 Sep 2026 & 31 Dec 2025, ₦ bn):** `assets_*`, `deposits_*`, `loans_*`, `equity_*`, plus 2-point simple means `avg_assets`, `avg_loans`, `avg_equity`.
- **Market Data (22 Dec 2026):** `share_price` (₦), `shares_bn`, `mcap_bn` (₦ bn).
- **DuPont & Profitability:** `net_margin`, `asset_turnover`, `equity_mult`, `roae_ann`, `roaa_ann`, `spread_vs_ntb`.
- **Quality & Efficiency:** `cost_of_risk`, `loan_only_imp_9m`, `loan_only_cor`, `nii_share_ge`, `cir` (pre-impairment), `cir_post_imp`, `cir_proxy`, `eq_to_assets`, `ldr`, `eff_tax_rate`.
- **Parent-Basis Audit (Ex-NCI):** `parent_pat_9m`, `parent_equity_sep26`, `parent_equity_dec25`, `parent_roae_ann`.
- **Valuation & True-Yield Sensitivity:** `pb_trailing`, `pe_ann`, `implied_pb`, `upside_vs_implied`, `implied_pb_true_yield`, `upside_vs_implied_true_yield`.

All monetary values are in **₦ billions** unless stated; ratios and margins are stored as **unscaled decimals** (e.g., `0.2772` = `27.72%`).
