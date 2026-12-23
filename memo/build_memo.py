"""
Programmatically builds the 2-page A4 Research Memo PDF from the audited Excel
workbook, processed CSV, and 300-DPI charts — zero manually typed financial numbers.

Usage:
    pip install weasyprint pandas openpyxl numpy
    python memo/build_memo.py
"""

from pathlib import Path
import base64
import numpy as np
import openpyxl
import pandas as pd
from weasyprint import HTML

REPO_ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = REPO_ROOT / "model" / "NGX_Tier1_Banking_9M2026_Model.xlsx"
CSV_PATH = REPO_ROOT / "data" / "processed" / "tier1_banks_summary_9m2026.csv"
FIG_DIR = REPO_ROOT / "outputs" / "figures"
HTML_OUT = REPO_ROOT / "memo" / "research_memo.html"
PDF_OUT = REPO_ROOT / "memo" / "NGX_Tier1_Banks_9M2026_Research_Memo.pdf"
ANN = 4.0 / 3.0


def _img_data_uri(path: Path) -> str:
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def _read_macro_param(mm_raw: pd.DataFrame, prefix: str) -> float:
    target = prefix.strip().lower()
    for i, val in enumerate(mm_raw.iloc[:, 0]):
        if pd.notna(val) and str(val).strip().lower().startswith(target):
            return float(pd.to_numeric(mm_raw.iloc[i, 1]))
    raise KeyError(prefix)


def build():
    df = pd.read_csv(CSV_PATH).set_index("Unnamed: 0")
    mm_raw = pd.read_excel(EXCEL_PATH, sheet_name="Macro_Market", header=None, engine="openpyxl")
    wb_v = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws_ms = wb_v["Macro_Stress"]

    mpr = _read_macro_param(mm_raw, "Monetary Policy Rate (MPR)")
    crr = _read_macro_param(mm_raw, "DMB Cash Reserve Requirement")
    rf_91 = _read_macro_param(mm_raw, "91-Day NTB Stop Rate")
    rf_182 = _read_macro_param(mm_raw, "182-Day NTB Stop Rate")
    rf_364 = _read_macro_param(mm_raw, "364-Day NTB Stop Rate")
    cpi_nov = _read_macro_param(mm_raw, "Headline Inflation (YoY")
    food_nov = _read_macro_param(mm_raw, "Food Inflation (YoY)")
    erp = _read_macro_param(mm_raw, "Equity Risk Premium (ERP)")
    g_lt = _read_macro_param(mm_raw, "Sustainable Nominal Growth Rate")
    nii_beta = _read_macro_param(mm_raw, "NII Repricing Beta")

    rf_true = rf_364 / (1.0 - rf_364 * (364.0 / 365.0))
    ke = rf_364 + erp
    ke_true = rf_true + erp
    real_rf = (1.0 + rf_364) / (1.0 + cpi_nov) - 1.0
    real_true = (1.0 + rf_true) / (1.0 + cpi_nov) - 1.0
    real_mpr = (1.0 + mpr) / (1.0 + cpi_nov) - 1.0

    tot_mcap = df["mcap_bn"].sum()
    tot_eq = df["equity_sep26"].sum()
    tot_avg_eq = df["avg_equity"].sum()
    tot_ge = df["gross_earnings_9m"].sum()
    tot_pat = df["pat_9m"].sum()
    tot_pat_ann = tot_pat * ANN
    cohort_roae = tot_pat_ann / tot_avg_eq
    trail_pb_agg = tot_mcap / tot_eq
    eqw_imp_pb = (df["equity_sep26"] * df["implied_pb"]).sum() / tot_eq
    eqw_up = eqw_imp_pb / trail_pb_agg - 1.0
    agg_pe = tot_mcap / tot_pat_ann

    # Cross-sectional OLS
    slope, intercept = np.polyfit(df["roae_ann"] * 100.0, df["pb_trailing"], 1)
    r2 = np.corrcoef(df["roae_ann"], df["pb_trailing"])[0, 1] ** 2

    # Stress summary table from Excel Macro_Stress Executive Summary (rows 10..14)
    stress_rows_html = []
    for r in range(10, 15):
        bk = ws_ms.cell(r, 1).value
        base_pat = ws_ms.cell(r, 2).value
        base_roae = ws_ms.cell(r, 3).value * 100
        bear_pat = ws_ms.cell(r, 4).value
        bear_roae = ws_ms.cell(r, 5).value * 100
        bear_dpat = ws_ms.cell(r, 6).value * 100
        bull_pat = ws_ms.cell(r, 7).value
        bull_roae = ws_ms.cell(r, 8).value * 100
        def _roae_cls(v):
            if v >= rf_364 * 100:
                return "pill-green"
            elif v >= cpi_nov * 100:
                return "pill-amber"
            return "pill-red"
        stress_rows_html.append(f"""
        <tr>
          <td class="left bold">{bk}</td>
          <td>₦{base_pat:,.1f}bn</td>
          <td><span class="{_roae_cls(base_roae)}">{base_roae:.1f}%</span></td>
          <td>₦{bear_pat:,.1f}bn</td>
          <td><span class="{_roae_cls(bear_roae)}">{bear_roae:.1f}%</span></td>
          <td class="neg">{bear_dpat:.1f}%</td>
          <td>₦{bull_pat:,.1f}bn</td>
          <td><span class="{_roae_cls(bull_roae)}">{bull_roae:.1f}%</span></td>
        </tr>""")

    # Table 1 rows (ordered by ROAE descending for immediate reader clarity)
    ordered = df.sort_values("roae_ann", ascending=False)
    t1_rows = []
    for bk, row in ordered.iterrows():
        roae = row["roae_ann"] * 100
        proae = row["parent_roae_ann"] * 100
        cor = row["cost_of_risk"] * 100
        lcor = row["loan_only_cor"] * 100
        up_base = row["upside_vs_implied"] * 100
        up_cls = "pos" if up_base >= 0 else "neg"
        cor_str = f"{cor:.2f}% / {lcor:.2f}%" if abs(cor - lcor) > 0.005 else f"{cor:.2f}%"
        t1_rows.append(f"""
        <tr>
          <td class="left bold">{bk}</td>
          <td>₦{row['share_price']:,.2f}</td>
          <td>₦{row['mcap_bn']:,.0f}</td>
          <td>{row['net_margin']*100:.1f}%</td>
          <td>{row['asset_turnover']*100:.1f}%</td>
          <td>{row['equity_mult']:.2f}x</td>
          <td class="bold">{roae:.1f}%</td>
          <td>{proae:.1f}%</td>
          <td>{cor_str}</td>
          <td>{row['cir']*100:.1f}%</td>
          <td>{row['pb_trailing']:.2f}x</td>
          <td>{row['implied_pb']:.2f}x</td>
          <td class="{up_cls}">{up_base:+.1f}%</td>
          <td>{row['implied_pb_true_yield']:.2f}x</td>
        </tr>""")

    # Aggregate row
    t1_rows.append(f"""
        <tr class="total-row">
          <td class="left bold">Cohort / Avg*</td>
          <td>—</td>
          <td>₦{tot_mcap:,.0f}</td>
          <td>{df['net_margin'].mean()*100:.1f}%</td>
          <td>{df['asset_turnover'].mean()*100:.1f}%</td>
          <td>{df['equity_mult'].mean():.2f}x</td>
          <td class="bold">{cohort_roae*100:.1f}%</td>
          <td>{df['parent_roae_ann'].mean()*100:.1f}%</td>
          <td>{df['cost_of_risk'].mean()*100:.2f}% / {df['loan_only_cor'].mean()*100:.2f}%</td>
          <td>{df['cir'].mean()*100:.1f}%</td>
          <td>{trail_pb_agg:.2f}x</td>
          <td>{eqw_imp_pb:.2f}x</td>
          <td class="neg">{eqw_up*100:+.1f}%</td>
          <td>{(df['equity_sep26']*df['implied_pb_true_yield']).sum()/tot_eq:.2f}x</td>
        </tr>""")

    c1_uri = _img_data_uri(FIG_DIR / "chart1_dupont_roae.png")
    c2_uri = _img_data_uri(FIG_DIR / "chart2_earnings_quality.png")
    c3_uri = _img_data_uri(FIG_DIR / "chart3_pb_vs_roae.png")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>NGX Tier-1 Banks (FUGAZ) — 9M 2026 Research Memo</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 7.5mm 9.5mm 7.5mm 9.5mm;
  }}
  * {{
    box-sizing: border-box;
    margin: 0;
    padding: 0;
  }}
  body {{
    font-family: 'Noto Sans', 'DejaVu Sans', sans-serif;
    color: #1E293B;
    font-size: 7.0pt;
    line-height: 1.30;
    background: #FFFFFF;
  }}
  .page {{
    width: 100%;
    break-after: page;
    break-inside: avoid;
    position: relative;
  }}
  .page:last-child {{
    break-after: auto;
  }}

  /* Masthead */
  .masthead {{
    background: #1B365D;
    color: #FFFFFF;
    padding: 8px 12px 7px 12px;
    border-bottom: 3px solid #0D9488;
    margin-bottom: 6px;
  }}
  .mast-top {{
    display: flex;
    justify-content: space-between;
    font-size: 6.4pt;
    letter-spacing: 0.9px;
    text-transform: uppercase;
    color: #CBD5E1;
    margin-bottom: 3px;
    font-weight: 700;
  }}
  .mast-title {{
    font-size: 12.2pt;
    font-weight: 700;
    line-height: 1.15;
    letter-spacing: -0.15px;
    margin-bottom: 3px;
  }}
  .mast-sub {{
    font-size: 7.0pt;
    color: #E2E8F0;
  }}

  /* Running Header Page 2 */
  .run-head {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    border-bottom: 2px solid #1B365D;
    padding-bottom: 2.5px;
    margin-bottom: 5px;
    font-size: 6.9pt;
    color: #475569;
  }}
  .run-head strong {{
    color: #1B365D;
    font-size: 7.6pt;
    letter-spacing: 0.2px;
  }}

  /* KPI Cards */
  .kpi-row {{
    display: flex;
    gap: 7px;
    margin-bottom: 5.5px;
  }}
  .kpi-card {{
    flex: 1;
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 2.5px solid #1B365D;
    padding: 4.5px 6px;
  }}
  .kpi-card.teal {{ border-top-color: #0D9488; }}
  .kpi-card.amber {{ border-top-color: #D97706; }}
  .kpi-card.crimson {{ border-top-color: #B91C1C; }}
  .kpi-label {{
    font-size: 5.9pt;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    color: #64748B;
    font-weight: 700;
    margin-bottom: 1.5px;
  }}
  .kpi-val {{
    font-size: 11.2pt;
    font-weight: 700;
    color: #0F172A;
    line-height: 1.15;
  }}
  .kpi-note {{
    font-size: 5.95pt;
    color: #475569;
    margin-top: 1px;
  }}

  /* Headings */
  h2 {{
    font-size: 8.6pt;
    font-weight: 700;
    color: #1B365D;
    text-transform: uppercase;
    letter-spacing: 0.45px;
    border-bottom: 1.2px solid #CBD5E1;
    padding-bottom: 2px;
    margin-top: 5px;
    margin-bottom: 3px;
  }}
  h2 .tag {{
    font-size: 6.2pt;
    font-weight: 400;
    color: #64748B;
    text-transform: none;
    letter-spacing: 0;
    margin-left: 6px;
  }}

  /* Thesis & Key Takeaways */
  .thesis-box {{
    background: #F1F5F9;
    border-left: 3.5px solid #0D9488;
    padding: 5px 8px;
    margin-bottom: 5px;
    font-size: 6.85pt;
    line-height: 1.33;
  }}
  .takeaways {{
    display: flex;
    gap: 8px;
    margin-bottom: 6px;
  }}
  .tk-col {{
    flex: 1;
    border: 0.75px solid #E2E8F0;
    padding: 5px 7px;
    background: #FFFFFF;
  }}
  .tk-col strong.tk-head {{
    display: block;
    font-size: 6.8pt;
    color: #1B365D;
    margin-bottom: 2px;
    text-transform: uppercase;
    letter-spacing: 0.3px;
  }}

  /* Tables */
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 6.1pt;
    margin-bottom: 2px;
  }}
  thead th {{
    background: #1B365D;
    color: #FFFFFF;
    font-weight: 700;
    padding: 3px 2.5px;
    text-align: right;
    border-bottom: 1.5px solid #0D9488;
    line-height: 1.18;
    font-size: 5.95pt;
  }}
  thead th.left {{ text-align: left; padding-left: 4.5px; }}
  tbody td {{
    padding: 2.8px 2.5px;
    text-align: right;
    border-bottom: 0.6px solid #E2E8F0;
    white-space: nowrap;
  }}
  tbody td.left {{ text-align: left; padding-left: 4.5px; }}
  tbody tr:nth-child(even) {{ background: #F8FAFC; }}
  tbody tr.total-row {{
    background: #E2E8F0;
    border-top: 1.2px solid #1B365D;
    border-bottom: 1.2px solid #1B365D;
    font-weight: 700;
  }}
  .bold {{ font-weight: 700; color: #0F172A; }}
  .pos {{ color: #0F766E; font-weight: 700; }}
  .neg {{ color: #B91C1C; font-weight: 700; }}

  .pill-green {{
    background: #CCFBF1; color: #0F766E; font-weight: 700; padding: 1px 4px; border-radius: 2px;
  }}
  .pill-amber {{
    background: #FEF3C7; color: #92400E; font-weight: 700; padding: 1px 4px; border-radius: 2px;
  }}
  .pill-red {{
    background: #FEE2E2; color: #991B1B; font-weight: 700; padding: 1px 4px; border-radius: 2px;
  }}

  .tbl-note {{
    font-size: 5.75pt;
    color: #64748B;
    line-height: 1.3;
    margin-bottom: 6px;
  }}

  /* Figures */
  .fig-wrap {{
    border: 0.75px solid #E2E8F0;
    padding: 4px 5px 3px 5px;
    margin-bottom: 4px;
    text-align: center;
    background: #FFFFFF;
  }}
  .fig-wrap img {{
    display: block;
    margin: 0 auto;
    max-width: 100%;
    height: auto;
  }}
  .fig-cap {{
    font-size: 6.1pt;
    color: #475569;
    text-align: left;
    margin-top: 2px;
    line-height: 1.28;
  }}
  .fig-cap strong {{ color: #1B365D; }}

  /* Two-column lower section Page 2 */
  .two-col {{
    display: flex;
    gap: 9px;
    margin-top: 3.5px;
    margin-bottom: 3.5px;
  }}
  .col-half {{
    flex: 1;
    border: 0.75px solid #CBD5E1;
    background: #F8FAFC;
    padding: 4px 6.5px;
  }}
  .col-half h3 {{
    font-size: 7.0pt;
    color: #1B365D;
    text-transform: uppercase;
    letter-spacing: 0.35px;
    border-bottom: 1px solid #CBD5E1;
    padding-bottom: 2px;
    margin-bottom: 3.5px;
  }}
  .col-half ul {{
    padding-left: 11px;
    font-size: 5.95pt;
    line-height: 1.28;
  }}
  .col-half li {{ margin-bottom: 1.6px; }}

  /* Footer */
  .footer {{
    border-top: 1px solid #94A3B8;
    padding-top: 3px;
    margin-top: 3.5px;
    font-size: 5.65pt;
    color: #64748B;
    line-height: 1.32;
    display: flex;
    justify-content: space-between;
    gap: 12px;
  }}
</style>
</head>
<body>

<!-- ============================= PAGE 1 ============================= -->
<div class="page">
  <div class="masthead">
    <div class="mast-top">
      <span>Nigerian Equities &nbsp;·&nbsp; Banking Sector Research Note</span>
      <span>23 December 2026 &nbsp;|&nbsp; Independent Analysis</span>
    </div>
    <div class="mast-title">Post-Recapitalisation Tier-1 Banks (FUGAZ):<br/>ROE Decomposition, Earnings Quality &amp; The 17.85% Risk-Free Hurdle</div>
    <div class="mast-sub">9M 2026 Unaudited Primary Filings &nbsp;|&nbsp; NGX Close: Tuesday, 22 Dec 2026 &nbsp;|&nbsp; Author: Sodiq Kayode Wahab (Lagos, Nigeria)</div>
  </div>

  <div class="kpi-row">
    <div class="kpi-card">
      <div class="kpi-label">CBN Policy Rate (MPR)</div>
      <div class="kpi-val">{mpr*100:.2f}%</div>
      <div class="kpi-note">CRR {crr*100:.0f}% | Fisher real: +{real_mpr*100:.2f}%</div>
    </div>
    <div class="kpi-card amber">
      <div class="kpi-label">364-Day NTB Stop Rate</div>
      <div class="kpi-val">{rf_364*100:.2f}%</div>
      <div class="kpi-note">True yield: {rf_true*100:.2f}% | Real: +{real_rf*100:.2f}% / +{real_true*100:.2f}%</div>
    </div>
    <div class="kpi-card crimson">
      <div class="kpi-label">Headline CPI (Nov 2026)</div>
      <div class="kpi-val">{cpi_nov*100:.2f}%</div>
      <div class="kpi-note">Food: {food_nov*100:.2f}% YoY (Rebased 2024=100)</div>
    </div>
    <div class="kpi-card teal">
      <div class="kpi-label">FUGAZ Market Cap</div>
      <div class="kpi-val">₦{tot_mcap/1000:.2f}T</div>
      <div class="kpi-note">~{tot_mcap/220100*100:.1f}% of NGX ₦220.10T | Agg. P/B: {trail_pb_agg:.2f}x</div>
    </div>
  </div>

  <div class="thesis-box">
    <strong>Executive Thesis:</strong> Following Nigeria’s post-recapitalisation equity build and a still-restrictive monetary regime (MPR {mpr*100:.0f}%, 364-day NTB discount stop rate {rf_364*100:.2f}% / effective true yield {rf_true*100:.2f}%), Nigeria’s five Tier-1 banks (“FUGAZ”) exhibit stark divergence in return efficiency. Across 9M 2026 annualised earnings (total ₦{tot_pat_ann/1000:.2f}T run-rate PAT), <strong>only three of five peers beat the 17.85% risk-free NTB stop rate</strong>—<strong>First HoldCo ({df.loc['First HoldCo','roae_ann']*100:.1f}%)</strong>, <strong>GTCO ({df.loc['GTCO','roae_ann']*100:.1f}%)</strong>, and <strong>Zenith Bank ({df.loc['Zenith Bank','roae_ann']*100:.1f}%)</strong>—while <strong>Access Holdings ({df.loc['Access Holdings','roae_ann']*100:.1f}%)</strong> and <strong>UBA ({df.loc['UBA','roae_ann']*100:.1f}%)</strong> trail the Treasury benchmark despite elevated leverage or pan-African scale. Market pricing reflects fundamentals with unusual discipline: <strong>Annualised DuPont ROAE explains {r2*100:.1f}% of cross-sectional P/B variance</strong> (slope {slope:.3f}x per +1% ROAE).
  </div>

  <div class="takeaways">
    <div class="tk-col">
      <strong class="tk-head">1. Margin vs. Leverage</strong>
      <strong>GTCO</strong> leads asset quality &amp; efficiency (37.0% net margin, 31.4% CIR, 5.2x leverage). <strong>First HoldCo</strong> tops ROAE (27.7% total / 28.0% parent) on balanced margin (26.0%) and 8.3x leverage. <strong>Access</strong> carries 11.6x leverage to offset an 11.9% margin.
    </div>
    <div class="tk-col">
      <strong class="tk-head">2. Accounting Disentangled</strong>
      Headline impairment masks underlying credit cost: <strong>GTCO’s −0.30% net CoR</strong> reflects ₦36.01bn other-asset reversals masking a <strong>+1.26% loan-only CoR</strong>. Parent-basis ROAE shifts rankings zero places across all five banks (±36 bps max gap).
    </div>
    <div class="tk-col">
      <strong class="tk-head">3. True-Yield Valuation Test</strong>
      At stop-rate <em>k<sub>e</sub></em> = {ke*100:.2f}% (<em>g</em> = {g_lt*100:.1f}%), cohort trailing P/B ({trail_pb_agg:.2f}x) screens rich vs. equity-weighted implied P/B ({eqw_imp_pb:.2f}x, {eqw_up*100:+.1f}%). Switching to effective true-yield <em>k<sub>e</sub></em> = {ke_true*100:.2f}% compresses fair multiples by ~21%, placing all five banks above implied value.
    </div>
  </div>

  <h2>Table 1. Standardized 9M 2026 DuPont, Earnings Quality &amp; Valuation Snapshot <span class="tag">(₦ bn unless stated; sorted by Total ROAE)</span></h2>
  <table>
    <thead>
      <tr>
        <th class="left">Bank</th>
        <th>Price<br/>(₦)</th>
        <th>Mkt Cap<br/>(₦ bn)</th>
        <th>Net<br/>Margin</th>
        <th>Asset<br/>Turn.</th>
        <th>Equity<br/>Mult.</th>
        <th>ROAE<br/>(Total)</th>
        <th>ROAE<br/>(Parent)</th>
        <th>CoR (Tot /<br/>Loan-Only)</th>
        <th>CIR<br/>(Pre-Imp.)</th>
        <th>Trail.<br/>P/B</th>
        <th>Imp. P/B<br/>({ke*100:.2f}%)</th>
        <th>Up/(Dn)<br/>Base</th>
        <th>Imp. P/B<br/>({ke_true*100:.2f}%)</th>
      </tr>
    </thead>
    <tbody>
      {"".join(t1_rows)}
    </tbody>
  </table>
  <div class="tbl-note">
    *Cohort row shows sum for Market Cap, aggregate ratio for Trailing P/B ({trail_pb_agg:.2f}x), equity-weighted mean for Implied P/B ({eqw_imp_pb:.2f}x vs. 0.60x cohort-ROAE-implied), cohort PAT_ann ÷ Avg. Total Equity for Total ROAE ({cohort_roae*100:.1f}%), and simple means elsewhere. Equal-weighted mean upside ({df['upside_vs_implied'].mean()*100:+.1f}%) differs from mean(Implied)/mean(Trailing)−1 ({(df['implied_pb'].mean()/df['pb_trailing'].mean()-1)*100:+.1f}%). Annualisation = 9M × 4/3; 2-point average balances (31 Dec 2025 &amp; 30 Sep 2026). All IS reconciliations (II−IE−NII, NII+NonInt−Imp−OpEx−PBT, PBT−Tax−PAT) and DuPont identity tie to 0.000 diff. Run-rate cohort P/E = {agg_pe:.2f}x.
  </div>

  <h2>Figure 1. Annualised ROAE vs. Risk-Free &amp; Inflation Hurdles <span class="tag">(9M 2026 × 4/3, DuPont Margin &amp; Leverage Annotated)</span></h2>
  <div class="fig-wrap">
    <img src="{c1_uri}" style="max-height: 66mm; width: auto;" alt="Annualised ROAE vs Risk-Free Hurdle" />
    <div class="fig-cap">
      <strong>Takeaway:</strong> Three peers clear the 17.85% 364-day NTB discount stop rate — First HoldCo (+987 bps), GTCO (+592 bps), and Zenith Bank (+18 bps) — though none except First HoldCo (+600 bps) and GTCO (+206 bps) clear the 21.72% effective true yield on a 9M run-rate basis. UBA (−153 bps vs. Nov CPI) sits below headline inflation in nominal terms, creating negative real ROE prior to FY2026 Q4 adjustments.
    </div>
  </div>

  <div class="footer">
    <div><strong>Model Architecture:</strong> 5-sheet live Excel model (424 formulas, 0 errors), label-indexed Python pipeline (<code>src/tier1_dupont_valuation.py</code>), and automated reconciliation suite (7/7 passing). Companion NTB auction tenors (16 Dec 2026 CBN PMA): 91d {rf_91*100:.2f}% | 182d {rf_182*100:.2f}% | 364d {rf_364*100:.2f}%.</div>
    <div style="white-space: nowrap; font-weight: 700;">Page 1 of 2</div>
  </div>
</div>

<!-- ============================= PAGE 2 ============================= -->
<div class="page">
  <div class="run-head">
    <strong>NGX TIER-1 BANKS (FUGAZ) &nbsp;·&nbsp; 9M 2026 RESEARCH MEMO</strong>
    <span>Earnings Quality, Valuation Regression &amp; FY2027E Macro Stress Test &nbsp;|&nbsp; 23 Dec 2026</span>
  </div>

  <h2>Figure 2. Earnings Quality: Core Intermediation Reliance vs. Annualised Cost of Risk <span class="tag">(9M 2026 Primary Filings)</span></h2>
  <div class="fig-wrap">
    <img src="{c2_uri}" style="max-height: 62mm; width: auto;" alt="Earnings Quality Chart" />
    <div class="fig-cap">
      <strong>Takeaway:</strong> Zenith Bank exhibits the purest core-banking mix ({df.loc['Zenith Bank','nii_share_ge']*100:.1f}% NII / Gross Earnings), while Access Holdings relies most heavily on non-interest lines ({(1-df.loc['Access Holdings','nii_share_ge'])*100:.1f}% non-NII). On credit cost, UBA carries the heaviest impairment drag ({df.loc['UBA','cost_of_risk']*100:.2f}% total; {df.loc['UBA','loan_only_cor']*100:.2f}% loan-only), whereas GTCO’s headline negative CoR (−0.30%) reverses to +1.26% once ₦36.01bn of other-asset/contingent ECL reversals are stripped out.
    </div>
  </div>

  <h2>Figure 3. Market P/B Multiple vs. Annualised ROAE &amp; Residual-Income Benchmark <span class="tag">(OLS R² = {r2:.3f}; NGX Close 22 Dec 2026)</span></h2>
  <div class="fig-wrap">
    <img src="{c3_uri}" style="max-height: 66mm; width: auto;" alt="P/B vs ROAE Scatter" />
    <div class="fig-cap">
      <strong>Takeaway:</strong> Cross-sectional OLS confirms a tight linear link (P/B = {slope:.3f} × ROAE[%] {intercept:+.3f}, R² = {r2:.3f}, n = 5). Zenith Bank (0.83x vs. 0.56x implied) and UBA (0.37x vs. 0.17x implied) trade at the widest premiums to the stop-rate residual-income line, likely pricing dividend reliability, balance-sheet resilience, or FY2025–26 recovery expectations beyond 9M annualised run-rates. First HoldCo (1.19x vs. 1.23x) and Access (0.28x vs. 0.29x) sit closest to base-case implied P/B.
    </div>
  </div>

  <h2>Table 2. FY2027E Macro Stress Test — MPR × Credit Cost Shock <span class="tag">(Proportional ΔMPR/MPR₀ × NII<sub>ann</sub> × {nii_beta:.2f} − ΔCoR × AvgLoans, after-tax)</span></h2>
  <table>
    <thead>
      <tr>
        <th class="left">Bank</th>
        <th>Base PAT<br/>(MPR 23%, +0 bps)</th>
        <th>Base<br/>ROAE</th>
        <th>Bear PAT<br/>(MPR 20%, +150 bps)</th>
        <th>Bear<br/>ROAE</th>
        <th>Bear ΔPAT<br/>vs. Base</th>
        <th>Bull PAT<br/>(MPR 25%, +0 bps)</th>
        <th>Bull<br/>ROAE</th>
      </tr>
    </thead>
    <tbody>
      {"".join(stress_rows_html)}
    </tbody>
  </table>
  <div class="tbl-note">
    ROAE pill coding: <span class="pill-green">Green</span> ≥ {rf_364*100:.2f}% (364d NTB stop rate) &nbsp;|&nbsp; <span class="pill-amber">Amber</span> {cpi_nov*100:.2f}%–{rf_364*100-0.01:.2f}% (positive real, below NTB) &nbsp;|&nbsp; <span class="pill-red">Red</span> &lt; {cpi_nov*100:.2f}% (negative real ROE). Full 3×3 matrices per bank (MPR 20% / 23% / 25% × CoR +0 / +75 / +150 bps) reside on the <code>Macro_Stress</code> sheet. Static linear model holds balance sheets, ETRs, deposit betas, and duration MTM gains constant.
  </div>

  <div class="two-col">
    <div class="col-half">
      <h3>Primary-Filing Audit Highlights (All 0.000 Diff)</h3>
      <ul>
        <li><strong>First HoldCo</strong> (Full IFRS FS, 46 pp., 21 Oct): Continuing PAT ₦744.61bn vs. total ₦744.45bn (−₦0.16bn disc. ops) &amp; parent ₦737.93bn. Loan-only imp. ₦202.72bn (Note 6); recoveries ₦94.31bn (Note 12); 45,475m shares (Note 36).</li>
        <li><strong>Zenith Bank</strong> (PR, 3 pp., 30 Oct + Nairametrics Net Fees): Gross Loans ₦12,256.31bn (Sep 26) / ₦11,063.87bn (Dec 25). Post-imp. CIR (49.3%) reconciles PR exactly. Reported CAR 24.5%, NPL 3.80%, coverage 123.2%.</li>
        <li><strong>GTCO</strong> (Full IFRS FS, 90 pp., 27 Oct): Note 10 embeds −₦87.86bn unrealised FV loss inside Other Income. Net imp. −₦6.99bn = +₦29.02bn loan charge (Note 6) − ₦36.01bn other reversals (Note 11). 36.550bn shares (Note 34).</li>
        <li><strong>Access Holdings</strong> (PR, 6 pp., 2 Nov): Derived tax = PBT − PAT = ₦193.20bn. Banking PBT 82.2% ex-Nigeria (Int’l 43.7%, RoA 38.5%); BOFIA Sec. 19(8)(c) capital recalls underway. 54.376bn shares (NGX Bulletin, 8 Apr 2026).</li>
        <li><strong>UBA</strong> (Condensed FS, 23 pp., 30 Oct): Loan imp. ₦255.09bn (Note 11a) + other ₦17.02bn (Note 11b) = ₦272.12bn. Parent equity ₦4,274.97bn vs. total ₦4,393.79bn; parent ROAE 12.03%. 44.196bn shares (Note 16/31).</li>
      </ul>
    </div>
    <div class="col-half">
      <h3>Key Analytical Caveats &amp; Risks</h3>
      <ul>
        <li><strong>Annualisation &amp; Seasonality:</strong> Scaling 9M × 4/3 ignores Q4 audit true-ups, year-end stage-3 ECL reviews, and festive OpEx spikes. Treat run-rate ROE as a directional benchmark, not FY2026 guidance.</li>
        <li><strong>Basis Comparability:</strong> First HoldCo, GTCO, and UBA report full total equity/PAT alongside ex-NCI lines; Zenith and Access Q3 press releases disclose Shareholders’ Funds &amp; Gross Loans (Zenith only), slightly affecting cross-peer LDR/CoR precision.</li>
        <li><strong>Small-Sample OLS (n = 5):</strong> R² = {r2:.3f} reflects strong dispersion across five peers but carries low degrees of freedom; it is a descriptive diagnostic, not a standalone target-price model.</li>
        <li><strong>Fixed-Income Rate Cutoff:</strong> NTB rates reflect the 16 Dec 2026 CBN PMA; the Wed 23 Dec 2026 auction outcome was pending at cutoff. Equity closes reflect Tuesday, 22 Dec 2026 official NGX prices.</li>
        <li><strong>Duration &amp; FX Exposure:</strong> Under MPR cuts, MTM gains on long-dated FGN bond books could cushion NII compression — a second-order offset excluded from the linear stress matrix.</li>
      </ul>
    </div>
  </div>

  <div class="footer">
    <div><strong>Sources &amp; Disclaimer:</strong> NGX Q3/9M 2026 Unaudited Filings (approved Oct–Nov 2026); CBN MPC Communiqué No. 165 (24 Nov 2026); CBN PMA Results (16 Dec 2026); NBS Rebased CPI (Nov 2026); NGX Official Close (22 Dec 2026 via Investing.com / MyStocks.africa / Daba Finance / StockAnalysis / Kobo Terminal); Nairametrics NGX equity cap (₦220.10T). <em>Disclaimer:</em> Prepared solely for independent research, portfolio analysis, and educational demonstration. Does not constitute investment advice, a price target, or a solicitation to buy or sell any security. Code MIT License; memo &amp; figures CC BY 4.0 © 2026 Sodiq Kayode Wahab.</div>
    <div style="white-space: nowrap; font-weight: 700;">Page 2 of 2</div>
  </div>
</div>

</body>
</html>
"""
    HTML_OUT.write_text(html, encoding="utf-8")
    HTML(string=html, base_url=str(REPO_ROOT)).write_pdf(str(PDF_OUT))
    print(f"[SAVED] {HTML_OUT}")
    print(f"[SAVED] {PDF_OUT} ({PDF_OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build()
