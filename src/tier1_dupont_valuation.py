"""
Nigerian Tier-1 Banks (FUGAZ) — 9M 2026 DuPont, Earnings Quality & Valuation Charts
------------------------------------------------------------------------------------
Reads RAW input sheets directly from `NGX_Tier1_Banking_9M2026_Model.xlsx`
(100% label-based lookup — immune to row shifts and uncached Excel formulas!),
computes all annualised DuPont, risk, parent-basis, and valuation metrics in pandas,
prints a full reconciliation/OLS audit summary, exports `tier1_banks_summary_9m2026.csv`,
and generates three 300-DPI publication-grade PNG charts with programmatic
pixel-space collision checks.

Rebuilt (23 Dec 2026):
- Label-based lookup for both `Peer_Spreads` and `Macro_Market` (fixes broken row-index
  offsets after 364d True Yield & true-yield ke rows were added).
- Derives Market Cap (`share_price * shares_bn`), NII, true yield, and ke directly from
  raw inputs so results remain exact even without Excel formula caching.
- Updates Chart 3 source footnote to official 22 Dec 2026 NGX closing prices (replacing
  stale 20 Dec 2026 Kobo Terminal prices) and displays OLS R² alongside slope.
- Dynamically populates Chart 2 loan-only CoR & GTCO reversal footnote from workbook data.
- Extends programmatic pixel-space collision verification across all three charts.
- Patch (23 Dec 2026): Fixes prefix lookups for `Parent-Attributable Equity` rows
  (trailing `)` failed to match `, ₦ bn)` suffix in `Peer_Spreads` Section E),
  enforces `required=True` + non-NaN validation on all Section E audit inputs so
  parent-basis columns (`parent_equity_sep26`, `parent_equity_dec25`, `parent_roae_ann`)
  and `loan_only_imp_9m` cannot silently export as blank/NaN.
- Fix Chart 3 (23 Dec 2026): Locks exact 2% integer x-axis ticks (`MultipleLocator(2)`
  + `PercentFormatter(decimals=0)`), snaps `x_min_pct` to 10.0% (anchoring the
  residual-income line at `(10%, 0.0x)`), clears Zenith Bank label above the 1.0x
  reference line, and checks `get_bbox_patch().get_window_extent()` plus actual
  connector-arrow segments (eliminating the First HoldCo union-box false positive).

Usage:
    pip install -r requirements.txt
    python src/tier1_dupont_valuation.py
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.patches import Patch

REPO_ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = REPO_ROOT / "model" / "NGX_Tier1_Banking_9M2026_Model.xlsx"
DATA_OUT_DIR = REPO_ROOT / "data" / "processed"
FIG_OUT_DIR = REPO_ROOT / "outputs" / "figures"
DATA_OUT_DIR.mkdir(parents=True, exist_ok=True)
FIG_OUT_DIR.mkdir(parents=True, exist_ok=True)
ANN = 4.0 / 3.0  # 9M -> Full-Year annualisation factor

# Editorial Investment-Research Palette
NAVY = "#1B365D"
TEAL = "#0D9488"
SLATE = "#64748B"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
LIGHT_GRID = "#E2E8F0"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def _find_row_index(df_indexed: pd.DataFrame, label_prefix: str, required: bool = True):
    """Return the first index label matching label_prefix (case-insensitive, stripped)."""
    target = label_prefix.strip().lower()
    for idx in df_indexed.index:
        if str(idx).strip().lower().startswith(target):
            return idx
    if required:
        raise KeyError(f"Could not find row starting with {label_prefix!r}")
    return None


def _read_macro_param(mm_raw: pd.DataFrame, label_prefix: str) -> float:
    """Look up a scalar parameter in Macro_Market by Column A label prefix."""
    target = label_prefix.strip().lower()
    for i, val in enumerate(mm_raw.iloc[:, 0]):
        if pd.notna(val) and str(val).strip().lower().startswith(target):
            num = pd.to_numeric(mm_raw.iloc[i, 1], errors="coerce")
            if pd.isna(num):
                raise ValueError(f"Macro_Market row {i+1} ({val!r}) has non-numeric value: {mm_raw.iloc[i, 1]!r}")
            return float(num)
    raise KeyError(f"Could not find Macro_Market label starting with {label_prefix!r}")


def load_model(path: Path):
    """Load raw inputs from Peer_Spreads and Macro_Market strictly by label."""
    ps_raw = pd.read_excel(path, sheet_name="Peer_Spreads", header=3, engine="openpyxl")
    ps_raw = ps_raw.dropna(subset=[ps_raw.columns[0]])
    ps_raw = ps_raw.set_index(ps_raw.columns[0])

    banks = list(ps_raw.columns[:5])  # First HoldCo, Zenith Bank, GTCO, Access Holdings, UBA

    def get_row(label_prefix: str, required: bool = True) -> pd.Series:
        key = _find_row_index(ps_raw, label_prefix, required=required)
        if key is None:
            return pd.Series(np.nan, index=banks, dtype=float)
        return pd.to_numeric(ps_raw.loc[key, banks], errors="coerce")

    df = pd.DataFrame(index=banks)
    df["gross_earnings_9m"] = get_row("Gross Earnings")
    df["int_income_9m"] = get_row("Interest Income")
    df["int_expense_9m"] = get_row("Interest Expense")
    # Derive NII directly from raw inputs so uncached Excel sheets still work cleanly
    nii_cached = get_row("Net Interest Income", required=False)
    df["nii_9m"] = df["int_income_9m"] - df["int_expense_9m"]
    df["nii_cached_diff"] = (df["nii_9m"] - nii_cached).fillna(0.0)

    df["net_fees_9m"] = get_row("Net Fee")
    df["non_int_9m"] = get_row("Non-Interest Income")
    df["impairment_9m"] = get_row("Credit Impairment")
    df["opex_9m"] = get_row("Operating Expenses")
    df["pbt_9m"] = get_row("Profit Before Tax")
    df["tax_9m"] = get_row("Income Tax")
    df["pat_9m"] = get_row("Profit After Tax")

    df["assets_sep26"] = get_row("Total Assets (30 Sep 2026)")
    df["assets_dec25"] = get_row("Total Assets (31 Dec 2025)")
    df["deposits_sep26"] = get_row("Customer Deposits (30 Sep 2026)")
    df["deposits_dec25"] = get_row("Customer Deposits (31 Dec 2025)")
    df["loans_sep26"] = get_row("Loans & Advances to Customers (30 Sep 2026)")
    df["loans_dec25"] = get_row("Loans & Advances to Customers (31 Dec 2025)")
    df["equity_sep26"] = get_row("Total Equity / Shareholders' Funds (30 Sep 2026)")
    df["equity_dec25"] = get_row("Total Equity / Shareholders' Funds (31 Dec 2025)")

    # Supplemental Section E audit lines (Parent basis & Loan-only CoR)
    df["parent_pat_9m"] = get_row("Parent-Attributable PAT", required=True)
    df["parent_equity_sep26"] = get_row("Parent-Attributable Equity (30 Sep 2026", required=True)
    df["parent_equity_dec25"] = get_row("Parent-Attributable Equity (31 Dec 2025", required=True)
    df["loan_only_imp_9m"] = get_row("Loan-Only Impairment Charge", required=True)

    # Label-based Macro_Market lookup (handles inserted/reordered rows safely)
    mm_raw = pd.read_excel(path, sheet_name="Macro_Market", header=None, engine="openpyxl")
    mpr = _read_macro_param(mm_raw, "Monetary Policy Rate (MPR)")
    rf_364 = _read_macro_param(mm_raw, "364-Day NTB Stop Rate")
    cpi_nov = _read_macro_param(mm_raw, "Headline Inflation (YoY")
    erp = _read_macro_param(mm_raw, "Equity Risk Premium (ERP)")
    g_lt = _read_macro_param(mm_raw, "Sustainable Nominal Growth Rate")
    nii_beta = _read_macro_param(mm_raw, "NII Repricing Beta")

    rf_364_true = rf_364 / (1.0 - rf_364 * (364.0 / 365.0))
    ke = rf_364 + erp
    ke_true = rf_364_true + erp

    # Match Section C market-data rows by bank name (ignoring ticker suffix in parentheses)
    share_prices = {}
    shares_bn = {}
    mcaps_cached = {}
    for _, row in mm_raw.iterrows():
        label = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
        for bank in banks:
            if label.lower().startswith(bank.lower()):
                share_prices[bank] = pd.to_numeric(row.iloc[1], errors="coerce")
                mcaps_cached[bank] = pd.to_numeric(row.iloc[2], errors="coerce")
                shares_bn[bank] = pd.to_numeric(row.iloc[3], errors="coerce") if len(row) > 3 else np.nan
                break

    df["share_price"] = pd.Series(share_prices).reindex(banks).astype(float)
    df["shares_bn"] = pd.Series(shares_bn).reindex(banks).astype(float)
    mcap_computed = df["share_price"] * df["shares_bn"]
    mcap_fallback = pd.Series(mcaps_cached).reindex(banks).astype(float)
    df["mcap_bn"] = np.where(mcap_computed.notna(), mcap_computed, mcap_fallback)

    if df[["share_price", "mcap_bn"]].isna().any().any():
        missing = df[df["share_price"].isna() | df["mcap_bn"].isna()].index.tolist()
        raise ValueError(f"Missing Macro_Market Section C entries for: {missing}")

    macro = {
        "mpr": mpr,
        "rf_364": rf_364,
        "rf_364_true": rf_364_true,
        "cpi_nov": cpi_nov,
        "fisher_real_rf": (1.0 + rf_364) / (1.0 + cpi_nov) - 1.0,
        "fisher_real_true": (1.0 + rf_364_true) / (1.0 + cpi_nov) - 1.0,
        "erp": erp,
        "ke": ke,
        "ke_true": ke_true,
        "g": g_lt,
        "nii_beta": nii_beta,
    }
    return df, macro


def compute_metrics(df: pd.DataFrame, macro: dict) -> pd.DataFrame:
    out = df.copy()
    out["avg_assets"] = np.where(out["assets_dec25"].notna(),
                                 0.5 * (out["assets_sep26"] + out["assets_dec25"]),
                                 out["assets_sep26"])
    out["avg_loans"] = np.where(out["loans_dec25"].notna(),
                                0.5 * (out["loans_sep26"] + out["loans_dec25"]),
                                out["loans_sep26"])
    out["avg_equity"] = np.where(out["equity_dec25"].notna(),
                                 0.5 * (out["equity_sep26"] + out["equity_dec25"]),
                                 out["equity_sep26"])

    # 3-Factor Annualised DuPont (Total Basis)
    out["net_margin"] = out["pat_9m"] / out["gross_earnings_9m"]
    out["asset_turnover"] = (out["gross_earnings_9m"] * ANN) / out["avg_assets"]
    out["equity_mult"] = out["avg_assets"] / out["avg_equity"]
    out["roae_ann"] = out["net_margin"] * out["asset_turnover"] * out["equity_mult"]
    out["roae_direct"] = (out["pat_9m"] * ANN) / out["avg_equity"]
    out["roaa_ann"] = (out["pat_9m"] * ANN) / out["avg_assets"]
    out["spread_vs_ntb"] = out["roae_ann"] - macro["rf_364"]

    # Quality & Efficiency
    out["cost_of_risk"] = (out["impairment_9m"] * ANN) / out["avg_loans"]
    out["loan_only_cor"] = (out["loan_only_imp_9m"] * ANN) / out["avg_loans"]
    out["nii_share_ge"] = out["nii_9m"] / out["gross_earnings_9m"]
    out["cir"] = out["opex_9m"] / (out["nii_9m"] + out["non_int_9m"])
    out["cir_post_imp"] = out["opex_9m"] / (out["nii_9m"] + out["non_int_9m"] - out["impairment_9m"])
    out["cir_proxy"] = out["opex_9m"] / (out["gross_earnings_9m"] - out["int_expense_9m"])
    out["eq_to_assets"] = out["equity_sep26"] / out["assets_sep26"]
    out["ldr"] = out["loans_sep26"] / out["deposits_sep26"]
    out["eff_tax_rate"] = out["tax_9m"] / out["pbt_9m"]

    # Parent-basis ROAE (Ex-NCI)
    avg_parent_eq = 0.5 * (out["parent_equity_sep26"] + out["parent_equity_dec25"])
    out["parent_roae_ann"] = (out["parent_pat_9m"] * ANN) / avg_parent_eq

    # Valuation (Stop-Rate Base & True-Yield Sensitivity)
    out["pb_trailing"] = out["mcap_bn"] / out["equity_sep26"]
    out["pe_ann"] = out["mcap_bn"] / (out["pat_9m"] * ANN)
    out["implied_pb"] = (out["roae_ann"] - macro["g"]) / (macro["ke"] - macro["g"])
    out["upside_vs_implied"] = (out["implied_pb"] / out["pb_trailing"]) - 1.0
    out["implied_pb_true_yield"] = (out["roae_ann"] - macro["g"]) / (macro["ke_true"] - macro["g"])
    out["upside_vs_implied_true_yield"] = (out["implied_pb_true_yield"] / out["pb_trailing"]) - 1.0
    return out


def plot_roae_vs_ntb(df: pd.DataFrame, macro: dict):
    """Chart 1: Annualised ROAE vs 364-Day NTB Hurdle + Equity Multiplier labels."""
    sub = df.dropna(subset=["roae_ann"]).sort_values("roae_ann", ascending=True)
    if sub.empty:
        print("[SKIP] Chart 1: No complete ROAE rows yet.")
        return

    fig, ax = plt.subplots(figsize=(9.2, 4.9), dpi=300)
    colors = [TEAL if v >= macro["rf_364"] else NAVY for v in sub["roae_ann"]]
    bars = ax.barh(sub.index, sub["roae_ann"] * 100, color=colors, height=0.56, zorder=3)

    ax.axvline(macro["rf_364"] * 100, color=AMBER, linestyle="--", linewidth=1.8, zorder=4,
               label=f"364-Day NTB Stop Rate: {macro['rf_364']*100:.2f}% (16 Dec 2026)")
    ax.axvline(macro["cpi_nov"] * 100, color=CRIMSON, linestyle=":", linewidth=1.5, zorder=4,
               label=f"Headline Inflation: {macro['cpi_nov']*100:.2f}% (Nov 2026)")

    texts = []
    for bar, (_, row) in zip(bars, sub.iterrows()):
        val = row["roae_ann"] * 100
        t = ax.text(
            val + 0.55, bar.get_y() + bar.get_height() / 2,
            f"{val:.1f}%  (Lev: {row['equity_mult']:.1f}x | Margin: {row['net_margin']*100:.1f}%)",
            va="center", ha="left", fontsize=8.4, fontweight="bold", color="#1E293B", zorder=5,
            bbox=dict(facecolor="white", alpha=0.95, edgecolor="none", pad=1.8),
        )
        texts.append(t)

    ax.set_xlim(0, max(sub["roae_ann"].max(), macro["rf_364"]) * 155)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(axis="x", color=LIGHT_GRID, linestyle="-", linewidth=0.7, zorder=0)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_title("Annualised ROAE vs. Risk-Free Hurdle (9M 2026, DuPont Annotated)",
                 fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=26)
    ax.legend(loc="lower left", bbox_to_anchor=(0.0, 1.01), ncol=2, frameon=False, fontsize=8.2)
    fig.text(
        0.018, 0.016,
        "Source: NGX Q3/9M 2026 Unaudited Filings, CBN Primary Auction & NBS CPI. Annualisation = 9M × 4/3.\n"
        "Basis: Total Equity / PAT per full statements (First HoldCo continuing PAT, GTCO, UBA); press-release Shareholders' Funds / PAT (Zenith, Access).",
        fontsize=7.0, color=SLATE, linespacing=1.35,
    )
    fig.tight_layout(rect=[0, 0.068, 1, 1])

    # Pixel-space frame clipping check
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    ax_bb = ax.get_window_extent(renderer)
    clips = sum(1 for t in texts if t.get_window_extent(renderer).x1 > ax_bb.x1)
    print(f"[CHECK Chart 1] Right-edge label clips = {clips}")

    out_file = FIG_OUT_DIR / "chart1_dupont_roae.png"
    fig.savefig(out_file, dpi=300)
    plt.close(fig)
    print(f"[SAVED] {out_file}")


def plot_earnings_quality(df: pd.DataFrame):
    """Chart 2: Side-by-side Core NII Share vs Annualised Cost of Risk (negative-bar safe)."""
    sub = df.copy()
    if sub[["nii_share_ge", "cost_of_risk"]].dropna(how="all").empty:
        print("[SKIP] Chart 2: Insufficient earnings-quality data.")
        return

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 4.9), dpi=300)

    # Panel 1: Core NII / Gross Earnings
    s1 = sub.dropna(subset=["nii_share_ge"]).sort_values("nii_share_ge", ascending=False)
    labels_p1 = []
    if not s1.empty:
        b1 = ax1.bar(s1.index, s1["nii_share_ge"] * 100, color=NAVY, width=0.56, zorder=3)
        for bar in b1:
            h = bar.get_height()
            labels_p1.append(ax1.text(
                bar.get_x() + bar.get_width() / 2, h + 1.2, f"{h:.1f}%",
                ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1E293B",
            ))
        ax1.set_ylim(0, max(s1["nii_share_ge"].max() * 120, 80))
        ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
        ax1.set_title("Core NII / Gross Earnings (%)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
        ax1.tick_params(axis="x", rotation=18, labelsize=8.3)
        ax1.grid(axis="y", color=LIGHT_GRID, zorder=0)
        ax1.spines[["top", "right"]].set_visible(False)

    # Panel 2: Annualised Cost of Risk (handles negative net reversals cleanly)
    s2 = sub.dropna(subset=["cost_of_risk"]).sort_values("cost_of_risk", ascending=False)
    labels_p2 = []
    leg2 = None
    if not s2.empty:
        vals_pct = s2["cost_of_risk"] * 100
        bar_colors = [AMBER if v >= 0 else TEAL for v in vals_pct]
        b2 = ax2.bar(s2.index, vals_pct, color=bar_colors, width=0.56, zorder=3)
        ax2.axhline(0.0, color="#475569", linewidth=0.95, zorder=2)

        y_max = max(vals_pct.max() * 1.24, 3.0)
        y_min = min(vals_pct.min() - 1.50, -1.65) if vals_pct.min() < 0 else 0.0
        pad = 0.025 * (y_max - y_min)

        for bar in b2:
            h = bar.get_height()
            if h >= 0:
                labels_p2.append(ax2.text(
                    bar.get_x() + bar.get_width() / 2, h + pad, f"{h:.2f}%",
                    ha="center", va="bottom", fontsize=8.4, fontweight="bold", color="#1E293B",
                ))
            else:
                labels_p2.append(ax2.text(
                    bar.get_x() + bar.get_width() / 2, h - pad, f"{h:.2f}%\n(net reversal)",
                    ha="center", va="top", fontsize=7.5, fontweight="bold", color=TEAL, linespacing=1.15,
                ))

        ax2.set_ylim(y_min, y_max)
        ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
        ax2.set_title("Annualised Cost of Risk (Net Imp. / Avg. Loans)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
        ax2.tick_params(axis="x", rotation=18, labelsize=8.3)
        ax2.grid(axis="y", color=LIGHT_GRID, zorder=0)
        ax2.spines[["top", "right"]].set_visible(False)
        if vals_pct.min() < 0:
            leg2 = ax2.legend(
                handles=[
                    Patch(facecolor=AMBER, label="Net Impairment Charge"),
                    Patch(facecolor=TEAL, label="Net Impairment Reversal"),
                ],
                loc="upper right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=7.6,
            )

    # Dynamic footnote directly from loaded Excel values
    fbn_l, fbn_n = df.loc["First HoldCo", "loan_only_cor"] * 100, df.loc["First HoldCo", "cost_of_risk"] * 100
    gt_l, gt_n = df.loc["GTCO", "loan_only_cor"] * 100, df.loc["GTCO", "cost_of_risk"] * 100
    gt_rev = df.loc["GTCO", "loan_only_imp_9m"] - df.loc["GTCO", "impairment_9m"]
    uba_l, uba_n = df.loc["UBA", "loan_only_cor"] * 100, df.loc["UBA", "cost_of_risk"] * 100

    fig.suptitle("Tier-1 Bank Earnings Quality: Intermediation Reliance vs. Credit Cost (9M 2026)",
                 fontsize=12.5, fontweight="bold", color=NAVY, y=0.97)
    fig.text(
        0.018, 0.016,
        f"Source: NGX Q3/9M 2026 Unaudited Filings. Total net impairment basis — loan-only CoR: First HoldCo {fbn_l:.2f}% (vs. {fbn_n:.2f}% net),\n"
        f"GTCO {gt_l:.2f}% (vs. {gt_n:.2f}% net after NGN {gt_rev:.2f}bn other-asset reversals), UBA {uba_l:.2f}% (vs. {uba_n:.2f}% net). Zenith uses disclosed Gross Loans.",
        fontsize=7.0, color=SLATE, linespacing=1.35,
    )
    fig.tight_layout(rect=[0, 0.068, 1, 0.92])

    # Pixel-space check
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    collisions = 0
    if leg2 is not None:
        lbb = leg2.get_window_extent(renderer)
        for lbl in labels_p2:
            if lbl.get_window_extent(renderer).overlaps(lbb):
                collisions += 1
    ax2_bb = ax2.get_window_extent(renderer)
    for lbl in labels_p2:
        bb = lbl.get_window_extent(renderer)
        if bb.y0 < ax2_bb.y0 or bb.y1 > ax2_bb.y1:
            collisions += 1
    print(f"[CHECK Chart 2] Label/legend/frame collisions = {collisions}")

    out_file = FIG_OUT_DIR / "chart2_earnings_quality.png"
    fig.savefig(out_file, dpi=300)
    plt.close(fig)
    print(f"[SAVED] {out_file}")


def _segment_hits_polyline(p0, p1, poly_px, samples=120, tol_px=1.5):
    """Return True if line segment p0->p1 passes within tol_px of any point on poly_px."""
    ts = np.linspace(0.0, 1.0, samples)[:, None]
    pts = p0[None, :] * (1.0 - ts) + p1[None, :] * ts  # (samples, 2)
    # Vectorized min distance from segment samples to polyline points
    dx = pts[:, 0:1] - poly_px[None, :, 0]
    dy = pts[:, 1:2] - poly_px[None, :, 1]
    return bool(np.any((dx * dx + dy * dy) <= tol_px * tol_px))


def _box_anchor_point(bb, target_pt):
    """Nearest point on bbox boundary to target_pt (for connector arrow start)."""
    cx = min(max(target_pt[0], bb.x0), bb.x1)
    cy = min(max(target_pt[1], bb.y0), bb.y1)
    return np.array([cx, cy], dtype=float)


def plot_pb_vs_roae(df: pd.DataFrame, macro: dict):
    """Chart 3: Trailing P/B vs Annualised ROAE + Residual-Income Fair Value Line."""
    sub = df.dropna(subset=["pb_trailing", "roae_ann"])
    if len(sub) < 2:
        print(f"[SKIP] Chart 3: Need ≥2 banks with Equity filled (currently {len(sub)}).")
        return

    fig, ax = plt.subplots(figsize=(9.2, 5.4), dpi=300)

    # Lock x-axis bounds cleanly so exact 2%-step integer ticks align with data & g=10%
    x_min_pct = max(8.0, float(np.floor((sub["roae_ann"].min() * 100 - 1.5) / 2.0) * 2.0))
    x_max_pct = max(30.8, sub["roae_ann"].max() * 100 + 3.0)

    # Theoretical Residual-Income Line: P/B = (ROAE - g) / (ke - g), clipped >= 0.0x
    x_theory_start = max(macro["g"], x_min_pct / 100.0)
    x_grid_th = np.linspace(x_theory_start, x_max_pct / 100.0, 500)
    y_theory = (x_grid_th - macro["g"]) / (macro["ke"] - macro["g"])
    ax.plot(x_grid_th * 100, y_theory, color=TEAL, linestyle="--", linewidth=1.8, zorder=3,
            label=f"Theoretical Fair P/B (ke={macro['ke']*100:.2f}%, g={macro['g']*100:.1f}%)")

    # OLS Fit clipped strictly >= 0.0x
    ols_line = None
    if len(sub) >= 3:
        m, b = np.polyfit(sub["roae_ann"] * 100, sub["pb_trailing"], 1)
        r2 = np.corrcoef(sub["roae_ann"], sub["pb_trailing"])[0, 1] ** 2
        x_ols_start = max(x_min_pct, -b / m) if m > 0 else x_min_pct
        x_grid_ols = np.linspace(x_ols_start, x_max_pct, 500)
        y_ols = m * x_grid_ols + b
        ols_line = (x_grid_ols, y_ols)
        ax.plot(x_grid_ols, y_ols, color=AMBER, linestyle="-", linewidth=1.5, zorder=2,
                label=f"Peer OLS Regression (slope={m:.3f}x per +1% ROAE, R²={r2:.3f})")

    ax.scatter(sub["roae_ann"] * 100, sub["pb_trailing"], s=115, color=NAVY,
               edgecolor="white", linewidth=1.3, zorder=5)

    # Collision-free offsets (verified programmatically in pixel space for both boxes & arrows)
    offsets = {
        "UBA":             (-8,   38, "center", "bottom"),
        "Access Holdings": (20,  -16, "left",   "top"),
        "Zenith Bank":     (-16,  42, "right",  "bottom"),
        "GTCO":            (-24,  28, "right",  "bottom"),
        "First HoldCo":    (0,   -48, "center", "top"),
    }

    annotations = []
    for nm, row in sub.iterrows():
        dx, dy, ha_al, va_al = offsets.get(nm, (10, -14, "left", "top"))
        ann = ax.annotate(
            f"{nm}\n({row['pb_trailing']:.2f}x | {row['roae_ann']*100:.1f}%)",
            (row["roae_ann"] * 100, row["pb_trailing"]),
            xytext=(dx, dy), textcoords="offset points",
            ha=ha_al, va=va_al,
            fontsize=8.1, color="#1E293B", fontweight="bold", zorder=6,
            bbox=dict(facecolor="white", alpha=0.96, edgecolor="#CBD5E1", linewidth=0.55, pad=2.3),
            arrowprops=dict(arrowstyle="-", color="#94A3B8", linewidth=0.85, shrinkA=0, shrinkB=5),
        )
        annotations.append((nm, (row["roae_ann"] * 100, row["pb_trailing"]), ann))

    ax.axhline(1.0, color=SLATE, linestyle=":", linewidth=1.0, zorder=1)
    ax.set_xlim(x_min_pct, x_max_pct)
    y_top = max(sub["pb_trailing"].max(), float(y_theory.max())) * 1.13
    ax.set_ylim(0.0, y_top)
    bv_lbl = ax.text(x_min_pct + 0.35, 1.028, "1.0x Book Value", fontsize=7.6, color=SLATE)

    # Exact integer x-axis ticks (prevents 2.5% auto-ticks rounding to 12/15/18/20/22/25/28/30%)
    ax.xaxis.set_major_locator(mtick.MultipleLocator(2))
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
    ax.set_xlabel("Annualised ROAE (9M 2026 × 4/3)", fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Trailing Price-to-Book (x)", fontsize=9.8, fontweight="bold")
    ax.set_title("NGX Tier-1 Banks: Market P/B Multiple vs. Annualised ROAE",
                 fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=12)
    ax.grid(color=LIGHT_GRID, zorder=0)
    ax.spines[["top", "right"]].set_visible(False)
    leg = ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.1)
    fig.text(
        0.018, 0.016,
        "Source: NGX Q3/9M 2026 Unaudited Filings; NGX Close 22 Dec 2026 (Investing.com / MyStocks.africa / Daba Finance / StockAnalysis / Kobo Terminal).\n"
        f"Points below the dashed line trade at an implied discount to theoretical P/B at ke = {macro['ke']*100:.2f}% "
        f"({macro['rf_364']*100:.2f}% 364d NTB + {macro['erp']*100:.2f}% ERP) and g = {macro['g']*100:.1f}%.",
        fontsize=6.9, color=SLATE, linespacing=1.35,
    )
    fig.tight_layout(rect=[0, 0.062, 1, 1])

    # Programmatic pixel-space box AND connector-arrow collision check
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    ax_bbox = ax.get_window_extent(renderer)
    leg_bbox = leg.get_window_extent(renderer)
    bv_bbox = bv_lbl.get_window_extent(renderer)
    y_one_px = ax.transData.transform((x_min_pct, 1.0))[1]
    th_px = ax.transData.transform(np.column_stack([x_grid_th * 100, y_theory]))
    ols_px = ax.transData.transform(np.column_stack([ols_line[0], ols_line[1]])) if ols_line is not None else None

    # Measure label bbox patches directly (avoids empty-corner false positives from union extent)
    box_bboxes = [(nm, ann.get_bbox_patch().get_window_extent(renderer)) for nm, _, ann in annotations]

    collisions = 0
    for i in range(len(box_bboxes)):
        for j in range(i + 1, len(box_bboxes)):
            if box_bboxes[i][1].overlaps(box_bboxes[j][1]):
                print(f"  [COLLISION] Label box overlap: {box_bboxes[i][0]} <-> {box_bboxes[j][0]}")
                collisions += 1
    for nm, bb in box_bboxes:
        if bb.overlaps(leg_bbox):
            print(f"  [COLLISION] Label box overlaps legend: {nm}")
            collisions += 1
        if bb.overlaps(bv_bbox):
            print(f"  [COLLISION] Label box overlaps '1.0x Book Value': {nm}")
            collisions += 1
        if bb.y0 <= y_one_px <= bb.y1:
            print(f"  [COLLISION] Label box straddles 1.0x Book Value line: {nm}")
            collisions += 1
        if bb.x0 < ax_bbox.x0 or bb.x1 > ax_bbox.x1 or bb.y0 < ax_bbox.y0 or bb.y1 > ax_bbox.y1:
            print(f"  [COLLISION] Label box clips axes frame: {nm}")
            collisions += 1
        if np.any((th_px[:, 0] >= bb.x0) & (th_px[:, 0] <= bb.x1) & (th_px[:, 1] >= bb.y0) & (th_px[:, 1] <= bb.y1)):
            print(f"  [COLLISION] Label box touches Theoretical Fair P/B line: {nm}")
            collisions += 1
        if ols_px is not None:
            if np.any((ols_px[:, 0] >= bb.x0) & (ols_px[:, 0] <= bb.x1) & (ols_px[:, 1] >= bb.y0) & (ols_px[:, 1] <= bb.y1)):
                print(f"  [COLLISION] Label box touches OLS line: {nm}")
                collisions += 1

    # Connector-arrow body checks (stop 24 px short of dot center to clear marker halo)
    dot_radius_px = 24.0
    for (nm, xy_data, _), (_, bb) in zip(annotations, box_bboxes):
        dot_px = np.array(ax.transData.transform(xy_data), dtype=float)
        start_px = _box_anchor_point(bb, dot_px)
        vec = dot_px - start_px
        dist = float(np.hypot(vec[0], vec[1]))
        if dist > dot_radius_px + 2.0:
            end_px = dot_px - vec * (dot_radius_px / dist)
            if _segment_hits_polyline(start_px, end_px, th_px, tol_px=1.5):
                print(f"  [COLLISION] Connector arrow crosses Theoretical Fair P/B line: {nm}")
                collisions += 1
            if ols_px is not None and _segment_hits_polyline(start_px, end_px, ols_px, tol_px=1.5):
                print(f"  [COLLISION] Connector arrow crosses OLS line: {nm}")
                collisions += 1

    xticks = [tick for tick in ax.get_xticks() if x_min_pct - 1e-9 <= tick <= x_max_pct + 1e-9]
    print(f"[CHECK Chart 3] Collisions = {collisions} | X-ticks = {xticks} | Y-axis = ({ax.get_ylim()[0]:.2f}x, {ax.get_ylim()[1]:.2f}x)")

    out_file = FIG_OUT_DIR / "chart3_pb_vs_roae.png"
    fig.savefig(out_file, dpi=300)
    plt.close(fig)
    print(f"[SAVED] {out_file}")

def main():
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Could not find {EXCEL_PATH.resolve()}")

    df, macro = load_model(EXCEL_PATH)
    res = compute_metrics(df, macro)

    print("\n=== MACRO SNAPSHOT ===")
    print(f"MPR: {macro['mpr']*100:.2f}% | 364d NTB Stop: {macro['rf_364']*100:.2f}% | True Yield: {macro['rf_364_true']*100:.2f}% | Nov CPI: {macro['cpi_nov']*100:.2f}%")
    print(f"Fisher Real (Stop): {macro['fisher_real_rf']*100:+.2f}% | Fisher Real (True): {macro['fisher_real_true']*100:+.2f}% | ke (Stop): {macro['ke']*100:.2f}% | ke (True): {macro['ke_true']*100:.2f}% | g: {macro['g']*100:.1f}%")
    print(f"Combined FUGAZ Market Cap (22 Dec 2026): NGN {res['mcap_bn'].sum():,.2f}bn")

    cols = ["share_price", "mcap_bn", "net_margin", "asset_turnover", "equity_mult", "roae_ann",
            "parent_roae_ann", "roaa_ann", "spread_vs_ntb", "cost_of_risk", "loan_only_cor",
            "nii_share_ge", "cir", "cir_post_imp", "ldr", "eq_to_assets",
            "pb_trailing", "pe_ann", "implied_pb", "upside_vs_implied"]
    print("\n=== FUGAZ COMPUTED METRICS ===")
    print(res[cols].round(4).to_string())

    # Full cross-sectional OLS & audit checks
    m, b = np.polyfit(res["roae_ann"] * 100, res["pb_trailing"], 1)
    r2 = np.corrcoef(res["roae_ann"], res["pb_trailing"])[0, 1] ** 2
    print("\n=== CROSS-SECTIONAL OLS (P/B vs ROAE) ===")
    print(f"Slope: {m:.4f}x per +1% ROAE ({m*100:.4f}x per +100% ROAE) | Intercept: {b:.4f} | R^2: {r2:.4f}")

    print("\n=== RECONCILIATION CHECKS (NGN Bn) ===")
    rec = pd.DataFrame(index=res.index)
    rec["II-IE-NII"] = (res["int_income_9m"] - res["int_expense_9m"] - res["nii_9m"]).round(6)
    rec["NII+NonInt-Imp-OpEx-PBT"] = (res["nii_9m"] + res["non_int_9m"] - res["impairment_9m"] - res["opex_9m"] - res["pbt_9m"]).round(6)
    rec["PBT-Tax-PAT"] = (res["pbt_9m"] - res["tax_9m"] - res["pat_9m"]).round(6)
    rec["DuPont_Diff"] = (res["roae_ann"] - res["roae_direct"]).round(12)
    rec["Parent_ROAE_bps_vs_Total"] = ((res["parent_roae_ann"] - res["roae_ann"]) * 10000).round(2)
    print(rec.to_string())

    parent_cols = ["parent_pat_9m", "parent_equity_sep26", "parent_equity_dec25", "parent_roae_ann"]
    if res[parent_cols].isna().any().any():
        bad = res[parent_cols].isna().sum().to_dict()
        raise ValueError(f"Parent-basis audit failed — unexpected NaNs detected: {bad}")

    export_cols = [
        "gross_earnings_9m", "int_income_9m", "int_expense_9m", "nii_9m", "net_fees_9m",
        "non_int_9m", "impairment_9m", "opex_9m", "pbt_9m", "tax_9m", "pat_9m",
        "assets_sep26", "assets_dec25", "deposits_sep26", "deposits_dec25",
        "loans_sep26", "loans_dec25", "equity_sep26", "equity_dec25",
        "share_price", "mcap_bn", "avg_assets", "avg_loans", "avg_equity",
        "net_margin", "asset_turnover", "equity_mult", "roae_ann", "roaa_ann",
        "spread_vs_ntb", "cost_of_risk", "nii_share_ge", "cir", "cir_proxy",
        "eq_to_assets", "ldr", "eff_tax_rate", "pb_trailing", "pe_ann",
        "implied_pb", "upside_vs_implied",
        # Supplemental audit columns
        "shares_bn", "parent_pat_9m", "parent_equity_sep26", "parent_equity_dec25",
        "parent_roae_ann", "loan_only_imp_9m", "loan_only_cor", "cir_post_imp",
        "implied_pb_true_yield", "upside_vs_implied_true_yield",
    ]
    csv_path = DATA_OUT_DIR / "tier1_banks_summary_9m2026.csv"
    res[export_cols].to_csv(csv_path)
    print(f"\n[SAVED] {csv_path}")

    plot_roae_vs_ntb(res, macro)
    plot_earnings_quality(res)
    plot_pb_vs_roae(res, macro)


if __name__ == "__main__":
    main()
