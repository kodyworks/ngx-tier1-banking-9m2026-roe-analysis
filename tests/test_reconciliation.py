"""
Automated audit & reconciliation checks for the NGX Tier-1 Banks (FUGAZ) 9M 2026 model.

Run via pytest:
    pytest -v tests/test_reconciliation.py

Or directly with standard Python:
    python tests/test_reconciliation.py
"""

from pathlib import Path
import numpy as np
import openpyxl
import pandas as pd

REPO_ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = REPO_ROOT / "model" / "NGX_Tier1_Banking_9M2026_Model.xlsx"
CSV_PATH = REPO_ROOT / "data" / "processed" / "tier1_banks_summary_9m2026.csv"
FIG_DIR = REPO_ROOT / "outputs" / "figures"
ANN = 4.0 / 3.0


def _load_csv() -> pd.DataFrame:
    return pd.read_csv(CSV_PATH).set_index("Unnamed: 0")


def test_required_files_exist():
    assert EXCEL_PATH.exists(), f"Missing workbook: {EXCEL_PATH}"
    assert CSV_PATH.exists(), f"Missing processed CSV: {CSV_PATH}"
    for fname in (
        "chart1_dupont_roae.png",
        "chart2_earnings_quality.png",
        "chart3_pb_vs_roae.png",
    ):
        fpath = FIG_DIR / fname
        assert fpath.exists() and fpath.stat().st_size > 10_000, f"Missing/tiny chart: {fpath}"


def test_excel_has_zero_formula_errors():
    error_tokens = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")
    wb_f = openpyxl.load_workbook(EXCEL_PATH, data_only=False)
    wb_v = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r in range(1, ws_f.max_row + 1):
            for c in range(1, ws_f.max_column + 1):
                for val in (ws_f.cell(r, c).value, ws_v.cell(r, c).value):
                    if isinstance(val, str):
                        for tok in error_tokens:
                            assert tok not in val, f"Error token {tok} in {sname}!R{r}C{c}: {val}"


def test_income_statement_reconciliations():
    df = _load_csv()
    assert len(df) == 5, f"Expected 5 FUGAZ banks, got {len(df)}"
    assert np.allclose(df["int_income_9m"] - df["int_expense_9m"], df["nii_9m"], atol=1e-6)
    assert np.allclose(
        df["nii_9m"] + df["non_int_9m"] - df["impairment_9m"] - df["opex_9m"],
        df["pbt_9m"],
        atol=1e-6,
    )
    assert np.allclose(df["pbt_9m"] - df["tax_9m"], df["pat_9m"], atol=1e-6)


def test_dupont_identity_and_valuation_math():
    df = _load_csv()
    direct_roae = (df["pat_9m"] * ANN) / df["avg_equity"]
    dupont_roae = df["net_margin"] * df["asset_turnover"] * df["equity_mult"]
    assert np.allclose(dupont_roae, df["roae_ann"], atol=1e-10)
    assert np.allclose(direct_roae, df["roae_ann"], atol=1e-10)
    assert np.allclose(df["share_price"] * df["shares_bn"], df["mcap_bn"], atol=1e-6)
    assert np.allclose(df["mcap_bn"] / df["equity_sep26"], df["pb_trailing"], atol=1e-10)


def test_parent_basis_and_cor_audit_complete():
    df = _load_csv()
    audit_cols = [
        "parent_pat_9m",
        "parent_equity_sep26",
        "parent_equity_dec25",
        "parent_roae_ann",
        "loan_only_imp_9m",
        "loan_only_cor",
    ]
    assert not df[audit_cols].isna().any().any(), f"NaN found in audit cols: {df[audit_cols].isna().sum().to_dict()}"
    avg_parent_eq = 0.5 * (df["parent_equity_sep26"] + df["parent_equity_dec25"])
    assert np.allclose((df["parent_pat_9m"] * ANN) / avg_parent_eq, df["parent_roae_ann"], atol=1e-10)
    assert np.allclose((df["loan_only_imp_9m"] * ANN) / df["avg_loans"], df["loan_only_cor"], atol=1e-10)


def test_macro_stress_excel_matches_python():
    df = _load_csv()
    wb_v = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws_ms = wb_v["Macro_Stress"]
    mpr0 = 0.23
    nii_beta = 0.35
    bank_rows = [
        ("First HoldCo", 19),
        ("Zenith Bank", 25),
        ("GTCO", 31),
        ("Access Holdings", 37),
        ("UBA", 43),
    ]
    for bank, start_r in bank_rows:
        row = df.loc[bank]
        pat_ann = row["pat_9m"] * ANN
        nii_ann = row["nii_9m"] * ANN
        for i, mpr_s in enumerate((0.20, 0.23, 0.25)):
            for j, dcor in enumerate((0.0, 0.0075, 0.015)):
                dpat = (((mpr_s - mpr0) / mpr0) * nii_ann * nii_beta - dcor * row["avg_loans"]) * (1.0 - row["eff_tax_rate"])
                pat_s = pat_ann + dpat
                roae_s = pat_s / row["avg_equity"]
                ex_pat = ws_ms.cell(start_r + i, 2 + j).value
                ex_roae = ws_ms.cell(start_r + i, 6 + j).value
                assert abs(pat_s - ex_pat) < 1e-8, f"PAT mismatch {bank} MPR={mpr_s} dCoR={dcor}"
                assert abs(roae_s - ex_roae) < 1e-10, f"ROAE mismatch {bank} MPR={mpr_s} dCoR={dcor}"


def test_cross_sectional_ols_r2():
    df = _load_csv()
    r2 = np.corrcoef(df["roae_ann"], df["pb_trailing"])[0, 1] ** 2
    assert r2 > 0.90, f"Expected R² > 0.90, got {r2:.4f}"


if __name__ == "__main__":
    tests = [
        test_required_files_exist,
        test_excel_has_zero_formula_errors,
        test_income_statement_reconciliations,
        test_dupont_identity_and_valuation_math,
        test_parent_basis_and_cor_audit_complete,
        test_macro_stress_excel_matches_python,
        test_cross_sectional_ols_r2,
    ]
    for fn in tests:
        fn()
        print(f"[PASS] {fn.__name__}")
    print(f"\nAll {len(tests)} reconciliation checks passed.")
