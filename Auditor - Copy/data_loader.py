"""
data_loader.py
==============
Loads, validates, and processes XLSX audit data into a structured dict.
"""

import sys
import os
import pandas as pd
from utils import DIV_NAMES, DIV_ORDER


# ─────────────────────────────────────────────────────────────────────────────
# REQUIRED COLUMNS
# ─────────────────────────────────────────────────────────────────────────────
REQUIRED_COLUMNS = [
    "Month", "Division CT", "Asset ST", "Parameter CT ",
    "Project SPV Rating", "Project HO Rating",
    "Division SPV", "Division HO",
    "AST SPV", "AST HO",
    "HO Final Rating", "Roadaid ID",
]


def _validate(df: pd.DataFrame) -> pd.DataFrame:
    """Strip column names and validate required columns exist."""
    # Strip whitespace from column names (but preserve Parameter CT space for compat)
    df.columns = [c.strip() if c.strip() != "Parameter CT" else "Parameter CT " for c in df.columns]

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        print(f"[ERROR] Missing required columns: {missing}")
        print(f"[INFO]  Available columns: {list(df.columns)}")
        sys.exit(1)

    return df


def load_data(xlsx_path: str, target_month: str = None) -> dict:
    """
    Load and process audit data from XLSX.

    Parameters
    ----------
    xlsx_path    : Path to the input Excel file.
    target_month : Optional 'YYYY-MM' string. Defaults to latest month.

    Returns
    -------
    dict with all processed data needed by charts and PDF builder.
    """
    print(f"\n📂 Loading: {xlsx_path}")

    # ── Derive project code from filename stem (e.g. WVEL_March_2026.xlsx → WVEL)
    file_stem = os.path.splitext(os.path.basename(xlsx_path))[0]
    proj_code_from_file = file_stem.split("_")[0].upper()

    try:
        df = pd.read_excel(xlsx_path, sheet_name="Sheet1")
    except Exception as e:
        print(f"[ERROR] Cannot read XLSX: {e}")
        sys.exit(1)

    df = _validate(df)
    df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
    df = df.dropna(subset=["Month"])

    if df.empty:
        print("[ERROR] No valid data found after parsing Month column.")
        sys.exit(1)

    available = sorted(df["Month"].unique())
    if target_month:
        try:
            tm = pd.Timestamp(target_month)
        except Exception:
            print(f"[ERROR] Invalid month format: {target_month}. Use YYYY-MM.")
            sys.exit(1)
        if tm not in available:
            print(f"[WARN] Month {target_month} not in data. Using latest: {available[-1]}")
            tm = available[-1]
    else:
        tm = available[-1]

    print(f"📅 Target month: {tm.strftime('%B %Y')}")
    month_df = df[df["Month"] == tm].copy()

    if month_df.empty:
        print(f"[ERROR] No data for {tm.strftime('%B %Y')}.")
        sys.exit(1)

    # ── Project-level ratings ──────────────────────────────────────────────
    proj_spv = _safe_first(month_df, "Project SPV Rating")
    proj_ho  = _safe_first(month_df, "Project HO Rating")

    # ── Division ratings ───────────────────────────────────────────────────
    div_ratings = (month_df.groupby("Division CT")[["Division SPV", "Division HO"]]
                   .mean().round(2).reset_index())

    # ── Asset ratings ──────────────────────────────────────────────────────
    asset_ratings = (month_df.groupby(["Division CT", "Asset ST"])[["AST SPV", "AST HO"]]
                     .mean().round(2).reset_index())

    # ── Parameter ratings ──────────────────────────────────────────────────
    param_ratings = (month_df.groupby(["Division CT", "Parameter CT "])[["AST SPV", "AST HO"]]
                     .mean().round(2).reset_index())
    param_ratings.rename(columns={"Parameter CT ": "Param"}, inplace=True)

    # ── Rating counts ──────────────────────────────────────────────────────
    def _counts(sub):
        ho = sub["HO Final Rating"].dropna()
        return {
            "10": int((ho == 10).sum()),
            "5":  int((ho == 5).sum()),
            "1":  int((ho == 1).sum()),
            "total": len(sub),
        }

    overall_counts = _counts(month_df)
    div_counts = {d: _counts(month_df[month_df["Division CT"] == d]) for d in DIV_NAMES}

    # ── Asset & category ID counts ─────────────────────────────────────────
    asset_id_counts = (month_df.groupby(["Division CT", "Asset ST"])["Roadaid ID"]
                       .nunique().reset_index(name="count"))
    cat_id_counts   = (month_df.groupby("Division CT")["Roadaid ID"]
                       .nunique().reset_index(name="count"))

    # ── Monthly trends ─────────────────────────────────────────────────────
    # Use Project HO/SPV Rating (pre-weighted in Excel) for the project trend.
    # Division HO row-mean is wrong — RSF has 3078 rows vs TMS 300, skewing it up.
    monthly_proj  = (df.groupby("Month")[["Project SPV Rating", "Project HO Rating"]]
                     .mean().reset_index()
                     .rename(columns={"Project SPV Rating": "Division SPV",
                                      "Project HO Rating":  "Division HO"}))
    monthly_div   = (df.groupby(["Month", "Division CT"])[["Division SPV", "Division HO"]]
                     .mean().reset_index())
    monthly_asset = (df.groupby(["Month", "Asset ST"])[["AST SPV", "AST HO"]]
                     .mean().reset_index())

    # ── Best / worst ───────────────────────────────────────────────────────
    best_div  = div_ratings.loc[div_ratings["Division HO"].idxmax(), "Division CT"]
    worst_div = div_ratings.loc[div_ratings["Division HO"].idxmin(), "Division CT"]

    # ── Month-over-month delta ─────────────────────────────────────────────
    prev_months = [m for m in available if m < tm]
    mom_delta_ho  = None
    mom_delta_spv = None
    if prev_months:
        prev_tm   = prev_months[-1]
        prev_ho   = df[df["Month"] == prev_tm]["Project HO Rating"].dropna()
        prev_spv  = df[df["Month"] == prev_tm]["Project SPV Rating"].dropna()
        if not prev_ho.empty:
            mom_delta_ho  = round(proj_ho  - prev_ho.iloc[0],  2)
        if not prev_spv.empty:
            mom_delta_spv = round(proj_spv - prev_spv.iloc[0], 2)

    # ── Project code: prefer data column, fallback to filename stem ───────────
    proj_code = proj_code_from_file
    if "Project Name" in df.columns:
        vals = df["Project Name"].dropna().unique()
        if len(vals) > 0:
            proj_code = str(vals[0]).strip().upper()

    print(f"✅ Data loaded: {len(month_df):,} observations | "
          f"Project: {proj_code} | HO: {proj_ho:.2f} | SPV: {proj_spv:.2f}")

    return dict(
        df=df, feb=month_df, tm=tm,
        proj_code=proj_code,
        proj_spv=proj_spv, proj_ho=proj_ho,
        div_ratings=div_ratings,
        asset_ratings=asset_ratings,
        param_ratings=param_ratings,
        overall_counts=overall_counts,
        div_counts=div_counts,
        asset_id_counts=asset_id_counts,
        cat_id_counts=cat_id_counts,
        monthly_proj=monthly_proj,
        monthly_div=monthly_div,
        monthly_asset=monthly_asset,
        best_div=best_div,
        worst_div=worst_div,
        mom_delta_ho=mom_delta_ho,
        mom_delta_spv=mom_delta_spv,
        available_months=available,
    )


def _safe_first(df: pd.DataFrame, col: str, default: float = 0.0) -> float:
    """Safely extract first non-null value from column."""
    vals = df[col].dropna()
    return float(vals.iloc[0]) if not vals.empty else default
