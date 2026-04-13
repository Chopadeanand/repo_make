"""
Master Sheet Automation Script
================================
Usage:
    # Pass files individually
    python master_sheet_automation.py file1.xlsx file2.xlsx ... --output output_master.xlsx

    # Pass a folder — all .xlsx files inside will be processed
    python master_sheet_automation.py "C:/project/files/" --output output_master.xlsx

What it does:
  1. Master Sheet1  – Copies columns A,C,D,H,R,S,T from the 'Sheet1' tab of every
                      input file, filtering to only the past 3 months of data.
                      The 3-month window is based on the LATEST month found across
                      all input files — not today's date.
  2. Master Backup  – Copies columns: Project Name, Category, Asset type,
                      Division HO, Project HO, then expanded issue rating columns:
                        Issues        : Rating 0 | Rating 1 | Rating 5 | Rating 10
                        Issues (MCW)  : Rating 1 | Rating 5 | Rating 10
                        Issues (SR)   : Rating 1 | Rating 5 | Rating 10
                      One row per Asset Type per Month. Sorted alphabetically by Project Name.
"""

import sys
import argparse
from pathlib import Path
from datetime import datetime
from dateutil.relativedelta import relativedelta

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── helpers ───────────────────────────────────────────────────────────────────

def resolve_input_files(inputs):
    files = []
    for inp in inputs:
        p = Path(inp)
        if p.is_dir():
            found = sorted(p.glob("*.xlsx"))
            if not found:
                print(f"  [WARN] No .xlsx files found in folder: {inp}")
            files.extend(found)
        elif p.exists():
            files.append(p)
        else:
            found = sorted(Path(".").glob(inp))
            if found:
                files.extend(found)
            else:
                print(f"  [WARN] File not found, skipping: {inp}")
    seen = set()
    result = []
    for f in files:
        key = f.resolve()
        if key not in seen:
            seen.add(key)
            result.append(str(f))
    return result


def get_cutoff_from_data(input_files):
    """
    Scan all input files to find the latest month present in any Sheet1.
    Cutoff = latest_month - 2 months  (so 3 months total are included).
    """
    latest = None
    for fp in input_files:
        try:
            df = pd.read_excel(fp, sheet_name="Sheet1", header=0, engine="openpyxl",
                               usecols=[19])  # col T = Month (index 19)
            df.columns = ["Month"]
            df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
            m = df["Month"].max()
            if pd.notna(m):
                if latest is None or m > latest:
                    latest = m
        except Exception:
            pass

    if latest is None:
        latest = pd.Timestamp(datetime.today())

    latest = latest.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    cutoff = latest - relativedelta(months=2)
    cutoff = cutoff.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    return cutoff, latest


def style_header_row(ws, n_cols):
    header_fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    thin = Side(style="thin", color="FFFFFF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


def style_data_rows(ws, start_row, n_cols):
    fill_a = PatternFill("solid", start_color="DDEEFF", end_color="DDEEFF")
    fill_b = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    data_font = Font(name="Arial", size=9)
    for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=n_cols):
        fill = fill_a if (row[0].row % 2 == 0) else fill_b
        for cell in row:
            cell.fill = fill
            cell.font = data_font
            cell.alignment = Alignment(vertical="center")


def auto_col_width(ws, n_cols):
    for col in range(1, n_cols + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for cell in ws[col_letter]:
            try:
                max_len = max(max_len, len(str(cell.value or "")))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 40)


def write_df_to_sheet(ws, df):
    headers = list(df.columns)
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    for r, row in enumerate(df.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            try:
                if pd.isna(val):
                    val = None
            except Exception:
                pass
            if isinstance(val, pd.Timestamp):
                val = val.strftime("%Y-%m-%d")
            ws.cell(row=r, column=c, value=val)
    style_header_row(ws, len(headers))
    style_data_rows(ws, 2, len(headers))
    auto_col_width(ws, len(headers))
    ws.freeze_panes = "A2"


def write_backup_with_grouped_headers(ws, df):
    """
    Writes the Master Backup sheet with a two-row header:
      Row 1: Group labels (Issues, Issues (MCW), Issues (SR)) — merged across sub-cols
      Row 2: Sub-column labels (Rating 0, Rating 1, etc.)
    Data starts from row 3.
    """
    # ── define column groups ──────────────────────────────────────────────────
    base_cols   = ["Project Name", "Category", "Asset type", "Division HO", "Project HO"]
    issues_sub  = ["Rating 0", "Rating 1", "Rating 5", "Rating 10"]   # 4 sub-cols
    mcw_sub     = ["Rating 1", "Rating 5", "Rating 10"]               # 3 sub-cols
    sr_sub      = ["Rating 1", "Rating 5", "Rating 10"]               # 3 sub-cols

    # Map internal df column names → display sub-labels
    issues_df_cols = ["Issues_R0", "Issues_R1", "Issues_R5", "Issues_R10"]
    mcw_df_cols    = ["MCW_R1",    "MCW_R5",    "MCW_R10"]
    sr_df_cols     = ["SR_R1",     "SR_R5",     "SR_R10"]

    all_df_cols   = base_cols + issues_df_cols + mcw_df_cols + sr_df_cols
    all_sub_labels = (
        base_cols
        + issues_sub
        + mcw_sub
        + sr_sub
    )

    n_cols = len(all_df_cols)

    # ── colour palette ────────────────────────────────────────────────────────
    DARK_BLUE   = "1F4E79"   # base header fill
    ISSUES_COL  = "C55A11"   # orange  – Issues group
    MCW_COL     = "375623"   # dark green – MCW group
    SR_COL      = "833C00"   # brown   – SR group
    WHITE_FONT  = "FFFFFF"
    thin        = Side(style="thin", color="FFFFFF")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr_cell(row, col, value, bg, bold=True):
        cell = ws.cell(row=row, column=col, value=value)
        cell.fill    = PatternFill("solid", start_color=bg, end_color=bg)
        cell.font    = Font(name="Arial", bold=bold, color=WHITE_FONT, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border  = border
        return cell

    # ── Row 1: group headers ──────────────────────────────────────────────────
    # Base columns — no group label (just use dark blue, single row worth)
    for c, col_name in enumerate(base_cols, 1):
        hdr_cell(1, c, col_name, DARK_BLUE)
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)

    # Issues group
    issues_start = len(base_cols) + 1
    issues_end   = issues_start + len(issues_sub) - 1
    hdr_cell(1, issues_start, "Issues", ISSUES_COL)
    if issues_end > issues_start:
        ws.merge_cells(start_row=1, start_column=issues_start, end_row=1, end_column=issues_end)

    # Issues (MCW) group
    mcw_start = issues_end + 1
    mcw_end   = mcw_start + len(mcw_sub) - 1
    hdr_cell(1, mcw_start, "Issues (MCW)", MCW_COL)
    if mcw_end > mcw_start:
        ws.merge_cells(start_row=1, start_column=mcw_start, end_row=1, end_column=mcw_end)

    # Issues (SR) group
    sr_start = mcw_end + 1
    sr_end   = sr_start + len(sr_sub) - 1
    hdr_cell(1, sr_start, "Issues (SR)", SR_COL)
    if sr_end > sr_start:
        ws.merge_cells(start_row=1, start_column=sr_start, end_row=1, end_column=sr_end)

    # ── Row 2: sub-column labels ──────────────────────────────────────────────
    # Base cols are already merged into row 1+2, skip them
    for c_offset, sub in enumerate(issues_sub):
        hdr_cell(2, issues_start + c_offset, sub, ISSUES_COL)
    for c_offset, sub in enumerate(mcw_sub):
        hdr_cell(2, mcw_start + c_offset, sub, MCW_COL)
    for c_offset, sub in enumerate(sr_sub):
        hdr_cell(2, sr_start + c_offset, sub, SR_COL)

    # ── Data rows (start at row 3) ────────────────────────────────────────────
    fill_a    = PatternFill("solid", start_color="DDEEFF", end_color="DDEEFF")
    fill_b    = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    data_font = Font(name="Arial", size=9)

    for r_idx, row_data in enumerate(df[all_df_cols].itertuples(index=False), 3):
        fill = fill_a if (r_idx % 2 == 0) else fill_b
        for c_idx, val in enumerate(row_data, 1):
            try:
                if pd.isna(val):
                    val = None
            except Exception:
                pass
            if isinstance(val, pd.Timestamp):
                val = val.strftime("%Y-%m-%d")
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.fill      = fill
            cell.font      = data_font
            cell.alignment = Alignment(vertical="center")

    # ── Column widths ─────────────────────────────────────────────────────────
    auto_col_width(ws, n_cols)

    # ── Freeze below both header rows ─────────────────────────────────────────
    ws.freeze_panes = "A3"
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 18


# ── Task 1 : Master Sheet1 ────────────────────────────────────────────────────

SHEET1_COLS = {
    "A": "Project Name",
    "C": "Category",
    "D": "Asset Type",
    "H": "Parameter",
    "R": "SPV Final Rating",
    "S": "HO Final Rating",
    "T": "Month",
}
SHEET1_COL_NAMES = list(SHEET1_COLS.values())


def extract_sheet1(filepath, cutoff):
    try:
        df = pd.read_excel(filepath, sheet_name="Sheet1", header=0, engine="openpyxl")
    except Exception as e:
        print(f"  [WARN] Could not read 'Sheet1' from {Path(filepath).name}: {e}")
        return pd.DataFrame(columns=SHEET1_COL_NAMES)

    all_cols = list(df.columns)
    selected = []
    for letter, expected_name in SHEET1_COLS.items():
        idx = ord(letter.upper()) - ord("A")
        if idx < len(all_cols):
            selected.append(all_cols[idx])
        else:
            df[expected_name] = None
            selected.append(expected_name)

    subset = df[selected].copy()
    subset.columns = SHEET1_COL_NAMES

    subset["Project Name"] = subset["Project Name"].astype(str).str.strip()
    subset = subset[subset["Project Name"].str.len() > 0].copy()

    subset["Month"] = pd.to_datetime(subset["Month"], errors="coerce")
    filtered = subset[subset["Month"] >= cutoff].copy()

    print(f"  Sheet1 : {len(df)} total rows → {len(filtered)} rows (3-month window) from {Path(filepath).name}")
    return filtered


# ── Task 2 : Master Backup ────────────────────────────────────────────────────

# Base columns kept from Backup sheet
BACKUP_BASE_COLS = ["Project Name", "Category", "Asset type", "Division HO", "Project HO"]

# Expanded columns produced by this script
BACKUP_ISSUES_COLS = ["Issues_R0", "Issues_R1", "Issues_R5", "Issues_R10"]
BACKUP_MCW_COLS    = ["MCW_R1",    "MCW_R5",    "MCW_R10"]
BACKUP_SR_COLS     = ["SR_R1",     "SR_R5",     "SR_R10"]

BACKUP_ALL_COLS = BACKUP_BASE_COLS + BACKUP_ISSUES_COLS + BACKUP_MCW_COLS + BACKUP_SR_COLS

BACKUP_COL_ALIASES = {
    "project name":       "Project Name",
    "category":           "Category",
    "asset type":         "Asset type",
    "asset_type":         "Asset type",
    "division ho":        "Division HO",
    "divisionho":         "Division HO",
    "division_ho":        "Division HO",
    "project ho":         "Project HO",
    "project ho rating":  "Project HO",
    "projectho":          "Project HO",
    "project_ho":         "Project HO",
}

# Ratings of interest
ISSUES_RATINGS = [0, 1, 5, 10]   # 4 sub-cols for Issues (all road types)
MCW_SR_RATINGS = [1, 5, 10]      # 3 sub-cols for MCW and SR separately


def normalise(name):
    return str(name).strip().lower().replace("-", " ").replace("_", " ")


def extract_backup(filepath, cutoff):
    # ── Read Backup sheet base columns ───────────────────────────────────────
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        if "Backup sheet" not in wb.sheetnames:
            print(f"  [WARN] No 'Backup sheet' in {Path(filepath).name}")
            wb.close()
            return pd.DataFrame(columns=BACKUP_ALL_COLS)
        ws = wb["Backup sheet"]
        data = list(ws.iter_rows(values_only=True))
        wb.close()
        if not data:
            return pd.DataFrame(columns=BACKUP_ALL_COLS)
        raw_headers = list(data[0])
        headers = [str(h).strip() if h is not None else f"_col{i}"
                   for i, h in enumerate(raw_headers)]
        df = pd.DataFrame(data[1:], columns=headers)
    except Exception as e:
        print(f"  [WARN] Could not read 'Backup sheet' from {Path(filepath).name}: {e}")
        return pd.DataFrame(columns=BACKUP_ALL_COLS)

    rename_map = {}
    for col in df.columns:
        std = BACKUP_COL_ALIASES.get(normalise(col))
        if std:
            rename_map[col] = std
    df.rename(columns=rename_map, inplace=True)

    if "Month" in df.columns:
        df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
        df = df[df["Month"] >= cutoff].copy()

    # ── Compute per-rating counts from Sheet1 ────────────────────────────────
    try:
        s1 = pd.read_excel(filepath, sheet_name="Sheet1", header=0, engine="openpyxl")
        s1.columns = [c.strip() for c in s1.columns]
        s1["Month"]          = pd.to_datetime(s1["Month"], errors="coerce")
        s1["HO Final Rating"] = pd.to_numeric(s1["HO Final Rating"], errors="coerce")
        s1 = s1[s1["Month"] >= cutoff].copy()

        # Helper: count rows per (Asset Type, Month) for a given rating + road-type filter
        def make_lookup(data, rating, road_type=None):
            sub = data[data["HO Final Rating"] == rating]
            if road_type is not None:
                sub = sub[sub["Road Type"] == road_type]
            return sub.groupby(["Asset Type", "Month"]).size().to_dict()

        # Build all lookup dicts
        lookups = {}
        for r in ISSUES_RATINGS:
            lookups[f"Issues_R{r}"] = make_lookup(s1, r)
        for r in MCW_SR_RATINGS:
            lookups[f"MCW_R{r}"] = make_lookup(s1, r, road_type="MCW")
            lookups[f"SR_R{r}"]  = make_lookup(s1, r, road_type="SR")

        if "Asset type" in df.columns and "Month" in df.columns:
            for col_name, lookup in lookups.items():
                df[col_name] = df.apply(
                    lambda row, lk=lookup: lk.get((row["Asset type"], row["Month"]), 0),
                    axis=1
                )
        else:
            for col_name in lookups:
                df[col_name] = 0

    except Exception as e:
        print(f"  [WARN] Could not compute rating counts from Sheet1: {e}")
        for col_name in BACKUP_ISSUES_COLS + BACKUP_MCW_COLS + BACKUP_SR_COLS:
            df[col_name] = None

    # Ensure all expected columns exist
    for col in BACKUP_ALL_COLS:
        if col not in df.columns:
            df[col] = None

    subset = df[BACKUP_ALL_COLS].copy()
    print(f"  Backup : {len(subset)} rows from {Path(filepath).name}")
    return subset


# ── Main ─────────────────────────────────────────────────────────────────────

def run(input_files, output_path):
    print(f"\n{'='*60}")
    print(f"Processing {len(input_files)} file(s)…")
    print(f"Output  → {output_path}")

    print("\n🔍  Scanning files to detect latest month…")
    cutoff, latest = get_cutoff_from_data(input_files)
    print(f"  Latest month found : {latest.strftime('%B %Y')}")
    print(f"  3-month window     : {cutoff.strftime('%B %Y')} → {latest.strftime('%B %Y')}")
    print("="*60)

    sheet1_frames, backup_frames = [], []

    for i, fp in enumerate(input_files, 1):
        print(f"\n[{i}/{len(input_files)}] 📂 {Path(fp).name}")
        sheet1_frames.append(extract_sheet1(fp, cutoff))
        backup_frames.append(extract_backup(fp, cutoff))

    master_sheet1 = (pd.concat(sheet1_frames, ignore_index=True)
                     if sheet1_frames else pd.DataFrame(columns=SHEET1_COL_NAMES))
    master_backup = (pd.concat(backup_frames, ignore_index=True)
                     if backup_frames else pd.DataFrame(columns=BACKUP_ALL_COLS))

    # Sort Master Sheet1
    master_sheet1["Month"] = pd.to_datetime(master_sheet1["Month"], errors="coerce")
    master_sheet1 = master_sheet1.sort_values(
        ["Project Name", "Month"],
        key=lambda x: x.str.strip().str.upper() if x.dtype == object else x,
        ignore_index=True
    )

    # Sort Master Backup
    master_backup = master_backup.sort_values(
        "Project Name",
        key=lambda x: x.str.strip().str.upper(),
        ignore_index=True
    )

    print(f"\n✅  Master Sheet1 : {len(master_sheet1):,} rows")
    print(f"✅  Master Backup  : {len(master_backup):,} rows")
    projects = sorted(master_sheet1["Project Name"].dropna().unique())
    print(f"📊  Projects       : {', '.join(projects)}")

    wb = Workbook()

    # ── Master Sheet1 tab ─────────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Master Sheet1"
    write_df_to_sheet(ws1, master_sheet1)

    # ── Master Backup tab (with grouped 2-row header) ─────────────────────────
    ws2 = wb.create_sheet("Master Backup")
    write_backup_with_grouped_headers(ws2, master_backup)

    wb.save(output_path)
    print(f"\n💾  Saved → {output_path}\n")


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Generate Master Sheet1 & Master Backup from one or more Excel files.",
        formatter_class=argparse.RawTextHelpFormatter,
        epilog="""
Examples:
  python master_sheet_automation.py Jan.xlsx Feb.xlsx --output output_master.xlsx
  python master_sheet_automation.py "C:/project/Excell_merger/" --output output_master.xlsx
        """
    )
    parser.add_argument("inputs", nargs="+", help="Input .xlsx file(s) or folder")
    parser.add_argument("--output", default="output_master.xlsx",
                        help="Output file (default: output_master.xlsx)")
    args = parser.parse_args()

    input_files = resolve_input_files(args.inputs)
    output_resolved = str(Path(args.output).resolve())
    input_files = [f for f in input_files if str(Path(f).resolve()) != output_resolved]

    if not input_files:
        print("ERROR: No valid .xlsx files found.")
        sys.exit(1)

    print(f"\nFound {len(input_files)} file(s):")
    for f in input_files:
        print(f"  • {f}")

    run(input_files, args.output)
