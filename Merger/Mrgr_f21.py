"""
BFHL / APEL Master Merger Script  v3
======================================
Appends a month's COMPUTED.xlsx data into the correct sheets of the master file.

Sheets updated per run:
  Sheet1        — raw row data (all 54 cols) appended, sorted by Month
  Backup sheet  — asset-level summary appended, sorted by Month
  BKP2          — PC/FC/CC rating summary appended
  AST WTG       — new month column-pair (Label | Weight) appended, row-aligned to master
  DIV WGT       — new month column-pair (Division | Weight) appended, row-aligned to master

All other sheets (PCFCCC, Sheet2-9, Abbrevations, etc.) are left untouched.
Original master file is NEVER modified — output saved as <master>_updated.xlsx.

FIXES in v3 (vs v2):
  FIX 1 — CRITICAL: build_backup_rows() now correctly computes the 'Issues' column
           per Asset Type (count of rows where HO Rating is 1 or 5), instead of
           hardcoding np.nan for every new row.
  FIX 2 — Removed dead/confusing double-concat block in Backup sheet processing.
           The old code dropped Month, then redundantly re-concatenated from scratch.
           Now it's a clean single concat → normalise → sort → reset_index.
  FIX 3 — Issues dtype: cast to int before writing (not float NaN) for new rows,
           and fill 0 for asset types with no issues (matching master convention).

Usage:
    python Mrgr_f2.py <COMPUTED.xlsx> <MASTER.xlsx>
    python Mrgr_f2.py                               (opens GUI)

Requirements:
    pip install pandas openpyxl xlsxwriter
"""

import sys, os
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────
# SHEET 1 COLUMNS  (54 cols — must match master exactly)
# ─────────────────────────────────────────────────────────────
SHEET1_COLS = [
    'Project Name', 'Roadaid ID', 'Category', 'Asset Type', 'Direction',
    'Road Type', 'Chainage', 'Parameter', 'Concern Raised', 'SPV Rating',
    'HO Rating', 'HO Remarks', 'Structure Name', 'Method',
    'Signboard type', 'Signboard Classification', 'Placement',
    'SPV Final Rating', 'HO Final Rating', 'Month',
    'Actual Parameter Weightage ', 'P1', 'P2', 'P3',
    'Revised Parameter weightage', 'Final Revised weightage',
    'Max parameter value', 'Parameter O&M Rating', 'Parameter HO Rating',
    'PRM SPV Rating', 'PRM HO rating',
    'Asset PRM SPV Rating', 'Asset PRM HO Rating',
    'Asset Weightage', 'Max Asset weightage', 'SPV ', 'HO',
    'Asset SPV Rating', 'Asset HO Rating', 'AST SPV', 'AST HO',
    'Division SPV', 'Division HO', 'Div Weightage',
    'DIV SPV Rating', 'DIV HO Rating',
    'Project SPV Rating', 'Project HO Rating',
    'Asset ST', 'Division CT', 'Parameter CT ', 'Case type', 'method CT', 'PC/FC/CC',
]

# Computed file uses PC\\FC\\CC — map it to master's PC/FC/CC
COMPUTED_COL_MAP = {'PC\\FC\\CC': 'PC/FC/CC'}

# Backup sheet columns (from master)
BACKUP_COLS = [
    'Category', 'Asset Type', 'Month',
    'Asset SPV Rating', 'Asset HO Rating',
    'Division SPV', 'Division HO', 'Div Weightage',
    'DIV SPV Rating', 'DIV HO Rating',
    'Project SPV Rating', 'Project HO Rating',
    'Project Name', 'AST weightage', 'AST SPV Rating', 'AST HO Rating',
    'Issues',
]

def log(msg): print(msg)


# ─────────────────────────────────────────────────────────────
# MONTH HELPERS
# ─────────────────────────────────────────────────────────────
def parse_month_to_timestamp(val):
    """
    Parse any month-like value to a pandas Timestamp (first of that month).
    Handles:  Timestamp, datetime, 'April 2026', 'Apr 2026', '03-2026',
              '2026-03-01', Excel date serials, etc.
    Returns pd.NaT if unparseable.
    """
    if pd.isna(val) if not isinstance(val, str) else False:
        return pd.NaT
    # Already a Timestamp / datetime
    ts = pd.to_datetime(val, errors='coerce')
    if pd.notna(ts):
        # Normalise to the 1st of that month
        return ts.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    return pd.NaT


def normalise_month_to_ts(series):
    """
    Normalise an entire pandas Series of month values to Timestamps (1st of month).
    Unparseable values become NaT.
    """
    return series.apply(parse_month_to_timestamp)


def month_str(ts):
    """Return 'Month YYYY' display string from a Timestamp."""
    return ts.strftime('%B %Y') if pd.notna(ts) else ''


def month_already_exists(existing_ts_series, new_ts):
    """Check if a month (by YYYY-MM) already exists in the master."""
    new_ym = new_ts.strftime('%Y-%m')
    for ts in existing_ts_series.dropna():
        if pd.notna(ts) and ts.strftime('%Y-%m') == new_ym:
            return True
    return False


# ─────────────────────────────────────────────────────────────
# BACKUP / BKP2 BUILDERS
# ─────────────────────────────────────────────────────────────
def build_backup_rows(comp_df, month_ts):
    """
    Build Backup sheet rows from computed Main Output.

    FIX 1: Issues column is now computed per Asset Type as the count of rows
    where HO Rating is 1 or 5 (same logic as R2_modified2 write_output()
    'Asset Weights Used' sheet). Previously hardcoded as np.nan for all rows.
    """
    # Compute Issues per Asset Type: count rows where HO Rating is 1 or 5
    ho_raw = pd.to_numeric(comp_df.get('HO Rating', pd.Series(np.nan, index=comp_df.index)), errors='coerce')
    issues_mask = ho_raw.isin([1, 5])
    issues_count = comp_df[issues_mask].groupby('Asset Type').size()  # Series: AssetType → count

    grp = comp_df.groupby(['Category', 'Asset Type'], as_index=False).agg(
        Asset_SPV_Rating   = ('Asset SPV Rating', 'first'),
        Asset_HO_Rating    = ('Asset HO Rating',  'first'),
        Division_SPV       = ('Division SPV',      'first'),
        Division_HO        = ('Division HO',       'first'),
        Div_Weightage      = ('Div Weightage',     'first'),
        DIV_SPV_Rating     = ('DIV SPV Rating',    'first'),
        DIV_HO_Rating      = ('DIV HO Rating',     'first'),
        Project_SPV_Rating = ('Project SPV Rating','first'),
        Project_HO_Rating  = ('Project HO Rating', 'first'),
        Project_Name       = ('Project Name',      'first'),
        AST_weightage      = ('Asset Weightage',   'first'),
        AST_SPV_Rating     = ('AST SPV',           'first'),
        AST_HO_Rating      = ('AST HO',            'first'),
    )
    rows = []
    for _, r in grp.iterrows():
        # FIX 1: look up issues for this Asset Type; default to 0 (not NaN)
        issues = int(issues_count.get(r['Asset Type'], 0))
        rows.append([
            r['Category'], r['Asset Type'],
            month_ts,                          # store as Timestamp (matches master)
            r['Asset_SPV_Rating'], r['Asset_HO_Rating'],
            r['Division_SPV'], r['Division_HO'], r['Div_Weightage'],
            r['DIV_SPV_Rating'], r['DIV_HO_Rating'],
            r['Project_SPV_Rating'], r['Project_HO_Rating'],
            r['Project_Name'], r['AST_weightage'],
            r['AST_SPV_Rating'], r['AST_HO_Rating'],
            issues,                            # FIX 1: real count, not np.nan
        ])
    return rows


def build_bkp2_rows(comp_df, project_name, month_ts, case_no):
    """Build BKP2 summary rows (PC / FC / CC / total) for the new month."""
    pc_col = 'PC\\FC\\CC' if 'PC\\FC\\CC' in comp_df.columns else 'PC/FC/CC'
    rows = []
    for desc in ['PC', 'FC', 'CC']:
        sub = comp_df[comp_df[pc_col] == desc]
        prm_ho  = sub['Parameter HO Rating'].mean()  if len(sub) else np.nan
        prm_spv = sub['Parameter O&M Rating'].mean() if len(sub) else np.nan
        ho_cnt  = int((sub['HO Rating'].notna() & (sub['HO Rating'] != sub['SPV Rating'])).sum()) if len(sub) else 0
        cnt     = len(sub)
        rows.append([project_name, month_ts, desc, prm_ho, prm_spv, ho_cnt, cnt, case_no])
    # Total row
    tot_ho  = int((comp_df['HO Rating'] == 10).sum())
    tot_cnt = len(comp_df)
    rows.append([project_name, month_ts, np.nan, np.nan, np.nan, tot_ho, tot_cnt, case_no])
    return rows


# ─────────────────────────────────────────────────────────────
# WTG SHEET HELPERS
# ─────────────────────────────────────────────────────────────
def read_wtg_sheet_structure(ws):
    """
    Read an AST WTG or DIV WGT sheet and return:
      master_labels : ordered list of label strings from column 1 (rows 2+)
      weight_scale  : 'decimal' if weights are stored as 0–1 fractions,
                      'percent' if stored as 0–100 values

    Sheet structure (1-based openpyxl indexing):
      Row 1 : month headers in EVEN columns (2, 4, 6, ...), odd cols are blank
      Row 2+ : [label, weight_m1, label, weight_m2, ...] — label repeats each month
               col 1 (odd) = labels; col 2 (even) = weights for month 1, etc.
    """
    max_row = ws.max_row

    # Labels live in col 1, rows 2+
    master_labels = []
    for r in range(2, max_row + 1):
        v = ws.cell(r, 1).value
        if v is not None:
            master_labels.append(str(v))

    # Detect weight scale from col 2 (first weight column)
    sample_weights = []
    for r in range(2, min(max_row + 1, 12)):
        v = ws.cell(r, 2).value
        if v is not None:
            try:
                sample_weights.append(float(v))
            except (TypeError, ValueError):
                pass

    weight_scale = 'percent' if sample_weights and max(sample_weights) > 1.0 else 'decimal'
    return master_labels, weight_scale


def build_aligned_wtg_pairs(new_pairs, master_labels, weight_scale):
    """
    Align new (label, weight) pairs to the master label row order.

    Rules:
      1. Every label already in master_labels is placed in the SAME row position.
         Matching is case-insensitive / whitespace-normalised.
      2. New labels not present in master are appended below in alphabetical order.
      3. Labels in master but absent from new data receive np.nan (blank cell).
      4. Weights are converted to match the master's weight_scale:
           master 'decimal' (0–1)  ← incoming percent  → divide by 100
           master 'percent' (0–100) ← incoming decimal  → multiply by 100
           same scale               → no conversion

    Returns:
      aligned_labels  : ordered label strings
      aligned_weights : corresponding weight values (matching master scale)
    """
    def norm(s):
        return str(s).strip().lower()

    new_lookup = {norm(label): weight for label, weight in new_pairs}

    raw_weights = [w for _, w in new_pairs if w is not None and not (isinstance(w, float) and np.isnan(w))]
    if raw_weights:
        incoming_scale = 'percent' if max(raw_weights) > 1.0 else 'decimal'
    else:
        incoming_scale = weight_scale

    def convert(w):
        if w is None or (isinstance(w, float) and np.isnan(w)):
            return np.nan
        w = float(w)
        if incoming_scale == 'decimal' and weight_scale == 'percent':
            return round(w * 100, 4)
        if incoming_scale == 'percent' and weight_scale == 'decimal':
            return round(w / 100, 6)
        return w

    aligned_labels  = []
    aligned_weights = []
    placed_keys     = set()

    for label in master_labels:
        key = norm(label)
        aligned_labels.append(label)
        if key in new_lookup:
            aligned_weights.append(convert(new_lookup[key]))
            placed_keys.add(key)
        else:
            aligned_weights.append(np.nan)

    extras = sorted(
        [(label, weight) for label, weight in new_pairs if norm(label) not in placed_keys],
        key=lambda x: norm(x[0])
    )
    for label, weight in extras:
        aligned_labels.append(label)
        aligned_weights.append(convert(weight))

    return aligned_labels, aligned_weights


# ─────────────────────────────────────────────────────────────
# MAIN MERGE
# ─────────────────────────────────────────────────────────────
def merge(computed_path, master_path, case_no=None):
    log(f"\n{'='*65}")
    log(f"Computed : {os.path.basename(computed_path)}")
    log(f"Master   : {os.path.basename(master_path)}")
    log(f"{'='*65}")

    # ── Load computed ────────────────────────────────────────
    log("\n[1/6] Loading computed file...")
    comp_df = pd.read_excel(computed_path, sheet_name='Main Output')
    log(f"  Rows: {len(comp_df):,}  |  Cols: {len(comp_df.columns)}")

    comp_df.rename(columns=COMPUTED_COL_MAP, inplace=True)
    comp_df.drop(columns=[c for c in comp_df.columns if str(c).startswith('Unnamed')], inplace=True)

    # Parse month robustly to Timestamp (handles '03-2026', Timestamp, string, etc.)
    month_ts = parse_month_to_timestamp(comp_df['Month'].dropna().iloc[0])
    if pd.isna(month_ts):
        log("  ERROR: Could not detect month from computed file."); return None

    month_label = month_str(month_ts)
    log(f"  Month detected: {month_label} ({month_ts.date()})")

    # Store Month as Timestamp in comp_df to keep dtype consistent with master
    comp_df['Month'] = month_ts

    project_name = comp_df['Project Name'].dropna().iloc[0] if 'Project Name' in comp_df.columns else ''
    log(f"  Project: {project_name}")

    # ── Load master ──────────────────────────────────────────
    log("\n[2/6] Loading master file...")
    master_df = pd.read_excel(master_path, sheet_name='Sheet1')
    # Master's last col may be 'Unnamed: 53' — rename to PC/FC/CC
    master_df.rename(columns={'Unnamed: 53': 'PC/FC/CC'}, inplace=True)

    backup_df = pd.read_excel(master_path, sheet_name='Backup sheet')
    bkp2_df   = pd.read_excel(master_path, sheet_name='BKP2')
    log(f"  Sheet1 rows      : {len(master_df):,}")
    log(f"  Backup sheet rows: {len(backup_df):,}")
    log(f"  BKP2 rows        : {len(bkp2_df):,}")

    # Normalise master Month col to Timestamps
    master_df['Month'] = normalise_month_to_ts(master_df['Month'])
    existing_months_ts = master_df['Month'].dropna()
    log(f"  Months in master : {sorted(set(ts.strftime('%Y-%m') for ts in existing_months_ts))}")

    if month_already_exists(existing_months_ts, month_ts):
        log(f"  ⚠️  WARNING: {month_label} already exists in Sheet1 — will be duplicated!")

    # ── Sheet1 — append and sort ─────────────────────────────
    log("\n[3/6] Updating Sheet1...")
    missing = [c for c in SHEET1_COLS if c not in comp_df.columns]
    if missing:
        log(f"  ⚠️  Missing cols in computed (will be blank): {missing}")
    for c in SHEET1_COLS:
        if c not in comp_df.columns:
            comp_df[c] = np.nan

    new_rows = comp_df[SHEET1_COLS].copy()
    combined = pd.concat([master_df.reindex(columns=SHEET1_COLS), new_rows], ignore_index=True)

    # Normalise ALL Month values to Timestamps then sort
    combined['Month'] = normalise_month_to_ts(combined['Month'])
    combined.sort_values('Month', ascending=True, inplace=True)
    combined.reset_index(drop=True, inplace=True)
    log(f"  Sheet1 rows after merge: {len(combined):,}")

    # ── Backup sheet — append and sort ───────────────────────
    log("\n[4/6] Updating Backup sheet...")
    new_backup    = build_backup_rows(comp_df, month_ts)
    backup_new_df = pd.DataFrame(new_backup, columns=BACKUP_COLS)

    # Align backup_df columns (handle whether master has 'Issues' or 'Unnamed: 16')
    if 'Unnamed: 16' in backup_df.columns:
        backup_df.rename(columns={'Unnamed: 16': 'Issues'}, inplace=True)

    # FIX 2: Single clean concat → normalise → sort (removed duplicate/dead code block)
    backup_combined = pd.concat([backup_df, backup_new_df], ignore_index=True)
    backup_combined['Month'] = normalise_month_to_ts(backup_combined['Month'])
    backup_combined.sort_values('Month', ascending=True, inplace=True)
    backup_combined.reset_index(drop=True, inplace=True)
    log(f"  Backup rows after merge: {len(backup_combined):,}")

    # ── BKP2 — append ────────────────────────────────────────
    log("\n[5/6] Updating BKP2...")
    if case_no is None:
        case_no = np.nan
    new_bkp2    = build_bkp2_rows(comp_df, project_name, month_ts, case_no)
    bkp2_new_df = pd.DataFrame(new_bkp2, columns=bkp2_df.columns[:8])
    bkp2_combined = pd.concat([bkp2_df, bkp2_new_df], ignore_index=True)

    # Normalise BKP2 Date column to Timestamps (master stores Timestamps)
    date_col = bkp2_combined.columns[1]
    bkp2_combined[date_col] = normalise_month_to_ts(bkp2_combined[date_col])
    bkp2_combined.sort_values(date_col, ascending=True, inplace=True)
    bkp2_combined.reset_index(drop=True, inplace=True)
    log(f"  BKP2 rows after merge: {len(bkp2_combined):,}")

    # ── Output path ──────────────────────────────────────────
    base = os.path.splitext(os.path.basename(master_path))[0]
    # Try computed file's directory first; fall back to current working directory
    for candidate in [os.path.dirname(os.path.abspath(computed_path)),
                      os.path.dirname(os.path.abspath(master_path)),
                      os.getcwd()]:
        if os.access(candidate, os.W_OK):
            out_dir = candidate
            break
    else:
        out_dir = os.getcwd()
    out_path = os.path.join(out_dir, base + '_updated.xlsx')

    # ── Write Sheet1 / Backup sheet / BKP2 via xlsxwriter ───
    log(f"\n[6/6] Writing output...")
    log(f"  Output → {out_path}")

    with pd.ExcelWriter(out_path, engine='xlsxwriter', datetime_format='yyyy-mm-dd') as writer:
        wb = writer.book
        hdr_fmt = wb.add_format({
            'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#1F497D',
            'font_name': 'Arial', 'font_size': 9,
            'align': 'center', 'valign': 'vcenter', 'text_wrap': True,
        })
        dat_fmt = wb.add_format({
            'font_name': 'Arial', 'font_size': 9,
            'align': 'center', 'valign': 'vcenter',
        })
        # Dedicated date format so Month/Date cols render as dates not strings
        date_fmt = wb.add_format({
            'font_name': 'Arial', 'font_size': 9,
            'align': 'center', 'valign': 'vcenter',
            'num_format': 'mmmm yyyy',
        })

        def write_sheet(df, sheet_name, date_cols=None, row_height=30, autofilter=False):
            date_cols = date_cols or []
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(df.columns):
                ws.write(0, i, col, hdr_fmt)
                col_fmt = date_fmt if col in date_cols else dat_fmt
                ws.set_column(i, i, min(max(len(str(col)), 10) + 2, 30), col_fmt)
            ws.set_row(0, row_height)
            ws.freeze_panes(1, 0)
            if autofilter:
                ws.autofilter(0, 0, len(df), len(df.columns) - 1)

        write_sheet(combined,        'Sheet1',       date_cols=['Month'], row_height=40, autofilter=True)
        write_sheet(backup_combined, 'Backup sheet', date_cols=['Month'], row_height=30)
        write_sheet(bkp2_combined,   'BKP2',         date_cols=[date_col], row_height=30)

    # ── Copy preserved sheets; update AST WTG / DIV WGT ─────
    wb_out = load_workbook(out_path)
    wb_mas = load_workbook(master_path, read_only=True, data_only=True)

    # Pre-build new weight pairs (scale detection handled inside build_aligned_wtg_pairs)
    ast_new_pairs = list(
        comp_df.groupby('Asset Type')['Asset Weightage']
        .first().reset_index()
        .itertuples(index=False, name=None)
    )
    div_new_pairs = list(
        comp_df.groupby('Category')['Div Weightage']
        .first().reset_index()
        .itertuples(index=False, name=None)
    )

    preserve_sheets = [s for s in wb_mas.sheetnames
                       if s not in ('Sheet1', 'Backup sheet', 'BKP2')]
    log(f"  Preserving sheets: {preserve_sheets}")

    for sname in preserve_sheets:
        ws_src = wb_mas[sname]
        ws_dst = wb_out.create_sheet(title=sname)

        # Copy master sheet verbatim (values only)
        for row in ws_src.iter_rows(values_only=True):
            ws_dst.append(list(row) if row else [])

        # Normalise existing date headers in row 1 to Timestamps
        # (keeps AST WTG / DIV WGT header dates as proper Excel dates)
        for c in range(1, ws_dst.max_column + 1):
            cell = ws_dst.cell(1, c)
            if cell.value is not None:
                ts = parse_month_to_timestamp(cell.value)
                if pd.notna(ts):
                    cell.value = ts  # store as datetime for Excel date rendering

        # ── AST WTG ───────────────────────────────────────────
        if sname == 'AST WTG':
            master_labels, weight_scale = read_wtg_sheet_structure(ws_src)
            aligned_labels, aligned_weights = build_aligned_wtg_pairs(
                ast_new_pairs, master_labels, weight_scale
            )
            # Sheet layout: header at EVEN cols (weight col), label at ODD cols.
            # After max_col cols the next pair occupies cols (max_col+1, max_col+2).
            label_col  = ws_dst.max_column + 1
            weight_col = ws_dst.max_column + 2

            # Month header goes in the WEIGHT column (even) to match existing pattern
            ws_dst.cell(row=1, column=weight_col).value = month_ts

            for i, (label, weight) in enumerate(zip(aligned_labels, aligned_weights)):
                ws_dst.cell(row=i + 2, column=label_col).value  = label
                ws_dst.cell(row=i + 2, column=weight_col).value = (
                    None if (isinstance(weight, float) and np.isnan(weight)) else weight
                )

            extra_count = len(aligned_labels) - len(master_labels)
            log(f"  AST WTG: {len(master_labels)} existing rows aligned"
                + (f", {extra_count} new asset(s) appended below" if extra_count > 0 else "")
                + f" — scale: {weight_scale}")

        # ── DIV WGT ───────────────────────────────────────────
        elif sname == 'DIV WGT':
            master_labels, weight_scale = read_wtg_sheet_structure(ws_src)
            aligned_labels, aligned_weights = build_aligned_wtg_pairs(
                div_new_pairs, master_labels, weight_scale
            )
            label_col  = ws_dst.max_column + 1
            weight_col = ws_dst.max_column + 2

            ws_dst.cell(row=1, column=weight_col).value = month_ts

            for i, (label, weight) in enumerate(zip(aligned_labels, aligned_weights)):
                ws_dst.cell(row=i + 2, column=label_col).value  = label
                ws_dst.cell(row=i + 2, column=weight_col).value = (
                    None if (isinstance(weight, float) and np.isnan(weight)) else weight
                )

            extra_count = len(aligned_labels) - len(master_labels)
            log(f"  DIV WGT: {len(master_labels)} existing rows aligned"
                + (f", {extra_count} new division(s) appended below" if extra_count > 0 else "")
                + f" — scale: {weight_scale}")

    wb_mas.close()
    wb_out.save(out_path)

    log(f"\n{'='*65}")
    log(f"DONE!")
    log(f"  Master rows before : {len(master_df):,}")
    log(f"  New rows added      : {len(new_rows):,}")
    log(f"  Master rows after   : {len(combined):,}")
    log(f"  Month added         : {month_label}")
    log(f"  Saved to            : {out_path}")
    log(f"{'='*65}\n")
    return out_path


# ─────────────────────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────────────────────
def run_gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, scrolledtext, messagebox, ttk
    except ImportError:
        print("tkinter not available. Run: python Mrgr_f2.py <computed.xlsx> <master.xlsx>")
        return

    root = tk.Tk()
    root.title("Master File Merger v3")
    root.geometry("820x580")
    root.configure(bg='#2b2b2b')

    tk.Label(root, text="Master File Merger v3 — Append Computed Month into Master",
             font=('Arial', 13, 'bold'), fg='white', bg='#2b2b2b').pack(pady=10)
    tk.Label(root,
             text="Updates: Sheet1 · Backup sheet · BKP2 · AST WTG · DIV WGT  |  All other sheets preserved",
             font=('Arial', 9), fg='#aaaaaa', bg='#2b2b2b').pack()

    log_area = scrolledtext.ScrolledText(root, width=96, height=18,
                                          font=('Consolas', 9), bg='#1e1e1e', fg='#d4d4d4')
    log_area.pack(padx=10, pady=8)

    computed_var = tk.StringVar()
    master_var   = tk.StringVar()

    def gui_log(msg):
        log_area.insert(tk.END, msg + '\n')
        log_area.see(tk.END)
        root.update()

    def pick(var, lbl, title):
        path = filedialog.askopenfilename(title=title,
                   filetypes=[('Excel files', '*.xlsx'), ('All files', '*.*')])
        if path:
            var.set(path)
            lbl.config(text=os.path.basename(path), fg='#90ee90')

    bf    = tk.Frame(root, bg='#2b2b2b'); bf.pack(pady=4)
    c_lbl = tk.Label(bf, text="No file selected", fg='#aaaaaa', bg='#2b2b2b', font=('Arial', 9))
    m_lbl = tk.Label(bf, text="No file selected", fg='#aaaaaa', bg='#2b2b2b', font=('Arial', 9))

    tk.Button(bf, text="📊  Select Computed File  (COMPUTED.xlsx)",
              command=lambda: pick(computed_var, c_lbl, "Select Computed Excel file"),
              font=('Arial', 10, 'bold'), bg='#0078d4', fg='white',
              padx=12, pady=6, relief='flat', cursor='hand2').grid(row=0, column=0, padx=6, pady=4)
    c_lbl.grid(row=0, column=1, padx=6, sticky='w')

    tk.Button(bf, text="📁  Select Master File  (BFHL / APEL master)",
              command=lambda: pick(master_var, m_lbl, "Select Master Excel file"),
              font=('Arial', 10, 'bold'), bg='#555555', fg='white',
              padx=12, pady=6, relief='flat', cursor='hand2').grid(row=1, column=0, padx=6, pady=4)
    m_lbl.grid(row=1, column=1, padx=6, sticky='w')

    case_frame = tk.Frame(root, bg='#2b2b2b'); case_frame.pack(pady=2)
    tk.Label(case_frame, text="Case No (optional):", font=('Arial', 9), fg='#aaaaaa', bg='#2b2b2b').grid(row=0, column=0, padx=6)
    case_var = tk.StringVar()
    tk.Entry(case_frame, textvariable=case_var, width=8, font=('Arial', 10)).grid(row=0, column=1, padx=4)

    def do_merge():
        cp, mp = computed_var.get(), master_var.get()
        if not cp or not mp:
            messagebox.showwarning("Missing files", "Please select both files first.")
            return
        case_no_val = None
        try:
            case_no_val = float(case_var.get()) if case_var.get().strip() else None
        except ValueError:
            pass
        log_area.delete(1.0, tk.END)
        import builtins
        orig = builtins.print
        builtins.print = gui_log
        try:
            result = merge(cp, mp, case_no=case_no_val)
        finally:
            builtins.print = orig
        if result:
            if messagebox.askyesno("Done!", "Merge complete!\n\nOpen output folder?"):
                import subprocess, platform
                folder = os.path.dirname(os.path.abspath(result))
                if   platform.system() == "Windows": subprocess.Popen(f'explorer "{folder}"')
                elif platform.system() == "Darwin":  subprocess.Popen(["open", folder])
                else:                                subprocess.Popen(["xdg-open", folder])

    tk.Button(root, text="⚙️  Merge Now", command=do_merge,
              font=('Arial', 12, 'bold'), bg='#e74c3c', fg='white',
              padx=20, pady=8, relief='flat', cursor='hand2').pack(pady=6)

    root.mainloop()


if __name__ == '__main__':
    if len(sys.argv) >= 3:
        case = float(sys.argv[3]) if len(sys.argv) > 3 else None
        merge(sys.argv[1], sys.argv[2], case_no=case)
    elif len(sys.argv) == 1:
        run_gui()
    else:
        print(__doc__)
