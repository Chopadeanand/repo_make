"""
Master Sheet GUI  —  Two-Step Pipeline
=======================================
Run with:  python master_sheet_gui.py

Step 1 — Merge all input xlsx files into a FOLDER of CSVs (no row limit):
    merged_folder/
        Sheet1.csv          ← can hold 3M+ rows, open in Google Sheets / Rows.so / Power BI
        PCFCCC.csv
        BKP2.csv
        Backup sheet.csv

Step 2 — Read from that CSV folder and produce output_master.xlsx with:
    Master Sheet1  — cols A,C,D,H,R,S,T filtered to last 3 months
    Master Backup  — 15 flat columns with per-rating issue counts
"""

import os
import sys
import threading
from pathlib import Path
from datetime import datetime
from dateutil.relativedelta import relativedelta

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# ══════════════════════════════════════════════════════════════════
#  CONSTANTS
# ══════════════════════════════════════════════════════════════════

SHEET1_DROP_IDX = set(range(20, 33))   # Columns U→AG (0-based)

MASTER_SHEET1_COLS = {
    "A": "Project Name", "C": "Category",  "D": "Asset Type",
    "H": "Parameter",    "R": "SPV Final Rating",
    "S": "HO Final Rating", "T": "Month",
}
MASTER_SHEET1_COL_NAMES = list(MASTER_SHEET1_COLS.values())

BACKUP_BASE_COLS = ["Project Name", "Category", "Asset type", "Division HO", "Project HO"]
ISSUES_DF_COLS   = ["Issues_R0",  "Issues_R1",  "Issues_R5",  "Issues_R10"]
MCW_DF_COLS      = ["MCW_R1",     "MCW_R5",     "MCW_R10"]
SR_DF_COLS       = ["SR_R1",      "SR_R5",      "SR_R10"]
BACKUP_ALL_COLS  = BACKUP_BASE_COLS + ISSUES_DF_COLS + MCW_DF_COLS + SR_DF_COLS

BACKUP_FLAT_HEADERS = (
    BACKUP_BASE_COLS
    + ["Issues (0)", "Issues (1)", "Issues (5)", "Issues (10)"]
    + ["Issues MCW (1)", "Issues MCW (5)", "Issues MCW (10)"]
    + ["Issues SR (1)",  "Issues SR (5)",  "Issues SR (10)"]
)

BACKUP_COL_ALIASES = {
    "project name":      "Project Name",
    "category":          "Category",
    "asset type":        "Asset type",
    "division ho":       "Division HO",
    "division_ho":       "Division HO",
    "project ho":        "Project HO",
    "project ho rating": "Project HO",
}

# CSV filenames inside the merged folder
CSV_SHEET1  = "Sheet1.csv"
CSV_PCF     = "PCFCCC.csv"
CSV_BKP2    = "BKP2.csv"
CSV_BACKUP  = "Backup sheet.csv"


# ══════════════════════════════════════════════════════════════════
#  SHARED HELPERS
# ══════════════════════════════════════════════════════════════════

def normalise(name):
    return str(name).strip().lower().replace("-", " ").replace("_", " ")


def style_header_row(ws, n_cols):
    fill   = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    font   = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    thin   = Side(style="thin", color="FFFFFF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill, cell.font, cell.border = fill, font, border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_data_rows(ws, start_row, n_cols):
    fill_a = PatternFill("solid", start_color="DDEEFF", end_color="DDEEFF")
    fill_b = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    font   = Font(name="Arial", size=9)
    for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=n_cols):
        fill = fill_a if row[0].row % 2 == 0 else fill_b
        for cell in row:
            cell.fill, cell.font = fill, font
            cell.alignment = Alignment(vertical="center")


def auto_col_width(ws, n_cols):
    for col in range(1, n_cols + 1):
        letter  = get_column_letter(col)
        max_len = max((len(str(c.value or "")) for c in ws[letter]), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 40)


def write_df_to_sheet(ws, df):
    """Styled writer — used only for Master Excel (small filtered data)."""
    for c, h in enumerate(df.columns, 1):
        ws.cell(row=1, column=c, value=h)
    for r, row in enumerate(df.itertuples(index=False), 2):
        for c, val in enumerate(row, 1):
            try:
                if pd.isna(val): val = None
            except Exception:
                pass
            if isinstance(val, pd.Timestamp):
                val = val.strftime("%Y-%m-%d")
            ws.cell(row=r, column=c, value=val)
    style_header_row(ws, len(df.columns))
    style_data_rows(ws, 2, len(df.columns))
    auto_col_width(ws, len(df.columns))
    ws.freeze_panes = "A2"


def write_backup_sheet(ws, df):
    """Flat colour-coded single-row header for Master Backup tab."""
    DARK_BLUE  = "1F4E79"
    ISSUES_COL = "C55A11"
    MCW_COL    = "375623"
    SR_COL     = "833C00"
    _B = len(BACKUP_BASE_COLS)
    _I = len(ISSUES_DF_COLS)
    _M = len(MCW_DF_COLS)

    thin   = Side(style="thin", color="FFFFFF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr_colour(i):
        if i < _B:           return DARK_BLUE
        if i < _B + _I:      return ISSUES_COL
        if i < _B + _I + _M: return MCW_COL
        return SR_COL

    for c_idx, label in enumerate(BACKUP_FLAT_HEADERS, 1):
        bg   = hdr_colour(c_idx - 1)
        cell = ws.cell(row=1, column=c_idx, value=label)
        cell.fill      = PatternFill("solid", start_color=bg, end_color=bg)
        cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border

    fill_a    = PatternFill("solid", start_color="DDEEFF", end_color="DDEEFF")
    fill_b    = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    data_font = Font(name="Arial", size=9)
    for r_idx, row_data in enumerate(df[BACKUP_ALL_COLS].itertuples(index=False), 2):
        fill = fill_a if (r_idx % 2 == 0) else fill_b
        for c_idx, val in enumerate(row_data, 1):
            try:
                if pd.isna(val): val = None
            except Exception:
                pass
            if isinstance(val, pd.Timestamp):
                val = val.strftime("%Y-%m-%d")
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.fill, cell.font = fill, data_font
            cell.alignment = Alignment(vertical="center")

    auto_col_width(ws, len(BACKUP_FLAT_HEADERS))
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22


# ══════════════════════════════════════════════════════════════════
#  STEP 1 — BUILD MERGED CSVs
# ══════════════════════════════════════════════════════════════════

def read_sheet1(filepath, log):
    """Read Sheet1, drop cols U→AG, return DataFrame."""
    try:
        try:
            df = pd.read_excel(filepath, sheet_name="Sheet1", header=0, engine="calamine")
        except Exception:
            df = pd.read_excel(filepath, sheet_name="Sheet1", header=0, engine="openpyxl")
    except Exception as e:
        log(f"  ⚠ Sheet1 not found in {Path(filepath).name}: {e}")
        return pd.DataFrame()
    keep_idx = [i for i in range(len(df.columns)) if i not in SHEET1_DROP_IDX]
    df = df.iloc[:, keep_idx].copy()
    if "Project Name" in df.columns:
        df["Project Name"] = df["Project Name"].astype(str).str.strip()
        df = df[df["Project Name"].str.len() > 0]
    if "Month" in df.columns:
        df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
    log(f"  Sheet1         : {len(df):>7,} rows  |  {len(df.columns)} cols")
    return df


def read_simple_sheet(filepath, sheet_name, log):
    """Stream any sheet into a DataFrame without loading it all at once."""
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            wb.close()
            return pd.DataFrame()
        ws   = wb[sheet_name]
        rows = ws.iter_rows(values_only=True)
        header_row = next(rows, None)
        if header_row is None:
            wb.close()
            return pd.DataFrame()
        headers = [str(h).strip() if h is not None else f"_col{i}"
                   for i, h in enumerate(header_row)]
        data = []
        for row in rows:
            data.append(row)
            if len(data) % 200_000 == 0:
                log(f"    … {len(data):,} rows read from {sheet_name}")
        wb.close()
        df = pd.DataFrame(data, columns=headers)
        log(f"  {sheet_name:<16}: {len(df):>7,} rows")
        return df
    except Exception as e:
        log(f"  ⚠ Could not read '{sheet_name}' from {Path(filepath).name}: {e}")
        return pd.DataFrame()


def save_csv(df, folder, filename, log):
    """Save DataFrame to CSV inside the merged folder."""
    if df.empty:
        log(f"  (skipping {filename} — no data)")
        return
    out = Path(folder) / filename
    df.to_csv(out, index=False, encoding="utf-8-sig")
    size_mb = out.stat().st_size / 1_048_576
    log(f"  💾 {filename:<22} → {len(df):,} rows  ({size_mb:.1f} MB)")


def build_merged_csvs(input_files, merged_folder, log):
    log(f"\n{'─'*50}")
    log(f"STEP 1 — Building Merged CSVs")
    log(f"Folder → {merged_folder}")
    log(f"{'─'*50}")

    Path(merged_folder).mkdir(parents=True, exist_ok=True)

    s1_frames, pcf_frames, bkp2_frames, backup_frames = [], [], [], []

    for i, fp in enumerate(input_files, 1):
        log(f"\n[{i}/{len(input_files)}] 📂 {Path(fp).name}")
        s1_frames.append(read_sheet1(fp, log))
        pcf_frames.append(read_simple_sheet(fp, "PCFCCC", log))
        bkp2_frames.append(read_simple_sheet(fp, "BKP2", log))
        backup_frames.append(read_simple_sheet(fp, "Backup sheet", log))

    def stack(frames):
        frames = [f for f in frames if not f.empty]
        return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

    log("\n  Stacking frames…")
    merged_s1     = stack(s1_frames)
    merged_pcf    = stack(pcf_frames)
    merged_bkp2   = stack(bkp2_frames)
    merged_backup = stack(backup_frames)

    # Sort Sheet1 by Project Name → Month
    if not merged_s1.empty and "Month" in merged_s1.columns:
        merged_s1["Month"] = pd.to_datetime(merged_s1["Month"], errors="coerce")
        sort_cols = ["Project Name", "Month"] if "Project Name" in merged_s1.columns else ["Month"]
        merged_s1 = merged_s1.sort_values(
            sort_cols,
            key=lambda x: x.str.strip().str.upper() if x.dtype == object else x,
            ignore_index=True
        )

    log(f"\n  Total rows:")
    log(f"  Sheet1         : {len(merged_s1):,}")
    log(f"  PCFCCC         : {len(merged_pcf):,}")
    log(f"  BKP2           : {len(merged_bkp2):,}")
    log(f"  Backup sheet   : {len(merged_backup):,}")

    log("\n  Saving CSVs…")
    save_csv(merged_s1,     merged_folder, CSV_SHEET1, log)
    save_csv(merged_pcf,    merged_folder, CSV_PCF,    log)
    save_csv(merged_bkp2,   merged_folder, CSV_BKP2,   log)
    save_csv(merged_backup, merged_folder, CSV_BACKUP,  log)

    log(f"\n✅  Merged CSVs saved in → {merged_folder}")
    log(f"    Open any CSV in Google Sheets, Rows.so, Power BI, or Excel")


# ══════════════════════════════════════════════════════════════════
#  STEP 2 — BUILD MASTER EXCEL FROM MERGED CSVs
# ══════════════════════════════════════════════════════════════════

def get_cutoff_from_csv(merged_folder):
    """Find latest month in Sheet1.csv to set 3-month window."""
    try:
        csv_path = Path(merged_folder) / CSV_SHEET1
        df = pd.read_csv(csv_path, usecols=["Month"], dtype=str)
        df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
        latest = df["Month"].max()
    except Exception:
        latest = pd.Timestamp(datetime.today())
    latest = latest.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    cutoff = (latest - relativedelta(months=2)).replace(
        day=1, hour=0, minute=0, second=0, microsecond=0)
    return cutoff, latest


def build_master_sheet1(merged_folder, cutoff, log):
    try:
        csv_path = Path(merged_folder) / CSV_SHEET1
        df = pd.read_csv(csv_path, dtype=str)
    except Exception as e:
        log(f"  ⚠ Could not read {CSV_SHEET1}: {e}")
        return pd.DataFrame(columns=MASTER_SHEET1_COL_NAMES)

    all_cols = list(df.columns)
    selected = []
    for letter, name in MASTER_SHEET1_COLS.items():
        idx = ord(letter.upper()) - ord("A")
        if idx < len(all_cols):
            selected.append(all_cols[idx])
        else:
            df[name] = None
            selected.append(name)

    subset = df[selected].copy()
    subset.columns = MASTER_SHEET1_COL_NAMES
    subset["Project Name"] = subset["Project Name"].astype(str).str.strip()
    subset = subset[subset["Project Name"].str.len() > 0]
    subset["Month"] = pd.to_datetime(subset["Month"], errors="coerce")
    filtered = subset[subset["Month"] >= cutoff].copy()
    log(f"  Master Sheet1  : {len(df):,} merged rows → {len(filtered):,} rows (3-month window)")
    return filtered


def build_master_backup(merged_folder, cutoff, log):
    # Read Backup sheet CSV
    try:
        csv_path = Path(merged_folder) / CSV_BACKUP
        df = pd.read_csv(csv_path, dtype=str)
    except Exception as e:
        log(f"  ⚠ Could not read {CSV_BACKUP}: {e}")
        return pd.DataFrame(columns=BACKUP_ALL_COLS)

    rename_map = {col: BACKUP_COL_ALIASES[normalise(col)]
                  for col in df.columns if normalise(col) in BACKUP_COL_ALIASES}
    df.rename(columns=rename_map, inplace=True)

    if "Month" in df.columns:
        df["Month"] = pd.to_datetime(df["Month"], errors="coerce")
        df = df[df["Month"] >= cutoff].copy()

    # Compute per-rating counts from Sheet1.csv
    try:
        s1 = pd.read_csv(Path(merged_folder) / CSV_SHEET1, dtype=str)
        s1["Month"]           = pd.to_datetime(s1["Month"], errors="coerce")
        s1["HO Final Rating"] = pd.to_numeric(s1["HO Final Rating"], errors="coerce")
        s1 = s1[s1["Month"] >= cutoff].copy()

        def make_lkp(rating, road_type=None):
            sub = s1[s1["HO Final Rating"] == rating]
            if road_type:
                sub = sub[sub["Road Type"] == road_type]
            return sub.groupby(["Asset Type", "Month"]).size().to_dict()

        lookups = {
            "Issues_R0":  make_lkp(0),
            "Issues_R1":  make_lkp(1),
            "Issues_R5":  make_lkp(5),
            "Issues_R10": make_lkp(10),
            "MCW_R1":     make_lkp(1,  "MCW"),
            "MCW_R5":     make_lkp(5,  "MCW"),
            "MCW_R10":    make_lkp(10, "MCW"),
            "SR_R1":      make_lkp(1,  "SR"),
            "SR_R5":      make_lkp(5,  "SR"),
            "SR_R10":     make_lkp(10, "SR"),
        }

        if "Asset type" in df.columns and "Month" in df.columns:
            for col_name, lkp in lookups.items():
                df[col_name] = df.apply(
                    lambda r, l=lkp: l.get((r["Asset type"], r["Month"]), 0), axis=1)
        else:
            for col_name in lookups:
                df[col_name] = 0

    except Exception as e:
        log(f"  ⚠ Could not compute Issues: {e}")
        for col_name in ISSUES_DF_COLS + MCW_DF_COLS + SR_DF_COLS:
            df[col_name] = None

    for col in BACKUP_ALL_COLS:
        if col not in df.columns:
            df[col] = None

    subset = df[BACKUP_ALL_COLS].copy()
    log(f"  Master Backup  : {len(subset):,} rows")
    return subset


def build_master_excel(merged_folder, output_path, log):
    log(f"\n{'─'*50}")
    log(f"STEP 2 — Building Master Excel")
    log(f"Input  → {merged_folder}")
    log(f"Output → {output_path}")

    cutoff, latest = get_cutoff_from_csv(merged_folder)
    log(f"  Latest month   : {latest.strftime('%B %Y')}")
    log(f"  3-month window : {cutoff.strftime('%B %Y')} → {latest.strftime('%B %Y')}")
    log(f"{'─'*50}")

    master_s1  = build_master_sheet1(merged_folder, cutoff, log)
    master_bkp = build_master_backup(merged_folder, cutoff, log)

    if not master_s1.empty:
        master_s1["Month"] = pd.to_datetime(master_s1["Month"], errors="coerce")
        master_s1 = master_s1.sort_values(
            ["Project Name", "Month"],
            key=lambda x: x.str.strip().str.upper() if x.dtype == object else x,
            ignore_index=True
        )
    if not master_bkp.empty:
        master_bkp = master_bkp.sort_values(
            "Project Name",
            key=lambda x: x.str.strip().str.upper(),
            ignore_index=True
        )

    projects = sorted(master_s1["Project Name"].dropna().unique()) if not master_s1.empty else []
    log(f"\n  ✅  Master Sheet1 : {len(master_s1):,} rows")
    log(f"  ✅  Master Backup  : {len(master_bkp):,} rows")
    log(f"  📊  Projects       : {', '.join(projects)}")

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Master Sheet1"
    write_df_to_sheet(ws1, master_s1)
    write_backup_sheet(wb.create_sheet("Master Backup"), master_bkp)
    wb.save(output_path)
    log(f"\n💾  Master Excel saved → {output_path}")


# ══════════════════════════════════════════════════════════════════
#  FULL PIPELINE
# ══════════════════════════════════════════════════════════════════

def run_processing(input_files, merged_folder, output_path, log, on_done):
    try:
        log(f"\n{'═'*50}")
        log(f"MASTER SHEET AUTOMATION  —  {len(input_files)} file(s)")
        log(f"{'═'*50}")

        build_merged_csvs(input_files, merged_folder, log)
        build_master_excel(merged_folder, output_path, log)

        log(f"\n{'═'*50}")
        log(f"ALL DONE ✅")
        log(f"  Merged CSVs  → {merged_folder}")
        log(f"  Master Excel → {output_path}")
        log(f"{'═'*50}")
        on_done(success=True, output_path=output_path, merged_folder=merged_folder)
    except Exception as e:
        log(f"\n❌  Error: {e}")
        import traceback
        log(traceback.format_exc())
        on_done(success=False, output_path=None, merged_folder=None)


# ══════════════════════════════════════════════════════════════════
#  GUI
# ══════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Master Sheet Automation")
        self.geometry("820x720")
        self.resizable(True, True)
        self.configure(bg="#F0F4F8")
        self.file_list   = []
        self.merged_folder = tk.StringVar()
        self.output_path   = tk.StringVar()
        self._build_ui()

    def _build_ui(self):
        hdr = tk.Frame(self, bg="#1F4E79", pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📊  Master Sheet Automation",
                 font=("Arial", 16, "bold"), bg="#1F4E79", fg="white").pack()
        tk.Label(hdr, text="Step 1: Merge all project files → Step 2: Generate Master Excel",
                 font=("Arial", 9), bg="#1F4E79", fg="#BDD7EE").pack()
        tk.Label(hdr, text="Merged output = CSV folder (no row limit — open in Google Sheets / Rows.so / Power BI)",
                 font=("Arial", 8, "italic"), bg="#1F4E79", fg="#9DC3E6").pack()

        body = tk.Frame(self, bg="#F0F4F8", padx=16, pady=10)
        body.pack(fill="both", expand=True)

        # Section 1 — Input Files
        sec1 = self._section(body, "1.  Select Input Project Files")
        btn_row = tk.Frame(sec1, bg="white")
        btn_row.pack(fill="x", pady=(0, 6))
        self._btn(btn_row, "➕  Add Files",  self._add_files).pack(side="left", padx=(0, 6))
        self._btn(btn_row, "📁  Add Folder", self._add_folder).pack(side="left", padx=(0, 6))
        self._btn(btn_row, "🗑  Clear All",  self._clear_files, "danger").pack(side="left")

        list_frame = tk.Frame(sec1, bg="white")
        list_frame.pack(fill="both", expand=True)
        self.file_count_lbl = tk.Label(sec1, text="No files selected",
                                        font=("Arial", 8), bg="white", fg="#666")
        self.file_count_lbl.pack(anchor="w", pady=(2, 0))
        sb = ttk.Scrollbar(list_frame)
        sb.pack(side="right", fill="y")
        self.listbox = tk.Listbox(list_frame, yscrollcommand=sb.set,
                                   font=("Consolas", 9), bg="#FAFAFA",
                                   selectbackground="#BDD7EE", relief="flat",
                                   borderwidth=0, height=7)
        self.listbox.pack(fill="both", expand=True)
        sb.config(command=self.listbox.yview)
        self.listbox.bind("<Button-3>", self._remove_selected)
        tk.Label(sec1, text="Right-click to remove a file",
                 font=("Arial", 7, "italic"), bg="white", fg="#AAA").pack(anchor="w")

        # Section 2 — Output paths
        sec2 = self._section(body, "2.  Output Locations")

        # Merged CSV folder row
        row_m = tk.Frame(sec2, bg="white")
        row_m.pack(fill="x", pady=2)
        tk.Label(row_m, text="Merged Folder :", width=14, anchor="w",
                 font=("Arial", 9), bg="white").pack(side="left")
        tk.Entry(row_m, textvariable=self.merged_folder, font=("Arial", 9),
                 relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._btn(row_m, "Browse…", self._browse_merged).pack(side="left")
        tk.Label(sec2, text="← CSVs saved here (Sheet1.csv, PCFCCC.csv, BKP2.csv, Backup sheet.csv) — no row limit",
                 font=("Arial", 7, "italic"), bg="white", fg="#888").pack(anchor="w")

        # Master Excel row
        row_o = tk.Frame(sec2, bg="white")
        row_o.pack(fill="x", pady=(8, 2))
        tk.Label(row_o, text="Master Excel :", width=14, anchor="w",
                 font=("Arial", 9), bg="white").pack(side="left")
        tk.Entry(row_o, textvariable=self.output_path, font=("Arial", 9),
                 relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._btn(row_o, "Browse…", self._browse_output).pack(side="left")

        # Section 3 — Run
        sec3 = tk.Frame(body, bg="#F0F4F8", pady=4)
        sec3.pack(fill="x")
        self.gen_btn = tk.Button(sec3, text="⚡  Run Pipeline  (Merge → Master)",
                                  font=("Arial", 11, "bold"),
                                  bg="#1F4E79", fg="white", activebackground="#163858",
                                  relief="flat", padx=20, pady=10, cursor="hand2",
                                  command=self._generate)
        self.gen_btn.pack(fill="x")
        self.progress = ttk.Progressbar(body, mode="indeterminate")
        self.progress.pack(fill="x", pady=(4, 0))

        # Section 4 — Log
        sec4 = self._section(body, "Log")
        log_frame = tk.Frame(sec4, bg="#1A1A2E")
        log_frame.pack(fill="both", expand=True)
        log_sb = ttk.Scrollbar(log_frame)
        log_sb.pack(side="right", fill="y")
        self.log_text = tk.Text(log_frame, height=12, font=("Consolas", 8),
                                 bg="#1A1A2E", fg="#E0E0E0", relief="flat",
                                 state="disabled", wrap="word",
                                 yscrollcommand=log_sb.set)
        self.log_text.pack(fill="both", expand=True)
        log_sb.config(command=self.log_text.yview)

        # Set defaults
        home = Path.home()
        self.merged_folder.set(str(home / "merged_csvs"))
        self.output_path.set(str(home / "output_master.xlsx"))

    def _section(self, parent, title):
        f = tk.LabelFrame(parent, text=f"  {title}  ",
                           font=("Arial", 9, "bold"), bg="white",
                           fg="#1F4E79", relief="groove", bd=1, padx=8, pady=8)
        f.pack(fill="both", expand=True, pady=(0, 6))
        return f

    def _btn(self, parent, text, cmd, style="normal"):
        c = {"normal": ("#2E75B6","white","#1F4E79"), "danger": ("#C00000","white","#9B0000")}
        bg, fg, abg = c.get(style, c["normal"])
        return tk.Button(parent, text=text, command=cmd, font=("Arial", 9),
                         bg=bg, fg=fg, activebackground=abg, activeforeground="white",
                         relief="flat", padx=10, pady=5, cursor="hand2")

    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="Select Excel Files",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        added = 0
        for p in paths:
            if p not in self.file_list:
                self.file_list.append(p)
                self.listbox.insert("end", f"  {Path(p).name}   ({p})")
                added += 1
        if added:
            self._update_count()
            if len(self.file_list) == added:
                base = Path(self.file_list[0]).parent
                self.merged_folder.set(str(base / "merged_csvs"))
                self.output_path.set(str(base / "output_master.xlsx"))

    def _add_folder(self):
        folder = filedialog.askdirectory(title="Select Folder")
        if not folder:
            return
        found = sorted(Path(folder).glob("*.xlsx"))
        added = 0
        for p in found:
            sp = str(p)
            if sp not in self.file_list:
                self.file_list.append(sp)
                self.listbox.insert("end", f"  {p.name}   ({sp})")
                added += 1
        if added == 0:
            messagebox.showinfo("No Files", "No .xlsx files found in that folder.")
        else:
            self._update_count()
            if len(self.file_list) == added:
                self.merged_folder.set(str(Path(folder) / "merged_csvs"))
                self.output_path.set(str(Path(folder) / "output_master.xlsx"))

    def _clear_files(self):
        self.file_list.clear()
        self.listbox.delete(0, "end")
        self._update_count()

    def _remove_selected(self, event):
        idx = self.listbox.nearest(event.y)
        if 0 <= idx < len(self.file_list):
            self.file_list.pop(idx)
            self.listbox.delete(idx)
            self._update_count()

    def _update_count(self):
        n = len(self.file_list)
        self.file_count_lbl.config(
            text=f"{n} file{'s' if n != 1 else ''} selected" if n else "No files selected")

    def _browse_merged(self):
        folder = filedialog.askdirectory(title="Select Folder for Merged CSVs")
        if folder:
            self.merged_folder.set(folder)

    def _browse_output(self):
        p = filedialog.asksaveasfilename(title="Save Master Excel As",
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.output_path.set(p)

    def _log(self, msg):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _generate(self):
        if not self.file_list:
            messagebox.showwarning("No Files", "Please add at least one Excel file.")
            return
        merged = self.merged_folder.get().strip()
        output = self.output_path.get().strip()
        if not merged or not output:
            messagebox.showwarning("Missing Paths", "Please set both output locations.")
            return

        excl = {str(Path(output).resolve())}
        input_files = [f for f in self.file_list if str(Path(f).resolve()) not in excl]
        if not input_files:
            messagebox.showwarning("No Files", "No valid input files after exclusions.")
            return

        self._clear_log()
        self.gen_btn.config(state="disabled", text="⏳  Running Pipeline…")
        self.progress.start(10)

        def on_done(success, output_path, merged_folder):
            self.progress.stop()
            self.gen_btn.config(state="normal", text="⚡  Run Pipeline  (Merge → Master)")
            if success:
                msg = (
                    f"✅  Pipeline complete!\n\n"
                    f"Merged CSVs → {merged_folder}\n"
                    f"  • Sheet1.csv  (open in Google Sheets / Rows.so / Power BI)\n"
                    f"  • PCFCCC.csv\n"
                    f"  • BKP2.csv\n"
                    f"  • Backup sheet.csv\n\n"
                    f"Master Excel → {output_path}\n\n"
                    f"Open Master Excel now?"
                )
                if messagebox.askyesno("Done!", msg):
                    if sys.platform == "win32":
                        os.startfile(output_path)
                    else:
                        os.system(f'open "{output_path}"')

        threading.Thread(
            target=run_processing,
            args=(input_files, merged, output, self._log, on_done),
            daemon=True
        ).start()


# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = App()
    app.mainloop()
