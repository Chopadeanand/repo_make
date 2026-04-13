"""
batch_run.py
============
Batch runner for Technical Audit Report Generator.

Finds every .xlsx file in a given input folder, runs the full pipeline
(PDF + HTML dashboards) for each one, and packages all outputs into a
single ZIP file alongside the input folder.

Usage:
    python batch_run.py <folder_with_xlsx_files>
    python batch_run.py <folder_with_xlsx_files> --month 2026-03
    python batch_run.py <folder_with_xlsx_files> --outdir ./my_outputs
    python batch_run.py <folder_with_xlsx_files> --no-pdf
    python batch_run.py <folder_with_xlsx_files> --no-html

Output:
    <folder_name>_outputs_<YYYY-MM-DD>.zip   (placed next to the input folder)

Each XLSX gets its own sub-folder inside the ZIP:
    WVEL_March_2026/
        WVEL_March_2026.pdf
        Appendix_March_2026.pdf
        WVEL_HO_Dashboard_March_2026.html
        WVEL_Full_Dashboard_March_2026.html
    ANOTHER_PROJECT_April_2026/
        ...
"""

import argparse
import os
import sys
import shutil
import time
import zipfile
import subprocess
from datetime import date
from pathlib import Path


def find_xlsx_files(folder: str) -> list[Path]:
    """Return all .xlsx files (non-hidden, non-temp) in folder (non-recursive)."""
    folder_path = Path(folder)
    files = [
        f for f in folder_path.iterdir()
        if f.suffix.lower() == ".xlsx"
        and not f.name.startswith("~")   # Excel lock files
        and not f.name.startswith(".")   # hidden files
    ]
    return sorted(files)


def run_single(xlsx_path: Path, out_subdir: Path, month: str | None,
               no_pdf: bool, no_html: bool) -> bool:
    """
    Run main.py for a single XLSX file.
    Returns True on success, False on failure.
    """
    cmd = [
        sys.executable, "main.py",
        str(xlsx_path),
        "--outdir", str(out_subdir),
    ]
    if month:
        cmd += ["--month", month]
    if no_pdf:
        cmd.append("--no-pdf")
    if no_html:
        cmd.append("--no-html")

    result = subprocess.run(cmd, capture_output=False)
    return result.returncode == 0


def zip_outputs(output_root: Path, zip_path: Path) -> int:
    """Zip everything inside output_root into zip_path. Returns file count."""
    count = 0
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for file in sorted(output_root.rglob("*")):
            if file.is_file():
                # Archive path: relative to output_root's parent so folder name is preserved
                arcname = file.relative_to(output_root.parent)
                zf.write(file, arcname)
                count += 1
    return count


def main():
    parser = argparse.ArgumentParser(
        description="Batch-process all XLSX files in a folder → single ZIP of all outputs.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("folder",    help="Folder containing .xlsx input files")
    parser.add_argument("--month",   default=None, help="YYYY-MM (applies to all files; default: latest per file)")
    parser.add_argument("--outdir",  default=None, help="Where to write the ZIP (default: same directory as input folder)")
    parser.add_argument("--no-pdf",  action="store_true", help="Skip PDF generation")
    parser.add_argument("--no-html", action="store_true", help="Skip HTML generation")
    args = parser.parse_args()

    # ── Validate input folder ──────────────────────────────────────────────
    folder = Path(args.folder).resolve()
    if not folder.is_dir():
        print(f"[ERROR] Not a directory: {folder}")
        sys.exit(1)

    xlsx_files = find_xlsx_files(folder)
    if not xlsx_files:
        print(f"[ERROR] No .xlsx files found in: {folder}")
        sys.exit(1)

    print("\n" + "=" * 60)
    print("  Batch Technical Audit Report Generator")
    print("=" * 60)
    print(f"  Input folder : {folder}")
    print(f"  XLSX files   : {len(xlsx_files)}")
    for f in xlsx_files:
        print(f"    • {f.name}")
    print("=" * 60 + "\n")

    # ── Create a temp output root ──────────────────────────────────────────
    # Named after the folder so the ZIP reflects it
    folder_name   = folder.name
    today_str     = date.today().strftime("%Y-%m-%d")
    output_root   = folder.parent / f"{folder_name}_outputs_{today_str}"
    output_root.mkdir(parents=True, exist_ok=True)

    # ── Process each XLSX ──────────────────────────────────────────────────
    t_total  = time.time()
    success  = []
    failed   = []

    for i, xlsx_path in enumerate(xlsx_files, 1):
        stem        = xlsx_path.stem                      # e.g. "WVEL March 2026"
        safe_stem   = stem.replace(" ", "_")              # e.g. "WVEL_March_2026"
        out_subdir  = output_root / safe_stem
        out_subdir.mkdir(parents=True, exist_ok=True)

        print(f"[{i}/{len(xlsx_files)}] Processing: {xlsx_path.name}")
        t0 = time.time()

        ok = run_single(xlsx_path, out_subdir, args.month, args.no_pdf, args.no_html)
        elapsed = time.time() - t0

        if ok:
            files_written = list(out_subdir.iterdir())
            print(f"  ✅ Done in {elapsed:.1f}s — {len(files_written)} file(s) written\n")
            success.append(xlsx_path.name)
        else:
            print(f"  ❌ FAILED after {elapsed:.1f}s\n")
            failed.append(xlsx_path.name)

    # ── Zip everything ─────────────────────────────────────────────────────
    zip_dir  = Path(args.outdir).resolve() if args.outdir else folder.parent
    zip_dir.mkdir(parents=True, exist_ok=True)
    zip_path = zip_dir / f"{folder_name}_outputs_{today_str}.zip"

    print(f"📦 Zipping outputs → {zip_path.name} …")
    file_count = zip_outputs(output_root, zip_path)

    # ── Clean up temp output root ──────────────────────────────────────────
    shutil.rmtree(output_root, ignore_errors=True)

    # ── Summary ───────────────────────────────────────────────────────────
    total_elapsed = time.time() - t_total
    print(f"\n{'=' * 60}")
    print(f"  Batch complete in {total_elapsed:.1f}s")
    print(f"  ✅ Succeeded : {len(success)}")
    if failed:
        print(f"  ❌ Failed    : {len(failed)}")
        for f in failed:
            print(f"     • {f}")
    print(f"  📦 ZIP        : {zip_path}  ({file_count} files)")
    print("=" * 60 + "\n")

    if failed:
        sys.exit(1)   # non-zero exit so CI/scripts can detect partial failure


if __name__ == "__main__":
    main()
