"""
main.py
=======
Technical Audit Report Generator — Premium Edition

Outputs:
  • <PROJECT>_<Month>.pdf              — Full audit report (dark charts)
  • Appendix_<Month>.pdf           — Detailed observation table
  • <PROJECT>_HO_Dashboard_<Month>.html   — Interactive HO-only dashboard
  • <PROJECT>_Full_Dashboard_<Month>.html — Interactive HO+SPV dashboard

Usage:
    python main.py input.xlsx [--month YYYY-MM] [--outdir ./output]
"""

import argparse, sys, os, shutil, time

from data_loader    import load_data
from charts         import make_tmp_dir
from pdf_builder    import build_report_pdf, build_appendix_pdf
from html_dashboard import build_ho_dashboard, build_full_dashboard


def main():
    parser = argparse.ArgumentParser(
        description="Generate Technical Audit PDFs + HTML Dashboards",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("xlsx",     help="Path to input XLSX file")
    parser.add_argument("--month",  default=None, help="YYYY-MM (default: latest)")
    parser.add_argument("--outdir", default=".",  help="Output directory")
    parser.add_argument("--no-pdf", action="store_true", help="Skip PDF generation")
    parser.add_argument("--no-html",action="store_true", help="Skip HTML generation")
    args = parser.parse_args()

    if not os.path.exists(args.xlsx):
        print(f"[ERROR] File not found: {args.xlsx}"); sys.exit(1)

    os.makedirs(args.outdir, exist_ok=True)
    tmp_dir = make_tmp_dir()
    t0 = time.time()

    print("\n" + "=" * 60)
    print("  Technical Audit Report Generator")
    print("  PDF + Interactive HTML Dashboard Edition")
    print("=" * 60)

    try:
        data = load_data(args.xlsx, args.month)
        tag  = data["tm"].strftime("%B_%Y")

        if not args.no_pdf:
            print(f"\n📊 Generating PDF charts …")
            build_report_pdf(data,   os.path.join(args.outdir, f"{data['proj_code']}_{tag}.pdf"), tmp_dir)
            build_appendix_pdf(data, os.path.join(args.outdir, f"Appendix_{tag}.pdf"))  # Appendix stays generic

        if not args.no_html:
            print(f"\n🌐 Generating HTML dashboards …")
            build_ho_dashboard(  data, os.path.join(args.outdir, f"{data['proj_code']}_HO_Dashboard_{tag}.html"))
            build_full_dashboard(data, os.path.join(args.outdir, f"{data['proj_code']}_Full_Dashboard_{tag}.html"))

        elapsed = time.time() - t0
        print(f"\n{'=' * 60}")
        print(f"  ✅ Done in {elapsed:.1f}s — {args.outdir}/")
        print("=" * 60 + "\n")

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
