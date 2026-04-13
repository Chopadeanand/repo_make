"""
pdf_builder.py
==============
Enterprise PDF builder — dark dashboard charts + clean white editorial layout.
Charts are dark-card style (matching reference image).
Document chrome (text, tables, headers) stays light for readability.
"""

import os
import pandas as pd
from typing import List

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph,
    Spacer, Image, PageBreak, HRFlowable,
)
from reportlab.lib import colors

from utils import (
    RL_PRIMARY, RL_ACCENT, RL_SUCCESS, RL_WARNING, RL_DANGER,
    RL_BG, RL_MUTED, RL_BORDER, RL_TEXT_DARK, RL_WHITE,
    PRIMARY, ACCENT, SUCCESS, WARNING, DANGER, MUTED, BACKGROUND,
    DIV_NAMES, DIV_ICONS, ASSET_NAMES, PARAM_NAMES, DIV_ORDER,
    rating_color, rating_label, rating_rl_color,
)
from charts import (
    grouped_bar_chart, trend_line_chart, count_donut_chart,
    horizontal_bar_chart, vertical_count_bar,
    multi_trend_chart, category_comparison_bar, divergence_bar_chart,
    BG_PAGE, BG_CARD, CLR_CYAN, CLR_CORAL, CLR_GREEN, CLR_AMBER, CLR_RED,
    TEXT_PRIMARY, TEXT_MUTED, BORDER_CLR,
)

# ─────────────────────────────────────────────────────────────────────────────
# REPORTLAB DARK COLOURS (for page-level dark sections)
# ─────────────────────────────────────────────────────────────────────────────
RL_DARK_PAGE  = colors.HexColor(BG_PAGE)
RL_DARK_CARD  = colors.HexColor(BG_CARD)
RL_CYAN       = colors.HexColor(CLR_CYAN)
RL_CORAL      = colors.HexColor(CLR_CORAL)
RL_CHART_TEXT = colors.HexColor(TEXT_PRIMARY)
RL_CHART_MUTE = colors.HexColor(TEXT_MUTED)
RL_CHART_BDR  = colors.HexColor(BORDER_CLR)

PAGE_W = A4[0] - 3.0 * cm   # usable width
CHART_FULL  = PAGE_W          # full-width chart
CHART_HALF  = PAGE_W / 2 - 0.2 * cm


# ─────────────────────────────────────────────────────────────────────────────
# STYLES
# ─────────────────────────────────────────────────────────────────────────────
def _styles() -> dict:
    base = getSampleStyleSheet()

    cover_title = ParagraphStyle(
        "CoverTitle", fontSize=22, fontName="Helvetica-Bold",
        textColor=RL_WHITE, leading=30, spaceAfter=6, alignment=TA_LEFT,
    )
    h1 = ParagraphStyle(
        "H1", fontSize=15, fontName="Helvetica-Bold",
        textColor=RL_PRIMARY, spaceAfter=4, spaceBefore=10, leading=20,
    )
    h2 = ParagraphStyle(
        "H2", fontSize=12, fontName="Helvetica-Bold",
        textColor=RL_ACCENT, spaceAfter=4, spaceBefore=8, leading=16,
    )
    body = ParagraphStyle(
        "Body", fontSize=9, fontName="Helvetica",
        textColor=RL_TEXT_DARK, leading=14, spaceAfter=4,
    )
    insight = ParagraphStyle(
        "Insight", fontSize=9, fontName="Helvetica",
        textColor=colors.HexColor("#1E40AF"),
        leading=14, leftIndent=12, rightIndent=8,
    )
    th = ParagraphStyle(
        "TH", fontSize=8, fontName="Helvetica-Bold",
        textColor=RL_WHITE, alignment=TA_CENTER, leading=10,
    )
    td = ParagraphStyle(
        "TD", fontSize=8, fontName="Helvetica",
        textColor=RL_TEXT_DARK, leading=11,
    )
    td_c = ParagraphStyle(
        "TDC", fontSize=8, fontName="Helvetica",
        textColor=RL_TEXT_DARK, alignment=TA_CENTER, leading=11,
    )
    return dict(cover_title=cover_title, h1=h1, h2=h2,
                body=body, insight=insight, th=th, td=td, td_c=td_c)


# ─────────────────────────────────────────────────────────────────────────────
# LAYOUT HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def _hr(clr=None, thickness=0.5, space=4):
    return HRFlowable(width="100%", thickness=thickness,
                      color=clr or RL_BORDER,
                      spaceAfter=space, spaceBefore=space)

def _accent_hr():
    return HRFlowable(width="100%", thickness=2, color=RL_ACCENT,
                      spaceAfter=6, spaceBefore=2)

def _section(title, sty):
    return [Paragraph(title, sty["h2"]), _accent_hr()]

def _img(path, w_cm, h_cm):
    img = Image(path, width=w_cm * cm, height=h_cm * cm)
    img.hAlign = "CENTER"
    return img

def _side_by_side(left_path, right_path, w_cm=8.5, h_cm=7.0):
    tbl = Table(
        [[_img(left_path, w_cm, h_cm), _img(right_path, w_cm, h_cm)]],
        colWidths=[w_cm * cm, w_cm * cm],
    )
    tbl.setStyle(TableStyle([
        ("ALIGN",  (0,0),(-1,-1),"CENTER"),
        ("VALIGN", (0,0),(-1,-1),"MIDDLE"),
        ("LEFTPADDING",  (0,0),(-1,-1), 2),
        ("RIGHTPADDING", (0,0),(-1,-1), 2),
    ]))
    return tbl

def _footer_portrait(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(RL_MUTED)
    canvas.drawString(1.5*cm, 0.75*cm,
                      "Cube Highways Technologies Pvt. Ltd. | Confidential")
    canvas.setFillColor(RL_ACCENT)
    canvas.drawRightString(A4[0]-1.5*cm, 0.75*cm, f"Page {doc.page}")
    canvas.setStrokeColor(RL_BORDER)
    canvas.setLineWidth(0.5)
    canvas.line(1.5*cm, 1.0*cm, A4[0]-1.5*cm, 1.0*cm)
    canvas.restoreState()

def _make_footer_landscape(proj_code: str):
    """Returns a landscape footer callback with the project code."""
    def _footer_landscape(canvas, doc):
        pw = landscape(A4)[0]
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(RL_MUTED)
        canvas.drawString(1*cm, 0.6*cm, f"{proj_code} Technical Audit Appendix | Confidential")
        canvas.setFillColor(RL_ACCENT)
        canvas.drawRightString(pw-1*cm, 0.6*cm, f"Page {doc.page}")
        canvas.setStrokeColor(RL_BORDER)
        canvas.setLineWidth(0.5)
        canvas.line(1*cm, 0.85*cm, pw-1*cm, 0.85*cm)
        canvas.restoreState()
    return _footer_landscape


# ─────────────────────────────────────────────────────────────────────────────
# KPI CARDS  (dark-style to match chart aesthetic)
# ─────────────────────────────────────────────────────────────────────────────
def _kpi_card(label: str, value: str, value_hex: str, sub: str = "") -> Table:
    val_sty = ParagraphStyle("KV", fontSize=24, fontName="Helvetica-Bold",
                             textColor=colors.HexColor(value_hex),
                             alignment=TA_CENTER, leading=30)
    lbl_sty = ParagraphStyle("KL", fontSize=7.5, fontName="Helvetica-Bold",
                             textColor=colors.HexColor(TEXT_MUTED),
                             alignment=TA_CENTER, leading=11, spaceAfter=2)
    sub_sty = ParagraphStyle("KS", fontSize=7, fontName="Helvetica",
                             textColor=colors.HexColor(TEXT_MUTED),
                             alignment=TA_CENTER, leading=10)

    rows = [
        [Paragraph(label.upper(), lbl_sty)],
        [Paragraph(str(value), val_sty)],
    ]
    if sub:
        rows.append([Paragraph(sub, sub_sty)])

    inner = Table(rows, colWidths=[4.0*cm])
    inner.setStyle(TableStyle([
        ("ALIGN",         (0,0),(-1,-1),"CENTER"),
        ("TOPPADDING",    (0,0),(-1,-1), 4),
        ("BOTTOMPADDING", (0,0),(-1,-1), 4),
    ]))

    outer = Table([[inner]], colWidths=[4.3*cm])
    outer.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), colors.HexColor(BG_CARD)),
        ("TOPPADDING",    (0,0),(-1,-1), 10),
        ("BOTTOMPADDING", (0,0),(-1,-1), 10),
        ("LEFTPADDING",   (0,0),(-1,-1), 6),
        ("RIGHTPADDING",  (0,0),(-1,-1), 6),
        ("BOX",           (0,0),(-1,-1), 1, colors.HexColor(BORDER_CLR)),
    ]))
    return outer

def _kpi_row(data: dict) -> Table:
    dr        = data["div_ratings"]
    pho       = data["proj_ho"]
    pspv      = data["proj_spv"]
    best_row  = dr.loc[dr["Division HO"].idxmax()]
    worst_row = dr.loc[dr["Division HO"].idxmin()]

    delta = data.get("mom_delta_ho")
    delta_str = ""
    if delta is not None:
        arrow = "▲" if delta >= 0 else "▼"
        delta_str = f"{arrow} {abs(delta):.2f} vs last month"

    cards = [
        _kpi_card("HO Project Rating",  f"{pho:.2f}",  rating_color(pho),  delta_str),
        _kpi_card("SPV Project Rating", f"{pspv:.2f}", rating_color(pspv), ""),
        _kpi_card("Best Division",
                  DIV_NAMES.get(best_row["Division CT"], best_row["Division CT"]),
                  CLR_GREEN,
                  f"HO: {best_row['Division HO']:.2f}"),
        _kpi_card("Lowest Division",
                  DIV_NAMES.get(worst_row["Division CT"], worst_row["Division CT"]),
                  CLR_RED,
                  f"HO: {worst_row['Division HO']:.2f}"),
    ]
    row = Table([cards], colWidths=[4.3*cm]*4, hAlign="CENTER")
    row.setStyle(TableStyle([
        ("ALIGN",        (0,0),(-1,-1),"CENTER"),
        ("VALIGN",       (0,0),(-1,-1),"MIDDLE"),
        ("LEFTPADDING",  (0,0),(-1,-1), 4),
        ("RIGHTPADDING", (0,0),(-1,-1), 4),
    ]))
    return row


# ─────────────────────────────────────────────────────────────────────────────
# INSIGHT BLOCK
# ─────────────────────────────────────────────────────────────────────────────
def _insight_block(insights: List[str], sty: dict) -> Table:
    hdr_sty = ParagraphStyle("IH", fontSize=9, fontName="Helvetica-Bold",
                             textColor=colors.HexColor("#1E40AF"), leading=13)
    rows = [[Paragraph("💡  Key Insights", hdr_sty)]]
    for ins in insights:
        rows.append([Paragraph(f"• {ins}", sty["insight"])])

    tbl = Table(rows, colWidths=[PAGE_W])
    tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), colors.HexColor("#EFF6FF")),
        ("TOPPADDING",    (0,0),(-1,-1), 6),
        ("BOTTOMPADDING", (0,0),(-1,-1), 6),
        ("LEFTPADDING",   (0,0),(-1,-1), 12),
        ("RIGHTPADDING",  (0,0),(-1,-1), 12),
        ("BOX",           (0,0),(-1,-1), 1, colors.HexColor("#BFDBFE")),
        ("LINEABOVE",     (0,0),(-1,0),  2, RL_ACCENT),
    ]))
    return tbl


# ─────────────────────────────────────────────────────────────────────────────
# AUTO INSIGHTS
# ─────────────────────────────────────────────────────────────────────────────
def _project_insights(data: dict) -> List[str]:
    ins   = []
    pho   = data["proj_ho"]
    pspv  = data["proj_spv"]
    dr    = data["div_ratings"]
    m_str = data["tm"].strftime("%B %Y")

    delta = data.get("mom_delta_ho")
    if delta is not None:
        direction = "increased" if delta >= 0 else "decreased"
        ins.append(f"HO Rating {direction} by {abs(delta):+.2f} compared to the previous "
                   f"month ({pho:.2f} in {m_str}).")
    else:
        ins.append(f"Project HO Rating for {m_str}: {pho:.2f} — {rating_label(pho)}.")

    best  = data["best_div"];  br = float(dr.loc[dr["Division CT"]==best,  "Division HO"].iloc[0])
    worst = data["worst_div"]; wr = float(dr.loc[dr["Division CT"]==worst, "Division HO"].iloc[0])
    ins.append(f"Best division: {DIV_NAMES.get(best, best)} — HO {br:.2f} ({rating_label(br)}).")
    ins.append(f"Lowest division: {DIV_NAMES.get(worst, worst)} — HO {wr:.2f}. "
               f"Corrective actions recommended.")

    c   = data["overall_counts"]
    pct = c["10"] / c["total"] * 100 if c["total"] else 0
    ins.append(f"{pct:.1f}% of observations received Rating 10 "
               f"({c['10']:,} of {c['total']:,} total).")

    gap = round(pho - pspv, 2)
    if abs(gap) > 0.3:
        d = "above" if gap > 0 else "below"
        ins.append(f"HO is {abs(gap):.2f} pts {d} SPV, suggesting "
                   f"{'rigorous' if gap > 0 else 'conservative'} HO assessment.")
    return ins


def _div_insights(data: dict, div_code: str) -> List[str]:
    ins = []
    dr  = data["div_ratings"]
    row = dr[dr["Division CT"] == div_code]
    if row.empty:
        return ins
    ho  = float(row["Division HO"].iloc[0])
    spv = float(row["Division SPV"].iloc[0])
    name = DIV_NAMES.get(div_code, div_code)

    ins.append(f"{name} HO rating: {ho:.2f} — {rating_label(ho)}.")
    gap = round(ho - spv, 2)
    if abs(gap) > 0.2:
        d = "higher" if gap > 0 else "lower"
        ins.append(f"HO is {abs(gap):.2f} pts {d} than SPV ({spv:.2f}).")

    ast = data["asset_ratings"][data["asset_ratings"]["Division CT"] == div_code]
    if not ast.empty:
        bst = ast.loc[ast["AST HO"].idxmax()]
        wst = ast.loc[ast["AST HO"].idxmin()]
        ins.append(f"Top asset: {ASSET_NAMES.get(bst['Asset ST'], bst['Asset ST'])} "
                   f"(HO: {bst['AST HO']:.2f}).")
        if bst["Asset ST"] != wst["Asset ST"]:
            ins.append(f"Needs attention: "
                       f"{ASSET_NAMES.get(wst['Asset ST'], wst['Asset ST'])} "
                       f"(HO: {wst['AST HO']:.2f}).")
    return ins


# ─────────────────────────────────────────────────────────────────────────────
# DIVISION BADGE ROW
# ─────────────────────────────────────────────────────────────────────────────
def _div_badge(ho_r, spv_r, sty):
    ho_clr  = colors.HexColor(rating_color(ho_r))
    ho_big  = ParagraphStyle("HB", fontSize=22, fontName="Helvetica-Bold",
                             textColor=ho_clr, alignment=TA_CENTER, leading=28)
    spv_big = ParagraphStyle("SB", fontSize=22, fontName="Helvetica-Bold",
                             textColor=RL_CYAN, alignment=TA_CENTER, leading=28)
    lbl     = ParagraphStyle("BL", fontSize=8, fontName="Helvetica",
                             textColor=RL_MUTED, alignment=TA_CENTER, leading=11)
    st_big  = ParagraphStyle("ST", fontSize=13, fontName="Helvetica-Bold",
                             textColor=ho_clr, alignment=TA_CENTER, leading=18)

    def _box(content_rows, w):
        t = Table(content_rows, colWidths=[w])
        t.setStyle(TableStyle([
            ("BACKGROUND",    (0,0),(-1,-1), colors.HexColor(BG_CARD)),
            ("BOX",           (0,0),(-1,-1), 1, colors.HexColor(BORDER_CLR)),
            ("TOPPADDING",    (0,0),(-1,-1), 8),
            ("BOTTOMPADDING", (0,0),(-1,-1), 8),
            ("ALIGN",         (0,0),(-1,-1), "CENTER"),
        ]))
        return t

    ho_box  = _box([[Paragraph(f"{ho_r:.2f}",  ho_big)],
                    [Paragraph("HO Rating",     lbl)]], 4.0*cm)
    spv_box = _box([[Paragraph(f"{spv_r:.2f}", spv_big)],
                    [Paragraph("SPV Rating",    lbl)]], 4.0*cm)
    st_box  = _box([[Paragraph(rating_label(ho_r), st_big)],
                    [Paragraph("Status",         lbl)]], 8.6*cm)

    row = Table([[ho_box, spv_box, st_box]],
                colWidths=[4.2*cm, 4.2*cm, 8.8*cm])
    row.setStyle(TableStyle([
        ("ALIGN",        (0,0),(-1,-1),"CENTER"),
        ("VALIGN",       (0,0),(-1,-1),"MIDDLE"),
        ("LEFTPADDING",  (0,0),(-1,-1), 3),
        ("RIGHTPADDING", (0,0),(-1,-1), 3),
    ]))
    return row


# ─────────────────────────────────────────────────────────────────────────────
# MAIN REPORT PDF
# ─────────────────────────────────────────────────────────────────────────────
def build_report_pdf(data: dict, out_path: str, tmp_dir: str):
    tm        = data["tm"]
    month_str = tm.strftime("%B %Y")
    sty       = _styles()
    dr        = data["div_ratings"]
    pho       = data["proj_ho"]
    pspv      = data["proj_spv"]

    doc = SimpleDocTemplate(
        out_path, pagesize=A4,
        topMargin=1.5*cm, bottomMargin=1.8*cm,
        leftMargin=1.5*cm, rightMargin=1.5*cm,
        title=f"{data['proj_code']} Technical Audit Report – {month_str}",
    )
    story = []

    # ── COVER PAGE ──────────────────────────────────────────────────────────
    story.append(Spacer(1, 0.4*cm))
    cov = Table([[Paragraph(
        f"Technical Audit Report<br/>"
        f"<font size=11>{data['proj_code']} — Technical Audit</font>",
        sty["cover_title"]
    )]], colWidths=[PAGE_W])
    cov.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), RL_PRIMARY),
        ("TOPPADDING",    (0,0),(-1,-1), 22),
        ("BOTTOMPADDING", (0,0),(-1,-1), 22),
        ("LEFTPADDING",   (0,0),(-1,-1), 20),
    ]))
    story.append(cov)
    # Cyan accent stripe below banner
    story.append(Table([[""]], colWidths=[PAGE_W], rowHeights=[0.22*cm],
                       style=TableStyle([("BACKGROUND",(0,0),(-1,-1),RL_CYAN)])))
    story.append(Spacer(1, 0.5*cm))

    # Metadata
    ml = ParagraphStyle("ML", fontSize=9, fontName="Helvetica-Bold",
                        textColor=RL_ACCENT, leading=13)
    mv = ParagraphStyle("MV", fontSize=9, fontName="Helvetica",
                        textColor=RL_TEXT_DARK, leading=13)
    meta = Table([
        [Paragraph("Report Month",  ml), Paragraph(month_str, mv)],
        [Paragraph("Submitted to",  ml), Paragraph(f"{data['proj_code']} Highways Private Limited", mv)],
        [Paragraph("Prepared by",   ml), Paragraph("Cube Highways Technologies Private Limited", mv)],
        [Paragraph("Project",       ml), Paragraph(data['proj_code'], mv)],
        [Paragraph("Audit Method",  ml), Paragraph("Digital (DL) + Conventional (CL)", mv)],
    ], colWidths=[4.5*cm, PAGE_W-4.5*cm])
    meta.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(0,-1), colors.HexColor("#F1F5F9")),
        ("GRID",          (0,0),(-1,-1), 0.3, RL_BORDER),
        ("TOPPADDING",    (0,0),(-1,-1), 7),
        ("BOTTOMPADDING", (0,0),(-1,-1), 7),
        ("LEFTPADDING",   (0,0),(-1,-1), 10),
    ]))
    story.append(meta)
    story.append(Spacer(1, 0.8*cm))
    story.append(_kpi_row(data))
    story.append(PageBreak())

    # ── INTRO / BACKGROUND / ABBREVIATIONS ─────────────────────────────────
    story += _section("Introduction", sty)
    story.append(Paragraph(
        "During the operational and maintenance phase of a highway, it is the responsibility "
        "of the Concessionaire to ensure that all infrastructure is kept in excellent condition "
        "to provide a safe and optimal experience for users. IRC SP 127:2020 introduces a "
        "strategic monitoring, assessment, and rating system for highway assets.",
        sty["body"]))
    story.append(Spacer(1, 0.25*cm))
    story += _section("Background", sty)
    story.append(Paragraph(
        f"<b>{data['proj_code']} Highways Private Limited</b> has designated <b>Cube Highways "
        "Technologies Private Limited</b> to perform a Technical Audit and Rating. The HO team "
        "independently assessed the same questionnaire for the reporting period.",
        sty["body"]))
    story.append(Spacer(1, 0.25*cm))

    story += _section("Abbreviations", sty)
    abbr_data = [[Paragraph("Code", sty["th"]), Paragraph("Description", sty["th"])]] + [
        [Paragraph(c, sty["td"]), Paragraph(d, sty["td"])]
        for c, d in [
            ("TAR","Technical Audit and Rating"),("HO","Head Office"),
            ("SPV","Special Purpose Vehicle"),(data['proj_code'],f"{data['proj_code']} Highways Pvt. Ltd."),
            ("O&M","Operations and Maintenance"),("TARM","TAR by Month"),
            ("MCW","Main Carriageway"),("SR","Service Road"),
            ("LHS/RHS/BHS","Left / Right / Both Hand Side"),
            ("DL","Digital Assessment Method"),("CL","Conventional Assessment Method"),
            ("ATMS","Advanced Traffic Management System"),
            ("RSF","Road Signage and Furniture"),("RDW","Roadway"),
            ("STR","Structures"),("LND","Landscaping"),("PRF","Project Facilities"),
        ]
    ]
    abbr_tbl = Table(abbr_data, colWidths=[4*cm, PAGE_W-4*cm])
    abbr_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,0),  RL_PRIMARY),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [RL_WHITE, colors.HexColor(BACKGROUND)]),
        ("GRID",          (0,0),(-1,-1), 0.3, RL_BORDER),
        ("TOPPADDING",    (0,0),(-1,-1), 5),
        ("BOTTOMPADDING", (0,0),(-1,-1), 5),
        ("LEFTPADDING",   (0,0),(-1,-1), 8),
        ("FONTSIZE",      (0,0),(-1,-1), 8),
    ]))
    story.append(abbr_tbl)
    story.append(Spacer(1, 0.4*cm))

    # Division Summary table
    story += _section("Division Rating Summary", sty)
    sum_hdr = [Paragraph(h, sty["th"]) for h in
               ["Division", "Category", "HO Rating", "SPV Rating", "Status"]]
    sum_rows = [sum_hdr]
    for _, r in dr.sort_values("Division HO", ascending=False).iterrows():
        dc  = r["Division CT"]; ho = r["Division HO"]; sp = r["Division SPV"]
        sc  = colors.HexColor(rating_color(ho))
        sum_rows.append([
            Paragraph(dc, sty["td_c"]),
            Paragraph(f"{DIV_ICONS.get(dc,'')} {DIV_NAMES.get(dc,dc)}", sty["td"]),
            Paragraph(f"<b>{ho:.2f}</b>",
                      ParagraphStyle("HO2", fontSize=9, fontName="Helvetica-Bold",
                                     textColor=sc, alignment=TA_CENTER)),
            Paragraph(f"{sp:.2f}", sty["td_c"]),
            Paragraph(rating_label(ho),
                      ParagraphStyle("STS2", fontSize=8, fontName="Helvetica-Bold",
                                     textColor=sc, alignment=TA_CENTER)),
        ])
    sum_tbl = Table(sum_rows, colWidths=[2.5*cm, 6.0*cm, 2.8*cm, 2.8*cm, 3.4*cm])
    sum_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,0),  RL_PRIMARY),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [RL_WHITE, colors.HexColor(BACKGROUND)]),
        ("GRID",          (0,0),(-1,-1), 0.3, RL_BORDER),
        ("TOPPADDING",    (0,0),(-1,-1), 6),
        ("BOTTOMPADDING", (0,0),(-1,-1), 6),
        ("LEFTPADDING",   (0,0),(-1,-1), 8),
        ("ALIGN",         (2,0),(-1,-1), "CENTER"),
        ("VALIGN",        (0,0),(-1,-1), "MIDDLE"),
    ]))
    story.append(sum_tbl)
    story.append(PageBreak())

    # ── DASHBOARD PAGE  (4-panel, matches reference image layout) ───────────
    story.append(Paragraph(f"📊  Overall Project Dashboard — {month_str}", sty["h1"]))
    story.append(_accent_hr())
    story.append(Spacer(1, 0.2*cm))

    story.append(_insight_block(_project_insights(data), sty))
    story.append(Spacer(1, 0.35*cm))

    # Panel row 1: Overall Trend (left) + Multi-category Trend (right)
    p_trend = trend_line_chart(
        data["monthly_proj"]["Month"].tolist(),
        data["monthly_proj"]["Division HO"].tolist(),
        data["monthly_proj"]["Division SPV"].tolist(),
        title="Overall Rating Trend",
        tmp_dir=tmp_dir, name="dash_trend",
    )
    p_multi = multi_trend_chart(
        data["monthly_div"], DIV_NAMES,
        title="Category SPV Trend",
        subtitle="All categories across months",
        use_col="Division HO",
        tmp_dir=tmp_dir, name="dash_multi",
    )
    story.append(_side_by_side(p_trend, p_multi, w_cm=8.4, h_cm=6.5))
    story.append(Spacer(1, 0.3*cm))

    # Panel row 2: Category Comparison (left) + Divergence (right)
    d_labels, d_ho, d_spv = [], [], []
    for dc in DIV_ORDER:
        row_ = dr[dr["Division CT"] == dc]
        if not row_.empty:
            d_labels.append(DIV_NAMES[dc])
            d_ho.append(float(row_["Division HO"].iloc[0]))
            d_spv.append(float(row_["Division SPV"].iloc[0]))

    p_comp = category_comparison_bar(
        d_labels, d_ho, d_spv,
        title="Category Rating Comparison",
        subtitle=f"SPV vs HO — {month_str}",
        tmp_dir=tmp_dir, name="dash_compare",
    )
    p_div = divergence_bar_chart(
        d_labels, d_ho, d_spv,
        title="SPV vs HO Divergence",
        subtitle=f"Latest month — green = SPV higher",
        tmp_dir=tmp_dir, name="dash_divergence",
    )
    story.append(_side_by_side(p_comp, p_div, w_cm=8.4, h_cm=6.5))
    story.append(PageBreak())

    # ── DIVISION DETAIL PAGES ───────────────────────────────────────────────
    for div_code in DIV_ORDER:
        row_ = dr[dr["Division CT"] == div_code]
        if row_.empty:
            continue

        div_name = DIV_NAMES[div_code]
        div_icon = DIV_ICONS.get(div_code, "")
        ho_r     = float(row_["Division HO"].iloc[0])
        spv_r    = float(row_["Division SPV"].iloc[0])

        story.append(Paragraph(f"{div_icon}  {div_name}", sty["h1"]))
        story.append(_accent_hr())
        story.append(_div_badge(ho_r, spv_r, sty))
        story.append(Spacer(1, 0.3*cm))

        div_ins = _div_insights(data, div_code)
        if div_ins:
            story.append(_insight_block(div_ins, sty))
            story.append(Spacer(1, 0.3*cm))

        # Asset grouped bar
        ast_sub = data["asset_ratings"][data["asset_ratings"]["Division CT"] == div_code]
        if not ast_sub.empty:
            al = [ASSET_NAMES.get(r, r) for r in ast_sub["Asset ST"]]
            pa = grouped_bar_chart(
                al, ast_sub["AST HO"].tolist(), ast_sub["AST SPV"].tolist(),
                title="Asset-Level Ratings",
                tmp_dir=tmp_dir, name=f"{div_code}_asset_bar",
            )
            story.append(_img(pa, 17.0, 7.0))
            story.append(Spacer(1, 0.3*cm))

        # Trend line
        m_div = data["monthly_div"][data["monthly_div"]["Division CT"] == div_code].copy()
        if len(m_div) >= 2:
            pt = trend_line_chart(
                m_div["Month"].tolist(),
                m_div["Division HO"].tolist(),
                m_div["Division SPV"].tolist(),
                title="Monthly Rating Trend",
                tmp_dir=tmp_dir, name=f"{div_code}_trend",
            )
            story.append(_img(pt, 17.0, 6.5))
            story.append(Spacer(1, 0.3*cm))

        # Donut + count bar side-by-side
        cnt = data["div_counts"].get(div_code, {})
        pc  = count_donut_chart(cnt, "Rating Distribution",
                                tmp_dir=tmp_dir, name=f"{div_code}_donut")
        aid = data["asset_id_counts"][data["asset_id_counts"]["Division CT"] == div_code]
        if not aid.empty:
            pid = vertical_count_bar(
                [ASSET_NAMES.get(r, r) for r in aid["Asset ST"]],
                aid["count"].tolist(),
                title="Asset Count",
                tmp_dir=tmp_dir, name=f"{div_code}_count",
            )
            story.append(_side_by_side(pc, pid, w_cm=8.4, h_cm=6.5))
        else:
            story.append(_img(pc, 8.4, 6.5))

        story.append(PageBreak())

    # ── BEST / WORST DIVISION FOCUS ─────────────────────────────────────────
    for flag, div_code in [("🏆  Highest Rated Division", data["best_div"]),
                            ("⚠️  Division Needing Attention", data["worst_div"])]:
        div_name = DIV_NAMES.get(div_code, div_code)
        story.append(Paragraph(f"{flag} — {div_name}", sty["h1"]))
        story.append(_accent_hr())

        ast_sub = data["asset_ratings"][data["asset_ratings"]["Division CT"] == div_code]
        if not ast_sub.empty:
            is_best = "Highest" in flag
            key_ast = ast_sub.loc[ast_sub["AST HO"].idxmax() if is_best
                                  else ast_sub["AST HO"].idxmin()]
            key_name = ASSET_NAMES.get(key_ast["Asset ST"], key_ast["Asset ST"])
            lbl = "Top" if is_best else "Lowest"
            story.append(Paragraph(
                f"{lbl} asset: <b>{key_name}</b> — HO Rating: <b>{key_ast['AST HO']:.2f}</b>",
                sty["body"]))
            story.append(Spacer(1, 0.2*cm))

            m_ast = data["monthly_asset"][
                data["monthly_asset"]["Asset ST"] == key_ast["Asset ST"]].copy()
            if len(m_ast) >= 2:
                pm = trend_line_chart(
                    m_ast["Month"].tolist(),
                    m_ast["AST HO"].tolist(),
                    m_ast["AST SPV"].tolist(),
                    title=f"Trend — {key_name}",
                    tmp_dir=tmp_dir, name=f"{div_code}_focus_trend",
                )
                story.append(_img(pm, 17.0, 6.5))
                story.append(Spacer(1, 0.3*cm))

            ph = horizontal_bar_chart(
                [ASSET_NAMES.get(r, r) for r in ast_sub["Asset ST"]],
                ast_sub["AST HO"].tolist(),
                title=f"All Asset Ratings — {div_name}",
                tmp_dir=tmp_dir, name=f"{div_code}_focus_hbar",
                height=max(260, len(ast_sub)*28+80),
            )
            story.append(_img(ph, 17.0, max(6.5, len(ast_sub)*0.75+2.0)))

        story.append(PageBreak())

    # ── CONCLUSION ───────────────────────────────────────────────────────────
    story += _section("Conclusion", sty)
    best_name  = DIV_NAMES.get(data["best_div"],  data["best_div"])
    worst_name = DIV_NAMES.get(data["worst_div"], data["worst_div"])
    best_r     = float(dr.loc[dr["Division CT"]==data["best_div"],  "Division HO"].iloc[0])
    worst_r    = float(dr.loc[dr["Division CT"]==data["worst_div"], "Division HO"].iloc[0])

    for b in [
        (f"The {data['proj_code']} project for <b>{month_str}</b> received HO: <b>{pho:.2f}</b> "
         f"and SPV: <b>{pspv:.2f}</b>."),
        "The audit covers: Roadway, Structures, Road Signage and Furniture, "
        "Project Facilities, Landscaping, and ATMS.",
        f"Best category: <b>{best_name}</b> — HO <b>{best_r:.2f}</b>.",
        (f"Lowest category: <b>{worst_name}</b> — HO <b>{worst_r:.2f}</b>. "
         f"Targeted corrective actions are recommended."),
        "Ratings combine digital image-based auditing and conventional field auditing.",
    ]:
        story.append(Paragraph(f"• {b}", sty["body"]))
        story.append(Spacer(1, 0.2*cm))

    doc.build(story, onFirstPage=_footer_portrait, onLaterPages=_footer_portrait)
    print(f"  ✅ Report PDF  →  {out_path}")


# ─────────────────────────────────────────────────────────────────────────────
# APPENDIX PDF
# ─────────────────────────────────────────────────────────────────────────────
def build_appendix_pdf(data: dict, out_path: str):
    import pandas as pd
    feb       = data["feb"]
    tm        = data["tm"]
    month_str = tm.strftime("%B %Y")
    sty       = _styles()

    COLS = ["Project Name","Roadaid ID","Category","Asset Type",
            "Direction","Road Type","Chainage","Parameter",
            "Concern Raised","SPV Rating","HO Rating"]
    avail = [c for c in COLS if c in feb.columns]
    df_out = (feb[avail].copy()
              .sort_values([c for c in ["Category","Roadaid ID","Chainage"] if c in avail])
              .reset_index(drop=True))

    for col in ["SPV Rating","HO Rating"]:
        if col in df_out.columns:
            df_out[col] = df_out[col].apply(
                lambda x: str(int(x)) if pd.notnull(x) and isinstance(x,(int,float)) else "")

    doc = SimpleDocTemplate(out_path, pagesize=landscape(A4),
                            topMargin=1.5*cm, bottomMargin=1.5*cm,
                            leftMargin=1*cm, rightMargin=1*cm,
                            title=f"Appendix – {month_str}")
    story = []

    # Title banner
    ts = ParagraphStyle("AT", fontSize=12, fontName="Helvetica-Bold",
                        textColor=RL_WHITE, alignment=TA_CENTER, leading=18)
    title_tbl = Table([[Paragraph(
        f"Appendix — Detailed Audit Observations | {month_str} | {data['proj_code']}", ts
    )]], colWidths=[27*cm])
    title_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), RL_PRIMARY),
        ("TOPPADDING",    (0,0),(-1,-1), 12),
        ("BOTTOMPADDING", (0,0),(-1,-1), 12),
    ]))
    story.append(title_tbl)
    story.append(Table([[""]], colWidths=[27*cm], rowHeights=[0.2*cm],
                       style=TableStyle([("BACKGROUND",(0,0),(-1,-1),RL_CYAN)])))
    story.append(Spacer(1, 0.3*cm))

    # Stats bar
    ss = ParagraphStyle("SS", fontSize=9, leading=13)
    stat_tbl = Table([[
        Paragraph(f"<b>Total Observations:</b> {len(df_out):,}", ss),
        Paragraph(f"<b>Unique Assets:</b> {feb['Roadaid ID'].nunique():,}", ss),
        Paragraph(f"<b>Categories:</b> {feb['Category'].nunique()}", ss),
        Paragraph(f"<b>Month:</b> {month_str}", ss),
        Paragraph(f"<b>Rating 10:</b> {data['overall_counts']['10']:,}", ss),
        Paragraph(f"<b>Rating 5:</b>  {data['overall_counts']['5']:,}", ss),
        Paragraph(f"<b>Rating 1:</b>  {data['overall_counts']['1']:,}", ss),
    ]], colWidths=[3.9*cm]*7)
    stat_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,-1), colors.HexColor(BACKGROUND)),
        ("GRID",          (0,0),(-1,-1), 0.3, RL_BORDER),
        ("TOPPADDING",    (0,0),(-1,-1), 5),
        ("BOTTOMPADDING", (0,0),(-1,-1), 5),
        ("LEFTPADDING",   (0,0),(-1,-1), 6),
        ("FONTSIZE",      (0,0),(-1,-1), 8),
    ]))
    story.append(stat_tbl)
    story.append(Spacer(1, 0.3*cm))

    hs = ParagraphStyle("HDR", fontSize=7, fontName="Helvetica-Bold",
                        textColor=RL_WHITE, alignment=TA_CENTER, leading=9)
    cs = ParagraphStyle("CEL", fontSize=7, fontName="Helvetica",
                        leading=9, textColor=RL_TEXT_DARK)
    headers = ["Project\nName","Roadaid ID","Category","Asset Type",
               "Dir","Road\nType","Chainage","Parameter",
               "Concern\nRaised","SPV\nRating","HO\nRating"]
    col_widths = [1.8,3.0,3.2,3.8,0.8,1.2,1.4,7.8,1.4,1.2,1.2]

    table_data = [[Paragraph(h, hs) for h in headers]]
    for _, row in df_out.iterrows():
        table_data.append([
            Paragraph(str(row.get(c,"")), cs)
            for c in ["Project Name","Roadaid ID","Category","Asset Type",
                      "Direction","Road Type","Chainage","Parameter",
                      "Concern Raised","SPV Rating","HO Rating"]
        ])

    big_tbl = Table(table_data, colWidths=[w*cm for w in col_widths], repeatRows=1)
    big_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),(-1,0),  RL_PRIMARY),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [RL_WHITE, colors.HexColor(BACKGROUND)]),
        ("GRID",          (0,0),(-1,-1), 0.25, RL_BORDER),
        ("TOPPADDING",    (0,0),(-1,-1), 2),
        ("BOTTOMPADDING", (0,0),(-1,-1), 2),
        ("LEFTPADDING",   (0,0),(-1,-1), 3),
        ("RIGHTPADDING",  (0,0),(-1,-1), 3),
        ("FONTSIZE",      (0,0),(-1,-1), 7),
        ("ALIGN",         (9,0),(-1,-1), "CENTER"),
        ("ALIGN",         (4,0),(5,-1),  "CENTER"),
    ]))
    story.append(big_tbl)

    _fl = _make_footer_landscape(data.get("proj_code", "PROJECT"))
    doc.build(story, onFirstPage=_fl, onLaterPages=_fl)
    print(f"  ✅ Appendix PDF →  {out_path}")
