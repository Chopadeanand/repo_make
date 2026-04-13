"""
html_dashboard.py  ── PREMIUM EDITION v2
==========================================
Fully self-contained interactive HTML dashboards.

Upgrades vs v1
──────────────
• ApexCharts (replaces Chart.js) — buttery smooth animations, built-in
  tooltips, gradient fills, sparklines, radial gauges, heat-maps
• Glassmorphism card system with backdrop-blur + gradient borders
• Animated counters on KPI values
• Radial / arc gauge for Project Rating KPIs (ApexCharts radialBar)
• Per-division parameter heatmap (horizontal bar sorted by score)
• Floating particle canvas background (subtle, non-distracting)
• Live pulse indicator in header
• Full dark + responsive layout
• Richer per-division deep-dive with parameter table
"""

import json, os
from typing import List
from utils import (DIV_NAMES, DIV_ICONS, ASSET_NAMES, PARAM_NAMES,
                   DIV_ORDER, rating_color, rating_label)

# ── Colour tokens ─────────────────────────────────────────────────────────────
C = {
    "bg_page":  "#060B18",
    "bg_card":  "#0D1526",
    "bg_inner": "#111827",
    "border":   "#1E293B",
    "grid":     "#1A2235",
    "cyan":     "#38BDF8",
    "coral":    "#FB7185",
    "green":    "#34D399",
    "amber":    "#FBBF24",
    "red":      "#F87171",
    "purple":   "#A78BFA",
    "orange":   "#FB923C",
    "teal":     "#2DD4BF",
    "pink":     "#F472B6",
    "lime":     "#A3E635",
    "blue":     "#60A5FA",
    "text":     "#F0F6FC",
    "muted":    "#7D8FA9",
}
MULTI = [C["cyan"], C["coral"], C["green"], C["amber"],
         C["purple"], C["teal"], C["pink"], C["orange"], C["lime"]]

def _j(v):   return json.dumps(v)
def _mo(months): return [m.strftime("%b '%y") if hasattr(m, "strftime") else str(m) for m in months]
def _bc(v):  return C["green"] if v >= 9 else (C["amber"] if v >= 7 else C["red"])
def _rl(v):  return rating_label(v)
import builtins as _bi
_round = _bi.round


# ─────────────────────────────────────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────────────────────────────────────
def _css():
    return f"""
:root{{
  --bg-page:{C['bg_page']};--bg-card:{C['bg_card']};--bg-inner:{C['bg_inner']};
  --border:{C['border']};--grid:{C['grid']};
  --cyan:{C['cyan']};--coral:{C['coral']};--green:{C['green']};
  --amber:{C['amber']};--red:{C['red']};--purple:{C['purple']};
  --text:{C['text']};--muted:{C['muted']};
  --radius:14px;--radius-sm:8px;
}}
*,*::before,*::after{{box-sizing:border-box;margin:0;padding:0}}
html{{font-size:14px;scroll-behavior:smooth}}
body{{background:var(--bg-page);color:var(--text);
  font-family:'Inter','Segoe UI',system-ui,sans-serif;min-height:100vh;overflow-x:hidden}}

#particles{{position:fixed;top:0;left:0;width:100%;height:100%;
  pointer-events:none;z-index:0;opacity:.3}}
.app-shell{{position:relative;z-index:1;display:flex;flex-direction:column;min-height:100vh}}

/* ── Topbar ── */
.topbar{{background:rgba(13,21,38,.88);backdrop-filter:blur(20px);
  -webkit-backdrop-filter:blur(20px);border-bottom:1px solid rgba(56,189,248,.12);
  padding:0 2rem;display:flex;align-items:center;justify-content:space-between;
  height:64px;position:sticky;top:0;z-index:200}}
.tb-left{{display:flex;align-items:center;gap:14px}}
.tb-logo{{width:38px;height:38px;border-radius:10px;
  background:linear-gradient(135deg,var(--cyan),var(--purple));
  display:flex;align-items:center;justify-content:center;
  font-size:1.1rem;font-weight:900;color:#fff;
  box-shadow:0 0 18px rgba(56,189,248,.4)}}
.tb-title{{font-size:.95rem;font-weight:700;letter-spacing:.02em}}
.tb-sub{{font-size:.7rem;color:var(--muted);margin-top:1px}}
.tb-right{{display:flex;align-items:center;gap:.75rem}}
.tb-chip{{background:rgba(56,189,248,.08);border:1px solid rgba(56,189,248,.2);
  border-radius:20px;padding:4px 14px;font-size:.72rem;color:var(--cyan);
  font-weight:600;white-space:nowrap}}
.tb-pulse{{width:8px;height:8px;border-radius:50%;background:var(--green);
  box-shadow:0 0 0 0 rgba(52,211,153,.5);animation:pulse 2.5s ease infinite}}
@keyframes pulse{{
  0%{{box-shadow:0 0 0 0 rgba(52,211,153,.5)}}
  70%{{box-shadow:0 0 0 8px rgba(52,211,153,0)}}
  100%{{box-shadow:0 0 0 0 rgba(52,211,153,0)}}
}}

/* ── Nav ── */
.nav-wrap{{background:rgba(6,11,24,.8);backdrop-filter:blur(12px);
  border-bottom:1px solid var(--border);padding:0 2rem;
  display:flex;overflow-x:auto;scrollbar-width:none;
  position:sticky;top:64px;z-index:190}}
.nav-wrap::-webkit-scrollbar{{display:none}}
.nav-tab{{padding:13px 20px;font-size:.78rem;font-weight:600;color:var(--muted);
  cursor:pointer;border:none;border-bottom:2px solid transparent;
  background:none;white-space:nowrap;transition:all .2s;letter-spacing:.02em}}
.nav-tab:hover{{color:var(--text)}}
.nav-tab.active{{color:var(--cyan);border-bottom-color:var(--cyan)}}

/* ── Pages ── */
.page{{display:none;padding:1.75rem 2rem 4rem;max-width:1600px;margin:0 auto;width:100%}}
.page.active{{display:block;animation:fadeUp .28s cubic-bezier(.22,.68,0,1.2)}}
@keyframes fadeUp{{from{{opacity:0;transform:translateY(12px)}}to{{opacity:1;transform:none}}}}

/* ── KPI strip ── */
.kpi-strip{{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));
  gap:1rem;margin-bottom:1.5rem}}
.kpi-card{{background:rgba(13,21,38,.9);border:1px solid rgba(255,255,255,.06);
  border-radius:var(--radius);padding:1.4rem 1.5rem;
  position:relative;overflow:hidden;transition:border-color .25s,box-shadow .25s;cursor:default}}
.kpi-card::before{{content:'';position:absolute;top:0;left:0;right:0;height:1px;
  background:linear-gradient(90deg,transparent,var(--accent,var(--cyan)),transparent)}}
.kpi-card::after{{content:'';position:absolute;top:-40%;right:-15%;
  width:160px;height:160px;border-radius:50%;
  background:radial-gradient(circle,var(--accent,var(--cyan)) 0%,transparent 70%);
  opacity:.06;pointer-events:none}}
.kpi-card:hover{{border-color:rgba(56,189,248,.2);box-shadow:0 0 28px rgba(56,189,248,.07)}}
.kpi-icon{{font-size:1.3rem;margin-bottom:.55rem;display:block}}
.kpi-label{{font-size:.62rem;font-weight:700;text-transform:uppercase;
  letter-spacing:.1em;color:var(--muted);margin-bottom:.45rem}}
.kpi-value{{font-size:2.2rem;font-weight:800;line-height:1;
  color:var(--accent,var(--cyan));font-variant-numeric:tabular-nums;margin-bottom:.3rem}}
.kpi-sub{{font-size:.72rem;color:var(--muted);line-height:1.4}}
.kpi-delta{{display:inline-flex;align-items:center;gap:4px;font-size:.7rem;
  font-weight:700;padding:3px 10px;border-radius:6px;margin-top:.5rem}}
.kpi-delta.up{{background:rgba(52,211,153,.12);color:var(--green)}}
.kpi-delta.down{{background:rgba(248,113,113,.12);color:var(--red)}}
.kpi-gauge{{position:absolute;bottom:.8rem;right:.8rem;width:68px;height:68px;opacity:.9}}

/* ── Grids ── */
.g1{{margin-bottom:1rem}}
.g2{{display:grid;grid-template-columns:1fr 1fr;gap:1rem;margin-bottom:1rem}}
.g3{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:1rem;margin-bottom:1rem}}
@media(max-width:1100px){{.g2,.g3{{grid-template-columns:1fr}}}}

/* ── Chart card ── */
.cc{{background:rgba(13,21,38,.9);border:1px solid rgba(255,255,255,.06);
  border-radius:var(--radius);padding:1.4rem 1.5rem 1.2rem;
  backdrop-filter:blur(8px);transition:border-color .25s;overflow:hidden;position:relative}}
.cc:hover{{border-color:rgba(56,189,248,.14)}}
.cc::before{{content:'';position:absolute;top:0;left:0;right:0;height:1px;
  background:linear-gradient(90deg,transparent,rgba(56,189,248,.25),transparent)}}
.cc-hdr{{display:flex;align-items:flex-start;justify-content:space-between;
  gap:12px;margin-bottom:1.1rem}}
.cc-hdr-left{{display:flex;align-items:flex-start;gap:10px}}
.cc-bar{{width:3px;min-height:36px;border-radius:2px;
  background:linear-gradient(180deg,var(--cyan),var(--purple));flex-shrink:0;margin-top:2px}}
.cc-title{{font-size:.9rem;font-weight:700;color:var(--text);line-height:1.3}}
.cc-sub{{font-size:.71rem;color:var(--muted);margin-top:3px}}
.cc-badge{{font-size:.68rem;font-weight:700;padding:3px 10px;border-radius:6px;
  border:1px solid rgba(56,189,248,.25);color:var(--cyan);
  background:rgba(56,189,248,.08);white-space:nowrap;flex-shrink:0;
  align-self:flex-start;margin-top:2px}}
.cc-wrap{{background:rgba(6,11,24,.55);border-radius:var(--radius-sm);
  padding:.8rem .4rem .4rem}}

/* ── Division header ── */
.div-hdr{{display:flex;align-items:center;gap:14px;margin-bottom:1.2rem;
  padding:1rem 1.2rem;background:rgba(56,189,248,.04);
  border:1px solid rgba(56,189,248,.1);border-radius:var(--radius)}}
.div-icon{{font-size:2rem}}
.div-name{{font-size:1.05rem;font-weight:700}}
.div-subtitle{{font-size:.72rem;color:var(--muted);margin-top:2px}}
.div-pills{{margin-left:auto;display:flex;gap:.5rem;flex-wrap:wrap}}
.pill{{padding:4px 13px;border-radius:20px;font-size:.75rem;font-weight:700;
  border:1px solid currentColor;white-space:nowrap;background:rgba(0,0,0,.3)}}

/* ── Insight ── */
.insight{{background:linear-gradient(135deg,rgba(56,189,248,.06),rgba(167,139,250,.04));
  border:1px solid rgba(56,189,248,.18);border-left:3px solid var(--cyan);
  border-radius:var(--radius);padding:1rem 1.4rem;margin-bottom:1.5rem;
  font-size:.83rem;line-height:1.8;position:relative;overflow:hidden}}
.insight::after{{content:'💡';position:absolute;right:1.2rem;top:50%;
  transform:translateY(-50%);font-size:2.2rem;opacity:.1}}
.insight strong{{color:var(--cyan)}}

/* ── Table ── */
.dt{{width:100%;border-collapse:collapse;font-size:.8rem}}
.dt thead th{{background:rgba(6,11,24,.8);color:var(--muted);font-weight:700;
  padding:10px 14px;text-align:left;border-bottom:1px solid var(--border);
  font-size:.68rem;text-transform:uppercase;letter-spacing:.08em}}
.dt tbody td{{padding:10px 14px;border-bottom:1px solid rgba(255,255,255,.03);
  color:var(--text);transition:background .15s}}
.dt tbody tr:hover td{{background:rgba(56,189,248,.04)}}
.dt tbody tr:last-child td{{border-bottom:none}}
.bp{{display:inline-block;padding:3px 10px;border-radius:10px;font-size:.7rem;
  font-weight:700;border:1px solid currentColor;background:rgba(0,0,0,.3)}}
.rating-bar{{height:5px;border-radius:3px;
  background:linear-gradient(90deg,var(--color,var(--cyan)),transparent);
  display:inline-block;vertical-align:middle;margin-left:8px}}

/* ── Misc ── */
.sdiv{{border:none;border-top:1px solid var(--border);margin:1.5rem 0}}
.footer{{text-align:center;padding:2rem;font-size:.72rem;color:var(--muted);
  border-top:1px solid var(--border);margin-top:2rem;background:rgba(6,11,24,.6)}}
.footer span{{color:var(--cyan)}}
::-webkit-scrollbar{{width:6px;height:6px}}
::-webkit-scrollbar-track{{background:var(--bg-page)}}
::-webkit-scrollbar-thumb{{background:var(--border);border-radius:3px}}
"""


# ─────────────────────────────────────────────────────────────────────────────
# DATA helpers
# ─────────────────────────────────────────────────────────────────────────────

def _proj_trend_series(data):
    mp  = data["monthly_proj"].sort_values("Month")
    lbl = _mo(mp["Month"].tolist())
    ho  = [_round(v, 2) for v in mp["Division HO"].tolist()]
    spv = [_round(v, 2) for v in mp["Division SPV"].tolist()]
    return lbl, ho, spv

def _cat_bar_series(data):
    dr = data["div_ratings"]
    labels, ho_v, spv_v, clrs = [], [], [], []
    for dc in DIV_ORDER:
        r = dr[dr["Division CT"] == dc]
        if r.empty:
            continue
        labels.append(DIV_NAMES.get(dc, dc))
        hv = _round(float(r["Division HO"].iloc[0]), 2)
        sv = _round(float(r["Division SPV"].iloc[0]), 2)
        ho_v.append(hv); spv_v.append(sv); clrs.append(_bc(hv))
    return labels, ho_v, spv_v, clrs

def _multi_trend_series(data):
    md   = data["monthly_div"].sort_values("Month")
    divs = [dc for dc in DIV_ORDER if dc in md["Division CT"].values]
    if not divs:
        return [], []
    ref = md[md["Division CT"] == divs[0]]["Month"].tolist()
    lbl = _mo(ref)
    series = []
    for i, dc in enumerate(divs):
        sub  = md[md["Division CT"] == dc].sort_values("Month")
        vals = [_round(v, 2) for v in sub["Division HO"].tolist()]
        series.append({"name": DIV_NAMES.get(dc, dc), "data": vals,
                        "color": MULTI[i % len(MULTI)]})
    return lbl, series

def _asset_series(data, div_code):
    sub = data["asset_ratings"][data["asset_ratings"]["Division CT"] == div_code]
    if sub.empty:
        return [], [], []
    labels = [ASSET_NAMES.get(r, r) for r in sub["Asset ST"]]
    ho_v   = [_round(float(v), 2) for v in sub["AST HO"]]
    spv_v  = [_round(float(v), 2) for v in sub["AST SPV"]]
    return labels, ho_v, spv_v

def _div_trend_series(data, div_code):
    sub = (data["monthly_div"][data["monthly_div"]["Division CT"] == div_code]
           .sort_values("Month"))
    if sub.empty:
        return [], [], []
    lbl = _mo(sub["Month"].tolist())
    ho  = [_round(v, 2) for v in sub["Division HO"].tolist()]
    spv = [_round(v, 2) for v in sub["Division SPV"].tolist()]
    return lbl, ho, spv

def _divergence_series(data):
    dr = data["div_ratings"]
    labels, diffs, clrs = [], [], []
    for dc in DIV_ORDER:
        r = dr[dr["Division CT"] == dc]
        if r.empty:
            continue
        d = _round(float(r["Division SPV"].iloc[0]) - float(r["Division HO"].iloc[0]), 2)
        labels.append(DIV_NAMES.get(dc, dc))
        diffs.append(d)
        clrs.append(C["green"] if d >= 0 else C["red"])
    return labels, diffs, clrs

def _param_rows(data, div_code):
    pr = data["param_ratings"][data["param_ratings"]["Division CT"] == div_code]
    rows = []
    for _, r in pr.iterrows():
        rows.append({"x": PARAM_NAMES.get(r["Param"], r["Param"]),
                     "y": _round(float(r["AST HO"]), 2)})
    return rows


# ─────────────────────────────────────────────────────────────────────────────
# HTML COMPONENT BUILDERS
# ─────────────────────────────────────────────────────────────────────────────

def _kpi_strip_html(data, ho_only):
    pho  = data["proj_ho"]; pspv = data["proj_spv"]
    dr   = data["div_ratings"]
    best = dr.loc[dr["Division HO"].idxmax()]
    wrst = dr.loc[dr["Division HO"].idxmin()]
    delta = data.get("mom_delta_ho")
    c     = data["overall_counts"]
    m_str = data["tm"].strftime("%B %Y")

    ho_c = _bc(pho); spv_c = _bc(pspv)
    bn = DIV_NAMES.get(best["Division CT"], best["Division CT"])
    wn = DIV_NAMES.get(wrst["Division CT"], wrst["Division CT"])
    bi = DIV_ICONS.get(best["Division CT"], ""); wi = DIV_ICONS.get(wrst["Division CT"], "")
    bv = float(best["Division HO"]); wv = float(wrst["Division HO"])
    pct = c["10"] / c["total"] * 100 if c["total"] else 0

    delta_html = ""
    if delta is not None:
        cls = "up" if delta >= 0 else "down"
        sym = "↑" if delta >= 0 else "↓"
        delta_html = f'<div class="kpi-delta {cls}">{sym} {abs(delta):.2f} vs prev month</div>'

    spv_card = "" if ho_only else f"""
    <div class="kpi-card" style="--accent:{spv_c}">
      <span class="kpi-icon">🎯</span>
      <div class="kpi-label">SPV Project Rating</div>
      <div class="kpi-value" data-count="{pspv:.2f}">{pspv:.2f}</div>
      <div class="kpi-sub">{_rl(pspv)} · {m_str}</div>
      <div id="gauge_spv" class="kpi-gauge"></div>
    </div>"""

    return f"""
<div class="kpi-strip">
  <div class="kpi-card" style="--accent:{ho_c}">
    <span class="kpi-icon">📊</span>
    <div class="kpi-label">HO Project Rating</div>
    <div class="kpi-value" data-count="{pho:.2f}">{pho:.2f}</div>
    <div class="kpi-sub">{_rl(pho)} · {m_str}</div>
    {delta_html}
    <div id="gauge_ho" class="kpi-gauge"></div>
  </div>
  {spv_card}
  <div class="kpi-card" style="--accent:{C['green']}">
    <span class="kpi-icon">🏆</span>
    <div class="kpi-label">Best Division</div>
    <div class="kpi-value" style="font-size:1.3rem">{bi} {bn}</div>
    <div class="kpi-sub">HO: <strong style="color:{C['green']}">{bv:.2f}</strong> — {_rl(bv)}</div>
  </div>
  <div class="kpi-card" style="--accent:{C['red']}">
    <span class="kpi-icon">⚠️</span>
    <div class="kpi-label">Needs Attention</div>
    <div class="kpi-value" style="font-size:1.3rem">{wi} {wn}</div>
    <div class="kpi-sub">HO: <strong style="color:{C['red']}">{wv:.2f}</strong> — {_rl(wv)}</div>
  </div>
  <div class="kpi-card" style="--accent:{C['cyan']}">
    <span class="kpi-icon">🔢</span>
    <div class="kpi-label">Total Observations</div>
    <div class="kpi-value" data-count="{c['total']}" style="font-size:1.75rem">{c['total']:,}</div>
    <div class="kpi-sub">{pct:.1f}% excellent · {c['1']:,} need work</div>
  </div>
</div>"""


def _insight_html(data):
    pho   = data["proj_ho"]; dr = data["div_ratings"]
    best  = data["best_div"]; bv = float(dr.loc[dr["Division CT"] == best, "Division HO"].iloc[0])
    worst = data["worst_div"]; wv = float(dr.loc[dr["Division CT"] == worst, "Division HO"].iloc[0])
    delta = data.get("mom_delta_ho"); m_str = data["tm"].strftime("%B %Y")
    c     = data["overall_counts"]; pct = c["10"] / c["total"] * 100 if c["total"] else 0
    dtxt  = ""
    if delta is not None:
        d   = "improved" if delta >= 0 else "declined"
        clr = C["green"] if delta >= 0 else C["red"]
        dtxt = f'HO Rating <strong style="color:{clr}">{d} by {abs(delta):.2f}</strong> month-over-month. &nbsp;'
    return f"""
<div class="insight">
  {dtxt}Project HO for <strong>{m_str}</strong>:
  <strong>{pho:.2f}</strong> ({_rl(pho)}). &nbsp;
  Best: <strong>{DIV_NAMES.get(best, best)}</strong> ({bv:.2f}). &nbsp;
  Attention: <strong>{DIV_NAMES.get(worst, worst)}</strong> ({wv:.2f}). &nbsp;
  <strong>{pct:.1f}%</strong> of {c['total']:,} observations rated Excellent.
</div>"""


def _cc(chart_id, title, subtitle, height=300, badge=""):
    bdg = f'<div class="cc-badge">{badge}</div>' if badge else ""
    return f"""
<div class="cc">
  <div class="cc-hdr">
    <div class="cc-hdr-left">
      <div class="cc-bar"></div>
      <div><div class="cc-title">{title}</div><div class="cc-sub">{subtitle}</div></div>
    </div>
    {bdg}
  </div>
  <div class="cc-wrap"><div id="{chart_id}" style="min-height:{height}px"></div></div>
</div>"""


def _summary_table_html(data, ho_only):
    dr   = data["div_ratings"]
    rows = ""
    for _, r in dr.sort_values("Division HO", ascending=False).iterrows():
        dc  = r["Division CT"]; ho = float(r["Division HO"]); spv = float(r["Division SPV"])
        clr = _bc(ho); bw = int(ho / 10 * 72)
        spv_td = "" if ho_only else f'<td style="color:{C["muted"]};font-variant-numeric:tabular-nums">{spv:.2f}</td>'
        rows += f"""<tr>
          <td><span style="margin-right:6px">{DIV_ICONS.get(dc,"")}</span>{DIV_NAMES.get(dc, dc)}</td>
          <td>
            <strong style="color:{clr};font-variant-numeric:tabular-nums">{ho:.2f}</strong>
            <span class="rating-bar" style="width:{bw}px;--color:{clr}"></span>
          </td>
          {spv_td}
          <td><span class="bp" style="color:{clr};border-color:{clr}">{_rl(ho)}</span></td>
        </tr>"""
    spv_th = "" if ho_only else "<th>SPV</th>"
    return f"""
<div class="cc">
  <div class="cc-hdr"><div class="cc-hdr-left">
    <div class="cc-bar"></div>
    <div><div class="cc-title">Division Rating Summary</div>
      <div class="cc-sub">{data['tm'].strftime('%B %Y')} · Ranked by HO Rating</div>
    </div>
  </div></div>
  <div style="overflow-x:auto">
    <table class="dt">
      <thead><tr><th>Division</th><th>HO Rating</th>{spv_th}<th>Status</th></tr></thead>
      <tbody>{rows}</tbody>
    </table>
  </div>
</div>"""


def _div_page_html(data, div_code, ho_only=False):
    dr  = data["div_ratings"]
    row = dr[dr["Division CT"] == div_code]
    if row.empty:
        return ""
    ho   = float(row["Division HO"].iloc[0]); spv = float(row["Division SPV"].iloc[0])
    name = DIV_NAMES.get(div_code, div_code); icon = DIV_ICONS.get(div_code, "")
    clr  = _bc(ho)

    # Parameter table
    param_rows = data["param_ratings"][data["param_ratings"]["Division CT"] == div_code]
    param_tbl = ""
    if not param_rows.empty:
        prows = ""
        for _, r in param_rows.sort_values("AST HO", ascending=False).iterrows():
            ph = float(r["AST HO"]); ps = float(r["AST SPV"])
            pc = _bc(ph); pname = PARAM_NAMES.get(r["Param"], r["Param"])
            bw = int(ph / 10 * 65)
            _muted = C["muted"]
            spv_td = "" if ho_only else f'<td style="color:{_muted};font-size:.75rem">{ps:.2f}</td>'
            spv_th = "" if ho_only else "<th>SPV</th>"
            prows += f"""<tr>
              <td style="font-size:.75rem">{pname}</td>
              <td>
                <strong style="color:{pc}">{ph:.2f}</strong>
                <span class="rating-bar" style="width:{bw}px;--color:{pc}"></span>
              </td>
              {spv_td}
              <td><span class="bp" style="color:{pc};border-color:{pc};font-size:.65rem">{_rl(ph)}</span></td>
            </tr>"""
        param_sub = "HO only per audit parameter" if ho_only else "HO & SPV per audit parameter"
        spv_th = "" if ho_only else "<th>SPV</th>"
        param_tbl = f"""
<div class="cc" style="margin-top:1rem">
  <div class="cc-hdr"><div class="cc-hdr-left">
    <div class="cc-bar" style="background:linear-gradient(180deg,{C['purple']},{C['pink']})"></div>
    <div><div class="cc-title">Parameter Detail</div>
      <div class="cc-sub">{param_sub}</div>
    </div>
  </div></div>
  <div style="overflow-x:auto"><table class="dt">
    <thead><tr><th>Parameter</th><th>HO Rating</th>{spv_th}<th>Status</th></tr></thead>
    <tbody>{prows}</tbody>
  </table></div>
</div>"""

    _cyan = C["cyan"]
    spv_pill = "" if ho_only else f'<span class="pill" style="color:{_cyan};border-color:{_cyan}">SPV {spv:.2f}</span>'
    asset_sub = "HO only per asset" if ho_only else "HO vs SPV per asset"
    trend_sub = "HO over time" if ho_only else "HO & SPV over time"

    return f"""
<div class="div-hdr">
  <span class="div-icon">{icon}</span>
  <div>
    <div class="div-name">{name}</div>
    <div class="div-subtitle">Deep-Dive · {data['tm'].strftime("%B %Y")}</div>
  </div>
  <div class="div-pills">
    <span class="pill" style="color:{clr};border-color:{clr}">HO {ho:.2f}</span>
    {spv_pill}
    <span class="pill" style="color:{clr};border-color:{clr}">{_rl(ho)}</span>
  </div>
</div>
<div class="g2">
  {_cc(f"asset_{div_code}", "Asset-Level Ratings", asset_sub, 280)}
  {_cc(f"dtrd_{div_code}", "Monthly Trend", trend_sub, 280)}
</div>
<div class="g1">
  {_cc(f"param_{div_code}", "Parameter Heatmap", "HO intensity per parameter", 40 + len(param_rows)*28)}
</div>
{param_tbl}"""


# ─────────────────────────────────────────────────────────────────────────────
# JAVASCRIPT
# ─────────────────────────────────────────────────────────────────────────────

def _build_js(data, ho_only):
    lbl_t, ho_t, spv_t   = _proj_trend_series(data)
    lbl_c, ho_c, spv_c, cat_clrs = _cat_bar_series(data)
    lbl_m, multi_s        = _multi_trend_series(data)
    lbl_t2, ho_t2, spv_t2 = _proj_trend_series(data)   # full (always both)
    lbl_d, diffs, d_clrs  = _divergence_series(data)
    c_cts = data["overall_counts"]
    pho   = data["proj_ho"]; pspv = data["proj_spv"]
    dr    = data["div_ratings"]

    # min for y-axis
    all_vals = ho_t + spv_t
    ymin = max(0, min(all_vals) - 0.8) if all_vals else 0

    # multi-series JSON string
    multi_ds = ",".join([
        f"{{name:{_j(s['name'])},data:{_j(s['data'])},color:'{s['color']}'}}"
        for s in multi_s
    ])

    # pre-compute conditional blocks (avoids backslashes / nested f-strings inside f-string)
    if ho_only:
        divergence_js = ""
    else:
        divergence_js = (
            "// -- Overview: Divergence ----------------------------------------------------------\n"
            "new ApexCharts(document.getElementById('divergence'),{\n"
            "  chart:{type:'bar',height:300,background:'transparent',toolbar:{show:false}},\n"
            "  plotOptions:{bar:{horizontal:true,barHeight:'65%',borderRadius:4,\n"
            "    dataLabels:{position:'right'}}},\n"
            "  series:[{name:'SPV - HO',data:" + _j(diffs) + "}],\n"
            "  xaxis:{categories:" + _j(lbl_d) + ",labels:{style:{colors:MUTED,fontSize:'11px'}},"
            "    axisBorder:{show:false},axisTicks:{show:false}},\n"
            "  yaxis:{labels:{style:{colors:MUTED,fontSize:'11px'}}},\n"
            "  colors:[function(o){return o.value>=0?GREEN:RED}],\n"
            "  dataLabels:{enabled:true,style:{fontSize:'10px',fontWeight:'bold',colors:[TEXT]},offsetX:4,\n"
            "    formatter:function(v){return(v>0?'+':'')+v.toFixed(2)}},\n"
            "  annotations:{xaxis:[{x:0,borderColor:MUTED,strokeDashArray:0,borderWidth:1.5}]},\n"
            "  grid:{borderColor:GRID,strokeDashArray:3,\n"
            "    xaxis:{lines:{show:true}},yaxis:{lines:{show:false}}},\n"
            "  legend:{show:false},\n"
            "  tooltip:{theme:'dark'},\n"
            "  theme:{mode:'dark'},\n"
            "}).render();"
        )

    spv_trend2_series = ("" if ho_only
                         else ",{name:'SPV Rating',data:" + _j(spv_t2) + "}")

    # per-division chart blocks
    div_js = ""
    for dc in DIV_ORDER:
        row = dr[dr["Division CT"] == dc]
        if row.empty:
            continue
        al, ah, as_ = _asset_series(data, dc)
        tl, th, ts  = _div_trend_series(data, dc)
        ph          = _param_rows(data, dc)
        ph_height   = max(120, len(ph) * 28 + 40)

        # HO-only: single series, single colour; Full: two series HO+SPV
        asset_series_js = (
            f"[{{name:'HO',data:{_j(ah)}}}]"
            if ho_only else
            f"[{{name:'HO',data:{_j(ah)}}},{{name:'SPV',data:{_j(as_)}}}]"
        )
        asset_colors_js  = "[CYAN]" if ho_only else "[CYAN,CORAL]"
        asset_col_width  = "'45%'" if ho_only else "'60%'"

        trend_series_js = (
            f"[{{name:'HO',data:{_j(th)}}}]"
            if ho_only else
            f"[{{name:'HO',data:{_j(th)}}},{{name:'SPV',data:{_j(ts)}}}]"
        )
        trend_colors_js  = "[CYAN]" if ho_only else "[CYAN,CORAL]"
        trend_stroke_w   = "[2.5]" if ho_only else "[2.5,2]"
        trend_dash       = "[0]"   if ho_only else "[0,5]"

        div_js += f"""
  if(document.getElementById('asset_{dc}')){{
    new ApexCharts(document.getElementById('asset_{dc}'),{{
      chart:{{type:'bar',height:280,background:'transparent',toolbar:{{show:false}},
        animations:{{enabled:true,easing:'easeinout',speed:700}}}},
      series:{asset_series_js},
      xaxis:{{categories:{_j(al)},labels:{{style:{{colors:MUTED,fontSize:'11px'}},rotate:-30}},
        axisBorder:{{show:false}},axisTicks:{{show:false}}}},
      yaxis:{{min:0,max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
      colors:{asset_colors_js},
      plotOptions:{{bar:{{borderRadius:4,columnWidth:{asset_col_width},dataLabels:{{position:'top'}}}}}},
      dataLabels:{{enabled:true,style:{{fontSize:'9px',fontWeight:'bold'}},offsetY:-4}},
      grid:{{borderColor:GRID,strokeDashArray:3}},
      legend:{{labels:{{colors:MUTED}}}},
      tooltip:{{theme:'dark'}},
      theme:{{mode:'dark'}},
    }}).render();
  }}
  if(document.getElementById('dtrd_{dc}')){{
    new ApexCharts(document.getElementById('dtrd_{dc}'),{{
      chart:{{type:'area',height:280,background:'transparent',toolbar:{{show:false}},
        animations:{{enabled:true,easing:'easeout',speed:900}}}},
      series:{trend_series_js},
      xaxis:{{categories:{_j(tl)},labels:{{style:{{colors:MUTED,fontSize:'11px'}}}},
        axisBorder:{{show:false}},axisTicks:{{show:false}}}},
      yaxis:{{min:0,max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
      colors:{trend_colors_js},
      stroke:{{curve:'smooth',width:{trend_stroke_w},dashArray:{trend_dash}}},
      fill:{{type:'gradient',gradient:{{opacityFrom:.28,opacityTo:.03,shadeIntensity:.4}}}},
      markers:{{size:4,strokeWidth:2,strokeColors:BG_CARD,hover:{{size:6}}}},
      grid:{{borderColor:GRID,strokeDashArray:3}},
      legend:{{labels:{{colors:MUTED}}}},
      tooltip:{{theme:'dark',shared:true,intersect:false}},
      theme:{{mode:'dark'}},
    }}).render();
  }}
  if(document.getElementById('param_{dc}')){{
    var _ph{dc}={_j(ph)};
    if(_ph{dc}.length>0){{
      new ApexCharts(document.getElementById('param_{dc}'),{{
        chart:{{type:'bar',height:{ph_height},background:'transparent',toolbar:{{show:false}}}},
        plotOptions:{{bar:{{horizontal:true,barHeight:'72%',borderRadius:3,
          dataLabels:{{position:'right'}}}}}},
        series:[{{name:'HO',data:_ph{dc}.map(function(d){{return {{x:d.x,y:d.y}}}})}},],
        colors:[function(o){{var v=o.value;return v>=9?GREEN:v>=7?AMBER:RED}}],
        dataLabels:{{enabled:true,style:{{fontSize:'10px',fontWeight:'bold'}},offsetX:4}},
        xaxis:{{min:0,max:10,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}},
          axisBorder:{{show:false}},axisTicks:{{show:false}}}},
        yaxis:{{labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
        grid:{{borderColor:GRID,strokeDashArray:3,
          xaxis:{{lines:{{show:true}}}},yaxis:{{lines:{{show:false}}}}}},
        tooltip:{{theme:'dark'}},
        theme:{{mode:'dark'}},
      }}).render();
    }}
  }}"""

    gauge_spv_js = "" if ho_only else f"""
  if(document.getElementById('gauge_spv')){{
    new ApexCharts(document.getElementById('gauge_spv'),{{
      chart:{{type:'radialBar',height:68,width:68,background:'transparent',
        sparkline:{{enabled:true}}}},
      series:[{_round(pspv/10*100, 1)}],
      plotOptions:{{radialBar:{{hollow:{{size:'52%'}},
        track:{{background:'rgba(255,255,255,.06)'}},
        dataLabels:{{show:false}}}}}},
      colors:['{_bc(pspv)}'],
    }}).render();
  }}"""

    cat_colors_js = (_j(cat_clrs) if ho_only else "[CYAN,CORAL]")

    return f"""<script>
const BG_PAGE='{C['bg_page']}',BG_CARD='{C['bg_card']}',BG_INNER='{C['bg_inner']}';
const GRID='{C['grid']}',MUTED='{C['muted']}',TEXT='{C['text']}';
const CYAN='{C['cyan']}',CORAL='{C['coral']}',GREEN='{C['green']}';
const AMBER='{C['amber']}',RED='{C['red']}',PURPLE='{C['purple']}';

// ── Particle background ──────────────────────────────────────────────────────
(function(){{
  var c=document.getElementById('particles');
  if(!c)return;
  var ctx=c.getContext('2d');
  var W=c.width=window.innerWidth,H=c.height=window.innerHeight;
  var pts=Array.from({{length:55}},function(){{
    return{{x:Math.random()*W,y:Math.random()*H,
      vx:(Math.random()-.5)*.22,vy:(Math.random()-.5)*.22,
      r:Math.random()*1.4+.4,a:Math.random()*.5+.15}};
  }});
  window.addEventListener('resize',function(){{
    W=c.width=window.innerWidth;H=c.height=window.innerHeight;
  }});
  function draw(){{
    ctx.clearRect(0,0,W,H);
    pts.forEach(function(p){{
      p.x+=p.vx;p.y+=p.vy;
      if(p.x<0||p.x>W)p.vx*=-1;if(p.y<0||p.y>H)p.vy*=-1;
      ctx.beginPath();ctx.arc(p.x,p.y,p.r,0,Math.PI*2);
      ctx.fillStyle='rgba(56,189,248,'+p.a+')';ctx.fill();
    }});
    requestAnimationFrame(draw);
  }}
  draw();
}})();

// ── Tab navigation ───────────────────────────────────────────────────────────
document.querySelectorAll('.nav-tab').forEach(function(btn){{
  btn.addEventListener('click',function(){{
    document.querySelectorAll('.nav-tab').forEach(function(b){{b.classList.remove('active')}});
    document.querySelectorAll('.page').forEach(function(p){{p.classList.remove('active')}});
    btn.classList.add('active');
    var el=document.getElementById('page_'+btn.dataset.page);
    if(el)el.classList.add('active');
  }});
}});

// ── Animated counters ────────────────────────────────────────────────────────
document.querySelectorAll('[data-count]').forEach(function(el){{
  var target=parseFloat(el.dataset.count.replace(/,/g,''));
  var isF=el.dataset.count.indexOf('.')>-1;
  var dur=1200,startTime=null;
  function step(ts){{
    if(!startTime)startTime=ts;
    var prog=Math.min((ts-startTime)/dur,1);
    var ease=1-Math.pow(1-prog,4);
    var val=target*ease;
    el.textContent=isF?val.toFixed(2):Math.round(val).toLocaleString();
    if(prog<1)requestAnimationFrame(step);
  }}
  requestAnimationFrame(step);
}});

// ── Gauge: HO ────────────────────────────────────────────────────────────────
if(document.getElementById('gauge_ho')){{
  new ApexCharts(document.getElementById('gauge_ho'),{{
    chart:{{type:'radialBar',height:68,width:68,background:'transparent',
      sparkline:{{enabled:true}}}},
    series:[{_round(pho/10*100, 1)}],
    plotOptions:{{radialBar:{{hollow:{{size:'52%'}},
      track:{{background:'rgba(255,255,255,.06)'}},
      dataLabels:{{show:false}}}}}},
    colors:['{_bc(pho)}'],
  }}).render();
}}
{gauge_spv_js}

// ── Overview: Trend ──────────────────────────────────────────────────────────
new ApexCharts(document.getElementById('proj_trend'),{{
  chart:{{type:'area',height:300,background:'transparent',toolbar:{{show:false}},
    animations:{{enabled:true,easing:'easeout',speed:1000}}}},
  series:[{{name:'HO Rating',data:{_j(ho_t)}}},
    {f"{{name:'SPV Rating',data:{_j(spv_t)}}}" if not ho_only else "null"}
  ].filter(Boolean),
  xaxis:{{categories:{_j(lbl_t)},labels:{{style:{{colors:MUTED,fontSize:'11px'}}}},
    axisBorder:{{show:false}},axisTicks:{{show:false}}}},
  yaxis:{{min:{_round(ymin, 1)},max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
  colors:[CYAN,CORAL],stroke:{{curve:'smooth',width:2.5}},
  fill:{{type:'gradient',gradient:{{opacityFrom:.3,opacityTo:.03}}}},
  markers:{{size:4,strokeWidth:2.5,strokeColors:BG_CARD,hover:{{size:6}}}},
  grid:{{borderColor:GRID,strokeDashArray:3}},
  legend:{{labels:{{colors:MUTED}}}},
  tooltip:{{theme:'dark',shared:true,intersect:false,
    y:{{formatter:function(v){{return v!=null?v.toFixed(2):'—'}}}}}},
  theme:{{mode:'dark'}},
}}).render();

// ── Overview: Category bar ───────────────────────────────────────────────────
new ApexCharts(document.getElementById('cat_bar'),{{
  chart:{{type:'bar',height:300,background:'transparent',toolbar:{{show:false}},
    animations:{{enabled:true,easing:'easeinout',speed:800}}}},
  series:[{{name:'HO Rating',data:{_j(ho_c)}}},
    {f"{{name:'SPV Rating',data:{_j(spv_c)}}}" if not ho_only else "null"}
  ].filter(Boolean),
  xaxis:{{categories:{_j(lbl_c)},labels:{{style:{{colors:MUTED,fontSize:'11px'}},rotate:-20}},
    axisBorder:{{show:false}},axisTicks:{{show:false}}}},
  yaxis:{{min:0,max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
  colors:{cat_colors_js},
  plotOptions:{{bar:{{borderRadius:5,columnWidth:'55%',dataLabels:{{position:'top'}}}}}},
  dataLabels:{{enabled:true,style:{{fontSize:'10px',fontWeight:'bold'}},offsetY:-5}},
  grid:{{borderColor:GRID,strokeDashArray:3}},
  legend:{{labels:{{colors:MUTED}}}},
  tooltip:{{theme:'dark',shared:true,intersect:false}},
  theme:{{mode:'dark'}},
}}).render();

// ── Overview: Donut ──────────────────────────────────────────────────────────
new ApexCharts(document.getElementById('donut'),{{
  chart:{{type:'donut',height:300,background:'transparent',
    animations:{{enabled:true,easing:'easeinout',speed:900}}}},
  series:[{c_cts['10']},{c_cts['5']},{c_cts['1']}],
  labels:['Rating 10 — Excellent','Rating 5 — Fair','Rating 1 — Needs Work'],
  colors:[GREEN,AMBER,RED],
  plotOptions:{{pie:{{donut:{{size:'65%',labels:{{show:true,
    total:{{show:true,label:'Total',color:MUTED,
      formatter:function(w){{return w.globals.seriesTotals.reduce(function(a,b){{return a+b}},0).toLocaleString()}}}},
    value:{{color:TEXT,fontSize:'1.5rem',fontWeight:'800'}}
  }}}}}}}},
  stroke:{{colors:[BG_CARD],width:3}},
  legend:{{position:'bottom',labels:{{colors:MUTED}},markers:{{width:10,height:10,radius:5}}}},
  dataLabels:{{style:{{fontSize:'11px',fontWeight:'bold'}}}},
  tooltip:{{theme:'dark'}},
  theme:{{mode:'dark'}},
}}).render();

{divergence_js}

// ── Trends: multi-division ───────────────────────────────────────────────────
new ApexCharts(document.getElementById('multi_trend'),{{
  chart:{{type:'line',height:360,background:'transparent',toolbar:{{show:false}},
    animations:{{enabled:true,easing:'easeout',speed:1000}}}},
  series:[{multi_ds}],
  xaxis:{{categories:{_j(lbl_m)},labels:{{style:{{colors:MUTED,fontSize:'11px'}}}},
    axisBorder:{{show:false}},axisTicks:{{show:false}}}},
  yaxis:{{min:0,max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
  stroke:{{curve:'smooth',width:2.2}},
  markers:{{size:3.5,strokeWidth:2,strokeColors:BG_CARD,hover:{{size:5}}}},
  grid:{{borderColor:GRID,strokeDashArray:3}},
  legend:{{labels:{{colors:MUTED}},position:'bottom',markers:{{width:10,height:10,radius:5}}}},
  tooltip:{{theme:'dark',shared:true,intersect:false,
    y:{{formatter:function(v){{return v!=null?v.toFixed(2):'—'}}}}}},
  theme:{{mode:'dark'}},
}}).render();

// ── Trends: overall ──────────────────────────────────────────────────────────
new ApexCharts(document.getElementById('proj_trend2'),{{
  chart:{{type:'area',height:300,background:'transparent',toolbar:{{show:false}}}},
  series:[{{name:'HO Rating',data:{_j(ho_t2)}}}{spv_trend2_series}],
  xaxis:{{categories:{_j(lbl_t2)},labels:{{style:{{colors:MUTED,fontSize:'11px'}}}},
    axisBorder:{{show:false}},axisTicks:{{show:false}}}},
  yaxis:{{min:{_round(ymin, 1)},max:11,labels:{{style:{{colors:MUTED,fontSize:'10px'}}}}}},
  colors:{'[CYAN]' if ho_only else '[CYAN,CORAL]'},
  stroke:{{curve:'smooth',width:{'[2.5]' if ho_only else '[2.5,2]'},dashArray:{'[0]' if ho_only else '[0,6]'}}},
  fill:{{type:'gradient',gradient:{{opacityFrom:.22,opacityTo:.02,shadeIntensity:.3}}}},
  markers:{{size:4,strokeWidth:2,strokeColors:BG_CARD,hover:{{size:6}}}},
  grid:{{borderColor:GRID,strokeDashArray:3}},
  legend:{{labels:{{colors:MUTED}}}},
  tooltip:{{theme:'dark',shared:true,intersect:false}},
  theme:{{mode:'dark'}},
}}).render();

// ── Per-division ─────────────────────────────────────────────────────────────
{div_js}
</script>"""


# ─────────────────────────────────────────────────────────────────────────────
# FULL HTML ASSEMBLY
# ─────────────────────────────────────────────────────────────────────────────

def _build_html(data, title, ho_only):
    tm    = data["tm"]
    m_str = tm.strftime("%B %Y")
    dr    = data["div_ratings"]
    proj  = data.get("proj_code", "PROJECT")
    logo_letter = proj[0].upper() if proj else "P"

    proj_trend2_title = "Overall Project Trend (HO vs SPV)" if not ho_only else "Overall Project Trend"

    div_tabs = div_pages = ""
    for dc in DIV_ORDER:
        row = dr[dr["Division CT"] == dc]
        if row.empty:
            continue
        icon = DIV_ICONS.get(dc, ""); name = DIV_NAMES.get(dc, dc)
        div_tabs  += f'<button class="nav-tab" data-page="div_{dc}">{icon} {name}</button>\n'
        div_pages += f'<div class="page" id="page_div_{dc}">{_div_page_html(data, dc, ho_only)}</div>\n'

    spv_label = "HO Only" if ho_only else "HO + SPV"

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1.0">
  <title>{proj} Technical Audit — {title} — {m_str}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap" rel="stylesheet">
  <script src="https://cdn.jsdelivr.net/npm/apexcharts@3.49.0/dist/apexcharts.min.js"></script>
  <style>{_css()}</style>
</head>
<body>
<canvas id="particles"></canvas>
<div class="app-shell">

<header class="topbar">
  <div class="tb-left">
    <div class="tb-logo">{logo_letter}</div>
    <div>
      <div class="tb-title">{proj} Technical Audit &nbsp;—&nbsp; {title}</div>
      <div class="tb-sub">Cube Highways Technologies Pvt. Ltd.</div>
    </div>
  </div>
  <div class="tb-right">
    <div class="tb-chip">{m_str}</div>
    <div class="tb-chip">{spv_label}</div>
    <div class="tb-pulse"></div>
  </div>
</header>

<nav class="nav-wrap">
  <button class="nav-tab active" data-page="overview">📊 Overview</button>
  <button class="nav-tab" data-page="trends">📈 Trends</button>
  <button class="nav-tab" data-page="divisions">🏗 All Divisions</button>
  {div_tabs}
</nav>

<div class="page active" id="page_overview">
  {_insight_html(data)}
  {_kpi_strip_html(data, ho_only)}
  <div class="g2">
    {_cc("proj_trend","Overall Rating Trend",f"Month-over-month · {m_str}",300,"LIVE")}
    {_cc("cat_bar","Division Ratings",f"{'HO only' if ho_only else 'HO vs SPV'} · {m_str}",300)}
  </div>
  <div class="g2">
    {_cc("donut","Rating Distribution","Breakdown on 10 / 5 / 1 scale",300)}
    {"" if ho_only else _cc("divergence","SPV vs HO Divergence","Green = SPV higher · Red = HO higher",300)}
  </div>
  {_summary_table_html(data, ho_only)}
</div>

<div class="page" id="page_trends">
  <div class="g1">{_cc("multi_trend","All-Division HO Trend","Monthly HO across all divisions",360)}</div>
  <div class="g1">{_cc("proj_trend2",proj_trend2_title,"Month-over-month comparison",300)}</div>
</div>

<div class="page" id="page_divisions">
  {_kpi_strip_html(data, ho_only)}
  {_summary_table_html(data, ho_only)}
</div>

{div_pages}

<footer class="footer">
  <span>{proj} Technical Audit — {m_str}</span> &nbsp;·&nbsp;
  Cube Highways Technologies Pvt. Ltd. &nbsp;·&nbsp; Confidential &nbsp;·&nbsp;
  Audit Report Engine Premium v2
</footer>
</div>
{_build_js(data, ho_only)}
</body>
</html>"""


# ─────────────────────────────────────────────────────────────────────────────
# PUBLIC API
# ─────────────────────────────────────────────────────────────────────────────

def build_ho_dashboard(data: dict, out_path: str):
    """HO-only executive HTML dashboard."""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(_build_html(data, "HO Executive Dashboard", ho_only=True))
    print(f"  ✅ HO Dashboard   →  {out_path}")


def build_full_dashboard(data: dict, out_path: str):
    """Full HO + SPV comparison HTML dashboard."""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(_build_html(data, "Full Dashboard — HO & SPV", ho_only=False))
    print(f"  ✅ Full Dashboard  →  {out_path}")