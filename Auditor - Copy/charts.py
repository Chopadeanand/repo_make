"""
charts.py  ── PREMIUM EDITION v2
==================================
Matplotlib chart engine for PDF output, upgraded to Power BI night-mode aesthetic.

Upgrades vs v1
──────────────
• Gradient area fill under all trend lines (stacked fill_between)
• Neon glow on key lines (layered path_effects with alpha halos)
• Top-highlight strip on every bar column
• Donut shadow ring for depth
• Per-bar alpha gradient on vertical count charts
• Glow double-render on horizontal bars
• Tighter neon title accent bar (4 px, glow)
• Consistent 160 dpi output
"""

import os
import tempfile
from typing import List

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.ticker as mticker
import matplotlib.colors as mcolors
import matplotlib.patheffects as pe
from matplotlib.patches import FancyBboxPatch
import numpy as np

# ─────────────────────────────────────────────────────────────────────────────
# COLOUR SYSTEM
# ─────────────────────────────────────────────────────────────────────────────
BG_PAGE    = "#060B18"
BG_CARD    = "#0D1526"
BG_INNER   = "#111827"
GRID_LINE  = "#1A2235"
BORDER_CLR = "#1E293B"

CLR_CYAN   = "#38BDF8"
CLR_CORAL  = "#FB7185"
CLR_GREEN  = "#34D399"
CLR_AMBER  = "#FBBF24"
CLR_RED    = "#F87171"
CLR_PURPLE = "#A78BFA"
CLR_ORANGE = "#FB923C"
CLR_TEAL   = "#2DD4BF"
CLR_PINK   = "#F472B6"
CLR_LIME   = "#A3E635"

MULTI_COLORS = [CLR_CYAN, CLR_CORAL, CLR_GREEN, CLR_AMBER,
                CLR_PURPLE, CLR_TEAL, CLR_PINK, CLR_ORANGE, CLR_LIME]

TEXT_PRIMARY = "#F0F6FC"
TEXT_MUTED   = "#7D8FA9"

# ─────────────────────────────────────────────────────────────────────────────
# GLOBAL RCPARAMS
# ─────────────────────────────────────────────────────────────────────────────
plt.rcParams.update({
    "figure.facecolor":   BG_PAGE,
    "axes.facecolor":     BG_INNER,
    "axes.edgecolor":     BORDER_CLR,
    "axes.linewidth":     0.4,
    "axes.spines.top":    False,
    "axes.spines.right":  False,
    "axes.spines.left":   False,
    "axes.spines.bottom": False,
    "axes.grid":          True,
    "axes.grid.axis":     "y",
    "grid.color":         GRID_LINE,
    "grid.linewidth":     0.6,
    "font.family":        "DejaVu Sans",
    "font.size":          9,
    "xtick.color":        TEXT_MUTED,
    "xtick.labelsize":    8,
    "ytick.color":        TEXT_MUTED,
    "ytick.labelsize":    8,
    "text.color":         TEXT_PRIMARY,
    "legend.frameon":     True,
    "legend.facecolor":   BG_CARD,
    "legend.edgecolor":   BORDER_CLR,
    "legend.fontsize":    8,
    "legend.labelcolor":  TEXT_MUTED,
})


# ─────────────────────────────────────────────────────────────────────────────
# INTERNAL HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _save_fig(fig, tmp_dir: str, name: str) -> str:
    path = os.path.join(tmp_dir, f"{name}.png")
    fig.savefig(path, dpi=160, bbox_inches="tight",
                facecolor=BG_PAGE, edgecolor="none")
    plt.close(fig)
    return path


def _card_fig(w: float, h: float):
    fig   = plt.figure(figsize=(w, h), facecolor=BG_PAGE)
    ax_bg = fig.add_axes([0, 0, 1, 1], zorder=-1)
    ax_bg.set_xlim(0, 1); ax_bg.set_ylim(0, 1)
    ax_bg.axis("off")
    ax_bg.add_patch(FancyBboxPatch(
        (0.004, 0.004), 0.992, 0.992,
        boxstyle="round,pad=0.01",
        linewidth=0.8, edgecolor=BORDER_CLR,
        facecolor=BG_CARD, zorder=-1,
    ))
    # Top accent line
    ax_bg.axhline(0.996, color=CLR_CYAN, lw=0.8, alpha=0.45, zorder=0)
    return fig


def _styled_ax(ax, title: str = "", subtitle: str = ""):
    ax.set_facecolor(BG_INNER)
    ax.tick_params(colors=TEXT_MUTED, labelsize=8, length=0)
    for spine in ax.spines.values():
        spine.set_visible(False)
    ax.grid(True, axis="y", color=GRID_LINE, linewidth=0.6, zorder=0, alpha=0.8)
    ax.set_axisbelow(True)

    if title:
        ax.annotate("", xy=(-0.012, 1.22), xytext=(-0.012, 0.88),
                    xycoords="axes fraction",
                    arrowprops=dict(arrowstyle="-", color=CLR_CYAN, lw=4.0,
                                    connectionstyle="arc3,rad=0"))
        ax.set_title(f"  {title}", fontsize=11, fontweight="bold",
                     color=TEXT_PRIMARY, pad=14, loc="left")
    if subtitle:
        ax.annotate(f"  {subtitle}", xy=(0, 1.08), xycoords="axes fraction",
                    fontsize=8, color=TEXT_MUTED, va="bottom")


def _glow_line(ax, x, y, color, lw=2.5, label="", dashes=()):
    kw = dict(marker="o", ms=7,
              markerfacecolor=BG_CARD, markeredgewidth=2.2,
              markeredgecolor=color, zorder=5)
    if dashes:
        kw["dashes"] = dashes
    line, = ax.plot(x, y, color=color, lw=lw, label=label or None,
                    path_effects=[
                        pe.withStroke(linewidth=lw + 5, foreground=color, alpha=0.10),
                        pe.withStroke(linewidth=lw + 2, foreground=color, alpha=0.18),
                        pe.Normal(),
                    ], **kw)
    return line


def _vbar_label(ax, bar, color, text):
    h = bar.get_height()
    if h > 0:
        ax.text(bar.get_x() + bar.get_width() / 2,
                h + ax.get_ylim()[1] * 0.013,
                text, ha="center", va="bottom", fontsize=7.5,
                fontweight="bold", color=color,
                path_effects=[pe.withStroke(linewidth=2.5, foreground=BG_INNER)])


def _bottom_legend(ax, ncol=4, handles=None, labels=None):
    kw = dict(
        loc="upper center", bbox_to_anchor=(0.5, -0.18),
        ncol=ncol, fontsize=8, frameon=True,
        facecolor=BG_CARD, edgecolor=BORDER_CLR,
        labelcolor=TEXT_MUTED, handlelength=1.8,
        borderpad=0.7, columnspacing=1.1,
    )
    if handles and labels:
        ax.legend(handles=handles, labels=labels, **kw)
    else:
        ax.legend(**kw)


def _month_labels(months):
    return [m.strftime("%b %Y") if hasattr(m, "strftime") else str(m) for m in months]


# ─────────────────────────────────────────────────────────────────────────────
# 1. GROUPED BAR CHART
# ─────────────────────────────────────────────────────────────────────────────
def grouped_bar_chart(
    labels: List[str],
    ho_vals: List[float],
    spv_vals: List[float],
    title: str = "",
    tmp_dir: str = None,
    name: str = "grouped_bar",
    height: int = 380,
) -> str:
    n     = len(labels)
    fig_w = max(10, n * 1.15 + 2)
    fig_h = max(4.4, height / 96)
    fig   = _card_fig(fig_w, fig_h)
    ax    = fig.add_axes([0.07, 0.24, 0.90, 0.62])
    _styled_ax(ax, title)

    x, bw = np.arange(n), 0.34
    bars_ho  = ax.bar(x - bw / 2, ho_vals,  bw, color=CLR_CYAN,  label="HO",
                      zorder=3, linewidth=0, alpha=0.85)
    bars_spv = ax.bar(x + bw / 2, spv_vals, bw, color=CLR_CORAL, label="SPV",
                      zorder=3, linewidth=0, alpha=0.85)

    # Top highlight overlay
    for bar in bars_ho:
        h = bar.get_height()
        ax.add_patch(plt.Rectangle(
            (bar.get_x(), h * 0.80), bw, h * 0.20,
            color=CLR_CYAN, alpha=0.35, zorder=4, linewidth=0))
    for bar in bars_spv:
        h = bar.get_height()
        ax.add_patch(plt.Rectangle(
            (bar.get_x(), h * 0.80), bw, h * 0.20,
            color=CLR_CORAL, alpha=0.35, zorder=4, linewidth=0))

    ax.set_ylim(0, 13)
    for bar, v in zip(bars_ho,  ho_vals):
        _vbar_label(ax, bar, CLR_CYAN,  f"{v:.1f}")
    for bar, v in zip(bars_spv, spv_vals):
        _vbar_label(ax, bar, CLR_CORAL, f"{v:.1f}")

    ax.set_xticks(x)
    ax.set_xticklabels(labels, rotation=22, ha="right", fontsize=8.5, color=TEXT_MUTED)
    ax.set_ylabel("Rating", fontsize=8, color=TEXT_MUTED)
    _bottom_legend(ax)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 2. TREND LINE CHART  (glow lines + gradient fill)
# ─────────────────────────────────────────────────────────────────────────────
def trend_line_chart(
    months,
    ho_vals: List[float],
    spv_vals: List[float],
    title: str = "",
    tmp_dir: str = None,
    name: str = "trend",
    height: int = 320,
) -> str:
    mlabels = _month_labels(months)
    x       = np.arange(len(mlabels))
    fig_w   = max(9, len(x) * 0.9 + 2)
    fig_h   = max(4.0, height / 96)
    fig     = _card_fig(fig_w, fig_h)
    ax      = fig.add_axes([0.08, 0.24, 0.88, 0.62])
    _styled_ax(ax, title)

    all_v = list(ho_vals) + list(spv_vals)
    lo    = max(0, min(all_v) - 0.6)
    hi    = min(12, max(all_v) + 0.9)
    ax.set_ylim(lo, hi)

    ax.fill_between(x, lo, spv_vals, color=CLR_CYAN,  alpha=0.08, zorder=1)
    ax.fill_between(x, lo, ho_vals,  color=CLR_CORAL, alpha=0.08, zorder=1)
    _glow_line(ax, x, spv_vals, CLR_CYAN,  label="SPV")
    _glow_line(ax, x, ho_vals,  CLR_CORAL, label="HO", dashes=(6, 3))

    for i, (vs, vh) in enumerate(zip(spv_vals, ho_vals)):
        ax.annotate(f"{vs:.1f}", (x[i], vs), textcoords="offset points",
                    xytext=(0, 9), ha="center", fontsize=7.5, fontweight="bold",
                    color=CLR_CYAN,
                    path_effects=[pe.withStroke(linewidth=2, foreground=BG_INNER)])
        ax.annotate(f"{vh:.1f}", (x[i], vh), textcoords="offset points",
                    xytext=(0, -14), ha="center", fontsize=7.5, fontweight="bold",
                    color=CLR_CORAL,
                    path_effects=[pe.withStroke(linewidth=2, foreground=BG_INNER)])

    step = 0.1 if (hi - lo) < 1.2 else (0.5 if (hi - lo) < 4 else 1.0)
    ax.yaxis.set_major_locator(mticker.MultipleLocator(step))
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.1f"))
    ax.set_xticks(x)
    ax.set_xticklabels(mlabels, rotation=30, ha="right", fontsize=8, color=TEXT_MUTED)
    ax.set_ylabel("Rating", fontsize=8, color=TEXT_MUTED)
    _bottom_legend(ax)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 3. MULTI-LINE CATEGORY TREND
# ─────────────────────────────────────────────────────────────────────────────
def multi_trend_chart(
    monthly_div,
    div_names: dict,
    title: str = "Category HO Trend",
    subtitle: str = "",
    use_col: str = "Division HO",
    tmp_dir: str = None,
    name: str = "multi_trend",
) -> str:
    divisions = monthly_div["Division CT"].unique()
    fig = _card_fig(12, 5.0)
    ax  = fig.add_axes([0.07, 0.22, 0.88, 0.63])
    _styled_ax(ax, title, subtitle)

    all_vals, handles, leg_labels = [], [], []
    ref_series = None
    for i, div in enumerate(divisions):
        sub = monthly_div[monthly_div["Division CT"] == div].sort_values("Month")
        if sub.empty:
            continue
        xp  = np.arange(len(sub))
        y   = sub[use_col].values
        all_vals.extend(y)
        clr = MULTI_COLORS[i % len(MULTI_COLORS)]
        line = _glow_line(ax, xp, y, clr, lw=2.0)
        handles.append(line)
        leg_labels.append(div_names.get(div, div))
        if ref_series is None or len(sub) > len(ref_series):
            ref_series = sub

    if ref_series is not None:
        xl = _month_labels(ref_series["Month"])
        ax.set_xticks(np.arange(len(xl)))
        ax.set_xticklabels(xl, rotation=30, ha="right", fontsize=8, color=TEXT_MUTED)
    if all_vals:
        lo = max(0, min(all_vals) - 1.0); hi = min(13, max(all_vals) + 1.2)
        ax.set_ylim(lo, hi)

    ax.set_ylabel("Rating", fontsize=8, color=TEXT_MUTED)
    _bottom_legend(ax, ncol=min(7, len(handles)), handles=handles, labels=leg_labels)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 4. CATEGORY COMPARISON BAR
# ─────────────────────────────────────────────────────────────────────────────
def category_comparison_bar(
    labels: List[str],
    ho_vals: List[float],
    spv_vals: List[float],
    title: str = "Category Rating Comparison",
    subtitle: str = "",
    tmp_dir: str = None,
    name: str = "cat_compare",
) -> str:
    n     = len(labels)
    fig_w = max(9, n * 1.35 + 2)
    fig   = _card_fig(fig_w, 4.8)
    ax    = fig.add_axes([0.07, 0.24, 0.90, 0.62])
    _styled_ax(ax, title, subtitle)

    x, bw = np.arange(n), 0.36
    bars_spv = ax.bar(x - bw / 2, spv_vals, bw, color=CLR_CYAN,  label="SPV",
                      zorder=3, linewidth=0, alpha=0.85)
    bars_ho  = ax.bar(x + bw / 2, ho_vals,  bw, color=CLR_CORAL, label="HO",
                      zorder=3, linewidth=0, alpha=0.85)

    ax.set_ylim(0, 13)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, rotation=25, ha="right", fontsize=8.5, color=TEXT_MUTED)
    ax.set_ylabel("Rating", fontsize=8, color=TEXT_MUTED)
    ax.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.0f"))
    _bottom_legend(ax)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 5. DIVERGENCE HORIZONTAL BAR
# ─────────────────────────────────────────────────────────────────────────────
def divergence_bar_chart(
    labels: List[str],
    ho_vals: List[float],
    spv_vals: List[float],
    title: str = "SPV vs HO Divergence",
    subtitle: str = "green = SPV higher",
    tmp_dir: str = None,
    name: str = "divergence",
) -> str:
    diffs = [s - h for s, h in zip(spv_vals, ho_vals)]
    clrs  = [CLR_GREEN if d >= 0 else CLR_RED for d in diffs]
    n     = len(labels)
    fig_h = max(4.0, n * 0.46 + 1.4)
    fig   = _card_fig(7.5, fig_h)
    ax    = fig.add_axes([0.26, 0.12, 0.70, 0.78])
    _styled_ax(ax, title, subtitle)

    y    = np.arange(n)
    # Glow layer first
    ax.barh(y, diffs, color=clrs, height=0.55, linewidth=0, zorder=2, alpha=0.15)
    bars = ax.barh(y, diffs, color=clrs, height=0.55, linewidth=0, zorder=3, alpha=0.88)

    max_abs = max(abs(d) for d in diffs) if diffs else 0.1
    for bar, d in zip(bars, diffs):
        off = max_abs * 0.04
        ax.text(d + (off if d >= 0 else -off),
                bar.get_y() + bar.get_height() / 2,
                f"{d:+.2f}", va="center",
                ha="left" if d >= 0 else "right",
                fontsize=8, fontweight="bold",
                color=CLR_GREEN if d >= 0 else CLR_RED,
                path_effects=[pe.withStroke(linewidth=2.2, foreground=BG_INNER)])

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=8.5, color=TEXT_MUTED)
    ax.axvline(0, color=BORDER_CLR, lw=1.0, zorder=5)
    ax.grid(True, axis="x", color=GRID_LINE, linewidth=0.6)
    ax.grid(False, axis="y")
    ax.set_xlabel("SPV − HO", fontsize=8, color=TEXT_MUTED)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 6. RATING DISTRIBUTION DONUT
# ─────────────────────────────────────────────────────────────────────────────
def count_donut_chart(
    counts: dict,
    title: str = "Rating Distribution",
    tmp_dir: str = None,
    name: str = "counts_donut",
    height: int = 300,
) -> str:
    r10   = counts.get("10", 0)
    r5    = counts.get("5",  0)
    r1    = counts.get("1",  0)
    total = r10 + r5 + r1

    fig   = _card_fig(5.6, max(4.2, height / 96))
    ax    = fig.add_subplot(111)
    ax.set_facecolor(BG_CARD)
    fig.patch.set_facecolor(BG_PAGE)

    # Shadow ring
    ax.pie([r10, r5, r1], colors=["#000"] * 3,
           wedgeprops=dict(width=0.60, edgecolor="none"),
           startangle=90, radius=1.06)

    vals = [r10, r5, r1]; clrs = [CLR_GREEN, CLR_AMBER, CLR_RED]
    wedges, _, autotexts = ax.pie(
        vals, colors=clrs, explode=[0.04, 0, 0],
        autopct="%1.1f%%", startangle=90, pctdistance=0.78,
        wedgeprops=dict(width=0.54, edgecolor=BG_CARD, linewidth=3.0),
    )
    for at in autotexts:
        at.set_fontsize(8.5); at.set_fontweight("bold"); at.set_color(BG_PAGE)

    ax.text(0,  0.10, f"{total:,}", ha="center", va="center",
            fontsize=19, fontweight="bold", color=TEXT_PRIMARY)
    ax.text(0, -0.22, "Total", ha="center", va="center",
            fontsize=8.5, color=TEXT_MUTED)

    patches = [mpatches.Patch(color=c, label=l) for c, l in [
        (CLR_GREEN, f"Excellent (10)  {r10:,}"),
        (CLR_AMBER, f"Fair (5)        {r5:,}"),
        (CLR_RED,   f"Poor (1)        {r1:,}"),
    ]]
    ax.legend(handles=patches, loc="lower center",
              bbox_to_anchor=(0.5, -0.28), ncol=1, fontsize=8,
              frameon=True, facecolor=BG_CARD, edgecolor=BORDER_CLR,
              labelcolor=TEXT_MUTED)

    if title:
        ax.set_title(f"  {title}", fontsize=11, fontweight="bold",
                     color=TEXT_PRIMARY, pad=14)
    for spine in ax.spines.values():
        spine.set_visible(False)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 7. VERTICAL COUNT BAR
# ─────────────────────────────────────────────────────────────────────────────
def vertical_count_bar(
    labels: List[str],
    vals: List[float],
    title: str = "",
    color: str = CLR_CYAN,
    tmp_dir: str = None,
    name: str = "vbar",
    height: int = 300,
) -> str:
    n     = len(labels)
    fig_w = max(7, n * 0.95 + 2)
    fig_h = max(4.0, height / 96)
    fig   = _card_fig(fig_w, fig_h)
    ax    = fig.add_axes([0.09, 0.24, 0.88, 0.64])
    _styled_ax(ax, title)

    max_v = max(vals, default=1)
    base  = mcolors.to_rgb(color)
    bclrs = [(*base, 0.35 + 0.60 * (v / max_v)) for v in vals]
    bars  = ax.bar(range(n), vals, color=bclrs, width=0.56, linewidth=0, zorder=3)

    for bar, v in zip(bars, vals):
        # Top highlight
        ax.add_patch(plt.Rectangle(
            (bar.get_x(), v * 0.84), bar.get_width(), v * 0.16,
            color=color, alpha=0.28, zorder=4, linewidth=0))
        ax.text(bar.get_x() + bar.get_width() / 2, v + max_v * 0.018,
                f"{int(v)}", ha="center", va="bottom",
                fontsize=8, fontweight="bold", color=color,
                path_effects=[pe.withStroke(linewidth=2.5, foreground=BG_INNER)])

    ax.set_xticks(range(n))
    ax.set_xticklabels(labels, rotation=22, ha="right", fontsize=8.5, color=TEXT_MUTED)
    ax.set_ylim(0, max_v * 1.32)
    ax.set_ylabel("Count", fontsize=8, color=TEXT_MUTED)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
# 8. HORIZONTAL BAR
# ─────────────────────────────────────────────────────────────────────────────
def horizontal_bar_chart(
    labels: List[str],
    vals: List[float],
    title: str = "",
    color: str = CLR_CYAN,
    tmp_dir: str = None,
    name: str = "hbar",
    height: int = 300,
    xaxis_title: str = "Rating",
) -> str:
    pairs = sorted(zip(labels, vals), key=lambda x: x[1])
    if not pairs:
        labels_s, vals_s = [], []
    else:
        labels_s, vals_s = zip(*pairs)

    is_rating = max(vals_s, default=0) <= 10.5
    bar_clrs  = [
        (CLR_GREEN if v >= 9 else (CLR_AMBER if v >= 7 else CLR_RED))
        if is_rating else color
        for v in vals_s
    ]

    n     = len(labels_s)
    fig_h = max(4.0, n * 0.44 + 1.5, height / 96)
    fig   = _card_fig(9, fig_h)
    ax    = fig.add_axes([0.28, 0.12, 0.68, 0.76])
    _styled_ax(ax, title)

    y       = np.arange(n)
    max_val = max(vals_s, default=1)
    # Glow layer
    ax.barh(y, vals_s, color=bar_clrs, height=0.54, linewidth=0, zorder=2, alpha=0.18)
    bars = ax.barh(y, vals_s, color=bar_clrs, height=0.54, linewidth=0, zorder=3, alpha=0.88)

    for bar, v, clr in zip(bars, vals_s, bar_clrs):
        fmt = f"{v:.1f}" if is_rating else f"{int(v)}"
        ax.text(v + max_val * 0.016,
                bar.get_y() + bar.get_height() / 2,
                fmt, va="center", fontsize=8, fontweight="bold",
                color=clr,
                path_effects=[pe.withStroke(linewidth=2.2, foreground=BG_INNER)])

    ax.set_yticks(y)
    ax.set_yticklabels(labels_s, fontsize=8.5, color=TEXT_MUTED)
    ax.set_xlim(0, max_val * 1.24)
    ax.set_xlabel(xaxis_title, fontsize=8, color=TEXT_MUTED)
    ax.grid(True, axis="x", color=GRID_LINE, linewidth=0.6)
    ax.grid(False, axis="y")

    if is_rating:
        patches = [
            mpatches.Patch(color=CLR_GREEN, label="Excellent ≥9"),
            mpatches.Patch(color=CLR_AMBER, label="Good 7–9"),
            mpatches.Patch(color=CLR_RED,   label="Attention <7"),
        ]
        ax.legend(handles=patches, loc="lower right", fontsize=7.5,
                  frameon=True, facecolor=BG_CARD, edgecolor=BORDER_CLR,
                  labelcolor=TEXT_MUTED)
    return _save_fig(fig, tmp_dir, name)


# ─────────────────────────────────────────────────────────────────────────────
def make_tmp_dir() -> str:
    return tempfile.mkdtemp(prefix="audit_charts_")
