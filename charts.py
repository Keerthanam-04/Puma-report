"""Matplotlib charts in the report's navy theme, drawn straight on the slide background.
Each chart is rendered at exactly the size of its picture frame on the slide (constrained layout,
no cropping), so it drops into the template without scaling or distortion. Returns PNG bytes (300 DPI)."""
import io
import warnings

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import Patch

from . import config as C

warnings.filterwarnings("ignore", category=UserWarning)
_have = {f.name for f in font_manager.fontManager.ttflist}
FONT = next((f for f in ("Calibri", "Carlito", "Lato", "DejaVu Sans") if f in _have), "DejaVu Sans")
plt.rcParams["font.family"] = FONT

BGC = "#" + C.BG
GRID = "#" + C.BORDER
TXT = "#" + C.TXT
SLATE, RED, GOLD, GREEN = "#" + C.SLATE, "#" + C.RED, "#" + C.GOLD, "#" + C.GREEN


def _fig(size, horizontal=False):
    fig, ax = plt.subplots(figsize=size, facecolor=BGC, layout="constrained")
    fig.get_layout_engine().set(w_pad=0.03, h_pad=0.03)
    ax.set_facecolor(BGC)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color(GRID)
    ax.tick_params(colors=TXT, labelsize=6.5, length=0)
    (ax.xaxis if horizontal else ax.yaxis).grid(True, color=GRID, linewidth=0.5, alpha=0.8)
    ax.set_axisbelow(True)
    return fig, ax


def _png(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=300, facecolor=BGC)
    plt.close(fig)
    return buf.getvalue()


def _legend(fig, prev_label, cur_label, peak_label=None, has_prev=True, where="outside upper center"):
    h, l = [], []
    if has_prev:
        h.append(Patch(color=SLATE)); l.append(prev_label)
    h.append(Patch(color=RED)); l.append(cur_label)
    if peak_label:
        h.append(Patch(color=GOLD)); l.append(peak_label)
    leg = fig.legend(h, l, loc=where, ncol=len(h), frameon=False, fontsize=6.5, handlelength=1.6, columnspacing=1.2)
    for t in leg.get_texts():
        t.set_color(TXT)


def grouped(cur, prev, cur_label, prev_label, size, fmt="{:.1f}", ylim=None, peak=True, ylabel=None):
    """Prev vs current bars per channel; the highest current bar is gold ('<month> peak')."""
    labels = list(cur)
    has_prev = any(prev.get(l) is not None for l in labels)
    fig, ax = _fig(size)
    n, w = len(labels), (0.38 if has_prev else 0.6)
    vals = [v for v in cur.values() if v is not None]
    top = max(vals) if vals else None
    for i, l in enumerate(labels):
        pv, cv = prev.get(l), cur.get(l)
        if has_prev and pv is not None:
            ax.bar(i - w / 2, pv, w, color=SLATE)
            ax.annotate(fmt.format(pv), (i - w / 2, pv), ha="center", va="bottom", fontsize=5.5, color=TXT,
                        xytext=(0, 1.5), textcoords="offset points")
        if cv is not None:
            x = i + (w / 2 if has_prev else 0)
            ax.bar(x, cv, w, color=GOLD if (peak and cv == top and cv > 0) else RED)
            ax.annotate(fmt.format(cv), (x, cv), ha="center", va="bottom", fontsize=5.5, color="white",
                        xytext=(0, 1.5), textcoords="offset points")
    ax.set_xticks(range(n)); ax.set_xticklabels([l.replace(" ", "\n") for l in labels], fontsize=6.5)
    allv = [v for v in vals + list(prev.values()) if v is not None] + [1]
    ax.set_ylim(*(ylim or (0, max(allv) * 1.12)))
    if ylabel:
        ax.set_ylabel(ylabel, color=TXT, fontsize=6.5)
    _legend(fig, prev_label, cur_label, f"{cur_label} peak" if peak else None, has_prev)
    return _png(fig)


def rr_bars(cur, prev, cur_label, prev_label, size):
    """Response rate: horizontal prev vs current bars, 100% shown in gold."""
    labels = list(cur)[::-1]
    has_prev = any(prev.get(l) is not None for l in labels)
    vals = [v for v in list(cur.values()) + list(prev.values()) if v is not None]
    lo = (int((min(vals) if vals else 99) * 4) / 4) - 0.25
    fig, ax = _fig(size, horizontal=True)
    ax.yaxis.grid(False)
    h = 0.38 if has_prev else 0.6
    for i, l in enumerate(labels):
        pv, cv = prev.get(l), cur.get(l)
        if has_prev and pv is not None:
            ax.barh(i + h / 2, pv - lo, h, left=lo, color=SLATE)
            ax.text(100.03, i + h / 2, f"{pv:.2f}", va="center", fontsize=5.5, color=TXT)
        if cv is not None:
            ax.barh(i - (h / 2 if has_prev else 0), cv - lo, h, left=lo, color=GOLD if cv >= 99.995 else RED)
            ax.text(100.03, i - (h / 2 if has_prev else 0), f"{cv:.2f}", va="center", fontsize=5.5, color="white")
    ax.set_yticks(range(len(labels))); ax.set_yticklabels(labels, fontsize=6.2)
    ax.set_xlim(lo, 100.35); ax.spines["bottom"].set_visible(True)
    ticks = [x for x in (99.0, 99.5, 100.0) if x >= lo - 1e-9] or [100.0]
    ax.set_xticks(ticks); ax.set_xticklabels([f"{x:.1f}" for x in ticks], fontsize=6)
    _legend(fig, prev_label, cur_label, None, has_prev)
    return _png(fig)


def donut(counts, size):
    labels = [k for k, v in counts.items() if v > 0]
    vals = [counts[k] for k in labels]
    fig, ax = plt.subplots(figsize=size, facecolor=BGC, layout="constrained")
    ax.set_facecolor(BGC)
    colors = ["#" + c for c in C.PIE_COLORS][:len(vals)]
    ax.pie(vals, colors=colors, startangle=90, counterclock=False, wedgeprops=dict(width=0.38, edgecolor=BGC, linewidth=1.2))
    ax.text(0, 0.06, f"{sum(vals):,}", ha="center", va="center", color="white", fontsize=14, fontweight="bold")
    ax.text(0, -0.16, "tagged chats", ha="center", va="center", color=TXT, fontsize=6.5)
    leg = fig.legend(ax.patches, [f"{k}: {v:,} chats" for k, v in zip(labels, vals)], loc="outside lower center", ncol=1,
                     frameon=False, fontsize=6.3, handlelength=1, handleheight=0.8, labelspacing=0.35)
    for t in leg.get_texts():
        t.set_color(TXT)
    return _png(fig)


def sentiment_donuts(prev, cur, prev_label, cur_label, size):
    fig, axes = plt.subplots(1, 2, figsize=size, facecolor=BGC, layout="constrained")
    cols = [SLATE, GREEN, RED]
    for ax, data, lab in zip(axes, (prev, cur), (prev_label, cur_label)):
        ax.set_facecolor(BGC)
        if not data or not data.get("total"):
            ax.axis("off"); ax.text(0.5, 0.5, f"{lab}\nn/a", ha="center", va="center", color=TXT, transform=ax.transAxes)
            continue
        ax.pie([data["neutral"], data["positive"], data["negative"]], colors=cols, startangle=90, counterclock=False,
               wedgeprops=dict(width=0.36, edgecolor=BGC, linewidth=1))
        ax.text(0, 0.05, f"{data['positive'] / data['total'] * 100:.1f}%", ha="center", va="center", color=GREEN, fontsize=12, fontweight="bold")
        ax.text(0, -0.2, "positive", ha="center", va="center", color=TXT, fontsize=6.5)
        ax.set_title(lab, color="white", fontsize=8, fontweight="bold")
    leg = fig.legend([Patch(color=c) for c in cols], ["Neutral", "Positive", "Negative"], loc="outside lower center", ncol=3,
                     frameon=False, fontsize=6.8)
    for t in leg.get_texts():
        t.set_color(TXT)
    return _png(fig)


def drivers_bars(rows, prev_label, cur_label, size):
    """rows: [(issue, prev_neg or None, cur_neg)] horizontal grouped bars."""
    fig, ax = _fig(size, horizontal=True)
    ax.yaxis.grid(False)
    ys = list(range(len(rows)))[::-1]
    has_prev = any(r[1] is not None for r in rows)
    h = 0.36 if has_prev else 0.55
    for y, (issue, pv, cv) in zip(ys, rows):
        if has_prev and pv is not None:
            ax.barh(y + h / 2, pv, h, color=SLATE); ax.text(pv, y + h / 2, f" {pv}", va="center", fontsize=6, color=TXT)
        ax.barh(y - (h / 2 if has_prev else 0), cv, h, color=RED)
        ax.text(cv, y - (h / 2 if has_prev else 0), f" {cv}", va="center", fontsize=6, color="white")
    ax.set_yticks(ys); ax.set_yticklabels([r[0] for r in rows], fontsize=6.3)
    ax.set_xlim(0, max([r[2] for r in rows] + [r[1] or 0 for r in rows] + [1]) * 1.25)
    ax.set_xlabel("Negative chats", color=TXT, fontsize=6.3)
    _legend(fig, prev_label, cur_label, None, has_prev)
    return _png(fig)
