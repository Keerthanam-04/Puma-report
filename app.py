"""PUMA GED Buyer Experience Report builder  -  single-file Streamlit app.

Upload the month's four files -> review -> download the 23-slide PowerPoint.
Run:  streamlit run app.py
Needs next to this file:  templates/puma_master.pptx  (master design)  and  baselines/*.json  (last month's numbers).

Sections (search for the banner lines):
  1 CONFIG   2 PARSING   3 METRICS   4 BASELINE   5 NARRATIVE   6 CHARTS   7 DECK   8 APP
"""
import copy
import datetime as dt
import io
import json
import math
import re
import warnings
from collections import Counter
from pathlib import Path
from types import SimpleNamespace

import numpy as np
import pandas as pd
import streamlit as st
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent


# ====================================================================================================
# 1  CONFIG
# ====================================================================================================
class C:
    """Constants: channels, colours, FX defaults, keyword lists. Edit here."""
    CHANNELS = [
        ("Shopee", "PH"), ("Shopee", "MY"), ("Shopee", "SG"),
        ("Lazada", "PH"), ("Lazada", "MY"), ("Lazada", "SG"),
        ("TikTok", "MY"),
    ]
    CHANNEL_LABELS = [f"{p} {c}" for p, c in CHANNELS]
    SHORT = {l: l.replace(" ", "\n") for l in CHANNEL_LABELS}

    # Currency of each marketplace file (TikTok MY revenue is supplied in USD)
    CURRENCY = {"PH": "PHP", "MY": "MYR", "SG": "SGD"}
    DEFAULT_FX = {"PHP": 0.0175, "MYR": 0.238, "SGD": 0.77, "USD": 1.0}  # per 1 local unit -> USD

    # ISSUE_TYPE -> label used on the category / driver slides
    CATEGORY_MAP = {
        "Delay": "Shipment / Delay", "Damaged Item": "Damaged / Wrong Item", "Wrong Item": "Damaged / Wrong Item",
        "Promotion Issue": "Vouchers & Promotions", "Voucher": "Vouchers & Promotions",
    }
    # Refund + Return are shown together on the enquiry / driver slides
    COMBINED_MAP = {**CATEGORY_MAP, "Refund": "Return/Refund", "Return": "Return/Refund"}

    # Stock / availability detection on buyer messages (regex, case-insensitive). Edit to tune.
    STOCK_REGEX = r"restock|re-stock|out of stock|sold ?out|in stock|unavailable|not available|babalik|bumalik|balik|habis"
    RESTOCK_REGEX = r"restock|re-stock|back in stock"
    GIFT_REGEX = r"\bgift|regalo(?!n)"

    # AI CSAT = chat-analyser score (1-5) shown as %.  Derived from resolution and sentiment tags when the
    # export has no CSAT_PROXY column:  score = BASE + RES * resolved_share + POS * positive_share
    AI_CSAT_BASE, AI_CSAT_RES, AI_CSAT_POS = 3.0, 1.0, 0.875

    # Product line grouping for "products most asked for stock" (first match wins)
    PRODUCT_LINES = [
        (r"ferrari", "Scuderia Ferrari line"),
        (r"backpack|\bbag\b|bags|waist bag|tote|duffel", "Bags/Backpacks line"),
        (r"9-t|suede", "9-T Suede line"),
        (r"speedcat", "Speedcat line"),
        (r"softride", "Softride line"),
        (r"cilia", "Cilia Mode line"),
        (r"caracal", "Caracal line"),
        (r"smash", "Smash line"),
        (r"jersey|fam |malaya|milan|switzerland", "Jerseys / Football line"),
        (r"tacklette", "Tacklette line"),
        (r"c25k", "C25K line"),
        (r"ascenso", "Ascenso line"),
        (r"\btee\b|polo|t-shirt", "Tees / Polos line"),
    ]

    # Palette (matches the October deck)
    BG = "1A1A2E"; CARD = "20203A"; CARD2 = "252545"; BORDER = "3A3A5A"; HEADER = "3A3A66"
    RED = "E63946"; GOLD = "FFC300"; GREEN = "4ADE80"; BLUE = "4A90D9"; SLATE = "4C5270"
    WHITE = "FFFFFF"; TXT = "E4E6F2"; MUTED = "CCCCCC"; GREY = "888888"
    PIE_COLORS = ["E63946", "FFC300", "4C5270", "2EC4B6", "4A90D9", "B388EB", "F4A261", "8A8FB0", "4ADE80", "FF8FA3"]

L = C.CHANNEL_LABELS


# ====================================================================================================
# 2  PARSING
# ====================================================================================================
def _isnull(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or v is getattr(np, "nan", None)


def to_number(v):
    """'₱1,482,367' / 'PHP300880.13' / 12 / '-' -> float or None."""
    if _isnull(v):
        return None
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    s = re.sub(r"[^0-9.\-]", "", str(v))
    try:
        return float(s)
    except ValueError:
        return None


def to_minutes(v):
    """datetime.time / '658.3min' / 76.32 / '01:54:31' -> minutes (float) or None."""
    if _isnull(v):
        return None
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute + v.second / 60
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 60
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    s = str(v).strip().lower()
    m = re.match(r"^(\d+(?:\.\d+)?)\s*min", s)
    if m:
        return float(m.group(1))
    m = re.match(r"^(\d+):(\d+):(\d+)", s)
    if m:
        h, mi, se = map(int, m.groups())
        return h * 60 + mi + se / 60
    try:
        return float(s)
    except ValueError:
        return None


def wmean(values, weights):
    """Weighted mean ignoring None values; None if nothing usable."""
    pairs = [(v, w) for v, w in zip(values, weights) if v is not None and w is not None and w > 0]
    if not pairs:
        return None
    tw = sum(w for _, w in pairs)
    return sum(v * w for v, w in pairs) / tw if tw else None


def find_col(df, *names):
    """Case/punctuation-insensitive column lookup. Returns the real column name or None."""
    norm = lambda s: re.sub(r"[^a-z0-9]", "", str(s).lower())
    lookup = {norm(c): c for c in df.columns}
    for n in names:
        if norm(n) in lookup:
            return lookup[norm(n)]
    return None


def is_hash_name(name):
    """Unnamed products arrive as 32-char hex ids; they are not client-presentable."""
    return isinstance(name, str) and bool(re.fullmatch(r"[0-9a-f]{32}", name.strip().lower()))

# ====================================================================================================
# 3  METRICS
# ====================================================================================================
MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July",
               "August", "September", "October", "November", "December"]


def month_label(ym):
    y, m = ym.split("-")
    return f"{MONTH_NAMES[int(m) - 1]} {y}"


# ----------------------------------------------------------------- helpers
def _sheet(sheets, key):
    for name, df in sheets.items():
        if name.strip().lower().startswith(key):
            return df
    return None


def _num_col(df, *names):
    c = find_col(df, *names)
    return pd.to_numeric(df[c], errors="coerce") if c else pd.Series([np.nan] * len(df), index=df.index, dtype=float)


def parse_day(v, ym):
    """Marketplace exports mix formats: 20261130, 2026-11-01, and day/month-swapped datetimes
    (Shopee stores 1 Nov as 2026-01-11). Resolve against the report month."""
    y, m = int(ym[:4]), int(ym[5:])
    try:
        if isinstance(v, (int, np.integer)) or (isinstance(v, str) and re.fullmatch(r"\d{8}", v.strip())):
            s = str(int(v)) if not isinstance(v, str) else v.strip()
            return dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
        d = pd.to_datetime(v, dayfirst=isinstance(v, str)).date()
    except Exception:
        return None
    if d.month == m:
        return d
    if d.day == m:  # swapped day/month
        try:
            return dt.date(d.year, d.day, d.month)
        except ValueError:
            return d
    return d


def _mean(values):
    v = [x for x in values if x is not None and not (isinstance(x, float) and np.isnan(x))]
    return float(np.mean(v)) if v else None


# ----------------------------------------------------------------- MP workbook
def compute_mp(mp_file, fx, warnings, ym):
    sheets = pd.read_excel(mp_file, sheet_name=None)
    sh, lz, tk = _sheet(sheets, "shopee"), _sheet(sheets, "lazada"), _sheet(sheets, "tiktok")
    cg = next((df for n, df in sheets.items() if "csat" in n.lower()), None)
    for name, df in (("Shopee", sh), ("Lazada", lz), ("TikTok", tk)):
        if df is None:
            raise ValueError(f"The marketplace workbook has no '{name}' sheet.")

    ch, daily, months = {}, Counter(), Counter()

    def put(label, **kw):
        ch.setdefault(label, {}).update(kw)

    def add_daily(g, dates, conv):
        for d, c in zip(dates, conv):
            day = parse_day(d, ym)
            if day:
                months[f"{day.year}-{day.month:02d}"] += 1
            if day and f"{day.year}-{day.month:02d}" == ym and not np.isnan(c):
                daily[day] += float(c)

    # Shopee
    for country, g in sh.groupby(find_col(sh, "Country")):
        if ("Shopee", country) not in C.CHANNELS:
            continue
        conv, resp = _num_col(g, "Chat Enquired"), _num_col(g, "Responded Chats")
        rt = [to_minutes(v) for v in g[find_col(g, "Avg. Response Time")]]
        put(f"Shopee {country}", conversations=float(conv.sum()), responded=float(resp.sum()), avg_rt_min=_mean(rt),
            orders=float(_num_col(g, "Guided Orders").sum()), revenue_local=float(_num_col(g, "Guided Revenue").sum()))
        add_daily(g, g[find_col(g, "Date")], conv)
    # Lazada
    for country, g in lz.groupby(find_col(lz, "Country")):
        if ("Lazada", country) not in C.CHANNELS:
            continue
        conv, resp = _num_col(g, "Received Conversations"), _num_col(g, "Responded Conversations")
        rt = [to_minutes(v) for v in g[find_col(g, "Average Response Time")]]
        put(f"Lazada {country}", conversations=float(conv.sum()), responded=float(resp.sum()), avg_rt_min=_mean(rt),
            orders=float(_num_col(g, "Guided Orders").sum()), revenue_local=float(_num_col(g, "Guided Revenue").sum()))
        add_daily(g, g[find_col(g, "Date")], conv)
    # TikTok MY
    tc = find_col(tk, "Country")
    g = tk[tk[tc] == "MY"] if tc else tk
    conv, nonresp = _num_col(g, "Assigned chats"), _num_col(g, "Non-responded chats").fillna(0)
    rt = [to_minutes(v) for v in g[find_col(g, "Avg. first response time")]]
    put("TikTok MY", conversations=float(conv.sum()), responded=float(conv.sum() - nonresp.sum()),
        avg_rt_min=_mean(rt), orders=None, revenue_local=None)
    add_daily(g, g[find_col(g, "Date")], conv)

    # Marketplace CSAT + guided revenue sheet
    if cg is not None:
        cc, cch, ccs, cgr = (find_col(cg, "Country"), find_col(cg, "Channel"),
                             find_col(cg, "CSAT"), find_col(cg, "Guided Revenue"))
        for _, r in cg.iterrows():
            plat = str(r[cch]).strip().title().replace("Tiktok", "TikTok") if cch else ""
            label = f"{plat} {r[cc]}"
            if label not in ch:
                continue
            v = to_number(r[ccs]) if ccs else None
            if v is not None:
                v = v * 100 if v <= 1 else v
            ch[label]["csat"] = v
            gr = to_number(r[cgr]) if cgr else None
            if gr is not None:
                ch[label]["revenue_local"] = gr
    else:
        warnings.append("No 'CSAT & GR' sheet found: marketplace CSAT is missing and revenue uses daily sums.")

    for label, d in ch.items():
        conv = d.get("conversations") or 0
        d["response_rate"] = (d["responded"] / conv * 100) if conv else None
        country = label.split()[1]
        if label.startswith("TikTok"):
            d["revenue_usd"], d["currency"] = d.get("revenue_local"), "USD"
        else:
            d["currency"] = C.CURRENCY[country]
            d["revenue_usd"] = d["revenue_local"] * fx.get(d["currency"], 1.0) if d.get("revenue_local") is not None else None
        if d.get("csat") == 0:
            warnings.append(f"{label}: CSAT is 0.0% in the workbook. It is shown as reported but left out of the platform average.")
    for label in C.CHANNEL_LABELS:
        if label not in ch:
            warnings.append(f"{label}: no rows found in the marketplace workbook.")
    # Month check: the marketplace workbook must be the same month as Conversations.csv
    if months and months.get(ym, 0) < 0.5 * sum(months.values()):
        mp_month = months.most_common(1)[0][0]
        raise ValueError(f"The marketplace workbook is mostly {month_label(mp_month)} but Conversations.csv is {month_label(ym)}. "
                         "All four files must be from the same month: check that you uploaded the right Conversations.csv.")
    peak = max(daily.items(), key=lambda kv: kv[1]) if daily else None
    days = {"peak_day": peak[0].strftime("%d %b") if peak else None, "peak_value": peak[1] if peak else None,
            "days": len(daily)}
    return ch, days


# --------------------------------------------------------------- Conversations
def _message_text(s):
    """SUMMARY cells hold JSON-in-JSON ('text' / 'txt' / 'content' keys). Return the message text."""
    if not isinstance(s, str):
        return ""
    try:
        v = json.loads(s)
        if isinstance(v, str):
            v = json.loads(v)
        if isinstance(v, dict):
            return str(v.get("text") or v.get("txt") or v.get("content") or "")
    except Exception:
        pass
    m = re.search(r'(?:text|txt|content)\\*"\s*:\s*\\*"(.*)', s)
    return m.group(1) if m else ""


def _read_conversations(conv_file, warnings):
    df = pd.read_csv(conv_file, low_memory=False)
    missing = [c for c in ["PLATFORM", "COUNTRY", "ISSUE_TYPE", "SENTIMENT"] if c not in df.columns]
    if missing:
        raise ValueError(f"Conversations.csv is missing column(s): {', '.join(missing)}")
    df["channel"] = df["PLATFORM"].astype(str) + " " + df["COUNTRY"].astype(str)
    out = ~df["channel"].isin(C.CHANNEL_LABELS)
    if out.any():
        counts = df.loc[out, "channel"].value_counts().to_dict()
        warnings.append("Conversations outside the 7 reporting channels were excluded: "
                        + ", ".join(f"{k} ({v:,})" for k, v in counts.items()) + ".")
    site_map = {}
    if "SITE_NICK_NAME_ID" in df.columns:
        site_map = df[~out].groupby("SITE_NICK_NAME_ID")["channel"].agg(lambda s: s.mode().iat[0]).to_dict()
    d = df[~out].copy()
    ym = None
    if "DATE" in d.columns:
        per = pd.to_datetime(d["DATE"], errors="coerce").dt.to_period("M").dropna()
        if len(per):
            ym = str(per.mode().iat[0])
    return d, site_map, ym


def compute_conversations(d, warnings):
    out = {"tagged_total": int(d["ISSUE_TYPE"].notna().sum()), "conv_rows": int(len(d))}
    cat = d["ISSUE_TYPE"].dropna().map(lambda x: C.CATEGORY_MAP.get(x, x)).value_counts()
    out["categories"] = {k: int(v) for k, v in cat.items()}
    out["return_refund_chats"] = int(d["ISSUE_TYPE"].isin(["Refund", "Return"]).sum())

    te = {}
    for label, g in d.groupby("channel"):
        vc = g["ISSUE_TYPE"].dropna().map(lambda x: C.COMBINED_MAP.get(x, x)).value_counts()
        te[label] = {"top": [[k, int(v)] for k, v in vc.head(3).items()], "total": int(vc.sum())}
    out["top_enquiries"] = te

    s = d["SENTIMENT"].fillna("Neutral")
    out["sentiment"] = {"total": int(len(d)), "positive": int((s == "Positive").sum()),
                        "negative": int((s == "Negative").sum()), "neutral": int((s == "Neutral").sum())}
    out["sentiment_by_channel"] = {
        label: {"pos": int((g["SENTIMENT"] == "Positive").sum()),
                "neg": int((g["SENTIMENT"] == "Negative").sum()), "total": int(len(g))}
        for label, g in d.groupby("channel")}
    drivers = {}
    comb = d["ISSUE_TYPE"].map(lambda x: C.COMBINED_MAP.get(x, x))
    for issue, g in d.groupby(comb):
        drivers[issue] = {"neg": int((g["SENTIMENT"] == "Negative").sum()), "total": int(len(g))}
    out["negative_drivers"] = drivers

    # stock / restock / gifting from buyer message text
    text = (d["SUMMARY"].map(_message_text) if "SUMMARY" in d.columns else pd.Series([""] * len(d), index=d.index)).str.lower()
    stock = text.str.contains(C.STOCK_REGEX, regex=True, na=False)
    restock = stock & text.str.contains(C.RESTOCK_REGEX, regex=True, na=False)
    gift = text.str.contains(C.GIFT_REGEX, regex=True, na=False)
    out["gift_enquiries"] = int(gift.sum())
    sd = d[stock]
    named = sd[sd["PRODUCT_NAME"].notna() & ~sd["PRODUCT_NAME"].astype(str).map(is_hash_name)] if "PRODUCT_NAME" in sd.columns else sd.iloc[0:0]
    prods, lines, pch = Counter(), Counter(), {}
    for _, r in named.iterrows():
        p = str(r["PRODUCT_NAME"]).strip()
        prods[p] += 1
        pch.setdefault(p, Counter())[r["channel"]] += 1
        for rx, line in C.PRODUCT_LINES:
            if re.search(rx, p, re.I):
                lines[line] += 1
                break
    out["stock"] = {
        "mentions": int(stock.sum()), "restock": int(restock.sum()), "identified": int(len(named)),
        "by_channel": {l: int(v) for l, v in sd["channel"].value_counts().items()},
        "lines": [[k, int(v)] for k, v in lines.most_common(3)],
        "products": [{"name": k, "count": int(v), "channels": [c for c, _ in pch[k].most_common()]}
                     for k, v in prods.most_common(10)],
    }

    # AI CSAT: use the export's score if present, else derive from resolution + sentiment tags
    ai = {}
    col = find_col(d, "CSAT_PROXY", "AI_CSAT", "CSAT_SCORE")
    for label, g in d.groupby("channel"):
        if col and pd.to_numeric(g[col], errors="coerce").notna().any():
            ai[label] = float(pd.to_numeric(g[col], errors="coerce").mean() / 5 * 100)
        elif "RESOLVED" in g.columns:
            res = float(g["RESOLVED"].astype(float).mean())
            pos = float((g["SENTIMENT"] == "Positive").mean())
            ai[label] = (C.AI_CSAT_BASE + C.AI_CSAT_RES * res + C.AI_CSAT_POS * pos) / 5 * 100
    if not col:
        warnings.append("No CSAT_PROXY column in Conversations.csv: AI CSAT is derived from resolved % and positive % "
                        "(score = 3 + resolved + 0.875 x positive, on a 1-5 scale).")
    out["ai_csat"] = ai
    return out


# ----------------------------------------------------------------- Products
def compute_top_products(top10_file, site_map, warnings):
    t = pd.read_excel(top10_file)
    cid, cname = find_col(t, "CHANNEL_ID"), find_col(t, "CHANNEL_NAME")
    pn, cnt = find_col(t, "PRODUCT_NAME"), find_col(t, "ENQUIRY_COUNT")
    res = {l: [] for l in C.CHANNEL_LABELS}
    for _, r in t.iterrows():
        label = site_map.get(r[cid]) if cid else None
        if label is None and cid:
            plat = str(r[cid]).split("-")[0].title().replace("Tiktok", "TikTok")
            guess = f"{plat} {str(r[cname]).split('_')[-1]}" if cname else ""
            label = guess if guess in res else None
        if label in res and not is_hash_name(str(r[pn])):
            res[label].append([str(r[pn]).strip(), int(r[cnt])])
    for label in res:
        res[label] = sorted(res[label], key=lambda x: -x[1])[:10]
        if not res[label]:
            warnings.append(f"{label}: no product enquiry rows in the Top-10 file (last month's list is shown for reference if available).")
    return res


def _tokens(name):
    n = re.sub(r"\[.*?\]|\(.*?\)", " ", str(name).lower().replace("\u2019", "'"))
    n = re.sub(r"'s\b", "s", n)
    stop = {"puma", "unisex", "men", "mens", "women", "womens", "and", "the"}
    return {t[:-1] if len(t) > 3 and t.endswith("s") else t for t in re.findall(r"[a-z0-9]+", n) if t not in stop}


def compute_issue_products(top5_file, d, warnings):
    """Return + Refund summed per named product (top-5-by-issue file), with marketplaces from chat data."""
    t = pd.read_csv(top5_file)
    ic, pc, nc = find_col(t, "Issue Type"), find_col(t, "Product Name"), find_col(t, "Enquiry Count")
    d_all = d
    d = d[d["ISSUE_TYPE"].isin(["Refund", "Return"])].copy()
    d["_tok"] = d["PRODUCT_NAME"].map(lambda x: _tokens(x) if isinstance(x, str) else set())
    prod, ex_rows, ex_chats = {}, 0, 0
    for _, r in t[t[ic].isin(["Refund", "Return"])].iterrows():
        name = str(r[pc]).strip()
        if is_hash_name(name):
            ex_rows += 1; ex_chats += int(r[nc]); continue
        p = prod.setdefault(name, {"name": name, "refund": 0, "return": 0})
        p["refund" if r[ic] == "Refund" else "return"] += int(r[nc])
    items = []
    for name, p in prod.items():
        rows = d[d["ISSUE_TYPE"].isin([i.title() for i in ("refund", "return") if p[i] > 0])]
        norm = lambda x: re.sub(r"\s+", " ", re.sub(r"^\[new\]\s*", "", str(x).strip().lower()))
        same = lambda df: df[df["PRODUCT_NAME"].map(lambda x: isinstance(x, str) and norm(x) == norm(name))]
        tk = _tokens(name)
        # marketplaces: exact name in this product's own Return/Refund chats, else exact name in any chat,
        # else word-overlap match
        hit = same(rows)
        if not len(hit):
            hit = same(d_all)
        if not len(hit):
            hit = rows[rows["_tok"].map(lambda s: bool(tk) and tk <= s)]
        p["total"] = p["refund"] + p["return"]
        p["channels"] = [k for k, _ in Counter(hit["channel"]).most_common()]
        items.append(p)
    items.sort(key=lambda x: -x["total"])
    if ex_rows:
        warnings.append(f"{ex_rows} listing-ID row(s) ({ex_chats} chats) in the issue file have no product name and are excluded.")
    return {"items": items[:6], "excluded_rows": ex_rows, "excluded_chats": ex_chats}


# -------------------------------------------------------------------- Snapshot
def compute_snapshot(mp_file, conv_file, top5_file, top10_file, fx=None, ym_override=None):
    fx = {**C.DEFAULT_FX, **(fx or {})}
    warnings = []
    for f in (mp_file, conv_file, top5_file, top10_file):  # uploaded files may have been read before
        if hasattr(f, "seek"):
            f.seek(0)
    d, site_map, ym = _read_conversations(conv_file, warnings)
    ym = ym_override or ym
    if not ym:
        raise ValueError("Could not work out the report month from Conversations.csv (DATE column).")
    channels, days = compute_mp(mp_file, fx, warnings, ym)
    conv = compute_conversations(d, warnings)

    tot_conv = sum(c["conversations"] for c in channels.values())
    tot_resp = sum(c["responded"] for c in channels.values())
    rt = wmean([c.get("avg_rt_min") for c in channels.values()], [c["conversations"] for c in channels.values()])

    def plat_csat(p):  # conversation-weighted, channels with no ratings (0 / missing) left out
        v = [(c["csat"], c["conversations"]) for k, c in channels.items() if k.startswith(p) and c.get("csat")]
        return wmean([a for a, _ in v], [b for _, b in v])

    rev = lambda p: sum(c["revenue_usd"] or 0 for k, c in channels.items() if k.startswith(p))
    ords = lambda p: sum(c["orders"] or 0 for k, c in channels.items() if k.startswith(p))
    convs = lambda p: sum(c["conversations"] for k, c in channels.items() if k.startswith(p))
    totals = {
        "conversations": tot_conv, "response_rate": tot_resp / tot_conv * 100 if tot_conv else None, "avg_rt_min": rt,
        "revenue_usd": rev("Shopee") + rev("Lazada") + rev("TikTok"),
        "revenue_shopee": rev("Shopee"), "revenue_lazada": rev("Lazada"), "revenue_tiktok": rev("TikTok"),
        "orders_shopee": ords("Shopee"), "orders_lazada": ords("Lazada"),
        "conv_shopee": convs("Shopee"), "conv_lazada": convs("Lazada"),
        "csat_shopee": plat_csat("Shopee"), "csat_lazada": plat_csat("Lazada"), "csat_tiktok": plat_csat("TikTok"),
        "peak_day": days["peak_day"], "peak_value": days["peak_value"],
        "avg_per_day": tot_conv / days["days"] if days["days"] else None,
    }
    for label, v in conv["ai_csat"].items():
        if label in channels:
            channels[label]["ai_csat"] = v
    snap = {"month": ym, "label": month_label(ym), "channels": channels, "totals": totals, "fx": fx,
            "top_products": compute_top_products(top10_file, site_map, warnings),
            "issue_products": compute_issue_products(top5_file, d, warnings),
            "warnings": warnings, "complete": True}
    snap.update({k: v for k, v in conv.items() if k != "ai_csat"})
    return snap


def snapshot_to_json(snap):
    return json.dumps(snap, indent=2, ensure_ascii=False, default=float)

# ====================================================================================================
# 4  BASELINE
# ====================================================================================================
def load_snapshot_json(file):
    data = json.load(file) if hasattr(file, "read") else json.loads(file)
    if "month" not in data or "totals" not in data:
        raise ValueError("That JSON file is not a PUMA report snapshot.")
    return data


def _num(s):
    s = str(s).replace(",", "").replace("−", "-").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def _money(s):
    m = re.search(r"\$\s*([\d.,]+)\s*([KkMm]?)", str(s))
    if not m:
        return None
    v = float(m.group(1).replace(",", ""))
    return v * {"k": 1e3, "m": 1e6, "": 1}[m.group(2).lower()]


def _slide_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            out.append(sh.text_frame.text.strip())
    return out


def _tables(slide):
    for sh in slide.shapes:
        if sh.has_table:
            yield [[c.text.strip() for c in r.cells] for r in sh.table.rows]


def snapshot_from_pptx(file):
    prs = Presentation(file)
    embedded = snapshot_from_embedded(prs)
    if embedded:  # deck built by this app: full numbers are stored inside it
        return embedded
    snap = {"complete": False, "channels": {l: {} for l in C.CHANNEL_LABELS}, "totals": {}, "warnings": [],
            "source": "pptx"}
    slides = list(prs.slides)
    alltext = [" | ".join(_slide_texts(s)) for s in slides]

    # month from the cover
    m = re.search(r"(" + "|".join(x.upper() for x in MONTH_NAMES) + r")\s+(\d{4})", alltext[0].upper())
    if not m:
        raise ValueError("Could not find the report month on the first slide of the previous deck.")
    ym = f"{m.group(2)}-{MONTH_NAMES.index(m.group(1).title()) + 1:02d}"
    snap.update(month=ym, label=month_label(ym))

    t = snap["totals"]
    for i, s in enumerate(slides):
        title = (_slide_texts(s) or [""])[0]
        texts = _slide_texts(s)
        tables = list(_tables(s))

        # scorecard: Metric | this month | last month | MoM
        for tb in tables:
            if tb and tb[0][0].lower() == "metric":
                for r in tb[1:]:
                    k, v = r[0].lower(), r[1]
                    if "total chat volume" in k: t["conversations"] = _num(v)
                    elif "response rate" in k: t["response_rate"] = _num(v)
                    elif "response time" in k: t["avg_rt_min"] = _num(v)
                    elif k.startswith("shopee csat"): t["csat_shopee"] = _num(v)
                    elif k.startswith("lazada csat"): t["csat_lazada"] = _num(v)
                    elif k.startswith("tiktok") and "csat" in k: t["csat_tiktok"] = _num(v)
                    elif "guided revenue" in k: t["revenue_usd"] = _money(v)
                    elif "positive sentiment" in k:
                        t["_pos_pct"] = _num(v); mm = re.search(r"\(([\d,]+)\)", v)
                        snap.setdefault("sentiment", {})["positive"] = int(mm.group(1).replace(",", "")) if mm else None
                    elif "negative sentiment" in k:
                        mm = re.search(r"\(([\d,]+)\)", v)
                        snap.setdefault("sentiment", {})["negative"] = int(mm.group(1).replace(",", "")) if mm else None
                    elif "stock" in k:
                        snap.setdefault("stock", {})["mentions"] = int(_num(v))

        # categories
        if "enquiry category breakdown" in title.lower():
            for tb in tables:
                if tb and tb[0][0].lower() == "category":
                    snap["categories"] = {r[0]: int(_num(r[1])) for r in tb[1:] if _num(r[1]) is not None}
            mm = re.search(r"\(([\d,]+) conversations\)", " ".join(texts))
            if mm:
                snap["tagged_total"] = int(mm.group(1).replace(",", ""))

        # top enquiries per channel
        for tb in tables:
            if tb and tb[0][:2] == ["Channel", "#1 Enquiry"]:
                te = {}
                for r in tb[1:]:
                    items = []
                    for cell in r[1:4]:
                        mm = re.match(r"(.+?)\s*\(([\d,]+)\)", cell)
                        if mm:
                            items.append([mm.group(1), int(mm.group(2).replace(",", ""))])
                    te[r[0]] = {"top": items}
                snap["top_enquiries"] = te

        # sentiment by marketplace: Channel | X Pos | X Neg | Y Pos | Y Neg | X Pos % | Y Pos %
        for tb in tables:
            if tb and tb[0][0] == "Channel" and len(tb[0]) >= 6 and "Pos" in tb[0][1]:
                sbc = {}
                for r in tb[1:]:
                    pos, neg, pct = int(_num(r[1])), int(_num(r[2])), _num(r[5])
                    sbc[r[0]] = {"pos": pos, "neg": neg, "total": round(pos / (pct / 100)) if pct else None}
                snap["sentiment_by_channel"] = sbc

        # negative drivers
        if "negative sentiment drivers" in title.lower():
            drivers = {}
            for k, tx in enumerate(texts):
                mm = re.match(r"#\d\s+(.+)", tx)
                if mm and k + 1 < len(texts):
                    nm = re.match(r"(\d+)\s+neg", texts[k + 1])
                    if nm:
                        drivers[mm.group(1).strip()] = {"neg": int(nm.group(1)), "total": None}
            snap["negative_drivers"] = drivers

        # stock slide
        if title.lower().startswith("restock"):
            nums = [x for x in texts if re.fullmatch(r"[\d,]+", x)]
            if len(nums) >= 2:
                snap.setdefault("stock", {}).update(mentions=int(nums[0].replace(",", "")),
                                                    restock=int(nums[1].replace(",", "")))

        # cover: top channel
        if i == 0:
            for k, tx in enumerate(texts):
                mm = re.match(r"Top Channel\s*[—-]\s*([\d,]+) chats", tx)
                if mm and k > 0 and texts[k - 1] in snap["channels"]:
                    snap["channels"][texts[k - 1]]["conversations"] = int(mm.group(1).replace(",", ""))
            mm = re.search(r"of ([\d,]+) chats", alltext[0])
            if mm:
                snap.setdefault("sentiment", {})["total"] = int(mm.group(1).replace(",", ""))

    sent = snap.get("sentiment", {})
    if sent.get("total") and sent.get("positive") is not None and sent.get("negative") is not None:
        sent["neutral"] = sent["total"] - sent["positive"] - sent["negative"]
    snap["missing"] = ["per-channel conversations, response rate, response time, CSAT, AI CSAT and guided revenue"
                       " (these are charts in the deck)"]
    return snap


def carry_forward(cur, prev):
    """Keep the last known product list for channels whose Top-10 file is empty this month
    (e.g. TikTok MY), so next month's deck can still show it for reference."""
    carry = dict((prev or {}).get("top_products_carry") or {})
    for label in C.CHANNEL_LABELS:
        if cur.get("top_products", {}).get(label):
            carry.pop(label, None)  # fresh data this month
        elif label not in carry and prev and (prev.get("top_products") or {}).get(label):
            carry[label] = {"label": prev["label"], "items": prev["top_products"][label]}
    cur["top_products_carry"] = carry
    return cur


# ---------------------------------------------------------------- snapshot stored inside the deck
# Each deck the app builds carries that month's full snapshot as a hidden custom-XML part (PowerPoint
# keeps it when the deck is edited and re-saved). Next month, uploading last month's deck gives a full
# month-on-month baseline: no JSON or raw files needed.
SNAP_TAG = "pumaSnapshot"
SNAP_NS = "urn:puma-ged:snapshot"
RT_CUSTOMXML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
RT_CUSTOMXML_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
CT_CUSTOMXML_PROPS = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"


def _embedded_rels(prs):
    for rId, rel in list(prs.part.rels.items()):
        if rel.reltype == RT_CUSTOMXML and not rel.is_external and SNAP_TAG.encode() in rel.target_part.blob:
            yield rId, rel


def embed_snapshot(prs, snap):
    import base64, uuid, zlib
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    for rId, _ in _embedded_rels(prs):  # template may itself be an app-made deck: replace its data
        prs.part.drop_rel(rId)
    payload = base64.b64encode(zlib.compress(snapshot_to_json(snap).encode("utf-8"), 9)).decode("ascii")
    item_xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<{SNAP_TAG} xmlns="{SNAP_NS}" version="1" month="{snap.get("month", "")}">{payload}</{SNAP_TAG}>').encode("utf-8")
    props_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
                 f'<ds:datastoreItem ds:itemID="{{{str(uuid.uuid4()).upper()}}}" '
                 'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
                 f'<ds:schemaRefs><ds:schemaRef ds:uri="{SNAP_NS}"/></ds:schemaRefs></ds:datastoreItem>').encode("utf-8")
    pkg = prs.part.package
    n = 1
    existing = {str(p.partname) for p in pkg.iter_parts()}
    while f"/customXml/item{n}.xml" in existing or f"/customXml/itemProps{n}.xml" in existing:
        n += 1
    item = Part(PackURI(f"/customXml/item{n}.xml"), "application/xml", pkg, item_xml)
    props = Part(PackURI(f"/customXml/itemProps{n}.xml"), CT_CUSTOMXML_PROPS, pkg, props_xml)
    item.relate_to(props, RT_CUSTOMXML_PROPS)
    prs.part.relate_to(item, RT_CUSTOMXML)


def snapshot_from_embedded(prs):
    import base64, zlib
    for _, rel in _embedded_rels(prs):
        root = etree.fromstring(rel.target_part.blob)
        snap = json.loads(zlib.decompress(base64.b64decode((root.text or "").strip())).decode("utf-8"))
        snap["source"] = "deck"
        return snap
    return None

# ====================================================================================================
# 5  NARRATIVE
# ====================================================================================================
MINUS = "\u2212"


def _s(v, nd=1, sign=True):
    if v is None:
        return "n/a"
    t = f"{abs(v):,.{nd}f}"
    if float(t.replace(",", "")) == 0:
        return t
    return (("+" if v >= 0 else MINUS) if sign else ("" if v >= 0 else MINUS)) + t


def pct(cur, prev):
    return None if cur is None or not prev else (cur - prev) / prev * 100


def pp(cur, prev):
    return None if cur is None or prev is None else cur - prev


def n(v):
    return "n/a" if v is None else f"{v:,.0f}"


def money(v):
    if v is None:
        return "n/a"
    return f"${v / 1e6:,.2f}M" if v >= 1e6 else (f"${v / 1e3:,.1f}K" if v >= 1e3 else f"${v:,.0f}")


def colour(delta, good_when="up"):
    if delta is None or abs(delta) < 1e-9:
        return C.WHITE
    return C.GREEN if ((delta > 0) == (good_when == "up")) else C.RED


def join(items, conj="and"):
    items = list(items)
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + f" {conj} " + items[-1]


class Story:
    def __init__(self, cur, prev):
        self.cur, self.prev = cur, prev or {}
        self.m = cur["label"].split()[0]
        self.pm = (prev or {}).get("label", "").split()[0] if prev else ""
        self.has_prev = bool(prev)

    # ---------------------------------------------------------------- accessors
    def c(self, l, k): return self.cur.get("channels", {}).get(l, {}).get(k)
    def p(self, l, k): return self.prev.get("channels", {}).get(l, {}).get(k)
    def ct(self, k): return self.cur.get("totals", {}).get(k)
    def pt(self, k): return self.prev.get("totals", {}).get(k)
    def series(self, k, which="cur"):
        f = self.c if which == "cur" else self.p
        return {l: f(l, k) for l in L}
    def vs_pm(self, text): return f"{text} (vs {self.pm})" if self.pm else text

    def pos_share(self, snap, label=None):
        if label is None:
            s = (snap or {}).get("sentiment") or {}
            return s["positive"] / s["total"] * 100 if s.get("total") and s.get("positive") is not None else None
        s = ((snap or {}).get("sentiment_by_channel") or {}).get(label)
        return s["pos"] / s["total"] * 100 if s and s.get("total") else None

    def d_conv(self): return pct(self.ct("conversations"), self.pt("conversations"))
    def d_rr(self): return pp(self.ct("response_rate"), self.pt("response_rate"))
    def d_rt(self): return pct(self.ct("avg_rt_min"), self.pt("avg_rt_min"))
    def d_rev(self): return pct(self.ct("revenue_usd"), self.pt("revenue_usd"))
    def ch_d(self, l, k="conversations"): return pct(self.c(l, k), self.p(l, k))

    def top_channel(self):
        best = max(L, key=lambda l: self.c(l, "conversations") or 0)
        return best, self.c(best, "conversations") or 0, self.ch_d(best)

    def tagged_d(self, key):
        return pct(self.cur.get(key), self.prev.get(key))

    # product list with carry-forward (TikTok MY has no Top-10 file some months)
    def product_list(self, label):
        items = self.cur.get("top_products", {}).get(label) or []
        if items:
            return [(a, b) for a, b in items], None
        carry = (self.prev.get("top_products_carry") or {}).get(label)
        if carry:
            return [(a, b) for a, b in carry["items"]], carry["label"]
        prev_items = (self.prev.get("top_products") or {}).get(label)
        if prev_items:
            return [(a, b) for a, b in prev_items], self.prev.get("label")
        return [], None

    # ---------------------------------------------------------------- cover / TOC
    def cover_cards(self):
        t, P = self.cur["totals"], self.pm
        d, dr, drt, dp = self.d_conv(), self.d_rr(), self.d_rt(), None
        cs, ps = self.pos_share(self.cur), self.pos_share(self.prev)
        dp = pp(cs, ps)
        best, bn, bd = self.top_channel()
        rr_prev = self.pt("response_rate")
        return [
            (f"{t['conversations']:,.0f}", "Total Conversations",
             f"{_s(d)}% MoM ({n(self.pt('conversations'))} \u2192 {n(t['conversations'])})" if d is not None else "All 7 marketplaces", colour(d)),
            (f"{t['response_rate']:.2f}%", "Chat Response Rate",
             f"{_s(dr, 2)}pp MoM ({rr_prev:.2f}% \u2192 {t['response_rate']:.2f}%)" if dr is not None else "Responded / received", colour(dr)),
            (f"{t['avg_rt_min']:.1f} min", "Avg Response Time",
             f"{_s(drt)}% MoM (vs {self.pt('avg_rt_min'):.1f} min)" if drt is not None else "Conversation-weighted", colour(drt, "down")),
            (f"{cs:.1f}%", "Positive Sentiment",
             f"{_s(dp)}pp MoM ({P[:3]} {ps:.1f}%)" if dp is not None else f"{self.cur['sentiment']['positive']:,} chats", colour(dp)),
            (money(t["revenue_usd"]), "Guided Revenue (all platforms)",
             f"{_s(self.d_rev())}% MoM vs {money(self.pt('revenue_usd'))}" if self.d_rev() is not None else "Chat-guided, USD", colour(self.d_rev())),
            (best, f"Top Channel \u2014 {bn:,.0f} chats", f"{_s(bd)}% MoM" if bd is not None else "Highest chat volume", colour(bd)),
        ]

    # ---------------------------------------------------------------- slide 3: volume
    def volume_text(self):
        known = {l: self.ch_d(l) for l in L if self.ch_d(l) is not None}
        rr = {l: self.c(l, "response_rate") for l in L}
        ups = sum(1 for v in known.values() if v > 0)
        s = (f"Conversations rose in {_words(ups)} of seven channels, " if known and self.d_conv() and self.d_conv() > 0
             else f"Conversations totalled {self.ct('conversations'):,.0f} across seven channels, ")
        low = [l for l in L if (rr[l] or 100) < 99]
        full = [l for l in L if (rr[l] or 0) >= 99.995]
        if not low:
            s += "and every channel kept a response rate above 99%" + (f", with {join(full)} at 100%." if full else ".")
        else:
            s += f"with {join(f'{l} ({rr[l]:.2f}%)' for l in low)} below 99% response rate."
        return s

    def note_volume(self):
        bits = []
        dr, d = self.d_rr(), self.d_conv()
        if dr is not None and dr < 0:
            b = f"Response rate eased to {self.ct('response_rate'):.2f}% ({self.pm[:3]} {self.pt('response_rate'):.2f}%)"
            if d is not None and d > 0:
                b += f" as volume grew {d:.1f}%"
                if self.ct("peak_day"):
                    b += f" with a peak on {self.ct('peak_day')}"
            bits.append(b)
        drops = [(l, self.ch_d(l)) for l in L if self.ch_d(l) is not None and self.ch_d(l) < -20]
        if drops:
            bits.append(join(f"{l} volume was {abs(v):.1f}% lower than {self.pm}" for l, v in drops))
        if not bits:
            return None
        tail = "We will keep strengthening peak-day coverage" + (f" and monitor {join(l for l, _ in drops)} demand." if drops else ".")
        return ", and ".join(bits) + ". " + tail

    # ---------------------------------------------------------------- slide 4: CSAT
    def csat_cards(self):
        sh_l = [l for l in L if l.startswith("Shopee") and self.c(l, "csat")]
        lz_l = [l for l in L if l.startswith("Lazada") and self.c(l, "csat")]
        mk = lambda labs: " \u00b7 ".join(x.split()[1] for x in labs)
        out = []
        for name, key, labs, lab in (("Shopee", "csat_shopee", sh_l, f"Shopee CSAT ({mk(sh_l).replace(' \u00b7 ', ' \u00b7 ')})"),
                                     ("Lazada", "csat_lazada", lz_l, f"Lazada CSAT ({mk(lz_l)})"),
                                     ("TikTok", "csat_tiktok", ["TikTok MY"], "TikTok MY CSAT")):
            v, pv = self.ct(key), self.pt(key)
            d = pp(v, pv)
            out.append((f"{v:.1f}%" if v is not None else "n/a", lab,
                        f"{_s(d)}pp vs {pv:.1f}% in {self.pm}" if d is not None else "Marketplace CSAT", colour(d)))
        return out

    def note_csat(self):
        bits = []
        falls = [l for l in L if pp(self.c(l, "csat"), self.p(l, "csat")) is not None and pp(self.c(l, "csat"), self.p(l, "csat")) < -5]
        zero = [l for l in L if self.c(l, "csat") == 0]
        if falls:
            first = falls[0]
            rest = [l for l in falls[1:] if l not in zero]
            b = f"Marketplace CSAT fell on {first} ({self.c(first, 'csat'):.1f}%, {self.pm[:3]} {self.p(first, 'csat'):.1f}%)"
            if rest:
                b += f", {join(rest)}"
            bits.append(b)
        if zero:
            bits.append(f"{join(zero)} shows 0.0% as reported")
        ai = {l: self.c(l, "ai_csat") for l in L if self.c(l, "ai_csat") is not None}
        s = ", and ".join(bits) + ("." if bits else "")
        if ai:
            lo = min(ai, key=ai.get)
            s += (" " if s else "") + (f"AI CSAT is the analyser score built from resolution and sentiment tags; {lo} is lowest at {ai[lo]:.1f}%.")
        if falls or ai:
            s += f" We will keep strengthening {(falls[0] if falls else min(ai, key=ai.get))} reply quality."
        return s.strip() or None

    # ---------------------------------------------------------------- slide 5: revenue
    def revenue_cards(self):
        t, P = self.cur["totals"], self.pm[:3]
        def card(big, label, d, pv, extra=""):
            return (big, label, f"{_s(d)}% MoM vs {money(pv)}{extra}" if d is not None else "Chat-guided, USD", colour(d))
        sh_p = f" ({self.pt('orders_shopee'):,.0f} orders)" if self.pt("orders_shopee") else ""
        lz_p = f" ({self.pt('orders_lazada'):,.0f} orders)" if self.pt("orders_lazada") else ""
        return [
            card(money(t["revenue_usd"]), "Total Guided Revenue", self.d_rev(), self.pt("revenue_usd")),
            card(money(t["revenue_shopee"]), f"Shopee ({t['orders_shopee']:,.0f} guided orders)", pct(t["revenue_shopee"], self.pt("revenue_shopee")), self.pt("revenue_shopee"), sh_p),
            card(money(t["revenue_lazada"]), f"Lazada ({t['orders_lazada']:,.0f} guided orders)", pct(t["revenue_lazada"], self.pt("revenue_lazada")), self.pt("revenue_lazada"), lz_p),
            card(money(t["revenue_tiktok"]), "TikTok MY (as supplied)", pct(t["revenue_tiktok"], self.pt("revenue_tiktok")), self.pt("revenue_tiktok")),
        ]

    def conversion_text(self):
        t, pt = self.cur["totals"], self.prev.get("totals", {})
        def cv(o, c): return o / c * 100 if o is not None and c else None
        sh, lz = cv(t["orders_shopee"], t["conv_shopee"]), cv(t["orders_lazada"], t["conv_lazada"])
        psh, plz = cv(pt.get("orders_shopee"), pt.get("conv_shopee")), cv(pt.get("orders_lazada"), pt.get("conv_lazada"))
        f = lambda v, p: f"{v:.1f}" + (f" ({self.pm[:3]} {p:.1f})" if p is not None else "")
        return (f"Conversion (guided orders per 100 conversations): Shopee {f(sh, psh)}, Lazada {f(lz, plz)}. "
                "TikTok MY order counts are not in the file.")

    def note_revenue(self):
        fx = self.cur.get("fx", {})
        same = self.prev.get("fx", fx) == fx or not self.prev.get("fx")
        s = (f"Shopee and Lazada revenue is converted at PHP {fx.get('PHP')}, MYR {fx.get('MYR')}, SGD {fx.get('SGD')} per USD"
             + (f" (same as {self.pm})" if same and self.pm else "") + "; TikTok MY is shown as supplied in USD.")
        lows = [(l, pct(self.c(l, "revenue_usd"), self.p(l, "revenue_usd"))) for l in L]
        lows = [(l, v) for l, v in lows if v is not None and v < -15 and (self.c(l, "revenue_usd") or 0) < 5000]
        if lows:
            s += f" {join(f'{l} ({_s(v, 0)}%)' for l, v in lows)} {'was' if len(lows) == 1 else 'were'} lower on small bases, and we will keep strengthening guided selling there."
        return s

    # ---------------------------------------------------------------- slide 6: categories
    def categories_rows(self):
        cats, pc = self.cur.get("categories", {}), self.prev.get("categories") or {}
        names = sorted(set(cats) | set(pc), key=lambda k: (-cats.get(k, 0), -pc.get(k, 0)))
        names = [k for k in names if cats.get(k, 0) or pc.get(k, 0)]
        return names, cats, pc

    def categories_text(self):
        cats, pc = self.cur["categories"], self.prev.get("categories") or {}
        s = "Product Inquiry is the largest tagged category by far."
        if pc:
            rf = [f"{k} ({cats.get(k, 0):,})" for k in ("Refund", "Return") if k in cats]
            old = [f"{pc.get(k, 0):,}" for k in ("Refund", "Return") if k in cats]
            if rf:
                up = all(cats.get(k, 0) > pc.get(k, 0) for k in ("Refund", "Return") if k in cats)
                s += f" {' and '.join(rf)} chats both {'rose' if up else 'moved'} versus {self.pm} ({' and '.join(old)})."
        return s + " Base: 7 channels."

    def note_categories(self):
        cats, pc = self.cur["categories"], self.prev.get("categories") or {}
        sm = [k for k in cats if k != "Product Inquiry" and pc.get(k) is not None and cats[k] >= 2 * max(pc[k], 1) and cats[k] < 50 and cats[k] > pc[k]]
        if not sm:
            return None
        return (f"{join(f'{k} chats rose from {pc[k]} to {cats[k]}' for k in sm)}; these are small samples, so the % swings look larger "
                "than the real change. We will keep monitoring parcel-related enquiries.")

    def top_enq_text(self):
        te = self.cur["top_enquiries"]
        rr = {l: next((v for k, v in te.get(l, {}).get("top", []) if k == "Return/Refund"), 0) for l in L}
        best = sorted(rr, key=lambda l: -rr[l])[:2]
        return ("Product Inquiry is the top enquiry on all seven channels, and Return/Refund is the #2 enquiry on most channels, "
                f"led by {join(f'{l} ({rr[l]})' for l in best)}. Counts are tagged chats from the analyser file.")

    # ---------------------------------------------------------------- slides 8-14: product slides
    def product_cards(self, label):
        conv, rr = self.c(label, "conversations"), self.c(label, "response_rate")
        d, drr = self.ch_d(label), pp(rr, self.p(label, "response_rate"))
        return conv, d, rr, drr

    def product_note(self, label, n_items):
        if n_items == 0:
            return None
        if n_items >= 10:
            return None
        tot = (self.cur["top_enquiries"].get(label) or {}).get("total")
        if n_items <= 2:
            return (f"Only one product appears in the {label} top-products file for {self.m} ({self.cur['top_products'][label][0][1]} "
                    f"enquir{'y' if self.cur['top_products'][label][0][1] == 1 else 'ies'}), so it is not a full top 10 and is not representative. "
                    "We will keep tracking as more product-level data is captured.") if n_items == 1 else None
        top = self.cur["top_products"][label][0][1]
        return (f"The {label} top-products file lists {_words(n_items)} products for {self.m} (not ten), and one product leads with {top} enquiries. "
                "We will keep tracking product-level data as it builds.")

    # ---------------------------------------------------------------- slide 15/16: stock
    def stock_cards(self):
        sk, psk = self.cur["stock"], self.prev.get("stock") or {}
        d = pct(sk["mentions"], psk.get("mentions"))
        share = sk["restock"] / sk["mentions"] * 100 if sk["mentions"] else 0
        pshare = f" ({self.pm[:3]} {psk['restock']:,})" if psk.get("restock") is not None else ""
        gd = pct(self.cur.get("gift_enquiries"), self.prev.get("gift_enquiries"))
        pi = self.cur["categories"].get("Product Inquiry", 0)
        return [
            (f"{sk['mentions']:,}", "Stock / OOS Mentions",
             f"{_s(d)}% MoM vs {psk['mentions']:,}" if d is not None else "Buyer messages", colour(d, "down")),
            (f"{sk['restock']:,}", "Restock-Intent Mentions", f"{share:.0f}% of stock mentions{pshare}", C.MUTED),
            (f"{self.cur.get('gift_enquiries', 0):,}", "Gifting Mentions (upsell)",
             f"{_s(gd)}% MoM vs {self.prev['gift_enquiries']:,}" if gd is not None else "Gift-related enquiries", colour(gd)),
            (f"{pi:,}", "Product Inquiries", f"{pi / self.cur['tagged_total'] * 100:.1f}% of tagged chats", C.MUTED),
        ]

    def oos_text(self):
        return ("Stock questions are spread across many styles, with no single product dominating; "
                f"{join(self._top_stock_channels(2))} account for most mentions. TikTok MY has no product names in the data.")

    def _top_stock_channels(self, k):
        bc = self.cur["stock"]["by_channel"]
        return [l for l, _ in sorted(bc.items(), key=lambda x: -x[1])[:k]]

    def note_oos(self):
        sk = self.cur["stock"]
        top = sk["products"][0]["count"] if sk["products"] else 0
        low = sk["products"][-1]["count"] if sk["products"] else 0
        return (f"Based on {sk['identified']} of {sk['mentions']} stock chats where the product was identified, with counts of {low}\u2013{top} per product, "
                "so rankings can shift easily. We will keep strengthening product tagging to sharpen this view.")

    def note_restock(self):
        sk, psk = self.cur["stock"], self.prev.get("stock") or {}
        d = pct(sk["mentions"], psk.get("mentions"))
        s = ("Stock and gifting mentions come from a keyword match on buyer messages; "
             f"counts can differ slightly from earlier decks that used another keyword list.")
        if d is not None:
            s += f" Stock mentions are {_s(d)}% vs {self.pm} ({sk['mentions']:,} vs {psk['mentions']:,})."
        return s + " We will keep strengthening restock messaging on " + join(self._top_stock_channels(2)) + "."

    # ---------------------------------------------------------------- slide 17: return/refund products
    def rr_cards(self):
        c, p = self.cur["categories"], self.prev.get("categories") or {}
        tot, ptot = self.cur["return_refund_chats"], self.prev.get("return_refund_chats")
        d = pct(tot, ptot)
        out = [(f"{tot:,}", "Return/Refund Chats (tagged)", f"{_s(d)}% MoM vs {ptot:,}" if d is not None else "Refund + Return", colour(d, "down"))]
        for k in ("Refund", "Return"):
            dk = pct(c.get(k, 0), p.get(k))
            out.append((f"{c.get(k, 0):,}", f"{k} Chats", f"{self.pm[:3]} {p.get(k):,}  ({_s(dk)}%)" if dk is not None else "Tagged chats", colour(dk, "down")))
        return out

    def note_rr(self):
        ip = self.cur["issue_products"]
        d = pct(self.cur["return_refund_chats"], self.prev.get("return_refund_chats"))
        s = (f"Return/Refund chats {'rose' if d >= 0 else 'eased'} {abs(d):.1f}% to {self.cur['return_refund_chats']:,}. " if d is not None else "")
        s += "Only products with a captured name are listed"
        if ip.get("excluded_rows"):
            s += f"; {ip['excluded_rows']} listing-ID rows ({ip['excluded_chats']} chats) are excluded"
        return s + ", and marketplaces are matched from chat data. We will keep strengthening product tagging and size guidance."

    # ---------------------------------------------------------------- slides 18-20: sentiment
    def sent_cards(self):
        cs, ps = self.cur["sentiment"], self.prev.get("sentiment") or {}
        out = []
        for lab, key, goodw in (("Positive", "positive", "up"), ("Neutral", "neutral", "up"), ("Negative", "negative", "down")):
            share = cs[key] / cs["total"] * 100
            if ps.get("total") and ps.get(key) is not None:
                psh = ps[key] / ps["total"] * 100
                sub = f"{cs[key]:,} chats  ({self.pm[:3]} {psh:.1f}%, {ps[key]:,})"
                col = C.WHITE if (key == "neutral" or abs(share - psh) < 0.05) else colour(share - psh, goodw)
            else:
                sub, col = f"{cs[key]:,} chats", C.WHITE
            out.append((f"{share:.1f}%", lab, sub, col))
        return out

    def sent_text(self):
        cs, ps = self.cur["sentiment"], self.prev.get("sentiment") or {}
        if not ps.get("total"):
            return "Neutral sentiment dominates because most chats are routine product enquiries."
        gp, gt = pct(cs["positive"], ps["positive"]), pct(cs["total"], ps["total"])
        s = (f"Positive chats {'grew' if gp >= 0 else 'fell'} {abs(gp):.1f}% to {cs['positive']:,}, but tagged chats grew "
             f"{'faster ' if gt > gp else ''}({gt:.1f}%)" + (", " if gt > gp else ", ") if gt is not None and gp is not None else "")
        cps, pps = self.pos_share(self.cur), self.pos_share(self.prev)
        if gp is not None and gt is not None and gt > gp:
            s += f"so positive share eased to {cps:.1f}%. "
        elif gp is not None:
            s += f"so positive share moved to {cps:.1f}%. "
        neg, pneg = cs["negative"], ps["negative"]
        s += (f"Negative share is unchanged at {neg / cs['total'] * 100:.1f}% ({neg:,} chats)" if neg == pneg
              else f"Negative chats moved from {pneg:,} to {neg:,}")
        top = sorted(((k, v["neg"]) for k, v in self.cur["negative_drivers"].items() if v["neg"]), key=lambda x: -x[1])[:2]
        if top:
            s += ", driven by " + " and ".join(k for k, _ in top)
        return s + "."

    def sent_base(self):
        cs, ps = self.cur["sentiment"], self.prev.get("sentiment") or {}
        return (f"Sentiment base: {cs['total']:,} tagged chats" + (f" ({self.pm[:3]} {ps['total']:,})" if ps.get("total") else "")
                + f" vs {self.ct('conversations'):,.0f} MP conversations" + (f" ({self.pm[:3]} {self.pt('conversations'):,.0f})." if self.pt("conversations") else "."))

    def note_sent(self):
        cs, ps = self.cur["sentiment"], self.prev.get("sentiment") or {}
        if not ps.get("total"):
            return None
        cps, pps = self.pos_share(self.cur), self.pos_share(self.prev)
        gp, gt = pct(cs["positive"], ps["positive"]), pct(cs["total"], ps["total"])
        if cps < pps and gt > gp:
            neg_same = cs["negative"] == ps["negative"]
            return (f"Positive share eased to {cps:.1f}% ({self.pm[:3]} {pps:.1f}%) because tagged chats grew {gt:.1f}% versus {gp:.1f}% for positive chats"
                    + (f"; negative share is unchanged at {cs['negative'] / cs['total'] * 100:.1f}%." if neg_same else ".")
                    + " We will keep strengthening proactive, helpful replies.")
        return None

    def sent_mp_text(self):
        cb, pb = self.cur["sentiment_by_channel"], self.prev.get("sentiment_by_channel") or {}
        tp = sum(v["pos"] for v in cb.values())
        best = max(L, key=lambda l: cb.get(l, {}).get("pos", 0))
        s = f"{best} holds {cb[best]['pos'] / tp * 100:.0f}% of all positive chats ({cb[best]['pos']:,})"
        if pb.get(best):
            s += f", up from {pb[best]['pos']:,} in {self.pm}" if cb[best]["pos"] > pb[best]["pos"] else f", vs {pb[best]['pos']:,} in {self.pm}"
        imp = [l for l in L if self.pos_share(self.cur, l) is not None and self.pos_share(self.prev, l) is not None
               and self.pos_share(self.cur, l) - self.pos_share(self.prev, l) > 0.5 and l != best]
        if imp:
            s += f". {join(f'{l} ({self.pos_share(self.cur, l):.1f}%)' for l in imp)} improved {'its' if len(imp) == 1 else 'their'} positive share"
        return s + "."

    def note_sent_mp(self):
        cb = self.cur["sentiment_by_channel"]
        small = [(l, cb[l]["pos"]) for l in L if l in cb and cb[l]["pos"] < 15 and l.split()[0] != "Shopee"]
        if not small:
            return None
        mx = max(v["neg"] for v in cb.values())
        return (f"{join(f'{l} ({p} positive chats)' for l, p in small[:2])} have small bases, and negatives are at most {mx} per channel, "
                "so % swings can mislead. We will keep tracking these channels and strengthening helpful, proactive replies.")

    def drivers_rows(self):
        cd, pd_ = self.cur["negative_drivers"], self.prev.get("negative_drivers") or {}
        names = sorted(set(cd) | set(pd_), key=lambda k: (-cd.get(k, {}).get("neg", 0), -(pd_.get(k, {}).get("neg") or 0), -cd.get(k, {}).get("total", 0), k))
        return names[:4], cd, pd_

    def drivers_note(self):
        names, cd, pd_ = self.drivers_rows()
        rr = cd.get("Return/Refund")
        if rr and pd_.get("Return/Refund") and rr["total"]:
            now = rr["neg"] / rr["total"] * 100
            was = pd_["Return/Refund"]["neg"] / pd_["Return/Refund"]["total"] * 100 if pd_["Return/Refund"].get("total") else None
            if was is not None and now > was and rr["neg"] <= 10:
                pi = cd.get("Product Inquiry", {}).get("neg"); ppi = pd_.get("Product Inquiry", {}).get("neg")
                return (f"Return/Refund negative share rose to {now:.2f}% ({self.pm[:3]} {was:.2f}%), but it is only {rr['neg']} chats, so the % swing overstates the change."
                        + (f" Product Inquiry negatives {'fell' if pi < ppi else 'rose'} from {ppi} to {pi}." if pi is not None and ppi is not None and pi != ppi else ""))
        return None

    # ---------------------------------------------------------------- slide 21: scorecard note
    def note_scorecard(self):
        t, pt = self.cur["totals"], self.prev.get("totals", {})
        bad = []
        if self.d_rr() is not None and self.d_rr() < 0: bad.append(f"response rate ({_s(self.d_rr(), 2)}pp)")
        if self.d_rt() is not None and self.d_rt() > 0: bad.append(f"response time ({_s(self.d_rt())}% slower)")
        lz = pp(t.get("csat_lazada"), pt.get("csat_lazada"))
        if lz is not None and lz < -3: bad.append(f"Lazada CSAT ({_s(lz)}pp)")
        ps = pp(self.pos_share(self.cur), self.pos_share(self.prev))
        if ps is not None and ps < -0.05: bad.append(f"positive share ({_s(ps)}pp)")
        if not bad:
            return None
        grew = f", while volume grew {self.d_conv():.1f}%" if self.d_conv() and self.d_conv() > 0 else ""
        return f"Declines this month: {join(bad)}{grew}. Sentiment uses 7 channels; we will keep strengthening reply speed and quality."

    # ---------------------------------------------------------------- slide 22: recommendations
    def recommendations(self):
        rts = {l: self.c(l, "avg_rt_min") for l in L if self.c(l, "avg_rt_min") is not None}
        d = self.d_conv()
        faster = [l for l in L if self.p(l, "avg_rt_min") and self.c(l, "avg_rt_min") and self.c(l, "avg_rt_min") < self.p(l, "avg_rt_min")]
        sh = [rts[l] for l in rts if l.startswith("Shopee")]
        r1 = (f"Conversations {'grew' if (d or 0) >= 0 else 'eased'} {abs(d):.1f}%" if d is not None else "Conversation volume is high")
        if faster:
            r1 += f" and {_short_join(faster)} replied faster ({join(f'{rts[l]:.1f}' for l in faster)} min)"
        r1 += ". We will keep strengthening "
        r1 += (f"Shopee ({min(sh):.0f}\u2013{max(sh):.0f} min) " if sh else "") + (f"and TikTok MY ({rts['TikTok MY']:.0f} min) coverage" if "TikTok MY" in rts else "coverage")
        if self.ct("peak_day"):
            r1 += f", especially on peak days such as {self.ct('peak_day')}"
        rr, prr = self.cur["return_refund_chats"], self.prev.get("return_refund_chats")
        items = self.cur["issue_products"]["items"]
        generic = {"shoes", "sneakers", "sneaker", "casual", "women's", "men's", "retro"}
        names = []
        for i in items[:3]:
            w = [x for x in i["name"].replace("PUMA ", "").replace("Unisex ", "").replace("(", " ").replace(")", " ").split() if x.lower() not in generic][:2]
            nm = " ".join(w)
            if nm and nm not in names:
                names.append(nm)
        r2 = (f"Return/Refund chats rose to {rr:,}" if prr and rr > prr else f"Return/Refund chats were {rr:,}") + (f" ({self.pm[:3]} {prr:,})" if prr else "")
        r2 += ". We will keep strengthening size-guide content and reply templates, and review the " + join(names) + " listings."
        sk = self.cur["stock"]
        r3 = f"{sk['restock']:,} of {sk['mentions']:,} stock mentions show restock intent, mostly on {join(self._top_stock_channels(2))}"
        g, pg = self.cur.get("gift_enquiries", 0), self.prev.get("gift_enquiries")
        r3 += f", and gifting mentions {'rose to' if pg and g > pg else 'were'} {g:,}"
        if sk["lines"]:
            r3 += f". We will keep strengthening restock messaging for the {join(l.replace(' line', '') for l, _ in sk['lines'])} ranges."
        return [
            {"title": "Faster Replies as Volume Grows", "tag": "QUICK WIN", "body": r1 + "."},
            {"title": "Return/Refund & Sizing Experience", "tag": "FOCUS AREA", "body": r2},
            {"title": "Capture Stock, Restock & Gifting Demand", "tag": "OPPORTUNITY", "body": r3},
        ]


def _short_join(labels):
    """'Lazada PH', 'Lazada MY' -> 'Lazada PH and MY'."""
    out, last = [], None
    for l in labels:
        plat, mk = l.split()
        out.append((plat, mk))
    groups = {}
    for plat, mk in out:
        groups.setdefault(plat, []).append(mk)
    return join(f"{p} {' and '.join(m)}" for p, m in groups.items())


def _words(k):
    return {0: "none", 1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven"}.get(k, str(k))

# ====================================================================================================
# 6  CHARTS
# ====================================================================================================
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import Patch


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

ch = SimpleNamespace(grouped=grouped, rr_bars=rr_bars, donut=donut, sentiment_donuts=sentiment_donuts, drivers_bars=drivers_bars)


# ====================================================================================================
# 7  DECK
# ====================================================================================================
def _find_template():
    """templates/puma_master.pptx (or next to app.py). Case-insensitive, because Streamlit Cloud runs on Linux
    where 'Templates/PUMA_Master.pptx' is a different path from 'templates/puma_master.pptx'."""
    for folder in [ROOT] + [p for p in ROOT.iterdir() if p.is_dir() and p.name.lower() == "templates"]:
        for p in folder.iterdir():
            if p.is_file() and p.name.lower() == "puma_master.pptx":
                return p
    return None

MONTH_RX = re.compile(r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}")
MAX_CATEGORY_ROWS = 7


def rgb(h):
    return RGBColor.from_string(h)


def capacity(width_in, size_pt, margin=0.075):
    """Rough number of Calibri characters that fit on one line of a table cell."""
    return max(4, int((width_in - 2 * margin) / (0.0061 * size_pt) * 0.95))


def fit(text, cap):
    text = str(text)
    return text if len(text) <= cap else text[:cap - 1].rstrip() + "\u2026"


def fit_list(items, cap):
    """'Shopee PH, Lazada PH, +3' style: keep as many whole items as fit on one line."""
    items = list(items)
    for k in range(len(items), 0, -1):
        txt = ", ".join(items[:k]) + (f", +{len(items) - k}" if k < len(items) else "")
        if len(txt) <= cap:
            return txt
    return fit(items[0], cap) if items else "n/a"


def limit(text, max_chars):
    """Cut a paragraph at a sentence boundary so it can never spill out of its box."""
    text = str(text or "")
    while len(text) > max_chars and ". " in text[:-1]:
        text = text[:text.rstrip().rstrip(".").rfind(". ") + 1]
    return text if len(text) <= max_chars else fit(text, max_chars)


class Deck:
    def __init__(self, story, recs=None, template=None):
        self.st = story
        self.cur, self.prev = story.cur, story.prev
        self.label = story.cur["label"]
        self.m, self.pm = story.m, story.pm
        self.m3, self.pm3 = self.m[:3], self.pm[:3]
        self.yr = self.label.split()[1]
        self.recs = recs or story.recommendations()
        if template is None:
            template = _find_template()
        if template is None:
            raise FileNotFoundError("puma_master.pptx not found. Put it in a 'templates' folder next to app.py.")
        self.prs = Presentation(template if hasattr(template, "read") else str(template))
        self._remove_existing_slides()
        self.layouts = {l.name: l for l in self.prs.slide_masters[1].slide_layouts}
        for shp in self.layouts["CONTENT"].shapes:  # the layout footer carries the report month: refresh it
            if shp.has_text_frame and "PUMA Buyer Experience Report" in shp.text_frame.text:
                for para in shp.text_frame.paragraphs:
                    for run in para.runs:
                        run.text = MONTH_RX.sub(self.label, run.text)
        self.no = 0

    def _remove_existing_slides(self):
        """The template is only used for its design (masters + layouts). If it is a finished report with
        slides in it, drop them, otherwise the new deck would be appended after them (46 slides)."""
        sldIdLst = self.prs.slides._sldIdLst
        for sldId in list(sldIdLst):
            self.prs.part.drop_rel(sldId.rId)
            sldIdLst.remove(sldId)

    # ------------------------------------------------------------------ primitives
    def slide(self, notes=None, content=True):
        layout = self.layouts["CONTENT" if content else "BARE"]
        s = self.prs.slides.add_slide(layout)
        self.no += 1
        for shp in layout.placeholders:  # python-pptx does not copy the slide-number placeholder
            if content and "SLIDE_NUMBER" in str(shp.placeholder_format.type):  # none on cover / thank-you, as in the reference
                s.shapes._spTree.append(copy.deepcopy(shp._element))
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def title(self, s, t, sub=None):
        """Fill the layout's title / subtitle placeholders, formatted exactly like the reference slides
        (zero insets, no indent or bullet, vertically centred)."""
        ph = {p.placeholder_format.idx: p for p in s.placeholders}
        for idx, text, size, bold, font, color in ((0, t, 23, True, "Cambria", C.WHITE), (1, sub or "", 11, False, "Calibri", C.GOLD)):
            tf = ph[idx].text_frame
            tf.clear()
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            para = tf.paragraphs[0]
            para.alignment = PP_ALIGN.LEFT
            pPr = para._p.get_or_add_pPr()
            pPr.set("marL", "0"); pPr.set("indent", "0")
            if pPr.find(qn("a:buNone")) is None:
                etree.SubElement(pPr, qn("a:buNone"))
            r = para.add_run(); r.text = text
            r.font.name, r.font.size, r.font.bold = font, Pt(size), bold
            r.font.color.rgb = rgb(color)

    def text(self, s, x, y, w, h, text, size=9, color=C.WHITE, bold=False, font="Calibri", align="l", anchor="t", italic=False):
        """text: str | [str | (str, opts)] (one paragraph each) | [[(str, opts), ...]] (runs per paragraph)"""
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        for i, p in enumerate(text if isinstance(text, list) else [text]):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[align]
            for r_ in (p if isinstance(p, list) else [p]):
                t, kw = (r_ if isinstance(r_, tuple) else (r_, {}))
                r = para.add_run(); r.text = t
                f = r.font
                f.name = kw.get("font", font); f.size = Pt(kw.get("size", size)); f.bold = kw.get("bold", bold)
                f.italic = kw.get("italic", italic); f.color.rgb = rgb(kw.get("color", color))
                if kw.get("spc"):
                    r._r.get_or_add_rPr().set("spc", str(kw["spc"]))
        return tb

    def rect(self, s, x, y, w, h, fill=C.CARD2, line=C.BORDER, lw=0.75):
        shp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shp.shadow.inherit = False
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = rgb(fill)
        else:
            shp.fill.background()
        if line:
            shp.line.color.rgb = rgb(line); shp.line.width = Pt(lw)
        else:
            shp.line.fill.background()
        return shp

    def card(self, s, x, y, w, h, big, label, sub=None, sub_color=C.MUTED, big_size=20, big_h=0.45,
             label_dy=0.53, sub_dy=0.74, pad=0.15, label_size=9):
        """Stat card as built in the reference deck: big number, label, coloured sub-line."""
        sub_color = C.WHITE if sub_color == C.MUTED else sub_color  # neutral sub-lines are white bold in the reference
        self.rect(s, x, y, w, h)
        self.text(s, x + pad, y + 0.07, w - 2 * pad, big_h, big, big_size, C.WHITE, True, "Cambria", anchor="m")
        self.text(s, x + pad, y + label_dy, w - 2 * pad, 0.18, label, label_size, C.MUTED)
        if sub:
            self.text(s, x + pad, y + sub_dy, w - 2 * pad, 0.18, sub, 9, sub_color, True)

    def pic(self, s, png, x, y, w, h):
        s.shapes.add_picture(io.BytesIO(png), Inches(x), Inches(y), Inches(w), Inches(h))

    def chart_title(self, s, x, y, w, text):
        self.text(s, x, y, w, 0.23, text, 10, C.WHITE, True)

    def para(self, s, y, text, h=0.38, size=9, color=C.MUTED, x=0.45, w=9.07):
        if text:
            per_line = int(w / (0.0061 * size) * 0.95)
            self.text(s, x, y, w, h, limit(text, per_line * max(1, int(h / (size * 1.25 / 72)))), size, color)

    def note(self, s, text):
        if not text:
            return
        self.rect(s, 0.45, 4.72, 9.10, 0.49, C.BG, C.GOLD, 1.0)
        self.text(s, 0.56, 4.74, 8.89, 0.46, [[("Note: ", {"bold": True, "color": C.GOLD}), (limit(text, 320), {})]], 9, C.WHITE, anchor="m")

    def table(self, s, rows, x, y, col_w, row_h, size=9, aligns=None, bold_first_col=False, bold_cols=(), last_bold=False, margin=0.075, fit_cols=()):
        nrows, ncols = len(rows), len(rows[0])
        gf = s.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(sum(col_w)), Inches(row_h * nrows))
        tbl = gf.table
        tblPr = gf._element.graphic.graphicData.tbl.tblPr
        tblPr.set("firstRow", "0"); tblPr.set("bandRow", "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
        for j, w in enumerate(col_w):
            tbl.columns[j].width = Inches(w)
        for i in range(nrows):
            tbl.rows[i].height = Inches(row_h)
            for j in range(ncols):
                cell = tbl.cell(i, j)
                val = rows[i][j]
                txt, col = (val if isinstance(val, tuple) else (val, None))
                hdr, last = i == 0, (last_bold and i == nrows - 1)
                cell.margin_left = cell.margin_right = Inches(margin)
                cell.margin_top = cell.margin_bottom = Inches(0.0)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame; tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[(aligns[j] if aligns else "l")]
                txt = fit(txt, capacity(col_w[j], size, margin)) if (not hdr and j in fit_cols) else txt
                r = p.add_run(); r.text = str(txt) if str(txt) else " "
                r.font.name = "Calibri"; r.font.size = Pt(size)
                r.font.bold = hdr or last or (bold_first_col and j == 0) or j in bold_cols
                r.font.color.rgb = rgb(col or (C.GOLD if hdr or last else (C.WHITE if (bold_first_col and j == 0) else C.TXT)))
                tcPr = cell._tc.get_or_add_tcPr()
                for tag in ("a:lnB", "a:lnT", "a:lnR", "a:lnL"):
                    ln = etree.Element(qn(tag), w="6350")
                    sf = etree.SubElement(ln, qn("a:solidFill"))
                    etree.SubElement(sf, qn("a:srgbClr"), val=C.BORDER)
                    tcPr.insert(0, ln)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(C.HEADER if hdr else (C.CARD if i % 2 else C.CARD2))
        return gf

    def message(self, s, text):
        self.rect(s, 1.2, 1.7, 7.6, 1.6)
        self.text(s, 1.5, 1.7, 7.0, 1.6, text, 12, C.MUTED, align="c", anchor="m")

    # ------------------------------------------------------------------ build
    def build(self):
        for fn in (self.s_cover, self.s_toc, self.s_volume, self.s_csat, self.s_revenue, self.s_categories, self.s_top_enq,
                   self.s_products, self.s_oos, self.s_restock, self.s_rr_products, self.s_sentiment, self.s_sentiment_mp,
                   self.s_drivers, self.s_scorecard, self.s_recs, self.s_close):
            fn()
        embed_snapshot(self.prs, self.cur)  # so next month this deck can be the baseline
        return self.prs

    def s_cover(self):
        s = self.slide(content=False)
        self.rect(s, 0, 0, 3.3, 5.625, C.RED, None)
        self.text(s, 0.45, 0.53, 2.55, 0.23, [[("BUYER EXPERIENCE REPORT", {"spc": 200})]], 8, C.WHITE, True)
        self.text(s, 0.45, 1.43, 2.55, 0.68, "PUMA GED", 32, C.WHITE, True, "Cambria")
        self.text(s, 0.45, 2.14, 2.55, 0.30, self.label.upper(), 14, C.GOLD, True)
        self.text(s, 0.45, 5.03, 2.70, 0.23, "Shopee PH\u00b7MY\u00b7SG | Lazada PH\u00b7MY\u00b7SG | TikTok MY", 8, C.WHITE)
        self.text(s, 3.75, 0.41, 5.78, 0.23, [[("KEY HIGHLIGHTS", {"spc": 200})]], 9, C.GOLD, True)
        for i, (big, label, sub, col) in enumerate(self.st.cover_cards()):
            x, y = 3.75 + (i % 2) * 2.92, 0.75 + (i // 2) * 1.46
            self.rect(s, x, y, 2.83, 1.35)
            self.text(s, x + 0.19, y + 0.15, 2.48, 0.49, big, 20 if i == 5 else 23, C.WHITE, True, "Cambria", anchor="m")
            self.text(s, x + 0.19, y + 0.71, 2.48, 0.23, label, 10, C.MUTED)
            self.text(s, x + 0.19, y + 0.98, 2.48, 0.23, sub, 9, col, True)
        self.text(s, 3.75, 5.31, 5.03, 0.20, f"PUMA Buyer Experience Report  |  {self.label}  |  This report is prepared by BX Team", 7, C.GREY, anchor="m")

    def s_toc(self):
        s = self.slide()
        self.title(s, "Table of Contents", f"{self.label} | Buyer Experience Report")
        items = [("Chat Volume & Response Rate", "3"), ("CSAT: Marketplace", "4"), ("Guided Revenue & Conversion", "5"),
                 ("Enquiry Category Breakdown", "6"), ("Top Enquiries by Marketplace", "7"),
                 ("Top 10 Products Enquired (7 channels)", "8\u201314"), ("Out-of-Stock Products Across All Channels", "15"),
                 ("Restock & Upsell Signals", "16"), ("Top Return/Refund Products by Marketplace", "17"),
                 ("Buyer Sentiment Overview", "18"), ("Sentiment by Marketplace", "19"), ("Negative Sentiment Drivers", "20"),
                 ("This Month vs Last Month: Full Scorecard", "21"), ("Recommendations & Next Steps", "22"), ("Thank You", "23")]
        for i, (t, pg) in enumerate(items):
            col, row = divmod(i, 8)
            x, y = 0.45 + col * 4.64, 1.20 + row * 0.45
            self.rect(s, x, y, 4.46, 0.38)
            self.text(s, x + 0.15, y, 3.52, 0.38, t, 11, C.WHITE, anchor="m")
            self.text(s, x + 3.67, y, 0.68, 0.38, pg, 11, C.GOLD, True, align="r", anchor="m")

    def s_volume(self):
        st, t = self.st, self.cur["totals"]
        txt = st.volume_text()
        s = self.slide(notes=txt)
        self.title(s, "Chat Volume & Response Rate", f"PUMA | {self.label} \u2014 7 marketplaces" + (f" vs {self.pm} {self.yr}" if self.prev else ""))
        d, dr = st.d_conv(), st.d_rr()
        self.card(s, 0.45, 1.12, 2.25, 0.90, f"{t['conversations']:,.0f}", "Total Conversations",
                  f"{_s(d)}% MoM ({n(st.pt('conversations'))} \u2192 {n(t['conversations'])})" if d is not None else None, colour(d))
        self.card(s, 0.45, 2.14, 2.25, 0.90, f"{t['response_rate']:.2f}%", "Overall Chat Response Rate",
                  f"{_s(dr, 2)}pp MoM ({st.pt('response_rate'):.2f}%)" if dr is not None else None, colour(dr))
        if t.get("peak_day"):
            self.card(s, 0.45, 3.15, 2.25, 0.90, f"{t['peak_value']:,.0f}", f"Peak Day: {t['peak_day']}", f"Avg {t['avg_per_day']:,.0f} chats per day")
        self.chart_title(s, 2.92, 1.09, 3.90, "Conversations by channel")
        self.pic(s, ch.grouped(st.series("conversations"), st.series("conversations", "prev"), self.m, self.pm, (3.48, 2.77), "{:,.0f}"), 3.13, 1.35, 3.48, 2.77)
        self.chart_title(s, 6.97, 1.09, 2.55, "Response rate by channel (%)")
        self.pic(s, ch.rr_bars(st.series("response_rate"), st.series("response_rate", "prev"), self.m, self.pm, (2.55, 2.55)), 6.97, 1.46, 2.55, 2.55)
        self.para(s, 4.29, txt)
        self.note(s, st.note_volume())

    def s_csat(self):
        st = self.st
        note = st.note_csat()
        s = self.slide(notes=note or "CSAT by channel.")
        self.title(s, "CSAT: Marketplace & AI CSAT", f"Customer satisfaction by channel \u2014 {self.m} vs {self.pm} {self.yr}" if self.prev else f"Customer satisfaction by channel \u2014 {self.m}")
        has_ai = any(st.c(l, "ai_csat") is not None for l in L)
        mk = lambda key, size: ch.grouped(st.series(key), st.series(key, "prev"), self.m, self.pm, size, "{:.1f}", ylim=(0, 100))
        sfx = f" \u2014 {self.pm3} vs {self.m3}" if self.prev else ""
        if has_ai:
            self.chart_title(s, 0.45, 1.09, 4.50, f"Marketplace CSAT (%){sfx}")
            self.pic(s, mk("csat", (3.71, 2.33)), 0.85, 1.33, 3.71, 2.33)
            self.chart_title(s, 5.05, 1.09, 4.50, f"AI CSAT (%){sfx}")
            self.pic(s, mk("ai_csat", (3.71, 2.33)), 5.44, 1.33, 3.71, 2.33)
        else:
            self.chart_title(s, 0.45, 1.09, 4.50, f"Marketplace CSAT (%){sfx}")
            self.pic(s, mk("csat", (7.4, 2.33)), 1.35, 1.33, 7.4, 2.33)
        for i, (big, lab, sub, col) in enumerate(st.csat_cards()):
            self.card(s, [0.45, 3.54, 6.62][i], 3.75, 2.92, 0.82, big, lab, sub, col, big_size=18, big_h=0.38, label_dy=0.43, sub_dy=0.63)
        self.note(s, note)

    def s_revenue(self):
        st = self.st
        txt = st.conversion_text()
        s = self.slide(notes=txt)
        self.title(s, "Guided Revenue & Conversion", f"Chat-guided revenue \u2014 {self.m} vs {self.pm} {self.yr} (USD)" if self.prev else f"Chat-guided revenue \u2014 {self.label} (USD)")
        k = lambda d: {l: (v / 1000 if v is not None else None) for l, v in d.items()}
        self.chart_title(s, 0.45, 1.09, 5.62, "Guided revenue by channel (USD thousands)")
        self.pic(s, ch.grouped(k(st.series("revenue_usd")), k(st.series("revenue_usd", "prev")), self.m, self.pm, (4.70, 2.89), "{:.1f}", ylabel="USD thousands"), 0.95, 1.35, 4.70, 2.89)
        for i, (big, lab, sub, col) in enumerate(st.revenue_cards()):
            y = 1.12 + i * 0.827
            self.card(s, 6.38, y, 3.17, 0.75, big, lab, sub, col, big_size=17, big_h=0.34, label_dy=0.39, sub_dy=0.55)
        self.para(s, 4.31, txt, w=5.70)
        self.note(s, st.note_revenue())

    def s_categories(self):
        st = self.st
        names, cats, pc = st.categories_rows()
        if len(names) > MAX_CATEGORY_ROWS:  # keep the table inside the slide: fold the tail into "Other"
            tail = names[MAX_CATEGORY_ROWS - 1:]
            cats = {**{k: cats.get(k, 0) for k in names[:MAX_CATEGORY_ROWS - 1]}, "Other categories": sum(cats.get(k, 0) for k in tail)}
            pc = {**{k: pc.get(k, 0) for k in names[:MAX_CATEGORY_ROWS - 1]}, "Other categories": sum(pc.get(k, 0) for k in tail)}
            names = names[:MAX_CATEGORY_ROWS - 1] + ["Other categories"]
        txt, note = st.categories_text(), st.note_categories()
        total = self.cur["tagged_total"]
        s = self.slide(notes=txt)
        self.title(s, "Enquiry Category Breakdown", f"What buyers are messaging about \u2014 tagged categories, {self.label} ({total:,} tagged chats, 7 channels)")
        self.pic(s, ch.donut({k: cats.get(k, 0) for k in names}, (2.34, 3.52)), 1.16, 1.09, 2.34, 3.52)
        if pc:
            rows = [["Tagged category", self.m, self.pm]] + [[k, f"{cats.get(k, 0):,}", f"{pc.get(k, 0):,}"] for k in names]
            rows.append(["Total tagged chats", f"{total:,}", f"{self.prev.get('tagged_total', 0):,}"])
            self.table(s, rows, 4.65, 1.16, [2.4, 1.27, 1.22], 0.34, 9, ["l", "r", "r"], True, last_bold=True)
        else:
            rows = [["Tagged category", self.m]] + [[k, f"{cats.get(k, 0):,}"] for k in names] + [["Total tagged chats", f"{total:,}"]]
            self.table(s, rows, 4.65, 1.16, [3.4, 1.49], 0.34, 9, ["l", "r"], True, last_bold=True)
        self.para(s, 4.31, txt, w=4.90, x=4.65)
        self.note(s, note)

    def s_top_enq(self):
        st, te = self.st, self.cur["top_enquiries"]
        txt = st.top_enq_text()
        s = self.slide(notes=txt)
        self.title(s, "Top Enquiries by Marketplace", f"Top 3 enquiry categories per channel \u2014 {self.label}")
        rows = [["Channel", "Tagged chats", "#1 Enquiry", "#2 Enquiry", "#3 Enquiry"]]
        for l in L:
            e = te.get(l, {"top": [], "total": 0})
            rows.append([l, f"{e['total']:,}"] + [f"{k} ({v:,})" for k, v in e["top"]] + [""] * (3 - len(e["top"])))
        self.table(s, rows, 0.45, 1.16, [1.42, 1.27, 2.32, 2.10, 1.97], 0.38, 9, ["l", "r", "l", "l", "l"], True)
        self.para(s, 4.29, txt, h=0.50)

    def _product_slide(self, label):
        st = self.st
        items, carry_label = st.product_list(label)
        s = self.slide(notes=f"Top products by enquiry volume on {label}.")
        sub = (f"{carry_label} top 10 shown for reference \u2014 {self.m} product-level data not available" if carry_label
               else f"Top products by enquiry volume \u2014 {self.label}")
        self.title(s, f"Top 10 Products Enquired \u2014 {label}", sub)
        if not items:
            self.message(s, f"Product-level enquiry data for {label} was not available for {self.label}.")
            return
        if carry_label:
            rows = [["#", "Product", " "]] + [[str(i + 1), nm, " "] for i, (nm, _) in enumerate(items[:10])]
        else:
            rows = [["#", "Product", "Enquiries"]] + [[str(i + 1), nm, str(c)] for i, (nm, c) in enumerate(items[:10])]
        self.table(s, rows, 0.45, 1.12, [0.45, 5.40, 0.82], 0.30, 9, ["c", "l", "r"], bold_cols=(2,), fit_cols=(1,))
        conv, d, rr, drr = st.product_cards(label)
        self.card(s, 7.35, 1.12, 2.20, 1.01, f"{conv:,.0f}", f"{label} conversations", f"{_s(d)}% MoM" if d is not None else None, colour(d), 18)
        self.card(s, 7.35, 2.25, 2.20, 1.01, f"{rr:.2f}%", "Response rate", f"{_s(drr, 2)}pp MoM" if drr is not None else None, colour(drr), 18)
        if label.startswith("TikTok"):
            v, pv = self.cur["totals"].get("csat_tiktok"), self.prev.get("totals", {}).get("csat_tiktok")
            d3 = pp(v, pv)
            self.card(s, 7.35, 3.38, 2.20, 1.01, f"{v:.1f}%" if v is not None else "n/a", "TikTok MY CSAT", f"{_s(d3)}pp MoM" if d3 is not None else None, colour(d3), 18)
        else:
            tot = sum(c for _, c in items)
            self.card(s, 7.35, 3.38, 2.20, 1.01, f"{tot:,}", "Enquiries in listed products", f"{len(items)} product{'s' if len(items) != 1 else ''} in the file", C.MUTED, 18)
        if carry_label:
            self.note(s, f"{self.m} product-level enquiry data is not available for {label}, so {carry_label}'s top 10 is shown for reference. We will add {self.m} once the export includes product names.")
        else:
            self.note(s, st.product_note(label, len(items)))

    def s_products(self):
        for label in L:
            self._product_slide(label)

    def s_oos(self):
        st, sk = self.st, self.cur["stock"]
        txt = st.oos_text()
        s = self.slide(notes=txt)
        self.title(s, "Out-of-Stock Products Across All Channels", f"Named products in stock / out-of-stock chats \u2014 {self.label}")
        if sk["products"]:
            rows = [["#", "Product", "Stock chats", "Marketplaces"]] + [
                [str(i + 1), p["name"], str(p["count"]), fit_list(sorted(p["channels"]), capacity(2.80, 9))] for i, p in enumerate(sk["products"][:10])]
            self.table(s, rows, 0.45, 1.12, [0.45, 4.80, 1.05, 2.80], 0.28, 9, ["c", "l", "r", "l"], bold_cols=(2,), fit_cols=(1,))
            self.para(s, 4.28, txt)
            self.note(s, st.note_oos())
        else:
            self.message(s, "No named products were linked to stock chats this month.")

    def s_restock(self):
        st, sk = self.st, self.cur["stock"]
        psk = self.prev.get("stock") or {}
        s = self.slide(notes=st.note_restock())
        self.title(s, "Restock & Upsell Signals", f"Stock / availability and gifting mentions from buyer messages \u2014 {self.label}")
        for (x, w), (big, lab, sub, col) in zip(((0.45, 2.17), (2.74, 2.17), (5.03, 2.17), (7.31, 2.23)), st.stock_cards()):
            self.card(s, x, 1.12, w, 0.94, big, lab, sub, col, 21)
        self.chart_title(s, 0.45, 2.21, 5.55, f"Stock mentions by channel \u2014 {self.pm3} vs {self.m3}" if psk.get("by_channel") else "Stock mentions by channel")
        cur = {l: sk["by_channel"].get(l, 0) for l in L}
        prev = {l: psk["by_channel"].get(l, 0) for l in L} if psk.get("by_channel") else {}
        self.pic(s, ch.grouped(cur, prev, self.m, self.pm, (3.90, 2.21), "{:,.0f}"), 1.20, 2.44, 3.90, 2.21)
        self.chart_title(s, 6.30, 2.21, 3.23, "Top product lines in stock chats")
        for i in range(3):
            y = 2.48 + i * 0.71
            self.rect(s, 6.30, y, 3.25, 0.61)
            self.text(s, 6.41, y, 0.45, 0.61, f"#{i + 1}", 17, C.RED, True, "Cambria", anchor="m")
            if i < len(sk["lines"]):
                nm, c = sk["lines"][i]
                self.text(s, 6.90, y + 0.07, 2.55, 0.23, nm, 11, C.WHITE, True)
                self.text(s, 6.90, y + 0.33, 2.55, 0.21, f"{c} stock mentions on named products", 9, C.MUTED)
            else:
                self.text(s, 6.90, y, 2.55, 0.61, "Not enough named products", 9, C.MUTED, anchor="m")
        self.note(s, st.note_restock())

    def s_rr_products(self):
        st, ip = self.st, self.cur["issue_products"]
        s = self.slide(notes=st.note_rr())
        self.title(s, "Top Return/Refund Products by Marketplace", f"Return + Refund chats summed per product \u2014 {self.label}")
        for (x, w), (big, lab, sub, col) in zip(((0.45, 2.92), (3.52, 2.92), (6.60, 2.95)), st.rr_cards()):
            self.card(s, x, 1.12, w, 0.90, big, lab, sub, col, 21)
        if ip["items"]:
            rows = [["#", "Product", "Return + Refund", "Refund", "Return", "Marketplaces"]] + [
                [str(i + 1), p["name"], str(p["total"]), str(p["refund"]), str(p["return"]), fit_list(p["channels"], capacity(2.31, 8))]
                for i, p in enumerate(ip["items"][:5])]
            self.table(s, rows, 0.45, 2.14, [0.41, 3.82, 1.12, 0.71, 0.71, 2.31], 0.38, 8, ["c", "l", "r", "r", "r", "l"], bold_cols=(2,), fit_cols=(1,))
        self.note(s, st.note_rr())

    def s_sentiment(self):
        st = self.st
        ps = self.prev.get("sentiment") or {}
        txt = st.sent_text()
        s = self.slide(notes=txt)
        self.title(s, "Buyer Sentiment Overview", f"Overall sentiment distribution \u2014 {self.pm} vs {self.label} (7 channels)" if ps else f"Overall sentiment distribution \u2014 {self.label} (7 channels)")
        self.pic(s, ch.sentiment_donuts(ps if ps.get("total") else None, self.cur["sentiment"], self.pm or "Previous", self.m, (4.50, 2.62)), 0.79, 1.09, 4.50, 2.62)
        for i, (big, lab, sub, col) in enumerate(st.sent_cards()):
            self.card(s, 5.92, 1.12 + i * 0.92, 3.62, 0.82, big, lab, sub, col, 21, 0.38, 0.44, 0.63)
        self.text(s, 0.45, 3.86, 9.07, 0.23, [[("How to read this: ", {"bold": True, "italic": True, "color": C.GOLD}),
                  ("sentiment is tagged per conversation from the buyer's messages, so the tagged base can differ from total conversations.", {"italic": True})]], 9, C.MUTED)
        self.para(s, 4.09, txt, h=0.41)
        self.para(s, 4.52, st.sent_base(), h=0.17, size=8)
        self.note(s, st.note_sent())

    def s_sentiment_mp(self):
        st = self.st
        cb, pb = self.cur["sentiment_by_channel"], self.prev.get("sentiment_by_channel") or {}
        txt = st.sent_mp_text()
        s = self.slide(notes=txt)
        self.title(s, "Sentiment by Marketplace", f"Positive & negative sentiment per channel \u2014 {self.pm} vs {self.label}" if pb else f"Positive & negative sentiment per channel \u2014 {self.label}")
        cur = {l: st.pos_share(self.cur, l) for l in L}
        prv = {l: st.pos_share(self.prev, l) for l in L} if pb else {}
        self.chart_title(s, 0.45, 1.09, 4.88, f"Positive sentiment share (%) \u2014 {self.pm3} vs {self.m3}" if pb else "Positive sentiment share (%)")
        self.pic(s, ch.grouped(cur, prv, self.m, self.pm, (4.23, 2.66), "{:.1f}"), 0.77, 1.35, 4.23, 2.66)
        tp, tn = sum(v["pos"] for v in cb.values()), sum(v["neg"] for v in cb.values())
        tt = sum(v["total"] for v in cb.values())
        red = lambda v: (str(v), C.RED) if v else str(v)
        if pb:
            ptp, ptn, ptt = sum(v["pos"] for v in pb.values()), sum(v["neg"] for v in pb.values()), self.prev["sentiment"]["total"]
            rows = [["Channel", f"{self.m3} Pos", f"{self.m3} Neg", f"{self.m3} Pos %", f"{self.pm3} Pos %", f"{self.pm3} Neg"]]
            for l in L:
                c, p = cb.get(l, {}), pb.get(l, {})
                pp_ = st.pos_share(self.prev, l)
                rows.append([l, str(c.get("pos", "n/a")), red(c.get("neg", 0)), f"{st.pos_share(self.cur, l):.1f}%",
                             f"{pp_:.1f}%" if pp_ is not None else "n/a", red(p.get("neg", 0)) if p else "n/a"])
            rows.append(["TOTAL", str(tp), str(tn), f"{tp / tt * 100:.1f}%", f"{ptp / ptt * 100:.1f}%", str(ptn)])
            self.table(s, rows, 5.55, 1.12, [0.90, 0.56, 0.56, 0.67, 0.67, 0.62], 0.33, 9, ["l"] + ["r"] * 5, True, last_bold=True, margin=0.06)
        else:
            rows = [["Channel", f"{self.m3} Pos", f"{self.m3} Neg", f"{self.m3} Pos %"]] + [
                [l, str(cb[l]["pos"]), red(cb[l]["neg"]), f"{st.pos_share(self.cur, l):.1f}%"] for l in L if l in cb]
            rows.append(["TOTAL", str(tp), str(tn), f"{tp / tt * 100:.1f}%"])
            self.table(s, rows, 5.55, 1.12, [1.3, 0.9, 0.9, 0.95], 0.33, 9, ["l", "r", "r", "r"], True, last_bold=True)
        self.para(s, 4.12, txt, h=0.45)
        self.note(s, st.note_sent_mp())

    def s_drivers(self):
        st = self.st
        names, cd, pd_ = st.drivers_rows()
        neg, pneg = self.cur["sentiment"]["negative"], (self.prev.get("sentiment") or {}).get("negative")
        line = f"Negative chats were {neg:,} in {self.m}" + (f" vs {pneg:,} in {self.pm}." if pneg is not None else ".")
        s = self.slide(notes=line)
        self.title(s, "Negative Sentiment Drivers", f"Root causes of negative buyer sentiment \u2014 {self.label} ({neg:,} negative chats" + (f" vs {pneg:,} in {self.pm})" if pneg is not None else ")"))
        shown = [k for k in names if cd.get(k, {}).get("neg") or (pd_.get(k) or {}).get("neg")] or names[:2]
        rows = [(k, (pd_.get(k) or {}).get("neg") if pd_ else None, cd.get(k, {}).get("neg", 0)) for k in shown[:4]]
        self.pic(s, ch.drivers_bars(rows, self.pm, self.m, (4.13, 2.33)), 0.48, 1.12, 4.13, 2.33)
        for i, k in enumerate(names):
            y = 1.12 + i * 0.71
            c, p = cd.get(k, {"neg": 0, "total": 0}), pd_.get(k)
            self.rect(s, 4.95, y, 4.60, 0.64)
            self.text(s, 5.10, y + 0.06, 2.25, 0.23, f"#{i + 1}  {k}", 11, C.WHITE, True, "Cambria")
            self.text(s, 5.10, y + 0.32, 2.25, 0.23, f"{c['neg']} negative chat{'s' if c['neg'] != 1 else ''}" + (f"  ({self.pm3} {p['neg']})" if p else ""), 9, C.RED if (p and c["neg"] > p["neg"]) else C.GOLD, True)
            sh = c["neg"] / c["total"] * 100 if c.get("total") else 0
            psh = (p["neg"] / p["total"] * 100) if p and p.get("total") else None
            self.text(s, 7.31, y + 0.12, 2.17, 0.41, [[(f"{sh:.2f}%", {"bold": True, "color": C.WHITE}), (f" of {k} chats" + (f" ({self.pm3} {psh:.2f}%)" if psh is not None else ""), {})]],
                      8, C.MUTED, align="r", anchor="m")
        self.text(s, 0.45, 3.98, 9.07, 0.23, [[("How to read this: ", {"bold": True, "italic": True, "color": C.GOLD}),
                  ("\"% of category chats\" shows how likely a buyer in that category is to be unhappy, while the count shows the volume impact.", {"italic": True})]], 9, C.MUTED)
        self.para(s, 4.20, line, h=0.45)
        self.note(s, st.drivers_note())

    def s_scorecard(self):
        st, t, pt = self.st, self.cur["totals"], self.prev.get("totals", {})
        sc, ps = self.cur["sentiment"], self.prev.get("sentiment") or {}
        s = self.slide(notes="Full scorecard.")
        self.title(s, "This Month vs Last Month: Full Scorecard", f"All key metrics side-by-side \u2014 {self.m} vs {self.pm} {self.yr}" if self.prev else "All key metrics")

        def dpct(c, p, good="up"):
            d = pct(c, p); return (f"{_s(d)}%" if d is not None else "n/a", C.WHITE if d is None or round(d, 1) == 0 else colour(d, good))
        def dpp(c, p, good="up", nd=1):
            d = pp(c, p); return (f"{_s(d, nd)}pp" if d is not None else "n/a", C.WHITE if d is None or round(d, nd) == 0 else colour(d, good))
        f1 = lambda v, suf="": "n/a" if v is None else f"{v:.1f}{suf}"
        pos_c, pos_p = st.pos_share(self.cur), st.pos_share(self.prev)
        neg_c = sc["negative"] / sc["total"] * 100
        neg_p = ps["negative"] / ps["total"] * 100 if ps.get("total") and ps.get("negative") is not None else None
        lz_labels = " \u00b7 ".join(x.split()[1] for x in L if x.startswith("Lazada") and st.c(x, "csat"))
        rr, prr = self.cur["return_refund_chats"], self.prev.get("return_refund_chats")
        sk, psk = self.cur["stock"], self.prev.get("stock") or {}
        spec = [
            ("Total Chat Volume", f"{t['conversations']:,.0f}", n(pt.get("conversations")), dpct(t["conversations"], pt.get("conversations"))),
            ("Chat Response Rate", f"{t['response_rate']:.2f}%", f"{pt['response_rate']:.2f}%" if pt.get("response_rate") else "n/a", dpp(t["response_rate"], pt.get("response_rate"), nd=2)),
            ("Avg Response Time", f"{t['avg_rt_min']:.1f} min", f1(pt.get("avg_rt_min"), " min"), dpct(t["avg_rt_min"], pt.get("avg_rt_min"), "down")),
            ("Shopee CSAT", f1(t.get("csat_shopee"), "%"), f1(pt.get("csat_shopee"), "%"), dpp(t.get("csat_shopee"), pt.get("csat_shopee"))),
            (f"Lazada CSAT ({lz_labels})", f1(t.get("csat_lazada"), "%"), f1(pt.get("csat_lazada"), "%"), dpp(t.get("csat_lazada"), pt.get("csat_lazada"))),
            ("TikTok MY CSAT", f1(t.get("csat_tiktok"), "%"), f1(pt.get("csat_tiktok"), "%"), dpp(t.get("csat_tiktok"), pt.get("csat_tiktok"))),
            ("Guided Revenue (all platforms)", money(t["revenue_usd"]), money(pt.get("revenue_usd")), dpct(t["revenue_usd"], pt.get("revenue_usd"))),
            ("Return/Refund Chats", f"{rr:,}", n(prr), dpct(rr, prr, "down")),
            ("Positive Sentiment", f"{pos_c:.1f}% ({sc['positive']:,})", f"{pos_p:.1f}% ({ps['positive']:,})" if pos_p is not None else "n/a", dpp(pos_c, pos_p)),
            ("Negative Sentiment", f"{neg_c:.1f}% ({sc['negative']:,})", f"{neg_p:.1f}% ({ps['negative']:,})" if neg_p is not None else "n/a", dpp(neg_c, neg_p, "down")),
            ("Stock / OOS Mentions", f"{sk['mentions']:,}", n(psk.get("mentions")), dpct(sk["mentions"], psk.get("mentions"), "down")),
        ]
        rows = [["Metric", self.label, (self.prev or {}).get("label", "Previous month"), "MoM Change"]] + [[a, b, c, d] for a, b, c, d in spec]
        self.table(s, rows, 0.45, 1.12, [3.67, 1.95, 1.80, 1.67], 0.29, 9, ["l", "r", "r", "r"], True, bold_cols=(3,), margin=0.09)
        self.note(s, st.note_scorecard())

    def s_recs(self):
        s = self.slide(notes="Recommendations and next steps.")
        self.title(s, "Recommendations & Next Steps", f"Priority actions derived from {self.label} findings")
        tag_col = {"QUICK WIN": C.GREEN, "FOCUS AREA": C.RED, "OPPORTUNITY": C.GOLD}
        for i, r in enumerate(self.recs[:3]):
            y = [1.16, 2.44, 3.71][i]
            self.rect(s, 0.45, y, 9.10, 1.12)
            self.text(s, 0.64, y + 0.11, 6.38, 0.30, r["title"], 14, C.WHITE, True, "Cambria")
            self.text(s, 7.28, y + 0.13, 2.10, 0.26, r["tag"], 10, tag_col.get(r["tag"].upper(), C.GOLD), True, align="r")
            self.text(s, 0.64, y + 0.49, 8.70, 0.60, limit(r["body"], 420), 10, C.MUTED)

    def s_close(self):
        s = self.slide(content=False)
        self.text(s, 0, 1.88, 10.0, 0.30, [[("PUMA GED", {"spc": 200})]], 12, C.GOLD, True, "Calibri", "c")
        self.text(s, 0, 2.20, 10.0, 0.75, "Thank you", 36, C.WHITE, True, "Cambria", "c")
        self.text(s, 0, 3.11, 10.0, 0.30, f"{self.label}  |  Buyer Experience Report", 11, C.MUTED, align="c")
        self.text(s, 0.45, 5.31, 7.88, 0.20, f"PUMA Buyer Experience Report  |  {self.label}  |  This report is prepared by BX Team", 7, C.GREY, anchor="m")

# ====================================================================================================
# 8  APP (Streamlit UI)
# ====================================================================================================
# Streamlit throws away a file_uploader's file as soon as the uploader is not drawn (e.g. when the
# sidebar radio switches from "4 raw files" to "PPTX" and back). We keep our own copy of every upload
# in st.session_state["_files"] so files survive switching options; the user removes one explicitly.
_STORE = "_files"


def _remember_upload(key):
    """on_change callback: store the new file, or forget it if the user clicked the uploader's X."""
    store = st.session_state.setdefault(_STORE, {})
    f = st.session_state.get(key)
    if f is None:
        store.pop(key, None)
    else:
        store[key] = (f.name, f.getvalue())


def _forget_upload(key):
    st.session_state.setdefault(_STORE, {}).pop(key, None)


def kept_uploader(where, label, types, key, help=None):
    """A file_uploader whose file is kept across reruns and option switches.
    Returns a BytesIO (with .name) or None."""
    store = st.session_state.setdefault(_STORE, {})
    f = where.file_uploader(label, type=types, key=key, help=help, on_change=_remember_upload, args=(key,))
    if f is not None and key not in store:  # safety net if the callback did not fire
        store[key] = (f.name, f.getvalue())
    if key not in store:
        return None
    name, data = store[key]
    if f is None:  # uploader was re-drawn empty, but we still hold the file
        a, b = where.columns([4, 1])
        a.caption(f"✅ Kept: **{name}** (upload again to replace)")
        b.button("✖", key=f"rm_{key}", help="Remove this file", on_click=_forget_upload, args=(key,))
    buf = io.BytesIO(data)
    buf.name = name
    return buf


def _remember_many(key):
    """on_change for the multi-file box. If the box had been re-drawn empty while we still held files,
    new files are added to the kept ones; otherwise the box's list replaces them (so its X removes a file)."""
    store = st.session_state.setdefault(_STORE, {})
    fs = st.session_state.get(key) or []
    new = [(f.name, f.getvalue()) for f in fs]
    if st.session_state.get(f"_kept_shown_{key}"):
        merged = {n: d for n, d in store.get(key, [])}
        merged.update(dict(new))
        new = list(merged.items())
    if new:
        store[key] = new
    else:
        store.pop(key, None)


def kept_multi_uploader(where, label, types, key, help=None):
    """Multi-file uploader whose files survive reruns. Returns [(name, bytes), ...]."""
    store = st.session_state.setdefault(_STORE, {})
    fs = where.file_uploader(label, type=types, key=key, help=help, accept_multiple_files=True,
                             on_change=_remember_many, args=(key,))
    if fs and key not in store:  # safety net if the callback did not fire
        store[key] = [(f.name, f.getvalue()) for f in fs]
    files = store.get(key, [])
    st.session_state[f"_kept_shown_{key}"] = bool(files) and not fs
    if files and not fs:
        a, b = where.columns([6, 1])
        a.caption("✅ Kept: " + ", ".join(f"**{n}**" for n, _ in files) + " (add more files above if needed)")
        b.button("✖ Remove all", key=f"rm_{key}", on_click=_forget_upload, args=(key,))
    return files


KIND_LABELS = {"mp": "Marketplace workbook (.xlsx)", "conv": "Conversations (.csv)",
               "t5": "Top 5 products by issue (.csv)", "t10": "Top 10 products, all channels (.xlsx)",
               "deck": "Last month's report deck (.pptx)", "json": "Last month's snapshot (.json)"}


@st.cache_data(show_spinner=False, max_entries=64)
def classify_file(name, data):
    """Work out which of the input files this is from its contents (falls back to the file name)."""
    ext = name.lower().rsplit(".", 1)[-1]
    if ext == "pptx":
        return "deck"
    if ext == "json":
        return "json"
    try:
        if ext == "xlsx":
            xl = pd.ExcelFile(io.BytesIO(data))
            if any(s.strip().lower().startswith(("shopee", "lazada", "tiktok")) for s in xl.sheet_names):
                return "mp"
            df = xl.parse(xl.sheet_names[0], nrows=5)
            if find_col(df, "PRODUCT_NAME") and find_col(df, "ENQUIRY_COUNT"):
                return "t10"
        elif ext == "csv":
            df = pd.read_csv(io.BytesIO(data), nrows=5)
            if find_col(df, "ISSUE_TYPE") and find_col(df, "PLATFORM"):
                return "conv"
            if find_col(df, "Issue Type") and find_col(df, "Enquiry Count"):
                return "t5"
    except Exception:
        pass
    low = re.sub(r"[^a-z0-9]", "", name.lower())
    for hint, kind in (("conversation", "conv"), ("top5", "t5"), ("top10", "t10"), ("marketplace", "mp"), ("mpdata", "mp")):
        if hint in low:
            return kind
    return None


def _as_file(name, data):
    buf = io.BytesIO(data)
    buf.name = name
    return buf


def saved_baselines():
    """Snapshot JSONs named YYYY-MM.json, in baselines/ (preferred) or the repo root."""
    found = {}
    for folder in (ROOT, ROOT / "baselines"):
        for p in folder.glob("20??-??.json"):
            found[p.stem] = p
    return [found[k] for k in sorted(found)]


def pick_saved_baseline(saved, choice, report_month):
    """'Auto' -> newest saved snapshot earlier than the report month; otherwise the named month."""
    cands = ([p for p in saved if p.stem < report_month] if choice.startswith("Auto")
             else [p for p in saved if p.stem == choice])
    return load_snapshot_json(cands[-1].read_text()) if cands else None


def main():
    st.set_page_config(page_title="PUMA GED Report Builder", page_icon=":bar_chart:", layout="wide")
    st.title("PUMA GED Buyer Experience Report")
    st.caption("Drop this month's four files and last month's report deck into the box below, then review and download the PowerPoint.")

    # ------------------------------------------------------------------ sidebar
    DECK_MODE = "Last month's report deck (drop it in with the files)"
    RAW_MODE = "Previous month's 4 raw files"
    with st.sidebar:
        st.header("Previous month (for MoM)")
        saved = saved_baselines()
        modes = [DECK_MODE] + (["Saved baseline in repo"] if saved else []) + [RAW_MODE, "No comparison"]
        mode = st.radio("Baseline source", modes, label_visibility="collapsed", key="baseline_mode")
        prev_files = {}
        sb = st.sidebar
        if mode == DECK_MODE:
            st.caption("Drop last month's deck (the .pptx this app made) into the main box with this month's files. "
                       "Decks built by this app carry their full numbers inside, so nothing else is needed. "
                       "A snapshot .json works too." + (" If no deck is dropped, the latest saved baseline is used." if saved else ""))
        elif mode == RAW_MODE:
            st.caption("Only needed once, if you have no deck made by this app for last month.")
            prev_files["mp"] = kept_uploader(sb, "Prev: marketplace workbook", ["xlsx"], "p1")
            prev_files["conv"] = kept_uploader(sb, "Prev: Conversations.csv", ["csv"], "p2")
            prev_files["t5"] = kept_uploader(sb, "Prev: top-5 by issue .csv", ["csv"], "p3")
            prev_files["t10"] = kept_uploader(sb, "Prev: top-10 products .xlsx", ["xlsx"], "p4")
        elif mode == "Saved baseline in repo":
            prev_files["saved"] = st.selectbox("Baseline", ["Auto (latest month before the report month)"] + [p.stem for p in saved],
                                               key="saved_baseline")
        st.caption("Uploaded files are kept when you switch between options.")
        if st.button("Clear all uploaded files", key="clear_all"):
            st.session_state[_STORE] = {}
            st.rerun()

    # ------------------------------------------------------------------ uploads: one box, any order
    files = kept_multi_uploader(st, "Drop all files here, in any order", ["xlsx", "csv", "pptx", "json"], "cur_files",
                                help="This month: marketplace workbook, Conversations.csv, top-5 by issue .csv, top-10 products .xlsx. "
                                     "Plus last month's report deck (.pptx) for the month-on-month comparison.")
    found, unknown = {}, []
    for name, data in files:
        kind = classify_file(name, data)
        (found.setdefault(kind, []) if kind else unknown).append((name, data))
    if "deck" in found and "json" in found:  # either one is enough
        found.pop("json")

    problems = []
    lines = []
    for kind in ("mp", "conv", "t5", "t10"):
        got = found.get(kind, [])
        if len(got) == 1:
            lines.append(f"✅ {KIND_LABELS[kind]}: **{got[0][0]}**")
        elif not got:
            lines.append(f"❌ {KIND_LABELS[kind]}: missing")
        else:
            lines.append(f"⚠️ {KIND_LABELS[kind]}: {len(got)} files ({', '.join(n for n, _ in got)})")
            problems.append(f"More than one file looks like the {KIND_LABELS[kind]}: remove the one you do not need.")
    base = found.get("deck") or found.get("json") or []
    if len(base) > 1:
        problems.append("More than one previous-month deck/JSON was dropped: keep only last month's.")
    if base and mode in (DECK_MODE, "Saved baseline in repo"):
        lines.append(f"✅ Last month (baseline): **{base[0][0]}**")
    elif mode == DECK_MODE:
        lines.append("➖ Last month (baseline): no deck dropped" + (" (latest saved baseline will be used)" if saved else " (no comparison)"))
    for name, _ in unknown:
        lines.append(f"❓ **{name}**: not recognised, it will be ignored")
    if files:
        st.markdown("  \n".join(lines))
    for p in problems:
        st.error(p)

    ready = all(len(found.get(k, [])) == 1 for k in ("mp", "conv", "t5", "t10")) and not problems
    if st.button("Analyse files", type="primary", disabled=not ready):
        try:
            f_mp, f_conv, f_t5, f_t10 = (_as_file(*found[k][0]) for k in ("mp", "conv", "t5", "t10"))
            with st.spinner("Reading this month's files..."):
                cur = compute_snapshot(f_mp, f_conv, f_t5, f_t10, C.DEFAULT_FX)
            prev = None
            with st.spinner("Loading previous month..."):
                if mode == "No comparison":
                    pass
                elif base and mode in (DECK_MODE, "Saved baseline in repo"):
                    bf = _as_file(*base[0])
                    prev = snapshot_from_pptx(bf) if base[0][0].lower().endswith(".pptx") else load_snapshot_json(bf)
                elif mode == RAW_MODE and all(prev_files.get(k) for k in ("mp", "conv", "t5", "t10")):
                    prev = compute_snapshot(prev_files["mp"], prev_files["conv"], prev_files["t5"], prev_files["t10"], C.DEFAULT_FX)
                elif saved and mode in (DECK_MODE, "Saved baseline in repo"):
                    prev = pick_saved_baseline(saved, prev_files.get("saved") or "Auto", cur["month"])
                if prev is None and mode != "No comparison":
                    st.warning("No previous month was found (no deck dropped / raw files incomplete), "
                               "so this run has no month-on-month comparison. Add last month's deck and click Analyse again.")
            if prev and prev["month"] >= cur["month"]:
                st.error(f"The baseline is {prev['label']}, which is not before {cur['label']}. Check the files.")
                prev = None
            carry_forward(cur, prev)
            st.session_state.update(cur=cur, prev=prev, recs=Story(cur, prev).recommendations(), built=None)
        except Exception as e:  # show a readable message instead of a stack trace
            st.error(f"Could not process the files: {e}")
            st.session_state.pop("cur", None)

    if not ready and not problems:
        st.info("Drop this month's four files (and last month's deck) to continue.")

    # ------------------------------------------------------------------ review + build
    if "cur" in st.session_state:
        cur, prev = st.session_state["cur"], st.session_state["prev"]
        story = Story(cur, prev)
        st.subheader(f"{cur['label']}" + (f"  vs  {prev['label']}" if prev else "  (no comparison)"))
        if not prev:
            st.warning("No previous-month baseline loaded: the deck will show this month only (no MoM, no Oct bars).")
        elif not prev.get("complete", True):
            st.warning(f"The {prev.get('label', 'previous')} deck was made before this app started saving its numbers inside decks, "
                       "so only the text and table figures could be read (scorecard, categories, sentiment, stock). "
                       "Missing: " + "; ".join(prev.get("missing", [])) + ". Those last-month bars will be blank. "
                       "For a full comparison this one time, use 'Previous month's 4 raw files' in the sidebar. "
                       "Every deck built from now on carries its full numbers.")
        for w in cur.get("warnings", []):
            st.warning(w)

        t = cur["totals"]
        m = st.columns(5)
        m[0].metric("Conversations", f"{t['conversations']:,.0f}", f"{story.d_conv():+.1f}%" if story.d_conv() is not None else None)
        m[1].metric("Response rate", f"{t['response_rate']:.2f}%", f"{story.d_rr():+.2f}pp" if story.d_rr() is not None else None)
        m[2].metric("Avg response time", f"{t['avg_rt_min']:.1f} min", f"{story.d_rt():+.1f}%" if story.d_rt() is not None else None, delta_color="inverse")
        m[3].metric("Guided revenue", money(t["revenue_usd"]), f"{story.d_rev():+.1f}%" if story.d_rev() is not None else None)
        m[4].metric("Negative chats", cur["sentiment"]["negative"])

        with st.expander("Channel table"):
            rows = []
            for l in C.CHANNEL_LABELS:
                d = cur["channels"].get(l, {})
                rows.append({"Channel": l, "Conversations": d.get("conversations"), "Response rate %": d.get("response_rate"),
                             "Avg RT (min)": d.get("avg_rt_min"), "CSAT %": d.get("csat"), "Guided revenue (USD)": d.get("revenue_usd")})
            st.dataframe(pd.DataFrame(rows).round(2), hide_index=True)

        st.markdown("#### Recommendations (draft - edit before building)")
        recs = st.session_state["recs"]
        for i, r in enumerate(recs):
            a, b = st.columns([3, 1])
            r["title"] = a.text_input(f"Title {i + 1}", r["title"], key=f"t{i}")
            r["tag"] = b.selectbox(f"Tag {i + 1}", ["QUICK WIN", "FOCUS AREA", "OPPORTUNITY"],
                                   index=["QUICK WIN", "FOCUS AREA", "OPPORTUNITY"].index(r["tag"]), key=f"g{i}")
            r["body"] = st.text_area(f"Text {i + 1}", r["body"], key=f"b{i}", height=90, max_chars=420)

        template = _find_template()
        if template is None:
            st.error("The master design **templates/puma_master.pptx** is not in the GitHub repo, so the deck cannot be built. "
                     "Add it to the repo (folder `templates`, file name `puma_master.pptx`) and reboot the app, "
                     "or upload it here for this session.")
            template = kept_uploader(st, "Master design (puma_master.pptx)", ["pptx"], "master_template")
        if st.button("Build PowerPoint", type="primary", disabled=template is None):
            try:
                with st.spinner("Building 23 slides..."):
                    if hasattr(template, "seek"):
                        template.seek(0)
                    buf = io.BytesIO()
                    Deck(story, recs, template).build().save(buf)
                    st.session_state["built"] = buf.getvalue()
            except Exception as e:  # readable message instead of a stack trace
                st.error(f"Could not build the PowerPoint: {e}")
                st.session_state["built"] = None
        if st.session_state.get("built"):
            slug = cur["label"].replace(" ", "_")
            d1, d2 = st.columns(2)
            d1.download_button("Download report (.pptx)", st.session_state["built"],
                               file_name=f"PUMA_GED_Buyer_Experience_Report_{slug}.pptx",
                               mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary")
            d2.download_button("Download snapshot (.json) for next month", snapshot_to_json(cur),
                               file_name=f"snapshot_{cur['month']}.json", mime="application/json")
            st.success("Done. Keep this deck: next month, drop it in with the new files and it gives the full month-on-month "
                       "comparison. (The snapshot JSON is an optional backup.)")
            if prev and prev.get("complete") and prev.get("source") != "pptx":
                st.download_button(f"Download baseline snapshot for {prev['label']} (.json)", snapshot_to_json(prev),
                                   file_name=f"{prev['month']}.json", mime="application/json",
                                   help="Commit this to baselines/ in GitHub so 'Saved baseline in repo' works without re-uploading.")


if __name__ == "__main__":
    main()
