"""Turns the four monthly files into one JSON-serialisable 'snapshot' of the month."""
import datetime as dt
import json
import re
from collections import Counter

import numpy as np
import pandas as pd

from . import config as C
from .parsing import find_col, is_hash_name, to_minutes, to_number, wmean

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

    ch, daily = {}, Counter()

    def put(label, **kw):
        ch.setdefault(label, {}).update(kw)

    def add_daily(g, dates, conv):
        for d, c in zip(dates, conv):
            day = parse_day(d, ym)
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
