"""All the wording: deltas, commentary, 'Note:' call-outs and draft recommendations.

Rule-based text built from the two snapshots, so it can be reviewed and edited.
Tone follows the client brief: positive framing, "we will keep strengthening ..." rather than firm promises.
"""
from . import config as C

MINUS = "\u2212"
L = C.CHANNEL_LABELS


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
