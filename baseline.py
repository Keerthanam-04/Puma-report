"""Previous-month baseline.

Three ways to get one (best first):
  1. a snapshot JSON saved by this app last month  -> everything is available
  2. last month's four raw files                    -> everything is available
  3. last month's PPTX                              -> only what is readable from slide text/tables
     (charts in the deck are pictures, so per-channel volumes, response times, CSAT and revenue
      cannot be recovered from a deck)
"""
import json
import re

from pptx import Presentation

from . import config as C
from .metrics import MONTH_NAMES, month_label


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
