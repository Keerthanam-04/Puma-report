"""Builds the 23-slide PPTX on top of the Claude-built master (templates/puma_master.pptx).

The template supplies the theme, navy background, footer and slide-number layout; every shape below is
placed at the coordinates measured from the reference November deck (10 x 5.625 in)."""
import copy
import io
import re
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from . import charts as ch
from . import config as C
from .narrative import _s, colour, money, n, pct, pp

L = C.CHANNEL_LABELS
_HERE = Path(__file__).resolve().parent


def _find_template():
    for cand in (_HERE.parent / "templates" / "puma_master.pptx", _HERE / "templates" / "puma_master.pptx",
                 _HERE.parent / "puma_master.pptx", _HERE / "puma_master.pptx"):
        if cand.exists():
            return cand
    raise FileNotFoundError("puma_master.pptx not found. Put it in a 'templates' folder at the repo root.")


TEMPLATE = _find_template()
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
    def __init__(self, story, recs=None):
        self.st = story
        self.cur, self.prev = story.cur, story.prev
        self.label = story.cur["label"]
        self.m, self.pm = story.m, story.pm
        self.m3, self.pm3 = self.m[:3], self.pm[:3]
        self.yr = self.label.split()[1]
        self.recs = recs or story.recommendations()
        self.prs = Presentation(str(TEMPLATE))
        self.layouts = {l.name: l for l in self.prs.slide_masters[1].slide_layouts}
        for shp in self.layouts["CONTENT"].shapes:  # the layout footer carries the report month: refresh it
            if shp.has_text_frame and "PUMA Buyer Experience Report" in shp.text_frame.text:
                for para in shp.text_frame.paragraphs:
                    for run in para.runs:
                        run.text = MONTH_RX.sub(self.label, run.text)
        self.no = 0

    # ------------------------------------------------------------------ primitives
    def slide(self, notes=None, content=True):
        layout = self.layouts["CONTENT" if content else "BARE"]
        s = self.prs.slides.add_slide(layout)
        self.no += 1
        for shp in layout.placeholders:  # python-pptx does not copy the slide-number placeholder
            if "SLIDE_NUMBER" in str(shp.placeholder_format.type):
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
