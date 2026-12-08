"""PUMA GED Buyer Experience Report generator.  Run:  streamlit run app.py"""
import json
from pathlib import Path

import streamlit as st

from puma_report import config as C
from puma_report.baseline import carry_forward, load_snapshot_json, snapshot_from_pptx
from puma_report.deck import Deck
from puma_report.metrics import compute_snapshot, snapshot_to_json
from puma_report.narrative import Story, money

st.set_page_config(page_title="PUMA GED Report Builder", page_icon=":bar_chart:", layout="wide")
ROOT = Path(__file__).parent


def saved_baselines():
    """Snapshot JSONs named YYYY-MM.json, in baselines/ (preferred) or the repo root."""
    found = {}
    for folder in (ROOT, ROOT / "baselines"):
        for p in folder.glob("20??-??.json"):
            found[p.stem] = p
    return [found[k] for k in sorted(found)]

st.title("PUMA GED Buyer Experience Report")
st.caption("Upload this month's four files, pick last month's baseline, review, and download the PowerPoint.")

# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("Previous month (for MoM)")
    saved = saved_baselines()
    modes = ["Saved baseline in repo"] if saved else []
    modes += ["Snapshot JSON (saved by this app)", "Previous month's 4 raw files", "Previous month's PPTX (partial)", "No comparison"]
    mode = st.radio("Baseline source", modes, label_visibility="collapsed")
    prev_files = {}
    if mode == "Previous month's PPTX (partial)":
        prev_files["pptx"] = st.file_uploader("Previous month deck (.pptx)", type=["pptx"])
        st.caption("A deck only holds text and tables, so per-channel volumes, response times, CSAT and "
                   "revenue for last month cannot be read from it. Use the JSON or raw files for full MoM.")
    elif mode == "Snapshot JSON (saved by this app)":
        prev_files["json"] = st.file_uploader("Snapshot JSON", type=["json"])
    elif mode == "Previous month's 4 raw files":
        prev_files["mp"] = st.file_uploader("Prev: marketplace workbook", type=["xlsx"], key="p1")
        prev_files["conv"] = st.file_uploader("Prev: Conversations.csv", type=["csv"], key="p2")
        prev_files["t5"] = st.file_uploader("Prev: top-5 by issue .csv", type=["csv"], key="p3")
        prev_files["t10"] = st.file_uploader("Prev: top-10 products .xlsx", type=["xlsx"], key="p4")
    elif mode == "Saved baseline in repo":
        prev_files["saved"] = st.selectbox("Baseline", saved, index=len(saved) - 1, format_func=lambda p: p.stem)


# ------------------------------------------------------------------ uploads
c1, c2, c3, c4 = st.columns(4)
f_mp = c1.file_uploader("1. Marketplace workbook (.xlsx)", type=["xlsx"], help="Sheets: Shopee, Lazada, TikTok, CSAT& GR")
f_conv = c2.file_uploader("2. Conversations (.csv)", type=["csv"])
f_t5 = c3.file_uploader("3. Top 5 products by issue (.csv)", type=["csv"])
f_t10 = c4.file_uploader("4. Top 10 products, all channels (.xlsx)", type=["xlsx"])

ready = all([f_mp, f_conv, f_t5, f_t10])
if st.button("Analyse files", type="primary", disabled=not ready):
    try:
        with st.spinner("Reading this month's files..."):
            cur = compute_snapshot(f_mp, f_conv, f_t5, f_t10, C.DEFAULT_FX)
        prev, prev_msg = None, None
        with st.spinner("Loading previous month..."):
            if mode == "Previous month's PPTX (partial)" and prev_files.get("pptx"):
                prev = snapshot_from_pptx(prev_files["pptx"])
            elif mode == "Snapshot JSON (saved by this app)" and prev_files.get("json"):
                prev = load_snapshot_json(prev_files["json"])
            elif mode == "Previous month's 4 raw files" and all(prev_files.get(k) for k in ("mp", "conv", "t5", "t10")):
                prev = compute_snapshot(prev_files["mp"], prev_files["conv"], prev_files["t5"], prev_files["t10"], C.DEFAULT_FX)
            elif mode == "Saved baseline in repo" and prev_files.get("saved"):
                prev = load_snapshot_json(Path(prev_files["saved"]).read_text())
        if prev and prev["month"] >= cur["month"]:
            st.error(f"The baseline is {prev['label']}, which is not before {cur['label']}. Check the files.")
            prev = None
        carry_forward(cur, prev)
        st.session_state.update(cur=cur, prev=prev, recs=Story(cur, prev).recommendations(), built=None)
    except Exception as e:  # show a readable message instead of a stack trace
        st.error(f"Could not process the files: {e}")
        st.session_state.pop("cur", None)

if not ready:
    st.info("Upload all four files to continue.")

# ------------------------------------------------------------------ review + build
if "cur" in st.session_state:
    cur, prev = st.session_state["cur"], st.session_state["prev"]
    story = Story(cur, prev)
    st.subheader(f"{cur['label']}" + (f"  vs  {prev['label']}" if prev else "  (no comparison)"))
    if not prev:
        st.warning("No previous-month baseline loaded: the deck will show this month only (no MoM, no Oct bars).")
    elif not prev.get("complete", True):
        st.warning("Baseline is partial: " + "; ".join(prev.get("missing", [])) +
                   ". Those comparisons will be blank. Use the saved baseline, a snapshot JSON, or last month's raw files for full MoM.")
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
        import pandas as pd
        rows = []
        for l in C.CHANNEL_LABELS:
            d = cur["channels"].get(l, {})
            rows.append({"Channel": l, "Conversations": d.get("conversations"), "Response rate %": d.get("response_rate"),
                         "Avg RT (min)": d.get("avg_rt_min"), "CSAT %": d.get("csat"), "Guided revenue (USD)": d.get("revenue_usd")})
        st.dataframe(pd.DataFrame(rows).round(2), hide_index=True, use_container_width=True)

    st.markdown("#### Recommendations (draft - edit before building)")
    recs = st.session_state["recs"]
    for i, r in enumerate(recs):
        a, b = st.columns([3, 1])
        r["title"] = a.text_input(f"Title {i + 1}", r["title"], key=f"t{i}")
        r["tag"] = b.selectbox(f"Tag {i + 1}", ["QUICK WIN", "FOCUS AREA", "OPPORTUNITY"],
                               index=["QUICK WIN", "FOCUS AREA", "OPPORTUNITY"].index(r["tag"]), key=f"g{i}")
        r["body"] = st.text_area(f"Text {i + 1}", r["body"], key=f"b{i}", height=90, max_chars=420)

    if st.button("Build PowerPoint", type="primary"):
        import io
        with st.spinner("Building 23 slides..."):
            buf = io.BytesIO()
            Deck(story, recs).build().save(buf)
            st.session_state["built"] = buf.getvalue()
    if st.session_state.get("built"):
        slug = cur["label"].replace(" ", "_")
        d1, d2 = st.columns(2)
        d1.download_button("Download report (.pptx)", st.session_state["built"],
                           file_name=f"PUMA_GED_Buyer_Experience_Report_{slug}.pptx",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary")
        d2.download_button("Download snapshot (.json) for next month", snapshot_to_json(cur),
                           file_name=f"snapshot_{cur['month']}.json", mime="application/json")
        st.success("Done. Keep the snapshot JSON: upload it next month as the baseline for a full month-on-month comparison.")
