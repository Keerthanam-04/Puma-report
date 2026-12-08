"""Command-line build (same engine as the Streamlit app).  python build_cli.py MP.xlsx Conversations.csv top5.csv top10.xlsx [baseline.json|prev.pptx] out.pptx"""
import sys, json
from puma_report.metrics import compute_snapshot, snapshot_to_json
from puma_report.baseline import carry_forward, load_snapshot_json, snapshot_from_pptx
from puma_report.narrative import Story
from puma_report.deck import Deck

mp, conv, t5, t10, base, out = sys.argv[1:7]
cur = compute_snapshot(mp, conv, t5, t10)
prev = snapshot_from_pptx(base) if base.endswith(".pptx") else load_snapshot_json(open(base))
carry_forward(cur, prev)
Deck(Story(cur, prev)).build().save(out)
open(out.replace(".pptx", "_snapshot.json"), "w").write(snapshot_to_json(cur))
print("saved", out)
