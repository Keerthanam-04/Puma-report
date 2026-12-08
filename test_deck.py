"""Smoke test: build the deck from the saved snapshots and check structure and bounds."""
import json
from pathlib import Path

from puma_report.deck import Deck
from puma_report.narrative import Story

ROOT = Path(__file__).resolve().parent.parent


def _build(prev=True):
    cur = json.loads((ROOT / "baselines" / "2026-11.json").read_text())
    old = json.loads((ROOT / "baselines" / "2026-10.json").read_text()) if prev else None
    return Deck(Story(cur, old)).build()


def test_23_slides_with_baseline():
    assert len(_build().slides) == 23


def test_23_slides_without_baseline():
    assert len(_build(prev=False).slides) == 23


def test_nothing_outside_the_slide():
    for i, slide in enumerate(_build().slides, 1):
        for sh in slide.shapes:
            right = (sh.left + sh.width) / 914400
            bottom = sh.top / 914400 + (sum(r.height for r in sh.table.rows) / 914400 if sh.has_table else sh.height / 914400)
            assert right <= 10.01 and bottom <= 5.64, f"slide {i}: {sh.name} leaves the slide"


def test_only_the_seven_reporting_channels():
    cur = json.loads((ROOT / "baselines" / "2026-11.json").read_text())
    assert sorted(cur["channels"]) == ["Lazada MY", "Lazada PH", "Lazada SG", "Shopee MY", "Shopee PH", "Shopee SG", "TikTok MY"]
