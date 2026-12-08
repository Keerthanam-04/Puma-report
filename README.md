# PUMA GED Buyer Experience Report Builder

Streamlit app: upload the month's four exports, get the 23-slide PUMA GED Buyer Experience Report (PPTX) with
month-on-month comparison. Slides are built on the Claude-made November deck (`templates/puma_master.pptx`) and
placed at its exact coordinates, so every month looks the same.

## Repo layout (keep exactly)
```
app.py   build_cli.py   requirements.txt   packages.txt   README.md   .gitignore
.streamlit/config.toml
templates/puma_master.pptx          <- master design (theme, background, footer, page number)
baselines/2026-10.json  2026-11.json <- last month's numbers for MoM
puma_report/  __init__.py config.py parsing.py metrics.py baseline.py narrative.py charts.py deck.py
tests/        test_parsing.py test_deck.py
```

## Run
```bash
pip install -r requirements.txt
streamlit run app.py
```
Streamlit Cloud: main file `app.py`; `packages.txt` installs the Carlito font (Calibri look-alike for charts).

## Monthly workflow
1. Upload: marketplace workbook `.xlsx`, `Conversations.csv`, top-5-by-issue `.csv`, top-10-products `.xlsx`.
2. Baseline defaults to the newest `baselines/YYYY-MM.json` (Oct 2026 is included).
3. **Analyse files** -> read the warnings -> edit the 3 recommendations -> **Build PowerPoint**.
4. Download the deck **and** the snapshot JSON. Commit the JSON to `baselines/` so next month compares against it.

## Rules built in
- Channels: Shopee PH/MY/SG, Lazada PH/MY/SG, TikTok MY only. Other rows (e.g. TikTok SG) are excluded.
- FX rates are fixed in `puma_report/config.py` (`DEFAULT_FX`), not shown in the app.
- Response time: channel = mean of daily values; overall = conversation-weighted. Platform CSAT: conversation-weighted.
- AI CSAT: `CSAT_PROXY` if present, else derived from resolved % and positive %.
- Stock / restock / gifting: keyword match (`STOCK_REGEX`, `RESTOCK_REGEX`, `GIFT_REGEX` in `config.py`); indicative, keep fixed month to month.
- Long names are shortened and text is trimmed so nothing overflows a slide.

CLI: `python build_cli.py MP.xlsx Conversations.csv top5.csv top10.xlsx baselines/2026-10.json out.pptx`
