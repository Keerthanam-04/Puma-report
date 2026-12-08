# PUMA GED Buyer Experience Report Builder (single file)

Upload the month's four files in Streamlit, review, download the 23-slide PowerPoint.

## Repo layout (only these)
```
app.py                          <- all the code (one file)
requirements.txt   packages.txt
templates/puma_master.pptx      <- master design (do not delete)
baselines/2026-10.json  2026-11.json   <- last month's numbers for MoM
.streamlit/config.toml   .gitignore   README.md
```
Delete the old `puma_report/` folder, `build_cli.py`, `tests/` and any old loose `.py` files: they are no longer used.

## Streamlit Cloud
New app -> your repo -> Branch `main` -> **Main file path: `app.py`** -> Deploy. After pushing changes: Manage app -> Reboot app.

## Monthly use
1. Upload the 4 files (marketplace `.xlsx`, `Conversations.csv`, top-5 `.csv`, top-10 `.xlsx`).
2. Baseline = Auto (latest month before the report month). Click **Analyse files**.
3. Edit the 3 recommendations if needed -> **Build PowerPoint** -> download the deck.
4. Also download the **snapshot JSON** and commit it to `baselines/` (e.g. `2026-12.json`) for next month.

Uploaded files are kept while you switch the baseline option in the sidebar (shown as "✅ Kept: file name").
Use the ✖ next to a file, or **Clear all uploaded files**, to remove them.
Refreshing the browser page or the app going to sleep still starts a fresh session, so re-upload after that.

Settings (FX rates, keyword lists, colours) are in the CONFIG section at the top of `app.py`.
