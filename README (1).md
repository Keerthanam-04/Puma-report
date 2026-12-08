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
1. Drop **5 files** into the single upload box, in any order: this month's marketplace `.xlsx`, `Conversations.csv`,
   top-5 `.csv`, top-10 `.xlsx`, **plus last month's report deck** (`.pptx`) made by this app.
   The app recognises each file and shows a checklist.
2. Click **Analyse files**, edit the 3 recommendations if needed, **Build PowerPoint**, download the deck.
3. Keep that deck. Every deck the app builds stores its full numbers inside the file (hidden), so next month it is the
   only extra file you need for the month-on-month comparison. Editing and re-saving it in PowerPoint is fine;
   converting it through Google Slides removes the hidden data.

One-off: a deck made before this version has no stored numbers. The first time, pick
"Previous month's 4 raw files" in the sidebar and upload last month's raw files there instead.

Uploaded files are kept while you switch the baseline option in the sidebar (shown as "✅ Kept: file name").
Use the ✖ next to a file, or **Clear all uploaded files**, to remove them.
Refreshing the browser page or the app going to sleep still starts a fresh session, so re-upload after that.

Settings (FX rates, keyword lists, colours) are in the CONFIG section at the top of `app.py`.
