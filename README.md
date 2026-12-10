# Freight Claims – EOD → Master (Arun J · Michael Tristan)

Agents send their EOD file → upload in the Streamlit app → rows are added to the **Freight Claims** tab of
`Hisco Freight Claims` → the Daily / Weekly / month tabs recalculate from it when the file is opened in Excel.

## Files
```
app.py              Streamlit app
freight.py          reads EOD files, normalizes status/names, duplicate check
master_writer.py    column layout of the Freight Claims sheet
xlsx_append.py      inserts rows after the last data row of the sheet XML (keeps charts, comments, validations)
common.py           week-of-month / month label helpers
github_store.py     read/write the repo through the GitHub API
process_eod_cli.py  same logic for GitHub Actions (drop files in eod/incoming/)
config.py           agents, statuses  <- edit when the team or status list changes
master/Hisco_Freight_Claims_Master.xlsx   the master workbook (small, so it lives in the same repo)
```

## Setup (once)
1. Create a **private** GitHub repo and push this folder (master included).
2. Fine-grained token → only this repo → *Contents: Read and write*.
3. share.streamlit.io → New app → this repo, main file `app.py` → Settings → Secrets → paste `.streamlit/secrets.toml.example` filled in.

## Daily use
Drop Arun's and Michael's EOD files → check the preview → **Update master**. The master is committed to GitHub
(old versions stay in history) and the EOD files are archived in `eod/processed/<date>/`.
Alternative with no app: push the files to `eod/incoming/` and the GitHub Action merges them.

## Handled automatically
* EOD columns read by header: Date, Name, Tracking Number, PO # OR WT #, Status. Anything else in the sheet
  (e.g. the dropdown list typed in Arun's column G, or Michael's helper sheets) is ignored.
* Date formulas (`=$A$2`) and blank dates/names are filled down from the row above.
* Names → master spelling (`Arun` → `Arun J`, `Michael` → `Michael Tristan`). Unknown name = error.
* Status spelling → master spelling (`Sent Email to Requestor` → `Sent email to Requester`, `filed` → `Filed` …);
  every change is listed. A brand-new status is written as typed with a warning.
* Tracking / PO are stored as numbers when they are whole numbers (as in the master), otherwise as text (`1Z…`, `P768965`).
* Task column = `Freight Claims`. Month label like `Dec'26` (`April'26`, `June'26`, `July'26` spelled out as in the master).
  Week = Mon–Fri week of the month.
* Duplicates: re-uploading an EOD never double-counts. Key = date + agent + tracking + PO + status
  (identical repeated lines on the same day are counted, so a genuinely repeated line is still added once per repeat).
* Rows dated differently from the rest of the batch are corrected to the report date (untick to keep).
* Errors (unknown agent, missing tracking/status/date) stop the update; nothing is written.
* Column J (free note such as "18 mins") is left blank.

## Still manual
New month: duplicate last month's tab and the Weekly / Daily blocks.

## Local test
```
pip install -r requirements.txt
python process_eod_cli.py --dry-run
streamlit run app.py
```
