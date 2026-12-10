# Call Centre – EOD → Master (Santha · Guru · Ashok · Indhu)

The team's EOD file(s) → upload in the Streamlit app → rows are added to the **Call centre** tab of
`TEQ - Overseas - Call Centre Report` → the Daily / Weekly / Month / Month-to-Date tabs recalculate from it
when the file is opened in Excel.

## Files
```
app.py              Streamlit app
callcentre.py       reads EOD files, cleans statuses, duplicate check (reads only the master's last rows)
master_writer.py    column layout of the Call centre sheet
xlsx_append.py      inserts rows after the last data row of the sheet XML (keeps charts, comments, validations)
common.py           week-of-month / month label helpers
github_store.py     read/write a repo through the GitHub API
process_eod_cli.py  same logic for GitHub Actions (drop files in eod/incoming/)
config.py           agents, dropdown lists, status rules  <- edit when the team or lists change
data_repo_template/ contents for the separate private DATA repo (master + weekly history squash)
```

## Setup (once)
1. **Code repo** (private): push this folder *except* `data_repo_template/`. Deploy `app.py` on share.streamlit.io.
2. **Data repo** (private, e.g. `callcentre-data`): copy `data_repo_template/` into it and add
   `master/Call_Centre_Report_Master.xlsx`. (Separate because every daily update adds ~20 MB;
   the weekly squash keeps it small.)
3. Fine-grained token → **data repo only** → *Contents: Read and write*.
4. Streamlit → Settings → Secrets → paste `.streamlit/secrets.toml.example` filled in.

## Daily use
Drop the EOD file(s) (one combined file or one per agent) → check the preview → **Update master**.
The app tells you which of the 4 agents sent nothing.

## Handled automatically
* EOD files have **no header row** – columns are read by position:
  Name | Date | Conversation Link | Email Type | Query Type | Type | Comments | Status | True/False | Customer | Sales Order.
  Files with a header row are also accepted.
* Master columns: Month, Name, Date, Week, Link, Email Type, Query Type, Type, Comments, Status, then
  **K = 1/0 flag, L = customer, M = sales order** for agents whose EOD has the True/False column (Ashok, Guru, Santha), or
  **K = customer, L = sales order** for a file without that column (how Indhu's rows look in the master).
* Status clean-up, exactly as your master shows for 8-Dec: `NRN - Advertisement NRN` → `NRN - Advertisement`,
  `Product details` → `Product Details`, and a plain `NRN` status → `NRN - Advertisement`
  (remove `STATUS_ALIASES` in `config.py` if you do not want that default). Every change is listed as a warning.
* Duplicates: a re-uploaded EOD never double-counts. Key = date + agent + link + email/query/type + comments
  (the same Front conversation legitimately appears on many rows; Status/customer are ignored because they are
  edited after the EOD arrives). Only the last 8,000 master rows are checked.
* Rows dated differently from the rest of the batch are corrected to the report date (untick to keep).
* Unknown agent, missing date/status/type = error, nothing is written. A new dropdown value = warning.
* Week = Mon–Fri week of the month; Week 1 holds the first weekday of the month. Month label like `Dec'26`.

## Still manual
New month: duplicate last month's tab and the Weekly / Daily blocks.

## Local test
```
pip install -r requirements.txt
python process_eod_cli.py --dry-run
streamlit run app.py
```
