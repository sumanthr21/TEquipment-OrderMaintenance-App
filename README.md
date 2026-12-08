# TEquipment OS - Order Maintenance report updater

Upload the latest master report + the EOD file (one person, sometimes two), click **Update report**,
download the updated master. No more copy-paste by MIS.

## Daily routine
1. Open the app (your Streamlit link).
2. Upload yesterday's master `TEquipment -OS- Order Maintenance <date>.xlsx` and today's EOD file(s), e.g. `KC.xlsx`.
3. Confirm who sent each EOD (it is guessed from the file name), check the preview, click **Update report**.
4. Download the file and send it to the Manager.

If two people send an EOD, upload both files at once - each gets its own "Who sent this?" box.
The app refuses to double-add a day: if the master already has rows for that date it warns you.

## What the app changes in the master
* Appends one row per EOD line to the bottom of the **Data** sheet:
  Year, Month, Date, Week, Agent, Task, TEQ PO#, TE SO#, STATUS, Comments.
  The EOD has no Agent or Task column, so Agent = the person chosen and Task = `TEQ Past Due` (`config.py`).
  The "Comment" column holds delivery dates or notes; dates stay dates.
* Sets the report date in **B4** of the month sheet (e.g. `Dec'26`).
* Nothing else is touched - all charts, pivots and formulas stay exactly as they were. Excel recalculates every
  summary and refreshes the pivot tables when the file is opened.
* The "Daily" table at the top of each month sheet shows the person named in **B5**. Change B5 to see the other
  person's day (the Daily and Weekly sheets already have a column group per person).

## Status names are matched to the dashboard
The dashboard counts each status by its label (Picked, Ordered, Skipped - CSD, Buyer Replies ...). If someone types
a different wording, e.g. "Skipped" or "Buyer reply", the app rewrites it to the dashboard label and tells you in a
blue note (step 4). Upper/lower case and spaces never matter. A status that matches nothing still gets added, but
the app warns you because the dashboard will not count it. The labels are read from the month sheet itself, so a new
dashboard status is picked up automatically; to teach another wording add it to `STATUS_ALIASES` in `config.py`.

## One-time setup
### 1. Put the code on GitHub (private repository)
```bash
cd tequipment-order-maintenance-report-automation
git init
git add .
git commit -m "TEquipment Order Maintenance report updater"
git branch -M main
git remote add origin https://github.com/<your-account>/tequipment-order-maintenance-report.git
git push -u origin main
```
(Create the empty **private** repo on github.com first. `.gitignore` keeps every `.xlsx` out of Git.)

### 2. Deploy on Streamlit Community Cloud
1. Go to share.streamlit.io and sign in with GitHub.
2. **Create app** -> pick the repo, branch `main`, main file `app.py` -> **Deploy**.
3. App **Settings -> Secrets**: add `APP_PASSWORD = "choose-a-password"` (the app then asks for it).
4. App **Settings -> Sharing**: restrict viewing to your team's e-mail addresses.

Use a separate repo and a separate Streamlit app for each team - the apps share file names and must not be mixed.

### Run locally instead (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## When something changes
| Situation | What to do |
|---|---|
| New month | In the master, copy last month's sheet, rename it (e.g. `Jan'27`), and update the month label on `Weekly` (B1) and the first date on `Daily` (B4). The app tells you if the month sheet is missing. |
| New or different person | Add the name to `AGENTS` and a file-name word to `AGENT_ALIASES` in `config.py`. The name must match the Daily sheet headers. |
| EOD file name has no recognisable name | Just pick the person in the dropdown. |

## Good to know
* Keep using the **latest** master each day - the app adds to whatever you upload.
* New rows are stored as inline text (Excel converts them the next time you save). The autofilter range and
  highlight colours in the Data sheet only cover rows that existed before; the summaries do not depend on them.
* Customer data never goes to GitHub; files are processed in memory only.

## Tested against your real files
The 104 rows of the 4-Dec EOD were rebuilt on top of a copy of the master with the 4-Dec rows removed: the result
matched your real master row for row (0 differences). After a full recalculation the Dec'26, Daily and Weekly
sheets show exactly the same numbers as your file. The "2024 - 2026" sheet is a pivot table that Excel refreshes on
opening (I could only check that the pivot's source range includes the new rows).
Unit tests: `python -m pytest tests`.
