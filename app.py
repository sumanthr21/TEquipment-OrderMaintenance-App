"""TEquipment OS Order Maintenance report updater - Streamlit app.

Daily use: upload the latest master report + today's EOD file(s) -> download the updated master.
"""
import datetime as dt
import hashlib

import pandas as pd
import streamlit as st

import config
import om_updater as O

st.set_page_config(page_title="TEquipment Order Maintenance report", page_icon="📋", layout="wide")


def password_ok() -> bool:
    """Optional password: add APP_PASSWORD to the app's Secrets to switch it on."""
    try:
        secret = st.secrets.get("APP_PASSWORD")
    except Exception:  # noqa: BLE001  (no secrets file locally)
        secret = None
    if not secret or st.session_state.get("authed"):
        return True
    pw = st.text_input("Password", type="password")
    if pw and pw == secret:
        st.session_state["authed"] = True
        st.rerun()
    elif pw:
        st.error("Wrong password.")
    return False


@st.cache_data(show_spinner=False)
def master_rows_on(master: bytes, serial: int) -> int:
    O.check_master(master)
    return O.rows_already_present(master, O.serial_to_date(serial))


@st.cache_data(show_spinner=False)
def dashboard_statuses(master: bytes, serial: int):
    return O.load_dashboard_statuses(master, O.serial_to_date(serial))


@st.cache_data(show_spinner=False)
def parse(data: bytes, name: str, agent):
    return O.parse_eod(data, name, agent)


st.title("📋 TEquipment OS - Order Maintenance report")
st.caption("Upload the latest master report and today's EOD file(s). The app adds the rows to the master and gives "
           "you the updated workbook - charts, formulas and formatting untouched.")
if not password_ok():
    st.stop()

st.subheader("1. Master report")
master_file = st.file_uploader("Latest 'TEquipment -OS- Order Maintenance' workbook (.xlsx)", type=["xlsx"], key="master")
st.subheader("2. EOD file(s)")
eod_files = st.file_uploader("EOD workbook - one per person (usually one)", type=["xlsx"],
                             accept_multiple_files=True, key="eods")

if not master_file or not eod_files:
    st.info("Upload the master report and at least one EOD file to continue.")
    st.stop()

# who sent each EOD? guessed from the file name (KC.xlsx -> Kaycelyn Ruidera), can be changed
results = []
for i, f in enumerate(eod_files):
    guess = O.agent_from_filename(f.name)
    options = config.AGENTS if guess in config.AGENTS or guess is None else config.AGENTS + [guess]
    idx = options.index(guess) if guess in options else None
    who = st.selectbox(f"Who sent **{f.name}**?", options, index=idx, key=f"who{i}",
                       placeholder="Choose the person")
    results.append(parse(f.getvalue(), f.name, who))

summary = pd.DataFrame([{
    "File": r.filename, "Agent": r.agent, "Rows to add": len(r.rows),
    "Status": "❌ error" if r.errors else ("⚠️ check" if r.warnings else "✅ ok"),
} for r in results])
st.dataframe(summary, hide_index=True, use_container_width=True)
for r in results:
    for e in r.errors:
        st.error(f"**{r.filename}**: {e}")
    for w in r.warnings:
        st.warning(f"**{r.filename}**: {w}")
good = [r for r in results if not r.errors]
if not good or any(not r.agent for r in good):
    st.stop()
rows = [x for r in good for x in r.rows]

st.subheader("3. Report date")
report_date = st.date_input("Date to report", value=O.modal_date(good) or dt.date.today(), format="MM/DD/YYYY")
st.caption(f"Week label will be **{O.week_label(report_date)}**. Rows are booked under task "
           f"**{config.DEFAULT_TASK}**.")

try:
    already = master_rows_on(master_file.getvalue(), O.to_serial(report_date))
except ValueError as e:
    st.error(str(e))
    st.stop()
allow = True
if already:
    st.error(f"The master already has **{already} rows** dated {report_date:%d-%b-%Y}. "
             "Adding the EOD again would double-count them.")
    allow = st.checkbox("I understand - add them anyway")

# Make every STATUS match a dashboard label (e.g. "Skipped" -> "Skipped - CSD") so the dashboard counts it
canon = dashboard_statuses(master_file.getvalue(), O.to_serial(report_date))
rows, changes, unknown = O.normalize_statuses(rows, canon)
if changes:
    st.info("Status names matched to the dashboard:\n\n" + "\n".join(
        f"- \u201c{a}\u201d \u2192 **{b}** ({n} row{'s' if n != 1 else ''}, {how})" for a, b, how, n in changes))
for t, n in unknown:
    st.warning(f"Status \u201c{t}\u201d ({n} row{'s' if n != 1 else ''}) is not on the dashboard, so it will not be "
               "counted there. Check the spelling in the EOD, or add the status to the dashboard.")

st.subheader("4. Preview of rows to add")
cols = ["Date", "Agent", "Task", "TEQ PO#", "TE SO#", "STATUS", "Comments"]
df = pd.DataFrame([{c: r.get(c) for c in cols} for r in rows])
df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date
df["Comments"] = df["Comments"].map(
    lambda v: "" if v is None else (v.date() if isinstance(v, dt.datetime) else v)).astype(str)
st.markdown("**Rows by status**")
st.dataframe(df.pivot_table(index="STATUS", columns="Agent", values="TEQ PO#", aggfunc="count", fill_value=0,
                            margins=True, margins_name="Total"), use_container_width=True)
with st.expander(f"Show all {len(df)} rows"):
    st.dataframe(df, hide_index=True, use_container_width=True)

st.subheader("5. Update the report")
key = hashlib.md5(master_file.getvalue()[:4096] + b"".join(f.getvalue() for f in eod_files)
                  + str(report_date).encode() + ",".join(r.agent for r in good).encode()).hexdigest()
if st.button("Update report", type="primary", disabled=not allow):
    with st.spinner("Updating the workbook (about 15 seconds)..."):
        try:
            out = O.append_rows(master_file.getvalue(), rows, report_date)
            st.session_state["result"] = (key, out, O.output_filename(master_file.name, report_date))
        except ValueError as e:
            st.session_state.pop("result", None)
            st.error(str(e))

res = st.session_state.get("result")
if res and res[0] == key:
    _, out, fname = res
    st.success(f"Added {out.rows_added} rows (sheet rows {out.first_row}-{out.last_row}) and set the report date "
               f"on '{out.month_sheet}' to {out.report_date:%d-%b-%Y}.")
    st.download_button("⬇️ Download updated report", data=out.data, file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Open it in Excel: formulas recalculate and pivot tables refresh automatically on opening. "
               "The 'Daily' table at the top of the month sheet shows the person named in cell B5 - change B5 "
               "to see the other person's day. Viewers that do not recalculate (some previewers) may show "
               "yesterday's totals.")
