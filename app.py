"""Call centre EOD -> master. Streamlit app."""
from __future__ import annotations

import io
from datetime import date

import pandas as pd
import streamlit as st

import callcentre
import config
from github_store import GitHubRepo
from master_writer import append_callcentre

st.set_page_config(page_title="Call Centre EOD → Master", page_icon="📞", layout="wide")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def secret(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:           # no secrets file (local run)
        return default


# ---------- password gate ----------
pw = secret("APP_PASSWORD")
if pw and st.session_state.get("ok") is not True:
    st.title("📞 Call Centre EOD → Master")
    if st.text_input("Team password", type="password") == pw:
        st.session_state["ok"] = True
        st.rerun()
    st.stop()

# ---------- GitHub (optional). Use a separate DATA repo: the master is ~20 MB per daily update ----------
repo = None
data_repo = secret("GITHUB_DATA_REPO") or secret("GITHUB_REPO")
if secret("GITHUB_TOKEN") and data_repo:
    repo = GitHubRepo(secret("GITHUB_TOKEN"), data_repo, secret("GITHUB_BRANCH", "main"))


@st.cache_data(show_spinner="Reading the last rows of the master...", max_entries=2)
def cached_keys(master_bytes: bytes):
    return callcentre.recent_keys(master_bytes)


st.title("📞 Call Centre EOD → Master")
st.caption("Rows go to the **Call centre** tab; Daily / Weekly / Month tabs recalculate from it when the file is opened.")

# ---------- 1. master ----------
st.subheader("1 · Master report")
master = None
if repo:
    if st.button("🔄 Reload master from GitHub") or "master" not in st.session_state:
        with st.spinner("Downloading master from GitHub (about 20 MB)..."):
            st.session_state["master"] = repo.get(config.MASTER_PATH)
    master = st.session_state["master"]
    st.success(f"Using `{config.MASTER_PATH}` from GitHub ({len(master)/1e6:.1f} MB)")
else:
    up = st.file_uploader("Upload the master workbook (GitHub is not configured)", type=["xlsx"])
    master = up.getvalue() if up else None

# ---------- 2. EOD files ----------
st.subheader("2 · EOD files")
files = st.file_uploader("Drop the EOD file(s): one combined file, or one per agent "
                         f"({', '.join(config.AGENTS)})", type=["xlsx"], accept_multiple_files=True)

if master and files:
    blobs = [(f.name, f.getvalue()) for f in files]
    mk = lambda: [(n, io.BytesIO(b)) for n, b in blobs]
    probe = [r for n, f in mk() for r in callcentre.parse_file(f, n)[0]]
    c1, c2 = st.columns(2)
    report_date = c1.date_input("Report date", value=callcentre.modal_date(probe) or date.today())
    fix = c2.checkbox("Correct rows whose date differs from the report date (typos in agent files)", value=True)

    rep = callcentre.build_report(mk(), master, report_date=report_date, fix_dates=fix, keys_loader=cached_keys)
    m = st.columns(4)
    m[0].metric("New rows", len(rep.new_rows))
    m[1].metric("Already in master (skipped)", len(rep.duplicates))
    m[2].metric("Agents in this batch", len({r.name for r in rep.new_rows + rep.duplicates}))
    m[3].metric("Errors", len(rep.errors))
    for e in rep.errors: st.error(e)
    for w in rep.warnings: st.warning(w)
    present = {r.name for r in rep.new_rows + rep.duplicates}
    missing = [a for a in config.AGENTS if a not in present]
    if missing:
        st.info("No rows received from: " + ", ".join(missing))

    if rep.new_rows:
        df = pd.DataFrame([{"Date": r.date, "Week": r.week_label, "Name": r.name, "Link": r.link,
                            "Email Type": r.email_type, "Query Type": r.query_type, "Type": r.type_,
                            "Comments": r.comments, "Status": r.status, "Flag": r.flag,
                            "Customer": r.customer, "Sales Order": r.so, "File": r.source} for r in rep.new_rows])
        st.markdown("**New rows per agent / query type**")
        st.dataframe(df.pivot_table(index="Name", columns="Query Type", values="Link", aggfunc="count",
                                    fill_value=0, margins=True, margins_name="Total"), use_container_width=True)
        with st.expander(f"Show all {len(df)} new rows"):
            st.dataframe(df, use_container_width=True, hide_index=True)
    if rep.duplicates:
        with st.expander(f"{len(rep.duplicates)} rows already in master (skipped)"):
            st.dataframe(pd.DataFrame([{"Date": r.date, "Name": r.name, "Link": r.link, "Type": r.type_,
                                        "File": r.source} for r in rep.duplicates]), hide_index=True)

    # ---------- 3. update ----------
    st.subheader("3 · Update")
    if rep.errors:
        st.info("Fix the errors in the agent file(s) and upload again - nothing is written while errors exist.")
    if st.button("✅ Update master", type="primary", disabled=not rep.new_rows or bool(rep.errors)):
        stamp = date.today().isoformat()
        with st.spinner("Updating master (this takes a few seconds)..."):
            new = append_callcentre(master, rep.new_rows)
            st.session_state["new_master"] = new
            if repo:
                repo.put(config.MASTER_PATH, new, f"Call centre EOD {stamp} (+{len(rep.new_rows)} rows)")
                for n, b in blobs:
                    repo.put(f"{config.PROCESSED_DIR}/{stamp}/{n}", b, f"Archive {n}")
                st.session_state["master"] = new
        st.success(f"Added {len(rep.new_rows)} rows" + (" and committed to GitHub." if repo else "."))

if st.session_state.get("new_master"):
    st.download_button("⬇️ Download updated master", st.session_state["new_master"],
                       file_name=f"Call_Centre_Report_{date.today():%d-%b-%Y}.xlsx", mime=XLSX)
