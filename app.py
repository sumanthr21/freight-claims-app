"""Freight Claims EOD -> master. Streamlit app."""
from __future__ import annotations

import io
from datetime import date

import pandas as pd
import streamlit as st

import config
import freight
from github_store import GitHubRepo
from master_writer import append_claims

st.set_page_config(page_title="Freight Claims EOD → Master", page_icon="🚚", layout="wide")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def secret(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:           # no secrets file (local run)
        return default


# ---------- password gate ----------
pw = secret("APP_PASSWORD")
if pw and st.session_state.get("ok") is not True:
    st.title("🚚 Freight Claims EOD → Master")
    if st.text_input("Team password", type="password") == pw:
        st.session_state["ok"] = True
        st.rerun()
    st.stop()

# ---------- GitHub (optional) ----------
repo = None
if secret("GITHUB_TOKEN") and secret("GITHUB_REPO"):
    repo = GitHubRepo(secret("GITHUB_TOKEN"), secret("GITHUB_REPO"), secret("GITHUB_BRANCH", "main"))

st.title("🚚 Freight Claims EOD → Master")
st.caption("Rows go to the **Freight Claims** tab; Daily / Weekly / Month tabs recalculate from it when the file is opened.")

# ---------- 1. master ----------
st.subheader("1 · Master report")
master = None
if repo:
    if st.button("🔄 Reload master from GitHub") or "master" not in st.session_state:
        with st.spinner("Downloading master from GitHub..."):
            st.session_state["master"] = repo.get(config.MASTER_PATH)
    master = st.session_state["master"]
    st.success(f"Using `{config.MASTER_PATH}` from GitHub")
else:
    up = st.file_uploader("Upload the master workbook (GitHub is not configured)", type=["xlsx"])
    master = up.getvalue() if up else None

# ---------- 2. EOD files ----------
st.subheader("2 · Agents' EOD files")
files = st.file_uploader(f"Drop the EOD files ({', '.join(config.AGENTS)})", type=["xlsx"], accept_multiple_files=True)

if master and files:
    blobs = [(f.name, f.getvalue()) for f in files]
    mk = lambda: [(n, io.BytesIO(b)) for n, b in blobs]
    probe = [r for n, f in mk() for r in freight.parse_file(f, n)[0]]
    c1, c2 = st.columns(2)
    report_date = c1.date_input("Report date", value=freight.modal_date(probe) or date.today())
    fix = c2.checkbox("Correct rows whose date differs from the report date (typos in agent files)", value=True)

    rep = freight.build_report(mk(), master, report_date=report_date, fix_dates=fix)
    m = st.columns(4)
    m[0].metric("New rows", len(rep.new_rows))
    m[1].metric("Already in master (skipped)", len(rep.duplicates))
    m[2].metric("Agents in this batch", len({r.agent for r in rep.new_rows + rep.duplicates}))
    m[3].metric("Errors", len(rep.errors))
    for e in rep.errors: st.error(e)
    for w in rep.warnings: st.warning(w)
    present = {r.agent for r in rep.new_rows + rep.duplicates}
    missing = [a for a in config.AGENTS if a not in present]
    if missing:
        st.info("No rows received from: " + ", ".join(missing))

    if rep.new_rows:
        df = pd.DataFrame([{"Date": r.date, "Week": r.week_label, "Agent": r.agent, "Tracking": r.tracking,
                            "PO / WT": r.po, "Status": r.status, "File": r.source} for r in rep.new_rows])
        st.markdown("**New rows per agent / status**")
        st.dataframe(df.pivot_table(index="Agent", columns="Status", values="Tracking", aggfunc="count",
                                    fill_value=0, margins=True, margins_name="Total"), use_container_width=True)
        st.dataframe(df, use_container_width=True, hide_index=True)
    if rep.duplicates:
        with st.expander(f"{len(rep.duplicates)} rows already in master (skipped)"):
            st.dataframe(pd.DataFrame([{"Date": r.date, "Agent": r.agent, "Tracking": r.tracking, "Status": r.status,
                                        "File": r.source} for r in rep.duplicates]), hide_index=True)

    # ---------- 3. update ----------
    st.subheader("3 · Update")
    if rep.errors:
        st.info("Fix the errors in the agent file(s) and upload again - nothing is written while errors exist.")
    if st.button("✅ Update master", type="primary", disabled=not rep.new_rows or bool(rep.errors)):
        stamp = date.today().isoformat()
        with st.spinner("Updating master..."):
            new = append_claims(master, rep.new_rows)
            st.session_state["new_master"] = new
            if repo:
                repo.put(config.MASTER_PATH, new, f"Freight claims EOD {stamp} (+{len(rep.new_rows)} rows)")
                for n, b in blobs:
                    repo.put(f"{config.PROCESSED_DIR}/{stamp}/{n}", b, f"Archive {n}")
                st.session_state["master"] = new
        st.success(f"Added {len(rep.new_rows)} rows" + (" and committed to GitHub." if repo else "."))

if st.session_state.get("new_master"):
    st.download_button("⬇️ Download updated master", st.session_state["new_master"],
                       file_name=f"Freight_Claims_{date.today():%d-%b-%Y}.xlsx", mime=XLSX)
