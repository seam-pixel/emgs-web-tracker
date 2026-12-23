"""Page 1: Quick Check (Temporary list upload/paste)."""
import pandas as pd
import streamlit as st

from core import (
    BASIC, COLS, clean, detect, fail, parse_grid,
    read_file, run_checks, show_kpis, show_results,
)


def add_quick(new):
    S = st.session_state
    before = len(S.quick)
    both = clean(pd.concat([S.quick, clean(new)], ignore_index=True))
    S.quick = both[(both["Passport No"] == "") | ~both["Passport No"].duplicated()].reset_index(drop=True)
    added = len(S.quick) - before
    st.toast(f"Added {added} students. Skipped {len(clean(new)) - added} duplicates.")


def page_quick():
    S = st.session_state
    st.title("Quick check")
    st.caption("Temporary list. It is cleared when you close or refresh this tab.")
    st.subheader("1. Add students")
    up, paste = st.tabs(["Upload file", "Paste list"])
    with up:
        file = st.file_uploader("Excel or CSV with Name, Passport No and Nationality columns", type=["xlsx", "csv"])
        if file:
            try:
                tabs = read_file(file.getvalue(), file.name)
                tab = st.selectbox("Tab", list(tabs))
                if st.button("Add students from file"):
                    add_quick(parse_grid(tabs[tab])[0])
            except Exception as e:
                fail("Could not read this file.", e)
    with paste:
        with st.form("paste", clear_on_submit=False):
            raw = st.text_area("One student per line: Name, Passport, Nationality, Visa Expiry (optional)",
                               placeholder="SHU YE, EP8288274, China, 31/12/2027")
            if st.form_submit_button("Add pasted students"):
                rows, bad = [], []
                for number, line in enumerate(raw.splitlines(), 1):
                    if not line.strip():
                        continue
                    parts = [p.strip() for p in line.split("\t" if "\t" in line else ",")]
                    if detect(parts[0]) == "Student Name":
                        continue
                    if len(parts) >= 3 and all(parts[:3]):
                        rows.append(dict(zip(BASIC, parts[:4])))
                    else:
                        bad.append(str(number))
                if rows:
                    add_quick(pd.DataFrame(rows))
                if bad:
                    st.error(f"Skipped incomplete lines: {', '.join(bad)}. Each needs name, passport and nationality.")
    if S.quick.empty:
        st.info("Upload a file or paste a list to begin.")
        return
    st.subheader("2. Run check")
    a, b = st.columns([4, 1])
    if b.button("Clear list", width="stretch"):
        S.quick = clean(pd.DataFrame(columns=COLS))
        st.rerun()
    if a.button("Check EMGS Status", type="primary", width="stretch"):
        run_checks(S.quick)
    st.subheader("3. Review and export")
    show_kpis(S.quick)
    show_results(S.quick, "quick")
