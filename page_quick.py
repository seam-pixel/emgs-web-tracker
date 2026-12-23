"""Page 1: Quick Check (Smart auto-detect paste, auto-mapping file upload & selective check)."""
import pandas as pd
import streamlit as st

from core import (
    COLS, clean, fail,
    needs_check, run_checks, show_kpis, show_results, upload_picker,
)
from page_sheets import _compute_changelog, _format_whatsapp_report, _get_urgent_df, smart_parse_line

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
    st.caption("Smart auto-detect: upload any Excel/CSV or paste columns in any order.")
    st.subheader("1. Add students")
    up, paste = st.tabs(["Upload file", "Paste list"])

    with up:
        file = st.file_uploader("Excel or CSV file", type=["xlsx", "csv"])
        if file:
            try:
                mapped = upload_picker(file, "quick_up")
                if mapped is not None:
                    add_quick(mapped)
            except Exception as e:
                fail("Could not read this file.", e)

    with paste:
        with st.form("paste", clear_on_submit=False):
            raw = st.text_area(
                "One student per line (any column order works automatically)",
                placeholder="ADEN MOHAMED ABDALAH\tP01763127\t30 Dec 2026 (5)\tSOMALIA",
                height=140,
            )
            if st.form_submit_button("Add pasted students", type="primary"):
                rows, bad = [], []
                for number, line in enumerate(raw.splitlines(), 1):
                    if not line.strip():
                        continue
                    parsed = smart_parse_line(line)
                    if parsed == "HEADER":
                        continue
                    if parsed:
                        rows.append(parsed)
                    else:
                        bad.append(str(number))
                if rows:
                    add_quick(pd.DataFrame(rows))
                if bad:
                    st.error(
                        f"Skipped incomplete lines: {', '.join(bad)}. "
                        "Make sure each line includes a Passport No and a valid Nationality."
                    )

    if S.quick.empty:
        st.info("Upload a file or paste a list to begin.")
        return

    # ---------- 2. Smart Selective Run Check ----------
    st.subheader("2. Run check")
    total_rows = len(S.quick)
    selected_idx = list(S.quick.index)

    with st.container(border=True):
        mode = st.radio(
            "Select who to check:",
            ["Pending only", "All students", "First N", "Last N", "Range (From – To)", "Specific students"],
            horizontal=True,
            key="quick_check_mode",
        )

        if mode == "Pending only":
            selected_idx = [i for i, r in S.quick.iterrows() if needs_check(r)]

        elif mode == "First N":
            n = st.number_input("How many from the top?", min_value=1, max_value=total_rows, value=min(5, total_rows), key=f"qf_{total_rows}")
            selected_idx = list(S.quick.index[:int(n)])

        elif mode == "Last N":
            n = st.number_input("How many from the bottom?", min_value=1, max_value=total_rows, value=min(10, total_rows), key=f"ql_{total_rows}")
            selected_idx = list(S.quick.index[-int(n):])

        elif mode == "Range (From – To)":
            r1, r2 = st.columns(2)
            start = r1.number_input("From row #", min_value=1, max_value=total_rows, value=1, key=f"qs_{total_rows}")
            end = r2.number_input("To row #", min_value=int(start), max_value=total_rows, value=min(int(start) + 3, total_rows), key=f"qe_{total_rows}_{start}")
            selected_idx = list(S.quick.index[int(start) - 1 : int(end)])

        elif mode == "Specific students":
            options = {
                i: f"#{i + 1} · {S.quick.loc[i, 'Student Name']} ({S.quick.loc[i, 'Passport No']})"
                for i in S.quick.index
            }
            selected_idx = st.multiselect(
                "Search & pick exact student(s) by name or passport:",
                options=list(options.keys()),
                format_func=lambda i: options[i],
                placeholder="Type a name or passport number…",
                key=f"qp_{total_rows}",
            )

        btn_label = f"Check Selected ({len(selected_idx)} student{'s' if len(selected_idx) != 1 else ''})"
        a, b = st.columns([4, 1])
        if b.button("Clear list", width="stretch"):
            S.quick = clean(pd.DataFrame(columns=COLS))
            S.pop("quick_log", None)
            st.rerun()
        if a.button(btn_label, type="primary", width="stretch", disabled=len(selected_idx) == 0):
            before = S.quick.copy()
            live = st.empty()
            if run_checks(S.quick, selected_idx, live_slot=live):
                S.quick_log = _compute_changelog(before, S.quick)
            live.empty()

    st.subheader("3. Review and export")
    if S.get("quick_log"):
        st.success(f"📋 **What changed:** {S.quick_log}")
    show_kpis(S.quick)
    urgent = _get_urgent_df(S.quick)
    if st.toggle(f"🚨 Urgent follow-up ({len(urgent)})", key="quick_urgent"):
        if urgent.empty:
            st.success("No urgent students.")
        else:
            st.code(_format_whatsapp_report("Quick Check", urgent), language=None)
            show_results(urgent, "quick_urgent_table")
    show_results(S.quick, "quick")
