"""Page 1: Quick Check (Smart auto-detect paste, auto-mapping file upload & selective check)."""
import re
import pandas as pd
import streamlit as st

from core import (
    COLS, COUNTRIES, NATIONS, clean, fail, nation,
    needs_check, pkey, run_checks, show_kpis, show_results, upload_picker,
)
from page_sheets import _compute_changelog, _format_whatsapp_report, _get_urgent_df


def smart_parse_paste(raw_text: str):
    """Parse pasted lines from Google Sheets / Excel / plain text in any column order."""
    country_lookup = {c.casefold(): c for c in COUNTRIES}
    for k, v in NATIONS.items():
        country_lookup[k.casefold()] = v
    country_lookup.update({
        "korea": "Korea, Republic of",
        "south korea": "Korea, Republic of",
        "bgd": "Bangladesh",
        "ksa": "Saudi Arabia",
        "saudi": "Saudi Arabia",
        "iran": "Iran, Islamic Republic of",
        "vietnam": "Viet Nam",
        "russia": "Russian Federation",
        "uae": "United Arab Emirates",
        "ehthiopia": "Ethiopia",  # common typo tolerance
    })
    country_keys = sorted(country_lookup.keys(), key=len, reverse=True)

    date_rx = re.compile(r"\b(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2})\b")
    passport_rx = re.compile(r"\b(?=[A-Z0-9]*\d)[A-Z0-9]{6,12}\b")

    valid_rows = []
    skipped = 0

    for line in raw_text.splitlines():
        raw = line.strip()
        if not raw:
            continue
        clean_line = re.sub(r"[\t,]+", "  ", raw)

        # 1. Extract Visa Expiry Date (optional)
        visa_exp = ""
        dm = date_rx.search(clean_line)
        if dm:
            visa_exp = dm.group(1).strip()
            clean_line = clean_line[:dm.start()] + " " + clean_line[dm.end():]
        clean_line = re.sub(r"\(\d+\)", " ", clean_line)

        # 2. Extract Nationality
        found_nat = ""
        low = clean_line.casefold()
        for ck in country_keys:
            hit = re.search(rf"(?<!\w){re.escape(ck)}(?!\w)", low)
            if hit:
                found_nat = country_lookup[ck]
                clean_line = clean_line[:hit.start()] + " " + clean_line[hit.end():]
                break

        # 3. Extract Passport Number (6-12 chars with at least 1 digit, ignores pure years)
        found_pass = ""
        for pm in passport_rx.finditer(clean_line.upper()):
            cand = pm.group(0)
            if cand.isdigit() and len(cand) == 4:
                continue
            found_pass = pkey(cand)
            name_part = clean_line[:pm.start()].strip(" -|,\t")
            break
        else:
            name_part = ""

        if found_pass and found_nat:
            valid_rows.append({
                "Student Name": re.sub(r"\s+", " ", name_part).title(),
                "Passport No": found_pass,
                "Nationality": nation(found_nat),
                "VISA EXP": visa_exp,
            })
        else:
            skipped += 1

    return valid_rows, skipped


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
                valid_rows, skipped = smart_parse_paste(raw)
                if valid_rows:
                    add_quick(pd.DataFrame(valid_rows))
                    if skipped:
                        st.warning(f"Added {len(valid_rows)} student(s). Skipped {skipped} incomplete line(s).")
                else:
                    st.error(
                        f"Skipped incomplete lines: {skipped}. "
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
            [
                "Pending only",
                "Red / Errors only",
                "All students",
                "First N",
                "Last N",
                "Range (From – To)",
                "Specific students",
            ],
            horizontal=True,
            key="quick_check_mode",
        )

        if mode == "Pending only":
            selected_idx = [i for i, r in S.quick.iterrows() if needs_check(r)]

        elif mode == "Red / Errors only":
            selected_idx = [
                i for i, r in S.quick.iterrows()
                if str(r.get("EMGS %", "")).strip().lower() == "error"
                or "emgs slow" in str(r.get("Status", "")).lower()
                or "check manually" in str(r.get("Status", "")).lower()
            ]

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
            st.subheader("3. Live Results")
            live = st.empty()
            if run_checks(S.quick, selected_idx, live_slot=live):
                S.quick_log = _compute_changelog(before, S.quick)
            st.rerun()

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
