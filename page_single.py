"""Page 3: Single Passport Check with EMGS-style donut chart."""
import re
import pandas as pd
import streamlit as st

from core import COUNTRIES, URL, check_emgs, pct_num, pkey
from style import render_donut_card


def _parse_single_line(line: str):
    """Extract passport number and country from a pasted student line."""
    text = line.strip()
    if not text:
        return None, None

    # 1. Country detection: the last match wins, so a name like "Jordan" is not taken as the country
    upper_text = text.upper()
    hits = [(m.end(), len(c), c) for c in COUNTRIES
            for m in re.finditer(r"\b" + re.escape(c.upper()) + r"\b", upper_text)]
    found_country = max(hits)[2] if hits else None

    # 2. Passport detection (alphanumeric token with at least 1 letter and 4+ digits)
    found_passport = None
    for token in re.split(r'[\s,;\t|]+', text):
        clean = re.sub(r'[^A-Za-z0-9]', '', token).upper()
        if 6 <= len(clean) <= 12 and any(ch.isalpha() for ch in clean) and sum(ch.isdigit() for ch in clean) >= 4:
            if not re.match(r'^\d{4}$', clean):
                found_passport = clean
                break

    return found_passport, found_country


def page_single():
    S = st.session_state
    st.title("Single passport check")

    tab_manual, tab_paste = st.tabs(["Manual input", "Smart paste"])

    with tab_manual:
        with st.form("single_form"):
            a, b = st.columns(2)
            passport = a.text_input("Passport number")
            country = b.selectbox("Nationality", COUNTRIES, index=COUNTRIES.index("Bangladesh"))
            go = st.form_submit_button("Check EMGS Status", type="primary")

        if go:
            if not pkey(passport):
                st.error("Enter a passport number.")
                S.single = None
            else:
                with st.spinner("Checking EMGS..."):
                    S.single = check_emgs(passport, country)

    with tab_paste:
        with st.form("single_paste_form"):
            pasted = st.text_input(
                "Paste student line (auto-detects passport & country)",
                placeholder="ADEN MOHAMED ABDALAH   P01763127   30 Dec 2026 (5)   SOMALIA",
            )
            go_paste = st.form_submit_button("Check EMGS Status", type="primary")

        if go_paste:
            parsed_passport, parsed_country = _parse_single_line(pasted)
            if not parsed_passport:
                st.error("Could not detect a valid passport number. Please paste a valid line.")
                S.single = None
            elif not parsed_country:
                st.error(f"Passport detected (**{parsed_passport}**), but country could not be identified. Please check using the Manual input tab.")
                S.single = None
            else:
                st.info(f"Detected: **{parsed_passport}** ({parsed_country})")
                with st.spinner("Checking EMGS..."):
                    S.single = check_emgs(parsed_passport, parsed_country)

    res = S.single
    if not res:
        return

    render_donut_card(res, pct_num(res["pct"]) or 0)

    st.subheader("Application history")
    if res["history"]:
        st.dataframe(pd.DataFrame(res["history"]), width="stretch", hide_index=True)
    else:
        st.info("No history found.")
    st.link_button("Verify on EMGS", URL)
