"""Page 3: Single Passport Check with EMGS-style donut chart."""
import pandas as pd
import streamlit as st

from core import COUNTRIES, URL, check_emgs, pct_num, pkey
from style import render_donut_card


def page_single():
    S = st.session_state
    st.title("Single passport check")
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
            with st.spinner("Checking EMGS…"):
                S.single = check_emgs(passport, country)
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
