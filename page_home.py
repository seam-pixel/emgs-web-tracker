"""Page 0: INSO EMGS Tracker Official Home Page."""
import streamlit as st
from style import img_to_base64


def page_home():
    ugm_b64 = img_to_base64("ugm_logo.png")
    inso_b64 = img_to_base64("inso_logo.png")
    emgs_b64 = img_to_base64("emgs_logo.png")

    ugm_img = f'<img src="data:image/png;base64,{ugm_b64}" style="height:85px;object-fit:contain;" />' if ugm_b64 else ""
    inso_img = f'<img src="data:image/png;base64,{inso_b64}" style="height:125px;width:125px;border-radius:50%;object-fit:cover;box-shadow:0 4px 12px rgba(139,21,21,0.18);" />' if inso_b64 else ""
    emgs_icon = (
        f'<img src="data:image/png;base64,{emgs_b64}" style="height:26px;width:26px;object-fit:contain;vertical-align:middle;" />'
        if emgs_b64 else "🛂"
    )

    # Hero / Header Card
    st.html(
        f"""
        <div style="
            background:#FFFFFF;
            border:1px solid #E2E8F0;
            border-top:5px solid #8B1515;
            border-radius:16px;
            padding:40px 30px;
            text-align:center;
            box-shadow:0 4px 16px rgba(15,23,42,0.05);
            margin-bottom:28px;
        ">
            <div style="display:flex;justify-content:center;align-items:center;gap:36px;flex-wrap:wrap;margin-bottom:24px;">
                {ugm_img}
                {inso_img}
            </div>
            <h1 style="
                font-size:2.4rem !important;
                font-weight:800;
                color:#8B1515;
                margin:0 0 8px 0;
                letter-spacing:-0.02em;
            ">INSO EMGS TRACKER</h1>
            <p style="
                font-size:1.1rem;
                color:#475569;
                margin:0;
                font-weight:500;
            ">International Student Office · Universiti Geomatika Malaysia</p>
            <p style="
                font-size:0.9rem;
                color:#64748B;
                margin-top:8px;
            ">Fast, automated visa application tracking &amp; two-way Google Sheets sync for our office team.</p>
        </div>
        """
    )

    # Quick Action Navigation Cards
    st.subheader("Quick Actions")
    c1, c2, c3 = st.columns(3)

    with c1:
        with st.container(border=True):
            st.markdown("### ⚡ Quick Check")
            st.caption("Upload an Excel/CSV or paste a list for a fast temporary EMGS check.")
            if st.button("Open Quick Check →", key="home_quick", width="stretch"):
                st.session_state.page_id = "quick"
                st.rerun()

    with c2:
        with st.container(border=True):
            st.markdown("### 📊 My Google Sheets")
            st.caption("Manage live student sheets, auto-check pending rows & push back to Google Sheets.")
            if st.button("Open Google Sheets →", key="home_sheets", type="primary", width="stretch"):
                st.session_state.page_id = "sheets"
                st.rerun()

    with c3:
        with st.container(border=True):
            st.markdown(
                f'<h3 style="display:flex;align-items:center;gap:8px;margin:0 0 0.5rem 0;font-size:1.05rem;">'
                f'{emgs_icon} <span>Single Passport</span></h3>',
                unsafe_allow_html=True,
            )
            st.caption("Check one student's live EMGS percentage, donut chart & full application history.")
            if st.button("Check Single Passport →", key="home_single", width="stretch"):
                st.session_state.page_id = "single"
                st.rerun()
