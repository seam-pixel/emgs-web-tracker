"""Page 0: INSO EMGS Tracker Official Home Page (with smooth CSS animations)."""
import html

import streamlit as st
from style import img_to_base64


def page_home():
    ugm_b64 = img_to_base64("ugm_logo.png")
    inso_b64 = img_to_base64("inso_logo.png")
    emgs_b64 = img_to_base64("emgs_logo.png")

    ugm_img = (
        f'<img src="data:image/png;base64,{ugm_b64}" class="hero-logo" '
        'style="height:85px;object-fit:contain;" />'
        if ugm_b64 else ""
    )
    inso_img = (
        f'<img src="data:image/png;base64,{inso_b64}" class="hero-logo-float" '
        'style="height:125px;width:125px;border-radius:50%;object-fit:cover;'
        'box-shadow:0 6px 18px rgba(139,21,21,0.22);border:3px solid #8B1515;" />'
        if inso_b64 else ""
    )
    emgs_icon = (
        f'<img src="data:image/png;base64,{emgs_b64}" '
        'style="height:26px;width:26px;object-fit:contain;vertical-align:middle;" />'
        if emgs_b64 else "🛂"
    )

    # Premium CSS Animations (no extra packages needed)
    st.markdown(
        """
        <style>
        @keyframes fadeSlideUp {
            0% { opacity: 0; transform: translateY(22px); }
            100% { opacity: 1; transform: translateY(0); }
        }
        @keyframes floatSlow {
            0%, 100% { transform: translateY(0px); }
            50% { transform: translateY(-7px); }
        }
        @keyframes pulseGlow {
            0% { box-shadow: 0 0 0 0 rgba(22, 163, 74, 0.7); }
            70% { box-shadow: 0 0 0 8px rgba(22, 163, 74, 0); }
            100% { box-shadow: 0 0 0 0 rgba(22, 163, 74, 0); }
        }
        @keyframes shimmerBorder {
            0% { background-position: 0% 50%; }
            50% { background-position: 100% 50%; }
            100% { background-position: 0% 50%; }
        }

        .inso-hero-card {
            position: relative;
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 16px;
            padding: 36px 30px 38px 30px;
            text-align: center;
            box-shadow: 0 6px 24px rgba(15, 23, 42, 0.06);
            margin-bottom: 28px;
            overflow: hidden;
            animation: fadeSlideUp 0.65s ease-out both;
        }
        .inso-hero-card::before {
            content: "";
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            height: 6px;
            background: linear-gradient(90deg, #6B0F0F, #8B1515, #DC2626, #8B1515, #6B0F0F);
            background-size: 250% 100%;
            animation: shimmerBorder 5s ease infinite;
        }
        .hero-logo {
            transition: transform 0.3s ease;
        }
        .hero-logo:hover {
            transform: scale(1.06);
        }
        .hero-logo-float {
            animation: floatSlow 3.6s ease-in-out infinite;
        }
        .live-pill {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            background: #F0FDF4;
            border: 1px solid #BBF7D0;
            color: #166534;
            padding: 5px 14px;
            border-radius: 999px;
            font-size: 0.8rem;
            font-weight: 600;
            margin-bottom: 18px;
        }
        .live-dot {
            width: 8px;
            height: 8px;
            background: #16A34A;
            border-radius: 50%;
            animation: pulseGlow 2s infinite;
        }
        /* Smooth animation & hover lift for Quick Action cards */
        div[data-testid="stHorizontalBlock"] div[data-testid="stVerticalBlockBorderWrapper"] {
            animation: fadeSlideUp 0.8s ease-out both;
            transition: transform 0.25s ease, box-shadow 0.25s ease, border-color 0.25s ease;
            border-radius: 12px;
        }
        div[data-testid="stHorizontalBlock"] div[data-testid="stVerticalBlockBorderWrapper"]:hover {
            transform: translateY(-5px);
            box-shadow: 0 12px 24px rgba(139, 21, 21, 0.12);
            border-color: #8B1515;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # Animated Hero / Header Card
    user_name = (st.session_state.get("user") or {}).get("name", "")
    welcome_line = f"Welcome back, <strong>{html.escape(str(user_name))}</strong> · " if user_name else ""

    st.html(
        f"""
        <div class="inso-hero-card">
            <div class="live-pill">
                <span class="live-dot"></span>
                <span>Live EMGS Tracking Ready</span>
            </div>
            <div style="display:flex;justify-content:center;align-items:center;gap:36px;flex-wrap:wrap;margin-bottom:22px;">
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
            ">{welcome_line}Fast, automated visa application tracking &amp; two-way Google Sheets sync for our office team.</p>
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
```[cite: 7, 16]
