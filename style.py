"""UI Design & Styling for EMGS Visa Tracker (edit colors, fonts & layout here)."""
import base64
import html
import os
import streamlit as st

# ---------- Global CSS ----------
BASE_CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root, html, body, .stApp {
    color-scheme: light !important;
    background-color: #F8FAFC !important;
    color: #0F172A !important;
}

html, body, .stApp, button, input, textarea, [data-testid="stMarkdownContainer"] {
    font-family: 'Inter', sans-serif;
}
.stApp {
    background: #F8FAFC;
    color: #0F172A;
}
h1 { font-size: 1.6rem !important; letter-spacing: -.02em; }
h2, h3 { font-size: 1.05rem !important; }

#MainMenu, footer, .stDeployButton { display: none; }
[data-testid="stHeader"] { background: transparent; }
.block-container { padding: 2.2rem 2rem; max-width: 1360px; }

/* Sidebar */
[data-testid="stSidebar"] {
    background: #FFFFFF;
    border-right: 1px solid #E2E8F0;
    transition: width 0.2s ease, min-width 0.2s ease;
}
@media (min-width: 768px) {
    [data-testid="stSidebarCollapseButton"], [data-testid="collapsedControl"] { display: none !important; }
}

/* Cards & Metrics */
[data-testid="stMetric"], [data-testid="stForm"] {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 14px 16px;
    box-shadow: 0 1px 2px rgba(15, 23, 42, .05);
}
[data-testid="stMetricValue"] { font-size: 1.7rem; font-weight: 700; }

/* Buttons */
.stButton button, .stDownloadButton button, .stFormSubmitButton button {
    border-radius: 8px;
    font-weight: 600;
}

[data-testid="stMetric"] { border-top: 3px solid #8B1515; }
[data-testid="stMetricLabel"] { color: #64748B; }
[data-baseweb="tab-list"] { gap: 24px; border-bottom: 1px solid #E2E8F0; }
[data-baseweb="tab"][aria-selected="true"] { color: #8B1515; font-weight: 600; }
[data-baseweb="tab-highlight"] { background: #8B1515; }
[data-testid="stExpander"] details { background: #FFFFFF; border-radius: 12px; border-color: #E2E8F0; }
button:focus-visible { outline: 2px solid #8B1515; outline-offset: 2px; }

/* Status dot */
.dot {
    display: inline-block;
    width: 8px;
    height: 8px;
    border-radius: 50%;
    margin-right: 8px;
}

/* Make Dataframe / Data Editor toolbar icons bigger & clearer */
[data-testid="stElementToolbar"] {
    padding: 4px 6px !important;
    gap: 6px !important;
}
[data-testid="stElementToolbar"] button {
    width: 36px !important;
    height: 36px !important;
    padding: 6px !important;
    border-radius: 8px !important;
}
[data-testid="stElementToolbar"] button svg {
    width: 22px !important;
    height: 22px !important;
}
</style>"""


def img_to_base64(path):
    if os.path.exists(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode()
    return ""


def apply_styles(is_rail=False, logo_path="emgs_logo.png"):
    """Apply base CSS, dynamic sidebar width, and custom EMGS logo styling."""
    st.markdown(BASE_CSS, unsafe_allow_html=True)

    logo_b64 = img_to_base64(logo_path)
    side_w = "76px" if is_rail else "260px"
    logo_size = "32px" if is_rail else "22px"
    btn_pad = "4px" if is_rail else "0.25rem 0.75rem"

    logo_css = ""
    if logo_b64:
        logo_css = f"""
        .st-key-nav_single button::before {{
            content: "";
            display: inline-block;
            width: {logo_size};
            height: {logo_size};
            min-width: {logo_size};
            background-image: url("data:image/png;base64,{logo_b64}");
            background-size: contain;
            background-repeat: no-repeat;
            background-position: center;
            margin-right: {"0px" if is_rail else "8px"};
            vertical-align: middle;
        }}
        .st-key-nav_single button {{
            padding: {btn_pad} !important;
        }}
        """

    st.markdown(
        f"""<style>
        @media (min-width: 768px) {{ section[data-testid="stSidebar"] {{
            width: {side_w} !important;
            min-width: {side_w} !important;
            max-width: {side_w} !important;
        }} }}
        {logo_css}
        :root, html, body, .stApp {{
            color-scheme: light !important;
            background-color: #F8FAFC !important;
            color: #0F172A !important;
        }}
        </style>""",
        unsafe_allow_html=True,
    )
    return bool(logo_b64)


def render_donut_card(res, pct_val):
    """Render the original EMGS-style circular donut chart + Summary card."""
    color_map = {
        "Green": "#0E7C3A",
        "Yellow": "#D97706",
        "Red": "#DC2626",
    }
    ring_color = next((v for k, v in color_map.items() if k in res["color"]), "#64748B")
    pct_text = html.escape(str(res["pct"]))
    status_text = html.escape(str(res["status"]))
    name_text = html.escape(str(res["full_name"] or "N/A"))
    doc_text = html.escape(str(res["doc_no"] or "N/A"))
    date_text = html.escape(str(res["last_update_date"] or "N/A"))

    summary_html = f"""
    <div style="
        background:#FFFFFF;
        border:1px solid #F59E0B;
        border-radius:10px;
        padding:22px 26px;
        margin:14px 0 22px 0;
        box-shadow:0 1px 3px rgba(15,23,42,0.06);
        display:flex;
        flex-wrap:wrap;
        align-items:center;
        gap:32px;
    ">
      <div style="flex:0 0 185px;display:flex;justify-content:center;">
        <div style="
            width:170px;height:170px;border-radius:50%;
            background:conic-gradient({ring_color} 0% {pct_val}%, #9CA3AF {pct_val}% 100%);
            display:flex;align-items:center;justify-content:center;
        ">
          <div style="
              width:124px;height:124px;border-radius:50%;
              background:#E5E7EB;
              display:flex;align-items:center;justify-content:center;
              font-size:{'2.1rem' if len(pct_text) <= 4 else '1.15rem'};
              font-weight:700;color:#0F172A;text-align:center;
          ">{pct_text}</div>
        </div>
      </div>

      <div style="flex:1 1 280px;min-width:240px;">
        <div style="font-size:1.15rem;font-weight:700;color:#0F172A;
                    border-bottom:2px solid #B91C1C;padding-bottom:6px;margin-bottom:14px;">
          Summary
        </div>
        <div style="line-height:2.0;font-size:0.95rem;color:#1E293B;">
          <div><strong>Full Name:</strong> &nbsp;{name_text}</div>
          <div><strong>Travel Document Number:</strong> &nbsp;{doc_text}</div>
          <div><strong>Application Status:</strong> &nbsp;
            <span style="color:{ring_color};font-weight:600;">{status_text}</span>
          </div>
          <div><strong>Last Update Date:</strong> &nbsp;{date_text}</div>
        </div>
        <div style="
            margin-top:14px;background:#57534E;color:#FFFFFF;
            font-size:0.8rem;padding:10px 14px;border-radius:6px;
        ">
          <strong>IMPORTANT:</strong> Status color updates automatically —
          <span style="color:#86EFAC;">Green</span> (In Progress / Approved),
          <span style="color:#FCD34D;">Yellow</span> (Action Needed),
          <span style="color:#FCA5A5;">Red</span> (Alert / Rejected).
        </div>
      </div>
    </div>
    """
    st.markdown(summary_html, unsafe_allow_html=True)
