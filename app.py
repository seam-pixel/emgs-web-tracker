"""EMGS Visa Tracker: Main entry point & navigation."""
import html
import secrets
import time
from datetime import datetime, timedelta, timezone

import pandas as pd
import streamlit as st

from core import COLS, clean, get_gspread_client, get_supabase, supabase_ok
from page_about import page_about
from page_admin import page_admin
from page_auth import page_auth
from page_home import page_home
from page_quick import page_quick
from page_sheets import page_sheets
from page_single import page_single
from style import apply_styles, img_to_base64

ADMIN_EMAILS = {"seam@geomatika.edu.my"}
SESSION_TIMEOUT = 30 * 60  # 30 minutes in seconds


def _restore_session(S):
    """Restore user session securely via random Supabase token (30-min sliding timeout)."""
    now = datetime.now(timezone.utc)
    sb = get_supabase()

    # 1. Active session already in memory
    if S.get("user"):
        last = S.get("last_active", 0)
        if last and (time.time() - last > SESSION_TIMEOUT):
            token = st.query_params.get("token")
            if token and sb:
                try:
                    sb.table("user_sessions").delete().eq("token", token).execute()
                except Exception:
                    pass
            S.user = None
            st.query_params.pop("token", None)
            return False
        S.last_active = time.time()
        return True

    # 2. Restore from URL random token after page refresh
    token = st.query_params.get("token")
    if token and sb:
        try:
            res = sb.table("user_sessions").select("*").eq("token", token).limit(1).execute()
            if res.data:
                row = res.data[0]
                exp = datetime.fromisoformat(row["expires_at"].replace("Z", "+00:00"))
                if exp > now:
                    S.user = {
                        "id": row["user_id"],
                        "email": row["email"],
                        "name": row["full_name"] or row["email"].split("@")[0],
                    }
                    S.last_active = time.time()
                    # Slide expiry forward by another 30 minutes on activity
                    new_exp = (now + timedelta(seconds=SESSION_TIMEOUT)).isoformat()
                    sb.table("user_sessions").update({"expires_at": new_exp}).eq("token", token).execute()
                    return True
                else:
                    sb.table("user_sessions").delete().eq("token", token).execute()
        except Exception:
            pass

    st.query_params.pop("token", None)
    return False


def main():
    st.set_page_config(page_title="INSO EMGS Tracker", page_icon="🎓", layout="wide")
    S = st.session_state
    for name, default in (("ver", 0), ("book", None), ("single", None), ("flash", ""), ("rail", False)):
        S.setdefault(name, default)
    if "quick" not in S:
        S.quick = clean(pd.DataFrame(columns=COLS))

    has_logo = apply_styles(is_rail=S.rail, logo_path="emgs_logo.png")

    # Login check with secure 30-min persistent session
    if not _restore_session(S):
        page_auth()
        return

    # Dynamic Admin Check (from Supabase + Super Admin fallback)
    email_now = S.user.get("email", "").lower()
    is_admin = email_now in ADMIN_EMAILS
    if not is_admin:
        try:
            chk = get_supabase().table("admin_users").select("email").eq("email", email_now).execute()
            is_admin = bool(chk.data)
        except Exception:
            pass

    pages = [
        ("home", "🏠", "Home", page_home),
        ("quick", "⚡", "Quick Check", page_quick),
        ("sheets", "📊", "My Google Sheets", page_sheets),
        ("single", "" if has_logo else "🛂", "Single Passport Check", page_single),
    ]
    S.setdefault("page_id", "home")

    with st.sidebar:
        inso_b64 = img_to_base64("inso_logo.png")
        if inso_b64:
            size = "40px" if S.rail else "64px"
            st.markdown(
                f'<div style="text-align:center;margin-bottom:10px;">'
                f'<img src="data:image/png;base64,{inso_b64}" '
                f'style="width:{size};height:{size};border-radius:50%;object-fit:cover;'
                f'box-shadow:0 2px 8px rgba(139,21,21,0.18);border:2px solid #8B1515;" />'
                f'</div>',
                unsafe_allow_html=True,
            )
        st.button("»" if S.rail else "«  INSO EMGS", width="stretch", key="toggle_rail",
                  on_click=lambda: S.update(rail=not S.rail))

        st.divider()
        for pid, icon, label, _ in pages:
            btn_text = icon if S.rail else (f"{icon}  {label}" if icon else label)
            st.button(btn_text, key=f"nav_{pid}", type="primary" if S.page_id == pid else "secondary",
                      width="stretch", help=label, on_click=S.update, kwargs={"page_id": pid})

        st.divider()
        for label, ok in (("Supabase", get_supabase() is not None and supabase_ok()),
                          ("Google Sheets Write", get_gspread_client() is not None)):
            color = "#16A34A" if ok else "#94A3B8"
            text_html = "" if S.rail else f'<span style="font-size:0.85rem;">{label}: {"Ready" if ok else "Off"}</span>'
            align = "center" if S.rail else "flex-start"
            st.markdown(
                f'<div title="{label}" style="display:flex;align-items:center;justify-content:{align};gap:8px;margin:6px 0;">'
                f'<span class="dot" style="background:{color};margin:0;flex-shrink:0;"></span>{text_html}</div>',
                unsafe_allow_html=True,
            )

        st.divider()
        if is_admin:
            admin_text = "👑" if S.rail else "👑  Admin Panel"
            st.button(admin_text, key="nav_admin", type="primary" if S.page_id == "admin" else "secondary",
                      width="stretch", help="Admin Panel", on_click=S.update, kwargs={"page_id": "admin"})

        about_text = "ℹ️" if S.rail else "ℹ️  About"
        st.button(about_text, key="nav_about", type="primary" if S.page_id == "about" else "secondary",
                  width="stretch", help="About", on_click=S.update, kwargs={"page_id": "about"})

        if not S.rail:
            safe_name = html.escape(str(S.user.get("name", "User")))
            st.markdown(
                f'<div style="font-size:0.82rem;color:#475569;margin:8px 0 6px 0;text-align:center;">'
                f'👤 <strong>{safe_name}</strong></div>',
                unsafe_allow_html=True,
            )
        if st.button("🚪" if S.rail else "🚪  Logout", key="btn_logout", width="stretch", help="Logout"):
            token = st.query_params.get("token")
            if token and get_supabase():
                try:
                    get_supabase().table("user_sessions").delete().eq("token", token).execute()
                except Exception:
                    pass
            S.user = None
            S.book = None
            S.pop("picker", None)
            S.pop("last_active", None)
            st.query_params.clear()
            st.rerun()

    # Show flash message if any
    if S.flash:
        st.toast(S.flash, icon="✅")
        S.flash = ""

    # Render active page
    page_map = {pid: fn for pid, _, _, fn in pages}
    page_map["about"] = page_about
    if is_admin:
        page_map["admin"] = page_admin
    page_map.get(S.page_id, page_home)()


if __name__ == "__main__":
    main()
