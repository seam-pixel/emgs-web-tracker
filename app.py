"""EMGS Visa Tracker: Main entry point & navigation."""
import html
import time

import extra_streamlit_components as stx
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
COOKIE_KEYS = ("inso_user_id", "inso_user_email", "inso_user_name", "inso_last_active")


def _clear_cookies(cookie_manager):
    """Remove all session cookies on logout or expiry."""
    for k in COOKIE_KEYS:
        try:
            cookie_manager.delete(k, key=f"del_{k}")
        except Exception:
            pass


def _restore_session(S, cookie_manager):
    """Restore login from browser cookies (waits for CookieManager to load on refresh)."""
    st.query_params.pop("token", None)
    now = time.time()

    # 1. If server session is empty (e.g., after Refresh or Back), wait once for cookies to load
    if not S.get("user"):
        all_cookies = cookie_manager.get_all()
        if not S.get("_cookies_checked"):
            S._cookies_checked = True
            if not all_cookies:
                time.sleep(0.4)
                st.rerun()

        uid = cookie_manager.get("inso_user_id")
        last_active_str = cookie_manager.get("inso_last_active")
        if uid and last_active_str:
            try:
                last_active = float(last_active_str)
                if (now - last_active) < SESSION_TIMEOUT:
                    S.user = {
                        "id": uid,
                        "email": cookie_manager.get("inso_user_email") or "",
                        "name": cookie_manager.get("inso_user_name") or "User",
                    }
                    S.last_active = now
                    S.verified = now
                    cookie_manager.set("inso_last_active", str(now), max_age=SESSION_TIMEOUT, key="upd_active")
                else:
                    _clear_cookies(cookie_manager)
                    return False
            except ValueError:
                _clear_cookies(cookie_manager)
                return False
        else:
            return False

    # 2. Check 30-minute idle timeout for active session
    if now - S.get("last_active", now) > SESSION_TIMEOUT:
        S.clear()
        _clear_cookies(cookie_manager)
        return False

    # 3. Verify account still exists in Supabase every 60 seconds
    if now - S.get("verified", 0) > 60:
        try:
            get_supabase().auth.admin.get_user_by_id(S.user["id"])
            S.verified = now
        except Exception as e:
            if "not found" in str(e).lower():
                S.clear()
                _clear_cookies(cookie_manager)
                return False

    S.last_active = now
    return True


def main():
    st.set_page_config(page_title="INSO EMGS Tracker", page_icon="🎓", layout="wide")
    S = st.session_state
    for name, default in (("ver", 0), ("book", None), ("single", None), ("flash", ""), ("rail", False)):
        S.setdefault(name, default)
    if "quick" not in S:
        S.quick = clean(pd.DataFrame(columns=COLS))

    has_logo = apply_styles(is_rail=S.rail, logo_path="emgs_logo.png")
    cookie_manager = stx.CookieManager(key="inso_cookie_mgr")

    # Login check with persistent cookie + 30-minute idle timeout
    if not _restore_session(S, cookie_manager):
        page_auth(cookie_manager)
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
            _clear_cookies(cookie_manager)
            S.clear()
            st.query_params.clear()
            time.sleep(0.5)
            st.rerun()

    # Show flash message if any
    if S.flash:
        st.toast(S.flash, icon="✅")
        S.flash = ""

    if S.get("check_failed"):
        st.warning(f"{S.pop('check_failed')} check(s) failed. Earlier results were kept where available.")
    else:
        S.pop("check_failed", None)

    # Render active page
    page_map = {pid: fn for pid, _, _, fn in pages}
    page_map["about"] = page_about
    if is_admin:
        page_map["admin"] = page_admin
    page_map.get(S.page_id, page_home)()


if __name__ == "__main__":
    main()
