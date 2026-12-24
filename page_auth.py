"""Login & Sign Up Page using Supabase Auth with 30-min persistent session cookies."""
import time

import extra_streamlit_components as stx
import streamlit as st
from core import auth_client, get_supabase
from style import img_to_base64

INACTIVITY_LIMIT = 30 * 60  # 30 minutes


def _save_session_token(user_dict, cookie_manager):
    """Save session in browser cookies for 30 minutes so refresh/back won't log out."""
    now = time.time()
    st.session_state.verified = now
    st.session_state.last_active = now
    cookie_manager.set("inso_user_id", user_dict["id"], max_age=INACTIVITY_LIMIT, key="set_uid")
    cookie_manager.set("inso_user_email", user_dict["email"], max_age=INACTIVITY_LIMIT, key="set_email")
    cookie_manager.set("inso_user_name", user_dict["name"], max_age=INACTIVITY_LIMIT, key="set_name")
    cookie_manager.set("inso_last_active", str(now), max_age=INACTIVITY_LIMIT, key="set_active")


def page_auth():
    cookie_manager = stx.CookieManager(key="inso_cookie_mgr")

    ugm_b64 = img_to_base64("ugm_logo.png")
    inso_b64 = img_to_base64("inso_logo.png")
    ugm_img = f'<img src="data:image/png;base64,{ugm_b64}" style="height:56px;object-fit:contain;" />' if ugm_b64 else ""
    inso_img = (
        f'<img src="data:image/png;base64,{inso_b64}" '
        'style="height:68px;width:68px;border-radius:50%;object-fit:cover;border:2px solid #8B1515;" />'
        if inso_b64 else ""
    )

    _, mid, _ = st.columns([1, 1.4, 1])
    with mid:
        st.markdown(
            f"""
            <div style="
                background:#FFFFFF;border:1px solid #E2E8F0;border-top:5px solid #8B1515;
                border-radius:16px;padding:26px 24px 18px 24px;text-align:center;
                box-shadow:0 4px 16px rgba(15,23,42,0.06);margin-bottom:18px;
            ">
                <div style="display:flex;justify-content:center;align-items:center;gap:20px;margin-bottom:14px;">
                    {ugm_img}
                    {inso_img}
                </div>
                <h1 style="margin:0;color:#8B1515;font-size:1.55rem !important;font-weight:800;">
                    INSO EMGS TRACKER
                </h1>
                <p style="margin:4px 0 0 0;color:#64748B;font-size:0.88rem;">
                    Sign in to access your personal Google Sheets &amp; tracking workspace
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if not get_supabase():
            st.error("Supabase is not configured. Check your secrets.")
            return

        t_login, t_signup = st.tabs(["🔑 Login", "📝 Sign Up"])

        with t_login:
            with st.form("login_form"):
                raw_id = st.text_input("Email or Username", placeholder="e.g. demo1 or name@example.com").strip().lower()
                email = raw_id if "@" in raw_id else f"{raw_id}@inso.local"
                password = st.text_input("Password", type="password", placeholder="Enter password")
                if st.form_submit_button("Login", type="primary", width="stretch"):
                    if not raw_id or not password:
                        st.error("Please enter both email/username and password.")
                    else:
                        try:
                            res = auth_client().auth.sign_in_with_password({"email": email, "password": password})
                            user = res.user
                            meta = user.user_metadata or {}
                            full_name = meta.get("full_name") or raw_id.split("@")[0]
                            user_dict = {
                                "id": user.id,
                                "email": user.email,
                                "name": full_name,
                            }
                            st.session_state.user = user_dict
                            st.session_state.book = None
                            st.session_state.page_id = "home"
                            _save_session_token(user_dict, cookie_manager)
                            time.sleep(0.2)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Login failed: {str(e)[:120]}")

        with t_signup:
            with st.form("signup_form", clear_on_submit=True):
                st.caption("Create a staff account using your Username or Email.")
                full_name = st.text_input("Full Name", placeholder="e.g. Tasif Ahmed").strip()
                raw_id = st.text_input("Email or Username", placeholder="e.g. tasif or name@example.com").strip().lower()
                email = raw_id if "@" in raw_id else f"{raw_id}@inso.local"
                new_password = st.text_input("Password", type="password", placeholder="Minimum 6 characters")
                confirm_password = st.text_input("Confirm Password", type="password", placeholder="Re-enter password")

                if st.form_submit_button("Create Account", type="primary", width="stretch"):
                    if not full_name or not raw_id or not new_password:
                        st.error("Please fill in all required fields.")
                    elif new_password != confirm_password:
                        st.error("Passwords do not match.")
                    elif len(new_password) < 6:
                        st.error("Password must be at least 6 characters long.")
                    else:
                        try:
                            res = auth_client().auth.sign_up({
                                "email": email,
                                "password": new_password,
                                "options": {"data": {"full_name": full_name}},
                            })
                            user = res.user
                            if user and res.session:
                                user_dict = {
                                    "id": user.id,
                                    "email": user.email,
                                    "name": full_name,
                                }
                                st.session_state.user = user_dict
                                st.session_state.book = None
                                st.session_state.page_id = "home"
                                _save_session_token(user_dict, cookie_manager)
                                st.success("Account created! Logging you in...")
                                time.sleep(0.2)
                                st.rerun()
                            elif user:
                                st.success("🎉 Account created! Please go to the Login tab and sign in.")
                            else:
                                st.warning("Could not create account. Please try again.")
                        except Exception as e:
                            st.error(f"Sign up failed: {str(e)[:120]}")
