"""Login & Sign Up Page using Supabase Auth."""
import time
import streamlit as st
from core import get_supabase
from style import img_to_base64


def page_auth():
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

        sb = get_supabase()
        if not sb:
            st.error("Supabase is not configured. Check your secrets.")
            return

        t_login, t_signup = st.tabs(["🔑 Login", "📝 Sign Up"])

        with t_login:
            with st.form("login_form"):
                raw_id = st.text_input("Email or Username", placeholder="e.g. demo1 or name@example.com").strip().lower()
                email = raw_id if "@" in raw_id else f"{raw_id}@inso.local"
                password = st.text_input("Password", type="password", placeholder="Enter password")
                if st.form_submit_button("Login", type="primary", use_container_width=True):
                    if not raw_id or not password:
                        st.error("Please enter both email/username and password.")
                    else:
                        try:
                            res = sb.auth.sign_in_with_password({"email": email, "password": password})
                            user = res.user
                            meta = user.user_metadata or {}
                            st.session_state.user = {
                                "id": user.id,
                                "email": user.email,
                                "name": meta.get("full_name") or raw_id.split("@")[0],
                            }
                            st.session_state.book = None
                            st.session_state.page_id = "home"
                            st.session_state.last_active = time.time()
                            st.query_params["sid"] = str(user.id)
                            st.query_params["ts"] = str(int(time.time()))
                            st.rerun()
                        except Exception as e:
                            st.error(f"Login failed: {str(e)[:120]}")

        with t_signup:
            with st.form("signup_form"):
                full_name = st.text_input("Full Name", placeholder="e.g. Siam / Nazmul").strip()
                email_s = st.text_input("Email", placeholder="name@example.com", key="su_email").strip()
                pass_s = st.text_input("Password (min 6 chars)", type="password", key="su_pass")
                if st.form_submit_button("Create Account", type="primary", use_container_width=True):
                    if not full_name or not email_s or len(pass_s) < 6:
                        st.error("Fill in your name, email, and a password of at least 6 characters.")
                    else:
                        try:
                            res = sb.auth.sign_up({
                                "email": email_s,
                                "password": pass_s,
                                "options": {"data": {"full_name": full_name}},
                            })
                            if res.user and res.session:
                                st.session_state.user = {
                                    "id": res.user.id,
                                    "email": res.user.email,
                                    "name": full_name,
                                }
                                st.session_state.book = None
                                st.session_state.page_id = "home"
                                st.session_state.last_active = time.time()
                                st.query_params["sid"] = str(res.user.id)
                                st.query_params["ts"] = str(int(time.time()))
                                st.rerun()
                            else:
                                st.success("Account created! Please check your email to confirm, then Login.")
                        except Exception as e:
                            st.error(f"Sign up failed: {str(e)[:120]}")
