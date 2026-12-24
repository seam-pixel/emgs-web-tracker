"""Admin-only Page: View users, create accounts, manage Admin roles & monitor system health."""
import time
import pandas as pd
import psutil
import requests
import streamlit as st
from core import URL, get_supabase

SUPER_ADMIN = "seam@geomatika.edu.my"


def page_admin():
    st.markdown(
        """
        <div style="
            background:#FFFFFF;border:1px solid #E2E8F0;border-left:5px solid #8B1515;
            border-radius:12px;padding:18px 24px;margin-bottom:18px;
            box-shadow:0 1px 4px rgba(15,23,42,0.04);
        ">
            <h1 style="margin:0;color:#0F172A;font-size:1.5rem !important;">👑 Admin Panel — Users &amp; Roles</h1>
            <p style="margin:4px 0 0 0;color:#64748B;font-size:0.9rem;">
                Create new users, promote/demote Admins, delete users, and monitor system health
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    sb = get_supabase()
    if not sb:
        st.error("Supabase is not connected.")
        return

    t_list, t_create, t_role, t_sys = st.tabs([
        "👥 All Users",
        "➕ Create New User",
        "🛡️ Manage / Delete Users",
        "📊 System Monitor",
    ])

    try:
        res = sb.rpc("get_all_users").execute()
        rows = res.data or []
    except Exception as e:
        st.error(f"Could not load users. Details: {e}")
        rows = []

    with t_list:
        if not rows:
            st.info("No users have signed up yet.")
        else:
            df = pd.DataFrame(rows)
            df["created_at"] = pd.to_datetime(df["created_at"]).dt.tz_convert("Asia/Kuala_Lumpur").dt.strftime("%d %b %Y, %H:%M")
            df["role"] = df["is_admin"].apply(lambda x: "👑 Admin" if x else "👤 User")
            df["display_id"] = df["email"].str.replace("@inso.local", "", regex=False)

            c1, c2, c3 = st.columns(3)
            c1.metric("👥 Total Users", len(df))
            c2.metric("👑 Total Admins", int(df["is_admin"].sum()))
            c3.metric("📊 Total Saved Sheets", int(df["sheet_count"].sum()))

            st.dataframe(
                df[["full_name", "display_id", "role", "sheet_count", "created_at"]].rename(columns={
                    "full_name": "Full Name",
                    "display_id": "Username / Email",
                    "role": "Role",
                    "sheet_count": "Saved Sheets",
                    "created_at": "Joined (MYT)",
                }),
                width="stretch",
                hide_index=True,
            )

    with t_create:
        st.caption("Create a Demo User with just a Username & Password (no Gmail or verification needed).")
        with st.form("admin_create_user", clear_on_submit=True):
            full_name = st.text_input("Full Name", placeholder="e.g. Demo User 1").strip()
            user_input = st.text_input(
                "Username (or Email)",
                placeholder="e.g. demo1 (no @gmail.com needed)",
            ).strip().lower()
            pass_new = st.text_input("Password (min 6 chars)", type="password")
            make_admin = st.checkbox("Make this user an Admin 👑")

            if st.form_submit_button("Create Account", type="primary"):
                if not full_name or not user_input or len(pass_new) < 6:
                    st.error("Fill in name, username/email, and a password of at least 6 characters.")
                elif " " in user_input:
                    st.error("Username cannot contain spaces. Use e.g. demo1 or john_doe.")
                else:
                    login_email = user_input if "@" in user_input else f"{user_input}@inso.local"
                    try:
                        sb.auth.admin.create_user({
                            "email": login_email,
                            "password": pass_new,
                            "email_confirm": True,
                            "user_metadata": {"full_name": full_name},
                        })
                        if make_admin:
                            sb.table("admin_users").upsert({"email": login_email}).execute()
                        st.success(
                            f"✅ Account Created!\n\n"
                            f"**Login Username:** `{user_input}`\n\n"
                            f"**Password:** `{pass_new}`"
                        )
                    except Exception as e:
                        st.error(f"Could not create user: {str(e)[:150]}")

    with t_role:
        st.caption("Promote/demote Admins or permanently delete a user account.")
        if not rows:
            st.info("No users found.")
        else:
            options = {
                r["email"]: f"{r['full_name']} ({r['email'].replace('@inso.local', '')}) — {'👑 Admin' if r['is_admin'] else '👤 User'}"
                for r in rows
            }
            selected_email = st.selectbox("Select User", list(options.keys()), format_func=lambda e: options[e])
            is_currently_admin = next((r["is_admin"] for r in rows if r["email"] == selected_email), False)
            is_super = selected_email.lower() == SUPER_ADMIN.lower()

            c1, c2, c3 = st.columns(3)
            with c1:
                if st.button("👑 Make Admin", type="primary", disabled=is_currently_admin, width="stretch"):
                    try:
                        sb.table("admin_users").upsert({"email": selected_email.lower()}).execute()
                        st.session_state.flash = f"{selected_email} is now an Admin!"
                        st.rerun()
                    except Exception as e:
                        st.error(f"Failed: {e}")

            with c2:
                if st.button("Remove Admin", disabled=(not is_currently_admin or is_super), width="stretch"):
                    try:
                        sb.table("admin_users").delete().eq("email", selected_email.lower()).execute()
                        st.session_state.flash = f"Removed Admin role from {selected_email}."
                        st.rerun()
                    except Exception as e:
                        st.error(f"Failed: {e}")

            with c3:
                if st.button("🗑️ Delete User", disabled=is_super, width="stretch"):
                    try:
                        sb.rpc("delete_user_by_admin", {"target_email": selected_email}).execute()
                        st.session_state.flash = f"Deleted user: {selected_email.replace('@inso.local', '')}"
                        st.rerun()
                    except Exception as e:
                        st.error(f"Delete failed: {e}")

            if is_super:
                st.caption("Super Admin cannot be removed or deleted.")

    with t_sys:
        st.caption("Click Refresh to check current server RAM, CPU, and live connectivity speed.")
        if st.button("🔄 Refresh Stats", type="primary"):
            st.rerun()

        # Server RAM & App CPU
        vm = psutil.virtual_memory()
        proc = psutil.Process()
        app_ram_mb = proc.memory_info().rss / (1024 * 1024)
        total_ram_gb = vm.total / (1024 ** 3)
        used_ram_gb = vm.used / (1024 ** 3)
        app_ram_pct = min(round((app_ram_mb / 1024.0) * 100, 1), 100.0)  # vs 1 GB app budget
        app_cpu_pct = min(proc.cpu_percent(interval=0.2), 100.0)

        def donut_card(title, pct, center_text, sub_text):
            color = "#16A34A" if pct < 60 else ("#F59E0B" if pct < 85 else "#DC2626")
            return f"""
            <div style="
                background:#FFFFFF;border:1px solid #E2E8F0;border-top:4px solid #8B1515;
                border-radius:14px;padding:18px 14px;text-align:center;
                box-shadow:0 2px 8px rgba(15,23,42,0.05);
            ">
                <div style="font-size:0.88rem;font-weight:700;color:#334155;margin-bottom:12px;">
                    {title}
                </div>
                <div style="
                    width:128px;height:128px;border-radius:50%;margin:0 auto;
                    background:conic-gradient({color} 0% {pct}%, #E2E8F0 {pct}% 100%);
                    display:flex;align-items:center;justify-content:center;
                ">
                    <div style="
                        width:94px;height:94px;border-radius:50%;background:#FFFFFF;
                        display:flex;flex-direction:column;align-items:center;justify-content:center;
                    ">
                        <span style="font-size:1.15rem;font-weight:800;color:#0F172A;line-height:1.1;">
                            {center_text}
                        </span>
                        <span style="font-size:0.72rem;color:#64748B;margin-top:2px;">
                            {pct:.1f}%
                        </span>
                    </div>
                </div>
                <div style="font-size:0.78rem;color:#64748B;margin-top:10px;">
                    {sub_text}
                </div>
            </div>
            """

        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(
                donut_card("🧠 App RAM Usage", app_ram_pct, f"{app_ram_mb:.0f} MB", "of 1.0 GB limit"),
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                donut_card("💾 System RAM Used", vm.percent, f"{vm.percent:.1f}%", f"{used_ram_gb:.1f} / {total_ram_gb:.1f} GB"),
                unsafe_allow_html=True,
            )
        with c3:
            st.markdown(
                donut_card("⚡ App CPU Usage", app_cpu_pct, f"{app_cpu_pct:.1f}%", "Your app processor load"),
                unsafe_allow_html=True,
            )

        st.divider()

        # Live Connectivity Latency Check
        st.subheader("🌐 Connectivity Speed (Latency)")
        if st.button("Test latency"):
            k1, k2 = st.columns(2)

            with k1:
                t0 = time.perf_counter()
                try:
                    r = requests.get(URL, timeout=8)
                    ms = (time.perf_counter() - t0) * 1000
                    status_txt = "Online" if r.status_code == 200 else f"HTTP {r.status_code}"
                    st.metric("EMGS Website", f"{ms:.0f} ms", status_txt)
                except Exception as e:
                    st.metric("EMGS Website", "Offline", str(e)[:30])

            with k2:
                t0 = time.perf_counter()
                try:
                    sb.table("watchlists").select("id").limit(1).execute()
                    ms = (time.perf_counter() - t0) * 1000
                    st.metric("Supabase DB", f"{ms:.0f} ms", "Connected")
                except Exception as e:
                    st.metric("Supabase DB", "Error", str(e)[:30])
