"""Admin-only Page: View all registered users & their saved sheets."""
import pandas as pd
import streamlit as st
from core import get_supabase


def page_admin():
    st.markdown(
        """
        <div style="
            background:#FFFFFF;border:1px solid #E2E8F0;border-left:5px solid #8B1515;
            border-radius:12px;padding:18px 24px;margin-bottom:18px;
            box-shadow:0 1px 4px rgba(15,23,42,0.04);
        ">
            <h1 style="margin:0;color:#0F172A;font-size:1.5rem !important;">👑 Admin Panel — Users Overview</h1>
            <p style="margin:4px 0 0 0;color:#64748B;font-size:0.9rem;">
                Only visible to Admin · View all signed-up users and their saved Google Sheets
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    sb = get_supabase()
    if not sb:
        st.error("Supabase is not connected.")
        return

    try:
        res = sb.rpc("get_all_users").execute()
        rows = res.data or []
    except Exception as e:
        st.error(f"Could not load users. Make sure you ran the SQL function in Supabase. Details: {e}")
        return

    if not rows:
        st.info("No users have signed up yet.")
        return

    df = pd.DataFrame(rows)
    df["created_at"] = pd.to_datetime(df["created_at"]).dt.tz_convert("Asia/Kuala_Lumpur").dt.strftime("%d %b %Y, %H:%M")

    # KPI Summary
    c1, c2 = st.columns(2)
    c1.metric("👥 Total Registered Users", len(df))
    c2.metric("📊 Total Saved Sheets", int(df["sheet_count"].sum()))

    st.subheader("Registered Users List")
    st.dataframe(
        df.rename(columns={
            "full_name": "Full Name",
            "email": "Email",
            "sheet_count": "Saved Sheets",
            "created_at": "Joined Date (MYT)",
            "user_id": "User ID",
        }),
        width="stretch",
        hide_index=True,
    )
