"""Page: About Developer & Project Details."""
import streamlit as st


def page_about():
    st.title("ℹ️ About INSO EMGS Tracker")

    st.markdown(
        """
        <div style="
            background:#FFFFFF;
            border:1px solid #E2E8F0;
            border-top:4px solid #8B1515;
            border-radius:14px;
            padding:26px 30px;
            margin-bottom:20px;
            box-shadow:0 2px 8px rgba(15,23,42,0.04);
        ">
            <h2 style="color:#8B1515;margin-top:0;">👋 Developer Profile</h2>
            <p style="font-size:1.05rem;line-height:1.8;color:#1E293B;margin-bottom:0;">
                <strong>Name:</strong> Your Full Name<br>
                <strong>Study Background:</strong> Your Degree / Program (e.g., Bachelor of IT / Computer Science)<br>
                <strong>University:</strong> Universiti Geomatika Malaysia (UGM)<br>
                <strong>Role / Office:</strong> International Student Office (INSO)
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2 = st.columns(2)

    with c1:
        with st.container(border=True):
            st.markdown("### 🎯 Why I Built This App")
            st.write(
                "Manually checking EMGS visa statuses for dozens of international students "
                "takes a lot of time. I built **INSO EMGS Tracker** to automate bulk status checking, "
                "sync results directly with Google Sheets, highlight stuck or expiring visas, "
                "and make daily workflow faster and easier for our INSO office team."
            )

    with c2:
        with st.container(border=True):
            st.markdown("### 📞 Contact & Support")
            st.markdown(
                """
                * **Email:** `your.email@example.com`
                * **Phone / WhatsApp:** `+60 12-345 6789`
                * **Office:** International Student Office (INSO), UGM

                *For bug reports, feature requests, or sheet setup help, feel free to reach out!*
                """
            )
