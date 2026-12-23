"""Page: About Developer & Project Details."""
import streamlit as st
from style import img_to_base64


def page_about():
    st.title("ℹ️ About INSO EMGS Tracker")

    pic_b64 = img_to_base64("profile_pic.png")
    qr_b64 = img_to_base64("whatsapp_qr.png")

    if pic_b64:
        pic_html = (
            f'<img src="data:image/png;base64,{pic_b64}" '
            'style="width:120px;height:120px;border-radius:50%;object-fit:cover;'
            'border:3px solid #8B1515;box-shadow:0 4px 12px rgba(139,21,21,0.15);flex-shrink:0;" />'
        )
    else:
        pic_html = (
            '<div style="width:100px;height:100px;border-radius:50%;background:#FEE2E2;'
            'color:#8B1515;display:flex;align-items:center;justify-content:center;'
            'font-size:2.4rem;font-weight:700;border:2px solid #8B1515;flex-shrink:0;">S</div>'
        )

    # Developer Profile Card
    st.markdown(
        f"""
        <div style="
            background:#FFFFFF;
            border:1px solid #E2E8F0;
            border-top:4px solid #8B1515;
            border-radius:14px;
            padding:26px 30px;
            margin-bottom:22px;
            box-shadow:0 2px 8px rgba(15,23,42,0.04);
            display:flex;
            flex-wrap:wrap;
            align-items:center;
            gap:26px;
        ">
            {pic_html}
            <div style="flex:1 1 260px;">
                <h2 style="color:#8B1515;margin:0 0 8px 0;font-size:1.3rem !important;">
                    👋 MD NAHID HOSSAIN SEAM
                </h2>
                <div style="font-size:0.98rem;line-height:1.85;color:#1E293B;">
                    <strong>Study Background:</strong> Bachelor of Computer Science (2022–2026)<br>
                    <strong>University:</strong> Universiti Geomatika Malaysia (UGM)<br>
                    <strong>Office:</strong> International Student Office (INSO)
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2 = st.columns([1.2, 1])

    with c1:
        with st.container(border=True):
            st.markdown("### 🎯 Why I Built This App")
            st.write(
                "Manually checking EMGS visa statuses for dozens of international students "
                "takes a lot of time. I built **INSO EMGS Tracker** to automate bulk status checking, "
                "sync results directly with Google Sheets, highlight stuck or expiring visas, "
                "and make daily workflow faster and easier for our INSO office team."
            )
            st.markdown("### 📧 Direct Contact")
            st.markdown(
                """
                * **Email:** [seam@geomatika.edu.my](mailto:seam@geomatika.edu.my)
                * **Phone / WhatsApp:** `+60 10-706 3623`
                * **Office:** International Student Office (INSO), UGM
                """
            )
            st.link_button("💬 Chat on WhatsApp", "https://wa.me/60107063623", width="stretch")

    with c2:
        with st.container(border=True):
            st.markdown("### 📱 Scan WhatsApp QR")
            if qr_b64:
                st.markdown(
                    f'<div style="text-align:center;padding:8px 0;">'
                    f'<img src="data:image/png;base64,{qr_b64}" '
                    f'style="width:190px;height:190px;object-fit:contain;border-radius:10px;border:1px solid #E2E8F0;padding:6px;" />'
                    f'<p style="font-size:0.85rem;color:#64748B;margin-top:8px;">Scan with WhatsApp to message directly</p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            else:
                st.info("Upload `whatsapp_qr.png` to your GitHub repo to display your QR code here.")
