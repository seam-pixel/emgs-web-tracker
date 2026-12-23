"""Page: About Developer & Project Details (Pro Edition with Faded UGM Background)."""
import streamlit as st
from style import img_to_base64


def page_about():
    # Images from GitHub repo
    bg_b64 = img_to_base64("ugm_campus.jpg") or img_to_base64("ugm_campus.png")
    pic_b64 = img_to_base64("profile_pic.png")
    qr_b64 = img_to_base64("whatsapp_qr.png")
    ugm_b64 = img_to_base64("ugm_logo.png")
    inso_b64 = img_to_base64("inso_logo.png")

    # Faded University Campus Background (Only on About page)
    if bg_b64:
        mime = "image/jpeg" if img_to_base64("ugm_campus.jpg") else "image/png"
        st.markdown(
            f"""
            <style>
            .stApp {{
                background:
                    linear-gradient(rgba(248, 250, 252, 0.86), rgba(248, 250, 252, 0.92)),
                    url("data:{mime};base64,{bg_b64}") center/cover fixed no-repeat !important;
            }}
            </style>
            """,
            unsafe_allow_html=True,
        )

    # Profile picture or fallback monogram
    if pic_b64:
        pic_html = (
            f'<img src="data:image/png;base64,{pic_b64}" '
            'style="width:126px;height:126px;border-radius:50%;object-fit:cover;'
            'border:3px solid #8B1515;box-shadow:0 6px 16px rgba(139,21,21,0.2);flex-shrink:0;" />'
        )
    else:
        pic_html = (
            '<div style="width:116px;height:116px;border-radius:50%;background:linear-gradient(135deg,#FEE2E2,#FECACA);'
            'color:#8B1515;display:flex;align-items:center;justify-content:center;'
            'font-size:2.8rem;font-weight:800;border:3px solid #8B1515;flex-shrink:0;'
            'box-shadow:0 6px 16px rgba(139,21,21,0.15);">S</div>'
        )

    ugm_img = (
        f'<img src="data:image/png;base64,{ugm_b64}" style="height:46px;object-fit:contain;" />'
        if ugm_b64 else ""
    )
    inso_img = (
        f'<img src="data:image/png;base64,{inso_b64}" '
        'style="height:54px;width:54px;border-radius:50%;object-fit:cover;'
        'border:2px solid #8B1515;box-shadow:0 3px 10px rgba(139,21,21,0.15);" />'
        if inso_b64 else ""
    )

    # Top Developer Profile Hero Card
    st.markdown(
        f"""
        <div style="
            background:rgba(255,255,255,0.92);
            backdrop-filter:blur(8px);
            border:1px solid #E2E8F0;
            border-top:5px solid #8B1515;
            border-radius:16px;
            padding:28px 32px;
            margin-bottom:22px;
            box-shadow:0 6px 20px rgba(15,23,42,0.06);
            display:flex;
            flex-wrap:wrap;
            align-items:center;
            justify-content:space-between;
            gap:24px;
        ">
            <div style="display:flex;align-items:center;gap:24px;flex-wrap:wrap;flex:1 1 380px;">
                {pic_html}
                <div>
                    <div style="
                        display:inline-block;background:#FEE2E2;color:#8B1515;
                        font-size:0.74rem;font-weight:700;letter-spacing:0.06em;
                        text-transform:uppercase;padding:4px 10px;border-radius:999px;margin-bottom:8px;
                    ">Developer &amp; Creator</div>
                    <h1 style="color:#0F172A;margin:0 0 6px 0;font-size:1.6rem !important;font-weight:800;letter-spacing:-0.02em;">
                        MD NAHID HOSSAIN SEAM
                    </h1>
                    <div style="font-size:0.95rem;line-height:1.75;color:#334155;">
                        🎓 <strong>Bachelor of Computer Science</strong> (2022–2026)<br>
                        🏛️ <strong>Universiti Geomatika Malaysia (UGM)</strong><br>
                        🏢 <strong>International Student Office (INSO)</strong>
                    </div>
                </div>
            </div>
            <div style="display:flex;align-items:center;gap:14px;">
                {ugm_img}
                {inso_img}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2 = st.columns([1.25, 1])

    with c1:
        st.markdown(
            """
            <div style="
                background:rgba(255,255,255,0.94);
                backdrop-filter:blur(6px);
                border:1px solid #E2E8F0;
                border-radius:14px;
                padding:24px 28px;
                box-shadow:0 2px 10px rgba(15,23,42,0.04);
                margin-bottom:14px;
            ">
                <h3 style="margin:0 0 10px 0;color:#8B1515;font-size:1.1rem;font-weight:700;">
                    🎯 Why I Built This App
                </h3>
                <p style="color:#334155;font-size:0.94rem;line-height:1.75;margin:0 0 16px 0;">
                    Manually checking EMGS visa statuses for dozens of international students
                    takes hours every week. I built <strong>INSO EMGS Tracker</strong> to automate bulk
                    status checking, sync results directly with Google Sheets, highlight stuck or
                    expiring visas, and make daily workflow faster and easier for our INSO office team.
                </p>
                <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:20px;">
                    <span style="background:#FEE2E2;color:#991B1B;padding:4px 11px;border-radius:999px;font-size:0.78rem;font-weight:600;">⚡ Auto Bulk Check</span>
                    <span style="background:#DCFCE7;color:#166534;padding:4px 11px;border-radius:999px;font-size:0.78rem;font-weight:600;">📊 Two-Way Sheet Sync</span>
                    <span style="background:#FEF3C7;color:#92400E;padding:4px 11px;border-radius:999px;font-size:0.78rem;font-weight:600;">📑 Multi-Tab Support</span>
                    <span style="background:#E0E7FF;color:#3730A3;padding:4px 11px;border-radius:999px;font-size:0.78rem;font-weight:600;">🚨 Urgent Alerts</span>
                </div>
                <h3 style="margin:0 0 10px 0;color:#8B1515;font-size:1.05rem;font-weight:700;border-top:1px solid #E2E8F0;padding-top:16px;">
                    📧 Direct Contact
                </h3>
                <div style="font-size:0.93rem;line-height:2.0;color:#1E293B;">
                    <div><strong>Email:</strong> <a href="mailto:seam@geomatika.edu.my" style="color:#8B1515;text-decoration:none;font-weight:600;">seam@geomatika.edu.my</a></div>
                    <div><strong>Phone / WhatsApp:</strong> <span style="font-family:monospace;font-weight:600;background:#F1F5F9;padding:2px 6px;border-radius:4px;">+60 10-706 3623</span></div>
                    <div><strong>Office:</strong> International Student Office (INSO), UGM</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.link_button("💬 Chat on WhatsApp", "https://wa.me/60107063623", width="stretch", type="primary")

    with c2:
        if qr_b64:
            qr_body = (
                f'<img src="data:image/png;base64,{qr_b64}" '
                'style="width:200px;height:200px;object-fit:contain;border-radius:12px;'
                'border:1px solid #E2E8F0;padding:8px;background:#FFFFFF;" />'
                '<p style="font-size:0.86rem;color:#64748B;margin:12px 0 0 0;">'
                'Scan with WhatsApp camera to message directly</p>'
            )
        else:
            qr_body = (
                '<div style="padding:36px 16px;background:#F8FAFC;border:1px dashed #CBD5E1;border-radius:12px;color:#64748B;font-size:0.88rem;">'
                'Upload <code>whatsapp_qr.png</code> to your GitHub repo to display your QR code here.'
                '</div>'
            )

        st.markdown(
            f"""
            <div style="
                background:rgba(255,255,255,0.94);
                backdrop-filter:blur(6px);
                border:1px solid #E2E8F0;
                border-radius:14px;
                padding:24px 26px;
                box-shadow:0 2px 10px rgba(15,23,42,0.04);
                text-align:center;
            ">
                <h3 style="margin:0 0 16px 0;color:#0F172A;font-size:1.1rem;font-weight:700;">
                    📱 Scan WhatsApp QR
                </h3>
                {qr_body}
            </div>
            """,
            unsafe_allow_html=True,
        )
