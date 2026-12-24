import streamlit as st

st.subheader("Single passport check")

tab_manual, tab_paste = st.tabs(["Manual input", "Smart paste"])

with tab_manual:
    col1, col2 = st.columns(2)
    with col1:
        passport_no = st.text_input("Passport number", key="single_manual_passport")
    with col2:
        # আপনার আগে থাকা দেশের লিস্ট (NATIONALITIES বা countries) এখানে ব্যবহার করবেন
        nationality = st.selectbox("Nationality", NATIONALITIES, index=0, key="single_manual_country")

    if st.button("Check EMGS Status", type="primary", key="btn_manual_check"):
        if passport_no.strip():
            # আপনার আগের EMGS চেক করার ফাংশনটি এখানে কল করবেন
            check_emgs_status(passport_no.strip(), nationality)
        else:
            st.warning("দয়া করে পাসপোর্ট নম্বর লিখুন।")

with tab_paste:
    pasted_line = st.text_input(
        "Paste student line (auto-detects passport & country)",
        placeholder="ADEN MOHAMED ABDALAH   P01763127   30 Dec 2026 (5)   SOMALIA",
        key="single_smart_paste"
    )
    if st.button("Check EMGS Status", type="primary", key="btn_paste_check"):
        if pasted_line.strip():
            # আপনার 'Paste list' সেকশনে যে পার্সার ফাংশনটি আগে থেকেই আছে, সেটিই এখানে কল করবেন
            # উদাহরণ: name, passport, country = parse_student_line(pasted_line)
            parsed = parse_student_line(pasted_line.strip())
            if parsed and parsed.get("passport") and parsed.get("country"):
                st.info(f"Detected: **{parsed['passport']}** ({parsed['country']})")
                check_emgs_status(parsed["passport"], parsed["country"])
            else:
                st.error("লাইনটি থেকে পাসপোর্ট নম্বর বা দেশ সঠিকভাবে শনাক্ত করা যায়নি।")
        else:
            st.warning("দয়া করে স্টুডেন্টের লাইনটি পেস্ট করুন।")
