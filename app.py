import streamlit as st
import pandas as pd
import re
import time
import shutil
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service

# পেজ কনফিগারেশন
st.set_page_config(page_title="EMGS Tracker Dashboard", page_icon="🎓", layout="wide")

# --- হেল্পার ফাংশনসমূহ ---

def get_driver():
    """Streamlit Cloud এবং লোকাল পিসি উভয়েই কাজ করার মতো Headless Chrome সেটআপ"""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")

    # Streamlit Cloud (Linux)-এ সিস্টেম chromium থাকলে সেটি ব্যবহার করবে
    chrome_path = shutil.which("chromium") or shutil.which("chromium-browser")
    driver_path = shutil.which("chromedriver")

    if chrome_path:
        options.binary_location = chrome_path

    if driver_path:
        service = Service(driver_path)
        return webdriver.Chrome(service=service, options=options)
    else:
        return webdriver.Chrome(options=options)


def determine_color(pct_str, status_str):
    """পার্সেন্টেজ ও স্ট্যাটাস অনুযায়ী Green / Yellow / Red নির্ধারণ"""
    pct_str = str(pct_str).strip()
    status_lower = str(status_str).lower()

    if "not found" in pct_str.lower() or "error" in pct_str.lower() or "rejected" in status_lower or "check manually" in status_lower:
        return "🔴 Red"

    num_match = re.search(r"(\d{1,3})", pct_str)
    if num_match:
        val = int(num_match.group(1))
        if val >= 70 or "approved" in status_lower or "issued" in status_lower:
            return "🟢 Green"
        elif 1 <= val < 70:
            return "🟡 Yellow"

    return "⚪ Pending"


def check_emgs_single(driver, wait, passport, nationality):
    """একজন স্টুডেন্টের EMGS স্ট্যাটাস চেক করার মূল লজিক"""
    passport = str(passport).strip()
    nationality = str(nationality).strip()

    if nationality.upper() == "BGD":
        nationality = "Bangladesh"

    now_str = datetime.now().strftime("%d %b %Y, %I:%M %p")

    if not passport or not nationality:
        return "Missing Data", "Check Passport/Nationality", "🔴 Red", now_str

    try:
        driver.get("https://visa.educationmalaysia.gov.my/emgs/application/searchForm/")

        pass_input = wait.until(EC.presence_of_element_located((By.ID, "travel_doc_no")))
        pass_input.clear()
        pass_input.send_keys(passport)

        nat_select = Select(driver.find_element(By.ID, "nationality"))
        try:
            nat_select.select_by_visible_text(nationality.title())
        except Exception:
            return "Error", f"Invalid Nationality: {nationality}", "🔴 Red", now_str

        checkbox = driver.find_element(By.CSS_SELECTOR, "input[type='checkbox']")
        if not checkbox.is_selected():
            driver.execute_script("arguments[0].click();", checkbox)

        submit_btn = driver.find_element(
            By.XPATH,
            "//form//button | //form//input[@type='submit'] | (//*[contains(text(),'Track My Application')])[last()]"
        )
        driver.execute_script("arguments[0].click();", submit_btn)

        time.sleep(3)
        page_text = driver.find_element(By.TAG_NAME, "body").text

        if "%" in page_text:
            pct_match = re.search(r"(\d{1,3}%)", page_text)
            pct = pct_match.group(1) if pct_match else "N/A"

            status_match = re.search(r"Application\s*Status\s*:\s*\n?\s*([^\n]+)", page_text, re.IGNORECASE)
            if status_match:
                status = status_match.group(1).strip()
            else:
                try:
                    status = driver.find_element(By.XPATH, "//table//tbody/tr[1]/td[2]").text.strip()
                except Exception:
                    status = "Check Manually"

            color = determine_color(pct, status)
            return pct, status, color, now_str
        else:
            return "Not Found", "No record found", "🔴 Red", now_str

    except Exception as e:
        return "Error", str(e)[:60], "🔴 Red", now_str


def style_row(row):
    """টেবিলের প্রতিটি সারি (Row) রঙিন করার ফাংশন"""
    color = str(row.get("Color", ""))
    if "Green" in color:
        return ["background-color: #d4edda; color: #155724;"] * len(row)
    elif "Yellow" in color:
        return ["background-color: #fff3cd; color: #856404;"] * len(row)
    elif "Red" in color:
        return ["background-color: #f8d7da; color: #721c24;"] * len(row)
    return [""] * len(row)


# --- সেশন স্টেট (অ্যাপের বিল্ট-ইন শিট) ---
if "df" not in st.session_state:
    st.session_state.df = pd.DataFrame([
        {
            "Student Name": "Sample Student",
            "Passport No": "A12345678",
            "Nationality": "BGD",
            "EMGS %": "",
            "Status": "",
            "Color": "⚪ Pending",
            "Last Checked": "",
            "Verify Link": "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        }
    ])


# --- সাইডবার (ফাইল আপলোড, সার্চ, ফিল্টার ও অ্যাকশন) ---
st.sidebar.title("🎓 EMGS Controls")

uploaded_file = st.sidebar.file_uploader("Upload Excel or CSV", type=["csv", "xlsx"])
if uploaded_file is not None:
    if st.sidebar.button("Load Uploaded File"):
        if uploaded_file.name.endswith(".csv"):
            new_df = pd.read_csv(uploaded_file)
        else:
            new_df = pd.read_excel(uploaded_file)

        # প্রয়োজনীয় কলামগুলো নিশ্চিত করা
        for col in ["Student Name", "Passport No", "Nationality", "EMGS %", "Status", "Color", "Last Checked"]:
            if col not in new_df.columns:
                new_df[col] = "" if col != "Color" else "⚪ Pending"
        new_df["Verify Link"] = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        st.session_state.df = new_df
        st.sidebar.success("File loaded successfully!")

st.sidebar.markdown("---")
st.sidebar.subheader("🔍 Filter & Search")
search_query = st.sidebar.text_input("Search Name or Passport")
color_filter = st.sidebar.selectbox("Filter by Color", ["All", "🟢 Green", "🟡 Yellow", "🔴 Red", "⚪ Pending"])
pct_filter = st.sidebar.text_input("Filter by EMGS % (e.g. 100% or 70%)")

st.sidebar.markdown("---")
st.sidebar.subheader("⚡ Batch Actions")
check_all_btn = st.sidebar.button("🚀 Check All Pending", use_container_width=True)
recheck_red_btn = st.sidebar.button("🔄 Re-check Only Red/Failed", use_container_width=True)


# --- মূল ব্যাচ চেকিং প্রসেস ---
def run_batch_check(mode="pending"):
    df = st.session_state.df.copy()
    indices_to_check = []

    for idx, row in df.iterrows():
        pct = str(row.get("EMGS %", "")).strip()
        status = str(row.get("Status", "")).strip()
        color = str(row.get("Color", "")).strip()

        if mode == "pending":
            if "100" in pct and status and status != "Check Manually":
                continue
            indices_to_check.append(idx)
        elif mode == "red":
            if "Red" in color or "Check Manually" in status:
                indices_to_check.append(idx)

    if not indices_to_check:
        st.info("চেক করার মতো কোনো নতুন স্টুডেন্ট নেই!")
        return

    progress_bar = st.progress(0)
    status_text = st.empty()

    try:
        driver = get_driver()
        wait = WebDriverWait(driver, 15)

        total = len(indices_to_check)
        for i, idx in enumerate(indices_to_check):
            passport = df.at[idx, "Passport No"]
            nationality = df.at[idx, "Nationality"]
            status_text.info(f"Checking ({i+1}/{total}): {passport} ({nationality})...")

            pct, status, color, now_str = check_emgs_single(driver, wait, passport, nationality)
            df.at[idx, "EMGS %"] = pct
            df.at[idx, "Status"] = status
            df.at[idx, "Color"] = color
            df.at[idx, "Last Checked"] = now_str

            st.session_state.df = df
            progress_bar.progress((i + 1) / total)

        driver.quit()
        status_text.success("All selected students checked successfully!")
    except Exception as e:
        status_text.error(f"Browser error: {e}")


# --- মূল ওয়েবসাইট টাইটেল ও ট্যাবসমূহ ---
st.title("🎓 EMGS Visa Status Tracker Dashboard")

tab1, tab2, tab3 = st.tabs(["📊 Dashboard & Tracker", "📝 Edit / Add Students", "🔍 Quick Single Check"])

# ট্যাব ১: ড্যাশবোর্ড ও লাইভ ট্র্যাকার
with tab1:
    if check_all_btn:
        run_batch_check(mode="pending")
    if recheck_red_btn:
        run_batch_check(mode="red")

    df_current = st.session_state.df.copy()

    # KPI Metric Cards
    total_students = len(df_current)
    count_100 = df_current["EMGS %"].astype(str).str.contains("100").sum()
    count_70 = df_current["EMGS %"].astype(str).str.contains("70").sum()
    count_green = df_current["Color"].astype(str).str.contains("Green").sum()
    count_yellow = df_current["Color"].astype(str).str.contains("Yellow").sum()
    count_red = df_current["Color"].astype(str).str.contains("Red").sum()

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Total Students", total_students)
    c2.metric("100% Complete", count_100)
    c3.metric("70% Stage", count_70)
    c4.metric("🟢 Green", count_green)
    c5.metric("🟡 Yellow", count_yellow)
    c6.metric("🔴 Red", count_red)

    # Bar Chart
    st.subheader("📈 Progress Breakdown")
    chart_data = df_current["EMGS %"].replace("", "Pending").value_counts().reset_index()
    chart_data.columns = ["EMGS %", "Count"]
    st.bar_chart(chart_data.set_index("EMGS %"))

    # ফিল্টারিং লজিক
    filtered_df = df_current.copy()
    if search_query:
        q = search_query.lower()
        filtered_df = filtered_df[
            filtered_df["Student Name"].astype(str).str.lower().str.contains(q) |
            filtered_df["Passport No"].astype(str).str.lower().str.contains(q)
        ]
    if color_filter != "All":
        filtered_df = filtered_df[filtered_df["Color"] == color_filter]
    if pct_filter:
        filtered_df = filtered_df[filtered_df["EMGS %"].astype(str).str.contains(pct_filter.strip())]

    # রঙিন রেজাল্ট টেবিল
    st.subheader("📋 Student Status Sheet")
    styled_df = filtered_df.style.apply(style_row, axis=1)
    st.dataframe(
        styled_df,
        use_container_width=True,
        column_config={
            "Verify Link": st.column_config.LinkColumn("Direct EMGS Link", display_text="Verify on EMGS")
        }
    )

    # ডাউনলোড বাটন (ফিল্টার করা ডেটা)
    csv_data = filtered_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="⬇️ Download Filtered Results (CSV)",
        data=csv_data,
        file_name=f"emgs_results_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv"
    )

# ট্যাব ২: বিল্ট-ইন এডিটেবল শিট
with tab2:
    st.subheader("📝 Edit or Paste Student Details")
    st.info("নিচের টেবিলে সরাসরি নতুন স্টুডেন্টের নাম, পাসপোর্ট নম্বর ও ন্যাশনালিটি লিখতে বা Excel থেকে কপি-পেস্ট করতে পারবেন।")
    edited_df = st.data_editor(
        st.session_state.df,
        num_rows="dynamic",
        use_container_width=True
    )
    if st.button("💾 Save Sheet Changes"):
        edited_df["Verify Link"] = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        st.session_state.df = edited_df
        st.success("শিট সফলভাবে সেভ হয়েছে! এখন সাইডবার থেকে 'Check All Pending' বাটনে ক্লিক করুন।")

# ট্যাব ৩: ম্যানুয়াল সিঙ্গেল চেক
with tab3:
    st.subheader("🔍 Quick Single Student Check")
    with st.form("single_check_form"):
        col1, col2, col3 = st.columns(3)
        s_name = col1.text_input("Student Name (Optional)")
        s_pass = col2.text_input("Passport Number *")
        s_nat = col3.text_input("Nationality (e.g. Bangladesh or BGD) *", value="Bangladesh")
        submit_single = st.form_submit_button("Check Now")

    if submit_single:
        if not s_pass or not s_nat:
            st.warning("দয়া করে পাসপোর্ট নম্বর এবং ন্যাশনালিটি দিন।")
        else:
            with st.spinner(f"Checking {s_pass}..."):
                try:
                    driver = get_driver()
                    wait = WebDriverWait(driver, 15)
                    pct, status, color, now_str = check_emgs_single(driver, wait, s_pass, s_nat)
                    driver.quit()

                    st.success(f"Result for **{s_pass}**:")
                    r1, r2, r3 = st.columns(3)
                    r1.metric("EMGS %", pct)
                    r2.metric("Status", status)
                    r3.metric("Color Tag", color)

                    # মূল শিটে যোগ করার অপশন
                    if st.button("➕ Add this student to main sheet"):
                        new_row = pd.DataFrame([{
                            "Student Name": s_name or "N/A",
                            "Passport No": s_pass,
                            "Nationality": s_nat,
                            "EMGS %": pct,
                            "Status": status,
                            "Color": color,
                            "Last Checked": now_str,
                            "Verify Link": "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
                        }])
                        st.session_state.df = pd.concat([st.session_state.df, new_row], ignore_index=True)
                        st.toast("মূল শিটে যোগ করা হয়েছে!")
                except Exception as e:
                    st.error(f"Error checking student: {e}")