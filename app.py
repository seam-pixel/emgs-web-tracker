import streamlit as st
import pandas as pd
import re
import shutil
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service

# পেজ কনফিগারেশন
st.set_page_config(page_title="EMGS Tracker Pro", page_icon="🎓", layout="wide")

# কাস্টম CSS (EMGS হিস্ট্রি টেবিল ও ওয়েবসাইটের ডিজাইন)
st.markdown("""
    <style>
    .emgs-history-header {
        background-color: #c80028;
        color: white;
        padding: 10px 15px;
        font-weight: bold;
        font-size: 16px;
        border-radius: 5px 5px 0 0;
        margin-top: 15px;
    }
    .emgs-table {
        width: 100%;
        border-collapse: collapse;
        margin-bottom: 20px;
        font-family: sans-serif;
        box-shadow: 0 2px 6px rgba(0,0,0,0.1);
    }
    .emgs-table th {
        background-color: #6ab023;
        color: white;
        padding: 10px;
        text-align: left;
        border: 1px solid #ddd;
    }
    .emgs-table td {
        padding: 10px;
        border: 1px solid #ddd;
        background-color: #ffffff;
        color: #222;
    }
    .emgs-table tr:nth-child(even) td {
        background-color: #f9f9f9;
    }
    </style>
""", unsafe_allow_html=True)

# --- ব্রাউজার ক্যাশ করা (যাতে প্রতিবার ব্রাউজার ওপেন হতে দেরি না হয়) ---
@st.cache_resource
def get_cached_driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.page_load_strategy = "eager"  # দ্রুত লোড হওয়ার জন্য

    chrome_path = shutil.which("chromium") or shutil.which("chromium-browser")
    driver_path = shutil.which("chromedriver")

    if chrome_path:
        options.binary_location = chrome_path

    if driver_path:
        service = Service(driver_path)
        return webdriver.Chrome(service=service, options=options)
    else:
        return webdriver.Chrome(options=options)


def get_driver():
    """ক্যাশ করা ড্রাইভার কাজ না করলে নতুন করে তৈরি করবে"""
    try:
        driver = get_cached_driver()
        _ = driver.current_url
        return driver
    except Exception:
        st.cache_resource.clear()
        return get_cached_driver()


# --- হেল্পার ফাংশনসমূহ ---

def normalize_pct(val):
    """Excel-এর 1, 0.9, 0.7 ইত্যাদি মানকে 100%, 90%, 70% এ রূপান্তর"""
    s = str(val).strip()
    if not s or s.lower() in ["nan", "none", "nat"]:
        return ""
    if s.endswith("%"):
        return s
    try:
        num = float(s)
        if 0 < num <= 1:
            return f"{int(round(num * 100))}%"
        elif 1 < num <= 100:
            return f"{int(round(num))}%"
    except ValueError:
        pass
    return s


def determine_color(pct_str, status_str):
    """পার্সেন্টেজ ও স্ট্যাটাস অনুযায়ী Green / Yellow / Red নির্ধারণ"""
    pct_str = str(pct_str).strip()
    status_lower = str(status_str).lower()

    if any(k in pct_str.lower() for k in ["not found", "error", "missing"]) or any(k in status_lower for k in ["rejected", "check manually", "no record"]):
        return "🔴 Red"

    num_match = re.search(r"(\d{1,3})", pct_str)
    if num_match:
        val = int(num_match.group(1))
        if val >= 70 or "approved" in status_lower or "issued" in status_lower or "completed" in status_lower or "ready" in status_lower:
            return "🟢 Green"
        elif 1 <= val < 70:
            return "🟡 Yellow"

    return "⚪ Pending"


def render_donut_chart(pct_str):
    """EMGS স্টাইলের গোল প্রগ্রেস ডোনাট চার্ট"""
    num_match = re.search(r"(\d{1,3})", str(pct_str))
    val = int(num_match.group(1)) if num_match else 0
    val = max(0, min(100, val))

    if val >= 70:
        ring_color = "#00802b"
    elif val > 0:
        ring_color = "#e69900"
    else:
        ring_color = "#cc0000"

    radius = 65
    circumference = 2 * 3.14159 * radius
    stroke_dashoffset = circumference * (1 - val / 100)

    svg = f"""
    <div style="display:flex; flex-direction:column; align-items:center; justify-content:center; padding:10px;">
        <div style="font-size:20px; color:#555; margin-bottom:10px; font-weight:500;">Application Status</div>
        <svg width="180" height="180" viewBox="0 0 180 180">
            <circle cx="90" cy="90" r="{radius}" fill="#f0f0f0" stroke="#9ea4a8" stroke-width="24"/>
            <circle cx="90" cy="90" r="{radius}" fill="none" stroke="{ring_color}" stroke-width="24"
                stroke-dasharray="{circumference}" stroke-dashoffset="{stroke_dashoffset}"
                transform="rotate(-90 90 90)" stroke-linecap="butt"/>
            <text x="90" y="98" text-anchor="middle" font-size="34" font-weight="bold" fill="#111">{val}%</text>
        </svg>
    </div>
    """
    return svg


def check_emgs_single(driver, wait, passport, nationality):
    """একজন স্টুডেন্টের EMGS স্ট্যাটাস, নাম, পাসপোর্ট, হিস্ট্রি ও সর্বশেষ তারিখ বের করা"""
    passport = str(passport).strip()
    nationality = str(nationality).strip()

    if nationality.upper() == "BGD":
        nationality = "Bangladesh"

    empty_res = {
        "pct": "Missing Data",
        "status": "Check Passport/Nationality",
        "color": "🔴 Red",
        "last_update_date": "",
        "full_name": "N/A",
        "doc_no": passport,
        "history": []
    }

    if not passport or not nationality or passport.lower() == "nan" or nationality.lower() == "nan":
        return empty_res

    try:
        driver.get("https://visa.educationmalaysia.gov.my/emgs/application/searchForm/")

        pass_input = wait.until(EC.presence_of_element_located((By.ID, "travel_doc_no")))
        pass_input.clear()
        pass_input.send_keys(passport)

        nat_select = Select(driver.find_element(By.ID, "nationality"))
        try:
            nat_select.select_by_visible_text(nationality.title())
        except Exception:
            empty_res["pct"] = "Error"
            empty_res["status"] = f"Invalid Nationality: {nationality}"
            return empty_res

        checkbox = driver.find_element(By.CSS_SELECTOR, "input[type='checkbox']")
        if not checkbox.is_selected():
            driver.execute_script("arguments[0].click();", checkbox)

        submit_btn = driver.find_element(
            By.XPATH,
            "//form//button | //form//input[@type='submit'] | (//*[contains(text(),'Track My Application')])[last()]"
        )
        driver.execute_script("arguments[0].click();", submit_btn)

        # জোর করে sleep না দিয়ে রেজাল্ট পেজ আসা পর্যন্ত অপেক্ষা (খুব দ্রুত কাজ করবে)
        wait.until(lambda d: "%" in d.find_element(By.TAG_NAME, "body").text or "no record" in d.find_element(By.TAG_NAME, "body").text.lower() or "not found" in d.find_element(By.TAG_NAME, "body").text.lower())

        page_text = driver.find_element(By.TAG_NAME, "body").text

        # Full Name ও Travel Document Number বের করা
        name_match = re.search(r"Full\s*Name\s*:\s*([^\n]+)", page_text, re.IGNORECASE)
        full_name = name_match.group(1).strip() if name_match else "N/A"

        doc_match = re.search(r"Travel\s*Document\s*Number\s*:\s*([^\n]+)", page_text, re.IGNORECASE)
        doc_no = doc_match.group(1).strip() if doc_match else passport

        # Application Progress History টেবিল থেকে ডেটা (innerText/textContent ব্যবহার করে)
        history_rows = []
        try:
            rows = driver.find_elements(By.XPATH, "//table//tbody/tr")
            for r in rows:
                tds = r.find_elements(By.TAG_NAME, "td")
                if len(tds) >= 3:
                    d_txt = (tds[0].get_attribute("innerText") or tds[0].get_attribute("textContent") or "").strip()
                    s_txt = (tds[1].get_attribute("innerText") or tds[1].get_attribute("textContent") or "").strip()
                    r_txt = (tds[2].get_attribute("innerText") or tds[2].get_attribute("textContent") or "").strip()
                    if d_txt or s_txt or r_txt:
                        history_rows.append({"Date": d_txt, "Status": s_txt, "Remark": r_txt})
        except Exception:
            pass

        # Date কলামের প্রথম (সর্বশেষ) তারিখ
        last_update_date = history_rows[0]["Date"] if history_rows else ""

        if "%" in page_text:
            pct_match = re.search(r"(\d{1,3}%)", page_text)
            pct = pct_match.group(1) if pct_match else "N/A"

            status_match = re.search(r"Application\s*Status\s*:\s*\n?\s*([^\n]+)", page_text, re.IGNORECASE)
            if status_match:
                status = status_match.group(1).strip()
            elif history_rows:
                status = history_rows[0]["Status"]
            else:
                status = "Check Manually"

            color = determine_color(pct, status)
            return {
                "pct": pct,
                "status": status,
                "color": color,
                "last_update_date": last_update_date,
                "full_name": full_name,
                "doc_no": doc_no,
                "history": history_rows
            }
        else:
            return {
                "pct": "Not Found",
                "status": "No record found",
                "color": "🔴 Red",
                "last_update_date": "",
                "full_name": "N/A",
                "doc_no": passport,
                "history": []
            }

    except Exception as e:
        return {
            "pct": "Error",
            "status": str(e)[:60],
            "color": "🔴 Red",
            "last_update_date": "",
            "full_name": "N/A",
            "doc_no": passport,
            "history": []
        }


def style_row(row):
    """শিটকে উজ্জ্বল ও কালারফুল করা"""
    color = str(row.get("Color", ""))
    if "Green" in color:
        return ["background-color: #a8e6cf; color: #0b5345; font-weight: 600;"] * len(row)
    elif "Yellow" in color:
        return ["background-color: #ffe082; color: #7e5109; font-weight: 600;"] * len(row)
    elif "Red" in color:
        return ["background-color: #ffab91; color: #78281f; font-weight: 600;"] * len(row)
    return ["background-color: #e3f2fd; color: #154360;"] * len(row)


# --- সেশন স্টেট ---
if "df" not in st.session_state:
    st.session_state.df = pd.DataFrame([
        {
            "Student Name": "Sample Student",
            "Passport No": "A12345678",
            "Nationality": "BGD",
            "EMGS %": "",
            "Status": "",
            "LAST UPDATE DATE": "",
            "Color": "⚪ Pending",
            "Verify Link": "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        }
    ])


# --- সাইডবার ---
st.sidebar.title("🎓 EMGS Controls")

uploaded_file = st.sidebar.file_uploader("Upload Excel or CSV", type=["csv", "xlsx"])
if uploaded_file is not None:
    if st.sidebar.button("Load Uploaded File"):
        if uploaded_file.name.endswith(".csv"):
            new_df = pd.read_csv(uploaded_file)
        else:
            new_df = pd.read_excel(uploaded_file)

        # অটোমেটিক কলাম চিনে নেওয়া
        rename_map = {}
        for col in new_df.columns:
            c_up = str(col).strip().upper()
            if c_up in ["NAME", "STUDENT", "STUDENT NAME"]:
                rename_map[col] = "Student Name"
            elif c_up in ["PASSPORT", "PASSPORT NO", "PASSPORT NUMBER", "DOC NO"]:
                rename_map[col] = "Passport No"
            elif "NATIONAL" in c_up or c_up in ["COUNTRY", "NAT"]:
                rename_map[col] = "Nationality"
            elif "EMGS" in c_up:
                rename_map[col] = "EMGS %"
            elif "STATUS" in c_up:
                rename_map[col] = "Status"
            elif "UPDATE" in c_up and "DATE" in c_up:
                rename_map[col] = "LAST UPDATE DATE"

        new_df = new_df.rename(columns=rename_map)
        new_df = new_df.loc[:, ~new_df.columns.str.contains('^Unnamed')]

        for col in ["Student Name", "Passport No", "Nationality", "EMGS %", "Status", "LAST UPDATE DATE", "Color"]:
            if col not in new_df.columns:
                new_df[col] = ""

        # পার্সেন্টেজ (1 -> 100%, 0.9 -> 90%, 0.7 -> 70%) ও কালার অটোমেটিক ঠিক করা
        new_df["EMGS %"] = new_df["EMGS %"].apply(normalize_pct)
        new_df["Color"] = new_df.apply(lambda r: determine_color(r["EMGS %"], r["Status"]), axis=1)
        new_df["Verify Link"] = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"

        st.session_state.df = new_df
        st.sidebar.success("File loaded & colors applied!")

st.sidebar.markdown("---")
st.sidebar.subheader("🔍 Filter & Search")
search_query = st.sidebar.text_input("Search Name or Passport")
color_filter = st.sidebar.selectbox("Filter by Color", ["All", "🟢 Green", "🟡 Yellow", "🔴 Red", "⚪ Pending"])
pct_filter = st.sidebar.text_input("Filter by EMGS % (e.g. 100% or 70%)")

st.sidebar.markdown("---")
st.sidebar.subheader("⚡ Batch Actions")
check_all_btn = st.sidebar.button("🚀 Check All Pending", use_container_width=True)
recheck_red_btn = st.sidebar.button("🔄 Re-check Only Red/Failed", use_container_width=True)


# --- ব্যাচ চেকিং ---
def run_batch_check(mode="pending"):
    df = st.session_state.df.copy()
    indices_to_check = []

    for idx, row in df.iterrows():
        pct = str(row.get("EMGS %", "")).strip()
        status = str(row.get("Status", "")).strip()
        color = str(row.get("Color", "")).strip()

        if mode == "pending":
            if "100%" in pct and status and status != "Check Manually":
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

            res = check_emgs_single(driver, wait, passport, nationality)
            df.at[idx, "EMGS %"] = res["pct"]
            df.at[idx, "Status"] = res["status"]
            df.at[idx, "Color"] = res["color"]
            if res["last_update_date"]:
                df.at[idx, "LAST UPDATE DATE"] = res["last_update_date"]

            st.session_state.df = df
            progress_bar.progress((i + 1) / total)

        status_text.success("All selected students checked successfully!")
    except Exception as e:
        status_text.error(f"Browser error: {e}")


# --- মূল ওয়েবসাইট ---
st.title("🎓 EMGS Visa Status Tracker Dashboard")

tab1, tab2, tab3 = st.tabs(["📊 Dashboard & Tracker", "📝 Edit / Add Students", "🔍 Quick Single Check"])

# ট্যাব ১: ড্যাশবোর্ড
with tab1:
    if check_all_btn:
        run_batch_check(mode="pending")
    if recheck_red_btn:
        run_batch_check(mode="red")

    df_current = st.session_state.df.copy()

    total_students = len(df_current)
    count_100 = df_current["EMGS %"].astype(str).str.contains("100").sum()
    count_70 = df_current["EMGS %"].astype(str).str.contains("70").sum()
    count_green = df_current["Color"].astype(str).str.contains("Green").sum()
    count_yellow = df_current["Color"].astype(str).str.contains("Yellow").sum()
    count_red = df_current["Color"].astype(str).str.contains("Red").sum()

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Total", total_students)
    c2.metric("100%", count_100)
    c3.metric("70%", count_70)
    c4.metric("🟢 Green", count_green)
    c5.metric("🟡 Yellow", count_yellow)
    c6.metric("🔴 Red", count_red)

    st.subheader("📈 Progress Breakdown")
    chart_data = df_current["EMGS %"].replace("", "Pending").value_counts().reset_index()
    chart_data.columns = ["EMGS %", "Count"]
    st.bar_chart(chart_data.set_index("EMGS %"))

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

    st.subheader("📋 Colorful Student Status Sheet")
    styled_df = filtered_df.style.apply(style_row, axis=1)
    st.dataframe(
        styled_df,
        use_container_width=True,
        column_config={
            "Verify Link": st.column_config.LinkColumn("Direct Link", display_text="Verify on EMGS")
        }
    )

    csv_data = filtered_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="⬇️ Download Filtered Results (CSV)",
        data=csv_data,
        file_name=f"emgs_results_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv"
    )

# ট্যাব ২: বিল্ট-ইন শিট
with tab2:
    st.subheader("📝 Edit or Paste Student Details")
    edited_df = st.data_editor(
        st.session_state.df,
        num_rows="dynamic",
        use_container_width=True
    )
    if st.button("💾 Save Sheet Changes"):
        edited_df["EMGS %"] = edited_df["EMGS %"].apply(normalize_pct)
        edited_df["Color"] = edited_df.apply(lambda r: determine_color(r["EMGS %"], r["Status"]), axis=1)
        edited_df["Verify Link"] = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        st.session_state.df = edited_df
        st.success("শিট সফলভাবে সেভ হয়েছে এবং কালার আপডেট হয়েছে!")

# ট্যাব ৩: ম্যানুয়াল সিঙ্গেল চেক (Donut Chart + Full Name + Doc No + History Table)
with tab3:
    st.subheader("🔍 Quick Single Student Check")
    with st.form("single_check_form"):
        col1, col2 = st.columns(2)
        s_pass = col1.text_input("Passport Number *")
        s_nat = col2.text_input("Nationality (e.g. Bangladesh or BGD) *", value="Bangladesh")
        submit_single = st.form_submit_button("Check Now")

    if submit_single:
        if not s_pass or not s_nat:
            st.warning("দয়া করে পাসপোর্ট নম্বর এবং ন্যাশনালিটি দিন।")
        else:
            with st.spinner(f"Checking {s_pass}..."):
                try:
                    driver = get_driver()
                    wait = WebDriverWait(driver, 15)
                    res = check_emgs_single(driver, wait, s_pass, s_nat)

                    st.success(f"Result for **{s_pass}** ({s_nat}):")

                    # বামে ডোনাট চার্ট, ডানে মূল তথ্য (Full Name ও Travel Document Number সহ)
                    left_col, right_col = st.columns([1, 2])
                    with left_col:
                        st.markdown(render_donut_chart(res["pct"]), unsafe_allow_html=True)
                    with right_col:
                        st.markdown(f"### Current Status: `{res['status']}`")
                        st.markdown(f"**Color Tag:** {res['color']}")
                        st.markdown(f"**Full Name:** `{res['full_name']}`")
                        st.markdown(f"**Travel Document Number:** `{res['doc_no']}`")

                    # Application Progress History টেবিল
                    st.markdown('<div class="emgs-history-header">▼ Application Progress History</div>', unsafe_allow_html=True)
                    if res["history"]:
                        table_html = '<table class="emgs-table"><thead><tr><th>Date</th><th>Status</th><th>Remark</th></tr></thead><tbody>'
                        for row in res["history"]:
                            table_html += f'<tr><td><b>{row["Date"]}</b></td><td>{row["Status"]}</td><td>{row["Remark"]}</td></tr>'
                        table_html += '</tbody></table>'
                        st.markdown(table_html, unsafe_allow_html=True)
                    else:
                        st.info("কোনো বিস্তারিত হিস্ট্রি পাওয়া যায়নি (অথবা পাসপোর্ট/ন্যাশনালিটি চেক করুন)।")

                except Exception as e:
                    st.error(f"Error checking student: {e}")
