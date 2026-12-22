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
st.set_page_config(page_title="EMGS Tracker Pro", page_icon="🎓", layout="wide")

# কাস্টম CSS (ওয়েবসাইট আরও কালারফুল ও সুন্দর করার জন্য)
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

# --- হেল্পার ফাংশনসমূহ ---

def get_driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")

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
    pct_str = str(pct_str).strip()
    status_lower = str(status_str).lower()

    if any(k in pct_str.lower() for k in ["not found", "error", "missing"]) or any(k in status_lower for k in ["rejected", "check manually", "no record"]):
        return "🔴 Red"

    num_match = re.search(r"(\d{1,3})", pct_str)
    if num_match:
        val = int(num_match.group(1))
        if val >= 70 or "approved" in status_lower or "issued" in status_lower:
            return "🟢 Green"
        elif 1 <= val < 70:
            return "🟡 Yellow"

    return "⚪ Pending"


def render_donut_chart(pct_str):
    """একদম EMGS ওয়েবসাইটের মতো গোল প্রগ্রেস ডোনাট চার্ট"""
    num_match = re.search(r"(\d{1,3})", str(pct_str))
    val = int(num_match.group(1)) if num_match else 0
    val = max(0, min(100, val))

    # পার্সেন্টেজ অনুযায়ী রিং-এর রঙ
    if val >= 70:
        ring_color = "#00802b"  # গাঢ় সবুজ
    elif val > 0:
        ring_color = "#e69900"  # উজ্জ্বল হলুদ/কমলা
    else:
        ring_color = "#cc0000"  # লাল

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


def check_emgs_single(driver, wait, passport, nationality, return_history=False):
    """স্টুডেন্টের EMGS স্ট্যাটাস এবং হিস্ট্রি টেবিল বের করার লজিক"""
    passport = str(passport).strip()
    nationality = str(nationality).strip()

    if nationality.upper() == "BGD":
        nationality = "Bangladesh"

    now_str = datetime.now().strftime("%d %b %Y, %I:%M %p")

    if not passport or not nationality or passport.lower() == "nan" or nationality.lower() == "nan":
        if return_history:
            return "Missing Data", "Check Passport/Nationality", "🔴 Red", now_str, []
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
            if return_history:
                return "Error", f"Invalid Nationality: {nationality}", "🔴 Red", now_str, []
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

        history_rows = []
        if return_history:
            try:
                rows = driver.find_elements(By.XPATH, "//table//tbody/tr")
                for r in rows:
                    cols = [td.text.strip() for td in r.find_elements(By.TAG_NAME, "td")]
                    if len(cols) >= 3:
                        history_rows.append({"Date": cols[0], "Status": cols[1], "Remark": cols[2]})
            except Exception:
                pass

        if "%" in page_text:
            pct_match = re.search(r"(\d{1,3}%)", page_text)
            pct = pct_match.group(1) if pct_match else "N/A"

            status_match = re.search(r"Application\s*Status\s*:\s*\n?\s*([^\n]+)", page_text, re.IGNORECASE)
            if status_match:
                status = status_match.group(1).strip()
            elif history_rows:
                status = history_rows[0]["Status"]
            else:
                try:
                    status = driver.find_element(By.XPATH, "//table//tbody/tr[1]/td[2]").text.strip()
                except Exception:
                    status = "Check Manually"

            color = determine_color(pct, status)
            if return_history:
                return pct, status, color, now_str, history_rows
            return pct, status, color, now_str
        else:
            if return_history:
                return "Not Found", "No record found", "🔴 Red", now_str, []
            return "Not Found", "No record found", "🔴 Red", now_str

    except Exception as e:
        if return_history:
            return "Error", str(e)[:60], "🔴 Red", now_str, []
        return "Error", str(e)[:60], "🔴 Red", now_str


def style_row(row):
    """শিটকে ফ্যাকাশে না রেখে উজ্জ্বল ও কালারফুল করার ফাংশন"""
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
            "Color": "⚪ Pending",
            "Last Checked": "",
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

        new_df = new_df.rename(columns=rename_map)
        new_df = new_df.loc[:, ~new_df.columns.str.contains('^Unnamed')]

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


# --- ব্যাচ চেকিং ---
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

            pct, status, color, now_str = check_emgs_single(driver, wait, passport, nationality, return_history=False)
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
        edited_df["Verify Link"] = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
        st.session_state.df = edited_df
        st.success("শিট সফলভাবে সেভ হয়েছে!")

# ট্যাব ৩: ম্যানুয়াল সিঙ্গেল চেক (Donut Chart + Progress History সহ)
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
                    pct, status, color, now_str, history_rows = check_emgs_single(
                        driver, wait, s_pass, s_nat, return_history=True
                    )
                    driver.quit()

                    st.success(f"Result for **{s_pass}** ({s_nat}):")

                    # বামে ডোনাট চার্ট, ডানে মূল তথ্য
                    left_col, right_col = st.columns([1, 2])
                    with left_col:
                        st.markdown(render_donut_chart(pct), unsafe_allow_html=True)
                    with right_col:
                        st.markdown(f"### Current Status: `{status}`")
                        st.markdown(f"**Color Tag:** {color}")
                        st.markdown(f"**Last Checked:** {now_str}")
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

                    # Application Progress History টেবিল
                    st.markdown('<div class="emgs-history-header">▼ Application Progress History</div>', unsafe_allow_html=True)
                    if history_rows:
                        table_html = '<table class="emgs-table"><thead><tr><th>Date</th><th>Status</th><th>Remark</th></tr></thead><tbody>'
                        for row in history_rows:
                            table_html += f'<tr><td><b>{row["Date"]}</b></td><td>{row["Status"]}</td><td>{row["Remark"]}</td></tr>'
                        table_html += '</tbody></table>'
                        st.markdown(table_html, unsafe_allow_html=True)
                    else:
                        st.info("কোনো বিস্তারিত হিস্ট্রি পাওয়া যায়নি (অথবা পাসপোর্ট/ন্যাশনালিটি চেক করুন)।")

                except Exception as e:
                    st.error(f"Error checking student: {e}")
