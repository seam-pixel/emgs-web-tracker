"""EMGS Tracker Pro - Multi-List SaaS Dashboard (Supabase + Google Sheets + Selenium)."""
import html, io, json, os, re, shutil, threading, time
from datetime import datetime, timezone

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait

# Optional cloud libraries (handled gracefully if not installed yet)
try:
    from supabase import create_client
except ImportError:
    create_client = None

try:
    import gspread
    from google.oauth2.service_account import Credentials
except ImportError:
    gspread = None
    Credentials = None

URL = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
BASIC = ["Student Name", "Passport No", "Nationality", "VISA EXP"]
COLS = BASIC + ["EMGS %", "Status", "LAST UPDATE DATE", "Stuck Alert", "Visa Alert", "Color", "Verify Link"]
ALIASES = {
    "Student Name": ["NAME", "STUDENT", "STUDENTNAME", "FULLNAME", "APPLICANTNAME"],
    "Passport No": ["PASSPORT", "PASSPORTNO", "PASSPORTNUMBER", "DOCNO", "TRAVELDOCUMENTNUMBER"],
    "Nationality": ["NATIONALITY", "NATIONAL", "COUNTRY", "NAT"],
    "VISA EXP": ["VISAEXP", "VISAEXPIRY", "EXPIRYDATE", "PASSPORTEXP", "EXPIRY"],
    "EMGS %": ["EMGS", "EMGSPERCENT", "PROGRESS", "PERCENTAGE"],
    "Status": ["STATUS", "EMGSSTATUS", "APPLICATIONSTATUS"],
    "LAST UPDATE DATE": ["LASTUPDATEDATE", "LASTUPDATE", "UPDATEDATE"],
}
NATIONS = {
    "BGD": "Bangladesh", "CHN": "China", "SYR": "Syria", "PAK": "Pakistan",
    "IND": "India", "NPL": "Nepal", "YEM": "Yemen", "NGA": "Nigeria", "IDN": "Indonesia",
    "KAZ": "Kazakhstan", "UZB": "Uzbekistan", "EGY": "Egypt"
}
COUNTRIES = [
    "Afghanistan", "Albania", "Algeria", "Andorra", "Angola", "Argentina", "Armenia", "Australia", "Austria", "Azerbaijan",
    "Bahamas", "Bahrain", "Bangladesh", "Belarus", "Belgium", "Bhutan", "Bolivia", "Bosnia and Herzegovina", "Botswana", "Brazil", "Brunei Darussalam", "Bulgaria",
    "Cambodia", "Cameroon", "Canada", "Chad", "Chile", "China", "Colombia", "Congo", "Croatia", "Cuba", "Cyprus", "Czech Republic",
    "Denmark", "Djibouti", "Egypt", "Eritrea", "Estonia", "Ethiopia", "Fiji", "Finland", "France",
    "Gambia", "Georgia", "Germany", "Ghana", "Greece", "Guinea", "Hong Kong", "Hungary",
    "Iceland", "India", "Indonesia", "Iran, Islamic Republic of", "Iraq", "Ireland", "Italy", "Ivory Coast",
    "Japan", "Jordan", "Kazakhstan", "Kenya", "Korea, Republic of", "Kuwait", "Kyrgyzstan",
    "Laos", "Latvia", "Lebanon", "Lesotho", "Liberia", "Libya", "Lithuania", "Luxembourg",
    "Macao", "Madagascar", "Malawi", "Malaysia", "Maldives", "Mali", "Malta", "Mauritania", "Mauritius", "Mexico", "Mongolia", "Morocco", "Mozambique", "Myanmar",
    "Namibia", "Nepal", "Netherlands", "New Zealand", "Niger", "Nigeria", "Norway", "Oman",
    "Pakistan", "Palestine", "Panama", "Papua New Guinea", "Philippines", "Poland", "Portugal", "Qatar",
    "Romania", "Russian Federation", "Rwanda", "Saudi Arabia", "Senegal", "Serbia", "Sierra Leone", "Singapore", "Slovakia", "Slovenia", "Somalia", "South Africa", "South Sudan", "Spain", "Sri Lanka", "Sudan", "Sweden", "Switzerland", "Syria",
    "Taiwan", "Tajikistan", "Tanzania", "Thailand", "Tunisia", "Turkey", "Turkmenistan",
    "Uganda", "Ukraine", "United Arab Emirates", "United Kingdom", "United States", "Uzbekistan",
    "Venezuela", "Viet Nam", "Yemen", "Zambia", "Zimbabwe"
]
FILLS = {"Green": "C6EFCE", "Yellow": "FFEB9C", "Red": "FFC7CE", "Pending": "DDEBF7"}


# ---------- Secrets & Cloud Connections ----------
def get_secret(key, default=""):
    try:
        if key in st.secrets:
            return st.secrets[key]
    except Exception:
        pass
    return os.environ.get(key, default)


@st.cache_resource
def get_supabase():
    url = str(get_secret("SUPABASE_URL")).strip()
    key = str(get_secret("SUPABASE_KEY")).strip()
    if create_client and url and key:
        try:
            return create_client(url, key)
        except Exception:
            return None
    return None


def get_gspread_client():
    raw_json = get_secret("GCP_SERVICE_ACCOUNT_JSON")
    if not gspread or not Credentials or not raw_json:
        return None
    try:
        info = json.loads(raw_json) if isinstance(raw_json, str) else dict(raw_json)
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ]
        creds = Credentials.from_service_account_info(info, scopes=scopes)
        return gspread.authorize(creds)
    except Exception:
        return None


# ---------- Data helpers ----------
def text(v):
    s = "" if v is None else str(v).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def pkey(v):
    return text(v).replace(" ", "").upper()


def nation(v):
    return NATIONS.get(text(v).upper(), text(v))


def normalize_pct(v):
    s = text(v)
    try:
        n = float(s)
    except ValueError:
        return s
    if 0 <= n <= 1:
        n *= 100
    return f"{round(n)}%" if 0 <= n <= 100 else s


def pct_num(v):
    m = re.search(r"(\d{1,3})\s*%", text(v))
    return min(int(m.group(1)), 100) if m else None


def parse_date(v):
    s = text(v)
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s[:10], fmt)
        except ValueError:
            continue
    return None


def calc_stuck_alert(last_date_str, pct_str):
    if pct_num(pct_str) == 100:
        return "Completed"
    dt = parse_date(last_date_str)
    if not dt:
        return ""
    days = (datetime.now() - dt).days
    if days >= 30:
        return f"🚨 Stuck {days}d (30+)"
    elif days >= 15:
        return f"⚠️ Stuck {days}d (15+)"
    return f"OK ({days}d)"


def calc_visa_alert(exp_str):
    dt = parse_date(exp_str)
    if not dt:
        return ""
    days_left = (dt - datetime.now()).days
    if days_left < 0:
        return f"🚨 Expired ({abs(days_left)}d ago)"
    elif days_left <= 30:
        return f"⚠️ Exp in {days_left}d"
    return f"OK ({days_left}d left)"


def determine_color(pct, status):
    p, s, n = text(pct).lower(), text(status).lower(), pct_num(pct)
    if any(k in p for k in ("not found", "error", "missing")) or any(
            k in s for k in ("not found", "rejected", "expired", "error", "check manually", "missing data", "no record", "not approved")):
        return "🔴 Red"
    if any(k in s for k in ("pending additional", "additional document", "correction", "query", "incomplete")):
        return "🟡 Yellow"
    if any(k in s for k in ("in progress", "approved", "issued", "completed", "ready", "progressing")) or (n or 0) > 0:
        return "🟢 Green"
    return "⚪ Pending"


def stage(pct, color=""):
    n = pct_num(pct)
    if "Red" in str(color):
        return "Failed"
    if not n:
        return "No %"
    return "100%" if n == 100 else "70–99%" if n >= 70 else "1–69%"


def clean(df):
    df = df.copy()
    for c in COLS:
        if c not in df:
            df[c] = ""
    df = df.fillna("").astype(str)
    df = df[(df["Student Name"].map(text) != "") | (df["Passport No"].map(text) != "")]
    df["Passport No"] = df["Passport No"].map(pkey)
    df["Nationality"] = df["Nationality"].map(nation)
    df["EMGS %"] = df["EMGS %"].map(normalize_pct)
    df["LAST UPDATE DATE"] = df["LAST UPDATE DATE"].str.replace(
        r"^(\d{4})-(\d\d)-(\d\d).*", r"\3/\2/\1", regex=True)
    df["VISA EXP"] = df["VISA EXP"].str.replace(
        r"^(\d{4})-(\d\d)-(\d\d).*", r"\3/\2/\1", regex=True)
    df["Stuck Alert"] = [calc_stuck_alert(d, p) for d, p in zip(df["LAST UPDATE DATE"], df["EMGS %"])]
    df["Visa Alert"] = df["VISA EXP"].map(calc_visa_alert)
    df["Color"] = [determine_color(p, s) for p, s in zip(df["EMGS %"], df["Status"])]
    df["Verify Link"] = URL
    return df[COLS + [c for c in df if c not in COLS]].reset_index(drop=True)


def set_data(df):
    st.session_state.df = clean(df)
    st.session_state.ver += 1


def add_students(rows):
    seen, new = set(st.session_state.df["Passport No"]) - {""}, []
    for r in rows:
        k = pkey(r.get("Passport No"))
        if k not in seen:
            new.append(r)
            if k:
                seen.add(k)
    if new:
        set_data(pd.concat([st.session_state.df, pd.DataFrame(new)], ignore_index=True))
    return len(new), len(rows) - len(new)


# ---------- Supabase DB Helpers ----------
def db_list_watchlists():
    sb = get_supabase()
    if not sb:
        return []
    res = sb.table("watchlists").select("*").order("created_at", desc=True).execute()
    return res.data or []


def db_create_watchlist(name, source_type="supabase", sheet_url=None, sheet_tab=None, auto_track=True):
    sb = get_supabase()
    payload = {
        "name": name.strip(),
        "source_type": source_type,
        "sheet_url": sheet_url,
        "sheet_tab": sheet_tab,
        "auto_track": auto_track,
    }
    res = sb.table("watchlists").insert(payload).execute()
    return res.data[0] if res.data else None


def db_toggle_autotrack(wl_id, state):
    sb = get_supabase()
    if sb:
        sb.table("watchlists").update({"auto_track": bool(state)}).eq("id", wl_id).execute()


def db_delete_watchlist(wl_id):
    sb = get_supabase()
    if sb:
        sb.table("watchlists").delete().eq("id", wl_id).execute()


def db_load_students(wl_id):
    sb = get_supabase()
    if not sb:
        return pd.DataFrame(columns=COLS)
    res = sb.table("students").select("*").eq("watchlist_id", wl_id).execute()
    rows = res.data or []
    if not rows:
        return pd.DataFrame(columns=COLS)
    mapped = [{
        "Student Name": r.get("student_name", ""),
        "Passport No": r.get("passport_no", ""),
        "Nationality": r.get("nationality", ""),
        "VISA EXP": r.get("visa_exp", ""),
        "EMGS %": r.get("emgs_pct", ""),
        "Status": r.get("status", ""),
        "LAST UPDATE DATE": r.get("last_update_date", ""),
        "Stuck Alert": r.get("stuck_alert", ""),
        "Visa Alert": r.get("visa_alert", ""),
        "Color": r.get("color", ""),
        "Verify Link": URL,
    } for r in rows]
    return clean(pd.DataFrame(mapped))


def db_upsert_students(wl_id, df):
    sb = get_supabase()
    if not sb or df.empty:
        return 0
    now_iso = datetime.now(timezone.utc).isoformat()
    records = []
    for _, r in clean(df).iterrows():
        p = pkey(r["Passport No"])
        if not p:
            continue
        records.append({
            "watchlist_id": wl_id,
            "student_name": text(r["Student Name"]),
            "passport_no": p,
            "nationality": text(r["Nationality"]),
            "visa_exp": text(r["VISA EXP"]),
            "emgs_pct": text(r["EMGS %"]),
            "status": text(r["Status"]),
            "last_update_date": text(r["LAST UPDATE DATE"]),
            "color": text(r["Color"]),
            "stuck_alert": text(r["Stuck Alert"]),
            "visa_alert": text(r["Visa Alert"]),
            "last_checked_at": now_iso,
        })
    if records:
        sb.table("students").upsert(records, on_conflict="watchlist_id,passport_no").execute()
    return len(records)


def db_get_alerts():
    sb = get_supabase()
    if not sb:
        return None
    res = sb.table("alert_settings").select("*").eq("id", 1).execute()
    return res.data[0] if res.data else None


def db_save_alerts(emails, tg_chat_id, n_pct, n_color, n_stuck, n_visa):
    sb = get_supabase()
    if not sb:
        return False
    sb.table("alert_settings").upsert({
        "id": 1,
        "emails": emails,
        "telegram_chat_id": tg_chat_id.strip(),
        "notify_on_pct_change": bool(n_pct),
        "notify_on_color_change": bool(n_color),
        "notify_on_stuck_15d": bool(n_stuck),
        "notify_on_visa_exp_30d": bool(n_visa),
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }).execute()
    return True


# ---------- Import ----------
def norm_header(v):
    return re.sub(r"[^A-Z]", "", text(v).replace("%", "PERCENT").upper())


def detect(name):
    n = norm_header(name)
    for target, names in ALIASES.items():
        if n in names:
            return target
    for part, target in (("PASSPORT", "Passport No"), ("NATIONALITY", "Nationality"),
                         ("VISAEXP", "VISA EXP"), ("EMGS", "EMGS %"), ("STUDENTNAME", "Student Name")):
        if part in n:
            return target


def tidy(raw):
    if raw.empty:
        return raw
    head = max(range(min(10, len(raw))), key=lambda i: sum(bool(detect(v)) for v in raw.iloc[i]))
    names, used = [], set()
    for i, v in enumerate(raw.iloc[head]):
        name = detect(v)
        if not name or name in used:
            name = text(v) or f"Unnamed {i}"
        while name in used:
            name += " (2)"
        used.add(name)
        names.append(name)
    out = raw.iloc[head + 1:].copy()
    out.columns = names
    return out.dropna(how="all").drop(columns=[c for c in names if c.startswith("Unnamed")])


def read_tabs(data, filename):
    if filename.lower().endswith(".csv"):
        raw = pd.read_csv(io.BytesIO(data), header=None, dtype=str, encoding="utf-8-sig")
        return {"CSV": raw}
    return pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str)


def fetch_google(link):
    m = re.search(r"/spreadsheets/d/(?!e/)([\w-]+)", link)
    if not m:
        raise ValueError("Paste the normal sheet link: docs.google.com/spreadsheets/d/...")
    base = f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export"
    r = requests.get(base + "?format=xlsx", timeout=30)
    if r.ok and r.content.startswith(b"PK"):
        return read_tabs(r.content, "sheet.xlsx")
    gid = re.search(r"gid=(\d+)", link)
    r = requests.get(f"{base}?format=csv&gid={gid.group(1) if gid else 0}", timeout=30)
    if r.ok and "text/csv" in r.headers.get("content-type", ""):
        return read_tabs(r.content, "sheet.csv")
    raise ValueError("Access denied. Set sharing to 'Anyone with the link: Viewer'.")


def write_google_sheet(link, tab_name, df):
    gc = get_gspread_client()
    if not gc:
        raise ValueError("GCP_SERVICE_ACCOUNT_JSON secret is not configured.")
    sh = gc.open_by_url(link)
    ws = sh.worksheet(tab_name) if tab_name else sh.sheet1
    export_df = clean(df).drop(columns=["Verify Link"], errors="ignore")
    ws.clear()
    ws.update([export_df.columns.tolist()] + export_df.fillna("").astype(str).values.tolist())


# ---------- Browser ----------
@st.cache_resource
def browser_lock():
    return threading.Lock()


@st.cache_resource
def get_cached_driver():
    options = webdriver.ChromeOptions()
    for arg in ("--headless=new", "--no-sandbox", "--disable-dev-shm-usage",
                "--disable-gpu", "--window-size=1366,900"):
        options.add_argument(arg)
    options.page_load_strategy = "eager"
    chrome = shutil.which("chromium") or shutil.which("chromium-browser")
    path = shutil.which("chromedriver")
    if chrome:
        options.binary_location = chrome
    driver = webdriver.Chrome(service=Service(path) if path else Service(), options=options)
    driver.set_page_load_timeout(30)
    return driver


def reset_driver():
    try:
        get_cached_driver().quit()
    except Exception:
        pass
    get_cached_driver.clear()


def get_driver():
    try:
        driver = get_cached_driver()
        _ = driver.current_url
        return driver
    except Exception:
        reset_driver()
        return get_cached_driver()


def result(pct, status, doc, ok=False, name="", date="", history=None):
    return dict(pct=pct, status=status, color=determine_color(pct, status), doc_no=doc,
                ok=ok, full_name=name, last_update_date=date, history=history or [])


def scrape(driver, passport, nationality):
    wait = WebDriverWait(driver, 20)
    driver.get(URL)
    box = wait.until(lambda d: d.find_element(By.ID, "travel_doc_no"))
    box.clear()
    box.send_keys(passport)
    select = Select(driver.find_element(By.ID, "nationality"))
    match = [o.text for o in select.options if o.text.strip().casefold() == nationality.casefold()]
    if not match:
        return result("Error", f"Check Manually: invalid nationality '{nationality}'", passport)
    select.select_by_visible_text(match[0])
    agree = driver.find_element(By.CSS_SELECTOR, "input[type='checkbox']")
    if not agree.is_selected():
        driver.execute_script("arguments[0].click();", agree)
    button = driver.find_element(By.XPATH, "//form//button | //form//input[@type='submit'] | "
                                 "(//*[contains(text(),'Track My Application')])[last()]")
    driver.execute_script("arguments[0].click();", button)

    def loaded(d):
        body = d.find_element(By.TAG_NAME, "body").text
        low = body.lower()
        return body if "%" in body or "no record" in low or "not found" in low else False

    page = wait.until(loaded)
    percent = re.search(r"\d{1,3}\s*%", page)
    if not percent:
        return result("Not Found", "No record found", passport, ok=True)

    def field(label):
        m = re.search(label + r"\s*:\s*([^\n]+)", page, re.I)
        return m.group(1).strip() if m else ""

    rows = driver.execute_script(
        "return [...document.querySelectorAll('table tbody tr')].map(r=>[...r.querySelectorAll('td')]"
        ".map(c=>(c.innerText||c.textContent||'').trim())).filter(c=>c.length>=3 && c.some(x=>x));")
    history = [dict(Date=r[0], Status=r[1], Remark=r[2]) for r in rows]
    dated = []
    for row in history:
        m = re.search(r"\d{2}/\d{2}/\d{4}", row["Date"])
        if m:
            try:
                dated.append((datetime.strptime(m.group(), "%d/%m/%Y"), row))
            except ValueError:
                pass
    latest = max(dated, key=lambda x: x[0]) if dated else None
    status = field(r"Application\s*Status") or (latest[1]["Status"] if latest else "Check Manually")
    return result(percent.group().replace(" ", ""), status, field(r"Travel\s*Document\s*Number") or passport,
                  ok=True, name=field(r"Full\s*Name"),
                  date=latest[0].strftime("%d/%m/%Y") if latest else "", history=history)


def check_emgs(passport, nationality):
    passport, nationality = pkey(passport), nation(nationality)
    if not passport or not nationality:
        return result("Missing Data", "Check Passport/Nationality", passport)
    with browser_lock():
        for attempt in (1, 2):
            try:
                return scrape(get_driver(), passport, nationality)
            except Exception as e:
                reason = "EMGS site timed out" if isinstance(e, TimeoutException) else str(e)[:60]
                if attempt == 2:
                    return result("Error", f"Check Manually: {reason}", passport)
                reset_driver()


def apply_result(key, res):
    df = st.session_state.df
    for i in df.index[df["Passport No"] == key]:
        if res["ok"] or pct_num(df.at[i, "EMGS %"]) is None:
            df.at[i, "EMGS %"] = res["pct"]
        df.at[i, "Status"] = res["status"]
        df.at[i, "Color"] = determine_color(df.at[i, "EMGS %"], res["status"])
        if res["last_update_date"]:
            df.at[i, "LAST UPDATE DATE"] = res["last_update_date"]
        df.at[i, "Stuck Alert"] = calc_stuck_alert(df.at[i, "LAST UPDATE DATE"], df.at[i, "EMGS %"])
        df.at[i, "Visa Alert"] = calc_visa_alert(df.at[i, "VISA EXP"])
        if res["full_name"] and not df.at[i, "Student Name"]:
            df.at[i, "Student Name"] = res["full_name"]


def start_batch(mode):
    df = st.session_state.df
    if df.empty:
        st.session_state.update(queue=[], total=0, notice="Nothing to check.")
        return
    c_series = df["Color"].fillna("").astype(str)
    s_series = df["Status"].fillna("").astype(str)
    if mode == "red":
        mask = c_series.str.contains("Red", na=False)
    else:
        done = (df["EMGS %"].map(pct_num) == 100) & ~c_series.str.contains("Red", na=False) & (s_series != "")
        mask = ~done
    queue = list(dict.fromkeys(df.loc[mask, "Passport No"]))
    st.session_state.update(queue=queue, total=len(queue), times=[], paused=False,
                            notice="" if queue else "Nothing to check.")


# ---------- Export ----------
def to_excel(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "EMGS Status"
    ws.append(list(df.columns))
    for values in df.astype(str).values.tolist():
        ws.append([re.sub(r"[\x00-\x08\x0b-\x1f]", "", v) for v in values])
    for n, row in enumerate(ws.iter_rows()):
        color = "" if n == 0 else str(df.iloc[n - 1]["Color"]).split()[-1]
        for cell in row:
            cell.data_type = "s"
            cell.fill = PatternFill("solid", fgColor=FILLS.get(color, "1F3A5F"))
            if n == 0:
                cell.font = Font(bold=True, color="FFFFFF")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value)) for c in col) + 3, 45)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def show_result(res):
    n = pct_num(res["pct"]) or 0
    ring = "#c80028" if "Red" in res["color"] else "#d97706" if "Yellow" in res["color"] else "#15803d"
    left, right = st.columns([1, 2])
    left.markdown(
        f'<div style="text-align:center"><b>Application Status</b><br><svg width="180" height="180" viewBox="0 0 180 180">'
        f'<circle cx="90" cy="90" r="70" fill="none" stroke="#cbd5e1" stroke-width="22"/>'
        f'<circle cx="90" cy="90" r="70" fill="none" stroke="{ring}" stroke-width="22" pathLength="100" '
        f'stroke-dasharray="{n} 100" transform="rotate(-90 90 90)"/>'
        f'<text x="90" y="101" text-anchor="middle" font-size="34" font-weight="700" fill="currentColor">{n}%</text>'
        f'</svg></div>', unsafe_allow_html=True)
    with right:
        st.subheader(res["color"])
        for label, value in (("Current Status", res["status"]), ("Full Name", res["full_name"]),
                             ("Travel Document Number", res["doc_no"]), ("Last Update Date", res["last_update_date"])):
            st.text(f"{label}: {value or 'N/A'}")
    body = "".join("<tr>" + "".join(f"<td>{html.escape(r[k])}</td>" for k in ("Date", "Status", "Remark")) + "</tr>"
                   for r in res["history"]) or '<tr><td colspan="3">No history found</td></tr>'
    st.markdown('<div class="hist-bar">▼ Application Progress History</div><table class="hist">'
                f'<tr><th>Date</th><th>Status</th><th>Remark</th></tr>{body}</table>', unsafe_allow_html=True)


# ---------- Page Config & Session ----------
st.set_page_config(page_title="EMGS Tracker Pro", page_icon="🎓", layout="wide")
st.markdown("""<style>
.block-container{padding-top:2.5rem;max-width:1400px}
[data-testid="stMetric"]{background:rgba(100,116,139,.09);border-top:4px solid #1d4ed8;border-radius:10px;padding:14px}
.stButton button,.stDownloadButton button{border-radius:8px;font-weight:600}
.hist-bar{background:#c80028;color:#fff;font-weight:700;padding:10px 14px;border-radius:6px 6px 0 0}
.hist{width:100%;border-collapse:collapse}
.hist th{background:#4d8a14;color:#fff;text-align:left}
.hist th,.hist td{padding:9px 12px;border:1px solid rgba(128,128,128,.35)}
</style>""", unsafe_allow_html=True)

for name, default in (("ver", 0), ("queue", []), ("total", 0), ("times", []), ("paused", False),
                      ("notice", ""), ("tabs", None), ("single", None), ("emails", []), ("active_wl", None)):
    st.session_state.setdefault(name, default)
if "df" not in st.session_state:
    st.session_state.df = clean(pd.DataFrame(columns=COLS))
S = st.session_state
sb_client = get_supabase()

# ---------- Sidebar Navigation ----------
with st.sidebar:
    st.title("🎓 EMGS SaaS Pro")
    st.caption(f"Supabase: {'🟢 Connected' if sb_client else '⚪ Not configured'}")
    st.caption(f"Google Write: {'🟢 Ready' if get_gspread_client() else '⚪ Read-only (link)'}")
    st.divider()
    nav = st.radio(
        "Workspace Mode",
        [
            "📊 Temporary Workspace",
            "☁️ Saved Watchlists (Supabase)",
            "🔄 Google Sheet Two-Way Sync",
            "🔔 Alerts & Subscribers",
        ],
    )
    if S.active_wl:
        st.info(f"Active Watchlist:\n**{S.active_wl['name']}**")


# ---------- Shared Dashboard Component ----------
def render_workspace_tabs(save_to_supabase_wl=None):
    tab_dash, tab_edit, tab_single = st.tabs(["📊 Dashboard", "📝 Import / Edit Students", "🔍 Quick Single Check"])

    with tab_edit:
        st.subheader("Import from file or Google Sheet")
        upload = st.file_uploader("Excel or CSV", type=["xlsx", "csv"])
        link = st.text_input("Or Google Sheet link (Anyone with the link: Viewer)")
        if st.button("📂 Read tabs"):
            try:
                if link.strip():
                    S.tabs = fetch_google(link.strip())
                elif upload:
                    S.tabs = read_tabs(upload.getvalue(), upload.name)
                else:
                    st.warning("Choose a file or paste a link first.")
            except Exception as e:
                S.tabs = None
                st.error(f"Could not read: {e}")
        if S.tabs:
            chosen = st.multiselect("Select Sheet / Tab", list(S.tabs), default=list(S.tabs)[:1])
            if chosen:
                raw = pd.concat([tidy(S.tabs[t]) for t in chosen], ignore_index=True)
                options = ["(none)"] + list(raw.columns)
                picks = {}
                with st.expander("Column mapping", expanded=not set(["Student Name", "Passport No", "Nationality"]) <= set(raw.columns)):
                    for target in ALIASES:
                        picks[target] = st.selectbox(target, options, index=options.index(target) if target in options else 0)
                replace = st.radio("Load mode", ["Replace current list", "Add to current list"], horizontal=True)
                if st.button("✅ Load students", type="primary"):
                    new = raw.drop(columns=[t for t in ALIASES if t in raw])
                    for target, source in picks.items():
                        if source != "(none)":
                            new[target] = raw[source]
                    new = clean(new)
                    S.queue = []
                    if replace.startswith("Replace"):
                        set_data(new)
                        S.notice = f"Loaded {len(new)} students."
                    else:
                        added, skipped = add_students(new.to_dict("records"))
                        S.notice = f"Added {added}, skipped {skipped} duplicates."
                    st.rerun()

        st.subheader("Smart bulk paste")
        pasted = st.text_area("Name, Passport, Nationality (optional 4th col: VISA EXP)", placeholder="SHU YE\tEP8288274\tCHINA\t31/12/2026")
        a, b = st.columns(2)
        if a.button("➕ Add pasted rows", use_container_width=True):
            rows, bad = [], 0
            for line in filter(str.strip, pasted.splitlines()):
                parts = [p.strip() for p in line.split("\t" if "\t" in line else ",")]
                if detect(parts[0]) == "Student Name":
                    continue
                if len(parts) >= 3 and all(parts[:3]):
                    row_d = dict(zip(["Student Name", "Passport No", "Nationality"], parts[:3]))
                    if len(parts) >= 4:
                        row_d["VISA EXP"] = parts[3]
                    rows.append(row_d)
                else:
                    bad += 1
            added, skipped = add_students(rows)
            S.notice = f"Added {added}. Duplicates skipped: {skipped}. Invalid lines: {bad}."
            st.rerun()
        if b.button("🗑️ Clear All", use_container_width=True):
            set_data(pd.DataFrame(columns=COLS))
            S.queue, S.notice = [], "All students cleared."
            st.rerun()

        st.subheader("Edit students")
        view = S.df[BASIC].fillna("").astype(str)
        edited = st.data_editor(view, num_rows="dynamic", use_container_width=True, hide_index=True, key=f"editor_{S.ver}")
        a, b, c = st.columns(3)
        save = a.button("💾 Save changes", use_container_width=True)
        save_check = b.button("🚀 Save & Check EMGS", type="primary", use_container_width=True)
        sync_db = c.button("☁️ Save to Supabase", disabled=not save_to_supabase_wl, use_container_width=True)
        if save or save_check or sync_db:
            old = {r["Passport No"]: r for r in S.df.to_dict("records") if r["Passport No"]}
            records = []
            for _, row in edited.fillna("").iterrows():
                record = dict(old.get(pkey(row["Passport No"]), {}))
                record.update(row.to_dict())
                records.append(record)
            set_data(pd.DataFrame(records, columns=list(S.df.columns)))
            S.notice = "Changes saved."
            if sync_db and save_to_supabase_wl:
                cnt = db_upsert_students(save_to_supabase_wl["id"], S.df)
                S.notice = f"Synced {cnt} students to '{save_to_supabase_wl['name']}'."
            if save_check:
                start_batch("pending")
            st.rerun()

    with tab_single:
        with st.form("single_check_form"):
            a, b = st.columns(2)
            passport = a.text_input("Passport Number *")
            country = b.selectbox("Nationality *", COUNTRIES, index=COUNTRIES.index("Bangladesh"))
            go = st.form_submit_button("Check now", type="primary")
        if go:
            with st.spinner("Checking EMGS..."):
                S.single = (check_emgs(passport, country), nation(country))
        if S.single:
            res, country_used = S.single
            show_result(res)
            if res["doc_no"] and st.button("💾 Save this student to current list"):
                key = pkey(res["doc_no"])
                add_students([{"Passport No": key, "Nationality": country_used, "Student Name": res["full_name"]}])
                apply_result(key, res)
                S.ver += 1
                S.notice = f"Saved {key}."
                st.rerun()

    with tab_dash:
        df = S.df.fillna("").astype(str)
        numbers = df["EMGS %"].map(pct_num)
        colors = df["Color"].fillna("").astype(str)
        stuck_15_cnt = int(df["Stuck Alert"].fillna("").astype(str).str.contains("Stuck", na=False).sum())
        visa_exp_cnt = int(df["Visa Alert"].fillna("").astype(str).str.contains("Expired|Exp in", na=False).sum())

        stats = [
            ("Total", len(df)),
            ("100% Done", int((numbers == 100).sum())),
            ("🟢 Green", int(colors.str.contains("Green", na=False).sum())),
            ("🔴 Red", int(colors.str.contains("Red", na=False).sum())),
            ("⚠️ Stuck 15+d", stuck_15_cnt),
            ("⏳ Visa Exp <30d", visa_exp_cnt),
        ]
        for column, (label, value) in zip(st.columns(6), stats):
            column.metric(label, value)

        if df.empty:
            st.info("No students yet. Open “Import / Edit Students” to add them.")
        else:
            a, b = st.columns(2)
            order = ["No %", "1–69%", "70–99%", "100%", "Failed"]
            counts = pd.Series([stage(p, c) for p, c in zip(df["EMGS %"], colors)]).value_counts().reindex(order, fill_value=0)
            a.plotly_chart(px.bar(x=order, y=counts.values, title="Progress stages", labels={"x": "Stage", "y": "Students"}), use_container_width=True)
            pie = colors.str.split().str[-1].value_counts().rename_axis("Color").reset_index(name="Students")
            b.plotly_chart(px.pie(pie, names="Color", values="Students", hole=.6, color="Color", title="Status colors",
                                  color_discrete_map={"Green": "#16a34a", "Yellow": "#eab308", "Red": "#dc2626", "Pending": "#60a5fa"}), use_container_width=True)

            a, b, c, d = st.columns([2, 1.2, 1.2, 1.4])
            search = a.text_input("🔍 Search name or passport").strip()
            color_filter = b.selectbox("Color", ["All", "🟢 Green", "🟡 Yellow", "🔴 Red", "⚪ Pending"])
            alert_filter = c.selectbox("Alerts", ["All", "Stuck 15+ days", "Stuck 30+ days", "Visa Exp <30d/Expired"])
            pct_filter = d.selectbox("Percentage", ["All"] + order[:-1])

            b1, b2 = st.columns(2)
            b1.button("🔄 Refresh / Check Pending", on_click=start_batch, args=("pending",), disabled=bool(S.queue), use_container_width=True)
            b2.button("♻️ Re-check Red/Failed", on_click=start_batch, args=("red",), disabled=bool(S.queue), use_container_width=True)

            shown = df
            if search:
                shown = shown[shown["Student Name"].str.contains(search, case=False, regex=False, na=False)
                              | shown["Passport No"].str.contains(search, case=False, regex=False, na=False)]
            if color_filter != "All":
                shown = shown[shown["Color"] == color_filter]
            if alert_filter == "Stuck 15+ days":
                shown = shown[shown["Stuck Alert"].str.contains("Stuck", na=False)]
            elif alert_filter == "Stuck 30+ days":
                shown = shown[shown["Stuck Alert"].str.contains("30\\+", na=False)]
            elif alert_filter == "Visa Exp <30d/Expired":
                shown = shown[shown["Visa Alert"].str.contains("Expired|Exp in", na=False)]
            if pct_filter != "All":
                shown = shown[shown["EMGS %"].map(stage) == pct_filter]

            styled = shown.style.apply(lambda r: [
                f"background-color:#{FILLS.get(str(r['Color']).split()[-1], 'FFFFFF')};color:#111827"] * len(r), axis=1)
            st.dataframe(styled, use_container_width=True, hide_index=True,
                         column_config={"Verify Link": st.column_config.LinkColumn(display_text="Verify on EMGS")})

            stamp = datetime.now().strftime("%Y%m%d")
            x1, x2 = st.columns(2)
            x1.download_button("⬇️ Excel (color-coded)", to_excel(shown), f"emgs_{stamp}.xlsx", use_container_width=True)
            safe = shown.apply(lambda col: col.astype(str).str.replace(r"^([=+\-@])", r"'\1", regex=True))
            x2.download_button("⬇️ CSV", safe.to_csv(index=False).encode("utf-8-sig"), f"emgs_{stamp}.csv", "text/csv", use_container_width=True)


# ---------- Progress Bar ----------
if S.queue:
    done = S.total - len(S.queue)
    eta = f"{sum(S.times) / len(S.times) * len(S.queue):.0f} sec" if S.times else "calculating"
    st.progress(done / S.total, text=f"{'Paused' if S.paused else 'Checking'} {S.queue[0] or '(no passport)'} | {done}/{S.total} done | ETA {eta}")
    pa, pb, _ = st.columns([1, 1, 4])
    pa.button("▶️ Resume" if S.paused else "⏸️ Pause", on_click=lambda: S.update(paused=not S.paused))
    pb.button("⏹️ Stop", on_click=lambda: S.update(queue=[], notice="Batch stopped."))
elif S.notice:
    st.info(S.notice)


# ---------- Pages ----------
if nav == "📊 Temporary Workspace":
    st.title("🎓 EMGS Visa Status Tracker — Workspace")
    render_workspace_tabs(save_to_supabase_wl=S.active_wl)

elif nav == "☁️ Saved Watchlists (Supabase)":
    st.title("☁️ Saved Watchlists (Permanent Database)")
    if not sb_client:
        st.error("Supabase কানেক্ট করা নেই। Streamlit Secrets-এ `SUPABASE_URL` এবং `SUPABASE_KEY` যোগ করুন।")
    else:
        with st.expander("➕ Create New Watchlist", expanded=True):
            with st.form("create_wl_form"):
                c1, c2, c3 = st.columns([2, 1, 1])
                wl_name = c1.text_input("List Name (e.g., Dec 2026 Intake)")
                wl_src = c2.selectbox("Source", ["supabase", "google_sheet"])
                wl_auto = c3.checkbox("Auto-Track Daily", value=True)
                wl_url = st.text_input("Google Sheet URL (Optional, only for google_sheet source)")
                wl_tab = st.text_input("Sheet Tab Name (Optional)")
                if st.form_submit_button("Create Watchlist", type="primary") and wl_name.strip():
                    db_create_watchlist(wl_name, wl_src, wl_url or None, wl_tab or None, wl_auto)
                    st.success(f"Created watchlist: {wl_name}")
                    st.rerun()

        lists = db_list_watchlists()
        if not lists:
            st.info("এখনো কোনো Watchlist তৈরি করা হয়নি। উপরে একটি নাম দিয়ে তৈরি করুন।")
        else:
            st.subheader("Your Saved Lists")
            for wl in lists:
                col1, col2, col3, col4 = st.columns([3, 1.5, 1.2, 1])
                col1.markdown(f"**{wl['name']}** (`{wl['source_type']}`)")
                auto_val = col2.toggle("Auto-Track", value=bool(wl.get("auto_track", True)), key=f"at_{wl['id']}")
                if auto_val != bool(wl.get("auto_track", True)):
                    db_toggle_autotrack(wl["id"], auto_val)
                    st.rerun()
                if col3.button("📂 Load List", key=f"ld_{wl['id']}", use_container_width=True):
                    S.active_wl = wl
                    set_data(db_load_students(wl["id"]))
                    S.notice = f"Loaded '{wl['name']}' from Supabase."
                    st.rerun()
                if col4.button("🗑️ Delete", key=f"del_{wl['id']}"):
                    db_delete_watchlist(wl["id"])
                    if S.active_wl and S.active_wl["id"] == wl["id"]:
                        S.active_wl = None
                    st.rerun()

            if S.active_wl:
                st.divider()
                st.subheader(f"Managing: {S.active_wl['name']}")
                render_workspace_tabs(save_to_supabase_wl=S.active_wl)

elif nav == "🔄 Google Sheet Two-Way Sync":
    st.title("🔄 Google Sheet Two-Way Sync")
    st.caption("Service Account JSON সেটআপ থাকলে আপনার অফিসের Google Sheet থেকে সরাসরি ডেটা পড়া এবং EMGS আপডেট সেভ করা যাবে।")
    sheet_url = st.text_input("Google Sheet URL")
    tab_name = st.text_input("Tab Name (optional, blank = first tab)")
    c1, c2 = st.columns(2)
    if c1.button("📥 Pull Data from Google Sheet", use_container_width=True):
        try:
            tabs = fetch_google(sheet_url.strip())
            chosen = tab_name.strip() if tab_name.strip() in tabs else list(tabs)[0]
            set_data(tidy(tabs[chosen]))
            st.success(f"Loaded tab '{chosen}' ({len(S.df)} rows).")
        except Exception as e:
            st.error(f"Pull failed: {e}")
    if c2.button("📤 Push Current Results Back to Sheet", type="primary", use_container_width=True):
        try:
            write_google_sheet(sheet_url.strip(), tab_name.strip(), S.df)
            st.success("Successfully updated your Google Sheet!")
        except Exception as e:
            st.error(f"Push failed: {e}")

elif nav == "🔔 Alerts & Subscribers":
    st.title("🔔 Alerts & Office Subscribers")
    if sb_client:
        settings = db_get_alerts() or {}
        emails = list(settings.get("emails") or [])
        tg_id = settings.get("telegram_chat_id") or ""
        n_pct = settings.get("notify_on_pct_change", True)
        n_color = settings.get("notify_on_color_change", True)
        n_stuck = settings.get("notify_on_stuck_15d", True)
        n_visa = settings.get("notify_on_visa_exp_30d", True)
    else:
        st.warning("Supabase কানেক্ট না থাকায় সেটিংস শুধু সাময়িকভাবে সেভ থাকবে।")
        emails, tg_id, n_pct, n_color, n_stuck, n_visa = S.emails, "", True, True, True, True

    with st.form("add_email_form", clear_on_submit=True):
        c1, c2 = st.columns([3, 1])
        new_em = c1.text_input("Add Office Email", placeholder="staff@office.com").strip().lower()
        if c2.form_submit_button("➕ Add Email", use_container_width=True) and new_em:
            if re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", new_em):
                if new_em not in emails:
                    emails.append(new_em)
                    if sb_client:
                        db_save_alerts(emails, tg_id, n_pct, n_color, n_stuck, n_visa)
                    else:
                        S.emails = emails
                    st.rerun()
            else:
                st.error("সঠিক ইমেইল অ্যাড্রেস লিখুন।")

    for i, em in enumerate(emails):
        ec1, ec2 = st.columns([4, 1])
        ec1.markdown(f"- `{em}`")
        if ec2.button("🗑️ Remove", key=f"rm_{i}"):
            emails.pop(i)
            if sb_client:
                db_save_alerts(emails, tg_id, n_pct, n_color, n_stuck, n_visa)
            else:
                S.emails = emails
            st.rerun()

    st.divider()
    with st.form("trigger_rules_form"):
        tg_in = st.text_input("Telegram Group Chat ID (Optional)", value=tg_id)
        f1 = st.checkbox("Notify on EMGS % Change (e.g., 50% → 70%)", value=n_pct)
        f2 = st.checkbox("Notify on Color Change (e.g., Green → Yellow/Red)", value=n_color)
        f3 = st.checkbox("Notify on Stuck 15+/30+ Days", value=n_stuck)
        f4 = st.checkbox("Notify on Visa Expiry <30 Days", value=n_visa)
        if st.form_submit_button("💾 Save Alert Settings", type="primary"):
            if sb_client:
                db_save_alerts(emails, tg_in, f1, f2, f3, f4)
                st.success("Alert settings saved permanently in Supabase!")
            else:
                st.warning("Connect Supabase to save permanently.")

# ---------- Batch Execution Loop ----------
if S.queue and not S.paused:
    key = S.queue[0]
    rows = S.df[S.df["Passport No"] == key]
    if not rows.empty:
        began = time.time()
        apply_result(key, check_emgs(key, rows.iloc[0]["Nationality"]))
        S.times.append(time.time() - began)
    S.queue = S.queue[1:]
    if not S.queue:
        S.notice = "Batch check finished."
        if S.active_wl and sb_client:
            db_upsert_students(S.active_wl["id"], S.df)
            S.notice = f"Batch check finished & synced to Supabase ({S.active_wl['name']})!"
    st.rerun()
