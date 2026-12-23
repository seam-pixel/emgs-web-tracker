"""Core logic for EMGS Visa Tracker: Supabase, Google Sheets, Selenium & Data helpers."""
import hashlib, io, json, os, re, shutil, threading
from datetime import datetime, timezone

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait

try:
    from supabase import create_client
except ImportError:
    create_client = None
try:
    import gspread
    from google.oauth2.service_account import Credentials
except ImportError:
    gspread = Credentials = None

URL = "https://visa.educationmalaysia.gov.my/emgs/application/searchForm/"
BASIC = ["Student Name", "Passport No", "Nationality", "VISA EXP"]
RESULT = ["EMGS %", "Status", "LAST UPDATE DATE", "Stuck Alert", "Visa Alert", "Color"]
COLS = BASIC + RESULT + ["Verify Link"]
COMPUTED = ["Stuck Alert", "Visa Alert", "Color", "Verify Link"]
ALIASES = {
    "Student Name": ["NAME", "STUDENT", "STUDENTNAME", "FULLNAME", "APPLICANTNAME"],
    "Passport No": ["PASSPORT", "PASSPORTNO", "PASSPORTNUMBER", "DOCNO", "TRAVELDOCUMENTNUMBER"],
    "Nationality": ["NATIONALITY", "NATIONAL", "COUNTRY", "NAT"],
    "VISA EXP": ["VISAEXP", "VISAEXPIRY", "EXPIRYDATE", "PASSPORTEXP", "EXPIRY"],
    "EMGS %": ["EMGS", "EMGSPERCENT", "PROGRESS", "PERCENTAGE"],
    "Status": ["STATUS", "EMGSSTATUS", "APPLICATIONSTATUS"],
    "LAST UPDATE DATE": ["LASTUPDATEDATE", "LASTUPDATE", "UPDATEDATE"],
}
NATIONS = {"BGD": "Bangladesh", "CHN": "China", "SYR": "Syria", "PAK": "Pakistan", "IND": "India",
           "NPL": "Nepal", "YEM": "Yemen", "NGA": "Nigeria", "IDN": "Indonesia", "KAZ": "Kazakhstan",
           "UZB": "Uzbekistan", "EGY": "Egypt"}
COUNTRIES = ("Afghanistan|Albania|Algeria|Andorra|Angola|Argentina|Armenia|Australia|Austria|Azerbaijan|Bahamas|Bahrain|"
    "Bangladesh|Belarus|Belgium|Bhutan|Bolivia|Bosnia and Herzegovina|Botswana|Brazil|Brunei Darussalam|Bulgaria|Cambodia|"
    "Cameroon|Canada|Chad|Chile|China|Colombia|Congo|Croatia|Cuba|Cyprus|Czech Republic|Denmark|Djibouti|Egypt|Eritrea|"
    "Estonia|Ethiopia|Fiji|Finland|France|Gambia|Georgia|Germany|Ghana|Greece|Guinea|Hong Kong|Hungary|Iceland|India|"
    "Indonesia|Iran, Islamic Republic of|Iraq|Ireland|Italy|Ivory Coast|Japan|Jordan|Kazakhstan|Kenya|Korea, Republic of|"
    "Kuwait|Kyrgyzstan|Laos|Latvia|Lebanon|Lesotho|Liberia|Libya|Lithuania|Luxembourg|Macao|Madagascar|Malawi|Malaysia|"
    "Maldives|Mali|Malta|Mauritania|Mauritius|Mexico|Mongolia|Morocco|Mozambique|Myanmar|Namibia|Nepal|Netherlands|"
    "New Zealand|Niger|Nigeria|Norway|Oman|Pakistan|Palestine|Panama|Papua New Guinea|Philippines|Poland|Portugal|Qatar|"
    "Romania|Russian Federation|Rwanda|Saudi Arabia|Senegal|Serbia|Sierra Leone|Singapore|Slovakia|Slovenia|Somalia|"
    "South Africa|South Sudan|Spain|Sri Lanka|Sudan|Sweden|Switzerland|Syria|Taiwan|Tajikistan|Tanzania|Thailand|Tunisia|"
    "Turkey|Turkmenistan|Uganda|Ukraine|United Arab Emirates|United Kingdom|United States|Uzbekistan|Venezuela|Viet Nam|"
    "Yemen|Zambia|Zimbabwe").split("|")
FILLS = {"Green": "C6EFCE", "Yellow": "FFEB9C", "Red": "FFC7CE", "Pending": "DDEBF7"}
BADGES = {"✅ Approved": ("#DCFCE7", "#166534"), "🟡 In progress": ("#FEF3C7", "#92400E"),
          "🟠 Action needed": ("#FFEDD5", "#9A3412"), "🔴 Alert": ("#FEE2E2", "#991B1B"),
          "⚪ Pending": ("#F1F5F9", "#475569")}


# ---------- Connections ----------
def get_secret(key, default=""):
    try:
        if key in st.secrets:
            return st.secrets[key]
    except Exception:
        pass
    return os.environ.get(key, default)


@st.cache_resource
def get_supabase():
    url = str(get_secret("SUPABASE_URL")).strip().rstrip("/").removesuffix("/rest/v1")
    key = str(get_secret("SUPABASE_KEY")).strip()
    if not (create_client and url and key):
        return None
    try:
        return create_client(url, key)
    except Exception:
        return None


@st.cache_data(ttl=60, show_spinner=False)
def supabase_ok():
    try:
        get_supabase().table("watchlists").select("id").limit(1).execute()
        return True
    except Exception:
        return False


def get_gspread_client():
    raw = get_secret("GCP_SERVICE_ACCOUNT_JSON")
    if not (gspread and raw):
        return None
    try:
        info = json.loads(raw) if isinstance(raw, str) else dict(raw)
        return gspread.authorize(Credentials.from_service_account_info(info, scopes=[
            "https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]))
    except Exception:
        return None


def fail(message, error):
    reason = str(error).strip()[:200] or type(error).__name__
    st.error(f"{message} Details: {reason}")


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
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(s[:10], fmt)
        except ValueError:
            continue
    return None


def calc_stuck_alert(last_date, pct):
    if pct_num(pct) == 100:
        return "Completed"
    dt = parse_date(last_date)
    if not dt:
        return ""
    days = (datetime.now() - dt).days
    if days >= 30:
        return f"🚨 Stuck {days}d (30+)"
    return f"⚠️ Stuck {days}d (15+)" if days >= 15 else f"OK ({days}d)"


def calc_visa_alert(expiry):
    dt = parse_date(expiry)
    if not dt:
        return ""
    left = (dt - datetime.now()).days
    if left < 0:
        return f"🚨 Expired ({abs(left)}d ago)"
    return f"⚠️ Exp in {left}d" if left <= 30 else f"OK ({left}d left)"


def determine_color(pct, status):
    p, s, n = text(pct).lower(), text(status).lower(), pct_num(pct)
    if any(k in p for k in ("not found", "error", "missing")) or any(k in s for k in (
            "not found", "rejected", "expired", "error", "check manually", "missing data", "no record", "not approved")):
        return "🔴 Red"
    if any(k in s for k in ("pending additional", "additional document", "correction", "query", "incomplete")):
        return "🟡 Yellow"
    if any(k in s for k in ("in progress", "approved", "issued", "completed", "ready", "progressing")) or (n or 0) > 0:
        return "🟢 Green"
    return "⚪ Pending"


def clean(df, keep_any=False):
    df = df.copy()
    for c in COLS:
        if c not in df:
            df[c] = ""
    if df.empty:
        return df.reindex(columns=COLS, fill_value="").reset_index(drop=True)
    df = df.fillna("").astype(str)
    data = df.drop(columns=COMPUTED) if keep_any else df[["Student Name", "Passport No"]]
    df = df[[any(map(text, row)) for row in data.values]]
    df["Passport No"] = df["Passport No"].map(pkey)
    df["Nationality"] = df["Nationality"].map(nation)
    df["EMGS %"] = df["EMGS %"].map(normalize_pct)
    for c in ("LAST UPDATE DATE", "VISA EXP"):
        df[c] = df[c].str.replace(r"^(\d{4})-(\d\d)-(\d\d).*", r"\3/\2/\1", regex=True)
    df["Stuck Alert"] = [calc_stuck_alert(d, p) for d, p in zip(df["LAST UPDATE DATE"], df["EMGS %"])]
    df["Visa Alert"] = df["VISA EXP"].map(calc_visa_alert)
    df["Color"] = [determine_color(p, s) for p, s in zip(df["EMGS %"], df["Status"])]
    df["Verify Link"] = URL
    return df.reset_index(drop=True)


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


def parse_grid(grid):
    if not any(text(v) for row in grid for v in row):
        return clean(pd.DataFrame(columns=COLS)), {"top": [], "names": [], "headers": {}}
    head = max(range(min(10, len(grid))), key=lambda i: sum(bool(detect(v)) for v in grid[i]))
    if not {"Student Name", "Passport No"} & {detect(v) for v in grid[head]}:
        raise ValueError("No header row found. Add columns named 'Name' and 'Passport No'.")
    names, headers = [], {}
    for i, v in enumerate(grid[head]):
        name = detect(v)
        if not name or name in names:
            name = text(v) or f"Unnamed {i}"
        while name in names:
            name += " (2)"
        names.append(name)
        headers[name] = text(v)
    table = pd.DataFrame([list(r) for r in grid[head + 1:]], columns=names)
    return clean(table, keep_any=True), {"top": grid[:head], "names": names, "headers": headers}


def read_file(data, filename):
    if filename.lower().endswith(".csv"):
        tabs = {"CSV": pd.read_csv(io.BytesIO(data), header=None, dtype=str, encoding="utf-8-sig")}
    else:
        tabs = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=str)
    return {name: raw.fillna("").values.tolist() for name, raw in tabs.items()}


# ---------- Google Sheets ----------
def open_tab(link, tab):
    gc = get_gspread_client()
    if not gc:
        raise ValueError("Add the GCP_SERVICE_ACCOUNT_JSON secret to enable writing.")
    try:
        book = gc.open_by_url(link)
        return book.worksheet(tab) if tab else book.sheet1
    except gspread.WorksheetNotFound:
        raise ValueError(f"There is no tab named '{tab}'. Check the spelling.")
    except (PermissionError, gspread.exceptions.APIError, gspread.SpreadsheetNotFound):
        raise ValueError("Cannot open the sheet. Share it with the service account email as Editor.")


def fetch_public(link, tab):
    m = re.search(r"/spreadsheets/d/(?!e/)([\w-]+)", link)
    if not m:
        raise ValueError("Use a link like docs.google.com/spreadsheets/d/...")
    r = requests.get(f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx", timeout=30)
    if not (r.ok and r.content.startswith(b"PK")):
        raise ValueError("Access denied. Set sharing to 'Anyone with the link: Viewer'.")
    tabs = read_file(r.content, "sheet.xlsx")
    if tab and tab not in tabs:
        raise ValueError(f"There is no tab named '{tab}'.")
    return tabs[tab or next(iter(tabs))]


def fingerprint(grid):
    return hashlib.sha256(json.dumps(grid, default=str).encode()).hexdigest()


def pull_sheet(sheet):
    link, tab = sheet["sheet_url"], sheet.get("sheet_tab")
    grid = open_tab(link, tab).get_all_values() if get_gspread_client() else fetch_public(link, tab)
    df, layout = parse_grid(grid)
    layout["hash"] = fingerprint(grid)
    return df, layout


def to_values(df, layout):
    df = clean(df, keep_any=True)
    names = layout["names"] + [c for c in BASIC + RESULT if c not in layout["names"]]
    header = [layout["headers"].get(c, c) for c in names]
    return layout["top"] + [header] + df.reindex(columns=names, fill_value="").values.tolist()


def push_sheet(sheet, df, layout):
    ws = open_tab(sheet["sheet_url"], sheet.get("sheet_tab"))
    old = ws.get_all_values()
    if fingerprint(old) != layout["hash"]:
        raise ValueError("The sheet changed after you pulled it. Download your table as a backup, "
                         "then use 'Pull Latest from Sheet'.")
    new = to_values(df, layout)
    rows = max(len(new), len(old))
    cols = max(len(r) for r in new + old)
    grid = [list(r) + [""] * (cols - len(r)) for r in new + [[]] * (rows - len(new))]
    if rows > ws.row_count or cols > ws.col_count:
        ws.resize(rows=max(rows, ws.row_count), cols=max(cols, ws.col_count))
    ws.update(values=grid, range_name="A1", value_input_option="RAW")
    layout["hash"] = fingerprint(ws.get_all_values())


# ---------- Supabase ----------
def db_list_sheets():
    res = get_supabase().table("watchlists").select("*").eq("source_type", "google_sheet").order("created_at").execute()
    return [r for r in res.data or [] if r.get("sheet_url")]


def db_save_sheet(name, url, tab, sheet_id=None):
    payload = {"name": name, "sheet_url": url, "sheet_tab": tab or None,
               "updated_at": datetime.now(timezone.utc).isoformat()}
    table = get_supabase().table("watchlists")
    if sheet_id:
        table.update(payload).eq("id", sheet_id).execute()
        return sheet_id
    payload.update(source_type="google_sheet", auto_track=True)
    return table.insert(payload).execute().data[0]["id"]


def db_mirror_students(sheet_id, df):
    sb, now = get_supabase(), datetime.now(timezone.utc).isoformat()
    fields = dict(zip(["student_name", "passport_no", "nationality", "visa_exp", "emgs_pct", "status",
                       "last_update_date", "stuck_alert", "visa_alert", "color"], BASIC + RESULT))
    rows = clean(df).drop_duplicates("Passport No", keep="last")
    records = [{**{k: text(r[c]) for k, c in fields.items()}, "watchlist_id": sheet_id, "last_checked_at": now}
               for r in rows.to_dict("records") if r["Passport No"]]
    if records:
        sb.table("students").upsert(records, on_conflict="watchlist_id,passport_no").execute()
    keep = {r["passport_no"] for r in records}
    stored = sb.table("students").select("passport_no").eq("watchlist_id", sheet_id).execute().data or []
    for r in stored:
        if r["passport_no"] not in keep:
            sb.table("students").delete().eq("watchlist_id", sheet_id).eq("passport_no", r["passport_no"]).execute()
    sb.table("watchlists").update({"last_synced_at": now}).eq("id", sheet_id).execute()


# ---------- EMGS check ----------
@st.cache_resource
def browser_lock():
    return threading.Lock()


@st.cache_resource
def get_cached_driver():
    options = webdriver.ChromeOptions()
    for arg in ("--headless=new", "--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu", "--window-size=1366,900"):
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


def apply_result(df, key, res):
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


def needs_check(row):
    pct = text(row.get("EMGS %", "")).lower()
    color = text(row.get("Color", ""))
    return (not pct) or ("pending" in color.lower()) or ("error" in pct) or ("missing" in pct)


def run_checks(df, only_pending=False, live_slot=None):
    target_df = df[df.apply(needs_check, axis=1)] if only_pending else df
    keys = [k for k in dict.fromkeys(target_df["Passport No"]) if k]
    if not keys:
        st.info("No new/pending students to check! All rows already have EMGS data.")
        return False

    bar = st.progress(0.0, text=f"Starting check for {len(keys)} student(s)…")
    display_cols = [c for c in ["Student Name", "Passport No", "Nationality", "EMGS %", "Status", "LAST UPDATE DATE", "Color"] if c in df.columns]

    for n, key in enumerate(keys, 1):
        bar.progress((n - 1) / len(keys), text=f"Checking {key} ({n} of {len(keys)})…")
        nat = df.loc[df["Passport No"] == key, "Nationality"].iloc[0]
        res = check_emgs(key, nat)
        apply_result(df, key, res)
        if live_slot is not None:
            live_slot.dataframe(df[display_cols], width="stretch", hide_index=True)

    bar.progress(1.0, text=f"✅ Finished checking {len(keys)} student(s)!")
    return True


# ---------- Display & export ----------
def badge(row):
    if "Red" in row["Color"]:
        return "🔴 Alert"
    if pct_num(row["EMGS %"]) == 100:
        return "✅ Approved"
    if "Yellow" in row["Color"]:
        return "🟠 Action needed"
    return "🟡 In progress" if "Green" in row["Color"] else "⚪ Pending"


def to_excel(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "EMGS Status"
    rows = [list(df.columns)] + df.astype(str).values.tolist()
    for n, values in enumerate(rows):
        ws.append([re.sub(r"[\x00-\x08\x0b-\x1f]", "", str(v)) for v in values])
        color = "" if n == 0 else str(df.iloc[n - 1]["Color"]).split()[-1]
        for cell in ws[n + 1]:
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


def show_kpis(df):
    badges = df.apply(badge, axis=1) if len(df) else pd.Series(dtype=str)
    attention = df["Stuck Alert"].str.contains("Stuck") | df["Visa Alert"].str.contains("Expired|Exp in")
    stats = [("Total", len(df)), ("100% approved", (badges == "✅ Approved").sum()),
             ("Green / in progress", (badges == "🟡 In progress").sum()),
             ("Red / alert", (badges == "🔴 Alert").sum()), ("Stuck / expiring soon", attention.sum())]
    for column, (label, value) in zip(st.columns(5), stats):
        column.metric(label, int(value))


def show_results(df, key):
    a, b = st.columns([2, 1])
    query = a.text_input("Search", placeholder="Name or passport number", key=f"{key}_q").strip()
    choice = b.selectbox("Filter", ["All students", *BADGES, "Stuck / expiring soon"], key=f"{key}_f")
    view = df.copy()
    view.insert(0, "Progress", view.apply(badge, axis=1) if len(view) else "")
    if query:
        view = view[view["Student Name"].str.contains(query, case=False, regex=False)
                    | view["Passport No"].str.contains(query, case=False, regex=False)]
    if choice in BADGES:
        view = view[view["Progress"] == choice]
    elif choice != "All students":
        view = view[view["Stuck Alert"].str.contains("Stuck") | view["Visa Alert"].str.contains("Expired|Exp in")]
    styled = view.style.map(lambda v: "background-color:{};color:{};font-weight:600".format(*BADGES[v]),
                            subset=["Progress"])
    st.dataframe(styled, width="stretch", hide_index=True, column_order=[c for c in view if c != "Color"],
                 column_config={"Verify Link": st.column_config.LinkColumn(display_text="Open EMGS")})
    export = view.drop(columns=["Progress"])
    safe = export.apply(lambda col: col.astype(str).str.replace(r"^([=+\-@])", r"'\1", regex=True))
    stamp = datetime.now().strftime("%Y%m%d")
    a, b = st.columns(2)
    a.download_button("Download CSV", safe.to_csv(index=False).encode("utf-8-sig"), f"emgs_{stamp}.csv",
                      "text/csv", width="stretch", key=f"{key}_csv")
    b.download_button("Download Excel", to_excel(export), f"emgs_{stamp}.xlsx", width="stretch", key=f"{key}_xlsx")
