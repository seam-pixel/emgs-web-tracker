"""Core logic for EMGS Visa Tracker: Supabase, Google Sheets, HTTP checks & data helpers."""
import hashlib, io, itertools, json, os, re, threading, time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import datetime, timezone

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import streamlit as st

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
NATIONS = {
    "BGD": "Bangladesh", "CHN": "China", "SYR": "Syria", "PAK": "Pakistan", "IND": "India",
    "NPL": "Nepal", "YEM": "Yemen", "NGA": "Nigeria", "IDN": "Indonesia", "KAZ": "Kazakhstan",
    "UZB": "Uzbekistan", "EGY": "Egypt", "VIETNAM": "Viet Nam", "IRAN": "Iran, Islamic Republic of",
    "SOUTH KOREA": "Korea, Republic of", "UAE": "United Arab Emirates", "RUSSIA": "Russian Federation",
    "COTE D IVOIRE": "Ivory Coast", "COTE D'IVOIRE": "Ivory Coast", "CÔTE D'IVOIRE": "Ivory Coast",
    "IVORY COAST": "Ivory Coast", "SAUDI": "Saudi Arabia", "KSA": "Saudi Arabia",
}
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
BADGES = {
    "✅ Approved": ("#DCFCE7", "#166534"), "🟡 In progress": ("#FEF3C7", "#92400E"),
    "🟠 Action needed": ("#FFEDD5", "#9A3412"), "🔴 Alert": ("#FEE2E2", "#991B1B"),
    "⚪ Pending": ("#F1F5F9", "#475569"),
}

_HTTP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Referer": URL,
    "Connection": "keep-alive",
}

# ---------- Connections ----------
def get_secret(key, default=""):
    try:
        if key in st.secrets:
            return st.secrets[key]
    except Exception:
        pass
    return os.environ.get(key, default)


def _supabase_url():
    return str(get_secret("SUPABASE_URL")).strip().rstrip("/").removesuffix("/rest/v1")


def auth_client():
    """A new client for each sign-in, so one login never changes the shared client."""
    key = str(get_secret("SUPABASE_ANON_KEY")).strip()
    if not (create_client and _supabase_url() and key):
        raise ValueError("Add SUPABASE_ANON_KEY to your Streamlit secrets.")
    return create_client(_supabase_url(), key)


@st.cache_resource
def get_supabase():
    """Shared server-side data client (service_role). Never sign a user in on it."""
    url = _supabase_url()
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
    s = text(v)
    return NATIONS.get(s.upper()) or next((c for c in COUNTRIES if c.casefold() == s.casefold()), s)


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
    s = re.sub(r"\s*\(.*\)$|[ T]\d\d:\d\d.*$", "", text(v))
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y", "%d.%m.%Y",
                "%d %b %Y", "%d %B %Y", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return datetime.strptime(s, fmt)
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
    left = (dt.date() - datetime.now().date()).days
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


HEADER_RULES = [
    ("Student Name", 0, r"(STUDENT|FULL|APPLICANT)S?(FULL)?NAME|^(NAME|NAMA|STUDENT)$|^NAMEASPER|^NAMEINPASS|^NAMAPELAJAR"),
    ("VISA EXP", 0, r"VISA.*(EXP|VALID)|EXP.*VISA"),
    ("VISA EXP", 1, r"^(DATEOF)?EXPIR(Y|ED)(DATE)?$"),
    ("VISA EXP", 2, r"PASS(PORT)?.*EXP"),
    ("Passport No", 0, r"(PASSPORT|TRAVELDOC(UMENT)?)(NO|NUM|NUMBER)|^(PASSPORT|PASSNO|PASSNUMBER|DOCNO|DOCUMENTNO)$"),
    ("Passport No", 1, r"PASSPORT"),
    ("Nationality", 0, r"NATIONALITY|CITIZENSHIP"),
    ("Nationality", 1, r"^(COUNTRY|COUNTRYOFORIGIN|NATIONAL|NAT|NEGARA|WARGANEGARA)$"),
    ("EMGS %", 0, r"^(EMGS(PROGRESS|PERCENT(AGE)?)?|PROGRESS|PERCENT(AGE)?)$"),
    ("Status", 0, r"^(EMGS|APPLICATION|VISA)?STATUS$"),
    ("LAST UPDATE DATE", 0, r"^(LAST)?UPDATED?(DATE|ON)?$"),
]


def match_header(value):
    n = norm_header(value)
    return next(((t, p) for t, p, rx in HEADER_RULES if re.search(rx, n)), None)


def detect(value):
    hit = match_header(value)
    return hit[0] if hit else None


def map_columns(row):
    """Return {column: position}, choosing the most specific header for each column."""
    found = {}
    for i, value in enumerate(row):
        hit = match_header(value)
        if hit and (hit[0] not in found or hit[1] < found[hit[0]][0]):
            found[hit[0]] = (hit[1], i)
    return {t: i for t, (_, i) in found.items()}


def find_header(grid):
    return max(range(min(20, len(grid))), key=lambda i: len(map_columns(grid[i])), default=0)


def parse_grid(grid):
    if not any(text(v) for row in grid for v in row):
        return clean(pd.DataFrame(columns=COLS)), {"top": [], "names": [], "headers": {}}
    head = find_header(grid)
    mapping = map_columns(grid[head])
    if not {"Student Name", "Passport No"} & set(mapping):
        raise ValueError("No header row found. Add columns named 'Name' and 'Passport No'.")
    targets = {i: t for t, i in mapping.items()}
    names, headers = [], {}
    for i, v in enumerate(grid[head]):
        name = targets.get(i) or text(v) or f"Unnamed {i}"
        while name in names or (i not in targets and name in COLS):
            name += " (2)"
        names.append(name)
        headers[name] = text(v)
    table = pd.DataFrame([list(r) for r in grid[head + 1:]], columns=names)
    return clean(table, keep_any=True), {"top": grid[:head], "names": names, "headers": headers}


def upload_picker(file, key):
    """Auto-map an uploaded file, asking for columns only if detection fails."""
    tabs = read_file(file.getvalue(), file.name)
    tab = st.selectbox("Tab", list(tabs), key=f"{key}_tab")
    grid = tabs[tab]
    if not grid:
        st.warning("This tab is empty.")
        return None
    head = find_header(grid)
    found = map_columns(grid[head])
    if {"Student Name", "Passport No", "Nationality"} <= set(found):
        st.success(f"Header found on row {head + 1}: " + ", ".join(
            f"{t} = {grid[head][found[t]]}" for t in BASIC if t in found))
    else:
        st.warning("Some columns were not recognised. Match them below.")
        head = st.number_input("Header row", 1, len(grid), head + 1, key=f"{key}_{tab}_row") - 1
        found = map_columns(grid[head])
        options = [None, *range(len(grid[head]))]
        for column, target in zip(st.columns(4), BASIC):
            found[target] = column.selectbox(
                target, options, index=options.index(found.get(target)), key=f"{key}_{tab}_{head}_{target}",
                format_func=lambda i: "(None)" if i is None else text(grid[head][i]) or f"Column {i + 1}")
    if not st.button("Add students from file", type="primary", key=f"{key}_add"):
        return None
    if found.get("Passport No") is None:
        st.error("Select the Passport No column.")
        return None
    return pd.DataFrame([{t: row[found[t]] if found.get(t) is not None else "" for t in BASIC}
                         for row in grid[head + 1:]], columns=BASIC)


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
    except gspread.exceptions.APIError as e:
        if getattr(e.response, "status_code", None) == 429:
            raise ValueError("Google is rate limiting requests. Wait a minute and retry.")
        raise ValueError("Google Sheets rejected the request. Check that the sheet is shared as Editor.")
    except (PermissionError, gspread.SpreadsheetNotFound):
        raise ValueError("Cannot open the sheet. Share it with the service account email as Editor.")


@st.cache_data(ttl=60, show_spinner=False)
def list_tabs(link):
    """Fetch all worksheet tab names from a Google Sheet."""
    gc = get_gspread_client()
    if gc:
        try:
            book = gc.open_by_url(link)
            return [w.title for w in book.worksheets()]
        except Exception:
            pass
    m = re.search(r"/spreadsheets/d/(?!e/)([\w-]+)", link)
    if not m:
        return []
    r = requests.get(f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx", timeout=30)
    if r.ok and r.content.startswith(b"PK"):
        return list(read_file(r.content, "sheet.xlsx").keys())
    return []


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
    """Hash the cell text, ignoring trailing blanks that Google Sheets trims."""
    rows = [[str(v) for v in r] for r in grid]
    for r in rows:
        while r and r[-1] == "":
            r.pop()
    while rows and not rows[-1]:
        rows.pop()
    return hashlib.sha256(json.dumps(rows).encode()).hexdigest()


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


@st.cache_resource
def _push_lock(url):
    return threading.Lock()


def push_sheet(sheet, df, layout):
    with _push_lock(sheet["sheet_url"]):
        _push_sheet(sheet, df, layout)


def _push_sheet(sheet, df, layout):
    ws = open_tab(sheet["sheet_url"], sheet.get("sheet_tab"))
    old = ws.get_all_values()
    if fingerprint(old) != layout["hash"]:
        raise ValueError("The sheet changed after you pulled it. Download your table as a backup, "
                         "then use 'Pull Latest from Sheet'.")
    if df.empty and len(old) > len(layout["top"]) + 1:
        raise ValueError("The table is empty. Pushing it would erase every student in the sheet.")
    new = to_values(df, layout)
    rows = max(len(new), len(old))
    cols = max(len(r) for r in new + old)
    grid = [list(r) + [""] * (cols - len(r)) for r in new + [[]] * (rows - len(new))]
    if rows > ws.row_count or cols > ws.col_count:
        ws.resize(rows=max(rows, ws.row_count), cols=max(cols, ws.col_count))
    ws.update(values=grid, range_name="A1", value_input_option="RAW")
    layout["hash"] = fingerprint(grid)


# ---------- Supabase ----------
def db_list_sheets(user_id=None):
    q = get_supabase().table("watchlists").select("*").eq("source_type", "google_sheet")
    if user_id:
        q = q.eq("user_id", user_id)
    res = q.order("created_at").execute()
    return [r for r in res.data or [] if r.get("sheet_url")]


def db_save_sheet(name, url, tab, sheet_id=None, user_id=None):
    payload = {"name": name, "sheet_url": url, "sheet_tab": tab or None,
               "updated_at": datetime.now(timezone.utc).isoformat()}
    table = get_supabase().table("watchlists")
    if sheet_id:
        table.update(payload).eq("id", sheet_id).execute()
        return sheet_id
    if user_id:
        payload["user_id"] = user_id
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


# ---------- EMGS check (Two-Stage: Fast Pass 1 + Zero-Skip Deep Pass 2) ----------
class TransientError(Exception):
    """A check that failed for a temporary reason and must not be cached."""


@st.cache_resource(show_spinner=False)
def _runtime():
    """One thread pool for all users, plus per-thread scraping state."""
    return ThreadPoolExecutor(max_workers=24, thread_name_prefix="emgs"), threading.local()


def _build_pooled_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(_HTTP_HEADERS)
    retry = Retry(total=2, backoff_factor=0.3, status_forcelist=[429, 502, 503, 504],
                  respect_retry_after_header=False)
    adapter = HTTPAdapter(pool_connections=4, pool_maxsize=4, max_retries=retry)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    return s


def _get_form_state(force_refresh: bool = False, timeout: int = 10):
    """Load the EMGS form once per thread and reuse its cookies and CSRF token."""
    local = _runtime()[1]
    state = getattr(local, "state", None)
    if state and not force_refresh:
        return state
    if state:
        state["session"].close()
    local.state = None
    session = _build_pooled_session()
    r = session.get(URL, timeout=timeout)
    soup = BeautifulSoup(r.text, "html.parser")
    form = soup.find("form")
    sel = soup.find("select", {"id": "nationality"}) or soup.find("select", {"name": re.compile("nat", re.I)})
    nat_map = {o.get_text(strip=True).casefold(): o.get("value") or o.get_text(strip=True)
               for o in (sel.find_all("option") if sel else []) if o.get_text(strip=True)}
    if r.status_code != 200 or not form or not nat_map:
        session.close()
        return None
    payload = {}
    for inp in form.find_all("input"):
        kind = (inp.get("type") or "").lower()
        if inp.get("name") and kind in ("checkbox", "hidden"):
            payload[inp["name"]] = inp.get("value", "1" if kind == "checkbox" else "")
    doc = soup.find("input", {"id": "travel_doc_no"}) or soup.find("input", {"name": re.compile("doc|passport", re.I)})
    action = form.get("action") or URL
    if action.startswith("/"):
        action = "https://visa.educationmalaysia.gov.my" + action
    local.state = {"session": session, "action": action, "nat_map": nat_map, "base_payload": payload,
                   "doc_name": (doc.get("name") if doc else None) or "travel_doc_no",
                   "nat_name": sel.get("name") or "nationality"}
    return local.state


def _parse_emgs_html(html_text: str, passport: str):
    """Fast HTML parser for EMGS result page."""
    res_soup = BeautifulSoup(html_text, "html.parser")
    page = res_soup.get_text("\n", strip=True)
    low = page.lower()

    if "%" not in page and "no record" not in low and "not found" not in low:
        return None  # Signals CSRF expiry or JS-rendered page

    percent = re.search(r"\d{1,3}\s*%", page)
    if not percent:
        if re.search(r"no record|no application|record[^\n]{0,20}not found|application[^\n]{0,20}not found", low):
            return result("Not Found", "No record found", passport, ok=True)
        return None

    def field(label):
        m = re.search(label + r"\s*:\s*([^\n]+)", page, re.I)
        return m.group(1).strip() if m else ""

    history = []
    for tr in res_soup.select("table tr"):
        cols = [td.get_text(" ", strip=True) for td in tr.find_all("td")]
        if len(cols) >= 3 and any(cols):
            history.append({"Date": cols[0], "Status": cols[1], "Remark": cols[2]})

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
    doc = field(r"Travel\s*Document\s*Number")
    if (doc and pkey(doc) != passport) or (not doc and not history):
        return None  # not this student's result page
    return result(
        percent.group().replace(" ", ""),
        status,
        doc or passport,
        ok=True,
        name=field(r"Full\s*Name"),
        date=latest[0].strftime("%d/%m/%Y") if latest else "",
        history=history,
    )


def _scrape_via_http(passport: str, nationality: str, deep: bool = False):
    """
    Fast mode (deep=False): 2 quick attempts, 8s timeout.
    Deep mode (deep=True):  5 patient attempts with fresh sessions & 25s timeout (zero skip).
    """
    max_attempts = 5 if deep else 2
    timeout = 25 if deep else 8

    for attempt in range(1, max_attempts + 1):
        try:
            # In deep mode, always refresh session/CSRF on retry so stale cookies never cause failure
            state = _get_form_state(force_refresh=(attempt > 1 or deep), timeout=timeout)
            if state:
                value = state["nat_map"].get(nationality.casefold())
                if not value:
                    return result("Error", f"Check Manually: invalid nationality '{nationality}'", passport)
                payload = {**state["base_payload"], state["doc_name"]: passport, state["nat_name"]: value}
                r = state["session"].post(state["action"], data=payload, timeout=timeout)
                if r.status_code == 200:
                    parsed = _parse_emgs_html(r.text, passport)
                    if parsed is not None:
                        return parsed
        except requests.RequestException:
            pass
        if attempt < max_attempts:
            time.sleep(1.5 * attempt if deep else 1.0)
    return None


def result(pct, status, doc, ok=False, name="", date="", history=None):
    return dict(pct=pct, status=status, color=determine_color(pct, status), doc_no=doc,
                ok=ok, full_name=name, last_update_date=date, history=history or [])


@st.cache_data(ttl=900, show_spinner=False, max_entries=5000)
def _cached_success_check(passport: str, nationality: str):
    res = _scrape_via_http(passport, nationality, deep=False)
    if res is None:
        raise TransientError  # exceptions are never cached
    return res


def check_emgs(passport, nationality, deep: bool = False):
    passport, nationality = pkey(passport), nation(nationality)
    if not passport or not nationality:
        return result("Missing Data", "Check Passport/Nationality", passport)
    if deep:
        # Bypass fast cache on 2nd pass and use patient deep scraping
        res = _scrape_via_http(passport, nationality, deep=True)
        return res if res is not None else result("Error", "Check Manually: EMGS slow/timeout", passport)
    try:
        return _cached_success_check(passport, nationality)
    except TransientError:
        return result("Error", "Check Manually: EMGS slow/timeout", passport)


def apply_result(df, key, res):
    for i in df.index[df["Passport No"] == key]:
        if not res["ok"] and pct_num(df.at[i, "EMGS %"]) is not None:
            continue  # keep the last good result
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


def run_checks(df, rows=None, live_slot=None, per_user: int = 8):
    """
    Two-stage bulk check:
      - Pass 1 (Fast): 8 parallel workers, 8s timeout.
      - Pass 2 (100% Accurate Deep Retry): 2 gentle workers, 25s timeout, up to 5 attempts each.
    """
    target_df = df if rows is None else df.loc[rows]
    keys = [k for k in dict.fromkeys(target_df["Passport No"]) if k]
    if not keys:
        st.info("No passport numbers to check in this selection.")
        return False

    c_bar, c_stop = st.columns([4, 1])
    bar = c_bar.progress(0.0, text=f"Starting fast check for {len(keys)} student(s)...")
    stop_slot = c_stop.empty()
    stopped = False

    def _on_stop():
        st.session_state["_stop_check"] = True

    st.session_state["_stop_check"] = False
    stop_slot.button("⏸ Pause / Stop", key="emgs_stop_btn", on_click=_on_stop, width="stretch")

    display_cols = [
        c for c in ["Student Name", "Passport No", "Nationality", "EMGS %", "Status", "LAST UPDATE DATE", "Color"]
        if c in df.columns
    ]
    key_to_nat = {k: df.loc[df["Passport No"] == k, "Nationality"].iloc[0] for k in keys}
    executor = _runtime()[0]

    def _run_batch(batch_keys, workers, deep=False, label_prefix=""):
        nonlocal stopped
        total, done, last_draw = len(batch_keys), 0, 0.0
        retry_keys = []
        queue, pending = iter(batch_keys), {}
        try:
            while True:
                if st.session_state.get("_stop_check"):
                    stopped = True
                    break
                for k in itertools.islice(queue, max(0, workers - len(pending))):
                    pending[executor.submit(check_emgs, k, key_to_nat[k], deep)] = k
                if not pending:
                    break
                ready, _ = wait(pending, return_when=FIRST_COMPLETED)
                for future in ready:
                    key = pending.pop(future)
                    done += 1
                    try:
                        res = future.result()
                    except Exception as e:
                        res = result("Error", f"Check Manually: {str(e)[:60]}", key)
                    if not res["ok"] and "invalid nationality" not in str(res["status"]).lower():
                        retry_keys.append(key)
                    apply_result(df, key, res)
                    bar.progress(done / total, text=f"{label_prefix}Checked {done} of {total} ({key})...")
                    now = time.monotonic()
                    if live_slot is not None and (now - last_draw >= 0.35 or done == total):
                        live_slot.dataframe(df[display_cols], width="stretch", hide_index=True)
                        last_draw = now
        finally:
            for future in pending:
                future.cancel()
        return retry_keys

    # Pass 1: Fast check
    slow_keys = _run_batch(keys, workers=per_user, deep=False, label_prefix="Pass 1 (Fast): ")

    # Pass 2: Deep Zero-Skip Retry (2 gentle workers, 25s timeout, 5 attempts each)
    if slow_keys and not stopped:
        bar.progress(0.0, text=f"Pass 2 (Deep Check): Re-checking {len(slow_keys)} missed student(s)...")
        _run_batch(slow_keys, workers=2, deep=True, label_prefix="Pass 2 (100% Deep): ")

    stop_slot.empty()
    st.session_state["_stop_check"] = False

    failed = sum(
        1 for k in keys
        if str(df.loc[df["Passport No"] == k, "EMGS %"].iloc[0]).strip().lower() == "error"
    )
    st.session_state["check_failed"] = failed

    if stopped:
        bar.progress(1.0, text="⏸ Paused! Completed results are saved. Use 'Pending only' to resume.")
    else:
        bar.progress(1.0, text=f"Finished checking {len(keys)} student(s)! ({failed} remaining alert/error)")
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
