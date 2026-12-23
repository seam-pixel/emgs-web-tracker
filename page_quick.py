"""Page 1: Quick Check (Smart auto-detect paste & file upload)."""
import re
import pandas as pd
import streamlit as st

from core import (
    BASIC, COLS, COUNTRIES, NATIONS, clean, detect, fail, parse_grid,
    read_file, run_checks, show_kpis, show_results,
)

# Precompute lookup maps for fast nationality detection
_COUNTRY_MAP = {c.casefold(): c for c in COUNTRIES}
_NATION_CODE_MAP = {k.casefold(): v for k, v in NATIONS.items()}

# Date regex: matches "30 Dec 2026 (5)", "01 Jan 2027", "31/12/2027", "2027-01-02", etc.
_DATE_RE = re.compile(
    r"^\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4}(?:\s*\([^)]*\))?$"
    r"|^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}(?:\s*\([^)]*\))?$",
    re.IGNORECASE,
)

# Passport regex: alphanumeric 6-12 chars containing at least 4 digits
_PASSPORT_RE = re.compile(r"^[A-Z0-9]{6,12}$", re.IGNORECASE)

# Common program words to ignore if mixed in
_PROGRAM_HINTS = (
    "BACHELOR", "MASTER", "DOCTOR", "DIPLOMA", "PHD", "FOUNDATION",
    "OF ", "BUSINESS", "COMPUTER", "ENGINEERING", "ADMINISTRATION", "EDUCATION", "EUDCATION",
)


def _find_nationality(token):
    t = token.strip().casefold()
    if t in _COUNTRY_MAP:
        return _COUNTRY_MAP[t]
    if t in _NATION_CODE_MAP:
        return _NATION_CODE_MAP[t]
    return ""


def smart_parse_line(line):
    """Automatically detects Name, Passport, Nationality, and Visa Expiry in ANY order."""
    # Split by tab, comma, or 2+ spaces
    if "\t" in line:
        parts = [p.strip() for p in line.split("\t") if p.strip()]
    elif "," in line:
        parts = [p.strip() for p in line.split(",") if p.strip()]
    else:
        parts = [p.strip() for p in re.split(r"\s{2,}", line.strip()) if p.strip()]

    if len(parts) < 3:
        return None

    # Skip header rows
    if detect(parts[0]) == "Student Name" and ("passport" in line.lower() or "nationality" in line.lower()):
        return "HEADER"

    name, passport, nationality, visa_exp = "", "", "", ""
    leftovers = []

    for p in parts:
        clean_p = p.strip()
        # 1. Check Nationality
        nat = _find_nationality(clean_p)
        if not nationality and nat:
            nationality = nat
            continue
        # 2. Check Visa Expiry Date
        if not visa_exp and _DATE_RE.match(clean_p):
            # Remove trailing "(5)" or "(1)" if present
            visa_exp = re.sub(r"\s*\([^)]*\)$", "", clean_p).strip()
            continue
        # 3. Check Passport No
        no_space = clean_p.replace(" ", "")
        digit_count = sum(ch.isdigit() for ch in no_space)
        if not passport and _PASSPORT_RE.match(no_space) and digit_count >= 4:
            passport = no_space.upper()
            continue
        # 4. Keep leftover (likely Student Name or Program)
        leftovers.append(clean_p)

    # Pick Student Name from leftovers (skip program names if multiple leftovers)
    for item in leftovers:
        up = item.upper()
        if any(h in up for h in _PROGRAM_HINTS) and len(leftovers) > 1:
            continue
        if not name:
            name = item

    if not name and leftovers:
        name = leftovers[0]

    if passport and nationality:
        return {
            "Student Name": name,
            "Passport No": passport,
            "Nationality": nationality,
            "VISA EXP": visa_exp,
        }
    return None


def add_quick(new):
    S = st.session_state
    before = len(S.quick)
    both = clean(pd.concat([S.quick, clean(new)], ignore_index=True))
    S.quick = both[(both["Passport No"] == "") | ~both["Passport No"].duplicated()].reset_index(drop=True)
    added = len(S.quick) - before
    st.toast(f"Added {added} students. Skipped {len(clean(new)) - added} duplicates.")


def page_quick():
    S = st.session_state
    st.title("Quick check")
    st.caption("Smart paste supported: paste columns in ANY order (Name, Passport, Visa Exp, Program, Nationality).")
    st.subheader("1. Add students")
    up, paste = st.tabs(["Upload file", "Paste list"])
    with up:
        file = st.file_uploader("Excel or CSV with Name, Passport No and Nationality columns", type=["xlsx", "csv"])
        if file:
            try:
                tabs = read_file(file.getvalue(), file.name)
                tab = st.selectbox("Tab", list(tabs))
                if st.button("Add students from file"):
                    add_quick(parse_grid(tabs[tab])[0])
            except Exception as e:
                fail("Could not read this file.", e)
    with paste:
        with st.form("paste", clear_on_submit=False):
            raw = st.text_area(
                "One student per line (any column order works automatically)",
                placeholder="ADEN MOHAMED ABDALAH\tP01763127\t30 Dec 2026 (5)\tSOMALIA",
                height=140,
            )
            if st.form_submit_button("Add pasted students", type="primary"):
                rows, bad = [], []
                for number, line in enumerate(raw.splitlines(), 1):
                    if not line.strip():
                        continue
                    parsed = smart_parse_line(line)
                    if parsed == "HEADER":
                        continue
                    if parsed:
                        rows.append(parsed)
                    else:
                        bad.append(str(number))
                if rows:
                    add_quick(pd.DataFrame(rows))
                if bad:
                    st.error(
                        f"Skipped incomplete lines: {', '.join(bad)}. "
                        "Make sure each line includes a Passport No and a valid Nationality."
                    )
    if S.quick.empty:
        st.info("Upload a file or paste a list to begin.")
        return
    st.subheader("2. Run check")
    a, b = st.columns([4, 1])
    if b.button("Clear list", width="stretch"):
        S.quick = clean(pd.DataFrame(columns=COLS))
        st.rerun()
    if a.button("Check EMGS Status", type="primary", width="stretch"):
        run_checks(S.quick)
    st.subheader("3. Review and export")
    show_kpis(S.quick)
    show_results(S.quick, "quick")
