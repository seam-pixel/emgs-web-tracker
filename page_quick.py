"""Page 1: Quick Check (Smart auto-detect paste, auto-mapping file upload & selective check)."""
import re
import pandas as pd
import streamlit as st

from core import (
    COLS, COUNTRIES, NATIONS, clean, detect, fail,
    read_file, run_checks, show_kpis, show_results,
)

# Lookup maps for nationality detection
_COUNTRY_MAP = {c.casefold(): c for c in COUNTRIES}
_NATION_CODE_MAP = {k.casefold(): v for k, v in NATIONS.items()}

_DATE_RE = re.compile(
    r"^\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4}(?:\s*\([^)]*\))?$"
    r"|^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}(?:\s*\([^)]*\))?$",
    re.IGNORECASE,
)
_PASSPORT_RE = re.compile(r"^[A-Z0-9]{6,12}$", re.IGNORECASE)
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


def _guess_header_row(raw_df):
    """Finds the row index that most likely contains the column headers."""
    best_row, best_score = 0, 0
    keywords = ("name", "nama", "student", "passport", "pass", "doc", "country", "nation", "visa", "exp")
    for r in range(min(20, len(raw_df))):
        row_vals = [str(x).replace("\n", " ").strip().lower() for x in raw_df.iloc[r] if str(x).strip()]
        score = sum(1 for val in row_vals if any(k in val for k in keywords))
        if score > best_score:
            best_score = score
            best_row = r
    return best_row


def _find_col_index(cols, keywords):
    """Finds the best matching column index in `cols` (index 0 is '(None)')."""
    for i, c in enumerate(cols):
        if i == 0:
            continue
        low = c.lower()
        if any(k in low for k in keywords):
            return i
    return 0


def _auto_detect_sheet(raw_df):
    """Returns (header_row, df_preview, cols, idx_name, idx_pass, idx_nat, idx_exp, is_complete)."""
    header_row = _guess_header_row(raw_df)
    df_preview = raw_df.iloc[header_row + 1:].copy()
    df_preview.columns = [
        str(c).replace("\n", " ").strip() if str(c).strip() else f"Col_{i}"
        for i, c in enumerate(raw_df.iloc[header_row])
    ]
    cols = ["(None)"] + list(df_preview.columns)

    idx_name = _find_col_index(cols, ("student name", "full name", "name", "nama", "student"))
    idx_pass = _find_col_index(cols, ("passport", "pass no", "travel doc", "doc no"))
    idx_nat = _find_col_index(cols, ("nationality", "country", "nation", "citizenship"))
    idx_exp = _find_col_index(cols, ("visa exp", "expired", "expiry", "pass exp"))

    is_complete = bool(idx_name and idx_pass and idx_nat)
    return header_row, df_preview, cols, idx_name, idx_pass, idx_nat, idx_exp, is_complete


def smart_parse_line(line):
    """Automatically detects Name, Passport, Nationality, and Visa Expiry in ANY order."""
    if "\t" in line:
        parts = [p.strip() for p in line.split("\t") if p.strip()]
    elif "," in line:
        parts = [p.strip() for p in line.split(",") if p.strip()]
    else:
        parts = [p.strip() for p in re.split(r"\s{2,}", line.strip()) if p.strip()]

    if len(parts) < 3:
        return None
    if detect(parts[0]) == "Student Name" and ("passport" in line.lower() or "nationality" in line.lower()):
        return "HEADER"

    name, passport, nationality, visa_exp = "", "", "", ""
    leftovers = []
    for p in parts:
        clean_p = p.strip()
        nat = _find_nationality(clean_p)
        if not nationality and nat:
            nationality = nat
            continue
        if not visa_exp and _DATE_RE.match(clean_p):
            visa_exp = re.sub(r"\s*\([^)]*\)$", "", clean_p).strip()
            continue
        no_space = clean_p.replace(" ", "")
        if not passport and _PASSPORT_RE.match(no_space) and sum(ch.isdigit() for ch in no_space) >= 4:
            passport = no_space.upper()
            continue
        leftovers.append(clean_p)

    for item in leftovers:
        if any(h in item.upper() for h in _PROGRAM_HINTS) and len(leftovers) > 1:
            continue
        if not name:
            name = item
    if not name and leftovers:
        name = leftovers[0]

    if passport and nationality:
        return {"Student Name": name, "Passport No": passport, "Nationality": nationality, "VISA EXP": visa_exp}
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
    st.caption("Smart auto-detect: upload any Excel/CSV or paste columns in any order.")
    st.subheader("1. Add students")
    up, paste = st.tabs(["Upload file", "Paste list"])

    with up:
        file = st.file_uploader("Excel or CSV file", type=["xlsx", "csv"])
        if file:
            try:
                tabs = read_file(file.getvalue(), file.name)
                tab = st.selectbox("Tab", list(tabs))
                raw_df = pd.DataFrame(tabs[tab])

                header_row, df_preview, cols, idx_name, idx_pass, idx_nat, idx_exp, is_complete = _auto_detect_sheet(raw_df)

                if is_complete:
                    c_name, c_pass, c_nat, c_exp = cols[idx_name], cols[idx_pass], cols[idx_nat], cols[idx_exp]
                    exp_txt = f" · Visa Exp = **{c_exp}**" if idx_exp else ""
                    st.success(
                        f"✅ Auto-detected (Header Row {header_row + 1}): "
                        f"Name = **{c_name}** · Passport = **{c_pass}** · Country = **{c_nat}**{exp_txt}"
                    )
                else:
                    st.warning("Could not auto-detect Name, Passport, and Country. Please match your Excel columns below:")
                    manual_row = st.number_input(
                        "Header row number (1 = first row)",
                        min_value=1, max_value=min(20, len(raw_df)),
                        value=header_row + 1,
                    ) - 1
                    if manual_row != header_row:
                        df_preview = raw_df.iloc[manual_row + 1:].copy()
                        df_preview.columns = [
                            str(c).replace("\n", " ").strip() if str(c).strip() else f"Col_{i}"
                            for i, c in enumerate(raw_df.iloc[manual_row])
                        ]
                        cols = ["(None)"] + list(df_preview.columns)
                        idx_name = _find_col_index(cols, ("student name", "full name", "name", "nama", "student"))
                        idx_pass = _find_col_index(cols, ("passport", "pass no", "travel doc", "doc no"))
                        idx_nat = _find_col_index(cols, ("nationality", "country", "nation", "citizenship"))
                        idx_exp = _find_col_index(cols, ("visa exp", "expired", "expiry", "pass exp"))

                    m1, m2, m3, m4 = st.columns(4)
                    c_name = m1.selectbox("Student Name", cols, index=idx_name)
                    c_pass = m2.selectbox("Passport No", cols, index=idx_pass)
                    c_nat = m3.selectbox("Nationality / Country", cols, index=idx_nat)
                    c_exp = m4.selectbox("Visa Expiry (optional)", cols, index=idx_exp)

                if st.button("Add students from file", type="primary"):
                    if c_pass == "(None)":
                        st.error("Please select the Passport No column.")
                    else:
                        mapped = pd.DataFrame({
                            "Student Name": df_preview[c_name] if c_name != "(None)" else "",
                            "Passport No": df_preview[c_pass],
                            "Nationality": df_preview[c_nat] if c_nat != "(None)" else "",
                            "VISA EXP": df_preview[c_exp] if c_exp != "(None)" else "",
                        })
                        add_quick(mapped)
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

    # ---------- 2. Smart Selective Run Check ----------
    st.subheader("2. Run check")
    total_rows = len(S.quick)
    selected_idx = list(S.quick.index)

    with st.container(border=True):
        mode = st.radio(
            "Select who to check:",
            ["All students", "First N", "Last N", "Range (From – To)", "Specific students"],
            horizontal=True,
            key="quick_check_mode",
        )

        if mode == "First N":
            n = st.number_input("How many from the top?", min_value=1, max_value=total_rows, value=min(5, total_rows))
            selected_idx = list(S.quick.index[:int(n)])

        elif mode == "Last N":
            n = st.number_input("How many from the bottom?", min_value=1, max_value=total_rows, value=min(10, total_rows))
            selected_idx = list(S.quick.index[-int(n):])

        elif mode == "Range (From – To)":
            r1, r2 = st.columns(2)
            start = r1.number_input("From row #", min_value=1, max_value=total_rows, value=1)
            end = r2.number_input("To row #", min_value=int(start), max_value=total_rows, value=min(int(start) + 3, total_rows))
            selected_idx = list(S.quick.index[int(start) - 1 : int(end)])

        elif mode == "Specific students":
            options = {
                i: f"#{i + 1} · {S.quick.loc[i, 'Student Name']} ({S.quick.loc[i, 'Passport No']})"
                for i in S.quick.index
            }
            selected_idx = st.multiselect(
                "Search & pick exact student(s) by name or passport:",
                options=list(options.keys()),
                format_func=lambda i: options[i],
                placeholder="Type a name or passport number…",
            )

        btn_label = f"Check Selected ({len(selected_idx)} student{'s' if len(selected_idx) != 1 else ''})"
        a, b = st.columns([4, 1])
        if b.button("Clear list", width="stretch"):
            S.quick = clean(pd.DataFrame(columns=COLS))
            st.rerun()
        if a.button(btn_label, type="primary", width="stretch", disabled=len(selected_idx) == 0):
            subset = S.quick.loc[selected_idx].copy()
            run_checks(subset)
            S.quick.update(subset)
            st.toast(f"Updated status for {len(selected_idx)} student(s)!")

    st.subheader("3. Review and export")
    show_kpis(S.quick)
    show_results(S.quick, "quick")
