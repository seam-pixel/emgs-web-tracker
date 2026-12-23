"""Page 2: My Google Sheets (Pro Edition: 6 Smart Features + Direct Excel Upload + Auto-Push Toggle)."""
import html
import re
import pandas as pd
import streamlit as st

from core import (
    BASIC, COLS, COMPUTED, COUNTRIES, NATIONS, RESULT, clean,
    db_list_sheets, db_mirror_students, db_save_sheet, detect, fail,
    get_gspread_client, get_supabase, needs_check, pull_sheet,
    push_sheet, read_file, run_checks, show_kpis, show_results, text,
)

# ---------- Smart Paste & Auto-Detect Helpers ----------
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
    for i, c in enumerate(cols):
        if i == 0:
            continue
        low = c.lower()
        if any(k in low for k in keywords):
            return i
    return 0


def _auto_detect_sheet(raw_df):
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


def _compute_changelog(before_df, after_df):
    if before_df is None or after_df is None or before_df.empty or after_df.empty:
        return ""
    b = before_df.set_index("Passport No", drop=False)
    a = after_df.set_index("Passport No", drop=False)
    common = [p for p in a.index if p and p in b.index]

    newly_approved, status_changed, new_alerts = 0, 0, 0
    for p in common:
        old_row = b.loc[p].iloc[0] if isinstance(b.loc[p], pd.DataFrame) else b.loc[p]
        new_row = a.loc[p].iloc[0] if isinstance(a.loc[p], pd.DataFrame) else a.loc[p]
        old_pct, new_pct = str(old_row["EMGS %"]), str(new_row["EMGS %"])
        old_st, new_st = str(old_row["Status"]), str(new_row["Status"])
        old_col, new_col = str(old_row["Color"]), str(new_row["Color"])

        if old_st != new_st or old_pct != new_pct:
            status_changed += 1
        if "100" in new_pct and "100" not in old_pct:
            newly_approved += 1
        if "Red" in new_col and "Red" not in old_col:
            new_alerts += 1

    parts = []
    if newly_approved:
        parts.append(f"🎉 **{newly_approved}** newly 100% Approved")
    if status_changed:
        parts.append(f"🔄 **{status_changed}** status updated")
    if new_alerts:
        parts.append(f"🚨 **{new_alerts}** new Red/Alert")
    return " · ".join(parts) if parts else "Checked successfully — no status changes from previous state."


def _get_urgent_df(df):
    if df.empty:
        return df
    mask = (
        df["Color"].astype(str).str.contains("Red", case=False, na=False)
        | df["Stuck Alert"].astype(str).str.contains("Stuck", case=False, na=False)
        | df["Visa Alert"].astype(str).str.contains("Expired|Expiring", case=False, na=False)
    )
    return df[mask].copy()


def _format_whatsapp_report(sheet_name, urgent_df):
    lines = [f"🚨 *INSO EMGS Urgent Follow-Up ({sheet_name})*", f"Total Urgent: {len(urgent_df)} student(s)", ""]
    for idx, (_, r) in enumerate(urgent_df.head(30).iterrows(), 1):
        alerts = [x for x in [str(r.get("Stuck Alert", "")).strip(), str(r.get("Visa Alert", "")).strip()] if x and x != "Completed"]
        alert_str = " | ".join(alerts) if alerts else str(r.get("Status", "Check"))
        lines.append(f"{idx}. *{r.get('Student Name', 'N/A')}* ({r.get('Passport No', '')}) — {r.get('EMGS %', '')} [{alert_str}]")
    if len(urgent_df) > 30:
        lines.append(f"...and {len(urgent_df) - 30} more in the sheet.")
    return "\n".join(lines)


def _merge_into_sheet(book, df, new_rows_df):
    new_df = clean(new_rows_df)
    merged = clean(pd.concat([df, new_df], ignore_index=True))
    merged = merged[(merged["Passport No"] == "") | ~merged["Passport No"].duplicated()].reset_index(drop=True)
    added = len(merged) - len(df)
    book["df"] = merged
    st.session_state.ver += 1
    st.toast(f"Added {added} new student(s)! Click 'Save & Push' to sync to Google Sheet.")
    st.rerun()


def load_sheet(sheet):
    S = st.session_state
    df, layout = pull_sheet(sheet)
    S.ver += 1
    S.book = {"id": sheet["id"], "source": (sheet["sheet_url"], sheet.get("sheet_tab")), "df": df, "layout": layout}


def sheet_form(sheet=None):
    sheet = sheet or {}
    with st.form(f"sheet_{sheet.get('id', 'new')}"):
        name = st.text_input("Sheet display name", sheet.get("name", ""))
        url = st.text_input("Google Sheet URL", sheet.get("sheet_url", ""))
        tab = st.text_input("Tab name (optional, blank means first tab)", sheet.get("sheet_tab") or "")
        if st.form_submit_button("Save changes" if sheet else "Add sheet", type="primary"):
            if not name.strip() or "docs.google.com/spreadsheets/d/" not in url:
                st.error("Enter a name and a valid Google Sheet URL.")
                return
            try:
                saved = db_save_sheet(name.strip(), url.strip(), tab.strip(), sheet.get("id"))
                st.query_params["sheet"] = str(saved)
                st.session_state.pop("picker", None)
                st.rerun()
            except Exception as e:
                fail("Could not save. Check that you ran the SQL migration.", e)


def page_sheets():
    S = st.session_state

    st.markdown(
        """
        <div style="
            background:#FFFFFF;border:1px solid #E2E8F0;border-left:5px solid #8B1515;
            border-radius:12px;padding:18px 24px;margin-bottom:18px;
            box-shadow:0 1px 4px rgba(15,23,42,0.04);
        ">
            <h1 style="margin:0;color:#0F172A;font-size:1.5rem !important;">📊 My Google Sheets</h1>
            <p style="margin:4px 0 0 0;color:#64748B;font-size:0.9rem;">
                Two-way sync · Smart Selective Check · Live Auto-Push Toggle · Excel Upload · Urgent Follow-Up
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not get_supabase():
        st.error("Add SUPABASE_URL and SUPABASE_KEY to your secrets to save sheets.")
        return
    try:
        sheets = {str(s["id"]): s for s in db_list_sheets()}
    except Exception as e:
        fail("Could not load your saved sheets.", e)
        return

    if not sheets:
        with st.expander("+ Add New Sheet", expanded=True):
            sheet_form()
        return

    wanted = st.query_params.get("sheet")
    ids = list(sheets)
    if S.get("picker") not in ids:
        S.picker = wanted if wanted in ids else ids[0]

    col_sel, col_info = st.columns([2, 1])
    with col_sel:
        current = st.selectbox("Active Sheet", ids, format_func=lambda i: sheets[i]["name"], key="picker")
    st.query_params["sheet"] = current
    sheet = sheets[current]

    synced = sheet.get("last_synced_at")
    when = pd.to_datetime(synced).tz_convert("Asia/Kuala_Lumpur").strftime("%d %b %Y, %H:%M") if synced else "Never"

    with col_info:
        st.markdown(
            f'<div style="padding-top:26px;font-size:0.88rem;color:#475569;text-align:right;">'
            f'Tab: <strong>{html.escape(sheet.get("sheet_tab") or "first tab")}</strong> · '
            f'Synced: <strong>{when}</strong> · '
            f'<a href="{sheet["sheet_url"]}" target="_blank" style="color:#8B1515;font-weight:600;text-decoration:none;">Open Sheet ↗</a>'
            f'</div>',
            unsafe_allow_html=True,
        )

    with st.expander("⚙️ Manage Sheets (Add / Edit / Delete)"):
        t_add, t_edit = st.tabs(["+ Add New Sheet", "Edit / Delete Current"])
        with t_add:
            sheet_form()
        with t_edit:
            sheet_form(sheet)
            sure = st.checkbox("Remove this saved entry and its stored results. The Google Sheet stays intact.",
                               key=f"sure_{current}")
            if st.button("Delete saved sheet", disabled=not sure):
                try:
                    get_supabase().table("students").delete().eq("watchlist_id", sheet["id"]).execute()
                    get_supabase().table("watchlists").delete().eq("id", sheet["id"]).execute()
                    S.book = None
                    S.pop("picker", None)
                    st.query_params.clear()
                    st.rerun()
                except Exception as e:
                    fail("Could not delete this entry.", e)

    source = (sheet["sheet_url"], sheet.get("sheet_tab"))
    if not S.book or S.book["id"] != sheet["id"] or S.book["source"] != source:
        S.book = None
        try:
            with st.spinner(f"Loading {sheet['name']}…"):
                load_sheet(sheet)
        except Exception as e:
            fail("Could not load this sheet.", e)

    if not S.book:
        return

    book, df = S.book, S.book["df"]
    writable = get_gspread_client() is not None

    if S.get("last_changelog"):
        st.success(f"📋 **What Changed:** {S.last_changelog}")

    show_kpis(df)

    # ---------- Smart Selective Check, Auto-Push Toggle & Action Bar ----------
    with st.container(border=True):
        c1, c2, c3 = st.columns([2, 2, 1.2])
        mode = c1.radio(
            "Smart Check Target:",
            ["Pending Only", "All", "First N", "Last N", "Range", "Specific / 1 Row"],
            horizontal=True,
            key=f"sheet_mode_{current}",
        )

        selected_idx = list(df.index)
        with c2:
            if mode == "Pending Only":
                selected_idx = list(df[df.apply(needs_check, axis=1)].index)
                st.caption(f"Found **{len(selected_idx)}** pending student(s) ready to check.")
            elif mode == "All":
                selected_idx = list(df.index)
                st.caption(f"Will re-check all **{len(selected_idx)}** students.")
            elif mode == "First N":
                n = st.number_input("First N rows", 1, max(1, len(df)), min(5, max(1, len(df))), key=f"fn_{current}")
                selected_idx = list(df.index[:int(n)])
            elif mode == "Last N":
                n = st.number_input("Last N rows", 1, max(1, len(df)), min(10, max(1, len(df))), key=f"ln_{current}")
                selected_idx = list(df.index[-int(n):])
            elif mode == "Range":
                r1, r2 = st.columns(2)
                s_row = r1.number_input("From #", 1, max(1, len(df)), 1, key=f"rf_{current}")
                e_row = r2.number_input("To #", int(s_row), max(1, len(df)), min(int(s_row) + 4, max(1, len(df))), key=f"rt_{current}")
                selected_idx = list(df.index[int(s_row) - 1 : int(e_row)])
            elif mode == "Specific / 1 Row":
                opts = {i: f"#{i + 1} · {df.loc[i, 'Student Name']} ({df.loc[i, 'Passport No']})" for i in df.index}
                selected_idx = st.multiselect(
                    "Pick 1 or more students:",
                    options=list(opts.keys()),
                    format_func=lambda i: opts[i],
                    placeholder="Search name or passport…",
                    key=f"sp_{current}",
                )

        with c3:
            urgent_df = _get_urgent_df(df)
            show_urgent = st.toggle(f"🚨 Urgent ({len(urgent_df)})", value=False, key=f"urg_{current}")
            auto_push = st.toggle(
                "🔄 Auto-Push to Sheet",
                value=True,
                disabled=not writable,
                help="ON: Automatically pushes results to Google Sheets right after checking. OFF: Review first, then click Save & Push.",
                key=f"autopush_{current}",
            )

        a, b, c = st.columns(3)
        if a.button("📥 Pull Latest", width="stretch"):
            try:
                load_sheet(sheet)
                S.pop("last_changelog", None)
                st.toast("Pulled latest rows from Google Sheets.")
                st.rerun()
            except Exception as e:
                fail("Pull failed.", e)

        run_selected = b.button(
            f"⚡ Check Selected ({len(selected_idx)})",
            type="primary",
            width="stretch",
            disabled=len(selected_idx) == 0,
        )
        push = c.button("💾 Save & Push", width="stretch", disabled=not writable)

    # ---------- Add Students: Direct Excel/CSV Upload + Smart Paste ----------
    with st.expander("➕ Add Students to Sheet (Upload Excel/CSV or Smart Paste)"):
        t_up, t_paste = st.tabs(["📁 Upload Excel / CSV", "📋 Smart Paste List"])

        with t_up:
            file = st.file_uploader("Upload Excel or CSV file", type=["xlsx", "csv"], key=f"up_{current}")
            if file:
                try:
                    tabs = read_file(file.getvalue(), file.name)
                    tab = st.selectbox("Select Tab", list(tabs), key=f"tab_{current}")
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
                        st.warning("Could not auto-detect all 3 columns. Match them manually below:")
                        manual_row = st.number_input("Header row #", 1, min(20, len(raw_df)), header_row + 1, key=f"hr_{current}") - 1
                        if manual_row != header_row:
                            df_preview = raw_df.iloc[manual_row + 1:].copy()
                            df_preview.columns = [
                                str(col).replace("\n", " ").strip() if str(col).strip() else f"Col_{i}"
                                for i, col in enumerate(raw_df.iloc[manual_row])
                            ]
                            cols = ["(None)"] + list(df_preview.columns)
                            idx_name = _find_col_index(cols, ("student name", "full name", "name", "nama", "student"))
                            idx_pass = _find_col_index(cols, ("passport", "pass no", "travel doc", "doc no"))
                            idx_nat = _find_col_index(cols, ("nationality", "country", "nation", "citizenship"))
                            idx_exp = _find_col_index(cols, ("visa exp", "expired", "expiry", "pass exp"))

                        m1, m2, m3, m4 = st.columns(4)
                        c_name = m1.selectbox("Student Name", cols, index=idx_name, key=f"mn_{current}")
                        c_pass = m2.selectbox("Passport No", cols, index=idx_pass, key=f"mp_{current}")
                        c_nat = m3.selectbox("Nationality", cols, index=idx_nat, key=f"mna_{current}")
                        c_exp = m4.selectbox("Visa Expiry (opt)", cols, index=idx_exp, key=f"me_{current}")

                    if st.button("Add uploaded students to sheet", type="primary", key=f"btn_up_{current}"):
                        if c_pass == "(None)":
                            st.error("Please select the Passport No column.")
                        else:
                            mapped = pd.DataFrame({
                                "Student Name": df_preview[c_name] if c_name != "(None)" else "",
                                "Passport No": df_preview[c_pass],
                                "Nationality": df_preview[c_nat] if c_nat != "(None)" else "",
                                "VISA EXP": df_preview[c_exp] if c_exp != "(None)" else "",
                            })
                            _merge_into_sheet(book, df, mapped)
                except Exception as e:
                    fail("Could not read this file.", e)

        with t_paste:
            with st.form(f"sheet_paste_{current}", clear_on_submit=True):
                raw = st.text_area(
                    "One student per line (Name, Passport, Visa Exp, Country in any order):",
                    placeholder="ADEN MOHAMED ABDALAH\tP01763127\t30 Dec 2026\tSOMALIA",
                    height=100,
                )
                if st.form_submit_button("Add pasted students to sheet", type="primary"):
                    rows, bad = [], []
                    for num, line in enumerate(raw.splitlines(), 1):
                        if not line.strip():
                            continue
                        parsed = smart_parse_line(line)
                        if parsed == "HEADER":
                            continue
                        if parsed:
                            rows.append(parsed)
                        else:
                            bad.append(str(num))
                    if rows:
                        _merge_into_sheet(book, df, pd.DataFrame(rows))
                    if bad:
                        st.error(f"Skipped incomplete lines: {', '.join(bad)}")

    # Urgent Follow-Up WhatsApp Export Card
    if show_urgent:
        with st.container(border=True):
            st.subheader(f"🚨 Urgent Follow-Up ({len(urgent_df)} students)")
            if urgent_df.empty:
                st.success("No urgent, stuck, or expiring students right now!")
            else:
                st.caption("Copy this ready-to-send summary for your team WhatsApp group:")
                st.code(_format_whatsapp_report(sheet["name"], urgent_df), language=None)
                show_results(urgent_df, f"urgent_{current}")

    if not writable:
        st.warning("Read-only: add GCP_SERVICE_ACCOUNT_JSON to your secrets to push changes.")

    tab_edit, tab_export = st.tabs(["✏️ Edit & Live Table", "🔍 Search, Filter & Export"])

    with tab_edit:
        st.caption("Click any cell to edit, add rows at the bottom, or select rows and press Delete. Push before switching sheets.")
        empty = [col for col in df if col.startswith("Unnamed") and not df[col].map(text).any()]
        table_slot = st.empty()
        with table_slot.container():
            edited = st.data_editor(
                df, num_rows="dynamic", width="stretch", hide_index=True, key=f"editor_{current}_{S.ver}",
                column_order=[col for col in BASIC + RESULT if col not in empty],
                disabled=COMPUTED,
            )

    with tab_export:
        show_results(clean(edited, keep_any=True), f"sheet_{current}")

    # ---------- Run Selective Check & Auto/Manual Push ----------
    if run_selected or push:
        before_snapshot = df.copy()
        book["df"] = df = clean(edited, keep_any=True)
        S.ver += 1

        if run_selected:
            valid_idx = [i for i in selected_idx if i in df.index]
            if valid_idx:
                subset = df.loc[valid_idx].copy()
                if run_checks(subset, only_pending=False, live_slot=table_slot):
                    df.update(subset)
                    book["df"] = df
                    S.last_changelog = _compute_changelog(before_snapshot, df)

                    # Auto-Push if toggle is ON
                    if auto_push and writable:
                        try:
                            with st.spinner("Auto-pushing live results to Google Sheets…"):
                                push_sheet(sheet, df, book["layout"])
                            try:
                                db_mirror_students(sheet["id"], df)
                                S.flash = f"✅ Checked {len(valid_idx)} student(s) & auto-pushed to Google Sheets + Supabase!"
                            except Exception as e:
                                S.flash = f"✅ Checked & pushed to Google Sheets! (Supabase note: {str(e)[:120]})"
                        except Exception as e:
                            fail("Checked successfully, but Auto-Push failed. Your edits are still here — try 'Save & Push'.", e)
                            return
                    else:
                        S.flash = f"Checked {len(valid_idx)} student(s)! Review and click Save & Push."
                    st.rerun()

        if push:
            try:
                with st.spinner("Writing to Google Sheets…"):
                    push_sheet(sheet, df, book["layout"])
            except Exception as e:
                fail("Push failed. Your edits are still here.", e)
                return
            try:
                db_mirror_students(sheet["id"], df)
                S.flash = "Saved to Google Sheets & Supabase."
                S.pop("last_changelog", None)
            except Exception as e:
                S.flash = f"Google Sheet saved, but Supabase was not updated: {str(e)[:150]}"
            st.rerun()
