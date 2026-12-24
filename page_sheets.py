"""Page 2: My Google Sheets (Pro Edition: Multi-Tab Picker + Unified Manage & Add + Auto-Push Toggle)."""
import html
import re
import pandas as pd
import streamlit as st

from core import (
    BASIC, COLS, COMPUTED, COUNTRIES, NATIONS, RESULT, clean,
    db_list_sheets, db_mirror_students, db_save_sheet, detect, fail,
    get_gspread_client, get_supabase, list_tabs, needs_check, pull_sheet,
    push_sheet, read_file, run_checks, show_kpis, show_results, text, upload_picker,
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
    countries = [p for p in parts if _find_nationality(p)]
    if countries:  # the last match wins, so a student named "Jordan" stays a name
        nationality = _find_nationality(countries[-1])
        parts.remove(countries[-1])
    leftovers = []
    for p in parts:
        clean_p = p.strip()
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
        | df["Visa Alert"].astype(str).str.contains("Expired|Exp in", case=False, na=False)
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
    new = clean(new_rows_df)
    p = new["Passport No"]
    # Only incoming duplicates are skipped; existing sheet rows are never removed
    new = new[(p == "") | (~p.isin(df["Passport No"]) & ~p.duplicated())]
    book["df"] = clean(pd.concat([df, new], ignore_index=True), keep_any=True)
    st.session_state.ver += 1
    st.session_state.flash = f"Added {len(new)} new student(s). Click Save & Push to sync."
    st.rerun()


def _current_df(book, current):
    """Return the table including unsaved editor changes."""
    draft = book.get("draft")
    if draft and draft[0] == f"editor_{current}_{st.session_state.ver}":
        return clean(draft[1], keep_any=True)
    return book["df"]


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
                user_id = st.session_state.user["id"] if st.session_state.get("user") else None
                saved = db_save_sheet(name.strip(), url.strip(), tab.strip(), sheet.get("id"), user_id=user_id)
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
                Two-way sync · Multi-Tab Picker · Smart Selective Check · Live Auto-Push Toggle · Excel Upload · Urgent Follow-Up
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not get_supabase():
        st.error("Add SUPABASE_URL and SUPABASE_KEY to your secrets to save sheets.")
        return
    try:
        user_id = S.user["id"] if S.get("user") else None
        sheets = {str(s["id"]): s for s in db_list_sheets(user_id=user_id)}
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

    col_sel, col_tab, col_info = st.columns([1.8, 1.4, 1.3])
    with col_sel:
        current = st.selectbox("Active Sheet", ids, format_func=lambda i: sheets[i]["name"], key="picker")
    st.query_params["sheet"] = current
    sheet = dict(sheets[current])

    available_tabs = list_tabs(sheet["sheet_url"])
    saved_tab = sheet.get("sheet_tab") or (available_tabs[0] if available_tabs else "")

    with col_tab:
        if available_tabs:
            tab_idx = available_tabs.index(saved_tab) if saved_tab in available_tabs else 0
            chosen_tab = st.selectbox(
                "Select Tab",
                available_tabs,
                index=tab_idx,
                key=f"tab_picker_{current}",
            )
            sheet["sheet_tab"] = chosen_tab
        else:
            chosen_tab = sheet.get("sheet_tab") or ""
            st.caption("Single tab / auto")

    synced = sheet.get("last_synced_at")
    when = pd.to_datetime(synced).tz_convert("Asia/Kuala_Lumpur").strftime("%d %b %Y, %H:%M") if synced else "Never"

    with col_info:
        st.markdown(
            f'<div style="padding-top:26px;font-size:0.84rem;color:#475569;text-align:right;white-space:nowrap;">'
            f'Tab: <strong>{html.escape(sheet.get("sheet_tab") or "first tab")}</strong> · '
            f'Synced: <strong>{when}</strong> · '
            f'<a href="{sheet["sheet_url"]}" target="_blank" style="color:#8B1515;font-weight:600;text-decoration:none;">Open Sheet ↗</a>'
            f'</div>',
            unsafe_allow_html=True,
        )

    # If the tab list cannot be loaded, stay on the tab already open so edits are not reloaded away
    if not available_tabs and S.book and S.book["id"] == sheet["id"] and S.book["source"][0] == sheet["sheet_url"]:
        sheet["sheet_tab"] = S.book["source"][1]
    # Database records follow the saved tab only
    saved_record_tab = sheets[current].get("sheet_tab") or (available_tabs or [None])[0]
    is_saved_tab = sheet.get("sheet_tab") == saved_record_tab

    source = (sheet["sheet_url"], sheet.get("sheet_tab"))
    if not S.book or S.book["id"] != sheet["id"] or S.book["source"] != source:
        S.book = None
        try:
            with st.spinner(f"Loading {sheet['name']} ({sheet.get('sheet_tab') or 'first tab'})…"):
                load_sheet(sheet)
        except Exception as e:
            fail("Could not load this sheet.", e)

    # ---------- Unified & Clean: Manage Sheets + Add Students ----------
    with st.expander("⚙️ Manage Sheets & Add Students (Upload / Paste / Edit)", expanded=False):
        t_up, t_paste, t_add, t_edit = st.tabs([
            "📁 Upload Excel / CSV",
            "📋 Smart Paste",
            "➕ Add New Sheet",
            "⚙️ Edit / Delete Sheet",
        ])

        with t_up:
            if not S.book:
                st.info("Load a valid sheet first to add students.")
            else:
                file = st.file_uploader("Upload Excel or CSV file", type=["xlsx", "csv"], key=f"up_{current}")
                if file:
                    try:
                        mapped = upload_picker(file, f"up_{current}")
                        if mapped is not None:
                            _merge_into_sheet(S.book, _current_df(S.book, current), mapped)
                    except Exception as e:
                        fail("Could not read this file.", e)

        with t_paste:
            if not S.book:
                st.info("Load a valid sheet first to add students.")
            else:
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
                            _merge_into_sheet(S.book, _current_df(S.book, current), pd.DataFrame(rows))
                        if bad:
                            st.error(f"Skipped incomplete lines: {', '.join(bad)}")

        with t_add:
            sheet_form()

        with t_edit:
            sheet_form(sheet)
            sure = st.checkbox(
                "Remove this saved entry and its stored results. The Google Sheet stays intact.",
                key=f"sure_{current}",
            )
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

    if not S.book:
        return

    book, df = S.book, S.book["df"]
    writable = get_gspread_client() is not None

    if book.get("changelog"):
        st.success(f"📋 **What Changed:** {book['changelog']}")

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
                selected_idx = list(df.index[[needs_check(r) for _, r in df.iterrows()]])
                st.caption(f"Found **{len(selected_idx)}** pending student(s) ready to check.")
            elif mode == "All":
                selected_idx = list(df.index)
                st.caption(f"Will re-check all **{len(selected_idx)}** students.")
            elif mode == "First N":
                n = st.number_input("First N rows", 1, max(1, len(df)), min(5, max(1, len(df))), key=f"fn_{current}_{len(df)}")
                selected_idx = list(df.index[:int(n)])
            elif mode == "Last N":
                n = st.number_input("Last N rows", 1, max(1, len(df)), min(10, max(1, len(df))), key=f"ln_{current}_{len(df)}")
                selected_idx = list(df.index[-int(n):])
            elif mode == "Range":
                r1, r2 = st.columns(2)
                s_row = r1.number_input("From #", 1, max(1, len(df)), 1, key=f"rf_{current}_{len(df)}")
                e_row = r2.number_input("To #", int(s_row), max(1, len(df)), min(int(s_row) + 4, max(1, len(df))), key=f"rt_{current}_{len(df)}_{s_row}")
                selected_idx = list(df.index[int(s_row) - 1 : int(e_row)])
            elif mode == "Specific / 1 Row":
                opts = {i: f"#{i + 1} · {df.loc[i, 'Student Name']} ({df.loc[i, 'Passport No']})" for i in df.index}
                selected_idx = st.multiselect(
                    "Pick 1 or more students:",
                    options=list(opts.keys()),
                    format_func=lambda i: opts[i],
                    placeholder="Search name or passport…",
                    key=f"sp_{current}_{S.ver}",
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
                book.pop("changelog", None)
                S.flash = "Pulled the latest rows from Google Sheets."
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

    # Restore unsaved edits if the editor was cleared by visiting another page
    ekey = f"editor_{current}_{S.ver}"
    draft = book.get("draft")
    if draft and draft[0] == ekey and ekey not in S:
        book["df"] = df = clean(draft[1], keep_any=True)
        S.ver += 1
        ekey = f"editor_{current}_{S.ver}"

    tab_edit, tab_export = st.tabs(["✏️ Edit & Live Table", "🔍 Search, Filter & Export"])

    with tab_edit:
        st.caption("Click any cell to edit, add rows at the bottom, or select rows and press Delete. Push before switching sheets.")
        empty = [col for col in df if col.startswith("Unnamed") and not df[col].map(text).any()]
        table_slot = st.empty()
        with table_slot.container():
            edited = st.data_editor(
                df, num_rows="dynamic", width="stretch", hide_index=True, key=ekey,
                column_order=[col for col in BASIC + RESULT if col not in empty],
                disabled=COMPUTED,
            )

    book["draft"] = (ekey, edited)

    with tab_export:
        show_results(clean(edited, keep_any=True), f"sheet_{current}")

    # ---------- Run Selective Check & Auto/Manual Push ----------
    if run_selected or push:
        chosen = set(df.loc[selected_idx, "Passport No"]) - {""}
        before_snapshot = clean(edited, keep_any=True)
        book["df"] = df = before_snapshot.copy()
        S.ver += 1

        if run_selected:
            # Select by passport: row numbers shift when rows are added or deleted
            if mode == "All":
                rows = list(df.index)
            elif mode == "Pending Only":
                rows = [i for i, r in df.iterrows() if needs_check(r)]
            else:
                rows = list(df.index[df["Passport No"].isin(chosen)])
            if rows:
                if run_checks(df, rows, live_slot=table_slot):
                    book["changelog"] = _compute_changelog(before_snapshot, df)

                    # Auto-Push if toggle is ON
                    if auto_push and writable:
                        try:
                            with st.spinner("Auto-pushing live results to Google Sheets…"):
                                push_sheet(sheet, df, book["layout"])
                            try:
                                if is_saved_tab:
                                    db_mirror_students(sheet["id"], df)
                                S.flash = f"✅ Checked {len(rows)} student(s) & auto-pushed to Google Sheets{' + Supabase' if is_saved_tab else ''}!"
                            except Exception as e:
                                S.flash = f"✅ Checked & pushed to Google Sheets! (Supabase note: {str(e)[:120]})"
                        except Exception as e:
                            fail("Checked successfully, but Auto-Push failed. Your edits are still here — try 'Save & Push'.", e)
                            return
                    else:
                        S.flash = f"Checked {len(rows)} student(s)! Review and click Save & Push."
                    st.rerun()

        if push:
            try:
                with st.spinner("Writing to Google Sheets…"):
                    push_sheet(sheet, df, book["layout"])
            except Exception as e:
                fail("Push failed. Your edits are still here.", e)
                return
            try:
                if is_saved_tab:
                    db_mirror_students(sheet["id"], df)
                S.flash = "Saved to Google Sheets & Supabase." if is_saved_tab else "Saved to Google Sheets."
                book.pop("changelog", None)
            except Exception as e:
                S.flash = f"Google Sheet saved, but Supabase was not updated: {str(e)[:150]}"
            st.rerun()
