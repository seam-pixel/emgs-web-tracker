"""Page 2: My Google Sheets (Two-way sync with Supabase & Google Sheets)."""
import html
import pandas as pd
import streamlit as st

from core import (
    BASIC, COLS, COMPUTED, RESULT, clean, db_list_sheets, db_mirror_students,
    db_save_sheet, fail, get_gspread_client, get_supabase, needs_check,
    pull_sheet, push_sheet, run_checks, show_kpis, show_results, text,
)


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

    # Clean Dashboard Header
    st.markdown(
        """
        <div style="
            background:#FFFFFF;border:1px solid #E2E8F0;border-left:5px solid #8B1515;
            border-radius:12px;padding:18px 24px;margin-bottom:18px;
            box-shadow:0 1px 4px rgba(15,23,42,0.04);
        ">
            <h1 style="margin:0;color:#0F172A;font-size:1.5rem !important;">📊 My Google Sheets</h1>
            <p style="margin:4px 0 0 0;color:#64748B;font-size:0.9rem;">
                Two-way sync between INSO EMGS Tracker and your team's live Google Sheets.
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

    # Compact Sheet Selector Row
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

    # Manage Sheets Expander (collapsed by default to keep UI clean)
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

    # Load Sheet Data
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

    # Top KPI Overview
    st.markdown("<div style='margin-top:8px;'></div>", unsafe_allow_html=True)
    show_kpis(df)

    # Action Toolbar Card
    with st.container(border=True):
        a, b, c, d = st.columns(4)
        if a.button("📥 Pull Latest", width="stretch", help="Pulls latest rows and auto-checks only new/pending students."):
            try:
                load_sheet(sheet)
                pending_count = int(S.book["df"].apply(needs_check, axis=1).sum())
                if pending_count > 0:
                    st.toast(f"Found {pending_count} new/pending student(s). Auto-checking…")
                    run_checks(S.book["df"], only_pending=True)
                    S.ver += 1
                    S.flash = f"Pulled & auto-checked {pending_count} new/pending student(s)!"
                    st.rerun()
                else:
                    st.toast("Pulled latest rows. No new pending students found.")
            except Exception as e:
                fail("Pull failed.", e)

        check_pending = b.button("⚡ Check Pending", type="primary", width="stretch")
        check_all = c.button("🔄 Re-check All", width="stretch")
        push = d.button("💾 Save & Push", width="stretch", disabled=not writable)

    if not writable:
        st.warning("Read-only: add GCP_SERVICE_ACCOUNT_JSON to your secrets to push changes.")

    # Clean Tabs to avoid showing two stacked tables
    tab_edit, tab_export = st.tabs(["✏️ Edit & Manage Table", "🔍 Search, Filter & Export"])

    with tab_edit:
        st.caption("Click any cell to edit, add rows at the bottom, or select rows and press Delete. Push before switching sheets.")
        empty = [c for c in df if c.startswith("Unnamed") and not df[c].map(text).any()]
        table_slot = st.empty()
        with table_slot.container():
            edited = st.data_editor(
                df, num_rows="dynamic", width="stretch", hide_index=True, key=f"editor_{current}_{S.ver}",
                column_order=[c for c in BASIC + RESULT if c not in empty],
                disabled=COMPUTED,
            )

    with tab_export:
        current_df = clean(edited, keep_any=True)
        show_results(current_df, f"sheet_{current}")

    # Handle Actions (updates the SAME table live!)
    if check_pending or check_all or push:
        book["df"] = df = clean(edited, keep_any=True)
        S.ver += 1
        if check_pending and run_checks(df, only_pending=True, live_slot=table_slot):
            S.flash = "New/pending students checked! Review and push to Google Sheet."
            st.rerun()
        if check_all and run_checks(df, only_pending=False, live_slot=table_slot):
            S.flash = "All students re-checked! Review and push to Google Sheet."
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
                S.flash = "Saved to Google Sheets."
            except Exception as e:
                S.flash = f"Google Sheet saved, but Supabase was not updated: {str(e)[:150]}"
            st.rerun()
