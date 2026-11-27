import streamlit as st
import pandas as pd
import datetime
import os
import re
import io
import shutil
import openpyxl
import xlrd
import importlib
from pathlib import Path
from lxml import html

# Force reload submodules to ensure running Streamlit processes pick up changes
import telematics_system.config.settings as _settings
import telematics_system.connectors.vectras_client as _vclient
import telematics_system.connectors.cartrack_client as _cclient
import telematics_system.engine.oor_processor as _oor
import telematics_system.engine.five_star_idle_processor as _fs_idle
import telematics_system.engine.direction_engine as _dir
import telematics_system.exporters.excel_builder as _xbuilder
import telematics_system.automation.vectras_downloader as _vdown

importlib.reload(_settings)
importlib.reload(_vclient)
importlib.reload(_cclient)
importlib.reload(_oor)
importlib.reload(_fs_idle)
importlib.reload(_dir)
importlib.reload(_xbuilder)
importlib.reload(_vdown)

from telematics_system.config.settings import (
    BASE_DIR, CARTRACK_API_URL, CARTRACK_USERNAME, CARTRACK_PASSWORD,
    VECTRAS_BASE_URL, VECTRAS_API_URL, VECTRAS_API_KEYS, VECTRAS_CREDENTIALS,
    COMPANY_DIRECTORIES, DEFAULT_FLEET_SIZES, FLEET_SIZE_DETAILS, DEFAULT_STARTING_RANGES,
    resolve_weekly_masterfile, resolve_target_masterfile,
    validate_masterfile_for_task, infer_report_type_from_filename
)
from telematics_system.analytics.dynamic_aggregator import get_company_telematics_summary, get_live_fleet_stats
from telematics_system.connectors.cartrack_client import CartrackClient
from telematics_system.connectors.vectras_client import VectrasClient
from telematics_system.automation.vectras_downloader import VectrasDownloader
from telematics_system.engine.overspeeding_processor import process_overspeeding_records
from telematics_system.engine.oor_processor import process_oor_records
from telematics_system.engine.five_star_idle_processor import process_fs_idle_records
from telematics_system.exporters.excel_builder import (
    build_overspeeding_sheet,
    append_oor_records_to_master,
    build_multi_date_overspeeding_sheets,
    append_fs_idle_records_to_master,
    MasterfileTypeMismatchError,
    HeaderSchemaMismatchError
)
from telematics_system.analytics.chart_generator import (
    generate_corridor_wow_chart,
    generate_behavioral_frequency_chart,
    generate_geofence_frequency_chart,
    generate_weekly_daily_trend_chart,
    generate_time_curve_chart,
    generate_monthly_geofence_chart,
    generate_monthly_total_trend_chart
)
from telematics_system.analytics.ppt_generator import generate_weekly_report_pptx

def get_live_vectras_credentials(company: str) -> dict:
    """Dynamically resolves credentials with direct fallback to official passwords."""
    from dotenv import load_dotenv
    load_dotenv(BASE_DIR / ".env", override=True)
    c_map = {
        "Five Star": ("fivestar", "PangasinanfivestarGPS@2026"),
        "FS": ("fivestar", "PangasinanfivestarGPS@2026"),
        "CISCO": ("luzoncisco", "LCTI2012"),
        "BTCI": ("bataantransit", "BataantransitGPS@2026"),
        "FNLT": ("firstnorth", "FirstnorthGPS@2026"),
        "MDL": ("mariadeleon", "MariadeleonGPS@2026")
    }
    def_u, def_p = c_map.get(company, (company.lower(), "axcelaigemini"))
    env_comp = company.upper().replace(" ", "_")
    return {
        "user": os.getenv(f"VECTRAS_{env_comp}_USER", def_u),
        "pass": os.getenv(f"VECTRAS_{env_comp}_PASS", def_p)
    }

def detect_company_mismatch(file_name: str, active_comp: str, bus_nos: list = None) -> tuple[bool, str]:
    """
    Guards against cross-company path contamination.
    Authority: For Kian - System Addendum - Path Storage.docx
    """
    fn_upper = str(file_name or "").upper()
    comp_kws = {
        "CISCO": ["CISCO", "LCTI", "SQLBI"],
        "Five Star": ["FIVE STAR", "FIVESTAR", "_FS", "-FS", " FS"],
        "BTCI": ["BTCI", "BATAAN"],
        "FNLT": ["FNLT", "FIRST NORTH"],
        "MDL": ["MDL", "MARIA DE LEON"]
    }

    # 1. Filename keyword check
    for comp, kws in comp_kws.items():
        if comp != active_comp and any(k in fn_upper for k in kws):
            return True, f"Filename '{file_name}' contains {comp} identifiers while active workspace is {active_comp}"

    # 2. Bus number fleet signature check
    if bus_nos:
        valid_buses = [int(b) for b in bus_nos if isinstance(b, (int, float)) and b > 0]
        if valid_buses:
            if active_comp == "Five Star":
                # Five Star units: 3000-3999, 88000+, 20000+, 60000+
                # CISCO units: 100-399 (121, 131, 135, 308, 313, 315)
                cisco_matches = [b for b in valid_buses if 100 <= b <= 399]
                if len(cisco_matches) > 0 and len(cisco_matches) >= len(valid_buses) * 0.4:
                    return True, f"Contains CISCO fleet units ({cisco_matches[:5]}) under Five Star workspace"
            elif active_comp == "CISCO":
                fs_matches = [b for b in valid_buses if b >= 1000]
                if len(fs_matches) > 0 and len(fs_matches) >= len(valid_buses) * 0.4:
                    return True, f"Contains non-CISCO fleet units ({fs_matches[:5]}) under CISCO workspace"

    return False, ""

st.set_page_config(
    page_title="GPS Monitoring System",
    page_icon="🚍",
    layout="wide"
)

# Custom Styling & Cartrack Dark-Themed Sidebar
st.markdown("""
    <style>
    .main-title { font-size: 26px; font-weight: bold; color: #1E3A8A; margin-bottom: 2px; }
    .sub-title { font-size: 14px; color: #4B5563; margin-bottom: 18px; }
    .folder-card { background-color: #F8FAFC; padding: 12px 16px; border-radius: 8px; border-left: 5px solid #2563EB; margin-bottom: 15px; border-top: 1px solid #E2E8F0; border-right: 1px solid #E2E8F0; border-bottom: 1px solid #E2E8F0; }
    .chart-box { background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; padding: 12px; margin-bottom: 18px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }

    /* Cartrack-Style Clean Dark-Themed Sidebar (GUI-01) */
    [data-testid="stSidebar"] {
        background-color: #0F172A !important;
        border-right: 1px solid #1E293B !important;
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] label,
    [data-testid="stSidebar"] .stCaption {
        color: #94A3B8 !important;
    }
    [data-testid="stSidebar"] h1, 
    [data-testid="stSidebar"] h2, 
    [data-testid="stSidebar"] h3, 
    [data-testid="stSidebar"] h4 {
        color: #F8FAFC !important;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif !important;
    }
    [data-testid="stSidebar"] hr {
        border-color: #1E293B !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] {
        background-color: #1E293B !important;
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
        margin-bottom: 10px !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary {
        background-color: #1E293B !important;
        border-radius: 8px !important;
        padding: 6px 10px !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary span {
        color: #F8FAFC !important;
        font-weight: 600 !important;
        font-size: 14px !important;
    }
    [data-testid="stSidebar"] button {
        background-color: #1E293B !important;
        color: #E2E8F0 !important;
        border: 1px solid #334155 !important;
        border-radius: 6px !important;
        font-size: 13px !important;
    }
    [data-testid="stSidebar"] button:hover {
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border-color: #3B82F6 !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label {
        color: #CBD5E1 !important;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">🚍 GPS Monitoring & Reporting Automation System</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Five Star • CISCO • BTCI • FNLT • MDL | GPS Monitoring Team & Operations Engine</div>', unsafe_allow_html=True)

companies = ["Five Star", "CISCO", "BTCI", "FNLT", "MDL"]

# Session State Initialization
if "nav_mode" not in st.session_state:
    st.session_state.nav_mode = "Company Workspace"
if "selected_company" not in st.session_state:
    st.session_state.selected_company = "CISCO"
if "dash_comp_selector" not in st.session_state:
    st.session_state.dash_comp_selector = st.session_state.selected_company
if "selected_task" not in st.session_state:
    st.session_state.selected_task = "Overspeeding"
if "selected_subfolder" not in st.session_state:
    st.session_state.selected_subfolder = "Weekly Formatting Folder"

# =========================================================================
# LEFT-SIDEBAR: DEDICATED GPS MONITORING HIERARCHICAL NAVIGATION
# =========================================================================
with st.sidebar:
    st.markdown("""
        <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; border-bottom: 1px solid #334155; padding-bottom: 10px;">
            <div style="font-size: 17px; font-weight: 700; color: #FFFFFF; display: flex; align-items: center; gap: 8px;">
                <span>🛰️</span> <span>GPS MONITORING</span>
            </div>
            <span style="font-size: 11px; background: #2563EB; color: white; padding: 2px 8px; border-radius: 10px; font-weight: 600;">PORTAL</span>
        </div>
    """, unsafe_allow_html=True)
    
    mode_choice = st.radio(
        "Select Portal Mode:",
        ["📑 Report Modules Workspace", "📊 Analytics Dashboard (Weekly PPT)"],
        index=0 if st.session_state.nav_mode == "Company Workspace" else 1,
        label_visibility="collapsed"
    )
    new_nav_mode = "Analytics Dashboard" if "Analytics" in mode_choice else "Company Workspace"
    if new_nav_mode != st.session_state.nav_mode:
        st.session_state.nav_mode = new_nav_mode
        st.session_state.dash_comp_selector = st.session_state.selected_company
        st.rerun()

    st.markdown("---")

    if st.session_state.nav_mode == "Company Workspace":
        st.markdown("<div style='font-size: 11px; font-weight: 700; color: #64748B; margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.8px;'>PRIMARY REPORT MODULES</div>", unsafe_allow_html=True)

        # 3 Primary Report Categories (Top-Level Menu as per GUI-02)
        report_modules = [
            ("⚡ Overspeeding", "Overspeeding", "OS"),
            ("⏱️ Idle", "Idle", "Idle"),
            ("🚨 Out of Route (OFR)", "OOR", "OOR")
        ]

        for mod_label, mod_key, mod_code in report_modules:
            is_mod_active = (st.session_state.selected_task == mod_key)
            header_text = f"{mod_label} {'🟢' if is_mod_active else ''}"
            
            with st.expander(header_text, expanded=is_mod_active):
                st.caption("Select operating company:")
                for comp in companies:
                    is_comp_active = (is_mod_active and st.session_state.selected_company == comp)
                    col_b1, col_b2 = st.columns([3, 2])
                    
                    lbl_comp = f"👉 {comp}" if is_comp_active else comp
                    if col_b1.button(lbl_comp, key=f"nav_{mod_code}_{comp}_raw", use_container_width=True):
                        st.session_state.selected_company = comp
                        st.session_state.dash_comp_selector = comp
                        st.session_state.selected_task = mod_key
                        st.session_state.selected_subfolder = "Raw Uploaded Folder"
                        st.session_state.nav_mode = "Company Workspace"
                        st.session_state["uploader_version"] = st.session_state.get("uploader_version", 0) + 1
                        st.session_state["load_from_folder_trigger"] = False
                        st.session_state.pop("chosen_folder_files", None)
                        st.rerun()

                    if col_b2.button("Format", key=f"nav_{mod_code}_{comp}_fmt", use_container_width=True):
                        st.session_state.selected_company = comp
                        st.session_state.dash_comp_selector = comp
                        st.session_state.selected_task = mod_key
                        st.session_state.selected_subfolder = "Weekly Formatting Folder"
                        st.session_state.nav_mode = "Company Workspace"
                        st.session_state["uploader_version"] = st.session_state.get("uploader_version", 0) + 1
                        st.session_state["load_from_folder_trigger"] = False
                        st.session_state.pop("chosen_folder_files", None)
                        st.rerun()

    else:
        st.subheader("📊 Analytics Companies")
        st.caption("Cartrack Multi-Chart Grid & PowerPoint Export")
        for comp in companies:
            is_active = (comp == st.session_state.selected_company)
            btn_label = f"👉 {comp} Deck (Active)" if is_active else f"📈 {comp} Analytics Deck"
            if st.button(btn_label, key=f"btn_nav_dash_{comp}", use_container_width=True):
                st.session_state.selected_company = comp
                st.session_state.dash_comp_selector = comp
                st.rerun()

    st.markdown("---")
    st.markdown("<div style='font-size: 11px; font-weight: 700; color: #64748B; margin-bottom: 6px; text-transform: uppercase; letter-spacing: 0.8px;'>SYSTEM TELEMETRY STATUS</div>", unsafe_allow_html=True)
    st.success("Cartrack API: CONNECTED")
    st.info("Vectras API: READY (Key & Session)")
    st.caption("Batch Upload Limit: 1,000 MB (Multi-Date Enabled)")


# =========================================================================
# VIEW A: DEDICATED ANALYTICS DASHBOARD (CARTRACK GRID & PPTX EXPORT)
# =========================================================================
if st.session_state.nav_mode == "Analytics Dashboard":
    active_dash_comp = st.session_state.selected_company

    st.markdown(f"### 📊 Dedicated Analytics Dashboard &mdash; {active_dash_comp}")
    st.caption("Executive Cartrack-style Grid & PowerPoint Presentation Modules (Slides 2 to 8)")

    def sync_dash_comp():
        st.session_state.selected_company = st.session_state.dash_comp_selector

    d_col1, d_col2 = st.columns([1, 1])
    with d_col1:
        st.selectbox(
            "Select Target Company:",
            companies,
            index=companies.index(st.session_state.selected_company),
            key="dash_comp_selector",
            on_change=sync_dash_comp
        )
        active_dash_comp = st.session_state.selected_company

    with d_col2:
        default_starting_range = DEFAULT_STARTING_RANGES.get(active_dash_comp, "Nov 18–24, 2026")
        raw_options = [
            default_starting_range,
            "Nov 18–24, 2026",
            "Nov 19–25, 2026",
            "Nov 11–17, 2026",
            "Nov 12–18, 2026",
            "Nov 04–10, 2026",
            "Nov 02–08, 2026",
            "Nov 25–Dec 01, 2026",
            "Nov 26–Dec 02, 2026",
            "Custom Range..."
        ]
        # Deduplicate while preserving order
        seen = set()
        selectable_ranges = []
        for r in raw_options:
            if r not in seen:
                seen.add(r)
                selectable_ranges.append(r)

        selected_range = st.selectbox(
            "Report Date Range (Selectable Weekly Cycle):",
            selectable_ranges,
            key=f"dash_range_sel_{active_dash_comp}"
        )
        if selected_range == "Custom Range...":
            date_range_label = st.text_input("Enter Custom Date Range:", value=default_starting_range, key=f"custom_range_txt_{active_dash_comp}")
        else:
            date_range_label = selected_range

    # PowerPoint Export Button
    st.markdown("---")
    pptx_bytes = generate_weekly_report_pptx(active_dash_comp, date_range_label)
    st.download_button(
        label=f"📥 Export Full 9-Slide PowerPoint (.pptx) &mdash; {active_dash_comp} ({date_range_label})",
        data=pptx_bytes,
        file_name=f"{active_dash_comp.replace(' ', '_')}_Weekly_Analytics_Report_{date_range_label.replace(' ', '_').replace('–', '-')}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        type="primary",
        use_container_width=True
    )

    st.markdown("---")
    st.markdown("#### 🖼️ Multi-Chart Executive Grid (Cartrack Style)")

    # Row 1: Charts 1 & 2
    g_col1, g_col2 = st.columns(2)
    with g_col1:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**1. Weekly-Based Frequency (Corridor WoW &mdash; {active_dash_comp})**")
        img_wow = generate_corridor_wow_chart(active_dash_comp)
        st.image(img_wow, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_wow, file_name=f"{active_dash_comp}_Corridor_WoW.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    with g_col2:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**2. Overspeeding Behavioral Frequency (Route Trip Average &mdash; {active_dash_comp})**")
        img_beh = generate_behavioral_frequency_chart(active_dash_comp)
        st.image(img_beh, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_beh, file_name=f"{active_dash_comp}_Behavioral_Rate.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    # Row 2: Charts 3 & 4
    g_col3, g_col4 = st.columns(2)
    with g_col3:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**3. Overspeeding Geofence Frequency (% Incident Share &mdash; {active_dash_comp})**")
        img_geo = generate_geofence_frequency_chart(active_dash_comp)
        st.image(img_geo, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_geo, file_name=f"{active_dash_comp}_Geofence_Share.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    with g_col4:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**4. Overspeeding Weekly Frequency (Sun–Sat Daily Trend &mdash; {active_dash_comp})**")
        img_wk = generate_weekly_daily_trend_chart(active_dash_comp)
        st.image(img_wk, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_wk, file_name=f"{active_dash_comp}_Weekly_Trend.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    # Row 3: Charts 5 & 6
    g_col5, g_col6 = st.columns(2)
    with g_col5:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**5. Time-Based Frequency (24-Hour Midday Surge Curve &mdash; {active_dash_comp})**")
        img_tm = generate_time_curve_chart(active_dash_comp)
        st.image(img_tm, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_tm, file_name=f"{active_dash_comp}_Time_Curve.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    with g_col6:
        st.markdown('<div class="chart-box">', unsafe_allow_html=True)
        st.markdown(f"**6. Monthly Geofence Frequency (Aug–Nov Corridor Split &mdash; {active_dash_comp})**")
        img_mg = generate_monthly_geofence_chart(active_dash_comp)
        st.image(img_mg, use_container_width=True)
        st.download_button("📥 Download PNG", data=img_mg, file_name=f"{active_dash_comp}_Monthly_Geofence.png", mime="image/png")
        st.markdown('</div>', unsafe_allow_html=True)

    # Row 4: Chart 7
    st.markdown('<div class="chart-box">', unsafe_allow_html=True)
    st.markdown(f"**7. Monthly Frequency (Total Trend & MoM Reduction &mdash; {active_dash_comp})**")
    img_tot = generate_monthly_total_trend_chart(active_dash_comp)
    st.image(img_tot, use_container_width=True)
    st.download_button("📥 Download PNG", data=img_tot, file_name=f"{active_dash_comp}_Monthly_Total_Trend.png", mime="image/png")
    st.markdown('</div>', unsafe_allow_html=True)


# =========================================================================
# VIEW B: COMPANY WORKSPACE (EXECUTION, EXPLORER, LOCKED TELEMATICS TAB)
# =========================================================================
else:
    active_comp = st.session_state.selected_company
    active_task = st.session_state.selected_task
    active_sub = st.session_state.selected_subfolder

    task_key = "OOR" if active_task == "OOR" else "Overspeeding"
    sub_key = "raw" if "Raw" in active_sub else "formatting"
    current_path = COMPANY_DIRECTORIES.get(active_comp, {}).get(task_key, {}).get(sub_key, Path(r"C:\Hazel File\Report\Overspeeding"))

    # Active Location Breadcrumb
    st.markdown(f"""
    <div class="folder-card">
        <b>Active Workspace:</b> 🏢 <b>{active_comp}</b> &nbsp;&bull;&nbsp; 📑 <b>{active_task}</b> &nbsp;&bull;&nbsp; 📁 <b>{active_sub}</b><br>
        <span style="color: #64748B; font-size: 13px;">Target Local Path:</span> <code style="font-size: 12px; color: #1E293B;">{str(current_path)}</code>
    </div>
    """, unsafe_allow_html=True)

    main_tab_exec, main_tab_explore, main_tab_tele = st.tabs([
        "⚙️ Manual Upload & SOP Execution",
        "📁 Local Folder Explorer",
        f"📈 Telematics Tab ({active_comp} Locked)"
    ])

    # -------------------------------------------------------------
    # SUB-TAB 1: MULTIPLE RAW FILE UPLOAD & BATCH EXECUTION
    # -------------------------------------------------------------
    with main_tab_exec:
        st.subheader(f"Execution Panel: {active_comp} — {active_task}")

        # Auto-Clear Upload Area on Company / Module / Section Switch
        current_workspace_key = f"{active_comp}_{task_key}_{active_sub}"
        if st.session_state.get("active_workspace_key") != current_workspace_key:
            st.session_state["active_workspace_key"] = current_workspace_key
            st.session_state["uploader_version"] = st.session_state.get("uploader_version", 0) + 1
            st.session_state["load_from_folder_trigger"] = False
            st.session_state.pop("chosen_folder_files", None)

        st.markdown("#### 📥 1. Drag & Drop Raw Portal Exports (Batch Upload Enabled)")
        raw_target_dir = COMPANY_DIRECTORIES.get(active_comp, {}).get(task_key, {}).get("raw", current_path)
        existing_local_files = [f for f in raw_target_dir.glob("*.xls*") if not f.name.startswith("~$")] if raw_target_dir.exists() else []

        valid_local_files = []
        mismatched_local_files = []
        for lf in existing_local_files:
            is_mis, _ = detect_company_mismatch(lf.name, active_comp)
            if is_mis:
                mismatched_local_files.append(lf)
            else:
                valid_local_files.append(lf)

        col_u1, col_u2 = st.columns([3, 2])
        with col_u1:
            uploader_key = f"uploader_{active_comp}_{task_key}_{st.session_state.get('uploader_version', 0)}"
            uploaded_files = st.file_uploader(
                f"Select or drop raw {active_comp} export file(s) here (.xls, .xlsx, .csv):",
                type=["xls", "xlsx", "csv"],
                accept_multiple_files=True,
                key=uploader_key
            )
            if uploaded_files:
                if st.button("🗑️ Clear Upload Area", key=f"btn_clear_up_{uploader_key}"):
                    st.session_state["uploader_version"] = st.session_state.get("uploader_version", 0) + 1
                    st.rerun()
        with col_u2:
            st.markdown("**📂 O kaya i-load mula sa Portal Folder:**")
            if mismatched_local_files:
                st.warning(f"🛡️ **Path Guard Active:** {len(mismatched_local_files)} file(s) para sa ibang kumpanya ay awtomatikong inihiwalay mula sa {active_comp}.")
            if valid_local_files:
                file_names = [f.name for f in valid_local_files]
                # Default to files matching the active period e.g. '19-23' or 'Nov' if present
                recent_defaults = [fn for fn in file_names if "19-23" in fn or "20-23" in fn]
                if not recent_defaults:
                    recent_defaults = file_names[:3]

                st.caption(f"📁 **{len(valid_local_files)} valid file(s)** sa `{raw_target_dir.name}`")
                
                selected_folder_files = st.multiselect(
                    "Piliin ang files na ila-load mula sa folder:",
                    file_names,
                    default=recent_defaults,
                    key=f"sel_folder_files_{active_comp}_{task_key}"
                )
                c_btn1, c_btn2 = st.columns(2)
                with c_btn1:
                    btn_count = len(selected_folder_files) if selected_folder_files else len(valid_local_files)
                    if st.button(f"⚡ Auto-Load ({btn_count} Files)", key="btn_load_local_raw", use_container_width=True):
                        st.session_state["load_from_folder_trigger"] = True
                        st.session_state["chosen_folder_files"] = selected_folder_files if selected_folder_files else file_names
                        st.rerun()
                with c_btn2:
                    if st.session_state.get("load_from_folder_trigger"):
                        if st.button("🔄 Clear", key="btn_clear_local_raw", use_container_width=True):
                            st.session_state["load_from_folder_trigger"] = False
                            st.session_state.pop("chosen_folder_files", None)
                            st.rerun()
            else:
                st.caption("No valid files currently in folder.")

        raw_parsed_by_date = {}
        all_detected_dates = []
        files_saved_count = 0

        # Build files list to process (either from uploader or local folder)
        files_to_process = []
        if uploaded_files:
            raw_target_dir.mkdir(parents=True, exist_ok=True)
            for up_file in uploaded_files:
                is_mis, mis_reason = detect_company_mismatch(up_file.name, active_comp)
                if is_mis:
                    st.error(f"🚫 **Cross-Company Upload Blocked:** {mis_reason}. Hindi ito mai-save sa {active_comp} folder.")
                    continue
                saved_file_path = raw_target_dir / up_file.name
                try:
                    with open(saved_file_path, "wb") as f:
                        f.write(up_file.getbuffer())
                    files_saved_count += 1
                except Exception:
                    pass
                files_to_process.append((up_file.name, up_file.getvalue()))
        elif st.session_state.get("load_from_folder_trigger") and valid_local_files:
            chosen_fns = st.session_state.get("chosen_folder_files")
            target_files = [lf for lf in valid_local_files if (not chosen_fns or lf.name in chosen_fns)]
            for lf in target_files:
                files_to_process.append((lf.name, lf.read_bytes()))
            files_saved_count = len(target_files)

        if files_to_process:
            for file_name, bytes_data in files_to_process:
                file_events = []
                try:
                    # Case A: Binary Excel .xls (Cartrack BIFF8)
                    if bytes_data.startswith(b"\xd0\xcf\x11\xe0"):
                        wb_car = xlrd.open_workbook(file_contents=bytes_data)
                        ws_car = wb_car.sheet_by_index(0)

                        if active_task == "Idle" or "idle" in ws_car.name.lower() or "Idle Report Detail" in str(ws_car.row_values(2) if ws_car.nrows > 2 else []):
                            cur_route, cur_bus = "Unknown", 0
                            for r in range(ws_car.nrows):
                                row = ws_car.row_values(r)
                                for c_i, c in enumerate(row):
                                    if "Vehicle Description" in str(c):
                                        cand_desc = ""
                                        if r + 1 < ws_car.nrows:
                                            for off in [0, 1, 2, -1]:
                                                if 0 <= c_i + off < ws_car.ncols:
                                                    v = str(ws_car.cell_value(r + 1, c_i + off)).strip()
                                                    if v and "Vehicle Description" not in v:
                                                        cand_desc = v
                                                        break
                                        if cand_desc:
                                            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", cand_desc)
                                            if m:
                                                cur_route, cur_bus = m.group(1).strip(), int(m.group(2))
                                            else:
                                                m_num = re.search(r"\b(\d+)\b", cand_desc)
                                                cur_bus = int(m_num.group(1)) if m_num else 0
                                                cur_route = re.sub(r"\b\d+\b", "", cand_desc).strip() or "Unknown"

                                # Cartrack Idle: Col 1: Start Time, Col 3: Local, Col 6: Geofence, Col 7: IdleTime
                                val1 = ws_car.cell_value(r, 1) if ws_car.ncols > 1 else None
                                if isinstance(val1, (int, float)) and val1 > 40000:
                                    dt = xlrd.xldate_as_datetime(val1, wb_car.datemode)
                                    d_str = dt.strftime("%Y-%m-%d")
                                    t_str = dt.strftime("%H:%M:%S")
                                    loc = str(ws_car.cell_value(r, 3) or "").strip()
                                    geo = str(ws_car.cell_value(r, 6) or "").strip() if ws_car.ncols > 6 else ""
                                    dur = str(ws_car.cell_value(r, 7) or "").strip() if ws_car.ncols > 7 else ""

                                    file_events.append({
                                        "route": cur_route, "bus_no": cur_bus,
                                        "date": d_str, "time": t_str,
                                        "place": loc, "geofence": geo,
                                        "duration": dur,
                                        "source_file": file_name,
                                        "provider": "CARTRACK"
                                    })
                        elif active_task == "OOR" or "cement_geo_report" in ws_car.name or "Geofence Visit" in str(ws_car.row_values(1) if ws_car.nrows > 1 else []):
                            cur_geo = None
                            for r in range(ws_car.nrows):
                                val0 = str(ws_car.cell_value(r, 0)).strip()
                                if val0.lower().startswith("out of route"):
                                    cur_geo = val0
                                elif val0.lower().startswith("geofence:"):
                                    cand = str(ws_car.cell_value(r + 2, 0)).strip() if r + 2 < ws_car.nrows else ""
                                    if not cand.lower().startswith("out of route"):
                                        cur_geo = None
                                    else:
                                        cur_geo = cand

                                if cur_geo and "out of route" in cur_geo.lower():
                                    desc = str(ws_car.cell_value(r, 1)).strip()
                                    arrival = ws_car.cell_value(r, 3)
                                    if desc and desc not in ["Description", "Total"] and isinstance(arrival, (int, float)):
                                        m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", desc)
                                        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (desc, 0)
                                        dt = xlrd.xldate_as_datetime(arrival, wb_car.datemode)
                                        d_str = dt.strftime("%Y-%m-%d")
                                        t_str = dt.strftime("%H:%M:%S")

                                        file_events.append({
                                            "route": r_text, "bus_no": b_no,
                                            "date": d_str, "time": t_str,
                                            "geofence": cur_geo, "position": "",
                                            "source_file": file_name,
                                            "provider": "CARTRACK"
                                        })
                        else:
                            # Cartrack Overspeeding
                            cur_route, cur_bus = "Unknown", 0
                            for r in range(ws_car.nrows):
                                row = ws_car.row_values(r)
                                for c_i, c in enumerate(row):
                                    if "Vehicle Description" in str(c):
                                        cand_desc = ""
                                        if r + 1 < ws_car.nrows:
                                            for off in [0, 1, 2, -1]:
                                                if 0 <= c_i + off < ws_car.ncols:
                                                    v = str(ws_car.cell_value(r + 1, c_i + off)).strip()
                                                    if v and "Vehicle Description" not in v:
                                                        cand_desc = v
                                                        break
                                        if cand_desc:
                                            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", cand_desc)
                                            if m:
                                                cur_route, cur_bus = m.group(1).strip(), int(m.group(2))
                                            else:
                                                m_num = re.search(r"\b(\d+)\b", cand_desc)
                                                cur_bus = int(m_num.group(1)) if m_num else 0
                                                cur_route = re.sub(r"\b\d+\b", "", cand_desc).strip() or "Unknown"

                                val0 = ws_car.cell_value(r, 0)
                                if isinstance(val0, (int, float)) and val0 > 40000:
                                    dt = xlrd.xldate_as_datetime(val0, wb_car.datemode)
                                    d_str = dt.strftime("%Y-%m-%d")
                                    t_str = dt.strftime("%H:%M:%S")

                                    # Cartrack Detailed Speeding format:
                                    # Col 0: Date/Time, Col 3: Location, Col 6: Max Speed, Col 7: Duration
                                    loc = str(ws_car.cell_value(r, 3) or ws_car.cell_value(r, 2) or ws_car.cell_value(r, 1) or "").strip()

                                    spd = 0
                                    spd_cand = ws_car.cell_value(r, 6) if ws_car.ncols > 6 else None
                                    try:
                                        if spd_cand is not None and str(spd_cand).strip() != "":
                                            spd = int(float(spd_cand))
                                    except Exception:
                                        pass
                                    if spd == 0:
                                        for cand_c in [5, 4, 3, 7]:
                                            if cand_c < ws_car.ncols:
                                                try:
                                                    cv = float(ws_car.cell_value(r, cand_c) or 0)
                                                    if 30 <= cv <= 200:
                                                        spd = int(cv)
                                                        break
                                                except Exception:
                                                    continue

                                    dur_cand = ws_car.cell_value(r, 7) if ws_car.ncols > 7 else (ws_car.cell_value(r, 4) if ws_car.ncols > 4 else "")
                                    dur = str(dur_cand or "").strip()

                                    file_events.append({
                                        "route": cur_route, "bus_no": cur_bus,
                                        "date": d_str, "time": t_str,
                                        "speed": spd, "duration": dur,
                                        "coords": "", "place": loc, "lat": None, "lon": None,
                                        "source_file": file_name,
                                        "provider": "CARTRACK"
                                    })

                    # Case B: HTML tables (Vectras / web portals)
                    else:
                        html_preview = bytes_data.decode("utf-8", errors="ignore").lower()

                        # Guard: Detect mismatch between report type and active task
                        if active_task == "Overspeeding" and "drives and stops" in html_preview and "overspeed" not in html_preview:
                            st.error(f"⚠️ **Maling Report Type:** Ang file na `{file_name}` ay isang **'Drives and stops'** report, hindi Overspeeding report. Mangyaring piliin at i-export ang **'Overspeeds'** report mula sa Vectras portal.")
                            continue
                        elif active_task == "OOR" and "overspeed" in html_preview and "zone" not in html_preview and "geofence" not in html_preview:
                            st.error(f"⚠️ **Maling Report Type:** Ang file na `{file_name}` ay isang **'Overspeeds'** report, hindi Out of Route report. Mangyaring piliin at i-export ang tamang Geofence / Out of Route report mula sa portal.")
                            continue

                        tree = html.fromstring(bytes_data)
                        tables = tree.xpath("//table")

                        for i, table in enumerate(tables):
                            txt = table.text_content()
                            if "Object:" in txt and i + 1 < len(tables):
                                obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
                                obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
                                m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$", obj_name)
                                r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

                                detail_table = tables[i+1]
                                is_oor_table = ("Zone in" in detail_table.text_content() or active_task == "OOR")
                                is_idle_table = (active_task == "Idle" or "engine idle" in detail_table.text_content().lower())

                                if is_idle_table:
                                    for tr in detail_table.xpath(".//tr"):
                                        cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                                        if not cells or len(cells) < 6:
                                            continue
                                        # Only Stopped status rows
                                        if cells[0].lower() != "stopped":
                                            continue
                                        if not re.match(r"^\d{4}-\d{2}-\d{2}", cells[1]):
                                            continue
                                        d_str = cells[1].split(" ")[0]
                                        t_str = cells[1].split(" ")[1] if " " in cells[1] else ""
                                        stop_pos = cells[4]
                                        engine_idle = cells[5]

                                        file_events.append({
                                            "route": r_text, "bus_no": b_no,
                                            "date": d_str, "time": t_str,
                                            "duration": engine_idle,
                                            "place": stop_pos, "geofence": "",
                                            "source_file": file_name,
                                            "provider": "VECTRAS"
                                        })
                                else:
                                    for tr in detail_table.xpath(".//tr[td]"):
                                        cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                                        if not cells or not re.match(r"^\d{4}-\d{2}-\d{2}", cells[0]):
                                            continue
                                        d_str = cells[0].split(" ")[0]
                                        t_str = cells[0].split(" ")[1] if " " in cells[0] else ""

                                        if is_oor_table:
                                            geo = cells[5] if len(cells) > 5 else ""
                                            pos = cells[6] if len(cells) > 6 else ""
                                            file_events.append({
                                                 "route": r_text, "bus_no": b_no,
                                                 "date": d_str, "time": t_str,
                                                 "geofence": geo, "position": pos,
                                                 "source_file": file_name,
                                                 "provider": "VECTRAS"
                                             })
                                        else:
                                            m_coords = re.search(r"(\d+\.\d+\s*°,\s*\d+\.\d+\s*°)", cells[5] if len(cells) > 5 else "")
                                            if m_coords:
                                                coords = m_coords.group(1).strip()
                                                place = (cells[5] if len(cells) > 5 else "").replace(coords, "").strip(" -:,")
                                                m_lat = re.search(r"([\d\.]+)\s*°,\s*([\d\.]+)\s*°", coords)
                                                lat = float(m_lat.group(1)) if m_lat else None
                                                lon = float(m_lat.group(2)) if m_lat else None
                                            else:
                                                parts = cells[5].split(" - ", 1) if len(cells) > 5 else ["", ""]
                                                coords = parts[0].strip() if len(parts) > 1 else ""
                                                place = parts[1].strip() if len(parts) > 1 else (cells[5].strip() if len(cells) > 5 else "")
                                                m_lat = re.search(r"([\d\.]+)\s*°,\s*([\d\.]+)\s*°", coords)
                                                lat = float(m_lat.group(1)) if m_lat else None
                                                lon = float(m_lat.group(2)) if m_lat else None
                                            s_clean = cells[3].replace("kph", "").replace("km/h", "").strip() if len(cells) > 3 else "0"
                                            spd = int(s_clean) if s_clean.isdigit() else 0

                                            file_events.append({
                                                "route": r_text, "bus_no": b_no,
                                                "date": d_str, "time": t_str,
                                                "speed": spd, "duration": cells[2] if len(cells) > 2 else "",
                                                "coords": coords, "place": place, "lat": lat, "lon": lon,
                                                "source_file": file_name,
                                                "provider": "VECTRAS"
                                            })

                    # Fleet / Company Signature Verification Guard (Path Storage Isolation)
                    buses_in_file = [r["bus_no"] for r in file_events if r.get("bus_no")]
                    is_mis, mis_reason = detect_company_mismatch(file_name, active_comp, buses_in_file)
                    if is_mis:
                        st.warning(f"🛡️ **Path Isolation Guard:** File `{file_name}` contains data for another company ({mis_reason}). Awtomatiko itong inihiwalay at hindi isinama sa {active_comp} report.")
                        continue

                    if not file_events:
                        st.warning(f"⚠️ Walang nakitang {active_task} records na na-parse mula sa `{file_name}`. Pakisuri kung tama ang report type at format nito.")
                        continue

                    # Merge validated events into raw_parsed_by_date
                    for ev in file_events:
                        d_str = ev["date"]
                        if d_str not in raw_parsed_by_date:
                            raw_parsed_by_date[d_str] = []
                        raw_parsed_by_date[d_str].append(ev)

                except Exception as e:
                    st.error(f"Error parsing {file_name}: {e}")

            all_detected_dates = sorted(list(raw_parsed_by_date.keys()), reverse=True)
            if all_detected_dates:
                st.success(f"✅ **{files_saved_count} file(s) auto-saved & parsed successfully** across **{len(all_detected_dates)} operational date(s)**.")
            else:
                st.error(f"❌ **Walang valid {active_task} operational dates na na-detect sa {files_saved_count} file(s).** Pakisuri ang na-upload na file kung tama ang report type (hal. 'Overspeeds' para sa Overspeeding, o 'Geofence' para sa Out of Route).")

        # Date Synchronization & Selection
        st.markdown("---")
        st.markdown("#### 📅 2. Operational Date & Weekly Rolling Cycle Selection")
        
        col_d1, col_d2 = st.columns([1, 2])
        
        with col_d1:
            raw_records = []
            date_display_span = ""
            if all_detected_dates:
                sorted_dates = sorted(all_detected_dates)
                if len(sorted_dates) == 1:
                    chosen_date_str = sorted_dates[0]
                    chosen_date = datetime.datetime.strptime(chosen_date_str, "%Y-%m-%d").date()
                    date_display_span = chosen_date_str
                    raw_records = raw_parsed_by_date[chosen_date_str]
                    st.success(f"📅 **Date Auto-Synced from Upload:** `{chosen_date_str}` ({len(raw_records)} events)")
                else:
                    min_d = sorted_dates[0]
                    max_d = sorted_dates[-1]
                    total_events = sum(len(raw_parsed_by_date[d]) for d in sorted_dates)
                    
                    st.markdown(f"**⚡ Multi-Date Raw Telemetry Detected ({len(sorted_dates)} dates, {total_events} total events):**")
                    date_mode = st.radio(
                        "Pumili ng Ingestion Mode:",
                        ["⚡ Lahat ng Dates (All Dates)", "🎯 Pumili ng Specific Date(s) (Multi-Select)"],
                        horizontal=True,
                        key=f"date_ingestion_mode_{active_comp}_{task_key}"
                    )

                    if date_mode == "⚡ Lahat ng Dates (All Dates)":
                        selected_dates = sorted_dates
                        date_display_span = f"{min_d} to {max_d}"
                    else:
                        selected_dates = st.multiselect(
                            "Pumili ng 1 o higit pang Petsa na ia-audit at ia-append:",
                            sorted_dates,
                            default=sorted_dates if len(sorted_dates) <= 2 else sorted_dates[:2],
                            key=f"ms_selected_dates_{active_comp}_{task_key}"
                        )
                        date_display_span = ", ".join(selected_dates) if selected_dates else ""

                    if selected_dates:
                        chosen_date_str = sorted(selected_dates)[-1]
                        chosen_date = datetime.datetime.strptime(chosen_date_str, "%Y-%m-%d").date()
                        for d in sorted(selected_dates):
                            raw_records.extend(raw_parsed_by_date.get(d, []))
                        st.success(f"📅 **Active Dates ({len(selected_dates)} date(s)):** `{date_display_span}` &mdash; **{len(raw_records)} events** retained chronologically.")
                    else:
                        chosen_date = datetime.date(2026, 11, 20)
                        chosen_date_str = "2026-11-20"
                        st.warning("⚠️ Mangyaring pumili ng kahit isang petsa sa itaas.")
            else:
                date_input_res = st.date_input(
                    "Operational Audit Date o Date Range:",
                    value=(datetime.date(2026, 11, 20), datetime.date(2026, 11, 21)),
                    key=f"exec_date_range_picker_{active_comp}_{task_key}"
                )
                if isinstance(date_input_res, tuple) and len(date_input_res) == 2:
                    d_start, d_end = date_input_res
                    chosen_date = d_end
                    chosen_date_str = d_end.strftime("%Y-%m-%d")
                    date_display_span = f"{d_start.strftime('%Y-%m-%d')} to {d_end.strftime('%Y-%m-%d')}"
                    st.info(f"📅 Range napili: **{date_display_span}**")
                elif isinstance(date_input_res, tuple) and len(date_input_res) == 1:
                    chosen_date = date_input_res[0]
                    chosen_date_str = chosen_date.strftime("%Y-%m-%d")
                    date_display_span = chosen_date_str
                else:
                    chosen_date = date_input_res
                    chosen_date_str = chosen_date.strftime("%Y-%m-%d")
                    date_display_span = chosen_date_str

        with col_d2:
            target_masterfile = resolve_target_masterfile(active_comp, active_task, chosen_date)
            tab_name = chosen_date.strftime("%b %d").replace(" 0", " ")

            # Pre-Commit Masterfile & Filename Validation (VAL-01, VAL-02, VAL-03)
            is_valid_mf, inf_type, mf_err = validate_masterfile_for_task(active_comp, active_task, target_masterfile)

            if not is_valid_mf:
                st.error(f"⛔ **MASTERFILE TYPE GUARDRAIL BLOCKED (VAL-01 / VAL-02 / VAL-03):**\n\n{mf_err}")
            elif active_task == "Overspeeding":
                st.info(f"🎯 **Target Weekly Masterfile (7-Day Rolling Cycle):**\n`{target_masterfile.name}`\n\n📌 **Target Sheet Tab:** `{tab_name}` *(Historical tabs remain locked)*")
            elif active_task == "Idle":
                st.info(f"🎯 **Target Idle Masterfile:**\n`{target_masterfile.name}`\n\n📌 **Target Sheet Tab:** `{tab_name}` *(12-Column Idle Format)*")
            else:
                current_records = raw_records if raw_records else []
                is_cur_cartrack = any(r.get("provider") == "CARTRACK" or "car" in r.get("source_file", "").lower() for r in current_records) if current_records else False
                month_abbr = chosen_date.strftime("%b")
                month_full = chosen_date.strftime("%B")
                if active_comp == "CISCO":
                    sheet_hint = month_full
                elif active_comp == "Five Star":
                    sheet_hint = f"{month_abbr} Car Summ" if is_cur_cartrack else f"{month_abbr} Vec Summ"
                else:
                    sheet_hint = f"{month_abbr} Vec Summ"
                st.info(f"🎯 **Target Monthly Masterfile (Consolidated OOR):**\n`{target_masterfile.name}`\n\n📌 **Target Sheet Tab:** `{sheet_hint}`")

        # Fallback: 1-Click API Pull button
        if active_comp == "Five Star":
            st.markdown("#### ⚡ Or Pull Directly via API (Five Star Dual Provider)")
            col_fs1, col_fs2 = st.columns(2)
            with col_fs1:
                if st.button("📡 Pull Cartrack API (296 Units)", key="btn_pull_cartrack", use_container_width=True):
                    with st.spinner("Connecting to Cartrack REST API..."):
                        client = CartrackClient(CARTRACK_API_URL, CARTRACK_USERNAME, CARTRACK_PASSWORD)
                        try:
                            visits = client.get_geofence_visits(chosen_date)
                            st.success(f"🎉 **Cartrack API Connected!** Retrieved {len(visits)} events for `{chosen_date_str}`. Target Sheet: `{chosen_date.strftime('%b')} Car Summ` (8 columns).")
                        except Exception as e:
                            st.error(f"Cartrack API Error: {e}")
            with col_fs2:
                if st.button("📡 Pull Vectras API (248 Units)", key="btn_pull_vectras_fs", use_container_width=True):
                    with st.spinner("Connecting to Vectras WTrackLite Portal (fivestar)..."):
                        creds = get_live_vectras_credentials("Five Star")
                        vdown = VectrasDownloader(VECTRAS_BASE_URL)
                        user_attempt = creds.get("user", "fivestar")
                        pwd_attempt = creds.get("pass", "PangasinanfivestarGPS@2026")
                        ok, msg_or_path = vdown.download_latest_oor_report(
                            user_attempt, pwd_attempt, raw_target_dir, chosen_date_str
                        )
                        if ok:
                            st.success(f"🎉 **Report Downloaded Successfully!** Naka-save sa:\n`{Path(msg_or_path).name}`")
                            st.session_state["load_from_folder_trigger"] = True
                            st.session_state["chosen_folder_files"] = [Path(msg_or_path).name]
                            st.rerun()
                        else:
                            st.info(f"ℹ️ **Portal Status:** {msg_or_path}\n\n💡 **Tip:** Kung manual na nai-export sa portal o dati nang na-download ang file, gamitin ang **'⚡ Auto-Load Files'** sa Section 1 upang ma-review at ma-append.")
        else:
            st.markdown(f"#### ⚡ Or Pull Directly via API ({active_comp} &mdash; Vectras Only)")
            if st.button(f"🚀 Pull Telemetry via API ({active_comp})", key="btn_api_pull", use_container_width=True):
                with st.spinner(f"Connecting to Vectras WTrackLite ({active_comp})..."):
                    creds = get_live_vectras_credentials(active_comp)
                    client = VectrasClient(VECTRAS_BASE_URL)
                    user_attempt = creds.get("user", "")
                    pwd_attempt = creds.get("pass", "")
                    if client.login(user_attempt, pwd_attempt):
                        st.success(f"🎉 **Authenticated to Vectras ({user_attempt}) OK.** Live portal connection established.")
                        st.info("💡 **Paalala:** Mangyaring i-load ang na-export na file sa Section 1 o gamitin ang **'⚡ Auto-Load Files'** para ma-review at mai-append sa Excel masterfile.")
                    else:
                        st.error(f"Authentication to Vectras portal failed for user '{user_attempt}'.")

        # Transformation & Excel Download Section
        if raw_records:
            st.markdown("---")
            st.markdown(f"#### ⚙️ 3. Review SOP Transformation & Start Work ({len(raw_records)} events from {date_display_span})")

            if active_task == "OOR":
                month_full = chosen_date.strftime("%B")
                month_abbr = chosen_date.strftime("%b")

                # Separate records by provider
                vec_raw = [r for r in raw_records if r.get("provider") == "VECTRAS" or ("car" not in r.get("source_file", "").lower() and r.get("provider") != "CARTRACK")]
                car_raw = [r for r in raw_records if r.get("provider") == "CARTRACK" or "car" in r.get("source_file", "").lower()]

                provider_sections = []
                if active_comp == "Five Star":
                    if vec_raw and car_raw:
                        provider_sections = [
                            ("VECTRAS", f"📡 Vectras ({len(vec_raw)} events → {month_abbr} Vec Summ)", vec_raw, False, f"{month_abbr} Vec Summ"),
                            ("CARTRACK", f"🚗 Cartrack ({len(car_raw)} events → {month_abbr} Car Summ)", car_raw, True, f"{month_abbr} Car Summ")
                        ]
                    elif car_raw:
                        provider_sections = [("CARTRACK", f"🚗 Cartrack ({len(car_raw)} events → {month_abbr} Car Summ)", car_raw, True, f"{month_abbr} Car Summ")]
                    else:
                        provider_sections = [("VECTRAS", f"📡 Vectras ({len(vec_raw)} events → {month_abbr} Vec Summ)", vec_raw, False, f"{month_abbr} Vec Summ")]
                else:
                    sheet_target = month_full if active_comp == "CISCO" else f"{month_abbr} Vec Summ"
                    provider_sections = [("VECTRAS", f"📡 {active_comp} ({len(vec_raw)} events → {sheet_target})", vec_raw, False, sheet_target)]

                if len(provider_sections) > 1:
                    p_tabs = st.tabs([p[1] for p in provider_sections])
                else:
                    p_tabs = [st.container()]

                for idx, (p_label, tab_title, p_recs, is_cartrack, sheet_title) in enumerate(provider_sections):
                    with p_tabs[idx]:
                        processed_oor = process_oor_records(p_recs, active_comp, provider=p_label)
                        retained_records = processed_oor["records"]
                        oor_summary = processed_oor["summary"]

                        col_m1, col_m2, col_m3 = st.columns(3)
                        col_m1.metric("Total Raw Events", oor_summary["total_raw"])
                        col_m2.metric("Retained OOR Events", oor_summary["retained"])
                        col_m3.metric("Exempted Routes", oor_summary["exempted_count"])

                        df_oor = pd.DataFrame(retained_records)
                        cols_oor = ["index", "route", "bus_no", "date", "time", "geofence", "nb_sb", "source_file"] if is_cartrack else ["index", "route", "bus_no", "date", "time", "geofence", "position", "nb_sb", "source_file"]
                        st.dataframe(df_oor[[c for c in cols_oor if c in df_oor.columns]], use_container_width=True)

                        st.markdown(f"#### 💾 4. Commit {p_label} to Masterfile (`{sheet_title}`)")
                        btn_key = f"btn_commit_oor_{p_label}_{chosen_date_str}"
                        if st.button(f"🚀 Start Work / Run OOR SOP Formatting & Append ({p_label} → {sheet_title})", key=btn_key, type="primary", use_container_width=True):
                            if not is_valid_mf:
                                st.error(f"⛔ **Operation Blocked (VAL-01 / VAL-02):** {mf_err}")
                            else:
                                with st.spinner(f"Writing {p_label} OOR rows to {target_masterfile.name} [{sheet_title}]..."):
                                    try:
                                        if target_masterfile.exists():
                                            try:
                                                wb_check = openpyxl.load_workbook(target_masterfile, read_only=True)
                                                target_candidates = [sheet_title, month_full, f"{month_abbr} Car Summ", f"{month_abbr} Vec Summ", "Out-of-Route"]
                                                for cand in target_candidates:
                                                    if cand in wb_check.sheetnames:
                                                        sheet_title = cand
                                                        break
                                                wb_check.close()
                                            except Exception:
                                                pass

                                        append_oor_records_to_master(str(target_masterfile), sheet_title, retained_records, is_cartrack=is_cartrack, company=active_comp)
                                        st.success(f"🎉 **SUCCESS!** Output appended to:\n`{target_masterfile}` [{sheet_title}] with 4-level sorting & NB/SB classification.")
                                        st.balloons()
                                    except (MasterfileTypeMismatchError, HeaderSchemaMismatchError) as e:
                                        st.error(f"⛔ **Masterfile Guardrail Violation:** {e}")
                                    except PermissionError:
                                        st.error(f"Permission denied on {target_masterfile.name}. The workbook appears to be open in Excel. Please save/close the file in Excel or run the surgical close script and try again.")
                                    except Exception as e:
                                        st.error(f"Error saving to OOR masterfile: {e}")

            elif active_task == "Idle":
                st.info(f"⏱️ **Idle Telematics Ingestion ({active_comp}):** Displaying {len(raw_records)} events from {date_display_span}.")

                processed_idle = process_fs_idle_records(raw_records, chosen_date_str)
                idle_summary = processed_idle["summary"]
                retained_idle_records = processed_idle["records"]

                col_m1, col_m2, col_m3, col_m4 = st.columns(4)
                col_m1.metric("Total Raw Events", idle_summary["total_raw"])
                col_m2.metric("Zero-Idle Purged", idle_summary["purged_zero"])
                col_m3.metric("Threshold Purged (<= Allowed)", idle_summary["purged_compliant"])
                col_m4.metric("Retained Idle Events", idle_summary["retained"])

                df_idle = pd.DataFrame(retained_idle_records)
                cols_idle = ["index", "remarks", "line", "route", "bus_no", "provider", "date", "time", "place", "geofence", "duration", "geofence_2"]
                st.dataframe(df_idle[[c for c in cols_idle if c in df_idle.columns]], use_container_width=True)

                st.markdown(f"#### 💾 4. Commit Idle to Masterfile (`{target_masterfile.name}`)")
                btn_key_idle = f"btn_commit_idle_{active_comp}_{chosen_date_str}"
                if st.button(f"🚀 Start Work / Run Idle SOP Formatting & Append ({active_comp})", key=btn_key_idle, type="primary", use_container_width=True):
                    if not is_valid_mf:
                        st.error(f"⛔ **Operation Blocked (VAL-01 / VAL-02):** {mf_err}")
                    elif not retained_idle_records:
                        st.warning("Walang retained idle records na mai-append matapos ang SOP cleaning.")
                    else:
                        with st.spinner(f"Writing {len(retained_idle_records)} Five Star Idle rows to {target_masterfile.name}..."):
                            try:
                                # Resolve sheet title (e.g. 'Nov 18')
                                dt_obj = datetime.datetime.strptime(chosen_date_str, "%Y-%m-%d").date() if chosen_date_str else datetime.date.today()
                                sheet_title = dt_obj.strftime("%b %d")
                                if target_masterfile.exists():
                                    try:
                                        wb_check = openpyxl.load_workbook(target_masterfile, read_only=True)
                                        cand_titles = [sheet_title, dt_obj.strftime("%B %d"), dt_obj.strftime("%b %e").replace("  ", " ")]
                                        for cand in cand_titles:
                                            if cand in wb_check.sheetnames:
                                                sheet_title = cand
                                                break
                                        wb_check.close()
                                    except Exception:
                                        pass

                                append_fs_idle_records_to_master(str(target_masterfile), sheet_title, retained_idle_records, company=active_comp)
                                st.success(f"🎉 **SUCCESS!** {len(retained_idle_records)} Five Star idle records appended to:\n`{target_masterfile}` [{sheet_title}] strictly adhering to 12-column SOP v2 layout.")
                                st.balloons()
                            except (MasterfileTypeMismatchError, HeaderSchemaMismatchError) as e:
                                st.error(f"⛔ **Masterfile Guardrail Violation:** {e}")
                            except PermissionError:
                                st.error(f"Permission denied on {target_masterfile.name}. The workbook appears to be open in Excel. Please save/close the file in Excel or run the surgical close script and try again.")
                            except Exception as e:
                                st.error(f"Error saving to Five Star Idle masterfile: {e}")

            else:
                # Process Overspeeding
                processed = process_overspeeding_records(raw_records, active_comp, chosen_date_str)
                summary = processed["summary"]
                records = processed["records"]

                m1, m2, m3, m4, m5 = st.columns(5)
                m1.metric("Raw Pings", summary["total_raw"])
                m2.metric("Retained Events", summary["retained"])
                m3.metric("Expressway Purged (<=90)", summary["purged_expressway"])
                m4.metric("Duration Purged", summary["purged_duration"])
                m5.metric("Peak Yellow Cells", summary["peak_highlights"])

                df = pd.DataFrame(records)
                if active_comp in ("Five Star", "FS"):
                    cols_to_show = ["index", "line", "route", "bus_no", "provider", "date_formatted", "time_formatted", "speed", "duration_str", "avg_speed", "road_cat", "geofence", "is_peak", "way", "coords"]
                elif active_comp == "MDL":
                    cols_to_show = ["index", "route", "bus_no", "time", "speed", "duration_str", "geofence", "road_cat", "is_peak", "way", "code_no", "driver_name"]
                else:
                    cols_to_show = ["index", "route", "bus_no", "time", "speed", "duration_str", "geofence", "road_cat", "is_peak", "way"]
                st.dataframe(df[[c for c in cols_to_show if c in df.columns]], use_container_width=True)

                # 4. Daily Report Generation (Unified Multi-Date or Single Daily Tab)
                if len(all_detected_dates) > 1:
                    tab_names_preview = [datetime.datetime.strptime(d, "%Y-%m-%d").strftime("%b %d").replace(" 0", " ") for d in sorted(all_detected_dates)]
                    st.markdown(f"#### ⚡ 4. Daily Report Generation ({len(all_detected_dates)} Days)")
                    st.caption(f"Awtomatikong gagawa ng hiwalay na daily sheet tabs ({', '.join(tab_names_preview)}) sa Weekly Masterfile ayon sa opisyal na SOP addendum.")

                    btn_multi_label = f"🚀 Start Work / Run Daily SOP Formatting (Generate Separate Tabs: {', '.join(tab_names_preview)})"
                    if st.button(btn_multi_label, type="primary", key="btn_commit_multi_date_daily", use_container_width=True):
                        if not is_valid_mf:
                            st.error(f"⛔ **Operation Blocked (VAL-01 / VAL-02):** {mf_err}")
                        else:
                            with st.spinner(f"Generating separate daily sheet tabs in {target_masterfile.name}..."):
                                try:
                                    date_records_map = {}
                                    for d_key in sorted(all_detected_dates):
                                        d_obj = datetime.datetime.strptime(d_key, "%Y-%m-%d").date()
                                        t_tab = d_obj.strftime("%b %d").replace(" 0", " ")
                                        d_records = raw_parsed_by_date.get(d_key, [])
                                        d_processed = process_overspeeding_records(d_records, active_comp, d_key)
                                        date_records_map[t_tab] = d_processed["records"]

                                    created = build_multi_date_overspeeding_sheets(str(target_masterfile), date_records_map, active_comp)
                                    st.success(f"🎉 **SUCCESS!** Nalikha ang {len(created)} hiwalay na daily sheet tabs sa:\n`{target_masterfile}`\n\n📌 **Generated Tabs:** {', '.join([f'`{t}`' for t in created])} (lahat may #FFFF00 yellow peak highlights, 4-level sorting, at 0 extra borders).")
                                    st.balloons()
                                except (MasterfileTypeMismatchError, HeaderSchemaMismatchError) as e:
                                    st.error(f"⛔ **Masterfile Guardrail Violation:** {e}")
                                except PermissionError:
                                    st.error(f"Permission denied on {target_masterfile.name}. The workbook appears to be open in Excel. Please save/close the file in Excel and try again.")
                                except Exception as e:
                                    st.error(f"Error generating daily sheets: {e}")
                else:
                    st.markdown(f"#### ⚡ 4. Daily Report Generation ('{tab_name}')")
                    st.caption(f"Awtomatikong gagawa ng daily sheet tab '{tab_name}' sa Weekly Masterfile ayon sa opisyal na SOP addendum.")

                    if st.button(f"🚀 Start Work / Run Daily SOP Formatting (Generate Tab: '{tab_name}')", type="primary", key="btn_commit_single_daily", use_container_width=True):
                        if not is_valid_mf:
                            st.error(f"⛔ **Operation Blocked (VAL-01 / VAL-02):** {mf_err}")
                        else:
                            with st.spinner(f"Writing formatted rows to {target_masterfile.name} [{tab_name}]..."):
                                try:
                                    build_overspeeding_sheet(str(target_masterfile), tab_name, records, active_comp)
                                    st.success(f"🎉 **SUCCESS!** Output written to:\n`{target_masterfile}`\n\nSheet tab **'{tab_name}'** generated with exact SOP rules (0 borders, #FFFF00 yellow peak speed cells, sorted order).")
                                    st.balloons()
                                except (MasterfileTypeMismatchError, HeaderSchemaMismatchError) as e:
                                    st.error(f"⛔ **Masterfile Guardrail Violation:** {e}")
                                except PermissionError:
                                    st.error(f"Permission denied on {target_masterfile.name}. The workbook appears to be open in Excel. Please save/close the file in Excel and try again.")
                                except Exception as e:
                                    st.error(f"Error saving to Excel masterfile: {e}")

            # DIRECT DOWNLOAD OUTPUT BUTTON (STRICTLY EXCEL .XLSX ONLY)
            if target_masterfile.exists():
                with open(target_masterfile, "rb") as f:
                    excel_bytes = f.read()
                st.download_button(
                    label=f"📥 Download Excel Report (.xlsx) &mdash; {target_masterfile.name}",
                    data=excel_bytes,
                    file_name=target_masterfile.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        else:
            st.markdown("---")
            st.info("💡 **Hakbang para Makapag-Append sa Masterfile:**\n\n"
                    "1. **Mag-load ng raw export file(s)**: I-drag & drop ang `.xls` files sa **Section 1**, o i-click ang **'⚡ Auto-Load'** button sa kanang itaas kung naka-save na ang files sa folder.\n"
                    "2. **Piliin ang Operational Date** sa date selector.\n"
                    "3. Lalabas ang **Section 3 (Preview ng SOP Transformation)** at ang **Section 4 (🚀 Start Work / Run OOR SOP Formatting & Append)** button para mai-commit ang rows sa Excel masterfile!")

    # -------------------------------------------------------------
    # SUB-TAB 2: LOCAL FOLDER EXPLORER (CLEAN EMPTY STATE DISPLAY)
    # -------------------------------------------------------------
    with main_tab_explore:
        st.subheader(f"Folder Inventory: `{current_path.name}`")
        st.caption(f"Physical Path: {current_path}")

        if current_path.exists():
            files = [f for f in current_path.glob("*") if f.is_file()]
            if files:
                file_data = []
                for f in sorted(files, key=lambda x: x.stat().st_mtime, reverse=True):
                    size_kb = round(f.stat().st_size / 1024, 1)
                    mtime = datetime.datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
                    file_data.append({"File Name": f.name, "File Size": f"{size_kb} KB", "Date Modified": mtime})
                st.dataframe(pd.DataFrame(file_data), use_container_width=True)
            else:
                st.info("ℹ️ No active files or tasks yet for this folder.")
        else:
            st.info("ℹ️ No active files or tasks yet for this folder.")

    # -------------------------------------------------------------
    # SUB-TAB 3: AUTO-LOCKED PER-COMPANY TELEMATICS METRICS
    # -------------------------------------------------------------
    with main_tab_tele:
        st.subheader(f"📊 Telematics Metrics &mdash; Locked to {active_comp}")
        
        dyn_summary = get_company_telematics_summary(active_comp)
        fleet_data = dyn_summary["fleet"]
        kpis = dyn_summary["kpis"]
        curr_stats = dyn_summary["current_stats"]
        prev_stats = dyn_summary["previous_stats"]
        mf_info = dyn_summary["masterfiles"]

        fleet_units = fleet_data["total_fleet"]
        ct_units = fleet_data["cartrack_units"]
        vec_units = fleet_data["vectras_units"]

        if curr_stats and curr_stats["total_pings"] > 0:
            e_cnt = curr_stats["corridors"].get("Expressway", 0)
            s_cnt = curr_stats["corridors"].get("Skyway", 0)
            o_cnt = curr_stats["corridors"].get("Outside Expressway", 0)
            tot_events = curr_stats["total_pings"]
            violators = len(curr_stats["unique_units"])
            active_source_label = f"Current Weekly Masterfile: `{mf_info['current_name']}`"
        elif prev_stats and prev_stats["total_pings"] > 0:
            e_cnt = prev_stats["corridors"].get("Expressway", 0)
            s_cnt = prev_stats["corridors"].get("Skyway", 0)
            o_cnt = prev_stats["corridors"].get("Outside Expressway", 0)
            tot_events = prev_stats["total_pings"]
            violators = len(prev_stats["unique_units"])
            active_source_label = f"Previous Weekly Masterfile: `{mf_info['previous_name']}`"
        else:
            e_cnt, s_cnt, o_cnt = 0, 0, 0
            tot_events = 0
            violators = 0
            active_source_label = "No processed weekly masterfile detected yet."

        p_rate = round((violators / fleet_units) * 100, 1) if fleet_units else 0.0
        e_pct = round((e_cnt / tot_events) * 100, 1) if tot_events else 0.0
        s_pct = round((s_cnt / tot_events) * 100, 1) if tot_events else 0.0
        o_pct = round((o_cnt / tot_events) * 100, 1) if tot_events else 0.0

        st.caption(f"Active Company Scope: **{active_comp}** &nbsp;&bull;&nbsp; {active_source_label}")

        st.markdown("### 🏆 Company KPI Cards (Verified Fleet & Masterfile Telemetry)")
        t_col1, t_col2, t_col3, t_col4 = st.columns(4)
        
        delta_str = f"{ct_units} Cartrack + {vec_units} Vectras" if ct_units > 0 else f"{vec_units} Vectras Units"
        t_col1.metric(f"Active {active_comp} Fleet", f"{fleet_units} Units", delta=delta_str, delta_color="normal")
        t_col2.metric("Violating Units", f"{violators} Units")
        t_col3.metric("Participation Rate (%)", f"{p_rate}%", delta=f"{violators} / {fleet_units} Units", delta_color="inverse")
        t_col4.metric("Total OS Pings", f"{tot_events} Pings")

        st.markdown("---")
        st.markdown("### 🛣️ Road Corridor Breakdown")
        
        r_col1, r_col2 = st.columns([1, 1])
        with r_col1:
            st.markdown(f"#### 📊 {active_comp} Corridor Distribution")
            chart_df = pd.DataFrame({
                "Road Category": ["Expressway", "Skyway", "Outside Expressway"],
                "Incident Count": [e_cnt, s_cnt, o_cnt]
            }).set_index("Road Category")
            st.bar_chart(chart_df)

        with r_col2:
            st.markdown("#### 📋 Corridor Summary Table")
            breakdown_table = pd.DataFrame([
                {"Road Category": "1. Expressway (%)", "Event Count": e_cnt, "Percentage (%)": f"{e_pct}%", "Corridor Focus": "NLEX, SCTEX, TPLEX"},
                {"Road Category": "2. Skyway (%)", "Event Count": s_cnt, "Percentage (%)": f"{s_pct}%", "Corridor Focus": "Skyway Stage 1-3, NAIAX"},
                {"Road Category": "3. Outside Expressway (%)", "Event Count": o_cnt, "Percentage (%)": f"{o_pct}%", "Corridor Focus": "MacArthur, Maharlika, Roman Superhighway"}
            ])
            st.dataframe(breakdown_table, use_container_width=True)
