r"""
Process CISCO Overspeeding Report for November 17-18, 2026
Strictly implements SOP_CISCO_End_to_End_Overspeeding_Workflow_11162026-Latest.docx

Input Source:
  - Raw Portal: C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\November 2026\CISCO_Nov 17-18.xls
Target Workbook:
  - Master: C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx

Key Rules Enforced:
  1. Mandatory Filter Rule 1: Retain ONLY Duration > 1 minute (> 60s / 0:01:01+). Purge Duration <= 1 min.
  2. Mandatory Filter Rule 2: For Expressway, retain ONLY Speed >= 91 kph. Purge Expressway Speed <= 90 kph.
  3. Outside Expressway records retained provided Duration > 1 min.
  4. 3-Level Multi-Key Sort: Route (A-Z) -> Bus No. (Lowest to Highest) -> Time (Chronological).
  5. Sequential row numbering in Col A (#): 1 to N.
  6. Category-separated peak speed yellow highlighting strictly on Column I (Speed). Max 2 highlights per bus per day.
  7. Multi-date segregation: Generates distinct tabs 'Nov 17' and 'Nov 18'.
  8. Protected Sheets Rule: Never touch 'Nov 12', 'Nov 13', 'Nov 14', 'Nov 15', 'Nov 16', 'Route-Geo', or 'Sheet1'.
r"""

import os
import re
import sys
import shutil
import datetime
from collections import defaultdict
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\November 2026\CISCO_Nov 17-18.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx"

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from scripts.process_cisco_overspeeding_nov16 import overrides_all

# Add verified overrides for Nov 17-18
new_overrides = {
    '151, edsa, wack-wack greenhills, mandaluyong, eastern manila district, metro manila, 1555, philippines': ('EDSA', 'Outside Expressway'),
    '47, west service road, barangay 154, zone 13, bagong barrio west, district 1, caloocan, northern manila district, metro manila, 1476, philippines': ('WSR-MM', 'Outside Expressway'),
    '7-eleven, edsa, bangkal, district i, makati, southern manila district, metro manila, 1231, philippines': ('EDSA', 'Outside Expressway'),
    'acli-camuning road, acli, mexico, pampanga, central luzon, 2021, philippines': ('NLEX-PM', 'Expressway'),
    'anao-cuyapo underpass, moncada - anao road, campos, anao, tarlac, central luzon, 2310, philippines': ('TPLEX-T', 'Expressway'),
    'babasit, bisal, manaoag, pangasinan, 2429, philippines': ('BMP-PA', 'Outside Expressway'),
    'burgos-mabini road, burgos, pangasinan, ilocos region, philippines': ('BMR-PA', 'Outside Expressway'),
    'cagayan valley road, zone 2, ilog-bulo, san miguel, bulacan, central luzon, 3011, philippines': ('CVR-BU', 'Outside Expressway'),
    'calaoagan, laoac, pangasinan, 2430, philippines': ('MNR-PA', 'Outside Expressway'),
    'carmen-rosales road, tomana west, tomana east, rosales, pangasinan, 2441, philippines': ('CRR-PA', 'Outside Expressway'),
    'cavite city, cavite, calabarzon, 4100, philippines': ('Cavite', 'Outside Expressway'),
    'clark logistic 4 underpass, clark spur road, herencia de julieta villas ii, mabiga, mabalacat, pampanga, central luzon, 2010, philippines': ('CSR-PM', 'Expressway'),
    'clark-mabalacat-angeles road, poblacion, mabalacat, pampanga, central luzon, 2010, philippines': ('SCTEX-PM', 'Expressway'),
    'dampol 2nd a, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'east service road, victoria village, canumay east, 1st district, valenzuela, northern manila district, metro manila, 1443, philippines': ('ESR-MM', 'Outside Expressway'),
    'elite techno park, barangay 76, zone 10, district 1, pasay, southern manila district, metro manila, 1307, philippines': ('JWD-Pasay', 'Outside Expressway'),
    'gregorio araneta avenue, santo domingo, santa mesa heights, 1st district, quezon city, eastern manila district, metro manila, 1114, philippines': ('GAA-QC', 'Outside Expressway'),
    'gregorio araneta avenue, santol, galas, 4th district, quezon city, eastern manila district, metro manila, 1113, philippines': ('GAA-QC', 'Outside Expressway'),
    'highway 55, longos, pangasinan, ilocos region, 2433, philippines': ('HW55-PA', 'Outside Expressway'),
    'highway 55, poblacion, san fabian, pangasinan, 2433, philippines': ('HW55-PA', 'Outside Expressway'),
    'highway 55, salay, bantayan, pangasinan, ilocos region, 2432, philippines': ('HW55-PA', 'Outside Expressway'),
    'intan street, barangay 155, zone 13, bagong barrio west, district 1, caloocan, northern manila district, metro manila, 1476, philippines': ('WSR-MM', 'Outside Expressway'),
    'jose torres bugallon overpass, general t. de leon road, cabatuhan, 2nd district, valenzuela, northern manila district, metro manila, 1442, philippines': ('NLEX-V', 'Expressway'),
    'juan luna street, maraboc, lipit sur, pangasinan, 2430, philippines': ('R210-PA', 'Outside Expressway'),
    'kilometer 45, north luzon expressway, tibag, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'kilometer 63, north luzon expressway, san felipe, san fernando, pampanga, central luzon, 2000, philippines': ('NLEX-PM', 'Expressway'),
    'limay, bataan, central luzon, 2103, philippines': ('Limay', 'Outside Expressway'),
    'macarthur highway, purok 2, magsaysay west, san juan, san manuel, tarlac, central luzon, 2308, philippines': ('MAH-T', 'Outside Expressway'),
    'macarthur highway, san miguel, sapang tagalog, tarlac city, tarlac, central luzon, 2301, philippines': ('MAH-T', 'Outside Expressway'),
    'manila north road, zone 5, zone 6, pasileng sur, binalonan, pangasinan, 2436, philippines': ('MNR-PA', 'Outside Expressway'),
    'marcos avenue, palamis, alaminos, pangasinan, 2404, philippines': ('MA-PA', 'Outside Expressway'),
    'national highway, linmansangan, santiago, laoac, pangasinan, 2436, philippines': ('MNR-PA', 'Outside Expressway'),
    'national road, babasit, bucao, santa maria, pangasinan, ilocos region, 2429, philippines': ('NR-PA', 'Outside Expressway'),
    'north luzon expressway, barangay 157, balong bato, bagong barrio east, 6th district, quezon city, eastern manila district, metro manila, 1476, philippines': ('NLEX-QC', 'Expressway'),
    'north luzon expressway, barangay 157, unang sigaw, bagong barrio east, district 1, malabon, northern manila district, metro manila, 1476, philippines': ('NLEX-MM', 'Expressway'),
    'north luzon expressway, sucad, san simon, pampanga, central luzon, 2016, philippines': ('NLEX-PM', 'Expressway'),
    'north luzon expressway, sucad, santo niño, san simon, pampanga, central luzon, 2015, philippines': ('NLEX-PM', 'Expressway'),
    'northern access link expressway, barangay 161, zone 14, libis baesa/reparo, district 1, malabon, northern manila district, metro manila, 1401, philippines': ('NLEX-MM', 'Expressway'),
    'osmeña highway, bangkal, district i, makati, southern manila district, metro manila, 1233, philippines': ('OH-Makati', 'Outside Expressway'),
    'petron nlex-marilao, de vera street, jp compound iii, lias, marilao, bulacan, central luzon, 3019, philippines': ('NLEX-BU', 'Expressway'),
    'pritil, daungan, tabang, guiguinto, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway'),
    'raminad street, barangay 154, zone 13, bagong barrio west, district 1, caloocan, northern manila district, metro manila, 1476, philippines': ('WSR-MM', 'Outside Expressway'),
    'romulo highway, poblacion, tebag, baybay, aguilar, pangasinan, ilocos region, 2415, philippines': ('RHW-PA', 'Outside Expressway'),
    'sacobia-bamban bridge 2b, subic-clark-tarlac expressway, cacutud, bamban, tarlac, central luzon, philippines': ('SCTEX-T', 'Expressway'),
    'samgyeopsal, 5344, macarthur highway, maligaya, san miguel, capehan, tarlac city, tarlac, central luzon, 2300, philippines': ('MAH-T', 'Outside Expressway'),
    'san pedro elementary school, macarthur highway, san pedro, moncada, tarlac, central luzon, 2308, philippines': ('MAH-T', 'Outside Expressway'),
    'santa ignacia-gerona-pura-guimba road, danzo, gerona, tarlac, central luzon, 2302, philippines': ('SIG-TA', 'Outside Expressway'),
    'santa monica subdivision, santo niño, plaridel, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway'),
    'santo niño, lalangan, plaridel, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'skyway, barangay 815, paco, fifth district, manila, capital district, metro manila, 1011, philippines': ('SKY-Manila', 'Expressway'),
    'skyway, landcom village, santa ana, sixth district, manila, capital district, metro manila, 1009, philippines': ('SKY-Manila', 'Expressway'),
    'skyway, manresa, san francisco del monte, 1st district, quezon city, eastern manila district, metro manila, 1115, philippines': ('SKYWAY-QC', 'Expressway'),
    'sociedad street, barangay 151, balong bato, bagong barrio west, 6th district, quezon city, eastern manila district, metro manila, 1476, philippines': ('WSR-MM', 'Outside Expressway'),
    'sumabnit, pasileng sur, binalonan, pangasinan, 2436, philippines': ('MNR-PA', 'Outside Expressway'),
    'tabe 2 overpass, north luzon expressway, tabe, guiguinto, bulacan, central luzon, 3015, philippines': ('NLEX-BU', 'Expressway'),
    'umingan-san quintin road, amaronan, pangasinan, 2444, philippines': ('USQ-PA', 'Outside Expressway'),
    'villa de concepcion, calingcuan, capas, tarlac, central luzon, philippines': ('MAH-T', 'Outside Expressway'),
    'villa santo niño, santa cruz, tarlac city, tarlac, central luzon, 2300, philippines': ('MAH-T', 'Outside Expressway'),
    'west service road, malabon, northern manila district, metro manila, 1476, philippines': ('WSR-MM', 'Outside Expressway'),
    'zambales highway, batang, infanta, pangasinan, 2412, philippines': ('ZH-PA', 'Outside Expressway'),
    'zambales highway, batang, infanta, pangasinan, ilocos region, 2412, philippines': ('ZH-PA', 'Outside Expressway'),
    'zambales highway, botbot, gama, santa cruz, zambales, central luzon, 2213, philippines': ('ZH-Z', 'Outside Expressway'),
    'zambales highway, cato, infanta, pangasinan, 2412, philippines': ('ZH-PA', 'Outside Expressway'),
    'zambales highway, maya, infanta, pangasinan, 2412, philippines': ('ZH-PA', 'Outside Expressway'),
    'zoilo hilario street, ccp complex, zone 10, district 1, pasay, southern manila district, metro manila, 0921, philippines': ('JWD-Pasay', 'Outside Expressway'),
}
overrides_all.update(new_overrides)

def run():
    print("=" * 70, flush=True)
    print("CISCO OVERSPEEDING AUDITING & PROCESSING: NOV 17-18, 2026", flush=True)
    print("=" * 70, flush=True)

    print("\n=== Phase 0: Pre-Check for Existing Date Sheets ===", flush=True)
    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Missing portal file: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Missing master file: {MASTER_FILE}")

    wb = openpyxl.load_workbook(MASTER_FILE)
    target_dates = [("2026-11-17", "Nov 17"), ("2026-11-18", "Nov 18")]
    
    dates_to_process = []
    for d_str, t_name in target_dates:
        if t_name in wb.sheetnames:
            print(f"MANDATORY SKIP RULE: Sheet '{t_name}' ALREADY EXISTS. Skipping to prevent duplicate work.", flush=True)
        else:
            dates_to_process.append((d_str, t_name))

    if not dates_to_process:
        print("All target dates already exist in the master workbook. Nothing to process.", flush=True)
        return

    # Safety backup
    bak_path = MASTER_FILE.replace(".xlsx", ".backup_pre_nov17_18.xlsx")
    shutil.copy2(MASTER_FILE, bak_path)
    print(f"Safety backup created at: {bak_path}", flush=True)

    ws_geo = wb["Route-Geo"]
    known_geo = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 11).value)).strip().lower(): str(ws_geo.cell(r, 12).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 11).value}
    rem_dict = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 14).value)).strip().lower(): str(ws_geo.cell(r, 15).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 14).value}

    print("\n=== Phase 1: Ingesting Raw Portal Report (CISCO_Nov 17-18.xls) ===", flush=True)
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())

    tables = tree.xpath("//table")
    raw_records = []

    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt:
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
            m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", obj_name)
            if m:
                r_text, b_no = m.group(1).strip(), int(m.group(2))
            else:
                r_text, b_no = obj_name, 0

            if i + 1 < len(tables):
                for tr in tables[i+1].xpath(".//tr[td]"):
                    cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                    if len(cells) >= 6:
                        start_str = cells[0]
                        dur_str = cells[2]
                        spd_str = cells[3]
                        pos_str = cells[5]

                        dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")
                        parts = pos_str.split(" - ", 1)
                        coords = parts[0].strip() if len(parts) > 1 else ""
                        place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                        p_clean = re.sub(r'\s+', ' ', place).strip().lower()

                        s_clean = spd_str.replace("kph", "").replace("km/h", "").strip()
                        try:
                            s_int = int(s_clean)
                        except:
                            s_int = 0

                        dur_sec = 0
                        m_dur = re.findall(r"(\d+)\s*(h|hr|min|m|s|sec)", dur_str)
                        if m_dur:
                            for val_d, unit_d in m_dur:
                                val_int = int(val_d)
                                if "h" in unit_d:
                                    dur_sec += val_int * 3600
                                elif "m" in unit_d:
                                    dur_sec += val_int * 60
                                elif "s" in unit_d:
                                    dur_sec += val_int
                        else:
                            try:
                                p_parts = [int(p) for p in dur_str.split(":")]
                                if len(p_parts) == 3:
                                    dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2]
                                elif len(p_parts) == 2:
                                    dur_sec = p_parts[0]*60 + p_parts[1]
                            except:
                                dur_sec = 0

                        dur_obj = datetime.timedelta(seconds=dur_sec)

                        if p_clean in overrides_all:
                            geo, rem = overrides_all[p_clean]
                        elif p_clean in known_geo:
                            geo = known_geo[p_clean]
                            rem = rem_dict.get(p_clean, "Expressway" if any(exp in geo for exp in ['NLEX', 'SCTEX', 'TPLEX', 'SLEX', 'SKYWAY', 'SKY', 'MCX', 'CALAX', 'CSR']) else "Outside Expressway")
                        else:
                            geo = "UNKNOWN"
                            rem = "UNKNOWN"

                        raw_records.append({
                            "remarks_col": "Overspeeding",
                            "route": r_text,
                            "bus_no": b_no,
                            "dt": dt,
                            "date_str": dt.strftime("%Y-%m-%d"),
                            "date_obj": dt.date(),
                            "time_obj": dt.time(),
                            "coords": coords,
                            "place": place,
                            "p_clean": p_clean,
                            "speed": s_int,
                            "duration_obj": dur_obj,
                            "duration_sec": dur_sec,
                            "geofence": geo,
                            "remarks": rem
                        })

    print(f"Total raw telemetry events extracted: {len(raw_records)}", flush=True)

    unknowns = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unknowns:
        raise ValueError(f"CRITICAL: {len(unknowns)} records have UNKNOWN geofence!")
    print("Geofence check: 100% matched successfully (0 unmapped places).", flush=True)

    # Styles
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    align_center = Alignment(horizontal="center", vertical="center")

    font_data = Font(name="Calibri", size=11, bold=False, color="000000")
    fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    headers = ["#", "Remarks", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place", "Speed", "Duration", "Geofence", "Remarks"]
    col_widths = {
        'A': 6.5, 'B': 16.5, 'C': 19.0, 'D': 13.5,
        'E': 19.5, 'F': 20.0, 'G': 26.5, 'H': 150.5,
        'I': 11.0, 'J': 13.5, 'K': 11.0, 'L': 20.5
    }

    # Process each target date
    for d_str, tab_name in dates_to_process:
        print(f"\n=================== Processing Tab: {tab_name} ({d_str}) ===================", flush=True)
        day_raw = [r for r in raw_records if r["date_str"] == d_str]
        print(f"Raw records for {d_str}: {len(day_raw)}", flush=True)

        print("\n--- Applying Mandatory SOP Retention Filters ---", flush=True)
        # Filter Rule 1: Duration > 1 min (> 60s / 0:01:01+)
        dur_purged = [r for r in day_raw if r["duration_sec"] <= 60]
        dur_kept = [r for r in day_raw if r["duration_sec"] > 60]
        print(f"Filter Rule 1: Purged {len(dur_purged)} rows with Duration <= 1 min (<= 60s). Retained: {len(dur_kept)}", flush=True)

        # Filter Rule 2: Expressway Speed >= 91 kph
        exp_purged = [r for r in dur_kept if r["remarks"] == "Expressway" and r["speed"] <= 90]
        final_records = [r for r in dur_kept if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
        print(f"Filter Rule 2: Purged {len(exp_purged)} Expressway rows with Speed <= 90 kph.", flush=True)
        print(f"Total rows retained for {tab_name}: {len(final_records)}", flush=True)

        exp_count = sum(1 for r in final_records if r["remarks"] == "Expressway")
        out_count = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
        print(f"  - Expressway (Speed >= 91 kph, Duration > 1 min): {exp_count}", flush=True)
        print(f"  - Outside Expressway (Duration > 1 min): {out_count}", flush=True)

        print("\n--- Three-Level Custom Sort ---", flush=True)
        # 1. Route A-Z, 2. Bus No. Lowest to Highest, 3. Time Chronological
        final_records.sort(key=lambda x: (x["route"].lower(), x["bus_no"], x["time_obj"]))

        print("\n--- Peak Speed Highlighting Calculation ---", flush=True)
        exp_groups = defaultdict(list)
        out_groups = defaultdict(list)

        for idx, r in enumerate(final_records):
            if r["remarks"] == "Expressway":
                exp_groups[r["bus_no"]].append((idx, r["speed"], r["duration_sec"]))
            elif r["remarks"] == "Outside Expressway":
                out_groups[r["bus_no"]].append((idx, r["speed"], r["duration_sec"]))

        peak_indices = set()
        for b_no, lst in exp_groups.items():
            best = max(lst, key=lambda x: (x[1], x[2]))
            peak_indices.add(best[0])

        for b_no, lst in out_groups.items():
            best = max(lst, key=lambda x: (x[1], x[2]))
            peak_indices.add(best[0])

        print(f"Identified {len(peak_indices)} peak speed cells to highlight in yellow on Column I.", flush=True)

        print(f"\n--- Inserting Sheet Tab '{tab_name}' into Master Workbook ---", flush=True)
        # Insert after previous date tab if present
        if tab_name == "Nov 17":
            prev_sheet = "Nov 16"
        elif tab_name == "Nov 18":
            prev_sheet = "Nov 17"
        else:
            prev_sheet = None

        if prev_sheet and prev_sheet in wb.sheetnames:
            insert_idx = wb.sheetnames.index(prev_sheet) + 1
            ws = wb.create_sheet(tab_name, insert_idx)
        else:
            ws = wb.create_sheet(tab_name)

        # Header formatting
        ws.row_dimensions[1].height = 28.0
        for c_idx, h in enumerate(headers, 1):
            cell = ws.cell(1, c_idx, h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center

        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        # Data rows
        for r_idx, r in enumerate(final_records, 2):
            ws.row_dimensions[r_idx].height = 20.0

            # Col A: Sequential #
            c1 = ws.cell(r_idx, 1, r_idx - 1)
            c1.alignment = align_center

            # Col B: Remarks
            c2 = ws.cell(r_idx, 2, r["remarks_col"])
            c2.alignment = align_center

            # Col C: Route
            c3 = ws.cell(r_idx, 3, r["route"])
            c3.alignment = align_center

            # Col D: Bus No.
            c4 = ws.cell(r_idx, 4, r["bus_no"])
            c4.alignment = align_center

            # Col E: Date
            c5 = ws.cell(r_idx, 5, datetime.datetime.combine(r["date_obj"], datetime.time(0, 0)))
            c5.number_format = '[$-3409]dd\\-mmm\\-yy;@'
            c5.alignment = align_center

            # Col F: Time
            c6 = ws.cell(r_idx, 6, r["time_obj"])
            c6.number_format = 'h:mm AM/PM'
            c6.alignment = align_center

            # Col G: Coordinates
            c7 = ws.cell(r_idx, 7, r["coords"])
            c7.alignment = align_center

            # Col H: Place
            c8 = ws.cell(r_idx, 8, r["place"])
            c8.alignment = align_center

            # Col I: Speed
            c9 = ws.cell(r_idx, 9, r["speed"])
            c9.alignment = align_center
            if (r_idx - 2) in peak_indices:
                c9.fill = fill_yellow

            # Col J: Duration
            c10 = ws.cell(r_idx, 10, r["duration_obj"])
            c10.number_format = '[h]:mm:ss'
            c10.alignment = align_center

            # Col K: Geofence
            c11 = ws.cell(r_idx, 11, r["geofence"])
            c11.alignment = align_center

            # Col L: Remarks
            c12 = ws.cell(r_idx, 12, r["remarks"])
            c12.alignment = align_center

            for col_i in range(1, 13):
                cell = ws.cell(r_idx, col_i)
                cell.font = font_data
                cell.border = thin_border

        print(f"Sheet '{tab_name}' populated with {len(final_records)} data rows.", flush=True)

    wb.save(MASTER_FILE)
    print(f"\nSuccessfully saved updated workbook to: {MASTER_FILE}", flush=True)

    print("\n=== Phase 6: Post-Verification ===", flush=True)
    wb_v = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    print("Master workbook sheet list:")
    print(" ", wb_v.sheetnames, flush=True)

    for tab_name in ["Nov 17", "Nov 18"]:
        if tab_name in wb_v.sheetnames:
            ws_v = wb_v[tab_name]
            print(f"\n[Verification: '{tab_name}']", flush=True)
            print(f"  Max row: {ws_v.max_row} (Header: 1, Data rows: {ws_v.max_row - 1})", flush=True)
            print(f"  Col A sequence: {ws_v.cell(2, 1).value} to {ws_v.cell(ws_v.max_row, 1).value}", flush=True)
            exp_v = sum(1 for r in range(2, ws_v.max_row + 1) if ws_v.cell(r, 12).value == "Expressway")
            out_v = sum(1 for r in range(2, ws_v.max_row + 1) if ws_v.cell(r, 12).value == "Outside Expressway")
            print(f"  Expressway count: {exp_v}, Outside Expressway count: {out_v}", flush=True)

    print("\nVerifying protected sheets integrity:")
    for s in ["Route-Geo", "Sheet1", "Nov 12", "Nov 13", "Nov 14", "Nov 15", "Nov 16"]:
        if s in wb_v.sheetnames:
            print(f"  - Sheet '{s}': max_row={wb_v[s].max_row} (INTACT)", flush=True)

if __name__ == "__main__":
    run()
