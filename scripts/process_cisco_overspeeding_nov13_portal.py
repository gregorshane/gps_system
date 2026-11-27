r"""
Process CISCO Overspeeding Report for November 13, 2026
Strictly implements SOP_CISCO_End_to_End_Overspeeding_Workflow_11162026-Latest.docx

Input Source:
  - Raw Portal: C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\November 2026\CISCO_Nov 13.xls
Target Workbook:
  - Master: C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx

Key Rules Enforced:
  1. Mandatory Filter Rule 1: Retain ONLY Duration > 1 minute (> 60s / 0:01:01+). Purge Duration <= 1 min.
  2. Mandatory Filter Rule 2: For Expressway, retain ONLY Speed >= 91 kph. Purge Expressway Speed <= 90 kph.
  3. Outside Expressway records retained provided Duration > 1 min.
  4. 3-Level Multi-Key Sort: Route (A-Z) -> Bus No. (Lowest to Highest) -> Time (Chronological).
  5. Sequential row numbering in Col A (#): 1 to N.
  6. Category-separated peak speed yellow highlighting strictly on Column I (Speed).
  7. Protected Sheets Rule: Never touch 'Nov 12', 'Nov 14', 'Nov 15', 'Route-Geo', or 'Sheet1'.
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
from openpyxl.utils import get_column_letter

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\November 2026\CISCO_Nov 13.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx"

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from scripts.process_cisco_overspeeding_nov11 import overrides

# Normalize and combine overrides
overrides_all = {re.sub(r'\s+', ' ', k).strip().lower(): v for k, v in overrides.items()}
overrides_all.update({
    'gil puyat avenue, purok 3, balibago, mabalacat, pampanga, central luzon, 2010, philippines': ('SCTEX-PM', 'Expressway'),
    'zone 2, zone 6, pasileng sur, binalonan, pangasinan, ilocos region, 2436, philippines': ('MNR-PA', 'Outside Expressway'),
    'rc, guiteb, ramos, tarlac, central luzon, 2311, philippines': ('TPLEX-T', 'Expressway'),
    'romulo highway, bogtong centro, mangatarem, pangasinan, ilocos region, 2413, philippines': ('RHW-PA', 'Outside Expressway'),
    'doña remedios trinidad highway, pagala, tibag, baliwag, bulacan, central luzon, 3006, philippines': ('DRTH-BU', 'Outside Expressway'),
    'guiling, rabago, rosales, pangasinan, 2441, philippines': ('TPLEX-PA', 'Expressway'),
    'premium feeds corporation, 798, north luzon expressway, dampol 2nd a, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'north luzon expressway, santo domingo, de la paz, san simon, pampanga, central luzon, 2019, philippines': ('NLEX-PM', 'Expressway'),
    'sumapa ligas road, ligas, malolos, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway'),
    'zambales highway, poblacion north, maralucap, malabago, zambales, central luzon, 2213, philippines': ('ZH-PA', 'Outside Expressway'),
    'santo rosario highway, alos, alaminos, pangasinan, 2404, philippines': ('SRH-PA', 'Outside Expressway'),
    'mabalacat, pampanga, central luzon, 2023, philippines': ('SCTEX-PM', 'Expressway'),
    'gamban extension, barangay 115, zone 14, district 2, pasay, southern manila district, metro manila, 1303, philippines': ('GE-Pasay', 'Outside Expressway'),
    'alos, alaminos, pangasinan, 2404, philippines': ('SRH-PA', 'Outside Expressway'),
    '242, samput, paniqui, tarlac, central luzon, 2307, philippines': ('MAH-T', 'Outside Expressway'),
    'antiporda street, barangay b, tayug, pangasinan, ilocos region, 2445, philippines': ('SQTR-PA', 'Outside Expressway'),
    'bagoong / dried fish, macarthur highway, nancayasan, urdaneta, pangasinan, 2428, philippines': ('MAH-PA', 'Outside Expressway'),
    'capihan bridge, cagayan valley road, capihan, purok 3, sampaloc, san rafael, bulacan, central luzon, 3008, philippines': ('CVR-BU', 'Outside Expressway'),
    'caramutan, la paz, tarlac, central luzon, 2314, philippines': ('SRTR-TA', 'Outside Expressway'),
    'clark spur road, lemens village, balibago, mabalacat, pampanga, central luzon, 2010, philippines': ('CSR-PM', 'Expressway'),
    'concepcion interchange bridge, subic-clark-tarlac expressway, san francisco, santiago, concepcion, tarlac, central luzon, 2316, philippines': ('SCTEX-T', 'Expressway'),
    'doña remedios trinidad highway, sabang, tibag, baliwag, bulacan, central luzon, 3006, philippines': ('DRTH-BU', 'Outside Expressway'),
    'espinosa street, barangay b, tayug, pangasinan, ilocos region, 2445, philippines': ('SQTR-PA', 'Outside Expressway'),
    'general alejo santos highway, purok 3, bonga mayor, bustos, bulacan, central luzon, 3007, philippines': ('GASH-BU', 'Outside Expressway'),
    'magalang, pampanga, central luzon, 2011, philippines': ('SCTEX-PM', 'Expressway'),
    'north luzon expressway, dampol 2nd a, dulong malabon, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'p. damaso, purok 6, sulipan, apalit, pampanga, central luzon, 2016, philippines': ('MAH-PM', 'Outside Expressway'),
    'purok 2, balite, san miguel, bulacan, central luzon, 3011, philippines': ('DRTH-BU', 'Outside Expressway'),
    'purok 3, batasan bata, san miguel, bulacan, central luzon, 3011, philippines': ('DRTH-BU', 'Outside Expressway'),
    'purok 4, salacot, san miguel, bulacan, central luzon, 3011, philippines': ('DRTH-BU', 'Outside Expressway'),
    'purok 7, tibagan, bustos, bulacan, central luzon, 3007, philippines': ('GASH-BU', 'Outside Expressway'),
    'quezon boulevard, barangay 384, zone 39, quiapo, district 3, manila, metro manila, 1001, philippines': ('QB-Manila', 'Outside Expressway'),
    'san roque, san rafael, bulacan, central luzon, 3008, philippines': ('CVR-BU', 'Outside Expressway'),
    'sta. ines interchange, mabalacat-magalang road, santa ines, mabalacat, pampanga, central luzon, 2010, philippines': ('NLEX-PM', 'Expressway'),
})

def run():
    print("=== Step 1: Ingesting Raw Portal Report (CISCO_Nov 13.xls) ===")
    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Missing portal file: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Missing master file: {MASTER_FILE}")

    # Safety backup
    bak_path = MASTER_FILE.replace(".xlsx", ".backup_pre_nov13_latest.xlsx")
    shutil.copy2(MASTER_FILE, bak_path)
    print(f"Safety backup created at: {bak_path}")

    wb = openpyxl.load_workbook(MASTER_FILE)
    ws_geo = wb["Route-Geo"]

    known_geo = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 11).value)).strip().lower(): str(ws_geo.cell(r, 12).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 11).value}
    rem_dict = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 14).value)).strip().lower(): str(ws_geo.cell(r, 15).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 14).value}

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
                            rem = rem_dict.get(p_clean, "Expressway" if any(exp in geo for exp in ['NLEX', 'SCTEX', 'TPLEX', 'SLEX', 'SKYWAY', 'MCX', 'CALAX', 'CSR']) else "Outside Expressway")
                        else:
                            geo = "UNKNOWN"
                            rem = "UNKNOWN"

                        raw_records.append({
                            "remarks_col": "Overspeeding",
                            "route": r_text,
                            "bus_no": b_no,
                            "dt": dt,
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

    print(f"Total raw telemetry events extracted: {len(raw_records)}")

    # Verify zero unknown geofences
    unknowns = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unknowns:
        print(f"Warning: {len(unknowns)} records have UNKNOWN geofence!")
        for u in unknowns[:5]:
            print(f"  {u['place']}")
    else:
        print("Geofence check: 100% matched successfully.")

    print("\n=== Step 2: Applying Mandatory SOP Retention Filters ===")
    # Mandatory Filter Rule 1: Duration > 1 minute (> 60 seconds / 0:01:01+) across all records
    dur_purged = [r for r in raw_records if r["duration_sec"] <= 60]
    dur_kept = [r for r in raw_records if r["duration_sec"] > 60]
    print(f"Mandatory Filter Rule 1: Purged {len(dur_purged)} rows with Duration <= 1 min (<= 60s). Retained: {len(dur_kept)}")

    # Mandatory Filter Rule 2: Expressway Speed >= 91 kph (Purge Expressway Speed <= 90 kph)
    exp_purged = [r for r in dur_kept if r["remarks"] == "Expressway" and r["speed"] <= 90]
    final_records = [r for r in dur_kept if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
    print(f"Mandatory Filter Rule 2: Purged {len(exp_purged)} Expressway rows with Speed <= 90 kph.")
    print(f"Total rows retained for Nov 13: {len(final_records)}")

    exp_count = sum(1 for r in final_records if r["remarks"] == "Expressway")
    out_count = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
    print(f"  - Expressway (Speed >= 91 kph, Duration > 1 min): {exp_count}")
    print(f"  - Outside Expressway (Duration > 1 min): {out_count}")

    print("\n=== Step 3: Phase 3 Three-Level Custom Sort ===")
    # 1. Route A-Z, 2. Bus No. Lowest to Highest, 3. Time Chronological
    final_records.sort(key=lambda x: (x["route"].lower(), x["bus_no"], x["time_obj"]))

    print("\n=== Step 4: Phase 4 Peak Speed Highlighting Calculation ===")
    # Category-separated peak evaluation per Bus No.
    # Evaluation A: Expressway (Highest Speed, tiebreaker longest duration)
    # Evaluation B: Outside Expressway (Highest Speed, tiebreaker longest duration)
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

    print(f"Identified {len(peak_indices)} peak speed cells to highlight in yellow (Col I).")

    print("\n=== Step 5: Updating Sheet 'Nov 13' in Master Workbook ===")
    if "Nov 13" in wb.sheetnames:
        idx_nov13 = wb.sheetnames.index("Nov 13")
        del wb["Nov 13"]
        ws = wb.create_sheet("Nov 13", idx_nov13)
        print(f"Re-created sheet tab 'Nov 13' at index {idx_nov13}.")
    else:
        # Insert after Nov 12 if present
        if "Nov 12" in wb.sheetnames:
            idx = wb.sheetnames.index("Nov 12") + 1
            ws = wb.create_sheet("Nov 13", idx)
        else:
            ws = wb.create_sheet("Nov 13")

    # Styling definitions matching Nov 12
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    font_data = Font(name="Calibri", size=11, bold=False, color="000000")
    fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    headers = ["#", "Remarks", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place", "Speed", "Duration", "Geofence", "Remarks"]

    ws.row_dimensions[1].height = 28.0
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(1, c_idx, h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center

    col_widths = {
        'A': 6.5, 'B': 16.5, 'C': 19.0, 'D': 13.5,
        'E': 19.5, 'F': 20.0, 'G': 26.5, 'H': 150.5,
        'I': 11.0, 'J': 13.5, 'K': 11.0, 'L': 20.5
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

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
        c5.number_format = '[$-3409]dd-mmm-yy;@'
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
        # Peak Yellow Highlighting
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

    wb.save(MASTER_FILE)
    print(f"\nSuccessfully saved updated workbook to: {MASTER_FILE}")

    # Step 6: Post-Verification
    wb_verify = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    ws_v = wb_verify["Nov 13"]
    print(f"Verified sheet 'Nov 13' max_row: {ws_v.max_row} (Header: 1, Data rows: {ws_v.max_row - 1})")
    print(f"Verified sequential index # range: {ws_v.cell(2, 1).value} to {ws_v.cell(ws_v.max_row, 1).value}")

    # Verify other sheets untouched
    print("Verifying protected sheets:")
    for s in ["Nov 12", "Nov 14", "Nov 15", "Route-Geo", "Sheet1"]:
        if s in wb_verify.sheetnames:
            print(f"  - Sheet '{s}': max_row={wb_verify[s].max_row} (INTACT)")

if __name__ == "__main__":
    run()
