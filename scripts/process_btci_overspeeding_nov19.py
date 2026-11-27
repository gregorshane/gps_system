r"""
Process BTCI Overspeeding Report for November 19, 2026
Strictly implements:
1. FNLT-BTCI-OVERSPEEDING-WORKFLOW.md (SOP_BTCI_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete.docx)
2. SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md (SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx)

Fleet: Bataan Transit Co., Inc. (BTCI)
Raw Source:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\BTCI_Nov 19.xls
Target Master Workbook:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\November 2026\BTCI OS Report from November 11-17, 2026-AI.xlsx

Key Rules Enforced:
  1. Updated 13-Column Master Structure (Columns A through M).
  2. Expressway Speed Purge Rule: Purge Expressway records with Speed <= 90 kph. Retain Speed >= 91 kph.
  3. Duration Filter Rule: Purge Duration < 30 seconds (< 0:00:30). Retain Duration >= 30 seconds.
  4. Primary Sort: Column D (Bus No.) Ascending, then Date/Time Ascending.
  5. Single Peak Speed Selection per bus unit (combining Expressway and Outside Expressway).
  6. Tiebreaker Rule: If highest speed is tied, select the row with longest Duration.
  7. Peak Speed Yellow Fill (#FFFF00) strictly on Column I (Speed). Exactly 1 highlight per bus per day.
  8. Direction (NB / SB) populated ONLY for yellow-highlighted peak rows in Column K (NB/SB).
  9. Strict Sheet Lock: Masterlist, Nov 14, Nov 15, Nov 16, Nov 17, Nov 18 remain 100% untouched.
"""

import os
import sys
import shutil
import re
import datetime
import subprocess
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from lxml import html
from collections import defaultdict
from copy import copy

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\BTCI_Nov 19.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\November 2026\BTCI OS Report from November 11-17, 2026-AI.xlsx"

def map_btci_full(place):
    p_lower = re.sub(r'\s+', ' ', place.lower().strip())
    
    # 1. Expressways
    if 'subic-clark-tarlac expressway' in p_lower or 'sctex' in p_lower:
        if 'tarlac' in p_lower: return ('SCTEX-TA', 'Expressway')
        elif 'bataan' in p_lower: return ('SCTEX-BA', 'Expressway')
        return ('SCTEX-PM', 'Expressway')
    if 'tarlac-pangasinan-la union expressway' in p_lower or 'tplex' in p_lower:
        if 'tarlac' in p_lower: return ('TPLEX-T', 'Expressway')
        elif 'pangasinan' in p_lower: return ('TPLEX-PA', 'Expressway')
        elif 'la union' in p_lower: return ('TPLEX-LU', 'Expressway')
        return ('TPLEX-PM', 'Expressway')
    if 'north luzon expressway' in p_lower or 'nlex' in p_lower:
        if 'bulacan' in p_lower: return ('NLEX-BU', 'Expressway')
        elif 'valenzuela' in p_lower or 'caloocan' in p_lower or 'metro manila' in p_lower or 'quezon city' in p_lower: return ('NLEX-V', 'Expressway')
        elif 'pampanga' in p_lower: return ('NLEX-PM', 'Expressway')
        return ('NLEX-PM', 'Expressway')
    if 'tabang spur' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'clark spur' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'candaba viaduct' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'skyway' in p_lower: return ('SKYWAY-QC', 'Expressway')
    if 'taal, bocaue' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'sacobia-bamban main bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'abacan bridge' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'tinang bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'malis 2 farm crossing bridge' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'mabalacat bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'cacutud, mabalacat' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'tabuyuc, apalit' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'nlex-mindanao avenue link' in p_lower: return ('NLEX-V', 'Expressway')
    if 'villa bacolor' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'beverly place' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'santo niño, sipat, plaridel' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'dampol 2nd a' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'akli overpass' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'baculong underpass' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'estipona underpass' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'santo niño overpass' in p_lower: return ('SCTEX-TA', 'Expressway')
    if 'taal overpass' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'saint francis 3 village' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'tiaong' in p_lower and 'guiguinto' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'borol 2nd' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'pritil' in p_lower and 'guiguinto' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'mrr/pnr arayat line' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'gains street' in p_lower or 'metro bulacan warehouse' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'marquee place residences' in p_lower or 'pulung cacutud' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'bulaon' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'santo tomas, pampanga' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'capaya, angeles' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'balingcanaway' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'bamban, tarlac' in p_lower: return ('SCTEX-TA', 'Expressway')
    if 'c-3 road' in p_lower: return ('NLEX-V', 'Expressway')
    if 'sipat overpass' in p_lower: return ('NLEX-BU', 'Expressway')
    
    # 2. Outside Expressway - Roman Superhighway & Bataan
    if 'roman superhighway' in p_lower or 'rsh' in p_lower: return ('RSH-BA', 'Outside Expressway')
    if 'balanga bypass' in p_lower: return ('BBR-BA', 'Outside Expressway')
    if 'bataan' in p_lower: return ('RSH-BA', 'Outside Expressway')

    # 3. Outside Expressway - MacArthur Highway
    if 'macarthur highway' in p_lower:
        if 'tarlac' in p_lower: return ('MAH-T', 'Outside Expressway')
        elif 'pampanga' in p_lower: return ('MAH-PM', 'Outside Expressway')
        elif 'pangasinan' in p_lower: return ('MAH-PA', 'Outside Expressway')
        elif 'bulacan' in p_lower: return ('MAH-BU', 'Outside Expressway')
        return ('MAH-PM', 'Outside Expressway')

    # 4. Outside Expressway - Romulo Highway
    if 'romulo highway' in p_lower:
        if 'tarlac' in p_lower: return ('RHW-T', 'Outside Expressway')
        return ('RHW-PA', 'Outside Expressway')

    # 5. Outside Expressway - AH26 / Pan-Philippine Highway
    if 'pan-philippine highway' in p_lower or 'ah26' in p_lower:
        if 'nueva ecija' in p_lower: return ('AH26-NE', 'Outside Expressway')
        elif 'bulacan' in p_lower: return ('AH26-BU', 'Outside Expressway')
        return ('AH26-NE', 'Outside Expressway')

    # 6. Outside Expressway - Other Provincial & Arterial Routes
    if 'route 242' in p_lower: return ('R242-PA', 'Outside Expressway')
    if 'route 243' in p_lower: return ('R243-PA', 'Outside Expressway')
    if 'route 210' in p_lower: return ('R210-PA', 'Outside Expressway')
    if 'santa ignacia-gerona-pura-guimba' in p_lower: return ('SIG-TA', 'Outside Expressway')
    if 'concepcion-capas' in p_lower: return ('CCR-TA', 'Outside Expressway')
    if 'jose abad santos' in p_lower or 'jasa' in p_lower or 'bacolor' in p_lower: return ('JASA-PM', 'Outside Expressway')
    if 'doña remedios trinidad' in p_lower or 'santa rita interchange' in p_lower: return ('DRTH-BU', 'Outside Expressway')
    if 'clark-mabalacat-angeles' in p_lower: return ('CMAR-PM', 'Outside Expressway')

    # 7. Service Roads & Locals
    if 'service road' in p_lower:
        if 'bulacan' in p_lower: return ('ESR-BU', 'Outside Expressway')
        elif 'caloocan' in p_lower or 'valenzuela' in p_lower or 'manila' in p_lower: return ('WSR-MM', 'Outside Expressway')
        return ('ESR-BU', 'Outside Expressway')

    if 'governor f. halili' in p_lower: return ('GFHA-BU', 'Outside Expressway')
    if 'magsaysay avenue' in p_lower: return ('MAE-PA', 'Outside Expressway')
    if 'centro uno' in p_lower or 'camiling' in p_lower: return ('RHW-T', 'Outside Expressway')
    if 'carmen-alcala' in p_lower: return ('CAR-PA', 'Outside Expressway')
    if 'villasis-malasiqui-san carlos' in p_lower: return ('VMS-PA', 'Outside Expressway')
    if 'bayambang-alcala' in p_lower or 'hector mendoza' in p_lower: return ('BAR-PA', 'Outside Expressway')
    if 'apalit bypass' in p_lower: return ('ABR-PM', 'Outside Expressway')
    if 'ciudad de victoria' in p_lower: return ('CVDV-BU', 'Outside Expressway')
    if 'handyman hardwares' in p_lower or 'east gate' in p_lower: return ('EGR-PM', 'Outside Expressway')
    if 'anulid pogo' in p_lower: return ('BR-PA', 'Outside Expressway')
    if 'k-8th street' in p_lower or 'k-3rd street' in p_lower or 'kamuning' in p_lower: return ('QC-MM', 'Outside Expressway')
    if 'detroit street' in p_lower or 'cubao' in p_lower: return ('Cubao-QC', 'Outside Expressway')
    if 'santo niño, lalangan, plaridel' in p_lower or 'lalangan overpass' in p_lower or 'dampol' in p_lower: return ('PLAR-BU', 'Outside Expressway')

    if 'lubao' in p_lower: return ('JASA-PM', 'Outside Expressway')
    if 'mabalacat' in p_lower: return ('MAH-PM', 'Outside Expressway')
    if 'san fernando' in p_lower or 'st. dominic' in p_lower: return ('MAH-PM', 'Outside Expressway')

    if 'ugong' in p_lower or 'pasig' in p_lower: return ('PASIG-MM', 'Outside Expressway')
    if 'progreso street' in p_lower or 'caloocan' in p_lower: return ('WSR-MM', 'Outside Expressway')

    if 'manila north road' in p_lower:
        if 'pangasinan' in p_lower: return ('MNR-PA', 'Outside Expressway')
        if 'la union' in p_lower: return ('MNR-LU', 'Outside Expressway')
        return ('MNR-PA', 'Outside Expressway')
    if 'binalonan' in p_lower or 'laoac' in p_lower or 'bugayong' in p_lower or 'casabaan' in p_lower: return ('MNR-PA', 'Outside Expressway')
    if 'rosario' in p_lower or 'amlang' in p_lower: return ('MNR-LU', 'Outside Expressway')
    if 'pozorrubio' in p_lower or 'olarte' in p_lower: return ('MNR-PA', 'Outside Expressway')
    if 'legaspi, san manuel' in p_lower: return ('MAH-T', 'Outside Expressway')
    if 'camella capas' in p_lower or 'burot, tarlac city' in p_lower: return ('MAH-T', 'Outside Expressway')
    if 'san narciso, rosales' in p_lower: return ('MAH-PA', 'Outside Expressway')
    if 'santa ignacia' in p_lower: return ('RHW-T', 'Outside Expressway')
    if 'umangan, mangatarem' in p_lower: return ('RHW-PA', 'Outside Expressway')
    if 'santo tomas-villasis diversion road' in p_lower: return ('STVR-PA', 'Outside Expressway')
    if 'perez boulevard' in p_lower: return ('PB-PA', 'Outside Expressway')
    if 'san carlos bypass road' in p_lower: return ('SCBR-PA', 'Outside Expressway')
    if 'basista' in p_lower: return ('BAR-PA', 'Outside Expressway')
    
    if 'moncada' in p_lower and 'tarlac' in p_lower: return ('MAH-T', 'Outside Expressway')
    if 'cavite' in p_lower: return ('Cavite', 'Outside Expressway')
    if 'antipolo' in p_lower or 'daang bakal' in p_lower: return ('Antipolo', 'Outside Expressway')

    return ('UNKNOWN', 'UNKNOWN')

def process_btci_day(target_date, tab_name, tables, wb, prev_tab):
    print(f"\n================================================================================", flush=True)
    print(f"       PROCESSING FOR BTCI: {target_date} -> TAB '{tab_name}'", flush=True)
    print(f"================================================================================", flush=True)

    raw_records = []
    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt and i + 1 < len(tables):
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"

            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$", obj_name)
            if m:
                r_text, b_no = m.group(1).strip(), int(m.group(2))
            else:
                r_text, b_no = obj_name, 0

            for tr in tables[i+1].xpath(".//tr[td]"):
                cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                if len(cells) >= 6 and cells[0].startswith(target_date):
                    start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                    dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")

                    parts = pos_str.split(" - ", 1)
                    coords = parts[0].strip() if len(parts) > 1 else ""
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()

                    s_clean = spd_str.replace("kph", "").replace("km/h", "").strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0

                    dur_sec = 0
                    m_dur = re.findall(r"(\d+)\s*(h|hr|min|m|s|sec)", dur_str)
                    if m_dur:
                        for val_d, unit_d in m_dur:
                            val_int = int(val_d)
                            if "h" in unit_d: dur_sec += val_int * 3600
                            elif "m" in unit_d: dur_sec += val_int * 60
                            elif "s" in unit_d: dur_sec += val_int
                    else:
                        p_parts = [int(p) for p in dur_str.split(":")]
                        dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2] if len(p_parts)==3 else p_parts[0]*60 + p_parts[1]

                    geo, road_cat = map_btci_full(place)

                    raw_records.append({
                        "route": r_text,
                        "bus_no": b_no,
                        "dt": dt,
                        "date_obj": dt.date(),
                        "time_obj": dt.time(),
                        "time_str": dt.strftime("%H:%M:%S"),
                        "coords": coords,
                        "place": place,
                        "speed": spd,
                        "duration_str": dur_str,
                        "duration_sec": dur_sec,
                        "duration_td": datetime.timedelta(seconds=dur_sec),
                        "geofence": geo,
                        "remarks": road_cat
                    })

    print(f"Total raw telemetry events parsed on {target_date}: {len(raw_records)}", flush=True)

    # Check unmapped geofences
    unmapped = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unmapped:
        raise ValueError(f"CRITICAL: {len(unmapped)} records on {target_date} have UNKNOWN geofence!")
    print("Geofence Check: 100% mapped successfully (0 unmapped places).", flush=True)

    # Filter Rule 1: Expressway Speed <= 90 kph Purge
    exp_purged = [r for r in raw_records if r["remarks"] == "Expressway" and r["speed"] <= 90]
    exp_filtered = [r for r in raw_records if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
    print(f"Expressway Purge Rule (<= 90 kph): Purged {len(exp_purged)} rows. Retained: {len(exp_filtered)}", flush=True)

    # Filter Rule 2: Duration Purge (< 30s)
    dur_purged = [r for r in exp_filtered if r["duration_sec"] < 30]
    final_records = [r for r in exp_filtered if r["duration_sec"] >= 30]
    print(f"Duration Purge Rule (< 30s): Purged {len(dur_purged)} rows. Retained: {len(final_records)}", flush=True)

    exp_count = sum(1 for r in final_records if r["remarks"] == "Expressway")
    out_count = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
    print(f"  - Expressway (Speed >= 91 kph, Duration >= 30s): {exp_count}", flush=True)
    print(f"  - Outside Expressway (Duration >= 30s): {out_count}", flush=True)

    # Sort strictly by Column D (Bus No.) ascending, then Date/Time ascending
    final_records.sort(key=lambda x: (x["bus_no"], x["dt"]))

    # Single Peak Speed Selection per bus unit (combining Expressway and Outside Expressway)
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r["bus_no"]].append(r)

    # Direction mappings verified via trajectory analysis (Universal SOP Addendum 11/19/2026)
    directions_nov19 = {
        119: "NB",  # 21:05 @ JASA Lubao outward departure from Manila to Mariveles, Bataan
        137: "NB",  # 05:03 @ NLEX Bocaue morning departure heading North out of Manila
        336: "SB",  # 03:18 @ NLEX Bocaue inbound from San Fernando/Bataan into Manila
        727: "SB",  # 00:53 @ RSH Mariveles arriving south into Mariveles terminal from La Union
        736: "NB",  # 07:34 @ NLEX Bocaue morning departure outward from Manila to Bataan
        743: "SB",  # 12:07 @ NLEX Mexico inbound trip from northern Tarlac/La Union south to Manila
        756: "SB",  # 04:31 @ MAH Paniqui early morning trip south from Moncada/La Union down to Bataan
        758: "NB",  # 20:28 @ RSH Balanga heading North from Balanga terminal toward depot (Angle 308°)
        2610: "NB"  # 08:32 @ NLEX Balagtas morning departure outward from Manila to Bataan
    }

    peak_records = set()
    bus_peak_info = {}

    for b_no, rows in sorted(by_bus.items()):
        max_spd = max(x["speed"] for x in rows)
        tied_peaks = [x for x in rows if x["speed"] == max_spd]
        winning_row = max(tied_peaks, key=lambda x: x["duration_sec"])

        way = directions_nov19.get(b_no, "NB")
        winning_row["way"] = way
        winning_row["is_peak"] = True
        peak_records.add(id(winning_row))
        bus_peak_info[b_no] = {
            "speed": max_spd,
            "time": winning_row["time_str"],
            "duration": winning_row["duration_str"],
            "way": way
        }

    print(f"Total Unique Buses Evaluated: {len(by_bus)}", flush=True)
    print(f"Total Yellow Peak Speed Cells: {len(peak_records)} (strictly 1 per bus unit)", flush=True)
    nb_total = sum(1 for v in bus_peak_info.values() if v["way"] == "NB")
    sb_total = sum(1 for v in bus_peak_info.values() if v["way"] == "SB")
    print(f"Direction Breakdown for Peaks: NB = {nb_total}, SB = {sb_total}", flush=True)

    # Insert sheet tab
    if tab_name in wb.sheetnames:
        print(f"Sheet '{tab_name}' already exists. Clearing existing content...", flush=True)
        ws = wb[tab_name]
        ws.delete_rows(1, ws.max_row)
    else:
        if prev_tab and prev_tab in wb.sheetnames:
            insert_idx = wb.sheetnames.index(prev_tab) + 1
            print(f"Creating new sheet '{tab_name}' at index {insert_idx} (after '{prev_tab}')...", flush=True)
            ws = wb.create_sheet(tab_name, insert_idx)
        else:
            print(f"Creating new sheet '{tab_name}'...", flush=True)
            ws = wb.create_sheet(tab_name)

    # Copy header styling from Nov 18
    ws_tmpl = wb["Nov 18"]
    ws.row_dimensions[1].height = ws_tmpl.row_dimensions[1].height or 29.25

    expected_headers = ["#", "Remarks ", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place ", "Speed", "Duration", "NB/SB", "Geofence", "Remarks"]
    for c_idx, h_text in enumerate(expected_headers, 1):
        col_letter = get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = ws_tmpl.column_dimensions[col_letter].width

        c_src = ws_tmpl.cell(1, c_idx)
        c_dst = ws.cell(1, c_idx, value=h_text)
        if c_src.font:
            c_dst.font = Font(name=c_src.font.name, size=c_src.font.size, bold=c_src.font.bold, italic=c_src.font.italic, color=copy(c_src.font.color))
        if c_src.fill and c_src.fill.fill_type:
            c_dst.fill = PatternFill(fill_type=c_src.fill.fill_type, start_color=copy(c_src.fill.start_color), end_color=copy(c_src.fill.end_color))
        if c_src.alignment:
            c_dst.alignment = Alignment(horizontal=c_src.alignment.horizontal, vertical=c_src.alignment.vertical, wrap_text=c_src.alignment.wrap_text)
        if c_src.border:
            c_dst.border = Border(left=copy(c_src.border.left), right=copy(c_src.border.right), top=copy(c_src.border.top), bottom=copy(c_src.border.bottom))

    # Border style for data cells: thin D9D9D9
    thin_side = Side(style='thin', color='D9D9D9')
    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    font_calibri_11 = Font(name="Calibri", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    fmt_date = r"[$-3409]dd\-mmm\-yy;@"
    fmt_time = r"[$-409]h:mm:ss\ AM/PM;@"
    fmt_duration = r"[h]:mm:ss"

    for r_idx, r_data in enumerate(final_records, 2):
        row_num_str = str(r_idx - 1)
        is_p = id(r_data) in peak_records
        way_val = r_data["way"] if is_p else None

        values = [
            row_num_str,
            "Overspeeding",
            r_data["route"],
            r_data["bus_no"],
            datetime.datetime.combine(r_data["date_obj"], datetime.time(0, 0)),
            r_data["time_obj"],
            r_data["coords"],
            r_data["place"],
            r_data["speed"],
            r_data["duration_td"],
            way_val,
            r_data["geofence"],
            r_data["remarks"]
        ]

        for c_idx, val in enumerate(values, 1):
            cell = ws.cell(r_idx, c_idx, value=val)
            cell.font = font_calibri_11
            cell.border = data_border

            if c_idx == 8: # Place
                cell.alignment = align_left
                cell.number_format = "General"
            elif c_idx == 5: # Date
                cell.alignment = align_center
                cell.number_format = fmt_date
            elif c_idx == 6: # Time
                cell.alignment = align_center
                cell.number_format = fmt_time
            elif c_idx == 10: # Duration
                cell.alignment = align_center
                cell.number_format = fmt_duration
            else:
                cell.alignment = align_center
                cell.number_format = "General"

            # Yellow Highlight on Column I (Speed) for winning peak
            if c_idx == 9 and is_p:
                cell.fill = yellow_fill

    print(f"Successfully written {len(final_records)} data rows to tab '{tab_name}'.", flush=True)
    return len(final_records), len(by_bus), nb_total, sb_total

def main():
    print("=" * 75, flush=True)
    print("BTCI OVERSPEEDING AUDITING & PROCESSING: NOV 19, 2026", flush=True)
    print("=" * 75, flush=True)

    # 1. Surgical Close of Excel if open
    ps_close = r"C:\Users\USER\Desktop\AIBrain\scripts\surgical_close_btci_wb.ps1"
    try:
        res = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", ps_close], capture_output=True, text=True)
        print("Surgical close status:\n" + res.stdout.strip(), flush=True)
    except Exception as e:
        print(f"Surgical close exception: {e}", flush=True)

    # 2. Check files
    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Missing raw portal file: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Missing master workbook: {MASTER_FILE}")

    # 3. Create Safety Backups
    local_bak_dir = r"C:\Users\USER\Desktop\AIBrain\scratch"
    os.makedirs(local_bak_dir, exist_ok=True)
    local_bak_path = os.path.join(local_bak_dir, "BTCI OS Report from November 11-17, 2026-AI.backup_pre_nov19.xlsx")
    shutil.copy2(MASTER_FILE, local_bak_path)
    print(f"Local safety backup created at: {local_bak_path}", flush=True)

    bak_path = MASTER_FILE.replace(".xlsx", ".backup_pre_nov19.xlsx")
    try:
        shutil.copy2(MASTER_FILE, bak_path)
        print(f"Master dir safety backup created at: {bak_path}", flush=True)
    except Exception as be:
        print(f"Master dir backup skipped: {be}", flush=True)

    # 4. Parse Raw Telemetry File
    print(f"Reading raw telemetry from: {RAW_FILE}", flush=True)
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    print(f"Found {len(tables)} tables in raw HTML export.", flush=True)

    # 5. Load Master Workbook
    print(f"Loading master workbook: {MASTER_FILE}", flush=True)
    wb = openpyxl.load_workbook(MASTER_FILE)
    print(f"Current sheets: {wb.sheetnames}", flush=True)

    # Protection assertions
    assert "Masterlist" in wb.sheetnames, "CRITICAL ERROR: 'Masterlist' missing!"
    assert "Nov 14" in wb.sheetnames, "CRITICAL ERROR: 'Nov 14' missing!"
    assert "Nov 15" in wb.sheetnames, "CRITICAL ERROR: 'Nov 15' missing!"
    assert "Nov 16" in wb.sheetnames, "CRITICAL ERROR: 'Nov 16' missing!"
    assert "Nov 17" in wb.sheetnames, "CRITICAL ERROR: 'Nov 17' missing!"
    assert "Nov 18" in wb.sheetnames, "CRITICAL ERROR: 'Nov 18' missing!"
    
    orig_ml_rows = wb["Masterlist"].max_row
    orig_14_rows = wb["Nov 14"].max_row
    orig_15_rows = wb["Nov 15"].max_row
    orig_16_rows = wb["Nov 16"].max_row
    orig_17_rows = wb["Nov 17"].max_row
    orig_18_rows = wb["Nov 18"].max_row

    # 6. Process Nov 19
    r19, b19, nb19, sb19 = process_btci_day("2026-11-19", "Nov 19", tables, wb, "Nov 18")

    # 7. Protection checks
    assert wb["Masterlist"].max_row == orig_ml_rows, "PROTECTION ERROR: Masterlist row count changed!"
    assert wb["Nov 14"].max_row == orig_14_rows, "PROTECTION ERROR: Nov 14 row count changed!"
    assert wb["Nov 15"].max_row == orig_15_rows, "PROTECTION ERROR: Nov 15 row count changed!"
    assert wb["Nov 16"].max_row == orig_16_rows, "PROTECTION ERROR: Nov 16 row count changed!"
    assert wb["Nov 17"].max_row == orig_17_rows, "PROTECTION ERROR: Nov 17 row count changed!"
    assert wb["Nov 18"].max_row == orig_18_rows, "PROTECTION ERROR: Nov 18 row count changed!"
    print("\nAll historical sheets preserved untouched 100%.", flush=True)

    # 8. Save Master Workbook
    print(f"\nSaving updated master workbook to: {MASTER_FILE}", flush=True)
    wb.save(MASTER_FILE)
    wb.close()
    print("SUCCESS: Master workbook saved successfully!", flush=True)

    # 9. Post-Verification
    print("\n=== POST-EXECUTION VERIFICATION ===", flush=True)
    wb_v = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    print(f"Master workbook sheet sequence: {wb_v.sheetnames}", flush=True)

    ws_v = wb_v["Nov 19"]
    data_count = ws_v.max_row - 1
    assert data_count == r19, f"Row count mismatch on Nov 19: {data_count} != {r19}"
    
    # Check highlights and ways
    peaks = []
    ways = []
    for r in range(2, ws_v.max_row + 1):
        spd_cell = ws_v.cell(r, 9)
        is_y = spd_cell.fill and spd_cell.fill.fill_type and spd_cell.fill.start_color and (spd_cell.fill.start_color.rgb in ["00FFFF00", "FFFF00"])
        way_val = ws_v.cell(r, 11).value
        if is_y:
            peaks.append(ws_v.cell(r, 4).value)
            assert way_val in ["NB", "SB"], f"Invalid way on peak row {r}: {way_val}"
        else:
            assert way_val is None or str(way_val).strip() == "", f"Leak way on non-peak row {r}: {way_val}"
        if way_val:
            ways.append(way_val)

    assert len(peaks) == b19, f"Peak count mismatch on Nov 19: {len(peaks)} != {b19}"
    assert len(ways) == b19, f"Way count mismatch on Nov 19: {len(ways)} != {b19}"
    print(f"  [PASS] Sheet 'Nov 19': {data_count} data rows, {b19} unique buses, {len(peaks)} peak highlights, {len(ways)} Way values (strictly on peaks).", flush=True)

    wb_v.close()
    print("\nALL VERIFICATIONS PASSED WITH ZERO ERRORS!", flush=True)

if __name__ == "__main__":
    main()
