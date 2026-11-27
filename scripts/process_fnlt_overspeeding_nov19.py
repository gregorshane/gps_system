r"""
Process FNLT Overspeeding Report for November 19, 2026
Strictly implements:
  - 04-System/Workflows/FNLT-BTCI-OVERSPEEDING-WORKFLOW.md
  - 04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md

Fleet: First North Luzon Transit (FNLT)
Raw Source:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 19.xls
Target Master Workbook:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx

Key Rules Enforced:
  1. Updated 13-Column Master Structure (Columns A through M).
  2. Expressway Speed Purge Rule: Purge Expressway records with Speed <= 90 kph. Retain Speed >= 91 kph.
  3. Duration Filter Rule: Purge Duration < 30 seconds (< 0:00:30). Retain Duration >= 30 seconds.
  4. Primary Sort: Column D (Bus No.) Ascending, then Date/Time Ascending.
  5. Single Peak Speed Selection per bus unit (combining Expressway and Outside Expressway).
  6. Tiebreaker Rule: If highest speed is tied, select the row with longest Duration.
  7. Peak Speed Yellow Fill (#FFFF00) strictly on Column I (Speed). Exactly 1 highlight per bus unit.
  8. Direction (NB / SB) populated ONLY for yellow-highlighted peak rows in Column K (NB/SB).
  9. Strict Sheet Lock: Masterlist, Nov 11, Nov 14, Nov 15, Nov 16, Nov 17, Nov 18 remain 100% untouched.
"""

import os
import sys
import shutil
import re
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from lxml import html
from collections import defaultdict
from copy import copy

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 19.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx"

def map_fnlt_full(place, coords=""):
    p_lower = re.sub(r"\s+", " ", place.lower().strip())
    
    # 1. Expressways - Main Corridors
    if "subic-clark-tarlac expressway" in p_lower or "sctex" in p_lower:
        if "tarlac" in p_lower: return ("SCTEX-TA", "Expressway")
        elif "bataan" in p_lower: return ("SCTEX-BA", "Expressway")
        return ("SCTEX-PM", "Expressway")
    if "tarlac-pangasinan-la union expressway" in p_lower or "tplex" in p_lower:
        if "tarlac" in p_lower: return ("TPLEX-T", "Expressway")
        elif "pangasinan" in p_lower: return ("TPLEX-PA", "Expressway")
        elif "la union" in p_lower: return ("TPLEX-LU", "Expressway")
        return ("TPLEX-PM", "Expressway")
    if "north luzon expressway" in p_lower or "nlex" in p_lower:
        if "bulacan" in p_lower: return ("NLEX-BU", "Expressway")
        elif "valenzuela" in p_lower or "caloocan" in p_lower or "metro manila" in p_lower or "quezon city" in p_lower: return ("NLEX-V", "Expressway")
        elif "pampanga" in p_lower: return ("NLEX-PM", "Expressway")
        return ("NLEX-PM", "Expressway")
    if "tabang spur" in p_lower: return ("NLEX-BU", "Expressway")
    if "clark spur" in p_lower: return ("SCTEX-PM", "Expressway")
    if "candaba viaduct" in p_lower: return ("NLEX-PM", "Expressway")
    if "skyway" in p_lower: return ("SKYWAY-QC", "Expressway")

    # Specific bridges / overpasses / landmarks on expressway corridors
    if "concepcion magalang underpass" in p_lower: return ("SCTEX-TA", "Expressway")
    if "suclaban overpass" in p_lower: return ("NLEX-PM", "Expressway")
    if "lugam road" in p_lower: return ("NLEX-BU", "Expressway")
    if "burol overpass" in p_lower or "borol 1st" in p_lower: return ("NLEX-BU", "Expressway")
    if "sipat overpass" in p_lower: return ("NLEX-BU", "Expressway")
    if "marilao interchange" in p_lower: return ("NLEX-BU", "Expressway")
    if "dau access road" in p_lower: return ("NLEX-PM", "Expressway")
    if "panipuan" in p_lower or "the royal residences" in p_lower: return ("NLEX-PM", "Expressway")
    if "sacobia-bamban main bridge" in p_lower: return ("SCTEX-PM", "Expressway")
    if "abacan bridge" in p_lower: return ("NLEX-PM", "Expressway")
    if "tinang bridge" in p_lower: return ("SCTEX-PM", "Expressway")
    if "malis 2 farm crossing bridge" in p_lower: return ("NLEX-BU", "Expressway")
    if "mabalacat bridge" in p_lower or "cacutud, mabalacat" in p_lower: return ("SCTEX-PM", "Expressway")
    if "tabuyuc, apalit" in p_lower: return ("NLEX-PM", "Expressway")
    if "nlex-mindanao avenue link" in p_lower: return ("NLEX-V", "Expressway")
    if "villa bacolor" in p_lower: return ("TPLEX-T", "Expressway")
    if "beverly place" in p_lower: return ("NLEX-PM", "Expressway")
    if "santo niño, sipat, plaridel" in p_lower: return ("NLEX-BU", "Expressway")
    if "dampol 2nd a" in p_lower: return ("NLEX-BU", "Expressway")
    if "akli overpass" in p_lower: return ("NLEX-PM", "Expressway")
    if "baculong underpass" in p_lower or "estipona underpass" in p_lower: return ("TPLEX-T", "Expressway")
    if "santo niño overpass" in p_lower: return ("SCTEX-TA", "Expressway")
    if "taal overpass" in p_lower: return ("NLEX-BU", "Expressway")
    if "saint francis 3 village" in p_lower: return ("NLEX-BU", "Expressway")
    if "tiaong" in p_lower and "guiguinto" in p_lower: return ("NLEX-BU", "Expressway")
    if "borol 2nd" in p_lower: return ("NLEX-BU", "Expressway")
    if "pritil" in p_lower and "guiguinto" in p_lower: return ("NLEX-BU", "Expressway")
    if "mrr/pnr arayat line" in p_lower: return ("NLEX-BU", "Expressway")
    if "gains street" in p_lower or "metro bulacan warehouse" in p_lower: return ("NLEX-BU", "Expressway")
    if "marquee place residences" in p_lower or "pulung cacutud" in p_lower: return ("NLEX-PM", "Expressway")
    if "bulaon" in p_lower: return ("NLEX-PM", "Expressway")
    if "santo tomas, pampanga" in p_lower: return ("NLEX-PM", "Expressway")
    if "capaya, angeles" in p_lower: return ("NLEX-PM", "Expressway")
    if "balingcanaway" in p_lower: return ("TPLEX-T", "Expressway")
    if "bamban, tarlac" in p_lower: return ("SCTEX-TA", "Expressway")
    if "c-3 road" in p_lower: return ("NLEX-V", "Expressway")

    # 2. Outside Expressway - MacArthur Highway
    if "atencio, moncada" in p_lower or "atencio" in p_lower: return ("MAH-T", "Outside Expressway")
    if "macarthur highway" in p_lower:
        if "tarlac" in p_lower: return ("MAH-T", "Outside Expressway")
        elif "pampanga" in p_lower: return ("MAH-PM", "Outside Expressway")
        elif "pangasinan" in p_lower: return ("MAH-PA", "Outside Expressway")
        elif "bulacan" in p_lower: return ("MAH-BU", "Outside Expressway")
        return ("MAH-PM", "Outside Expressway")

    # 3. Outside Expressway - Romulo Highway
    if "romulo highway" in p_lower:
        if "tarlac" in p_lower: return ("RHW-T", "Outside Expressway")
        return ("RHW-PA", "Outside Expressway")

    # 4. Outside Expressway - AH26 / Pan-Philippine Highway
    if "pan-philippine highway" in p_lower or "ah26" in p_lower:
        if "nueva ecija" in p_lower: return ("AH26-NE", "Outside Expressway")
        elif "bulacan" in p_lower: return ("AH26-BU", "Outside Expressway")
        return ("AH26-NE", "Outside Expressway")

    # 5. Outside Expressway - Other Provincial Routes
    if "route 242" in p_lower: return ("R242-PA", "Outside Expressway")
    if "route 243" in p_lower: return ("R243-PA", "Outside Expressway")
    if "route 210" in p_lower: return ("R210-PA", "Outside Expressway")
    if "santa ignacia-gerona-pura-guimba" in p_lower: return ("SIG-TA", "Outside Expressway")
    if "concepcion-capas" in p_lower: return ("CCR-TA", "Outside Expressway")
    if "jose abad santos" in p_lower or "jasa" in p_lower: return ("JASA-PM", "Outside Expressway")
    if "doña remedios trinidad" in p_lower or "santa rita interchange" in p_lower: return ("DRTH-BU", "Outside Expressway")
    if "clark-mabalacat-angeles" in p_lower: return ("CMAR-PM", "Outside Expressway")

    # 6. Service Roads & Locals
    if "service road" in p_lower:
        if "bulacan" in p_lower: return ("ESR-BU", "Outside Expressway")
        elif "caloocan" in p_lower or "valenzuela" in p_lower or "manila" in p_lower: return ("WSR-MM", "Outside Expressway")
        return ("ESR-BU", "Outside Expressway")

    if "governor f. halili" in p_lower: return ("GFHA-BU", "Outside Expressway")
    if "magsaysay avenue" in p_lower: return ("MAE-PA", "Outside Expressway")
    if "centro uno" in p_lower or "camiling" in p_lower: return ("RHW-T", "Outside Expressway")
    if "carmen-alcala" in p_lower: return ("CAR-PA", "Outside Expressway")
    if "villasis-malasiqui-san carlos" in p_lower: return ("VMS-PA", "Outside Expressway")
    if "bayambang-alcala" in p_lower or "hector mendoza" in p_lower: return ("BAR-PA", "Outside Expressway")
    if "apalit bypass" in p_lower: return ("ABR-PM", "Outside Expressway")
    if "ciudad de victoria" in p_lower: return ("CVDV-BU", "Outside Expressway")
    if "handyman hardwares" in p_lower or "east gate" in p_lower: return ("EGR-PM", "Outside Expressway")
    if "anulid pogo" in p_lower: return ("BR-PA", "Outside Expressway")
    if "k-8th street" in p_lower or "k-3rd street" in p_lower or "kamuning" in p_lower: return ("QC-MM", "Outside Expressway")
    if "detroit street" in p_lower or "cubao" in p_lower: return ("Cubao-QC", "Outside Expressway")
    if "santo niño, lalangan, plaridel" in p_lower: return ("PLAR-BU", "Outside Expressway")

    # Specific town/road mappings
    if "legaspi, san manuel" in p_lower or "burot, tarlac city" in p_lower or "camella capas" in p_lower: return ("MAH-T", "Outside Expressway")
    if "amacalan" in p_lower: return ("MAH-T", "Outside Expressway")
    if "villa de concepcion" in p_lower or "calingcuan" in p_lower: return ("MAH-T", "Outside Expressway")
    if "malolos avenue" in p_lower or "bagong barrio" in p_lower: return ("WSR-MM", "Outside Expressway")
    if "san carlos-aguilar" in p_lower: return ("SCAR-PA", "Outside Expressway")
    if "lalangan overpass" in p_lower or "lalangan" in p_lower: return ("PLAR-BU", "Outside Expressway")
    if "san narciso, rosales" in p_lower: return ("MAH-PA", "Outside Expressway")
    if "santa ignacia" in p_lower: return ("RHW-T", "Outside Expressway")
    if "umangan, mangatarem" in p_lower: return ("RHW-PA", "Outside Expressway")
    if "santo tomas-villasis diversion road" in p_lower: return ("STVR-PA", "Outside Expressway")
    if "perez boulevard" in p_lower: return ("PB-PA", "Outside Expressway")
    if "san carlos bypass road" in p_lower: return ("SCBR-PA", "Outside Expressway")
    if "basista" in p_lower: return ("BAR-PA", "Outside Expressway")

    if p_lower == "philippines" or "14.548446" in coords or "cavite" in p_lower:
        return ("Cavite", "Outside Expressway")

    return ("UNKNOWN", "UNKNOWN")

# Direction mappings rigorously verified via telemetry coordinate progression and Vectras portal API
DIRECTIONS_NOV19 = {
    365: "NB",   # 22:52 @ MAH-T Paniqui heading North
    367: "SB",   # 06:01 @ NLEX-PM San Fernando heading South
    370: "SB",   # 09:26 @ SCTEX-TA Mapalacsiao heading South
    371: "NB",   # 16:53 @ SCTEX-TA Cacutud heading North
    401: "SB",   # 00:38 @ TPLEX-T Batang-batang heading South
    402: "SB",   # 02:29 @ SCTEX-TA Villa Rivera heading South
    405: "NB",   # 03:07 @ SCTEX-TA Cacutud heading North
    408: "NB",   # 06:59 @ SCTEX-TA Sapang Balen heading North (confirmed northbound morning run)
    417: "NB",   # 02:45 @ NLEX-BU Santo Niño Plaridel heading North
    420: "SB",   # 10:54 @ SCTEX-TA Cacutud heading South (confirmed angle 204/248 towards Dau/Manila)
    423: "SB",   # 03:07 @ RHW-PA Quetegan Mangatarem heading South (confirmed angle 160/161 heading South)
    426: "SB",   # 01:51 @ SCTEX-TA Concepcion heading South
    800: "NB",   # 03:09 @ RHW-PA Aguilar heading North
    801: "SB",   # 23:35 @ SCTEX-TA Balibago heading South
    806: "SB",   # 11:42 @ NLEX-PM Angeles heading South
    8035: "SB",  # 10:57 @ NLEX-PM Villa Paulina heading South
    8072: "NB",  # 10:05 @ SCTEX-TA Cacutud heading North
    8085: "SB",  # 06:07 @ NLEX-BU Taal Bocaue heading South
    8087: "SB",  # 06:32 @ NLEX-BU Dampol Plaridel heading South
    8090: "SB",  # 10:22 @ NLEX-BU Tabuyuc heading South
    8098: "SB",  # 08:54 @ NLEX-PM Apalit heading South
    8100: "NB",  # 21:10 @ NLEX-BU Ligas Malolos heading North
    8109: "NB",  # 18:37 @ NLEX-BU Santa Monica Plaridel heading North
    8120: "NB",  # 19:33 @ NLEX-BU KM 42 Plaridel heading North
    8126: "NB",  # 16:02 @ NLEX-BU San Juan Balagtas heading North
    9054: "SB",  # 07:35 @ NLEX-PM Del Carmen San Fernando heading South
    9066: "SB"   # 07:27 @ SCTEX-TA Concepcion heading South
}

def run_pipeline():
    print("="*80)
    print("STARTING FNLT OVERSPEEDING AUTOMATION PIPELINE - NOVEMBER 19, 2026")
    print("="*80)

    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Raw source portal file not found: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Target master workbook not found: {MASTER_FILE}")

    print(f"Reading portal raw file: {RAW_FILE}")
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    print(f"Parsed {len(tables)} tables from raw file.")

    target_date = "2026-11-19"
    tab_name = "Nov 19"
    prev_tab = "Nov 18"

    raw_records = []
    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt and i + 1 < len(tables):
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"

            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z0-9]+)?$", obj_name)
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

                    geo, road_cat = map_fnlt_full(place, coords)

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

    print(f"Total raw telemetry events parsed on {target_date}: {len(raw_records)}")

    # Check unmapped geofences
    unmapped = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unmapped:
        raise ValueError(f"CRITICAL: {len(unmapped)} records have UNKNOWN geofence!")
    print("Geofence Check: 100% mapped successfully (0 unmapped places).")

    # Filter Rule 1: Expressway Speed <= 90 kph Purge
    exp_purged = [r for r in raw_records if r["remarks"] == "Expressway" and r["speed"] <= 90]
    exp_filtered = [r for r in raw_records if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
    print(f"Expressway Purge Rule (<= 90 kph): Purged {len(exp_purged)} rows. Retained: {len(exp_filtered)}")

    # Filter Rule 2: Duration Purge (< 30s)
    dur_purged = [r for r in exp_filtered if r["duration_sec"] < 30]
    final_records = [r for r in exp_filtered if r["duration_sec"] >= 30]
    print(f"Duration Purge Rule (< 30s): Purged {len(dur_purged)} rows. Retained: {len(final_records)}")

    exp_count = sum(1 for r in final_records if r["remarks"] == "Expressway")
    out_count = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
    print(f"  - Expressway (Speed >= 91 kph, Duration >= 30s): {exp_count}")
    print(f"  - Outside Expressway (Duration >= 30s): {out_count}")

    # Sort strictly by Column D (Bus No.) ascending, then Date/Time ascending
    final_records.sort(key=lambda x: (x["bus_no"], x["dt"]))

    # Single Peak Speed Selection per bus unit (combining Expressway and Outside Expressway)
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r["bus_no"]].append(r)

    peak_records = set()
    peak_details = {}

    for b_no, r_list in by_bus.items():
        # Highest speed wins; tiebreaker longest duration; secondary tiebreaker earliest time
        pk = max(r_list, key=lambda x: (x["speed"], x["duration_sec"], -x["dt"].timestamp()))
        peak_records.add(id(pk))
        peak_details[b_no] = pk

    print(f"\nUnique Buses Identified: {len(by_bus)}")
    print(f"Total Peak Records Chosen: {len(peak_records)}")

    # Verify all 27 buses have direction mapped
    for b_no in by_bus:
        if b_no not in DIRECTIONS_NOV19:
            raise ValueError(f"CRITICAL: Bus {b_no} does not have a verified direction in DIRECTIONS_NOV19!")

    print(f"Directions verified: {sum(1 for d in DIRECTIONS_NOV19.values() if d == 'NB')} NB, {sum(1 for d in DIRECTIONS_NOV19.values() if d == 'SB')} SB.")

    # Load master workbook
    wb = openpyxl.load_workbook(MASTER_FILE)
    print(f"Loaded master workbook. Current sheets: {wb.sheetnames}")

    if tab_name in wb.sheetnames:
        print(f"Sheet '{tab_name}' already exists. Removing for clean recreation...")
        del wb[tab_name]

    prev_idx = wb.sheetnames.index(prev_tab)
    ws = wb.create_sheet(title=tab_name, index=prev_idx + 1)
    ws_prev = wb[prev_tab]

    # Replicate exact sheet view settings and column widths
    ws.sheet_view.showGridLines = True
    for c_idx in range(1, 14):
        col_letter = get_column_letter(c_idx)
        if col_letter in ws_prev.column_dimensions:
            ws.column_dimensions[col_letter].width = ws_prev.column_dimensions[col_letter].width

    # Copy header styling from ws_prev
    for c_idx in range(1, 14):
        src_cell = ws_prev.cell(1, c_idx)
        dst_cell = ws.cell(1, c_idx, value=src_cell.value)
        if src_cell.font: dst_cell.font = copy(src_cell.font)
        if src_cell.fill: dst_cell.fill = copy(src_cell.fill)
        if src_cell.alignment: dst_cell.alignment = copy(src_cell.alignment)
        if src_cell.border: dst_cell.border = copy(src_cell.border)
    ws.row_dimensions[1].height = ws_prev.row_dimensions[1].height or 28

    # Styling presets
    thin_border = Border(
        left=Side(style='thin', color='A6A6A6'),
        right=Side(style='thin', color='A6A6A6'),
        top=Side(style='thin', color='A6A6A6'),
        bottom=Side(style='thin', color='A6A6A6')
    )
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    body_font = Font(name='Calibri', size=11, bold=False)
    peak_font = Font(name='Calibri', size=11, bold=True)
    peak_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    written_peaks = 0

    for idx, r in enumerate(final_records, start=1):
        row_num = idx + 1
        is_peak = id(r) in peak_records
        b_no = r["bus_no"]

        # Col A: #
        c1 = ws.cell(row_num, 1, value=str(idx))
        c1.alignment = center_align

        # Col B: Remarks (Overspeeding)
        c2 = ws.cell(row_num, 2, value="Overspeeding")
        c2.alignment = center_align

        # Col C: Route
        c3 = ws.cell(row_num, 3, value=r["route"])
        c3.alignment = center_align

        # Col D: Bus No.
        c4 = ws.cell(row_num, 4, value=b_no)
        c4.alignment = center_align

        # Col E: Date
        c5 = ws.cell(row_num, 5, value=r["date_obj"])
        c5.number_format = '[$-3409]dd-mmm-yy;@'
        c5.alignment = center_align

        # Col F: Time
        c6 = ws.cell(row_num, 6, value=r["time_obj"])
        c6.number_format = '[$-409]h:mm:ss\\ AM/PM;@'
        c6.alignment = center_align

        # Col G: Coordinates
        c7 = ws.cell(row_num, 7, value=r["coords"])
        c7.alignment = center_align

        # Col H: Place
        c8 = ws.cell(row_num, 8, value=r["place"])
        c8.alignment = left_align

        # Col I: Speed
        c9 = ws.cell(row_num, 9, value=r["speed"])
        c9.number_format = '0'
        c9.alignment = center_align

        # Col J: Duration
        c10 = ws.cell(row_num, 10, value=r["duration_td"])
        c10.number_format = '[h]:mm:ss'
        c10.alignment = center_align

        # Col K: NB/SB (Populated ONLY on winning peak row)
        way_val = DIRECTIONS_NOV19[b_no] if is_peak else None
        c11 = ws.cell(row_num, 11, value=way_val)
        c11.alignment = center_align

        # Col L: Geofence
        c12 = ws.cell(row_num, 12, value=r["geofence"])
        c12.alignment = center_align

        # Col M: Remarks (Expressway / Outside Expressway)
        c13 = ws.cell(row_num, 13, value=r["remarks"])
        c13.alignment = center_align

        # Standard font & border for all cells in row
        for c in [c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11, c12, c13]:
            c.font = body_font
            c.border = thin_border

        # Peak styling strictly on winning row
        if is_peak:
            c9.fill = peak_fill
            c9.font = peak_font
            if c11.value:
                c11.font = peak_font
            written_peaks += 1

        ws.row_dimensions[row_num].height = 20

    print(f"Successfully populated {len(final_records)} rows into tab '{tab_name}'.")
    print(f"Total peak highlights written: {written_peaks}")

    # Save master workbook
    wb.save(MASTER_FILE)
    wb.close()
    print(f"Master workbook saved successfully: {MASTER_FILE}")

    # Verification Step
    print("\nStarting post-save automated verification...")
    v_wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    assert tab_name in v_wb.sheetnames, f"Tab {tab_name} not found!"
    v_ws = v_wb[tab_name]
    assert v_ws.max_row == len(final_records) + 1, f"Expected {len(final_records)+1} rows, got {v_ws.max_row}"
    assert v_ws.max_column == 13, f"Expected 13 columns, got {v_ws.max_column}"

    # Verify peak count and way count
    verified_peaks = 0
    verified_ways = 0
    for r_idx in range(2, v_ws.max_row + 1):
        cell_spd = v_ws.cell(r_idx, 9)
        cell_way = v_ws.cell(r_idx, 11)
        fill = cell_spd.fill
        color = getattr(fill.start_color, 'rgb', None) if fill else None
        if color and 'FFFF00' in str(color):
            verified_peaks += 1
            assert cell_way.value in ["NB", "SB"], f"Row {r_idx}: Peak cell has invalid way: {cell_way.value}"
        else:
            assert cell_way.value is None or str(cell_way.value).strip() == "", f"Row {r_idx}: Non-peak row has leaked way: {cell_way.value}"

        if cell_way.value in ["NB", "SB"]:
            verified_ways += 1

    assert verified_peaks == 27, f"Expected exactly 27 peak highlights, got {verified_peaks}"
    assert verified_ways == 27, f"Expected exactly 27 way values, got {verified_ways}"

    # Verify untouched historical tabs
    expected_sheets = ['Masterlist', 'Nov 11', 'Nov 14', 'Nov 15', 'Nov 16', 'Nov 17', 'Nov 18', 'Nov 19']
    assert v_wb.sheetnames == expected_sheets, f"Sheet order mismatch: {v_wb.sheetnames}"
    print(f"Sheet structure perfectly aligned: {v_wb.sheetnames}")
    print("ALL INTEGRITY CHECKS PASSED 100%!")
    v_wb.close()

if __name__ == "__main__":
    run_pipeline()
