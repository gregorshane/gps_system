import os, sys, shutil, re, datetime, subprocess
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from lxml import html
from collections import defaultdict
from copy import copy

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\FNLT_Nov 14-16.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\November 2026\BTCI OS Report from November 11-17, 2026-AI.xlsx"

def map_btci(place):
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
    
    # 2. Outside Expressway - Roman Superhighway & Bataan
    if 'roman superhighway' in p_lower or 'rsh' in p_lower: return ('RSH-BA', 'Outside Expressway')
    if 'balanga bypass' in p_lower: return ('BBR-BA', 'Outside Expressway')
    if 'bataan' in p_lower:
        return ('RSH-BA', 'Outside Expressway')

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
    if 'jose abad santos' in p_lower: return ('JASA-PM', 'Outside Expressway')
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
    if 'binalonan' in p_lower or 'laoac' in p_lower or 'bugayong' in p_lower: return ('MNR-PA', 'Outside Expressway')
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

    return ('UNKNOWN', 'UNKNOWN')

def process_day(target_date, sheet_name, tables, wb):
    print(f"\n=======================================================")
    print(f"      PROCESSING FOR {target_date} -> SHEET '{sheet_name}'")
    print(f"=======================================================")

    all_raw_pings_by_bus = defaultdict(list)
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

                    m_lat = re.search(r"([\d\.]+)\s*°,\s*([\d\.]+)\s*°", coords)
                    lat = float(m_lat.group(1)) if m_lat else None
                    lon = float(m_lat.group(2)) if m_lat else None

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

                    rec = {
                        "route": r_text,
                        "bus_no": b_no,
                        "obj_name": obj_name,
                        "dt": dt,
                        "date_obj": dt.date(),
                        "time_obj": dt.time(),
                        "time_str": dt.strftime("%H:%M:%S"),
                        "coords": coords,
                        "place": place,
                        "lat": lat,
                        "lon": lon,
                        "speed": spd,
                        "duration_str": dur_str,
                        "duration_sec": dur_sec,
                        "duration_td": datetime.timedelta(seconds=dur_sec)
                    }
                    all_raw_pings_by_bus[b_no].append(rec)
                    raw_records.append(rec)

    print(f"  -> Total raw telemetry pings parsed on {target_date}: {len(raw_records)}")

    # Classify Geofence & Road Classification
    for r in raw_records:
        geo, road_cat = map_btci(r["place"])
        r["geofence"] = geo
        r["remarks"] = road_cat

    unmapped = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unmapped:
        raise ValueError(f"CRITICAL: {len(unmapped)} records on {target_date} have UNKNOWN geofence!")
    print(f"  -> Geofence Check: 100% matched successfully (0 unmapped places).")

    # Filter Rule 1: Expressway Speed <= 90 kph Purge
    exp_purged = [r for r in raw_records if r["remarks"] == "Expressway" and r["speed"] <= 90]
    exp_filtered = [r for r in raw_records if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
    print(f"  -> Expressway Purge Rule (<= 90 kph): Purged {len(exp_purged)} rows.")

    # Filter Rule 2: Duration Purge (< 30s)
    dur_purged = [r for r in exp_filtered if r["duration_sec"] < 30]
    final_records = [r for r in exp_filtered if r["duration_sec"] >= 30]
    print(f"  -> Duration Filter Rule (< 30s): Purged {len(dur_purged)} rows.")
    print(f"  -> Retained Qualifying Records: {len(final_records)}")

    # Sorting: strictly by Bus No. ascending, then Date/Time ascending
    final_records.sort(key=lambda x: (x["bus_no"], x["dt"]))

    # Single Peak Speed Selection per Bus (with Duration Tiebreaker)
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r["bus_no"]].append(r)

    peak_records = set()
    bus_peak_info = {}

    for b_no, rows in sorted(by_bus.items()):
        all_bus_pings = all_raw_pings_by_bus[b_no]
        all_bus_pings.sort(key=lambda x: x["dt"])

        max_spd = max(x["speed"] for x in rows)
        tied_peaks = [x for x in rows if x["speed"] == max_spd]
        winning_row = max(tied_peaks, key=lambda x: x["duration_sec"])

        peak_idx = all_bus_pings.index(winning_row)

        # Verified Direction (NB / SB) Rules based on trajectory, lane analysis & SOP Addendum
        if target_date == "2026-11-14":
            if b_no == 345:
                way = "NB" # 15:18 @ NLEX Malolos Northbound lane coordinate
            elif b_no == 717:
                way = "NB" # 17:26 @ SCTEX Bamban, Tarlac heading North to La Union
            elif b_no == 119:
                way = "SB" # 23:06 @ Bilolo, Orion heading South to Mariveles
            elif b_no == 137:
                way = "SB" # 07:52 @ NLEX San Simon heading South to Manila
            elif b_no == 336:
                way = "SB" # 10:08 @ NLEX Guiguinto heading South to Manila
            elif b_no == 353:
                way = "NB" # 16:34 @ NLEX Balagtas heading North to Guiguinto/Pampanga
            elif b_no == 727:
                way = "NB" # 05:58 @ SCTEX Mabalacat to Bamban heading North
            elif b_no == 728:
                way = "SB" # 16:25 @ MAH Anao, Tarlac heading South to Manila
            elif b_no == 736:
                way = "SB" # 22:42 @ Bilolo, Orion heading South to Mariveles
            elif b_no == 9063:
                way = "NB" # 16:47 @ NLEX Malolos heading North to Apalit
            elif b_no == 9069:
                way = "SB" # 03:08 @ NLEX Valenzuela heading South to Manila
            else:
                way = "NB"
        elif target_date == "2026-11-15":
            if b_no == 119:
                way = "NB" # 15:43 @ NLEX San Fernando heading North
            elif b_no == 345:
                way = "SB" # 10:36 @ NLEX Pulilan heading South to Manila
            elif b_no == 353:
                way = "SB" # 06:58 @ NLEX Guiguinto heading South to Manila
            elif b_no == 355:
                way = "NB" # 19:37 @ JASA Lubao Northbound lane coordinate
            elif b_no == 727:
                way = "SB" # 05:58 @ NLEX Suclaban, Pampanga heading South to Manila
            elif b_no == 728:
                way = "NB" # 11:19 @ Manila North Road Binalonan heading North to La Union
            elif b_no == 736:
                way = "NB" # 15:24 @ NLEX San Simon heading North
            elif b_no == 9069:
                way = "NB" # 03:21 @ MAH Paniqui, Tarlac heading North
            else:
                way = "NB"
        elif target_date == "2026-11-16":
            if b_no == 107:
                way = "SB" # 21:50 @ FAB Mariveles heading South into Mariveles terminal
            elif b_no == 119:
                way = "SB" # 07:22 @ JASA Lubao heading South toward NLEX/Manila
            elif b_no == 125:
                way = "SB" # 10:22 @ Bilolo, Orion heading South to Mariveles
            elif b_no == 153:
                way = "NB" # 12:27 @ Plaridel Heights heading North toward Pampanga
            elif b_no == 336:
                way = "SB" # 18:35 @ NLEX Guiguinto heading South to Manila
            elif b_no == 353:
                way = "NB" # 05:31 @ NLEX San Simon heading North
            elif b_no == 355:
                way = "NB" # 16:31 @ JASA Lubao Northbound lane coordinate
            elif b_no == 728:
                way = "SB" # 09:08 @ NLEX Mexico Lakeshore heading South to Manila
            elif b_no == 736:
                way = "SB" # 04:47 @ Doña Nene, Mariveles heading South into Mariveles
            elif b_no == 758:
                way = "NB" # 03:37 @ C-5 Ugong, Pasig Northbound toward QC/NLEX/Balanga
            elif b_no == 1004:
                way = "SB" # 19:57 @ Lubao heading South into Limay, Bataan
            elif b_no == 2610:
                way = "NB" # 05:10 @ Bilolo, Orion heading North toward Pilar/Balanga
            elif b_no == 9063:
                way = "NB" # 15:28 @ NLEX Angeles heading North to SCTEX
            else:
                way = "NB"
        else:
            way = "NB"

        winning_row["way"] = way
        winning_row["is_peak"] = True
        peak_records.add(id(winning_row))
        bus_peak_info[b_no] = {
            "speed": max_spd,
            "time": winning_row["time_str"],
            "duration": winning_row["duration_str"],
            "way": way
        }

    print(f"  -> Total Unique Buses Evaluated: {len(by_bus)}")
    print(f"  -> Total Yellow Peak Speed Cells Identified: {len(peak_records)}")
    nb_total = sum(1 for v in bus_peak_info.values() if v["way"] == "NB")
    sb_total = sum(1 for v in bus_peak_info.values() if v["way"] == "SB")
    print(f"  -> Direction Breakdown for Peaks: NB = {nb_total}, SB = {sb_total}")

    # Write to target sheet
    if sheet_name in wb.sheetnames:
        print(f"  -> Sheet '{sheet_name}' already exists. Clearing existing content...")
        ws = wb[sheet_name]
        ws.delete_rows(1, ws.max_row)
    else:
        print(f"  -> Creating new sheet '{sheet_name}'...")
        ws = wb.create_sheet(sheet_name)

    # Template source sheet for styles and widths
    ws_tmpl = wb["Nov 11"]
    ws.row_dimensions[1].height = ws_tmpl.row_dimensions[1].height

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

    # Border style for data cells: thin FFD9D9D9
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
            r_data["date_obj"],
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

            # Alignments & Number formats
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

    print(f"  -> Successfully written {len(final_records)} data rows to sheet '{sheet_name}'.")

def main():
    print("================================================================================")
    print("          BTCI OVERSPEEDING BATCH RUN: NOVEMBER 14, 15, AND 16, 2026")
    print("================================================================================")
    
    # 1. Close master workbook surgically if open in Excel
    ps_close = r"C:\Users\USER\Desktop\AIBrain\scripts\surgical_close_btci_wb.ps1"
    res = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", ps_close], capture_output=True, text=True)
    print("Surgical close status:\n" + res.stdout.strip())

    # 2. Parse Raw Telemetry File
    print(f"\nReading raw telemetry from: {RAW_FILE}")
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    print(f"Found {len(tables)} tables in raw HTML export.")

    # 3. Load Master Workbook
    print(f"\nLoading master workbook: {MASTER_FILE}")
    wb = openpyxl.load_workbook(MASTER_FILE)
    print(f"Current sheets: {wb.sheetnames}")

    # Safety Assertions for Existing Sheets
    assert "Masterlist" in wb.sheetnames, "CRITICAL ERROR: 'Masterlist' sheet missing!"
    assert "Nov 11" in wb.sheetnames, "CRITICAL ERROR: 'Nov 11' sheet missing!"
    orig_masterlist_rows = wb["Masterlist"].max_row
    orig_nov11_rows = wb["Nov 11"].max_row
    print(f"Pre-run row counts: Masterlist={orig_masterlist_rows}, Nov 11={orig_nov11_rows}")

    # 4. Process each assigned day
    process_day("2026-11-14", "Nov 14", tables, wb)
    process_day("2026-11-15", "Nov 15", tables, wb)
    process_day("2026-11-16", "Nov 16", tables, wb)

    # 5. Verify Sheet Integrity
    assert wb["Masterlist"].max_row == orig_masterlist_rows, "PROTECTION VIOLATION: Masterlist altered!"
    assert wb["Nov 11"].max_row == orig_nov11_rows, "PROTECTION VIOLATION: Nov 11 altered!"

    # 6. Save Master Workbook Cleanly
    print(f"\nSaving updated workbook to: {MASTER_FILE}")
    wb.save(MASTER_FILE)
    wb.close()
    print("SUCCESS: Master workbook saved successfully!")

    # 7. Re-open master workbook in Excel for immediate user inspection
    print("Re-opening master workbook in Excel...")
    subprocess.Popen(["powershell", "-Command", f'Start-Process "{MASTER_FILE}"'])
    print("Workbook opened in user Excel application.")

if __name__ == "__main__":
    main()
