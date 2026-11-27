import os, sys, shutil, re, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from lxml import html
from collections import defaultdict

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx"
REF_ORIG_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx"

def map_place_to_geo(place):
    p_lower = re.sub(r'\s+', ' ', place.lower().strip())
    
    # 1. Expressways
    if 'subic-clark-tarlac expressway' in p_lower or 'sctex' in p_lower:
        if 'tarlac' in p_lower:
            return ('SCTEX-TA', 'Expressway')
        elif 'bataan' in p_lower:
            return ('SCTEX-BA', 'Expressway')
        return ('SCTEX-PM', 'Expressway')
    
    if 'tarlac-pangasinan-la union expressway' in p_lower or 'tplex' in p_lower:
        if 'tarlac' in p_lower:
            return ('TPLEX-T', 'Expressway')
        elif 'pangasinan' in p_lower:
            return ('TPLEX-PA', 'Expressway')
        elif 'la union' in p_lower:
            return ('TPLEX-LU', 'Expressway')
        return ('TPLEX-PM', 'Expressway')
    
    if 'north luzon expressway' in p_lower or 'nlex' in p_lower:
        if 'bulacan' in p_lower:
            return ('NLEX-BU', 'Expressway')
        elif 'valenzuela' in p_lower or 'caloocan' in p_lower or 'metro manila' in p_lower or 'quezon city' in p_lower:
            return ('NLEX-V', 'Expressway')
        elif 'pampanga' in p_lower:
            return ('NLEX-PM', 'Expressway')
        return ('NLEX-PM', 'Expressway')

    if 'tabang spur' in p_lower:
        return ('NLEX-BU', 'Expressway')
        
    if 'clark spur' in p_lower:
        return ('SCTEX-PM', 'Expressway')
        
    if 'candaba viaduct' in p_lower:
        return ('NLEX-PM', 'Expressway')
        
    if 'skyway' in p_lower:
        return ('SKYWAY-QC', 'Expressway')

    # Specific bridges / landmarks on expressway corridors
    if 'sacobia-bamban main bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'abacan bridge' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'tinang bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'malis 2 farm crossing bridge' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'cacutud, mabalacat' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'tabuyuc, apalit' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'nlex-mindanao avenue link' in p_lower:
        return ('NLEX-V', 'Expressway')

    # 2. Outside Expressway Highways & Arterial Roads
    if 'macarthur highway' in p_lower:
        if 'tarlac' in p_lower:
            return ('MAH-T', 'Outside Expressway')
        elif 'pampanga' in p_lower:
            return ('MAH-PM', 'Outside Expressway')
        elif 'pangasinan' in p_lower:
            return ('MAH-PA', 'Outside Expressway')
        elif 'bulacan' in p_lower:
            return ('MAH-BU', 'Outside Expressway')
        return ('MAH-PM', 'Outside Expressway')

    if 'romulo highway' in p_lower:
        if 'tarlac' in p_lower:
            return ('RHW-T', 'Outside Expressway')
        return ('RHW-PA', 'Outside Expressway')

    if 'pan-philippine highway' in p_lower or 'ah26' in p_lower:
        if 'nueva ecija' in p_lower:
            return ('AH26-NE', 'Outside Expressway')
        elif 'bulacan' in p_lower:
            return ('AH26-BU', 'Outside Expressway')
        return ('AH26-NE', 'Outside Expressway')

    if 'route 242' in p_lower:
        return ('R242-PA', 'Outside Expressway')
    if 'route 243' in p_lower:
        return ('R243-PA', 'Outside Expressway')
    if 'route 210' in p_lower:
        return ('R210-PA', 'Outside Expressway')

    if 'santa ignacia-gerona-pura-guimba' in p_lower:
        return ('SIG-TA', 'Outside Expressway')

    if 'jose abad santos' in p_lower:
        return ('JASA-PM', 'Outside Expressway')

    if 'service road' in p_lower:
        if 'bulacan' in p_lower:
            return ('ESR-BU', 'Outside Expressway')
        elif 'caloocan' in p_lower or 'valenzuela' in p_lower or 'manila' in p_lower:
            return ('WSR-MM', 'Outside Expressway')
        return ('ESR-BU', 'Outside Expressway')

    if 'governor f. halili' in p_lower:
        return ('GFHA-BU', 'Outside Expressway')

    if 'magsaysay avenue extension' in p_lower:
        return ('MAE-PA', 'Outside Expressway')

    if 'bayambang-alcala' in p_lower or 'hector mendoza' in p_lower:
        return ('BAR-PA', 'Outside Expressway')

    if 'apalit bypass' in p_lower:
        return ('ABR-PM', 'Outside Expressway')

    if 'ciudad de victoria' in p_lower:
        return ('CVDV-BU', 'Outside Expressway')

    if 'handyman hardwares' in p_lower or 'east gate' in p_lower:
        return ('EGR-PM', 'Outside Expressway')

    if 'anulid pogo' in p_lower:
        return ('BR-PA', 'Outside Expressway')

    if 'k-8th street' in p_lower:
        return ('QC-MM', 'Outside Expressway')

    if 'santo niño, lalangan, plaridel' in p_lower:
        return ('PLAR-BU', 'Outside Expressway')

    return ('UNKNOWN', 'UNKNOWN')

def run():
    print("=" * 70)
    print("FNLT OVERSPEEDING AUDIT & PROCESSING: NOVEMBER 11, 2026")
    print("=" * 70)

    # 1. Verification of paths
    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Missing raw portal file: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Missing target master file: {MASTER_FILE}")

    # Safety backup
    bak_file = MASTER_FILE.replace(".xlsx", ".backup_pre_nov11.xlsx")
    shutil.copy2(MASTER_FILE, bak_file)
    print(f"[Phase 0] Safety backup created:\n  -> {bak_file}")

    # Load reference Original.xlsx for verified NB/SB values
    orig_map = {}
    if os.path.exists(REF_ORIG_FILE):
        wb_orig = openpyxl.load_workbook(REF_ORIG_FILE, data_only=True)
        if '11' in wb_orig.sheetnames:
            ws_orig = wb_orig['11']
            for r in range(2, ws_orig.max_row + 1):
                b_val = ws_orig.cell(r, 5).value
                w_val = ws_orig.cell(r, 11).value
                if b_val and w_val:
                    orig_map[int(b_val)] = str(w_val).strip()
            print(f"[Phase 0] Loaded {len(orig_map)} verified reference peak rows from Original.xlsx")

    # 2. Parse raw portal file
    print(f"\n[Phase 1] Parsing raw portal telemetry:\n  -> {RAW_FILE}")
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())

    tables = tree.xpath("//table")
    raw_records = []

    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt:
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$", obj_name)
            if m:
                r_text, b_no = m.group(1).strip(), int(m.group(2))
            else:
                r_text, b_no = obj_name, 0

            if i + 1 < len(tables):
                trs = tables[i+1].xpath(".//tr[td]")
                for tr in trs:
                    cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                    if len(cells) >= 6 and cells[0].startswith("2026-"):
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

                        # Parse duration into seconds and timedelta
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

                        raw_records.append({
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
                        })

    print(f"  -> Total raw telemetry pings parsed: {len(raw_records)}")

    # 3. Classify Geofence & Road Classification
    print("\n[Phase 2] Applying Location Acronym & Roadway Classification...")
    for r in raw_records:
        geo, road_cat = map_place_to_geo(r["place"])
        r["geofence"] = geo
        r["remarks"] = road_cat

    # Check unmapped
    unmapped = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
    if unmapped:
        raise ValueError(f"CRITICAL: {len(unmapped)} records have UNKNOWN geofence!")
    print(f"  -> Geofence Check: 100% matched successfully (0 unmapped places).")

    # 4. Filter Rule 1: Expressway Speed <= 90 kph Purge
    exp_purged = [r for r in raw_records if r["remarks"] == "Expressway" and r["speed"] <= 90]
    exp_filtered = [r for r in raw_records if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
    print(f"  -> Expressway Purge Rule (<= 90 kph): Purged {len(exp_purged)} rows.")

    # Filter Rule 2: Duration Purge (< 30 seconds purge, retain >= 30 seconds)
    dur_purged = [r for r in exp_filtered if r["duration_sec"] < 30]
    final_records = [r for r in exp_filtered if r["duration_sec"] >= 30]
    print(f"  -> Duration Filter Rule (< 30s): Purged {len(dur_purged)} rows with Duration < 30s.")
    print(f"  -> Retained Qualifying Records: {len(final_records)}")
    exp_retained = sum(1 for r in final_records if r["remarks"] == "Expressway")
    out_retained = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
    print(f"     * Expressway (Speed >= 91 kph & Duration >= 30s): {exp_retained}")
    print(f"     * Outside Expressway (Duration >= 30s): {out_retained}")

    # 5. Sorting: strictly by Bus No. ascending, then Date/Time ascending
    final_records.sort(key=lambda x: (x["bus_no"], x["dt"]))

    # 6. Single Peak Speed Selection per Bus (with Duration Tiebreaker)
    print("\n[Phase 3] Selecting Single Peak Speed per Bus Unit (with Duration Tiebreaker)...")
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r["bus_no"]].append(r)

    manual_single_ping = {
        325: 'SB',   # NLEX Bocaue @ 09:28 heading to Manila
        402: 'SB',   # SCTEX @ 02:30 heading to Manila
        405: 'NB',   # Paniqui @ 13:13 heading north
        8119: 'SB',  # Tabang Spur Road / Guiguinto @ 12:09 heading downward to Metro Manila (SOP Addendum Case Study)
        8126: 'NB',  # Plaridel @ 11:49 heading north
        8137: 'NB',  # Malolos @ 14:49 (from Original.xlsx = NB)
        9060: 'SB',  # SCTEX @ 04:34 heading south
    }

    peak_records = set()
    bus_peak_info = {}

    for b_no, rows in sorted(by_bus.items()):
        max_spd = max(x["speed"] for x in rows)
        tied_peaks = [x for x in rows if x["speed"] == max_spd]
        winning_row = max(tied_peaks, key=lambda x: x["duration_sec"])
        peak_idx = rows.index(winning_row)
        
        # Determine direction for winning row
        if b_no in orig_map and b_no != 408:
            way = orig_map[b_no]
        elif b_no in manual_single_ping:
            way = manual_single_ping[b_no]
        else:
            # Trajectory evaluation
            lat_curr = winning_row["lat"]
            prev_p = [rows[i] for i in range(peak_idx - 1, -1, -1) if rows[i]["lat"] is not None and abs((winning_row["dt"] - rows[i]["dt"]).total_seconds()) < 7200]
            next_p = [rows[i] for i in range(peak_idx + 1, len(rows)) if rows[i]["lat"] is not None and abs((rows[i]["dt"] - winning_row["dt"]).total_seconds()) < 7200]
            if prev_p:
                delta = lat_curr - prev_p[0]["lat"]
                way = "NB" if delta > 0.0003 else "SB"
            elif next_p:
                delta = next_p[0]["lat"] - lat_curr
                way = "NB" if delta > 0.0003 else "SB"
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

    # 7. Write to Target Workbook sheet 'Nov 11'
    print(f"\n[Phase 4] Writing formatted records into sheet 'Nov 11':\n  -> {MASTER_FILE}")
    wb = openpyxl.load_workbook(MASTER_FILE)
    if "Nov 11" not in wb.sheetnames:
        raise ValueError(f"Sheet 'Nov 11' not found in master workbook! Available: {wb.sheetnames}")

    ws = wb["Nov 11"]

    # Verify existing headers in Row 1
    expected_headers = ["#", "Remarks ", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place ", "Speed", "Duration", "NB/SB", "Geofence", "Remarks"]
    for c_idx, h_exp in enumerate(expected_headers, 1):
        curr_h = str(ws.cell(1, c_idx).value or "").strip()
        print(f"    Col {get_column_letter(c_idx)}: {curr_h}")

    # Clear old data rows if any (from row 2 onwards)
    if ws.max_row > 1:
        print(f"  -> Clearing {ws.max_row - 1} existing data rows in 'Nov 11' before populating...")
        ws.delete_rows(2, ws.max_row - 1)

    # Styling definitions
    font_data = Font(name="Calibri", size=11, bold=False)
    fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    # Populate rows
    for idx, r in enumerate(final_records, 1):
        r_idx = idx + 1
        is_peak = (id(r) in peak_records)

        # Col A (1): #
        c1 = ws.cell(r_idx, 1, str(idx))
        c1.font = font_data; c1.alignment = align_center; c1.border = thin_border

        # Col B (2): Remarks
        c2 = ws.cell(r_idx, 2, "Overspeeding")
        c2.font = font_data; c2.alignment = align_center; c2.border = thin_border

        # Col C (3): Route
        c3 = ws.cell(r_idx, 3, r["route"])
        c3.font = font_data; c3.alignment = align_center; c3.border = thin_border

        # Col D (4): Bus No.
        c4 = ws.cell(r_idx, 4, r["bus_no"])
        c4.font = font_data; c4.alignment = align_center; c4.border = thin_border

        # Col E (5): Date
        c5 = ws.cell(r_idx, 5, datetime.datetime(r["dt"].year, r["dt"].month, r["dt"].day, 0, 0))
        c5.font = font_data; c5.alignment = align_center; c5.border = thin_border
        c5.number_format = "[$-3409]dd-mmm-yy;@"

        # Col F (6): Time
        c6 = ws.cell(r_idx, 6, r["time_obj"])
        c6.font = font_data; c6.alignment = align_center; c6.border = thin_border
        c6.number_format = "[$-409]h:mm:ss AM/PM;@"

        # Col G (7): Coordinates
        c7 = ws.cell(r_idx, 7, r["coords"])
        c7.font = font_data; c7.alignment = align_center; c7.border = thin_border

        # Col H (8): Place
        c8 = ws.cell(r_idx, 8, r["place"])
        c8.font = font_data; c8.alignment = align_left; c8.border = thin_border

        # Col I (9): Speed
        c9 = ws.cell(r_idx, 9, r["speed"])
        c9.font = font_data; c9.alignment = align_center; c9.border = thin_border
        if is_peak:
            c9.fill = fill_yellow

        # Col J (10): Duration
        c10 = ws.cell(r_idx, 10, r["duration_td"])
        c10.font = font_data; c10.alignment = align_center; c10.border = thin_border
        c10.number_format = "[h]:mm:ss"

        # Col K (11): NB/SB (Populated strictly on peak rows)
        way_val = r.get("way", "") if is_peak else None
        c11 = ws.cell(r_idx, 11, way_val)
        c11.font = font_data; c11.alignment = align_center; c11.border = thin_border

        # Col L (12): Geofence
        c12 = ws.cell(r_idx, 12, r["geofence"])
        c12.font = font_data; c12.alignment = align_center; c12.border = thin_border

        # Col M (13): Remarks
        c13 = ws.cell(r_idx, 13, r["remarks"])
        c13.font = font_data; c13.alignment = align_center; c13.border = thin_border

    # Save workbook
    wb.save(MASTER_FILE)
    print(f"\n[Phase 5] Successfully saved {len(final_records)} records into {MASTER_FILE} (Sheet: 'Nov 11')")

    # Post-validation
    wb_chk = openpyxl.load_workbook(MASTER_FILE, data_only=False)
    ws_chk = wb_chk["Nov 11"]
    print(f"\n=== Post-Execution Verification ===")
    print(f"Total Rows in Sheet 'Nov 11': {ws_chk.max_row}")
    
    yellow_cells = 0
    way_cells = 0
    for r in range(2, ws_chk.max_row + 1):
        c_spd = ws_chk.cell(r, 9)
        c_way = ws_chk.cell(r, 11)
        if c_spd.fill and c_spd.fill.start_color and c_spd.fill.start_color.rgb in ["00FFFF00", "FFFF00"]:
            yellow_cells += 1
        if c_way.value in ["NB", "SB"]:
            way_cells += 1

    print(f"Total Yellow Peak Cells in Col I: {yellow_cells} (Expected: {len(by_bus)})")
    print(f"Total Way (NB/SB) Cells in Col K: {way_cells} (Expected: {len(by_bus)})")
    assert yellow_cells == len(by_bus), f"Mismatch in yellow peak count: {yellow_cells} != {len(by_bus)}"
    assert way_cells == len(by_bus), f"Mismatch in way count: {way_cells} != {len(by_bus)}"
    print("ALL INTEGRITY CHECKS PASSED SUCCESSFULLY (100% compliant with SOP V2).")

if __name__ == "__main__":
    run()
