"""
Process CISCO Overspeeding Report for Nov 12-15, 2026
Implements SOP_CISCO_Route_and_Speed_Analysis_Final Instruction_11102026.docx
Updates:
C:\\Hazel File\\Report\\Overspeeding\\FNLT-BATAAN-MDL-CISCO\\CISCO Reports\\AI REPORTS\\Cisco Overspeeding Reports\\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx
"""

import os
import shutil
import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from copy import copy

TARGET_PATH = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx"

overrides = {
    'batang, tarlac city, tarlac, central luzon, philippines': ('TPLEX-T', 'Expressway'),
    'patalan, cuyapo, nueva ecija, central luzon, 3117, philippines': ('TPLEX-NE', 'Expressway'),
    'angeles road, poblacion, san francisco, mabalacat, pampanga, central luzon, 2010, philippines': ('SCTEX-PM', 'Expressway'),
    'marilao, jollibee drive thru, lias, marilao, bulacan, central luzon, 3019, philippines': ('NLEX-BU', 'Expressway'),
    'doña remedios trinidad highway, bacood, purok 3, sampaloc, san rafael, bulacan, central luzon, 3008, philippines': ('DRTH-BU', 'Outside Expressway'),
    'doña remedios trinidad highway, georgieville subdivision, baliwag, bulacan, central luzon, 3005, philippines': ('DRTH-BU', 'Outside Expressway'),
    'tarlac expressway, ligaya, macangcong, concepcion, tarlac, central luzon, 2316, philippines': ('SCTEX-T', 'Expressway'),
    'magsaysay west, san julian, moncada, tarlac, central luzon, 2308, philippines': ('MAH-T', 'Outside Expressway'),
    'macarthur highway, san nicolas, villasis, pangasinan, ilocos region, 2427, philippines': ('MAH-PA', 'Outside Expressway'),
    '158, north luzon expressway, tibag, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'macarthur highway, urdaneta, pangasinan, ilocos region, 2428, philippines': ('MAH-PA', 'Outside Expressway'),
    'candaba viaduct, tabuyuc, dulong malabon, pulilan, bulacan, central luzon, 3005, philippines': ('NLEX-BU', 'Expressway'),
    'san quintin road, amaronan, pangasinan, 2444, philippines': ('SQTR-PA', 'Outside Expressway'),
    'umingan road, zone 1, cabaruan, pangasinan, ilocos region, philippines': ('RBUR-PA', 'Outside Expressway'),
    'camuning road, panorama heights subdivision, eden, pampanga, central luzon, 2021, philippines': ('NLEX-PM', 'Expressway'),
    'nueva vizcaya road, samon, pangasinan, philippines': ('PNVR-PA', 'Outside Expressway'),
    'nueva vizcaya road, paitan, pangasinan, 2440, philippines': ('PNVR-PA', 'Outside Expressway'),
    'nueva vizcaya road, paitan, pangasinan, ilocos region, 2440, philippines': ('PNVR-PA', 'Outside Expressway'),
    'essel park subdivision, san fernando, pampanga, central luzon, 2000, philippines': ('SF-PA', 'Outside Expressway'),
    'lomboy, pinera, olo cacamposan, mangatarem, pangasinan, ilocos region, 2413, philippines': ('RHW-PA', 'Outside Expressway'),
    'mabini road, tambacan, pangasinan, philippines': ('BMR-PA', 'Outside Expressway'),
    'santo tomas, pampanga, central luzon, philippines': ('NLEX-PM', 'Expressway'),
    'hagonoy, bulacan, central luzon, 3002, philippines': ('PBR-BU', 'Outside Expressway'),
    'consuelo, macabebe, pampanga, central luzon, philippines': ('PM', 'Outside Expressway'),
    'east service road, barangay 158, zone 14, libis baesa/reparo, district 1, caloocan, northern manila district, metro manila, 1476, philippines': ('ESR-MM', 'Outside Expressway'),
    'alaminos-bugallon road, caoayan, sual, pangasinan, 2403, philippines': ('ABR-PA', 'Outside Expressway'),
    'turo tunnel, turo gitna, turo, bocaue, bulacan, central luzon, 3018, philippines': ('NLEX-BU', 'Expressway'),
    'clark spur road, camachiles, mabalacat, pampanga, central luzon, 2010, philippines': ('CSR-PM', 'Expressway'),
    'bularit, gerona, tarlac, central luzon, 2302, philippines': ('TPLEX-T', 'Expressway'),
    'salcedo, rosales, pangasinan, 2309, philippines': ('TPLEX-PA', 'Expressway'),
    'luna 2 underpass, tarlac-pangasinan-la union expressway, poblacion, rizal, anao, tarlac, central luzon, 2310, philippines': ('TPLEX-T', 'Expressway'),
    'suclaban overpass, acli-suclaban road, suclaban, pampanga, central luzon, 2021, philippines': ('NLEX-PM', 'Expressway'),
    'sampaloc, apalit, pampanga, central luzon, 2016, philippines': ('NLEX-PM', 'Expressway'),
    'bamban, tarlac, central luzon, philippines': ('SCTEX-T', 'Expressway'),
    'batang ⅱ, sasmuan, pampanga, central luzon, philippines': ('PM', 'Outside Expressway'),
    'north luzon expressway, camachiles, mabalacat, pampanga, central luzon, 2026, philippines': ('NLEX-PM', 'Expressway'),
    'lugam road, dampol, plaridel, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway'),
    'pritil, guiguinto, bulacan, central luzon, 3015, philippines': ('NLEX-BU', 'Expressway'),
    'capaya, angeles, central luzon, 2009, philippines': ('NLEX-PM', 'Expressway'),
    '118, north luzon expressway, santa lucia phase v, 1st district, valenzuela, northern manila district, metro manila, 1446, philippines': ('NLEX-V', 'Expressway'),
    'maharlika highway, tramo, la fuente, santa rosa, nueva ecija, central luzon, 3101, philippines': ('MAH-NE', 'Outside Expressway'),
    'manaois, paniqui, tarlac, central luzon, 2307, philippines': ('TPLEX-T', 'Expressway'),
    'martinez compound, de castro subdivision, 2nd district, valenzuela, northern manila district, metro manila, 1448, philippines': ('NLEX-V', 'Expressway'),
    'sitio hulo underpass, tarlac-pangasinan-la union expressway, rc, guiteb, ramos, tarlac, central luzon, 2311, philippines': ('TPLEX-T', 'Expressway'),
    'taal overpass, north luzon expressway, tambubong, san juan, bocaue, bulacan, central luzon, 3014, philippines': ('NLEX-BU', 'Expressway'),
    'santa maria homesite, san francisco, mabalacat, pampanga, central luzon, 2010, philippines': ('SCTEX-PM', 'Expressway'),
    'lourdes, minalin, pampanga, central luzon, 2016, philippines': ('PM', 'Outside Expressway'),
    'osmeña highway, kayamanan a, pio del pilar, district i, makati, southern manila district, metro manila, 1200, philippines': ('SLEX-MM', 'Expressway'),
    'nabuag overpass, mabini street, santa monica subdivision, santo niño, plaridel, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway'),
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
    'alos, alaminos, pangasinan, 2404, philippines': ('SRH-PA', 'Outside Expressway')
}

COL_WIDTHS = {
    'A': 6.5,
    'B': 16.5,
    'C': 19.0,
    'D': 13.5,
    'E': 19.5,
    'F': 20.0,
    'G': 26.5,
    'H': 150.5,
    'I': 11.0,
    'J': 13.5,
    'K': 11.0,
    'L': 20.5
}

def format_daily_sheet(ws, records, target_date_str):
    # Set dimensions
    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[col].width = w

    # Header
    headers = ['#', 'Remarks', 'Route', 'Bus No.', 'Date', 'Time', 'Coordinates', 'Place', 'Speed', 'Duration', 'Geofence', 'Remarks']
    font_header = Font(name='Calibri', size=11, bold=True, color='00FFFFFF')
    fill_header = PatternFill(start_color='001F4E79', end_color='001F4E79', fill_type='solid')
    align_center = Alignment(horizontal='center', vertical='center')

    for col_idx, h in enumerate(headers, 1):
        c = ws.cell(1, col_idx)
        c.value = h
        c.font = copy(font_header)
        c.fill = copy(fill_header)
        c.alignment = copy(align_center)

    font_data = Font(name='Calibri', size=11, bold=False, color='00000000')
    fill_yellow = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

    # Sort records strictly by Bus No. ascending, secondary by time
    records.sort(key=lambda x: (x['bus_no'] if isinstance(x['bus_no'], int) else 999999, x['time']))

    # Peak evaluation per bus
    buses = defaultdict(lambda: {'exp': [], 'out': []})
    for idx, rec in enumerate(records):
        b = rec['bus_no']
        if rec['road_class'] == 'Expressway':
            buses[b]['exp'].append((rec['speed'], rec['dur_sec'], idx))
        else:
            buses[b]['out'].append((rec['speed'], rec['dur_sec'], idx))

    highlight_indices = set()
    for b, cats in buses.items():
        if cats['exp']:
            cats['exp'].sort(key=lambda x: (x[0], x[1]), reverse=True)
            highlight_indices.add(cats['exp'][0][2])
        if cats['out']:
            cats['out'].sort(key=lambda x: (x[0], x[1]), reverse=True)
            highlight_indices.add(cats['out'][0][2])

    for idx, rec in enumerate(records, 1):
        r_idx = idx + 1
        ws.cell(r_idx, 1).value = idx
        ws.cell(r_idx, 2).value = rec['rem_raw']
        ws.cell(r_idx, 3).value = rec['route']
        ws.cell(r_idx, 4).value = rec['bus_no']
        ws.cell(r_idx, 5).value = rec['date']
        ws.cell(r_idx, 6).value = rec['time']
        ws.cell(r_idx, 7).value = rec['coords']
        ws.cell(r_idx, 8).value = rec['place']
        ws.cell(r_idx, 9).value = rec['speed']
        ws.cell(r_idx, 10).value = rec['duration']
        ws.cell(r_idx, 11).value = rec['geofence']
        ws.cell(r_idx, 12).value = rec['road_class']

        for c_idx in range(1, 13):
            cell = ws.cell(r_idx, c_idx)
            cell.font = copy(font_data)
            cell.alignment = copy(align_center)
            if c_idx == 5:
                cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif c_idx == 6:
                cell.number_format = 'h:mm AM/PM'
            elif c_idx == 10:
                cell.number_format = '[h]:mm:ss'
            else:
                cell.number_format = 'General'

            if c_idx == 9 and (idx - 1) in highlight_indices:
                cell.fill = copy(fill_yellow)

    # Trim residual rows
    if ws.max_row > len(records) + 1:
        ws.delete_rows(len(records) + 2, ws.max_row - (len(records) + 1))

    return len(records), len(highlight_indices), len(buses)

def run():
    print(f"=== CISCO Overspeeding Pipeline: Nov 12-15, 2026 ===")
    print(f"Target Master Workbook: {TARGET_PATH}")
    if not os.path.exists(TARGET_PATH):
        raise FileNotFoundError(f"Missing master file: {TARGET_PATH}")

    # Step 1: Safety Backup
    bak_path = TARGET_PATH.replace('.xlsx', '.backup_pre_nov12_15.xlsx')
    shutil.copy2(TARGET_PATH, bak_path)
    print(f"Safety backup created at: {bak_path}")

    # Step 2: Load Workbook
    wb = openpyxl.load_workbook(TARGET_PATH)
    ws_raw = wb['Nov 12']
    ws_geo = wb['Route-Geo']

    known_geo = {str(ws_geo.cell(r, 11).value).strip().lower(): str(ws_geo.cell(r, 12).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 11).value}
    rem_dict = {str(ws_geo.cell(r, 14).value).strip().lower(): str(ws_geo.cell(r, 15).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 14).value}

    # Step 3: Ingest Raw Records from 'Nov 12' sheet
    records_by_date = defaultdict(list)
    total_raw_rows = 0
    header_rows = 0

    for r in range(2, ws_raw.max_row + 1):
        d_val = ws_raw.cell(r, 5).value
        place = ws_raw.cell(r, 8).value
        coord = ws_raw.cell(r, 7).value
        if str(d_val).strip() == 'Object:' or (not coord and not place):
            header_rows += 1
            continue
        
        total_raw_rows += 1
        if isinstance(d_val, datetime.datetime):
            d_str = d_val.strftime('%Y-%m-%d')
            date_obj = datetime.datetime(d_val.year, d_val.month, d_val.day, 0, 0)
        else:
            d_str = str(d_val)[:10]
            date_obj = datetime.datetime.strptime(d_str, '%Y-%m-%d')

        p_str = str(place).strip() if place else ''
        p_lower = p_str.lower()

        if p_lower in overrides:
            geo, rem = overrides[p_lower]
        elif p_lower in known_geo:
            geo = known_geo[p_lower]
            rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')
        else:
            p_norm = p_str.replace('Tarlac Expressway', 'Subic-Clark-Tarlac Expressway').replace('La Union Expressway', 'Tarlac-Pangasinan-La Union Expressway').lower()
            if p_norm in known_geo or p_norm in overrides:
                geo = overrides.get(p_norm, (known_geo.get(p_norm), None))[0]
                rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')
            else:
                p_norm2 = p_str.replace('Tarlac Expressway', 'Tarlac-Pangasinan-La Union Expressway').replace('La Union Expressway', 'Tarlac-Pangasinan-La Union Expressway').lower()
                geo = overrides.get(p_norm2, (known_geo.get(p_norm2), None))[0]
                rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')

        speed = ws_raw.cell(r, 9).value
        try: s_int = int(str(speed).replace('kph', '').replace('km/h', '').strip()) if speed is not None else 0
        except: s_int = 0

        dur = ws_raw.cell(r, 10).value
        if isinstance(dur, datetime.timedelta):
            dur_sec = dur.total_seconds()
            dur_obj = dur
        elif isinstance(dur, (int, float)):
            dur_sec = float(dur) * 86400 if dur < 1 else float(dur)
            dur_obj = datetime.timedelta(seconds=round(dur_sec))
        elif isinstance(dur, str):
            parts = [int(p_part) for p_part in dur.strip().split(':')]
            dur_sec = parts[0]*3600 + parts[1]*60 + parts[2] if len(parts)==3 else parts[0]*60 + parts[1]
            dur_obj = datetime.timedelta(seconds=round(dur_sec))
        else:
            dur_sec = 0
            dur_obj = datetime.timedelta(seconds=0)

        try: b_no = int(str(ws_raw.cell(r, 4).value).strip())
        except: b_no = str(ws_raw.cell(r, 4).value).strip()

        t_val = ws_raw.cell(r, 6).value
        if isinstance(t_val, datetime.time):
            t_obj = t_val
        elif isinstance(t_val, datetime.datetime):
            t_obj = t_val.time()
        elif isinstance(t_val, str):
            try:
                t_obj = datetime.datetime.strptime(t_val.strip(), '%I:%M:%S %p').time()
            except:
                t_obj = datetime.datetime.strptime(t_val.strip(), '%H:%M:%S').time()
        else:
            t_obj = datetime.time(0, 0)

        records_by_date[d_str].append({
            'rem_raw': ws_raw.cell(r, 2).value or 'Overspeeding',
            'route': ws_raw.cell(r, 3).value,
            'bus_no': b_no,
            'date': date_obj,
            'time': t_obj,
            'coords': coord,
            'place': p_str,
            'speed': s_int,
            'duration': dur_obj,
            'dur_sec': dur_sec,
            'geofence': geo,
            'road_class': rem
        })

    print(f"Total raw data rows parsed: {total_raw_rows} (skipped {header_rows} Object/empty rows)")

    # Step 4: Process and Segregate into Daily Tabs
    target_dates = [
        ('2026-11-12', 'Nov 12'),
        ('2026-11-13', 'Nov 13'),
        ('2026-11-14', 'Nov 14'),
        ('2026-11-15', 'Nov 15')
    ]

    summary_stats = {}

    for d_str, tab_name in target_dates:
        raw_list = records_by_date[d_str]
        retained = []
        purged = 0
        for rec in raw_list:
            if rec['road_class'] == 'Expressway' and rec['speed'] <= 90:
                purged += 1
            else:
                retained.append(rec)

        if tab_name in wb.sheetnames:
            ws_target = wb[tab_name]
        else:
            ws_target = wb.create_sheet(title=tab_name)

        retained_cnt, high_cnt, bus_cnt = format_daily_sheet(ws_target, retained, d_str)
        exp_cnt = sum(1 for r in retained if r['road_class'] == 'Expressway')
        out_cnt = sum(1 for r in retained if r['road_class'] == 'Outside Expressway')

        summary_stats[tab_name] = {
            'date': d_str,
            'raw': len(raw_list),
            'purged': purged,
            'retained': retained_cnt,
            'expressway': exp_cnt,
            'outside': out_cnt,
            'highlights': high_cnt,
            'buses': bus_cnt
        }
        print(f"  Processed [{tab_name}] ({d_str}): Raw={len(raw_list)} | Purged={purged} | Retained={retained_cnt} (Exp={exp_cnt}, Out={out_cnt}) | Highlights={high_cnt} across {bus_cnt} buses")

    # Step 5: Save Workbook
    wb.save(TARGET_PATH)
    print(f"\nSuccessfully saved updated master workbook: {TARGET_PATH}")

    # Step 6: Post-Execution Verification
    print("\n=== Post-Execution Verification ===")
    v_wb = openpyxl.load_workbook(TARGET_PATH, data_only=True)
    print(f"Sheets present: {v_wb.sheetnames}")
    for _, tab_name in target_dates:
        v_ws = v_wb[tab_name]
        print(f"Sheet '{tab_name}': max_row={v_ws.max_row}, max_col={v_ws.max_column}")
        # Verify first row
        first_row = [v_ws.cell(2, c).value for c in range(1, 13)]
        last_row = [v_ws.cell(v_ws.max_row, c).value for c in range(1, 13)]
        print(f"  First Row: #{first_row[0]} Bus={first_row[3]} Speed={first_row[8]} Geo={first_row[10]} Road={first_row[11]}")
        print(f"  Last Row:  #{last_row[0]} Bus={last_row[3]} Speed={last_row[8]} Geo={last_row[10]} Road={last_row[11]}")

    print("\n--- Pipeline Successfully Completed! ---")
    return summary_stats

if __name__ == '__main__':
    run()
