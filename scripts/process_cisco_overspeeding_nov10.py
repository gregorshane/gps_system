"""
Process CISCO Overspeeding Report for Nov 10, 2026
Implements SOP_CISCO_Route_and_Speed_Analysis_Final Instruction_11102026.docx
Updates BOTH:
1. C:\\Hazel File\\Report\\Overspeeding\\FNLT-BATAAN-MDL-CISCO\\CISCO Reports\\AI REPORTS\\Cisco Overspeeding Reports\\SQBLI & LCTI OS_Nov 05-11, 2026.xlsx
2. C:\\Hazel File\\Report\\Overspeeding\\FNLT-BATAAN-MDL-CISCO\\CISCO Reports\\Cisco Overspeeding Reports\\SQBLI & LCTI OS_Nov 05-11, 2026 - ORIG.xlsx
"""

import os
import shutil
import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from copy import copy

TARGET_PATHS = [
    # STRICT USER PREFERENCE: Only apply formatting & updates to AI REPORTS path
    r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 05-11, 2026.xlsx"
    # DO NOT touch formatting in "Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 05-11, 2026 - ORIG.xlsx"
]

def process_file(file_path):
    print(f"\n==========================================")
    print(f"Processing Target: {file_path}")
    print(f"==========================================")
    
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}, skipping.")
        return

    # Safety backup
    bak_path = file_path.replace('.xlsx', '.backup_pre_nov10.xlsx')
    shutil.copy2(file_path, bak_path)
    print(f"Safety backup created at: {bak_path}")

    wb = openpyxl.load_workbook(file_path)
    if 'Nov 10' not in wb.sheetnames:
        print(f"Error: 'Nov 10' sheet not found in {file_path}")
        return
        
    ws_nov10 = wb['Nov 10']
    ws_geo = wb['Route-Geo']

    # Dictionaries from Route-Geo
    known_geo = {str(ws_geo.cell(r, 11).value).strip().lower(): str(ws_geo.cell(r, 12).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 11).value}
    rem_dict = {str(ws_geo.cell(r, 14).value).strip().lower(): str(ws_geo.cell(r, 15).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 14).value}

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
        'nabuag overpass, mabini street, santa monica subdivision, santo niño, plaridel, bulacan, central luzon, 3004, philippines': ('NLEX-BU', 'Expressway')
    }

    data_rows = []
    purged_count = 0
    total_raw_rows = 0

    for r in range(2, ws_nov10.max_row + 1):
        coord = ws_nov10.cell(r, 7).value
        place = ws_nov10.cell(r, 8).value
        date_val = ws_nov10.cell(r, 5).value
        
        # Skip Object headers or empty rows
        if str(date_val).strip() == 'Object:' or (not coord and not place):
            continue
            
        total_raw_rows += 1
        p = str(place).strip() if place else ''
        p_lower = p.lower()
        
        geo = None
        rem = None
        
        if p_lower in overrides:
            geo, rem = overrides[p_lower]
        elif p_lower in known_geo:
            geo = known_geo[p_lower]
            rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')
        else:
            p_norm = p.replace('Tarlac Expressway', 'Subic-Clark-Tarlac Expressway').replace('La Union Expressway', 'Tarlac-Pangasinan-La Union Expressway').lower()
            if p_norm in known_geo:
                geo = known_geo[p_norm]
                rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')
            else:
                p_norm2 = p.replace('Tarlac Expressway', 'Tarlac-Pangasinan-La Union Expressway').replace('La Union Expressway', 'Tarlac-Pangasinan-La Union Expressway').lower()
                if p_norm2 in known_geo:
                    geo = known_geo[p_norm2]
                    rem = rem_dict.get(geo.lower(), 'Outside Expressway' if any(k in geo for k in ['MAH', 'RHW', 'BMR', 'PNVR', 'DRTH', 'ABR']) else 'Expressway')
                else:
                    raise ValueError(f"Unmapped place at row {r}: {p}")

        speed = ws_nov10.cell(r, 9).value
        try: s_int = int(str(speed).replace('kph', '').replace('km/h', '').strip()) if speed is not None else 0
        except: s_int = 0
        
        dur = ws_nov10.cell(r, 10).value
        if isinstance(dur, datetime.timedelta):
            dur_obj = dur
            dur_sec = dur.total_seconds()
        elif isinstance(dur, (int, float)):
            dur_sec = float(dur) * 86400 if dur < 1 else float(dur)
            dur_obj = datetime.timedelta(seconds=round(dur_sec))
        elif isinstance(dur, str):
            parts = [int(p_part) for p_part in dur.strip().split(':')]
            if len(parts) == 3:
                dur_sec = parts[0]*3600 + parts[1]*60 + parts[2]
            elif len(parts) == 2:
                dur_sec = parts[0]*60 + parts[1]
            else:
                dur_sec = int(parts[0])
            dur_obj = datetime.timedelta(seconds=dur_sec)
        else:
            dur_obj = datetime.timedelta(0)
            dur_sec = 0

        # Purge Rule: Expressway <= 90 km/h
        if rem == 'Expressway' and s_int <= 90:
            purged_count += 1
            continue

        if isinstance(date_val, datetime.datetime):
            d_obj = datetime.datetime(date_val.year, date_val.month, date_val.day, 0, 0)
            t_obj = date_val.time()
        else:
            dt = datetime.datetime.strptime(str(date_val).strip()[:19], '%Y-%m-%d %H:%M:%S')
            d_obj = datetime.datetime(dt.year, dt.month, dt.day, 0, 0)
            t_obj = dt.time()

        bus_raw = ws_nov10.cell(r, 4).value
        try: bus_num = int(bus_raw)
        except: bus_num = 999999

        data_rows.append({
            'orig_row': r,
            'remarks_b': 'Overspeeding',
            'route': str(ws_nov10.cell(r, 3).value).strip() if ws_nov10.cell(r, 3).value else '',
            'bus_raw': bus_raw,
            'bus_num': bus_num,
            'date': d_obj,
            'time': t_obj,
            'coord': str(coord).strip() if coord else '',
            'place': p,
            'speed': s_int,
            'dur_obj': dur_obj,
            'dur_sec': dur_sec,
            'geofence': geo,
            'remarks_l': rem
        })

    print(f"Total raw rows: {total_raw_rows} | Purged <= 90: {purged_count} | Retained: {len(data_rows)}")

    # Sort strictly by Bus No. Ascending then Time
    data_rows.sort(key=lambda x: (x['bus_num'], x['time'], x['orig_row']))

    # Peak Speed Determination
    buses = defaultdict(lambda: {'Expressway': [], 'Outside Expressway': []})
    for idx, rec in enumerate(data_rows):
        buses[rec['bus_raw']][rec['remarks_l']].append((idx, rec))

    winner_indices = set()
    for bus, cats in buses.items():
        for cat in ['Expressway', 'Outside Expressway']:
            items = cats[cat]
            if not items:
                continue
            items.sort(key=lambda x: (x[1]['speed'], x[1]['dur_sec']), reverse=True)
            winner_indices.add(items[0][0])

    print(f"Distinct buses: {len(buses)} | Highlights assigned: {len(winner_indices)}")

    # Write formatted rows
    header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    headers = ['#', 'Remarks', 'Route', 'Bus No.', 'Date', 'Time', 'Coordinates', 'Place', 'Speed', 'Duration', 'Geofence', 'Remarks']
    for c in range(1, 13):
        cell = ws_nov10.cell(1, c)
        cell.value = headers[c-1]
        cell.font = copy(header_font)
        cell.fill = copy(header_fill)
        cell.alignment = copy(header_align)

    col_widths = {
        'A': 6.5, 'B': 16.5, 'C': 19.0, 'D': 13.5, 'E': 19.5,
        'F': 20.0, 'G': 26.5, 'H': 150.5, 'I': 11.0, 'J': 13.5,
        'K': 11.0, 'L': 20.5
    }
    for col_letter, width in col_widths.items():
        ws_nov10.column_dimensions[col_letter].width = width

    font_data = Font(name='Calibri', size=11)
    align_center = Alignment(horizontal='center', vertical='center')
    yellow_fill = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')
    no_fill = PatternFill(fill_type=None)

    # Clear old data
    for r in range(2, max(ws_nov10.max_row + 1, len(data_rows) + 20)):
        for c in range(1, 17):
            cell = ws_nov10.cell(r, c)
            cell.value = None
            cell.fill = no_fill

    for idx, rec in enumerate(data_rows):
        row_num = idx + 2
        ws_nov10.cell(row_num, 1, str(idx + 1))
        ws_nov10.cell(row_num, 2, rec['remarks_b'])
        ws_nov10.cell(row_num, 3, rec['route'])
        ws_nov10.cell(row_num, 4, rec['bus_num'])
        ws_nov10.cell(row_num, 5, rec['date'])
        ws_nov10.cell(row_num, 6, rec['time'])
        ws_nov10.cell(row_num, 7, rec['coord'])
        ws_nov10.cell(row_num, 8, rec['place'])
        ws_nov10.cell(row_num, 9, rec['speed'])
        ws_nov10.cell(row_num, 10, rec['dur_obj'])
        ws_nov10.cell(row_num, 11, rec['geofence'])
        ws_nov10.cell(row_num, 12, rec['remarks_l'])

        for c in range(1, 13):
            cell = ws_nov10.cell(row_num, c)
            cell.font = copy(font_data)
            cell.alignment = copy(align_center)
            
            if c == 5: cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif c == 6: cell.number_format = 'h:mm AM/PM'
            elif c == 10: cell.number_format = '[h]:mm:ss'
            else: cell.number_format = 'General'

            if c == 9 and idx in winner_indices:
                cell.fill = copy(yellow_fill)
            else:
                cell.fill = no_fill

    if ws_nov10.max_row > len(data_rows) + 1:
        ws_nov10.delete_rows(len(data_rows) + 2, ws_nov10.max_row - (len(data_rows) + 1))

    wb.save(file_path)
    print(f"SUCCESS: Saved {len(data_rows)} rows and {len(winner_indices)} highlights to {file_path}")

def main():
    for p in TARGET_PATHS:
        process_file(p)

if __name__ == '__main__':
    main()
