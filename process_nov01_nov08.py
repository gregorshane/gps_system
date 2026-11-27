import openpyxl, copy, shutil, os
from openpyxl.styles import PatternFill
from collections import defaultdict

def main():
    target_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Cisco Overspeeding Reports\SQBLI & LCTI OS_ Oct 29 - Nov 04, 2026 - Axcel.xlsx'
    bak_path = target_path + '.nov_raw.bak'
    
    if not os.path.exists(bak_path):
        shutil.copy2(target_path, bak_path)
        print(f'Backup created at: {bak_path}')
        
    print(f'Loading workbook: {target_path}')
    wb = openpyxl.load_workbook(target_path, data_only=False)
    
    ws_geo = wb['Route-Geo']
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

    # Find the active raw sheet (named 'Nov 01')
    raw_sheet_name = 'Nov 01' if 'Nov 01' in wb.sheetnames else [s for s in wb.sheetnames if s not in ['Route-Geo', 'Sheet1']][0]
    ws_src = wb[raw_sheet_name]
    
    headers = [ws_src.cell(1, c).value for c in range(1, 13)]
    col_widths = {openpyxl.utils.get_column_letter(c): ws_src.column_dimensions[openpyxl.utils.get_column_letter(c)].width for c in range(1, 13)}
    
    data_by_date = defaultdict(list)
    purged_count = 0
    
    for r in range(2, ws_src.max_row+1):
        coord = ws_src.cell(r, 7).value
        place = ws_src.cell(r, 8).value
        date_val = ws_src.cell(r, 5).value
        if date_val == 'Object:' or (not coord and not place):
            continue
            
        p = str(place).strip() if place else ''
        p_lower = p.lower()
        
        geo = None; rem = None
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

        d_str = date_val.strftime('%Y-%m-%d') if hasattr(date_val, 'strftime') else str(date_val)[:10]
        
        row_vals = [ws_src.cell(r, c).value for c in range(1, 13)]
        row_vals[10] = geo
        row_vals[11] = rem
        
        row_fmts = [ws_src.cell(r, c).number_format for c in range(1, 13)]
        
        speed = row_vals[8]
        dur = row_vals[9]
        try: s_int = int(str(speed).replace('kph', '').replace('km/h', '').strip()) if speed is not None else 0
        except: s_int = 0
        
        if hasattr(dur, 'total_seconds'): dur_sec = dur.total_seconds()
        elif isinstance(dur, (int, float)): dur_sec = dur * 86400
        else: dur_sec = 0
        
        bus_raw = row_vals[3]
        try: bus_num = int(bus_raw)
        except: bus_num = 999999
        
        # Purge rule: Expressway <= 90 km/h
        if rem == 'Expressway' and s_int <= 90:
            purged_count += 1
            continue
            
        data_by_date[d_str].append({
            'orig_row': r,
            'vals': row_vals,
            'fmts': row_fmts,
            'bus': bus_raw,
            'bus_num': bus_num,
            'time': row_vals[5],
            'speed_int': s_int,
            'dur_sec': dur_sec,
            'category': rem
        })

    print(f'Purged {purged_count} non-actionable Expressway rows (<= 90 km/h).')

    date_sheet_names = {
        '2026-11-01': 'Nov 01',
        '2026-11-02': 'Nov 02',
        '2026-11-03': 'Nov 03',
        '2026-11-04': 'Nov 04',
        '2026-11-05': 'Nov 05',
        '2026-11-06': 'Nov 06',
        '2026-11-07': 'Nov 07',
        '2026-11-08': 'Nov 08'
    }

    yellow_fill = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

    for d_str, records in sorted(data_by_date.items()):
        sname = date_sheet_names.get(d_str, d_str)
        if sname in wb.sheetnames:
            ws = wb[sname]
            ws.delete_rows(2, ws.max_row)
        else:
            ws = wb.create_sheet(title=sname)
            for c in range(1, 13):
                cell = ws.cell(1, c, headers[c-1])
                src_header = ws_src.cell(1, c)
                if src_header.font: cell.font = copy.copy(src_header.font)
                if src_header.fill: cell.fill = copy.copy(src_header.fill)
                if src_header.border: cell.border = copy.copy(src_header.border)
                if src_header.alignment: cell.alignment = copy.copy(src_header.alignment)
                
        for col_letter, width in col_widths.items():
            if width:
                ws.column_dimensions[col_letter].width = width
                
        # Sort by Bus No. Ascending
        records.sort(key=lambda x: (x['bus_num'], x['orig_row']))
        
        # Peak speed determination
        buses = defaultdict(lambda: {'Expressway': [], 'Outside Expressway': []})
        for idx, rec in enumerate(records):
            cat = rec['category']
            buses[rec['bus']][cat].append((idx, rec))
            
        winner_indices = set()
        for bus, cats in buses.items():
            for cat in ['Expressway', 'Outside Expressway']:
                items = cats[cat]
                if not items: continue
                items.sort(key=lambda x: (x[1]['speed_int'], x[1]['dur_sec']), reverse=True)
                winner_indices.add(items[0][0])

        for idx, rec in enumerate(records):
            row_num = idx + 2
            for c in range(1, 13):
                val = rec['vals'][c-1]
                if c == 1:
                    val = str(idx + 1)
                cell = ws.cell(row_num, c, val)
                fmt = rec['fmts'][c-1]
                if fmt: cell.number_format = fmt
                
                if c == 9 and idx in winner_indices:
                    cell.fill = copy.copy(yellow_fill)
                    
        print(f'Populated sheet {sname}: {len(records)} rows, {len(winner_indices)} peak highlights (Sorted by Bus No.)')

    # Reorder sheets chronologically
    order = ['Route-Geo', 'Sheet1', 'Nov 01', 'Nov 02', 'Nov 03', 'Nov 04', 'Nov 05', 'Nov 06', 'Nov 07', 'Nov 08']
    wb._sheets = [wb[s] for s in order if s in wb.sheetnames]

    wb.save(target_path)
    print(f'Successfully updated target workbook: {target_path}')

if __name__ == '__main__':
    main()
