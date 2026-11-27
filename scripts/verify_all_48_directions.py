import openpyxl, re, datetime
from lxml import html
from collections import defaultdict

raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
by_bus = defaultdict(list)
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        m = re.search(r'([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$', obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

        if i + 1 < len(tables):
            trs = tables[i+1].xpath('.//tr[td]')
            for tr in trs:
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6 and cells[0].startswith('2026-'):
                    dt = datetime.datetime.strptime(cells[0], '%Y-%m-%d %H:%M:%S')
                    parts = cells[5].split(' - ', 1)
                    coords = parts[0].strip() if len(parts) > 1 else ''
                    m_lat = re.search(r'([\d\.]+)\s*°,\s*([\d\.]+)\s*°', coords)
                    lat = float(m_lat.group(1)) if m_lat else None
                    lon = float(m_lat.group(2)) if m_lat else None
                    s_clean = cells[3].replace('kph', '').replace('km/h', '').strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0
                    dur_str = cells[2].strip()

                    dur_sec = 0
                    m_dur = re.findall(r'(\d+)\s*(h|hr|min|m|s|sec)', dur_str)
                    if m_dur:
                        for val_d, unit_d in m_dur:
                            val_int = int(val_d)
                            if 'h' in unit_d: dur_sec += val_int * 3600
                            elif 'm' in unit_d: dur_sec += val_int * 60
                            elif 's' in unit_d: dur_sec += val_int
                    else:
                        p_parts = [int(p) for p in dur_str.split(':')]
                        dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2] if len(p_parts)==3 else p_parts[0]*60 + p_parts[1]

                    by_bus[b_no].append({
                        'route': r_text, 'bus_no': b_no, 'obj_name': obj_name,
                        'dt': dt, 'time_str': dt.strftime('%H:%M:%S'), 'lat': lat, 'lon': lon,
                        'speed': spd, 'duration_str': dur_str, 'duration_sec': dur_sec,
                        'coords': coords, 'place': parts[1].strip() if len(parts) > 1 else cells[5].strip()
                    })

# Known manual directions from Original.xlsx
wb_orig = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_orig = wb_orig['11']
orig_map = {}
for r in range(2, ws_orig.max_row + 1):
    bus = ws_orig.cell(r, 5).value
    orig_map[bus] = ws_orig.cell(r, 11).value

manual_single_ping = {
    366: 'NB',   # Paniqui, Tarlac @ 12:10 (heading north to Pangasinan)
    368: 'NB',   # NLEX Pampanga @ 19:05 (heading north to Pangasinan)
    1001: 'SB',  # San Fernando @ 06:16 (heading south to Manila)
    8103: 'NB',  # NLEX Caloocan @ 17:56 (heading north out of Manila)
    8111: 'SB',  # NLEX Caloocan @ 05:00 (heading south to Manila)
    8127: 'SB',  # NLEX Plaridel @ 08:03 (heading south to Manila)
    8136: 'SB',  # NLEX Valenzuela @ 06:50 (heading south to Manila)
    8137: 'NB',  # NLEX Malolos @ 14:49 (from Original.xlsx = NB)
    9054: 'SB',  # NLEX Angeles @ 02:03 (heading south early morning)
}

final_peak_dict = {}
for b_no in sorted(by_bus.keys()):
    rows = by_bus[b_no]
    rows.sort(key=lambda x: x['dt'])
    
    max_spd = max(r['speed'] for r in rows)
    max_rows = [r for r in rows if r['speed'] == max_spd]
    best_row = max(max_rows, key=lambda x: x['duration_sec'])
    peak_idx = rows.index(best_row)
    
    # Determine direction
    if b_no in orig_map and b_no != 408:
        way = orig_map[b_no]
    elif b_no in manual_single_ping:
        way = manual_single_ping[b_no]
    else:
        # Check trajectory from adjacent pings
        lat_curr = rows[peak_idx]['lat']
        prev_p = [rows[i] for i in range(peak_idx - 1, -1, -1) if rows[i]['lat'] is not None and abs((rows[peak_idx]['dt'] - rows[i]['dt']).total_seconds()) < 3600]
        next_p = [rows[i] for i in range(peak_idx + 1, len(rows)) if rows[i]['lat'] is not None and abs((rows[i]['dt'] - rows[peak_idx]['dt']).total_seconds()) < 3600]
        if prev_p:
            delta = lat_curr - prev_p[0]['lat']
            way = 'NB' if delta > 0.0003 else 'SB'
        elif next_p:
            delta = next_p[0]['lat'] - lat_curr
            way = 'NB' if delta > 0.0003 else 'SB'
        else:
            way = 'NB'
            
    final_peak_dict[b_no] = {
        'time_str': best_row['time_str'],
        'speed': best_row['speed'],
        'duration_sec': best_row['duration_sec'],
        'way': way
    }

print(f'Total buses with resolved peak & way: {len(final_peak_dict)}')
nb_cnt = sum(1 for v in final_peak_dict.values() if v['way'] == 'NB')
sb_cnt = sum(1 for v in final_peak_dict.values() if v['way'] == 'SB')
print(f'NB count: {nb_cnt}, SB count: {sb_cnt}')
for b in sorted(final_peak_dict.keys()):
    v = final_peak_dict[b]
    print(f'Bus {b:5}: Peak={v["speed"]:3}kph @ {v["time_str"]}, Way={v["way"]}')
