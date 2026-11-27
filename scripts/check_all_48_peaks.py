import openpyxl, re, datetime
from lxml import html
from collections import defaultdict

# 1. Load Original Nov 11 rows
wb_orig = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_orig = wb_orig['11']
orig_map = {}
for r in range(2, ws_orig.max_row + 1):
    bus = ws_orig.cell(r, 5).value
    orig_map[bus] = {
        'time': ws_orig.cell(r, 7).value,
        'speed': ws_orig.cell(r, 9).value,
        'way': ws_orig.cell(r, 11).value
    }

# 2. Parse raw portal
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

print(f'Total unique buses: {len(by_bus)}')

def determine_direction(rows, peak_idx):
    lat_curr = rows[peak_idx]['lat']
    if lat_curr is None:
        return 'UNKNOWN'
    
    # Check prior pings within 60 mins
    prev_p = [rows[i] for i in range(peak_idx - 1, -1, -1) if rows[i]['lat'] is not None and abs((rows[peak_idx]['dt'] - rows[i]['dt']).total_seconds()) < 3600]
    next_p = [rows[i] for i in range(peak_idx + 1, len(rows)) if rows[i]['lat'] is not None and abs((rows[i]['dt'] - rows[peak_idx]['dt']).total_seconds()) < 3600]
    
    if prev_p:
        delta = lat_curr - prev_p[0]['lat']
        if delta > 0.0003: return 'NB'
        elif delta < -0.0003: return 'SB'
    if next_p:
        delta = next_p[0]['lat'] - lat_curr
        if delta > 0.0003: return 'NB'
        elif delta < -0.0003: return 'SB'
        
    # If no adjacent pings or very close, check route / place context
    pl = rows[peak_idx]['place'].lower()
    # If near Manila heading up or down
    return 'UNKNOWN'

results = []
for b_no in sorted(by_bus.keys()):
    rows = by_bus[b_no]
    rows.sort(key=lambda x: x['dt'])
    
    max_spd = max(r['speed'] for r in rows)
    max_rows = [r for r in rows if r['speed'] == max_spd]
    best_row = max(max_rows, key=lambda x: x['duration_sec'])
    peak_idx = rows.index(best_row)
    
    calc_way = determine_direction(rows, peak_idx)
    orig_info = orig_map.get(b_no)
    orig_way = orig_info['way'] if orig_info else None
    
    results.append({
        'bus_no': b_no, 'route': best_row['route'], 'speed': max_spd,
        'time': best_row['time_str'], 'dur': best_row['duration_str'],
        'calc_way': calc_way, 'orig_way': orig_way,
        'place': best_row['place']
    })

for r in results:
    match_str = f"MATCH ({r['orig_way']})" if r['orig_way'] == r['calc_way'] else (f"DIFF (Orig={r['orig_way']})" if r['orig_way'] else "NEW")
    print(f"Bus {r['bus_no']:5} ({r['route']:12}) | Peak {r['speed']:3}kph @ {r['time']} ({r['dur']:7}) | Way: {r['calc_way']:7} | {match_str} | Place: {r['place'][:40]}")
