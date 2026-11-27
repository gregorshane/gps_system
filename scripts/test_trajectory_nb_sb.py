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

                    by_bus[b_no].append({
                        'dt': dt, 'lat': lat, 'lon': lon, 'speed': spd,
                        'place': parts[1].strip() if len(parts) > 1 else cells[5].strip()
                    })

matches = 0
total_checked = 0

for b, orig in orig_map.items():
    rows = by_bus.get(b, [])
    rows.sort(key=lambda x: x['dt'])
    orig_t_str = orig['time'].strftime('%H:%M:%S') if hasattr(orig['time'], 'strftime') else str(orig['time'])
    
    peak_idx = None
    for idx, r in enumerate(rows):
        if r['dt'].strftime('%H:%M:%S') == orig_t_str:
            peak_idx = idx
            break
    
    way_calc = 'UNKNOWN'
    if peak_idx is not None:
        lat_curr = rows[peak_idx]['lat']
        # check adjacent pings within 30 mins
        prev_p = [rows[i] for i in range(peak_idx - 1, -1, -1) if rows[i]['lat'] is not None and abs((rows[peak_idx]['dt'] - rows[i]['dt']).total_seconds()) < 1800]
        next_p = [rows[i] for i in range(peak_idx + 1, len(rows)) if rows[i]['lat'] is not None and abs((rows[i]['dt'] - rows[peak_idx]['dt']).total_seconds()) < 1800]
        
        if prev_p:
            delta = lat_curr - prev_p[0]['lat']
            way_calc = 'NB' if delta > 0.0005 else ('SB' if delta < -0.0005 else 'FLAT')
        elif next_p:
            delta = next_p[0]['lat'] - lat_curr
            way_calc = 'NB' if delta > 0.0005 else ('SB' if delta < -0.0005 else 'FLAT')
    
    man_way = orig['way']
    is_m = (man_way == way_calc)
    if is_m: matches += 1
    total_checked += 1
    print(f"Bus {b:5} | Peak {orig_t_str} | Manual: {man_way:2} | Trajectory: {way_calc:2} | Match: {is_m}")

print(f"\nTrajectory matching rate against manual: {matches} / {total_checked}")
