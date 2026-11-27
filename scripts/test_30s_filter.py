import openpyxl, re, datetime
from lxml import html
from collections import defaultdict

raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
raw_records = []

for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        m = re.search(r'^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$', obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

        if i + 1 < len(tables):
            trs = tables[i+1].xpath('.//tr[td]')
            for tr in trs:
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6 and cells[0].startswith('2026-'):
                    start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                    dt = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                    parts = pos_str.split(' - ', 1)
                    coords = parts[0].strip() if len(parts) > 1 else ''
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()

                    m_lat = re.search(r'([\d\.]+)\s*°,\s*([\d\.]+)\s*°', coords)
                    lat = float(m_lat.group(1)) if m_lat else None
                    lon = float(m_lat.group(2)) if m_lat else None

                    s_clean = spd_str.replace('kph', '').replace('km/h', '').strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0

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

                    raw_records.append({
                        'route': r_text, 'bus_no': b_no, 'obj_name': obj_name,
                        'dt': dt, 'time_str': dt.strftime('%H:%M:%S'), 'coords': coords,
                        'place': place, 'speed': spd, 'dur_str': dur_str, 'dur_sec': dur_sec,
                        'lat': lat, 'lon': lon
                    })

print(f'Total raw records: {len(raw_records)}')
below_30 = [r for r in raw_records if r['dur_sec'] < 30]
ge_30 = [r for r in raw_records if r['dur_sec'] >= 30]

print(f'Records with Duration < 30s (to purge): {len(below_30)}')
print(f'Records with Duration >= 30s (retained): {len(ge_30)}')

# Unique buses with >= 30s records
by_bus_ge30 = defaultdict(list)
for r in ge_30:
    by_bus_ge30[r['bus_no']].append(r)

print(f'Unique buses with duration >= 30s: {len(by_bus_ge30)}')

# Compare with Original.xlsx buses (20 buses)
wb_orig = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_orig = wb_orig['11']
orig_buses = set(ws_orig.cell(r, 5).value for r in range(2, ws_orig.max_row + 1))
print(f'Original buses count: {len(orig_buses)}')

print('Buses in Original NOT in ge_30:', [b for b in orig_buses if b not in by_bus_ge30])
print('Buses in ge_30 NOT in Original:', [b for b in sorted(by_bus_ge30.keys()) if b not in orig_buses])
