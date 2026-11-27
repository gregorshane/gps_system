import openpyxl, re, datetime
from lxml import html
from collections import defaultdict

# 1. Load Original Nov 11 rows
wb_orig = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_orig = wb_orig['11']
orig_rows = []
for r in range(2, ws_orig.max_row + 1):
    route = ws_orig.cell(r, 4).value
    bus = ws_orig.cell(r, 5).value
    dt_val = ws_orig.cell(r, 6).value
    t_val = ws_orig.cell(r, 7).value
    place = ws_orig.cell(r, 8).value
    spd = ws_orig.cell(r, 9).value
    dur = ws_orig.cell(r, 10).value
    way = ws_orig.cell(r, 11).value
    orig_rows.append({
        'row': r, 'route': route, 'bus': bus, 'time': t_val,
        'speed': spd, 'duration': dur, 'way': way, 'place': place
    })

print(f'Total rows in Original: {len(orig_rows)}')
print('Buses in Original:', [r['bus'] for r in orig_rows])

# 2. Parse Raw portal
raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
portal_records = []
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', obj_name)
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

                    portal_records.append({
                        'route': r_text, 'bus_no': b_no, 'dt': dt, 'time_obj': dt.time(),
                        'coords': coords, 'place': place, 'speed': spd,
                        'duration_sec': dur_sec, 'duration_str': dur_str
                    })

print(f'Total portal records: {len(portal_records)}')

by_bus = defaultdict(list)
for r in portal_records:
    by_bus[r['bus_no']].append(r)

print(f'Unique buses in portal: {len(by_bus)}')

matches = 0
for orig in orig_rows:
    b = orig['bus']
    p_rows = by_bus.get(b, [])
    if not p_rows:
        print(f'Bus {b} NOT found in portal!')
    else:
        max_spd = max(r['speed'] for r in p_rows)
        max_rows = [r for r in p_rows if r['speed'] == max_spd]
        best_row = max(max_rows, key=lambda x: x['duration_sec'])
        orig_t_str = orig['time'].strftime('%H:%M:%S') if hasattr(orig['time'], 'strftime') else str(orig['time'])
        best_t_str = best_row['time_obj'].strftime('%H:%M:%S')
        is_match = (orig['speed'] == best_row['speed'] and orig_t_str == best_t_str)
        if is_match: matches += 1
        print(f"Bus {b:5} | Orig: {orig['speed']}kph @ {orig_t_str} | Portal Peak: {best_row['speed']}kph @ {best_t_str} (dur={best_row['duration_str']}) | Match: {is_match} | Way: {orig['way']}")

print(f'\nTotal exact matches with Original: {matches} / {len(orig_rows)}')
