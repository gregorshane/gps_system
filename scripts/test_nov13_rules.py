import os, sys, re, datetime
from lxml import html
import openpyxl
from collections import defaultdict

sys.path.insert(0, r'C:\Users\USER\Desktop\AIBrain')
from scripts.process_cisco_overspeeding_nov13_portal import overrides_all

RAW_FILE = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Portal 2026\November 2026\CISCO_Nov 13.xls'
MASTER_FILE = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\AI REPORTS\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026.xlsx'
ORIG_FILE = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Cisco Overspeeding Reports\SQBLI & LCTI OS_Nov 12-18, 2026 - ORIG.xlsx'

wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
ws_geo = wb['Route-Geo']
known_geo = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 11).value)).strip().lower(): str(ws_geo.cell(r, 12).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 11).value}
rem_dict = {re.sub(r'\s+', ' ', str(ws_geo.cell(r, 14).value)).strip().lower(): str(ws_geo.cell(r, 15).value).strip() for r in range(2, ws_geo.max_row+1) if ws_geo.cell(r, 14).value}

with open(RAW_FILE, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
raw_records = []
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

        if i + 1 < len(tables):
            for tr in tables[i+1].xpath('.//tr[td]'):
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6:
                    start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                    dt = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                    parts = pos_str.split(' - ', 1)
                    coords = parts[0].strip() if len(parts) > 1 else ''
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                    p_clean = re.sub(r'\s+', ' ', place).strip().lower()
                    s_clean = spd_str.replace('kph', '').replace('km/h', '').strip()
                    s_int = int(s_clean) if s_clean.isdigit() else 0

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

                    if p_clean in overrides_all:
                        geo, rem = overrides_all[p_clean]
                    elif p_clean in known_geo:
                        geo = known_geo[p_clean]
                        rem = rem_dict.get(p_clean, 'Expressway' if any(exp in geo for exp in ['NLEX', 'SCTEX', 'TPLEX', 'SLEX', 'SKYWAY', 'MCX', 'CALAX', 'CSR']) else 'Outside Expressway')
                    else:
                        geo = 'UNKNOWN'
                        rem = 'UNKNOWN'

                    raw_records.append({
                        'route': r_text, 'bus_no': b_no, 'dt': dt, 'coords': coords, 'place': place,
                        'speed': s_int, 'duration_sec': dur_sec, 'duration_str': dur_str,
                        'geofence': geo, 'remarks': rem
                    })

final_records = [r for r in raw_records if r['duration_sec'] > 60 and not (r['remarks'] == 'Expressway' and r['speed'] <= 90)]
print('Final retained count:', len(final_records))

# Evaluate peak highlights per bus per category
exp_by_bus = defaultdict(list)
out_by_bus = defaultdict(list)

for idx, r in enumerate(final_records):
    if r['remarks'] == 'Expressway':
        exp_by_bus[r['bus_no']].append((idx, r['speed'], r['duration_sec']))
    elif r['remarks'] == 'Outside Expressway':
        out_by_bus[r['bus_no']].append((idx, r['speed'], r['duration_sec']))

highlights = set()

for b_no, lst in exp_by_bus.items():
    best = max(lst, key=lambda x: (x[1], x[2]))
    highlights.add(best[0])

for b_no, lst in out_by_bus.items():
    best = max(lst, key=lambda x: (x[1], x[2]))
    highlights.add(best[0])

all_buses = set(r['bus_no'] for r in final_records)
print(f'Total buses: {len(all_buses)}')
print(f'Buses with Expressway records: {len(exp_by_bus)}')
print(f'Buses with Outside Expressway records: {len(out_by_bus)}')
print(f'Total peak highlights: {len(highlights)}')

# Compare with ORIG Nov 13 highlights
wb_orig_styles = openpyxl.load_workbook(ORIG_FILE, data_only=False)
ws_orig_styles = wb_orig_styles['Nov 13']
orig_highlights = []
for r in range(2, ws_orig_styles.max_row + 1):
    cell = ws_orig_styles.cell(row=r, column=9)
    if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
        rgb = str(cell.fill.start_color.rgb)
        if 'FFFF' in rgb or 'FF00' in rgb or rgb == 'FFFFFF00':
            orig_highlights.append((ws_orig_styles.cell(row=r, column=4).value, ws_orig_styles.cell(row=r, column=6).value, cell.value))

print(f'ORIG Nov 13 total yellow speed highlights: {len(orig_highlights)}')
