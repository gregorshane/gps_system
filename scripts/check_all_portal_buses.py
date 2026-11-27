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
                    place = parts[1].strip() if len(parts) > 1 else cells[5].strip()
                    s_clean = cells[3].replace('kph', '').replace('km/h', '').strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0
                    dur_str = cells[2].strip()

                    by_bus[b_no].append({
                        'route': r_text, 'obj': obj_name, 'dt': dt, 'coords': coords,
                        'place': place, 'speed': spd, 'duration': dur_str
                    })

wb_orig = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_orig = wb_orig['11']
orig_buses = set(ws_orig.cell(r, 5).value for r in range(2, ws_orig.max_row + 1))

print(f'Total buses in portal: {len(by_bus)}')
print(f'Total buses in Original: {len(orig_buses)}')

print('\n--- BUSES IN ORIGINAL ---')
for b in sorted(by_bus.keys()):
    if b in orig_buses:
        rows = by_bus[b]
        max_s = max(r['speed'] for r in rows)
        p = [r for r in rows if r['speed'] == max_s][0]
        print(f"Bus {b:5} ({p['route']:12}) | Pings: {len(rows):3} | Peak: {p['speed']:3} kph @ {p['dt'].strftime('%H:%M:%S')} | Place: {p['place'][:50]}")

print('\n--- BUSES NOT IN ORIGINAL ---')
for b in sorted(by_bus.keys()):
    if b not in orig_buses:
        rows = by_bus[b]
        max_s = max(r['speed'] for r in rows)
        p = [r for r in rows if r['speed'] == max_s][0]
        print(f"Bus {b:5} ({p['route']:12}) | Pings: {len(rows):3} | Peak: {p['speed']:3} kph @ {p['dt'].strftime('%H:%M:%S')} | Place: {p['place'][:50]}")
