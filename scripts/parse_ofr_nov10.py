import os
import re
import datetime
import xlrd
from lxml import html
from collections import Counter

car_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 10 Car.xls"
vec_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 10 Vec.xls"

# 1. Parse Cartrack Nov 10
wb_c = xlrd.open_workbook(car_path)
ws_c = wb_c.sheet_by_index(0)
car_events = []
cur_geo = None

for r in range(ws_c.nrows):
    val0 = str(ws_c.cell_value(r, 0)).strip()
    if val0.lower().startswith('out of route'):
        cur_geo = val0
    elif val0.lower().startswith('geofence:'):
        cand = str(ws_c.cell_value(r+2, 0)).strip() if r+2 < ws_c.nrows else ''
        if not cand.lower().startswith('out of route'):
            cur_geo = None
        else:
            cur_geo = cand
            
    if cur_geo and 'out of route' in cur_geo.lower():
        desc = str(ws_c.cell_value(r, 1)).strip()
        arrival = ws_c.cell_value(r, 3)
        if desc and desc not in ['Description', 'Total'] and isinstance(arrival, (int, float)):
            m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', desc)
            r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (desc, 0)
            dt = xlrd.xldate_as_datetime(arrival, wb_c.datemode)
            car_events.append({
                'route': r_text,
                'bus_no': b_no,
                'date': dt.date(),
                'time': dt.time(),
                'geofence': cur_geo
            })

print(f"=== CARTRACK NOV 10 ===")
print(f"Total Car events: {len(car_events)}")
for e in car_events:
    print(f"  {e['date']} | {e['route']} {e['bus_no']} | {e['time']} | {e['geofence']}")

# 2. Parse Vectras Nov 10
with open(vec_path, 'rb') as f:
    tree = html.fromstring(f.read())
tables = tree.xpath('//table')
vec_events = []

for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        if i + 1 < len(tables):
            event_table = tables[i+1]
            rows = event_table.xpath('.//tr[td]')
            for tr in rows:
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 7 and cells[0] != 'Zone in':
                    m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', obj_name)
                    r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                    dt = datetime.datetime.strptime(cells[0], '%Y-%m-%d %H:%M:%S')
                    vec_events.append({
                        'route': r_text,
                        'bus_no': b_no,
                        'date': dt.date(),
                        'time': dt.time(),
                        'geofence': cells[5],
                        'position': cells[6]
                    })

print(f"\n=== VECTRAS NOV 10 ===")
print(f"Total Vec events: {len(vec_events)}")
vec_geos = Counter(e['geofence'] for e in vec_events)
for g, cnt in vec_geos.most_common():
    print(f"  {g}: {cnt}")
for e in vec_events:
    print(f"  {e['date']} | {e['route']} {e['bus_no']} | {e['time']} | {e['geofence']} | {e['position']}")
