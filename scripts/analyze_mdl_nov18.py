import os
import re
from lxml import html
from collections import defaultdict

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"

with open(raw_path, 'r', encoding='utf-8', errors='ignore') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
print(f"Total tables: {len(tables)}")

buses_data = defaultdict(list)
current_bus = None
current_route = None

for table in tables:
    rows = table.xpath('.//tr')
    if not rows:
        continue
    first_cells = [td.text_content().strip() for td in rows[0].xpath('./th | ./td')]
    if len(first_cells) >= 2 and first_cells[0].lower().startswith('object'):
        obj_name = first_cells[1]
        parts = obj_name.split()
        if len(parts) >= 2:
            current_route = parts[0]
            current_bus = parts[1]
        else:
            current_route = 'MDL'
            current_bus = obj_name
        continue
    
    # Check if data table
    if len(first_cells) >= 6 and 'start' in first_cells[0].lower():
        # Data rows
        for r in rows[1:]:
            cells = [td.text_content().strip() for td in r.xpath('./td | ./th')]
            if len(cells) >= 6:
                start_time = cells[0]
                end_time = cells[1]
                duration_str = cells[2]
                top_speed_str = cells[3]
                avg_speed_str = cells[4]
                pos_str = cells[5]
                
                # Parse speed
                spd_m = re.search(r'(\d+)', top_speed_str)
                spd = int(spd_m.group(1)) if spd_m else 0
                
                # Parse coordinates and place
                coords = ""
                place = pos_str
                if ' - ' in pos_str:
                    coords_part, place_part = pos_str.split(' - ', 1)
                    coords = coords_part.strip()
                    place = place_part.strip()
                
                buses_data[(current_route, current_bus)].append({
                    'start': start_time,
                    'end': end_time,
                    'duration_str': duration_str,
                    'speed': spd,
                    'coords': coords,
                    'place': place,
                    'raw_pos': pos_str
                })

print(f"\nUnique Buses found: {len(buses_data)}")
for (route, bus), items in sorted(buses_data.items(), key=lambda x: (int(x[0][1]) if x[0][1].isdigit() else 99999)):
    print(f"\nBus {bus} (Route: {route}) — {len(items)} events:")
    for item in items:
        print(f"  {item['start']} | {item['speed']} kph | {item['duration_str']} | {item['coords']} | {item['place'][:60]}")
