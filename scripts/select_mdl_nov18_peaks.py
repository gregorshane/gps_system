import re
from lxml import html
from collections import defaultdict
import datetime

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"
tree = html.fromstring(open(raw_path, 'rb').read())

def parse_duration_to_seconds(dur_str):
    dur_str = dur_str.strip()
    secs = 0
    m_h = re.search(r'(\d+)\s*h', dur_str)
    m_m = re.search(r'(\d+)\s*min', dur_str)
    m_s = re.search(r'(\d+)\s*s', dur_str)
    if m_h: secs += int(m_h.group(1)) * 3600
    if m_m: secs += int(m_m.group(1)) * 60
    if m_s: secs += int(m_s.group(1))
    return secs

buses_data = defaultdict(list)
current_bus = None
current_route = None

for t in tree.xpath('//table'):
    rs = t.xpath('.//tr')
    if not rs: continue
    fc = [td.text_content().strip() for td in rs[0].xpath('./th|./td')]
    if len(fc)>=2 and fc[0].lower().startswith('object'):
        parts = fc[1].split()
        current_bus = parts[-1]
        current_route = ' '.join(parts[:-1])
    elif len(fc)>=6 and 'start' in fc[0].lower():
        for r in rs[1:]:
            c = [td.text_content().strip() for td in r.xpath('./td|./th')]
            if len(c)>=6:
                spd = int(re.search(r'(\d+)', c[3]).group(1)) if re.search(r'(\d+)', c[3]) else 0
                dur_secs = parse_duration_to_seconds(c[2])
                pos = c[5]
                if ' - ' in pos:
                    coords, place = pos.split(' - ', 1)
                else:
                    coords, place = "", pos
                buses_data[(current_route, current_bus)].append({
                    'start': c[0],
                    'end': c[1],
                    'duration_str': c[2],
                    'duration_secs': dur_secs,
                    'speed': spd,
                    'coords': coords.strip(),
                    'place': place.strip(),
                    'raw_pos': pos
                })

print("="*80)
print("PEAK SPEED SELECTION (WITH DURATION TIEBREAKER)")
print("="*80)

peaks = {}
for (route, bus), items in sorted(buses_data.items(), key=lambda x: int(x[0][1])):
    # Sort items by speed desc, duration desc, start asc
    sorted_items = sorted(items, key=lambda x: (x['speed'], x['duration_secs'], -items.index(x)), reverse=True)
    peak_item = sorted_items[0]
    peaks[bus] = {
        'route': route,
        'peak': peak_item,
        'all_items': items
    }
    print(f"\nBus {bus} ({route}) — Total Events: {len(items)}")
    print(f"  --> WINNING PEAK: {peak_item['start']} | {peak_item['speed']} kph | {peak_item['duration_str']} ({peak_item['duration_secs']}s)")
    print(f"      Coords: {peak_item['coords']}")
    print(f"      Place:  {peak_item['place']}")
    if len(items) > 1:
        print("      Other candidates:")
        for other in sorted_items[1:]:
            print(f"        {other['start']} | {other['speed']} kph | {other['duration_str']} ({other['duration_secs']}s)")
