import os, sys, re, datetime
from lxml import html
from collections import defaultdict

raw_file = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\BTCI_Nov 19.xls"
sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain\scripts")
from process_btci_overspeeding_nov17_18 import map_btci_full

with open(raw_file, "rb") as f:
    tree = html.fromstring(f.read())
tables = tree.xpath("//table")

all_pings = defaultdict(list)
for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$", obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-11-19"):
                start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")
                parts = pos_str.split(" - ", 1)
                coords = parts[0].strip() if len(parts) > 1 else ""
                place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                m_lat = re.search(r"([\d\.]+)\s*°,\s*([\d\.]+)\s*°", coords)
                lat = float(m_lat.group(1)) if m_lat else None
                lon = float(m_lat.group(2)) if m_lat else None
                s_clean = spd_str.replace("kph", "").replace("km/h", "").strip()
                spd = int(s_clean) if s_clean.isdigit() else 0
                geo, road_cat = map_btci_full(place)
                all_pings[b_no].append({
                    "dt": dt, "time_str": dt.strftime("%H:%M:%S"),
                    "speed": spd, "dur": dur_str, "geo": geo, "road_cat": road_cat,
                    "lat": lat, "lon": lon, "place": place
                })

for b in [119, 137, 336, 727, 736, 743, 756, 758, 2610]:
    pings = sorted(all_pings[b], key=lambda x: x["dt"])
    print(f"\n==================== BUS {b} ({len(pings)} pings) ====================")
    for p in pings:
        print(f"[{p['time_str']}] {p['speed']:3d} kph ({p['dur']:>7s}) @ {p['geo']:8s} | Lat: {p['lat']:7.4f}, Lon: {p['lon']:8.4f} | {p['place'][:60]}")
