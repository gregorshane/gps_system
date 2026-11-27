import os, sys, re, datetime
from lxml import html
from collections import defaultdict

raw_file = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\BTCI_Nov 19.xls"
sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain\scripts")
from process_btci_overspeeding_nov17_18 import map_btci_full

with open(raw_file, "rb") as f:
    tree = html.fromstring(f.read())
tables = tree.xpath("//table")

all_pings_by_bus = defaultdict(list)
raw_records = []
target_date = "2026-11-19"

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"

        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$", obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith(target_date):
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

                dur_sec = 0
                m_dur = re.findall(r"(\d+)\s*(h|hr|min|m|s|sec)", dur_str)
                if m_dur:
                    for val_d, unit_d in m_dur:
                        val_int = int(val_d)
                        if "h" in unit_d: dur_sec += val_int * 3600
                        elif "m" in unit_d: dur_sec += val_int * 60
                        elif "s" in unit_d: dur_sec += val_int
                else:
                    p_parts = [int(p) for p in dur_str.split(":")]
                    dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2] if len(p_parts)==3 else p_parts[0]*60 + p_parts[1]

                geo, road_cat = map_btci_full(place)
                if geo == "UNKNOWN" and "moncada" in place.lower() and "tarlac" in place.lower():
                    geo, road_cat = ("MAH-T", "Outside Expressway")

                rec = {
                    "route": r_text, "bus_no": b_no, "obj_name": obj_name, "dt": dt,
                    "date_str": dt.strftime("%Y-%m-%d"), "time_str": dt.strftime("%H:%M:%S"),
                    "coords": coords, "place": place, "lat": lat, "lon": lon, "speed": spd,
                    "duration_str": dur_str, "duration_sec": dur_sec, "geofence": geo, "remarks": road_cat
                }
                all_pings_by_bus[b_no].append(rec)
                if not (road_cat == "Expressway" and spd <= 90) and dur_sec >= 30:
                    raw_records.append(rec)

by_bus = defaultdict(list)
for r in raw_records:
    by_bus[r["bus_no"]].append(r)

print(f"Total buses with retained records: {len(by_bus)}")
for b in sorted(by_bus.keys()):
    rows = by_bus[b]
    max_s = max(x["speed"] for x in rows)
    tied = [x for x in rows if x["speed"] == max_s]
    win = max(tied, key=lambda x: x["duration_sec"])

    pings = sorted(all_pings_by_bus[b], key=lambda x: x["dt"])
    print(f"\n=======================================================")
    print(f"Bus {b} ({win['route']}) - Peak: {win['speed']} kph at {win['time_str']} ({win['duration_str']})")
    print(f"Peak location: {win['geofence']} | {win['place'][:70]} | coords: {win['coords']}")
    print(f"All pings for Bus {b} on {target_date} ({len(pings)} total):")
    for idx, p in enumerate(pings):
        is_peak = " *** PEAK ***" if p["dt"] == win["dt"] and p["speed"] == win["speed"] else ""
        print(f"  [{p['time_str']}] {p['speed']:3d} kph ({p['duration_str']:>8s}) @ {p['geofence']:8s} | Lat: {p['lat']}, Lon: {p['lon']} | {p['place'][:50]}{is_peak}")
