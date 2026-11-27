import os, sys, re, datetime
from lxml import html
from collections import defaultdict

raw_file = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 19.xls"
print("Raw file exists:", os.path.exists(raw_file))

with open(raw_file, "rb") as f:
    tree = html.fromstring(f.read())
tables = tree.xpath("//table")
print(f"Total tables: {len(tables)}")

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain\scripts")
from process_fnlt_overspeeding_nov17_18 import map_fnlt_full

raw_records = []
target_date = "2026-11-19"

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"

        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$", obj_name)
        if m:
            r_text, b_no = m.group(1).strip(), int(m.group(2))
        else:
            r_text, b_no = obj_name, 0

        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith(target_date):
                start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")

                parts = pos_str.split(" - ", 1)
                coords = parts[0].strip() if len(parts) > 1 else ""
                place = parts[1].strip() if len(parts) > 1 else pos_str.strip()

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

                geo, road_cat = map_fnlt_full(place, coords)

                raw_records.append({
                    "route": r_text,
                    "bus_no": b_no,
                    "dt": dt,
                    "date_obj": dt.date(),
                    "time_obj": dt.time(),
                    "time_str": dt.strftime("%H:%M:%S"),
                    "coords": coords,
                    "place": place,
                    "speed": spd,
                    "duration_str": dur_str,
                    "duration_sec": dur_sec,
                    "duration_td": datetime.timedelta(seconds=dur_sec),
                    "geofence": geo,
                    "remarks": road_cat
                })

print(f"Total raw records on {target_date}: {len(raw_records)}")

# Check unmapped
unmapped = [r for r in raw_records if r["geofence"] == "UNKNOWN"]
print(f"Unmapped geofences: {len(unmapped)}")
for u in unmapped[:15]:
    print(f"  UNKNOWN: place='{u['place']}' (coords: {u['coords']})")

exp_purged = [r for r in raw_records if r["remarks"] == "Expressway" and r["speed"] <= 90]
exp_filtered = [r for r in raw_records if not (r["remarks"] == "Expressway" and r["speed"] <= 90)]
print(f"Expressway <=90 purged: {len(exp_purged)}, retained: {len(exp_filtered)}")

dur_purged = [r for r in exp_filtered if r["duration_sec"] < 30]
final_records = [r for r in exp_filtered if r["duration_sec"] >= 30]
print(f"Duration <30s purged: {len(dur_purged)}, final retained: {len(final_records)}")

exp_count = sum(1 for r in final_records if r["remarks"] == "Expressway")
out_count = sum(1 for r in final_records if r["remarks"] == "Outside Expressway")
print(f"Final records: {len(final_records)} (Expressway: {exp_count}, Outside Expressway: {out_count})")

# Group by bus
by_bus = defaultdict(list)
for r in final_records:
    by_bus[r["bus_no"]].append(r)

print(f"\nUnique buses with retained records: {len(by_bus)}")
print(f"Buses: {sorted(by_bus.keys())}")
for b_no in sorted(by_bus.keys()):
    rows = by_bus[b_no]
    max_spd = max(x["speed"] for x in rows)
    tied_peaks = [x for x in rows if x["speed"] == max_spd]
    winning_row = max(tied_peaks, key=lambda x: x["duration_sec"])
    print(f"Bus {b_no:5d} ({winning_row['route']}): {len(rows):2d} rows | Peak: {winning_row['speed']} kph at {winning_row['time_str']} ({winning_row['duration_str']}) @ {winning_row['geofence']} ({winning_row['place'][:55]}) [{winning_row['coords']}]")
