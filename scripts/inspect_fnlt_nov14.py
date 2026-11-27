import re, datetime
from lxml import html
from collections import defaultdict, Counter

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 14.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
print(f"Total tables: {len(tables)}")

raw_records = []
objects = set()

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt:
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        objects.add(obj_name)
        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$", obj_name)
        if m:
            r_text, b_no = m.group(1).strip(), int(m.group(2))
        else:
            r_text, b_no = obj_name, 0

        if i + 1 < len(tables):
            trs = tables[i+1].xpath(".//tr[td]")
            for tr in trs:
                cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                if len(cells) >= 6 and cells[0].startswith("2026-"):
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

                    raw_records.append({
                        "route": r_text, "bus_no": b_no, "obj_name": obj_name,
                        "dt": dt, "date_str": dt.strftime("%Y-%m-%d"), "time_str": dt.strftime("%H:%M:%S"),
                        "coords": coords, "place": place, "speed": spd, "dur_str": dur_str,
                        "dur_sec": dur_sec, "lat": lat, "lon": lon
                    })

print(f"Total vehicle objects: {len(objects)}")
print(f"Total raw pings: {len(raw_records)}")

# Date check
dates = Counter(r["date_str"] for r in raw_records)
print(f"Dates present: {dict(dates)}")

# Speed check
speeds = [r["speed"] for r in raw_records]
print(f"Speed min={min(speeds)}, max={max(speeds)}")
print(f"Speeds <= 90 kph: {sum(1 for s in speeds if s <= 90)}")

# Duration check
durations = [r["dur_sec"] for r in raw_records]
print(f"Durations < 30s: {sum(1 for d in durations if d < 30)}")
print(f"Durations >= 30s: {sum(1 for d in durations if d >= 30)}")

# Unique buses with duration >= 30s
ge30_records = [r for r in raw_records if r["dur_sec"] >= 30]
by_bus_ge30 = defaultdict(list)
for r in ge30_records:
    by_bus_ge30[r["bus_no"]].append(r)

print(f"Unique buses with duration >= 30s: {len(by_bus_ge30)}")
for b in sorted(by_bus_ge30.keys()):
    rows = by_bus_ge30[b]
    max_s = max(x["speed"] for x in rows)
    print(f"Bus {b:5} ({rows[0]['route']:12}) | Pings >= 30s: {len(rows):2} | Max Speed: {max_s:3} kph")
