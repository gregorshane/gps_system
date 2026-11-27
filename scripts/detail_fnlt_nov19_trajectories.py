import re
import datetime
from lxml import html
from collections import defaultdict

raw_file = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 19.xls"
tree = html.parse(raw_file)
tables = tree.xpath("//table")

records = []
for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"

        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z0-9]+)?$", obj_name)
        if m:
            r_text, b_no = m.group(1).strip(), int(m.group(2))
        else:
            r_text, b_no = obj_name, 0

        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-11-19"):
                start_str, end_str, dur_str, spd_str, avg_str, pos_str = cells[0], cells[1], cells[2], cells[3], cells[4], cells[5]
                dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")

                parts = pos_str.split(" - ", 1)
                coords = parts[0].strip() if len(parts) > 1 else ""
                place = parts[1].strip() if len(parts) > 1 else pos_str.strip()

                lat, lng = 0.0, 0.0
                m_c = re.findall(r"[-+]?\d*\.\d+|\d+", coords)
                if len(m_c) >= 2:
                    lat, lng = float(m_c[0]), float(m_c[1])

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

                records.append({
                    "route": r_text,
                    "bus_no": b_no,
                    "dt": dt,
                    "time_str": dt.strftime("%H:%M:%S"),
                    "coords": coords,
                    "lat": lat,
                    "lng": lng,
                    "place": place,
                    "speed": spd,
                    "dur_sec": dur_sec,
                    "dur_str": dur_str
                })

retained = [r for r in records if r["dur_sec"] >= 30]
by_bus = defaultdict(list)
for r in retained:
    by_bus[r["bus_no"]].append(r)

peaks = {}
for bus, bus_rows in by_bus.items():
    peak_row = max(bus_rows, key=lambda x: (x["speed"], x["dur_sec"]))
    peaks[bus] = peak_row

all_by_bus = defaultdict(list)
for r in records:
    all_by_bus[r["bus_no"]].append(r)

for b in all_by_bus:
    all_by_bus[b].sort(key=lambda x: x["dt"])

for bus in sorted(peaks.keys()):
    pk = peaks[bus]
    all_rows = all_by_bus[bus]
    pk_idx = -1
    for idx, r in enumerate(all_rows):
        if r["time_str"] == pk["time_str"] and r["speed"] == pk["speed"]:
            pk_idx = idx
            break

    # Determine direction
    # Compare with previous point or next point
    prev_r = all_rows[pk_idx - 1] if pk_idx > 0 else None
    next_r = all_rows[pk_idx + 1] if pk_idx < len(all_rows) - 1 else None

    # Determine delta
    dir_lat = ""
    dir_lng = ""
    if prev_r:
        d_lat = pk["lat"] - prev_r["lat"]
        d_lng = pk["lng"] - prev_r["lng"]
        dir_lat_prev = "NB" if d_lat > 0 else "SB"
    else:
        dir_lat_prev = "N/A"

    if next_r:
        d_lat_next = next_r["lat"] - pk["lat"]
        d_lng_next = next_r["lng"] - pk["lng"]
        dir_lat_next = "NB" if d_lat_next > 0 else "SB"
    else:
        dir_lat_next = "N/A"

    print(f"BUS {bus:4d} | Peak: {pk['time_str']} ({pk['speed']} kph) | Prev Lat Dir: {dir_lat_prev} | Next Lat Dir: {dir_lat_next}")
    if prev_r:
        print(f"   PREV: [{prev_r['time_str']}] {prev_r['lat']:.5f}, {prev_r['lng']:.5f} | {prev_r['place'][:40]}")
    print(f"   PEAK: [{pk['time_str']}] {pk['lat']:.5f}, {pk['lng']:.5f} | {pk['place'][:40]}")
    if next_r:
        print(f"   NEXT: [{next_r['time_str']}] {next_r['lat']:.5f}, {next_r['lng']:.5f} | {next_r['place'][:40]}")
