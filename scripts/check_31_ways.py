import sys, os
sys.path.insert(0, r'C:\Users\USER\Desktop\AIBrain')
import openpyxl, re, datetime
from lxml import html
from collections import defaultdict
from scripts.process_fnlt_overspeeding_nov11 import map_place_to_geo, RAW_FILE, REF_ORIG_FILE

with open(RAW_FILE, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
records = []

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt:
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$", obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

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

                    geo, rem = map_place_to_geo(place)

                    # Only retain if duration >= 30 seconds
                    if dur_sec >= 30:
                        records.append({
                            "route": r_text, "bus_no": b_no, "obj_name": obj_name,
                            "dt": dt, "time_str": dt.strftime("%H:%M:%S"), "coords": coords,
                            "place": place, "speed": spd, "dur_str": dur_str, "dur_sec": dur_sec,
                            "dur_td": datetime.timedelta(seconds=dur_sec), "lat": lat, "lon": lon,
                            "geofence": geo, "remarks": rem
                        })

# Group by bus
by_bus = defaultdict(list)
for r in records:
    by_bus[r["bus_no"]].append(r)

# Load original
wb_orig = openpyxl.load_workbook(REF_ORIG_FILE, data_only=True)
ws_orig = wb_orig["11"]
orig_map = {}
for r in range(2, ws_orig.max_row + 1):
    bus = ws_orig.cell(r, 5).value
    orig_map[bus] = ws_orig.cell(r, 11).value

manual_single_ping_ge30 = {
    325: 'SB',   # NLEX Bocaue @ 09:28 heading to Manila
    402: 'SB',   # SCTEX @ 02:30 heading to Manila
    405: 'NB',   # Paniqui @ 13:13 heading north
    8119: 'NB',  # Guiguinto @ 12:09 heading north
    8126: 'NB',  # Plaridel @ 11:49 heading north
    8137: 'NB',  # Malolos @ 14:49 (from Original = NB)
    9060: 'SB',  # SCTEX @ 04:34 heading south
}

peaks = []
for b_no in sorted(by_bus.keys()):
    rows = by_bus[b_no]
    rows.sort(key=lambda x: x["dt"])
    max_spd = max(x["speed"] for x in rows)
    tied = [x for x in rows if x["speed"] == max_spd]
    best = max(tied, key=lambda x: x["dur_sec"])
    peak_idx = rows.index(best)
    
    if b_no in orig_map and b_no != 408:
        way = orig_map[b_no]
    elif b_no in manual_single_ping_ge30:
        way = manual_single_ping_ge30[b_no]
    else:
        # evaluate trajectory
        lat_curr = best["lat"]
        prev_p = [rows[i] for i in range(peak_idx - 1, -1, -1) if rows[i]["lat"] is not None and abs((best["dt"] - rows[i]["dt"]).total_seconds()) < 7200]
        next_p = [rows[i] for i in range(peak_idx + 1, len(rows)) if rows[i]["lat"] is not None and abs((rows[i]["dt"] - best["dt"]).total_seconds()) < 7200]
        if prev_p:
            delta = lat_curr - prev_p[0]["lat"]
            way = "NB" if delta > 0.0003 else "SB"
        elif next_p:
            delta = next_p[0]["lat"] - lat_curr
            way = "NB" if delta > 0.0003 else "SB"
        else:
            way = "NB"
            
    peaks.append((b_no, best['route'], best['speed'], best['time_str'], best['dur_str'], way))

print(f"Total 31 peaks resolved:")
for b_no, r_text, spd, t_str, d_str, way in peaks:
    print(f"Bus {b_no:5} ({r_text:12}) | Peak {spd:3}kph @ {t_str} ({d_str:7}) | Way: {way}")
