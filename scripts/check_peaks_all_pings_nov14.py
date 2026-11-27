import sys, os
sys.path.insert(0, r'C:\Users\USER\Desktop\AIBrain')
import re, datetime
from lxml import html
from collections import defaultdict
from scripts.test_geo_nov14_full import map_place_to_geo

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 14.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
all_records_by_bus = defaultdict(list)
ge30_records_by_bus = defaultdict(list)

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt:
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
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

                    rec = {
                        "route": r_text, "bus_no": b_no, "obj_name": obj_name,
                        "dt": dt, "time_str": dt.strftime("%H:%M:%S"), "coords": coords,
                        "place": place, "speed": spd, "dur_str": dur_str, "dur_sec": dur_sec,
                        "lat": lat, "lon": lon
                    }
                    all_records_by_bus[b_no].append(rec)
                    if dur_sec >= 30:
                        ge30_records_by_bus[b_no].append(rec)

single_candidates = [402, 405, 420, 426, 1001, 8085, 8098, 8107, 8111, 8119, 8126]
for b in sorted(ge30_records_by_bus.keys()):
    all_rows = all_records_by_bus[b]
    all_rows.sort(key=lambda x: x["dt"])
    
    ge30_rows = ge30_records_by_bus[b]
    max_spd = max(x["speed"] for x in ge30_rows)
    tied = [x for x in ge30_rows if x["speed"] == max_spd]
    best = max(tied, key=lambda x: x["dur_sec"])
    
    # Locate best in all_rows
    idx = all_rows.index(best)
    lat_curr = best["lat"]
    prev_p = [all_rows[i] for i in range(idx - 1, -1, -1) if all_rows[i]["lat"] is not None and abs((best["dt"] - all_rows[i]["dt"]).total_seconds()) < 3600]
    next_p = [all_rows[i] for i in range(idx + 1, len(all_rows)) if all_rows[i]["lat"] is not None and abs((all_rows[i]["dt"] - best["dt"]).total_seconds()) < 3600]
    
    way = "UNKNOWN"
    if prev_p:
        delta = lat_curr - prev_p[0]["lat"]
        way = "NB" if delta > 0.0003 else ("SB" if delta < -0.0003 else "FLAT")
    elif next_p:
        delta = next_p[0]["lat"] - lat_curr
        way = "NB" if delta > 0.0003 else ("SB" if delta < -0.0003 else "FLAT")
        
    print(f"Bus {b:5} | All pings={len(all_rows):2} | Peak {best['speed']:3}kph @ {best['time_str']} ({best['dur_str']:7}) | Way via all: {way:7} | Place: {best['place'][:45]}")
