import sys, os, re, datetime
sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")
from lxml import html
from collections import defaultdict
from scripts.test_geo_nov15_16 import map_place_to_geo

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 15-16.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")

for target_date in ["2026-11-15", "2026-11-16"]:
    print(f"\n=======================================================")
    print(f"               ANALYSIS FOR {target_date}")
    print(f"=======================================================")
    
    all_raw_pings_by_bus = defaultdict(list)
    ge30_records_by_bus = defaultdict(list)
    raw_count = 0
    exp_purge_count = 0
    dur_purge_count = 0
    
    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt and i + 1 < len(tables):
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
            m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$", obj_name)
            if m:
                r_text, b_no = m.group(1).strip(), int(m.group(2))
            else:
                r_text, b_no = obj_name, 0

            for tr in tables[i+1].xpath(".//tr[td]"):
                cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                if len(cells) >= 6 and cells[0].startswith(target_date):
                    raw_count += 1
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

                    rec = {
                        "route": r_text, "bus_no": b_no, "obj_name": obj_name,
                        "dt": dt, "date_str": dt.strftime("%Y-%m-%d"), "time_str": dt.strftime("%H:%M:%S"),
                        "coords": coords, "place": place, "speed": spd, "dur_str": dur_str, "dur_sec": dur_sec,
                        "lat": lat, "lon": lon, "geo": geo, "remarks": rem
                    }
                    all_raw_pings_by_bus[b_no].append(rec)
                    
                    if rem == "Expressway" and spd <= 90:
                        exp_purge_count += 1
                        continue
                        
                    if dur_sec < 30:
                        dur_purge_count += 1
                        continue
                        
                    ge30_records_by_bus[b_no].append(rec)

    total_qualifying = sum(len(v) for v in ge30_records_by_bus.values())
    print(f"Total Raw Pings on {target_date}: {raw_count}")
    print(f"Expressway <=90 Purged: {exp_purge_count}")
    print(f"Duration <30s Purged:   {dur_purge_count}")
    print(f"Qualifying Records (>=30s): {total_qualifying}")
    print(f"Unique Buses with Qualifying Records: {len(ge30_records_by_bus)}")

    # Direction and peak analysis
    results = []
    for b in sorted(ge30_records_by_bus.keys()):
        all_bus_pings = all_raw_pings_by_bus[b]
        all_bus_pings.sort(key=lambda x: x["dt"])

        ge30_rows = ge30_records_by_bus[b]
        max_spd = max(x["speed"] for x in ge30_rows)
        tied = [x for x in ge30_rows if x["speed"] == max_spd]
        best = max(tied, key=lambda x: x["dur_sec"])

        idx = all_bus_pings.index(best)
        lat_curr = best["lat"]
        lon_curr = best["lon"]

        prev_p = [all_bus_pings[k] for k in range(idx - 1, -1, -1) if all_bus_pings[k]["lat"] is not None and abs((best["dt"] - all_bus_pings[k]["dt"]).total_seconds()) < 3600]
        next_p = [all_bus_pings[k] for k in range(idx + 1, len(all_bus_pings)) if all_bus_pings[k]["lat"] is not None and abs((all_bus_pings[k]["dt"] - best["dt"]).total_seconds()) < 3600]

        way = "UNKNOWN"
        if prev_p:
            d_lat = lat_curr - prev_p[0]["lat"]
            d_lon = lon_curr - prev_p[0]["lon"]
            if abs(d_lat) > 0.0003:
                way = "NB" if d_lat > 0 else "SB"
            else:
                way = "SB" if d_lon > 0 else "NB"
        elif next_p:
            d_lat = next_p[0]["lat"] - lat_curr
            d_lon = next_p[0]["lon"] - lon_curr
            if abs(d_lat) > 0.0003:
                way = "NB" if d_lat > 0 else "SB"
            else:
                way = "SB" if d_lon > 0 else "NB"
        else:
            way = "ISOLATED"

        results.append((b, best, way, len(all_bus_pings), len(ge30_rows)))

    print(f"\nBuses for {target_date}:")
    nb_cnt, sb_cnt, unk_cnt = 0, 0, 0
    for b, best, way, n_all, n_ge30 in results:
        if way == "NB": nb_cnt += 1
        elif way == "SB": sb_cnt += 1
        else: unk_cnt += 1
        print(f"  Bus {b:5} | {best['route'][:12]:12} | All={n_all:3}, >=30s={n_ge30:2} | Peak {best['speed']:3}kph @ {best['time_str']} ({best['dur_str']:7}) | Way: {way:8} | {best['geo']:8} | {best['place'][:35]}")
    print(f"Summary: NB={nb_cnt}, SB={sb_cnt}, Other={unk_cnt} (Total={len(results)})")
