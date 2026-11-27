import sys, os, re, datetime
from lxml import html
from collections import defaultdict

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")
from scripts.test_btci_nov14_16_sim import map_btci, RAW_PATH

with open(RAW_PATH, 'rb') as f:
    tree = html.fromstring(f.read())
tables = tree.xpath('//table')

def analyze_peaks_for_date(target_date):
    raw_records = []
    all_pings_by_bus = defaultdict(list)
    
    for i, table in enumerate(tables):
        txt = table.text_content()
        if 'Object:' in txt and i + 1 < len(tables):
            obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
            obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
            m = re.search(r'^([A-Za-z\s\.-]+?)\s*(\d+)(?:\s*-\s*[A-Za-z0-9]+)?$', obj_name)
            if m:
                r_text, b_no = m.group(1).strip(), int(m.group(2))
            else:
                r_text, b_no = obj_name, 0
                
            for tr in tables[i+1].xpath('.//tr[td]'):
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6:
                    start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                    dt = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                    parts = pos_str.split(' - ', 1)
                    coords = parts[0].strip() if len(parts) > 1 else ''
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                    m_lat = re.search(r'([\d\.]+)\s*°,\s*([\d\.]+)\s*°', coords)
                    lat = float(m_lat.group(1)) if m_lat else None
                    lon = float(m_lat.group(2)) if m_lat else None
                    s_clean = spd_str.replace('kph', '').replace('km/h', '').strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0
                    
                    dur_sec = 0
                    m_dur = re.findall(r'(\d+)\s*(h|hr|min|m|s|sec)', dur_str)
                    if m_dur:
                        for val_d, unit_d in m_dur:
                            val_int = int(val_d)
                            if 'h' in unit_d: dur_sec += val_int * 3600
                            elif 'm' in unit_d: dur_sec += val_int * 60
                            elif 's' in unit_d: dur_sec += val_int
                    else:
                        p_parts = [int(p) for p in dur_str.split(':')]
                        dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2] if len(p_parts)==3 else p_parts[0]*60 + p_parts[1]
                        
                    geo, road_cat = map_btci(place)
                    
                    rec = {
                        'route': r_text, 'bus_no': b_no, 'obj_name': obj_name, 'dt': dt,
                        'date_str': dt.strftime('%Y-%m-%d'),
                        'time_str': dt.strftime('%H:%M:%S'), 'coords': coords, 'place': place,
                        'lat': lat, 'lon': lon, 'speed': spd, 'duration_str': dur_str,
                        'duration_sec': dur_sec, 'geofence': geo, 'remarks': road_cat
                    }
                    all_pings_by_bus[b_no].append(rec)
                    if dt.strftime('%Y-%m-%d') == target_date:
                        raw_records.append(rec)

    # Filter Rule 1: Expressway <= 90 kph
    exp_filtered = [r for r in raw_records if not (r['remarks'] == 'Expressway' and r['speed'] <= 90)]
    # Filter Rule 2: Duration < 30s
    final_records = [r for r in exp_filtered if r['duration_sec'] >= 30]
    
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r['bus_no']].append(r)
        
    print(f"\n================================================================================")
    print(f"               TRAJECTORY & PEAK ANALYSIS FOR: {target_date}")
    print(f"================================================================================")
    
    for b in sorted(by_bus.keys()):
        rows = by_bus[b]
        max_s = max(x['speed'] for x in rows)
        tied = [x for x in rows if x['speed'] == max_s]
        win = max(tied, key=lambda x: x['duration_sec'])
        
        # Look at all pings for this bus on this day sorted by time
        bus_pings = sorted([p for p in all_pings_by_bus[b] if p['date_str'] == target_date], key=lambda x: x['dt'])
        peak_idx = bus_pings.index(win)
        
        # Window of pings around peak
        prev_pings = [p for p in bus_pings[:peak_idx] if abs((win['dt'] - p['dt']).total_seconds()) <= 7200]
        next_pings = [p for p in bus_pings[peak_idx+1:] if abs((p['dt'] - win['dt']).total_seconds()) <= 7200]
        
        print(f"\n--- Bus {b:4d} ({win['route']}) | Peak: {win['speed']} kph ({win['duration_str']}) @ {win['time_str']} ---")
        print(f"    Peak Loc: {win['lat']}, {win['lon']} | {win['geofence']} ({win['remarks']}) | {win['place'][:60]}")
        
        if prev_pings:
            p_prev = prev_pings[-1]
            dt_diff = (win['dt'] - p_prev['dt']).total_seconds() / 60
            d_lat = win['lat'] - p_prev['lat'] if win['lat'] and p_prev['lat'] else 0
            d_lon = win['lon'] - p_prev['lon'] if win['lon'] and p_prev['lon'] else 0
            print(f"    Prev ({dt_diff:4.1f}m ago @ {p_prev['time_str']}): {p_prev['lat']}, {p_prev['lon']} | dLat={d_lat:+.5f}, dLon={d_lon:+.5f} | {p_prev['place'][:50]}")
        else:
            print(f"    Prev: [None within 2h]")
            
        if next_pings:
            p_next = next_pings[0]
            dt_diff = (p_next['dt'] - win['dt']).total_seconds() / 60
            d_lat = p_next['lat'] - win['lat'] if p_next['lat'] and win['lat'] else 0
            d_lon = p_next['lon'] - win['lon'] if p_next['lon'] and win['lon'] else 0
            print(f"    Next ({dt_diff:4.1f}m after @ {p_next['time_str']}): {p_next['lat']}, {p_next['lon']} | dLat={d_lat:+.5f}, dLon={d_lon:+.5f} | {p_next['place'][:50]}")
        else:
            print(f"    Next: [None within 2h]")

if __name__ == "__main__":
    for d in ['2026-11-14', '2026-11-15', '2026-11-16']:
        analyze_peaks_for_date(d)
