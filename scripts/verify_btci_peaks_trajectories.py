import sys, os, re, datetime
from lxml import html
from collections import defaultdict

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")
from scripts.test_btci_nov14_16_sim import map_btci, RAW_PATH

with open(RAW_PATH, 'rb') as f:
    tree = html.fromstring(f.read())
tables = tree.xpath('//table')

def get_day_peaks(target_date):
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
        
    peaks = []
    for b in sorted(by_bus.keys()):
        rows = by_bus[b]
        max_s = max(x['speed'] for x in rows)
        tied = [x for x in rows if x['speed'] == max_s]
        win = max(tied, key=lambda x: x['duration_sec'])
        
        bus_pings = sorted([p for p in all_pings_by_bus[b] if p['date_str'] == target_date], key=lambda x: x['dt'])
        peak_idx = bus_pings.index(win)
        
        prev_pings = [p for p in bus_pings[:peak_idx] if p['lat'] is not None and abs((win['dt'] - p['dt']).total_seconds()) <= 7200]
        next_pings = [p for p in bus_pings[peak_idx+1:] if p['lat'] is not None and abs((p['dt'] - win['dt']).total_seconds()) <= 7200]
        
        # Calculate direction
        way = None
        reason = ""
        
        if prev_pings and next_pings:
            dlat = next_pings[0]['lat'] - prev_pings[-1]['lat']
            dlon = next_pings[0]['lon'] - prev_pings[-1]['lon']
            dt_span = (next_pings[0]['dt'] - prev_pings[-1]['dt']).total_seconds() / 60
            if abs(dlat) > 0.0003:
                way = "NB" if dlat > 0 else "SB"
                reason = f"prev-to-next span {dt_span:.1f}m: dLat={dlat:+.5f}"
            else:
                way = "SB" if dlon > 0 else "NB"
                reason = f"prev-to-next span {dt_span:.1f}m: dLon={dlon:+.5f}"
        elif prev_pings:
            dlat = win['lat'] - prev_pings[-1]['lat']
            dlon = win['lon'] - prev_pings[-1]['lon']
            dt_span = (win['dt'] - prev_pings[-1]['dt']).total_seconds() / 60
            if abs(dlat) > 0.0003:
                way = "NB" if dlat > 0 else "SB"
                reason = f"prev-to-peak {dt_span:.1f}m: dLat={dlat:+.5f}"
            else:
                way = "SB" if dlon > 0 else "NB"
                reason = f"prev-to-peak {dt_span:.1f}m: dLon={dlon:+.5f}"
        elif next_pings:
            dlat = next_pings[0]['lat'] - win['lat']
            dlon = next_pings[0]['lon'] - win['lon']
            dt_span = (next_pings[0]['dt'] - win['dt']).total_seconds() / 60
            if abs(dlat) > 0.0003:
                way = "NB" if dlat > 0 else "SB"
                reason = f"peak-to-next {dt_span:.1f}m: dLat={dlat:+.5f}"
            else:
                way = "SB" if dlon > 0 else "NB"
                reason = f"peak-to-next {dt_span:.1f}m: dLon={dlon:+.5f}"
        else:
            # Check all pings on this day
            all_day_pings = sorted([p for p in all_pings_by_bus[b] if p['date_str'] == target_date], key=lambda x: x['dt'])
            if len(all_day_pings) > 1:
                # Use earlier or later pings
                p_earlier = [p for p in all_day_pings if p['dt'] < win['dt'] and p['lat'] is not None]
                p_later = [p for p in all_day_pings if p['dt'] > win['dt'] and p['lat'] is not None]
                if p_earlier:
                    dlat = win['lat'] - p_earlier[-1]['lat']
                    way = "NB" if dlat > 0 else "SB"
                    reason = f"day-earlier ping @ {p_earlier[-1]['time_str']}: dLat={dlat:+.5f}"
                elif p_later:
                    dlat = p_later[0]['lat'] - win['lat']
                    way = "NB" if dlat > 0 else "SB"
                    reason = f"day-later ping @ {p_later[0]['time_str']}: dLat={dlat:+.5f}"
            else:
                way = "UNKNOWN"
                reason = "isolated ping"
                
        peaks.append((win, way, reason, prev_pings, next_pings))
    return peaks

if __name__ == "__main__":
    for d in ['2026-11-14', '2026-11-15', '2026-11-16']:
        print(f"\n================================================================================")
        print(f"                     PEAKS & WAYS FOR: {d}")
        print(f"================================================================================")
        day_peaks = get_day_peaks(d)
        for win, way, reason, prev_p, next_p in day_peaks:
            print(f"Bus {win['bus_no']:4d} ({win['route']:10s}) | {win['time_str']} | {win['speed']:3d} kph ({win['duration_str']:>8s}) | WAY: {way:2s} ({reason})")
            print(f"    Coords: {win['coords']} | Place: {win['place'][:65]}")
