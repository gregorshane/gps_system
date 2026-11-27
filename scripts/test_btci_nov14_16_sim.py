import sys, os, re, datetime
from lxml import html
from collections import defaultdict

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")
from scripts.test_geo_nov15_16 import map_place_to_geo

RAW_PATH = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\FNLT_Nov 14-16.xls"

def map_btci(place):
    p_lower = re.sub(r'\s+', ' ', place.lower().strip())
    
    # Check expressways first
    if 'subic-clark-tarlac expressway' in p_lower or 'sctex' in p_lower:
        if 'tarlac' in p_lower: return ('SCTEX-TA', 'Expressway')
        elif 'bataan' in p_lower: return ('SCTEX-BA', 'Expressway')
        return ('SCTEX-PM', 'Expressway')
    if 'tarlac-pangasinan-la union expressway' in p_lower or 'tplex' in p_lower:
        if 'tarlac' in p_lower: return ('TPLEX-T', 'Expressway')
        elif 'pangasinan' in p_lower: return ('TPLEX-PA', 'Expressway')
        elif 'la union' in p_lower: return ('TPLEX-LU', 'Expressway')
        return ('TPLEX-PM', 'Expressway')
    if 'north luzon expressway' in p_lower or 'nlex' in p_lower:
        if 'bulacan' in p_lower: return ('NLEX-BU', 'Expressway')
        elif 'valenzuela' in p_lower or 'caloocan' in p_lower or 'metro manila' in p_lower or 'quezon city' in p_lower: return ('NLEX-V', 'Expressway')
        elif 'pampanga' in p_lower: return ('NLEX-PM', 'Expressway')
        return ('NLEX-PM', 'Expressway')
    if 'tabang spur' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'clark spur' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'candaba viaduct' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'skyway' in p_lower: return ('SKYWAY-QC', 'Expressway')
    if 'taal, bocaue' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'sacobia-bamban main bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'abacan bridge' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'tinang bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'malis 2 farm crossing bridge' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'mabalacat bridge' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'cacutud, mabalacat' in p_lower: return ('SCTEX-PM', 'Expressway')
    if 'tabuyuc, apalit' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'nlex-mindanao avenue link' in p_lower: return ('NLEX-V', 'Expressway')
    if 'villa bacolor' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'beverly place' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'santo niño, sipat, plaridel' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'dampol 2nd a' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'akli overpass' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'baculong underpass' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'estipona underpass' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'santo niño overpass' in p_lower: return ('SCTEX-TA', 'Expressway')
    if 'taal overpass' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'saint francis 3 village' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'tiaong' in p_lower and 'guiguinto' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'borol 2nd' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'pritil' in p_lower and 'guiguinto' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'mrr/pnr arayat line' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'gains street' in p_lower or 'metro bulacan warehouse' in p_lower: return ('NLEX-BU', 'Expressway')
    if 'marquee place residences' in p_lower or 'pulung cacutud' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'bulaon' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'santo tomas, pampanga' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'capaya, angeles' in p_lower: return ('NLEX-PM', 'Expressway')
    if 'balingcanaway' in p_lower: return ('TPLEX-T', 'Expressway')
    if 'bamban, tarlac' in p_lower: return ('SCTEX-TA', 'Expressway')
    if 'c-3 road' in p_lower: return ('NLEX-V', 'Expressway')
    
    # Outside Expressway - Roman Superhighway & Bataan
    if 'roman superhighway' in p_lower or 'rsh' in p_lower: return ('RSH-BA', 'Outside Expressway')
    if 'balanga bypass' in p_lower: return ('BBR-BA', 'Outside Expressway')
    if 'bataan' in p_lower:
        return ('RSH-BA', 'Outside Expressway')

    # MacArthur Highway
    if 'macarthur highway' in p_lower:
        if 'tarlac' in p_lower: return ('MAH-T', 'Outside Expressway')
        elif 'pampanga' in p_lower: return ('MAH-PM', 'Outside Expressway')
        elif 'pangasinan' in p_lower: return ('MAH-PA', 'Outside Expressway')
        elif 'bulacan' in p_lower: return ('MAH-BU', 'Outside Expressway')
        return ('MAH-PM', 'Outside Expressway')

    # Romulo Highway
    if 'romulo highway' in p_lower:
        if 'tarlac' in p_lower: return ('RHW-T', 'Outside Expressway')
        return ('RHW-PA', 'Outside Expressway')

    # AH26 / Pan-Philippine Highway
    if 'pan-philippine highway' in p_lower or 'ah26' in p_lower:
        if 'nueva ecija' in p_lower: return ('AH26-NE', 'Outside Expressway')
        elif 'bulacan' in p_lower: return ('AH26-BU', 'Outside Expressway')
        return ('AH26-NE', 'Outside Expressway')

    # Routes in Pangasinan
    if 'route 242' in p_lower: return ('R242-PA', 'Outside Expressway')
    if 'route 243' in p_lower: return ('R243-PA', 'Outside Expressway')
    if 'route 210' in p_lower: return ('R210-PA', 'Outside Expressway')
    if 'santa ignacia-gerona-pura-guimba' in p_lower: return ('SIG-TA', 'Outside Expressway')
    if 'concepcion-capas' in p_lower: return ('CCR-TA', 'Outside Expressway')
    if 'jose abad santos' in p_lower: return ('JASA-PM', 'Outside Expressway')
    if 'doña remedios trinidad' in p_lower or 'santa rita interchange' in p_lower: return ('DRTH-BU', 'Outside Expressway')
    if 'clark-mabalacat-angeles' in p_lower: return ('CMAR-PM', 'Outside Expressway')

    # Service Roads
    if 'service road' in p_lower:
        if 'bulacan' in p_lower: return ('ESR-BU', 'Outside Expressway')
        elif 'caloocan' in p_lower or 'valenzuela' in p_lower or 'manila' in p_lower: return ('WSR-MM', 'Outside Expressway')
        return ('ESR-BU', 'Outside Expressway')

    if 'governor f. halili' in p_lower: return ('GFHA-BU', 'Outside Expressway')
    if 'magsaysay avenue' in p_lower: return ('MAE-PA', 'Outside Expressway')
    if 'centro uno' in p_lower or 'camiling' in p_lower: return ('RHW-T', 'Outside Expressway')
    if 'carmen-alcala' in p_lower: return ('CAR-PA', 'Outside Expressway')
    if 'villasis-malasiqui-san carlos' in p_lower: return ('VMS-PA', 'Outside Expressway')
    if 'bayambang-alcala' in p_lower or 'hector mendoza' in p_lower: return ('BAR-PA', 'Outside Expressway')
    if 'apalit bypass' in p_lower: return ('ABR-PM', 'Outside Expressway')
    if 'ciudad de victoria' in p_lower: return ('CVDV-BU', 'Outside Expressway')
    if 'handyman hardwares' in p_lower or 'east gate' in p_lower: return ('EGR-PM', 'Outside Expressway')
    if 'anulid pogo' in p_lower: return ('BR-PA', 'Outside Expressway')
    if 'k-8th street' in p_lower or 'k-3rd street' in p_lower or 'kamuning' in p_lower: return ('QC-MM', 'Outside Expressway')
    if 'detroit street' in p_lower or 'cubao' in p_lower: return ('Cubao-QC', 'Outside Expressway')
    if 'santo niño, lalangan, plaridel' in p_lower or 'lalangan overpass' in p_lower or 'dampol' in p_lower: return ('PLAR-BU', 'Outside Expressway')

    # Pampanga locals
    if 'lubao' in p_lower: return ('JASA-PM', 'Outside Expressway')
    if 'mabalacat' in p_lower: return ('MAH-PM', 'Outside Expressway')
    if 'san fernando' in p_lower or 'st. dominic' in p_lower: return ('MAH-PM', 'Outside Expressway')

    # Manila / Metro Manila locals
    if 'ugong' in p_lower or 'pasig' in p_lower: return ('PASIG-MM', 'Outside Expressway')
    if 'progreso street' in p_lower or 'caloocan' in p_lower: return ('WSR-MM', 'Outside Expressway')

    # Pangasinan / La Union
    if 'manila north road' in p_lower:
        if 'pangasinan' in p_lower: return ('MNR-PA', 'Outside Expressway')
        if 'la union' in p_lower: return ('MNR-LU', 'Outside Expressway')
        return ('MNR-PA', 'Outside Expressway')
    if 'binalonan' in p_lower or 'laoac' in p_lower or 'bugayong' in p_lower: return ('MNR-PA', 'Outside Expressway')
    if 'rosario' in p_lower or 'amlang' in p_lower: return ('MNR-LU', 'Outside Expressway')
    if 'pozorrubio' in p_lower or 'olarte' in p_lower: return ('MNR-PA', 'Outside Expressway')
    if 'legaspi, san manuel' in p_lower: return ('MAH-T', 'Outside Expressway')
    if 'camella capas' in p_lower or 'burot, tarlac city' in p_lower: return ('MAH-T', 'Outside Expressway')
    if 'san narciso, rosales' in p_lower: return ('MAH-PA', 'Outside Expressway')
    if 'santa ignacia' in p_lower: return ('RHW-T', 'Outside Expressway')
    if 'umangan, mangatarem' in p_lower: return ('RHW-PA', 'Outside Expressway')
    if 'santo tomas-villasis diversion road' in p_lower: return ('STVR-PA', 'Outside Expressway')
    if 'perez boulevard' in p_lower: return ('PB-PA', 'Outside Expressway')
    if 'san carlos bypass road' in p_lower: return ('SCBR-PA', 'Outside Expressway')
    if 'basista' in p_lower: return ('BAR-PA', 'Outside Expressway')

    return ('UNKNOWN', 'UNKNOWN')

with open(RAW_PATH, 'rb') as f:
    tree = html.fromstring(f.read())
tables = tree.xpath('//table')

def run_day_sim(target_date):
    raw_records = []
    pings_by_bus = defaultdict(list)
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
                if len(cells) >= 6 and cells[0].startswith(target_date):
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
                        'time_str': dt.strftime('%H:%M:%S'), 'coords': coords, 'place': place,
                        'lat': lat, 'lon': lon, 'speed': spd, 'duration_str': dur_str,
                        'duration_sec': dur_sec, 'geofence': geo, 'remarks': road_cat
                    }
                    pings_by_bus[b_no].append(rec)
                    raw_records.append(rec)

    # Filter Rule 1: Expressway <= 90 kph
    exp_filtered = [r for r in raw_records if not (r['remarks'] == 'Expressway' and r['speed'] <= 90)]
    # Filter Rule 2: Duration < 30s
    final_records = [r for r in exp_filtered if r['duration_sec'] >= 30]
    
    by_bus = defaultdict(list)
    for r in final_records:
        by_bus[r['bus_no']].append(r)
        
    print(f"\n=======================================================")
    print(f"=== SIMULATION FOR DATE: {target_date} ===")
    print(f"=======================================================")
    print(f"Raw records parsed: {len(raw_records)}")
    print(f"Expressway <=90 purged: {len(raw_records) - len(exp_filtered)}")
    print(f"Duration <30s purged: {len(exp_filtered) - len(final_records)}")
    print(f"Final qualifying records: {len(final_records)}")
    print(f"Unique buses evaluated: {len(by_bus)}")
    
    for b in sorted(by_bus.keys()):
        rows = by_bus[b]
        max_s = max(x['speed'] for x in rows)
        tied = [x for x in rows if x['speed'] == max_s]
        win = max(tied, key=lambda x: x['duration_sec'])
        print(f"  Bus {b:4d} ({win['route']:10s}): peak={win['speed']:3d} kph ({win['duration_str']:>8s}) @ {win['time_str']} | Geo: {win['geofence']:8s} ({win['remarks']:18s}) | {win['place'][:45]}")

if __name__ == "__main__":
    for d in ['2026-11-14', '2026-11-15', '2026-11-16']:
        run_day_sim(d)
