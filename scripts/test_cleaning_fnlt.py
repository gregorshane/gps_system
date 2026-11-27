import openpyxl, re, datetime
from lxml import html
from collections import defaultdict

# 1. Load Route-Geo lookup from Original.xlsx
wb_ref = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_geo = wb_ref['Route-Geo']
geo_lookup = {}
for r in range(2, ws_geo.max_row + 1):
    place = str(ws_geo.cell(r, 1).value or '').strip()
    acronym = str(ws_geo.cell(r, 2).value or '').strip()
    rem = str(ws_geo.cell(r, 3).value or '').strip()
    if place:
        geo_lookup[place.lower()] = (acronym, rem)

print(f'Total Route-Geo entries: {len(geo_lookup)}')

# 2. Parse raw portal FNLT_Nov 11.xls
raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
raw_records = []
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
        obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
        m = re.search(r'([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$', obj_name)
        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)

        if i + 1 < len(tables):
            trs = tables[i+1].xpath('.//tr[td]')
            for tr in trs:
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6 and cells[0].startswith('2026-'):
                    start_str, dur_str, spd_str, pos_str = cells[0], cells[2], cells[3], cells[5]
                    dt = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                    parts = pos_str.split(' - ', 1)
                    coords = parts[0].strip() if len(parts) > 1 else ''
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                    s_clean = spd_str.replace('kph', '').replace('km/h', '').strip()
                    spd = int(s_clean) if s_clean.isdigit() else 0

                    m_lat = re.search(r'([\d\.]+)\s*°,\s*([\d\.]+)\s*°', coords)
                    lat = float(m_lat.group(1)) if m_lat else None
                    lon = float(m_lat.group(2)) if m_lat else None

                    # Parse duration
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

                    raw_records.append({
                        'route': r_text, 'bus_no': b_no, 'obj_name': obj_name,
                        'dt': dt, 'time_obj': dt.time(), 'coords': coords,
                        'place': place, 'speed': spd, 'duration_str': dur_str,
                        'duration_sec': dur_sec, 'lat': lat, 'lon': lon
                    })

print(f'Total raw portal records: {len(raw_records)}')

# 3. Geofence & Road classification logic
def classify_place(place_str):
    p_lower = place_str.lower().strip()
    if p_lower in geo_lookup:
        return geo_lookup[p_lower]
    
    # Keyword classification
    if 'subic-clark-tarlac' in p_lower or 'sctex' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    elif 'tarlac-pangasinan-la union' in p_lower or 'tplex' in p_lower:
        return ('TPLEX-PM', 'Expressway')
    elif 'north luzon expressway' in p_lower or 'nlex' in p_lower:
        if 'bulacan' in p_lower or 'valenzuela' in p_lower:
            return ('NLEX-BU', 'Expressway')
        return ('NLEX-PM', 'Expressway')
    elif 'tabang spur' in p_lower:
        return ('NLEX-BU', 'Expressway')
    elif 'macarthur highway' in p_lower:
        if 'tarlac' in p_lower:
            return ('MAH-T', 'Outside Expressway')
        elif 'pampanga' in p_lower:
            return ('MAH-PM', 'Outside Expressway')
        elif 'pangasinan' in p_lower:
            return ('MAH-PA', 'Outside Expressway')
        return ('MAH-PM', 'Outside Expressway')
    elif 'romulo highway' in p_lower:
        return ('RHW-PA', 'Outside Expressway')
    elif 'pan-philippine highway' in p_lower or 'ah26' in p_lower:
        return ('AH26-NE', 'Outside Expressway')
    elif 'expressway' in p_lower:
        return ('EXP', 'Expressway')
    else:
        return ('OUT-EXP', 'Outside Expressway')

# Apply classification & expressway purge
purged_exp_count = 0
retained_records = []

for r in raw_records:
    acronym, road_cat = classify_place(r['place'])
    r['geofence'] = acronym
    r['remarks_road'] = road_cat
    
    if road_cat == 'Expressway' and r['speed'] <= 90:
        purged_exp_count += 1
    else:
        retained_records.append(r)

print(f'Purged Expressway <= 90 kph: {purged_exp_count}')
print(f'Total retained records: {len(retained_records)}')

# Check unique buses retained
by_bus_retained = defaultdict(list)
for r in retained_records:
    by_bus_retained[r['bus_no']].append(r)

print(f'Total unique buses with retained records: {len(by_bus_retained)}')
for b in sorted(by_bus_retained.keys()):
    rows = by_bus_retained[b]
    max_spd = max(x['speed'] for x in rows)
    print(f'Bus {b:5} | Retained rows: {len(rows):3} | Max speed: {max_spd:3} kph')
