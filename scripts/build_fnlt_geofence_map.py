import re
from lxml import html
from collections import defaultdict

raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
places = set()
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt and i + 1 < len(tables):
        trs = tables[i+1].xpath('.//tr[td]')
        for tr in trs:
            cells = [c.text_content().strip() for c in tr.xpath('.//td')]
            if len(cells) >= 6 and cells[0].startswith('2026-'):
                pos_str = cells[5]
                parts = pos_str.split(' - ', 1)
                place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                places.add(re.sub(r'\s+', ' ', place).strip())

def map_place_to_geo(place):
    p_lower = place.lower()
    
    # 1. Expressways
    if 'subic-clark-tarlac expressway' in p_lower or 'sctex' in p_lower:
        if 'tarlac' in p_lower:
            return ('SCTEX-TA', 'Expressway')
        elif 'bataan' in p_lower:
            return ('SCTEX-BA', 'Expressway')
        return ('SCTEX-PM', 'Expressway')
    
    if 'tarlac-pangasinan-la union expressway' in p_lower or 'tplex' in p_lower:
        if 'tarlac' in p_lower:
            return ('TPLEX-T', 'Expressway')
        elif 'pangasinan' in p_lower:
            return ('TPLEX-PA', 'Expressway')
        elif 'la union' in p_lower:
            return ('TPLEX-LU', 'Expressway')
        return ('TPLEX-PM', 'Expressway')
    
    if 'north luzon expressway' in p_lower or 'nlex' in p_lower:
        if 'bulacan' in p_lower:
            return ('NLEX-BU', 'Expressway')
        elif 'valenzuela' in p_lower or 'caloocan' in p_lower or 'metro manila' in p_lower or 'quezon city' in p_lower:
            return ('NLEX-V', 'Expressway')
        elif 'pampanga' in p_lower:
            return ('NLEX-PM', 'Expressway')
        return ('NLEX-PM', 'Expressway')

    if 'tabang spur' in p_lower:
        return ('NLEX-BU', 'Expressway')
        
    if 'clark spur' in p_lower:
        return ('SCTEX-PM', 'Expressway')
        
    if 'candaba viaduct' in p_lower:
        return ('NLEX-PM', 'Expressway')
        
    if 'skyway' in p_lower:
        return ('SKYWAY-QC', 'Expressway')

    # 2. Specific bridges / bypasses on expressway corridor
    if 'sacobia-bamban main bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'abacan bridge' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'tinang bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'malis 2 farm crossing bridge' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'cacutud, mabalacat' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'tabuyuc, apalit' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'nlex-mindanao avenue link' in p_lower:
        return ('NLEX-V', 'Expressway')

    # 3. Outside Expressway Highways & Roads
    if 'macarthur highway' in p_lower:
        if 'tarlac' in p_lower:
            return ('MAH-T', 'Outside Expressway')
        elif 'pampanga' in p_lower:
            return ('MAH-PM', 'Outside Expressway')
        elif 'pangasinan' in p_lower:
            return ('MAH-PA', 'Outside Expressway')
        elif 'bulacan' in p_lower:
            return ('MAH-BU', 'Outside Expressway')
        return ('MAH-PM', 'Outside Expressway')

    if 'romulo highway' in p_lower:
        if 'tarlac' in p_lower:
            return ('RHW-T', 'Outside Expressway')
        return ('RHW-PA', 'Outside Expressway')

    if 'pan-philippine highway' in p_lower or 'ah26' in p_lower:
        if 'nueva ecija' in p_lower:
            return ('AH26-NE', 'Outside Expressway')
        elif 'bulacan' in p_lower:
            return ('AH26-BU', 'Outside Expressway')
        return ('AH26-NE', 'Outside Expressway')

    if 'route 242' in p_lower:
        return ('R242-PA', 'Outside Expressway')
    if 'route 243' in p_lower:
        return ('R243-PA', 'Outside Expressway')
    if 'route 210' in p_lower:
        return ('R210-PA', 'Outside Expressway')

    if 'santa ignacia-gerona-pura-guimba' in p_lower:
        return ('SIG-TA', 'Outside Expressway')

    if 'jose abad santos' in p_lower:
        return ('JASA-PM', 'Outside Expressway')

    if 'service road' in p_lower:
        if 'bulacan' in p_lower:
            return ('ESR-BU', 'Outside Expressway')
        elif 'caloocan' in p_lower or 'valenzuela' in p_lower or 'manila' in p_lower:
            return ('WSR-MM', 'Outside Expressway')
        return ('ESR-BU', 'Outside Expressway')

    if 'governor f. halili' in p_lower:
        return ('GFHA-BU', 'Outside Expressway')

    if 'magsaysay avenue extension' in p_lower:
        return ('MAE-PA', 'Outside Expressway')

    if 'bayambang-alcala' in p_lower or 'hector mendoza' in p_lower:
        return ('BAR-PA', 'Outside Expressway')

    if 'apalit bypass' in p_lower:
        return ('ABR-PM', 'Outside Expressway')

    if 'ciudad de victoria' in p_lower:
        return ('CVDV-BU', 'Outside Expressway')

    if 'handyman hardwares' in p_lower or 'east gate' in p_lower:
        return ('EGR-PM', 'Outside Expressway')

    if 'anulid pogo' in p_lower:
        return ('BR-PA', 'Outside Expressway')

    if 'k-8th street' in p_lower:
        return ('QC-MM', 'Outside Expressway')

    if 'santo niño, lalangan, plaridel' in p_lower:
        return ('PLAR-BU', 'Outside Expressway')

    return ('UNKNOWN', 'UNKNOWN')

unmapped = []
exp_count = 0
out_count = 0
for p in places:
    geo, rem = map_place_to_geo(p)
    if geo == 'UNKNOWN':
        unmapped.append(p)
    elif rem == 'Expressway':
        exp_count += 1
    else:
        out_count += 1

print(f'Total unique places: {len(places)}')
print(f'Expressway places: {exp_count}')
print(f'Outside Expressway places: {out_count}')
print(f'Unmapped places: {len(unmapped)}')
if unmapped:
    print('Unmapped sample:')
    for u in unmapped:
        print('  *', u)
