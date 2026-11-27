import sys, re
from lxml import html

def map_place_to_geo(place):
    p_lower = re.sub(r'\s+', ' ', place.lower().strip())
    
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

    # Specific bridges / landmarks / overpasses on expressway corridors
    if 'sacobia-bamban main bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'abacan bridge' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'tinang bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'malis 2 farm crossing bridge' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'mabalacat bridge' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'cacutud, mabalacat' in p_lower:
        return ('SCTEX-PM', 'Expressway')
    if 'tabuyuc, apalit' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'nlex-mindanao avenue link' in p_lower:
        return ('NLEX-V', 'Expressway')
    if 'villa bacolor' in p_lower:
        return ('TPLEX-T', 'Expressway')
    if 'beverly place' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'santo niño, sipat, plaridel' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'dampol 2nd a' in p_lower:
        return ('NLEX-BU', 'Expressway')

    # Additions from Nov 15-16
    if 'akli overpass' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'baculong underpass' in p_lower:
        return ('TPLEX-T', 'Expressway')
    if 'estipona underpass' in p_lower:
        return ('TPLEX-T', 'Expressway')
    if 'santo niño overpass' in p_lower:
        return ('SCTEX-TA', 'Expressway')
    if 'taal overpass' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'saint francis 3 village' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'tiaong' in p_lower and 'guiguinto' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'borol 2nd' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'pritil' in p_lower and 'guiguinto' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'mrr/pnr arayat line' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'gains street' in p_lower or 'metro bulacan warehouse' in p_lower:
        return ('NLEX-BU', 'Expressway')
    if 'marquee place residences' in p_lower or 'pulung cacutud' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'bulaon' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'santo tomas, pampanga' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'capaya, angeles' in p_lower:
        return ('NLEX-PM', 'Expressway')
    if 'balingcanaway' in p_lower:
        return ('TPLEX-T', 'Expressway')
    if 'bamban, tarlac' in p_lower:
        return ('SCTEX-TA', 'Expressway')
    if 'c-3 road' in p_lower:
        return ('NLEX-V', 'Expressway')

    # 2. Outside Expressway Highways & Arterial Roads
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

    if 'concepcion-capas' in p_lower:
        return ('CCR-TA', 'Outside Expressway')

    if 'jose abad santos' in p_lower:
        return ('JASA-PM', 'Outside Expressway')

    if 'doña remedios trinidad' in p_lower or 'santa rita interchange' in p_lower:
        return ('DRTH-BU', 'Outside Expressway')

    if 'clark-mabalacat-angeles' in p_lower:
        return ('CMAR-PM', 'Outside Expressway')

    if 'service road' in p_lower:
        if 'bulacan' in p_lower:
            return ('ESR-BU', 'Outside Expressway')
        elif 'caloocan' in p_lower or 'valenzuela' in p_lower or 'manila' in p_lower:
            return ('WSR-MM', 'Outside Expressway')
        return ('ESR-BU', 'Outside Expressway')

    if 'governor f. halili' in p_lower:
        return ('GFHA-BU', 'Outside Expressway')

    if 'magsaysay avenue' in p_lower:
        return ('MAE-PA', 'Outside Expressway')

    if 'centro uno' in p_lower or 'camiling' in p_lower:
        return ('RHW-T', 'Outside Expressway')

    if 'carmen-alcala' in p_lower:
        return ('CAR-PA', 'Outside Expressway')

    if 'villasis-malasiqui-san carlos' in p_lower:
        return ('VMS-PA', 'Outside Expressway')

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

    if 'k-8th street' in p_lower or 'k-3rd street' in p_lower or 'kamuning' in p_lower:
        return ('QC-MM', 'Outside Expressway')

    if 'detroit street' in p_lower or 'cubao' in p_lower:
        return ('Cubao-QC', 'Outside Expressway')

    if 'santo niño, lalangan, plaridel' in p_lower:
        return ('PLAR-BU', 'Outside Expressway')

    # Specific Outside Expressway locations from Nov 15-16
    if 'legaspi, san manuel' in p_lower:
        return ('MAH-T', 'Outside Expressway')
    if 'camella capas' in p_lower:
        return ('MAH-T', 'Outside Expressway')
    if 'burot, tarlac city' in p_lower:
        return ('MAH-T', 'Outside Expressway')
    if 'san narciso, rosales' in p_lower:
        return ('MAH-PA', 'Outside Expressway')
    if 'santa ignacia' in p_lower:
        return ('RHW-T', 'Outside Expressway')
    if 'umangan, mangatarem' in p_lower:
        return ('RHW-PA', 'Outside Expressway')
    if 'santo tomas-villasis diversion road' in p_lower:
        return ('STVR-PA', 'Outside Expressway')
    if 'perez boulevard' in p_lower:
        return ('PB-PA', 'Outside Expressway')
    if 'san carlos bypass road' in p_lower:
        return ('SCBR-PA', 'Outside Expressway')
    if 'basista' in p_lower:
        return ('BAR-PA', 'Outside Expressway')

    return ('UNKNOWN', 'UNKNOWN')

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 15-16.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
places = set()

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        trs = tables[i+1].xpath(".//tr[td]")
        for tr in trs:
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-"):
                pos_str = cells[5]
                parts = pos_str.split(" - ", 1)
                place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                places.add(place)

unmapped = [p for p in places if map_place_to_geo(p)[0] == 'UNKNOWN']
print(f"Total unique places in Nov 15-16: {len(places)}")
print(f"Unmapped places: {len(unmapped)}")
if unmapped:
    for u in sorted(unmapped):
        print("  -", repr(u))
