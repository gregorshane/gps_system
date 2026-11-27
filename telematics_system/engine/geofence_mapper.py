import re

def clean_place_text(place: str) -> str:
    s = re.sub(r'\s+', ' ', str(place).lower().strip())
    # Normalize common abbreviations and expressway route tags
    s = re.sub(r'\bexpy\b', 'expressway', s)
    s = re.sub(r'\bexp\b', 'expressway', s)
    s = re.sub(r'\bn\s*luzon\b', 'north luzon', s)
    s = re.sub(r'\bclark spur rd\b', 'clark spur road', s)
    s = re.sub(r'\be1\s*ah26\b', 'north luzon expressway', s)
    s = re.sub(r'\be1\b', 'north luzon expressway', s)
    return s

def map_geofence_and_classification(place: str, fleet: str = "ALL"):
    """
    Classifies location acronym (Geofence) and Road Classification:
    - 'Expressway' (NLEX, SCTEX, TPLEX, CLLEX)
    - 'Skyway' (Metro Manila Skyway Stage 1-3, NAIAX)
    - 'Outside Expressway' (National/Provincial roads, Highways)

    Enforces strict Expressway Precedence so expressway corridors, ramps,
    and expressway service roads are never misclassified under local highway geofences.
    """
    p = clean_place_text(place)
    fleet_upper = str(fleet or "").upper()
    
    # 1. Skyway (Dedicated Category)
    if 'skyway' in p or 'naiax' in p or 'metro manila skyway' in p:
        return ('SKYWAY-QC', 'Skyway')

    # 2. Expressways (Strict Precedence)

    # 2a. Central Luzon Link Expressway (CLLEX)
    if 'central luzon link expressway' in p or 'cllex' in p:
        return ('CLLEX-NE', 'Expressway')

    # 2b. Subic-Clark-Tarlac Expressway (SCTEX)
    if 'subic-clark-tarlac expressway' in p or 'sctex' in p or 'clark spur' in p:
        if 'tarlac' in p or 'bamban' in p or 'capas' in p or 'concepcion' in p:
            return ('SCTEX-TA' if fleet_upper == "BTCI" else 'SCTEX-T', 'Expressway')
        elif 'bataan' in p or 'dinalupihan' in p:
            return ('SCTEX-BA' if fleet_upper == "BTCI" else 'SCTEX-B', 'Expressway')
        elif 'pampanga' in p or 'mabalacat' in p or 'clark' in p:
            return ('SCTEX-PM' if fleet_upper in ("BTCI", "CISCO") else 'SCTEX-P', 'Expressway')
        return ('SCTEX-PM' if fleet_upper in ("BTCI", "CISCO") else 'SCTEX-P', 'Expressway')

    # 2c. Tarlac-Pangasinan-La Union Expressway (TPLEX)
    if 'tarlac-pangasinan-la union expressway' in p or 'tplex' in p:
        if 'pangasinan' in p or any(k in p for k in ['urdaneta', 'binalonan', 'pozorrubio', 'sison', 'rosales', 'carmen']):
            return ('TPLEX-PA' if fleet_upper == "BTCI" else 'TPLEX-P', 'Expressway')
        elif 'la union' in p or 'rosario' in p:
            return ('TPLEX-LU', 'Expressway')
        elif 'nueva ecija' in p:
            return ('TPLEX-NE', 'Expressway')
        elif 'tarlac' in p or any(k in p for k in ['victoria', 'pura', 'gerona', 'paniqui', 'estipona', 'baculong', 'amucao']):
            return ('TPLEX-T', 'Expressway')
        return ('TPLEX-T', 'Expressway')

    # 2d. North Luzon Expressway (NLEX)
    if 'north luzon expressway' in p or 'nlex' in p or 'tabang spur' in p or 'candaba viaduct' in p or 'northern access link expressway' in p:
        if any(w in p for w in ['valenzuela', 'caloocan', 'quezon city', 'c-3 road', 'mindanao avenue', 'bagong barrio', 'balintawak']):
            return ('NLEX-V', 'Expressway')
        elif any(w in p for w in ['bulacan', 'bocaue', 'guiguinto', 'pulilan', 'balagtas', 'marilao', 'sta. rita', 'santa rita', 'malis', 'sipat', 'tiaong', 'borol', 'pritil', 'meycauayan', 'pandayan']):
            return ('NLEX-BU', 'Expressway')
        elif any(w in p for w in ['pampanga', 'san fernando', 'angeles', 'san simon', 'apalit', 'mabalacat', 'candaba viaduct', 'mexico', 'dau']):
            return ('NLEX-PM' if fleet_upper in ("BTCI", "CISCO") else 'NLEX-P', 'Expressway')
        return ('NLEX-PM' if fleet_upper in ("BTCI", "CISCO") else 'NLEX-P', 'Expressway')

    # 2e. Expressway Overpasses, Interchanges, Service Roads & Bridges
    if any(k in p for k in [
        'sacobia-bamban main bridge', 'abacan bridge', 'tinang bridge', 'mabalacat bridge',
        'cacutud', 'tabuyuc', 'beverly place', 'akli overpass', 'marquee place', 'bulaon',
        'marilao west service road', 'west service road', 'east service road', 'marilao service road',
        'west service rd', 'east service rd', 'service rd', 'service road', 'camachiles'
    ]):
        if any(w in p for w in ['valenzuela', 'caloocan', 'bagong barrio']):
            return ('NLEX-V', 'Expressway')
        elif any(w in p for w in ['bulacan', 'bocaue', 'marilao', 'meycauayan', 'guiguinto']):
            return ('NLEX-BU', 'Expressway')
        elif any(t in p for t in ['tarlac', 'bamban', 'capas', 'concepcion']):
            return ('SCTEX-TA' if fleet_upper == "BTCI" else 'SCTEX-T', 'Expressway')
        return ('NLEX-PM' if fleet_upper in ("BTCI", "CISCO") else 'NLEX-P', 'Expressway')

    if any(k in p for k in ['baculong underpass', 'estipona underpass', 'villa bacolor', 'balingcanaway']):
        return ('TPLEX-T', 'Expressway')
    if any(k in p for k in ['santo niño overpass', 'bamban, tarlac']):
        return ('SCTEX-TA' if fleet_upper == "BTCI" else 'SCTEX-T', 'Expressway')

    # 3. Outside Expressway (Provincial Highways & Local Roads)
    if 'roman superhighway' in p or 'rsh' in p or 'roman highway' in p:
        return ('RSH-BA' if fleet_upper in ("BTCI", "FNLT") else 'ROM-BT', 'Outside Expressway')
    if 'balanga bypass' in p: return ('BBR-BA', 'Outside Expressway')
    if 'governor j.j. linao' in p: return ('LNR-BA', 'Outside Expressway')
    if 'jose abad santos' in p or 'jas' in p: return ('JAS-P', 'Outside Expressway')
    if 'macarthur highway' in p or 'maharlika highway' in p or 'manila north road' in p or 'mnr' in p:
        if 'la union' in p or 'san fernando, la union' in p: return ('MAH-LU', 'Outside Expressway')
        if 'ilocos sur' in p: return ('MAH-IS', 'Outside Expressway')
        if 'ilocos norte' in p: return ('MNR-IN', 'Outside Expressway')
        if 'pangasinan' in p: return ('MAH-PA' if fleet_upper in ("FIVE STAR", "FS", "BTCI") else 'MAH-P', 'Outside Expressway')
        if 'tarlac' in p: return ('MAH-T', 'Outside Expressway')
        if 'pampanga' in p: return ('MAH-P', 'Outside Expressway')
        if 'bulacan' in p: return ('MAH-BU' if fleet_upper in ("FIVE STAR", "FS") else 'MAH-B', 'Outside Expressway')
        if 'nueva ecija' in p: return ('MAH-NE', 'Outside Expressway')
        return ('MAH-LU' if fleet_upper == "MDL" else 'MAH-NE', 'Outside Expressway')

    if 'la union' in p: return ('MAH-LU', 'Outside Expressway')
    if 'ilocos sur' in p: return ('MAH-IS', 'Outside Expressway')
    if 'ilocos norte' in p: return ('MNR-IN', 'Outside Expressway')
    if 'pangasinan' in p: return ('MAH-PA', 'Outside Expressway')
    if 'nueva ecija' in p: return ('MAH-NE', 'Outside Expressway')
    if 'bataan' in p: return ('RSH-BA', 'Outside Expressway')
    if 'tarlac' in p: return ('MAH-T', 'Outside Expressway')
    if 'pampanga' in p: return ('MAH-P', 'Outside Expressway')
    if 'bulacan' in p: return ('MAH-BU', 'Outside Expressway')

    return ('HIGHWAY', 'Outside Expressway')
