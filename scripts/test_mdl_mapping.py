import os, re
from lxml import html

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"
tree = html.fromstring(open(raw_path, 'rb').read())

def map_mdl_geofence(coords, place):
    p = re.sub(r'\s+', ' ', place.lower().strip())
    
    # 1. Expressways
    if 'north luzon expressway' in p or 'nlex' in p:
        if 'valenzuela' in p or 'caloocan' in p or 'quezon city' in p:
            return ('NLEX-V', 'Expressway')
        elif 'bulacan' in p or 'bocaue' in p or 'guiguinto' in p or 'pulilan' in p or 'balagtas' in p or 'marilao' in p:
            return ('NLEX-BU', 'Expressway')
        return ('NLEX-P', 'Expressway')
        
    if 'subic-clark-tarlac expressway' in p or 'sctex' in p:
        if 'tarlac' in p or 'bamban' in p or 'capas' in p:
            return ('SCTEX-T', 'Expressway')
        return ('SCTEX-P', 'Expressway')
        
    if 'tarlac-pangasinan-la union expressway' in p or 'tplex' in p:
        if 'pangasinan' in p or 'rosales' in p or 'urdaneta' in p or 'binalonan' in p or 'pozorrubio' in p:
            return ('TPLEX-P', 'Expressway')
        elif 'nueva ecija' in p or 'cuyapo' in p:
            return ('TPLEX-NE', 'Expressway')
        elif 'la union' in p or 'rosario' in p or 'tubao' in p:
            return ('TPLEX-LU', 'Expressway')
        return ('TPLEX-T', 'Expressway')
        
    # 2. Outside Expressway
    # Ilocos Norte
    if 'ilocos norte' in p or 'laoag' in p or 'san nicolas' in p or 'batac' in p or 'badoc' in p or 'pinili' in p or 'currimao' in p:
        return ('MNR-IN', 'Outside Expressway')
        
    # Ilocos Sur
    if 'ilocos sur' in p or 'vigan' in p or 'candon' in p or 'tagudin' in p or 'narvacan' in p or 'sulvec' in p or 'santa' in p or 'mabilbila' in p or 'basug' in p or 'dan-ar' in p or 'gabur' in p or 'tallaoen' in p or 'bayugao' in p:
        return ('MAH-IS', 'Outside Expressway')
        
    # La Union
    if 'la union' in p or 'san fernando' in p or 'balaoan' in p or 'bangar' in p or 'bacnotan' in p or 'san juan' in p or 'aringay' in p or 'caba' in p or 'bauang' in p or 'sto. tomas' in p or 'santo tomas' in p or 'rosario' in p:
        return ('MAH-LU', 'Outside Expressway')
        
    # Pangasinan
    if 'pangasinan' in p or 'rosales' in p or 'urdaneta' in p or 'villasis' in p or 'carmen' in p or 'binalonan' in p or 'pozorrubio' in p:
        if 'carmen east-west' in p:
            return ('MNR-P', 'Outside Expressway')
        return ('MAH-P', 'Outside Expressway')
        
    # Tarlac
    if 'tarlac' in p:
        return ('MAH-T', 'Outside Expressway')
        
    # Pampanga
    if 'pampanga' in p or 'angeles' in p or 'san fernando' in p or 'abacan' in p:
        return ('MAH-P', 'Outside Expressway')
        
    # Bulacan
    if 'bulacan' in p or 'guiguinto' in p or 'tiaong' in p:
        return ('MAH-BU', 'Outside Expressway')
        
    return ('MAH-LU', 'Outside Expressway')

for t in tree.xpath('//table'):
    rs = t.xpath('.//tr')
    if not rs: continue
    fc = [td.text_content().strip() for td in rs[0].xpath('./th|./td')]
    if len(fc)>=6 and 'start' in fc[0].lower():
        for r in rs[1:]:
            c = [td.text_content().strip() for td in r.xpath('./td|./th')]
            if len(c)>=6:
                pos = c[5]
                coords, place = pos.split(' - ', 1) if ' - ' in pos else ("", pos)
                geo, rem = map_mdl_geofence(coords, place)
                print(f"{coords:25s} | {geo:8s} | {rem:18s} | {place[:55]}")
