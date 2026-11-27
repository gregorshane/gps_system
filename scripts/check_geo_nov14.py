import sys, os
sys.path.insert(0, r'C:\Users\USER\Desktop\AIBrain')
import re
from lxml import html
from scripts.process_fnlt_overspeeding_nov11 import map_place_to_geo

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 14.xls"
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

print(f"Total unique places in Nov 14: {len(places)}")

unmapped = []
exp_cnt = 0
out_cnt = 0

for p in places:
    geo, rem = map_place_to_geo(p)
    if geo == "UNKNOWN":
        unmapped.append(p)
    elif rem == "Expressway":
        exp_cnt += 1
    else:
        out_cnt += 1

print(f"Expressway places: {exp_cnt}")
print(f"Outside Expressway places: {out_cnt}")
print(f"Unmapped places: {len(unmapped)}")
if unmapped:
    print("Unmapped sample:")
    for u in unmapped:
        print("  *", u)
