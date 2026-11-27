import os
import re
from lxml import html

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"
tree = html.fromstring(open(raw_path, 'rb').read())

places = set()
for t in tree.xpath('//table'):
    rs = t.xpath('.//tr')
    if not rs: continue
    fc = [td.text_content().strip() for td in rs[0].xpath('./th|./td')]
    if len(fc)>=6 and 'start' in fc[0].lower():
        for r in rs[1:]:
            c = [td.text_content().strip() for td in r.xpath('./td|./th')]
            if len(c)>=6:
                pos = c[5]
                if ' - ' in pos:
                    coords, place = pos.split(' - ', 1)
                else:
                    coords, place = "", pos
                places.add((coords.strip(), place.strip()))

print(f"Total unique places: {len(places)}")
for coords, place in sorted(places):
    print(f"{coords} | {place}")
