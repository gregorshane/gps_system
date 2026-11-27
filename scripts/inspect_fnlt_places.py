import re
from lxml import html
from collections import Counter

raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
places = []
for i, table in enumerate(tables):
    txt = table.text_content()
    if 'Object:' in txt:
        if i + 1 < len(tables):
            trs = tables[i+1].xpath('.//tr[td]')
            for tr in trs:
                cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                if len(cells) >= 6 and cells[0].startswith('2026-'):
                    pos_str = cells[5]
                    parts = pos_str.split(' - ', 1)
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                    places.append(place)

print(f'Total records: {len(places)}')
counts = Counter(places)
print(f'Total unique places: {len(counts)}')

# Let's inspect places that might not match standard highways
standard_keywords = ['north luzon expressway', 'subic-clark-tarlac expressway', 'tarlac-pangasinan-la union expressway', 'macarthur highway', 'romulo highway', 'tabang spur']
non_standard = []
for p, c in counts.most_common():
    p_lower = p.lower()
    if not any(k in p_lower for k in standard_keywords):
        non_standard.append((p, c))

print(f'\nNon-standard places: {len(non_standard)}')
for p, c in non_standard:
    print(f'({c:2}x) {p}')
