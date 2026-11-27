import openpyxl, re
from lxml import html

# Load Route-Geo from Original.xlsx
wb_ref = openpyxl.load_workbook(r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT OS Report from November 11 - Original.xlsx', data_only=True)
ws_geo = wb_ref['Route-Geo']

geo_table = {}
for r in range(2, ws_geo.max_row + 1):
    p = ws_geo.cell(r, 16).value
    t = ws_geo.cell(r, 17).value
    if p and t:
        geo_table[re.sub(r'\s+', ' ', str(p)).strip().lower()] = str(t).strip()

print(f'Total Route-Geo Place entries: {len(geo_table)}')

# Load places from FNLT_Nov 11.xls
raw_path = r'C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 11.xls'
with open(raw_path, 'rb') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
portal_places = set()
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
                portal_places.add(re.sub(r'\s+', ' ', place).strip())

matched = 0
unmatched = []
for p in portal_places:
    if p.lower() in geo_table:
        matched += 1
    else:
        unmatched.append(p)

print(f'Matched against Route-Geo Col P: {matched} / {len(portal_places)}')
print(f'Unmatched count: {len(unmatched)}')
if unmatched:
    print('Sample unmatched:')
    for u in unmatched[:15]:
        print('  -', u)
