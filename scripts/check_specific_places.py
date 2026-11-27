import sys, re
from lxml import html

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 15-16.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

check_list = [
    'Balingcanaway', 'Burot', 'C-3 Road', 'Camella Capas', 'Gains Street',
    'MRR/PNR', 'Marquee Place', 'Perez Boulevard', 'Umangan', 'San Carlos Bypass',
    'Basista', 'San Narciso', 'Santa Ignacia,', 'Santo Tomas,', 'Santo Tomas-Villasis',
    'Bulaon'
]

tables = tree.xpath("//table")
for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else ""
        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-"):
                pos = cells[5]
                for ck in check_list:
                    if ck in pos:
                        print(f"{obj_name:18} | {cells[0]} | {cells[2]:8} | {cells[3]:7} | {cells[5]}")
                        break
