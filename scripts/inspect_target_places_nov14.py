from lxml import html
import re

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 14.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
targets = [
    'concepcion-capas road', 'k-3rd street', 'villa bacolor', 'santa rita interchange',
    'detroit street', 'centro uno', 'clark-mabalacat-angeles', 'magsaysay avenue',
    'dampol 2nd a', 'carmen-alcala road', 'santo niño,  sipat', 'beverly place',
    'villasis-malasiqui-san carlos'
]

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        trs = tables[i+1].xpath(".//tr[td]")
        for tr in trs:
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-"):
                pos_str = cells[5]
                p_lower = pos_str.lower()
                for tgt in targets:
                    if tgt in p_lower:
                        print(f"[{tgt}] {cells[0]} | Spd={cells[3]} | Dur={cells[2]} | Pos={pos_str}")
                        break
