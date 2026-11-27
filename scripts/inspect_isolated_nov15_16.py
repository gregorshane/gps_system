import sys, re
from lxml import html

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 15-16.xls"
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

targets = [
    ("2026-11-15", 9078),
    ("2026-11-16", 408),
    ("2026-11-16", 420),
    ("2026-11-16", 8105),
    ("2026-11-16", 8136),
]

tables = tree.xpath("//table")
for i, table in enumerate(tables):
    txt = table.text_content()
    for d, b_no in targets:
        if f" {b_no}" in txt or f"-{b_no}" in txt:
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else ""
            if i + 1 < len(tables):
                pings = []
                for tr in tables[i+1].xpath(".//tr[td]"):
                    cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                    if len(cells) >= 6 and cells[0].startswith(d):
                        pings.append(cells)
                if pings:
                    print(f"\n=== {d} | Bus {b_no} ({obj_name}) | Total pings on date: {len(pings)} ===")
                    for p in pings:
                        print(f"  {p[0]} | {p[2]:8} | {p[3]:7} | {p[5]}")
