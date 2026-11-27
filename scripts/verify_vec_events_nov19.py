from lxml import html
import re

vec_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 19 Vec.xls"
with open(vec_path, "rb") as f:
    tree = html.fromstring(f.read())
tables = tree.xpath("//table")

print(f"Total tables: {len(tables)}")
for i, table in enumerate(tables):
    txt = table.text_content().strip()
    if "Object:" in txt:
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        rows = tables[i+1].xpath(".//tr[td]") if i+1 < len(tables) else []
        print(f"Table {i}: Object='{obj_name}', event_rows={len(rows)}")
        for tr in rows:
            tds = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(tds) >= 7 and tds[0] != "Zone in":
                print(f"   -> Zone In: {tds[0]} | Zone: {tds[5]} | Pos: {tds[6]}")
