from lxml import html
import re

raw_file = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Portal 2026\November 2026\BTCI_Nov 19.xls"
tree = html.fromstring(open(raw_file, "rb").read())
tables = tree.xpath("//table")

print(f"Total tables: {len(tables)}")
for i, table in enumerate(tables):
    txt = table.text_content().strip()
    if "Object:" in txt:
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        rows = tables[i+1].xpath(".//tr[td]") if i+1 < len(tables) else []
        print(f"Table {i:2d}: Object='{obj_name}' -> Table {i+1:2d} has {len(rows)} event rows")
