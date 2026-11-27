from lxml import html
import os

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"

with open(raw_path, 'r', encoding='utf-8', errors='ignore') as f:
    tree = html.fromstring(f.read())

tables = tree.xpath('//table')
print(f"Total tables: {len(tables)}")

for idx, table in enumerate(tables):
    rows = table.xpath('.//tr')
    print(f"\nTable {idx}: {len(rows)} rows")
    if rows:
        header = [th.text_content().strip() for th in rows[0].xpath('./th | ./td')]
        print(f"Header: {header}")
        if len(rows) > 1:
            sample = [td.text_content().strip() for td in rows[1].xpath('./td | ./th')]
            print(f"Sample row 1: {sample}")
        if len(rows) > 2:
            sample2 = [td.text_content().strip() for td in rows[2].xpath('./td | ./th')]
            print(f"Sample row 2: {sample2}")
