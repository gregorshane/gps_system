import sys, re, datetime
from lxml import html
from collections import defaultdict, Counter

raw_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Portal 2026\November 2026\FNLT_Nov 15-16.xls"

print(f"Reading {raw_path}...")
with open(raw_path, "rb") as f:
    tree = html.fromstring(f.read())

tables = tree.xpath("//table")
print(f"Total tables: {len(tables)}")

date_counts = Counter()
bus_counts = Counter()
total_pings = 0
speeds = []
durations = []

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        m = re.search(r"^([A-Za-z\s\.-]+?)\s*(\d+)(?:[-]+[A-Za-z]+)?$", obj_name)
        b_no = int(m.group(2)) if m else 0

        for tr in tables[i+1].xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 6 and cells[0].startswith("2026-"):
                total_pings += 1
                dt_str = cells[0][:10]
                date_counts[dt_str] += 1
                bus_counts[b_no] += 1
                
                s_clean = cells[3].replace("kph", "").replace("km/h", "").strip()
                if s_clean.isdigit():
                    speeds.append(int(s_clean))
                    
                dur_str = cells[2]
                dur_sec = 0
                m_dur = re.findall(r"(\d+)\s*(h|hr|min|m|s|sec)", dur_str)
                if m_dur:
                    for val_d, unit_d in m_dur:
                        val_int = int(val_d)
                        if "h" in unit_d: dur_sec += val_int * 3600
                        elif "m" in unit_d: dur_sec += val_int * 60
                        elif "s" in unit_d: dur_sec += val_int
                else:
                    p_parts = [int(p) for p in dur_str.split(":")]
                    dur_sec = p_parts[0]*3600 + p_parts[1]*60 + p_parts[2] if len(p_parts)==3 else p_parts[0]*60 + p_parts[1]
                durations.append(dur_sec)

print(f"Total raw pings: {total_pings}")
print(f"Date distribution:")
for d, c in sorted(date_counts.items()):
    print(f"  {d}: {c} pings")
print(f"Unique vehicles: {len(bus_counts)}")
print(f"Speed range: min={min(speeds) if speeds else 0}, max={max(speeds) if speeds else 0}")
print(f"Pings with duration < 30s: {sum(1 for d in durations if d < 30)}")
print(f"Pings with duration >= 30s: {sum(1 for d in durations if d >= 30)}")
