import os
import re
import datetime
from lxml import html
import openpyxl

PORTAL_DIR = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route - Portal Report"
DEST_MASTER_PRIMARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route Report\CISCO OFR Report_November.xlsx"
DEST_MASTER_SECONDARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Out of Route Report\CISCO OFR Report_November.xlsx"

RAW_FILES = [
    "OFR - Nov 12-15 SF.xls",
    "OFR - Nov 12-15 SQ.xls",
    "OFR - Nov 12-15.xls"
]

def parse_vectras_file(fpath):
    with open(fpath, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    records = []
    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt:
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
            if i + 1 < len(tables):
                for tr in tables[i+1].xpath(".//tr[td]"):
                    cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                    if len(cells) >= 7 and cells[0] != "Zone in":
                        m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", obj_name)
                        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                        dt = datetime.datetime.strptime(cells[0], "%Y-%m-%d %H:%M:%S")
                        records.append({
                            "route": r_text,
                            "bus_no": b_no,
                            "date": dt.date(),
                            "time": dt.time(),
                            "geofence": cells[5],
                            "position": cells[6],
                            "nb_sb": None,
                            "remarks": None,
                            "raw_file": os.path.basename(fpath)
                        })
    return records

def analyze():
    print("=== Analyzing CISCO OFR Portal Files (Nov 12-15, 2026) ===")
    all_recs = []
    for f in RAW_FILES:
        fpath = os.path.join(PORTAL_DIR, f)
        if not os.path.exists(fpath):
            print(f"ERROR: Missing file {fpath}")
            continue
        recs = parse_vectras_file(fpath)
        print(f"File: {f} -> {len(recs)} records")
        all_recs.extend(recs)

    print(f"\nTotal raw records parsed: {len(all_recs)}")

    # De-duplication check
    unique_new = {}
    dups = []
    for r in all_recs:
        key = (r['route'].lower(), int(r['bus_no']), r['date'].isoformat(), r['time'].isoformat(), r['geofence'])
        if key in unique_new:
            dups.append((r, unique_new[key]))
        else:
            unique_new[key] = r

    print(f"Unique events: {len(unique_new)}")
    print(f"Duplicates resolved: {len(dups)}")

    # Date distribution
    by_date = {}
    for r in unique_new.values():
        d = r['date'].isoformat()
        by_date[d] = by_date.get(d, 0) + 1
    print("\nDate Breakdown:")
    for d, c in sorted(by_date.items()):
        print(f"  {d}: {c} events")

    # Route breakdown
    by_route = {}
    for r in unique_new.values():
        by_route[r['route']] = by_route.get(r['route'], 0) + 1
    print("\nRoute Breakdown:")
    for rt, c in sorted(by_route.items()):
        print(f"  {rt}: {c} events")

    # Geofence breakdown
    by_geo = {}
    for r in unique_new.values():
        by_geo[r['geofence']] = by_geo.get(r['geofence'], 0) + 1
    print("\nGeofence Breakdown:")
    for g, c in sorted(by_geo.items()):
        print(f"  {g}: {c} events")

    # Inspect Master File
    print("\n=== Inspecting Master File Existing Records ===")
    wb = openpyxl.load_workbook(DEST_MASTER_PRIMARY, data_only=True)
    ws = wb['November']
    existing_recs = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 2).value is None and ws.cell(r, 4).value is None:
            continue
        d_val = ws.cell(r, 4).value
        t_val = ws.cell(r, 5).value
        if isinstance(d_val, datetime.datetime):
            d_val = d_val.date()
        elif isinstance(d_val, str):
            d_val = datetime.datetime.strptime(d_val[:10], "%Y-%m-%d").date()
        
        existing_recs.append({
            'route': ws.cell(r, 2).value,
            'bus_no': ws.cell(r, 3).value,
            'date': d_val,
            'time': t_val,
            'geofence': ws.cell(r, 6).value,
            'position': ws.cell(r, 7).value,
            'nb_sb': ws.cell(r, 8).value,
            'remarks': ws.cell(r, 9).value
        })

    print(f"Existing records in November sheet: {len(existing_recs)}")
    
    # Check for date collisions
    collision = [r for r in existing_recs if r['date'].isoformat() in by_date]
    print(f"Colliding records in master for Nov 12-15: {len(collision)}")

    # Combined total
    combined_total = len(existing_recs) + len(unique_new)
    print(f"\nProjected Total Consolidated Records: {len(existing_recs)} (existing) + {len(unique_new)} (new) = {combined_total}")

if __name__ == '__main__':
    analyze()
