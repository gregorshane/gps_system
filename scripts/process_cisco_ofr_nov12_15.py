"""
Process CISCO Out of Route Report for November 12-15, 2026
Implements SOP_CISCO_Cleaning_OFR_and_Out_of_Route_Report.docx
Dedicated exclusively to CISCO Fleet (Vectras Only, 9 Columns A to I).
"""

import os
import re
import shutil
import datetime
from copy import copy
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

PORTAL_DIR = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route - Portal Report"
RAW_FILES = [
    "OFR - Nov 12-15 SF.xls",
    "OFR - Nov 12-15 SQ.xls",
    "OFR - Nov 12-15.xls"
]

DEST_MASTER_PRIMARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route Report\CISCO OFR Report_November.xlsx"
DEST_MASTER_SECONDARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Out of Route Report\CISCO OFR Report_November.xlsx"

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

def populate_sheet(ws, sorted_records):
    font_text = Font(name="Arial", size=10)
    font_general = Font(name="Calibri", size=11)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    headers = ["#", "Route", "BusNo.", "Date", "Time", "Geofence", "Zone Position", "NB / SB", "Remarks"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c).value = h

    # Clear residual rows beyond header if any
    if ws.max_row > 1:
        for r in range(2, max(ws.max_row + 1, len(sorted_records) + 20)):
            for c in range(1, 10):
                cell = ws.cell(r, c)
                cell.value = None
                cell.border = Border()
                cell.fill = PatternFill(fill_type=None)

    for idx, rec in enumerate(sorted_records, 1):
        row_idx = idx + 1
        ws.cell(row_idx, 1).value = str(idx)
        ws.cell(row_idx, 2).value = rec["route"]
        ws.cell(row_idx, 3).value = rec["bus_no"]
        ws.cell(row_idx, 4).value = datetime.datetime(rec["date"].year, rec["date"].month, rec["date"].day, 0, 0)
        ws.cell(row_idx, 5).value = rec["time"]
        ws.cell(row_idx, 6).value = rec["geofence"]
        ws.cell(row_idx, 7).value = rec["position"]
        ws.cell(row_idx, 8).value = rec["nb_sb"]
        ws.cell(row_idx, 9).value = rec["remarks"]

        for c in range(1, 10):
            cell = ws.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_left if c == 2 else align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = "[$-3409]dd-mmm-yy;@"
            elif c == 5:
                cell.number_format = "h:mm AM/PM"
            elif c in [2, 6, 7]:
                cell.number_format = "@"
            else:
                cell.number_format = "General"

    if ws.max_row > len(sorted_records) + 1:
        ws.delete_rows(len(sorted_records) + 2, ws.max_row - (len(sorted_records) + 1))

def run():
    print("=== Step 1: Ingesting Raw CISCO Vectras Portal Reports (Nov 12-15) ===")
    new_raw_records = []
    for fname in RAW_FILES:
        fpath = os.path.join(PORTAL_DIR, fname)
        if not os.path.exists(fpath):
            raise FileNotFoundError(f"Missing portal file: {fpath}")
        recs = parse_vectras_file(fpath)
        print(f"  Parsed {fname}: {len(recs)} events")
        new_raw_records.extend(recs)

    # De-duplicate new raw events
    unique_new = {}
    for r in new_raw_records:
        key = (r["route"].lower(), int(r["bus_no"]), r["date"].isoformat(), r["time"].isoformat(), r["geofence"])
        if key not in unique_new:
            unique_new[key] = r

    print(f"Total raw events: {len(new_raw_records)} | Unique new events: {len(unique_new)}")

    print("\n=== Step 2: Loading Existing Records from Master File ===")
    wb_orig = openpyxl.load_workbook(DEST_MASTER_PRIMARY, data_only=True)
    ws_orig = wb_orig["November"]
    existing_records = []
    for r in range(2, ws_orig.max_row + 1):
        if ws_orig.cell(r, 2).value is None and ws_orig.cell(r, 4).value is None:
            continue
        d = ws_orig.cell(r, 4).value
        t = ws_orig.cell(r, 5).value
        if isinstance(d, datetime.datetime):
            d = d.date()
        existing_records.append({
            "route": str(ws_orig.cell(r, 2).value),
            "bus_no": int(ws_orig.cell(r, 3).value),
            "date": d,
            "time": t,
            "geofence": ws_orig.cell(r, 6).value,
            "position": ws_orig.cell(r, 7).value,
            "nb_sb": ws_orig.cell(r, 8).value,
            "remarks": ws_orig.cell(r, 9).value
        })
    print(f"Existing records in master (Nov 01-11): {len(existing_records)}")

    # Pre-append duplicate check
    new_dates = set(r["date"].isoformat() for r in unique_new.values())
    colliding = [r for r in existing_records if r["date"].isoformat() in new_dates]
    if colliding:
        print(f"WARNING: Found {len(colliding)} existing records matching Nov 12-15 dates!")
    else:
        print("Pre-append Duplicate Check: PASSED (0 existing records for Nov 12-15).")

    # Combine and de-duplicate across existing and new
    all_events = {}
    for r in existing_records:
        key = (r["route"].lower(), int(r["bus_no"]), r["date"].isoformat(), r["time"].isoformat() if hasattr(r["time"], "isoformat") else str(r["time"]), r["geofence"])
        all_events[key] = r

    for r in unique_new.values():
        key = (r["route"].lower(), int(r["bus_no"]), r["date"].isoformat(), r["time"].isoformat(), r["geofence"])
        all_events[key] = r

    print(f"Consolidated Total Records: {len(all_events)}")

    print("\n=== Step 3: Applying Mandatory 4-Level Ascending Sort ===")
    print("Priority 1: Route (A-Z) -> Priority 2: Bus No. (0-9) -> Priority 3: Date -> Priority 4: Time")
    sort_key = lambda x: (str(x["route"]).lower(), int(x["bus_no"]), x["date"], x["time"])
    sorted_all = sorted(all_events.values(), key=sort_key)

    print("\n=== Step 4: Creating Safety Backups ===")
    backup_primary = DEST_MASTER_PRIMARY.replace(".xlsx", ".backup_nov11.xlsx")
    shutil.copy2(DEST_MASTER_PRIMARY, backup_primary)
    print(f"Created primary backup: {backup_primary}")

    if os.path.exists(DEST_MASTER_SECONDARY):
        backup_secondary = DEST_MASTER_SECONDARY.replace(".xlsx", ".backup_nov11.xlsx")
        shutil.copy2(DEST_MASTER_SECONDARY, backup_secondary)
        print(f"Created secondary backup: {backup_secondary}")

    print("\n=== Step 5: Updating Master Workbooks ===")
    for path, label in [(DEST_MASTER_PRIMARY, "Primary"), (DEST_MASTER_SECONDARY, "Secondary")]:
        if not os.path.exists(path):
            continue
        wb = openpyxl.load_workbook(path)
        ws = wb["November"]
        populate_sheet(ws, sorted_all)
        wb.save(path)
        print(f"Successfully updated and saved {label} Master: {path}")

    print("\n=== Step 6: Post-Execution Verification ===")
    v_wb = openpyxl.load_workbook(DEST_MASTER_PRIMARY, data_only=True)
    v_ws = v_wb["November"]
    print(f"Verified Sheet: {v_ws.title}")
    print(f"Total Rows: {v_ws.max_row} (Header + {v_ws.max_row - 1} Data Rows)")
    print(f"First Data Row: {[v_ws.cell(2, c).value for c in range(1, 10)]}")
    print(f"Last Data Row: {[v_ws.cell(v_ws.max_row, c).value for c in range(1, 10)]}")
    print("\nProcessing completed successfully!")

if __name__ == "__main__":
    run()
