"""
Process Out of Route (OFR) Reports for Nov 19, 2026 (Cartrack & Vectras) - Five Star Dedicated
Strictly implements:
1. GPS-OUT-OF-ROUTE-WORKFLOW.md (SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx)
2. Addendum_Five_Star_Route_Exemptions_11132026.docx (Effective Nov 13, 2026)

Target Workbook:
- C:\\Hazel File\\Report\\Overspeeding\\OUT OF ROUTE - FS\\Out of Route Report - 2026\\Out of Route Report_November.xlsx
- Nov Car Summ: 8 columns (NO Address/Position; Col G is NB / SB, Col H is Remarks)
- Nov Vec Summ: 9 columns (includes Zone Position in Col G, Col H is NB / SB, Col I is Remarks)
"""

import os
import re
import shutil
import datetime
import subprocess
import xlrd
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.xlsx"

CAR_PATHS = [
    r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 19 Car.xls",
    r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 19 Car.xls"
]
VEC_PATHS = [
    r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 19 Vec.xls",
    r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 19 Vec.xls"
]

CAR_RAW = next((p for p in CAR_PATHS if os.path.exists(p)), None)
VEC_RAW = next((p for p in VEC_PATHS if os.path.exists(p)), None)

def is_exempted_five_star_ofr(route: str, geofence: str) -> bool:
    """
    Evaluates whether a Five Star Out of Route event is exempted from encoding.
    Authority: Addendum_Five_Star_Route_Exemptions_11132026.docx
    """
    if not route or not geofence:
        return False
    r = str(route).strip().lower()
    g = str(geofence).strip().lower()
    
    # 1. Dingalan -> Pangatian
    if r == "dingalan" and "pangatian" in g:
        return True
    # 2. Pantabangan -> Baluga
    if r == "pantabangan" and "baluga" in g:
        return True
    # 3. San Jose -> Talavera or Sto. Niño / Sto Nino
    if r == "san jose":
        if "talavera" in g:
            return True
        if "sto" in g and ("nino" in g or "niño" in g):
            return True
    return False

def parse_vectras_nov19(vec_path):
    with open(vec_path, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    
    retained_events = []
    exempted_events = []
    
    for i, table in enumerate(tables):
        txt = table.text_content()
        if "Object:" in txt:
            obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
            obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
            if i + 1 < len(tables):
                event_table = tables[i+1]
                rows = event_table.xpath(".//tr[td]")
                for tr in rows:
                    cells = [c.text_content().strip() for c in tr.xpath(".//td")]
                    if len(cells) >= 7 and cells[0] != "Zone in":
                        m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", obj_name)
                        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                        dt = datetime.datetime.strptime(cells[0], "%Y-%m-%d %H:%M:%S")
                        ev = {
                            "route": r_text,
                            "bus_no": b_no,
                            "date": dt.date(),
                            "time": dt.time(),
                            "geofence": cells[5],
                            "position": cells[6],
                            "nb_sb": None,
                            "remarks": None
                        }
                        if is_exempted_five_star_ofr(r_text, cells[5]):
                            exempted_events.append(ev)
                        else:
                            retained_events.append(ev)
                            
    return retained_events, exempted_events

def parse_cartrack_nov19(car_path):
    wb = xlrd.open_workbook(car_path)
    ws = wb.sheet_by_index(0)
    
    retained_events = []
    exempted_events = []
    cur_geo = None
    
    for r in range(ws.nrows):
        val0 = str(ws.cell_value(r, 0)).strip()
        if val0.lower().startswith("out of route"):
            cur_geo = val0
        elif val0.lower().startswith("geofence:"):
            cand = str(ws.cell_value(r+2, 0)).strip() if r+2 < ws.nrows else ""
            if not cand.lower().startswith("out of route"):
                cur_geo = None
            else:
                cur_geo = cand
                
        if cur_geo and "out of route" in cur_geo.lower():
            desc = str(ws.cell_value(r, 1)).strip()
            arrival = ws.cell_value(r, 3)
            if desc and desc not in ["Description", "Total"] and isinstance(arrival, (int, float)):
                m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", desc)
                r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (desc, 0)
                dt = xlrd.xldate_as_datetime(arrival, wb.datemode)
                ev = {
                    "route": r_text,
                    "bus_no": b_no,
                    "date": dt.date(),
                    "time": dt.time(),
                    "geofence": cur_geo,
                    "nb_sb": None,
                    "remarks": None
                }
                if is_exempted_five_star_ofr(r_text, cur_geo):
                    exempted_events.append(ev)
                else:
                    retained_events.append(ev)
                    
    return retained_events, exempted_events

def execute_pipeline():
    print("=" * 70, flush=True)
    print("FIVE STAR OUT OF ROUTE PROCESSING: NOV 19 CAR & VEC", flush=True)
    print("=" * 70, flush=True)
    
    # Surgical close of master workbook if open
    ps_close = r"C:\Users\USER\Desktop\AIBrain\scripts\surgical_close_ofr_wb.ps1"
    try:
        res = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", ps_close], capture_output=True, text=True)
        print("Surgical close status:\n" + res.stdout.strip(), flush=True)
    except Exception as e:
        print(f"Surgical close exception: {e}", flush=True)
    
    if not CAR_RAW or not os.path.exists(CAR_RAW):
        raise FileNotFoundError(f"Cartrack raw file for Nov 19 not found in {CAR_PATHS}")
    if not VEC_RAW or not os.path.exists(VEC_RAW):
        raise FileNotFoundError(f"Vectras raw file for Nov 19 not found in {VEC_PATHS}")
        
    print(f"Using Cartrack file: {CAR_RAW}", flush=True)
    print(f"Using Vectras file:  {VEC_RAW}", flush=True)
    
    # 1. Parse Raw Files
    v_new, v_exempted = parse_vectras_nov19(VEC_RAW)
    c_new, c_exempted = parse_cartrack_nov19(CAR_RAW)
    
    print(f"\n[VECTRAS RAW NOV 19]", flush=True)
    print(f"Total Events Parsed: {len(v_new) + len(v_exempted)}", flush=True)
    print(f"Route-Specific Exemptions Excluded: {len(v_exempted)}", flush=True)
    print(f"Actionable Events Retained: {len(v_new)}", flush=True)
    
    print(f"\n[CARTRACK RAW NOV 19]", flush=True)
    print(f"Total Events Parsed: {len(c_new) + len(c_exempted)}", flush=True)
    print(f"Route-Specific Exemptions Excluded: {len(c_exempted)}", flush=True)
    print(f"Actionable Events Retained: {len(c_new)}", flush=True)
    
    # 2. Load Master File & Create Backup
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Master file not found: {MASTER_FILE}")
        
    local_backup_dir = r"C:\Users\USER\Desktop\AIBrain\scratch"
    os.makedirs(local_backup_dir, exist_ok=True)
    local_backup_path = os.path.join(local_backup_dir, "Out of Route Report_November.backup_nov18_final.xlsx")
    shutil.copy2(MASTER_FILE, local_backup_path)
    print(f"\n[LOCAL SAFETY BACKUP CREATED]", flush=True)
    print(f"Saved: {local_backup_path}", flush=True)

    backup_path = MASTER_FILE.replace(".xlsx", ".backup_nov18_final.xlsx")
    try:
        shutil.copy2(MASTER_FILE, backup_path)
        print(f"[MASTER DIR SAFETY BACKUP CREATED]\nSaved: {backup_path}", flush=True)
    except Exception as be:
        print(f"[MASTER DIR BACKUP SKIPPED]: {be}", flush=True)
        
    wb = openpyxl.load_workbook(MASTER_FILE)
    ws_car = wb["Nov Car Summ"]
    ws_vec = wb["Nov Vec Summ"]
    
    # 3. Read Existing Records
    c_existing = []
    for r in range(2, ws_car.max_row + 1):
        d_val = ws_car.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_car.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            c_existing.append({
                "route": str(ws_car.cell(r, 2).value).strip(),
                "bus_no": int(ws_car.cell(r, 3).value),
                "date": d_obj,
                "time": t_obj,
                "geofence": str(ws_car.cell(r, 6).value).strip() if ws_car.cell(r, 6).value else "",
                "nb_sb": str(ws_car.cell(r, 7).value).strip() if ws_car.cell(r, 7).value else None,
                "remarks": str(ws_car.cell(r, 8).value).strip() if ws_car.cell(r, 8).value else None
            })
            
    v_existing = []
    for r in range(2, ws_vec.max_row + 1):
        d_val = ws_vec.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_vec.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            v_existing.append({
                "route": str(ws_vec.cell(r, 2).value).strip(),
                "bus_no": int(ws_vec.cell(r, 3).value),
                "date": d_obj,
                "time": t_obj,
                "geofence": str(ws_vec.cell(r, 6).value).strip() if ws_vec.cell(r, 6).value else "",
                "position": str(ws_vec.cell(r, 7).value).strip() if ws_vec.cell(r, 7).value else "",
                "nb_sb": str(ws_vec.cell(r, 8).value).strip() if ws_vec.cell(r, 8).value else None,
                "remarks": str(ws_vec.cell(r, 9).value).strip() if ws_vec.cell(r, 9).value else None
            })
            
    print(f"\n[PRE-APPEND DUPLICATE CHECK]", flush=True)
    c_existing_dates = {e["date"].isoformat() for e in c_existing}
    c_new_dates = {e["date"].isoformat() for e in c_new}
    c_dups = c_existing_dates.intersection(c_new_dates)
    if c_dups:
        raise ValueError(f"Cartrack duplicate dates detected: {c_dups}")
    print(f"Cartrack Duplicate Check: PASSED (Existing: {len(c_existing)} rows, New dates: {sorted(list(c_new_dates))})", flush=True)
    
    v_existing_dates = {e["date"].isoformat() for e in v_existing}
    v_new_dates = {e["date"].isoformat() for e in v_new}
    v_dups = v_existing_dates.intersection(v_new_dates)
    if v_dups:
        raise ValueError(f"Vectras duplicate dates detected: {v_dups}")
    print(f"Vectras Duplicate Check: PASSED (Existing: {len(v_existing)} rows, New dates: {sorted(list(v_new_dates))})", flush=True)
    
    # 4. Sort 4-Levels: Date -> Route -> Bus No -> Time
    sort_key = lambda x: (x["date"], str(x["route"]).lower(), int(x["bus_no"]), x["time"])
    all_car_sorted = sorted(c_existing + c_new, key=sort_key)
    all_vec_sorted = sorted(v_existing + v_new, key=sort_key)
    
    print(f"\n[RECORD PROJECTIONS]", flush=True)
    print(f"Cartrack Total Rows: {len(c_existing)} existing + {len(c_new)} new = {len(all_car_sorted)} rows", flush=True)
    print(f"Vectras Total Rows: {len(v_existing)} existing + {len(v_new)} new = {len(all_vec_sorted)} rows", flush=True)
    
    # 5. Styling & Writing
    font_text = Font(name="Arial", size=10)
    font_general = Font(name="Calibri", size=11)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    align_center = Alignment(horizontal="center", vertical="center")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # --- Write Cartrack (8 Columns) ---
    car_headers = ["#", "Route", "BusNo.", "Date", "Time", "Geofence", "NB / SB", "Remarks"]
    for c in range(1, 12):
        if c <= len(car_headers):
            cell = ws_car.cell(1, c)
            cell.value = car_headers[c-1]
            cell.font = copy(header_font)
            cell.fill = copy(header_fill)
            cell.alignment = copy(header_align)
        else:
            cell = ws_car.cell(1, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            
    # Clear old data rows
    for r in range(2, max(ws_car.max_row + 1, len(all_car_sorted) + 20)):
        for c in range(1, 12):
            cell = ws_car.cell(r, c)
            cell.value = None
            cell.border = Border()
            cell.fill = PatternFill(fill_type=None)
            
    for idx, rec in enumerate(all_car_sorted, 1):
        row_idx = idx + 1
        ws_car.cell(row_idx, 1).value = idx
        ws_car.cell(row_idx, 2).value = rec["route"]
        ws_car.cell(row_idx, 3).value = rec["bus_no"]
        ws_car.cell(row_idx, 4).value = datetime.datetime(rec["date"].year, rec["date"].month, rec["date"].day, 0, 0)
        ws_car.cell(row_idx, 5).value = rec["time"]
        ws_car.cell(row_idx, 6).value = rec["geofence"]
        ws_car.cell(row_idx, 7).value = rec["nb_sb"]
        ws_car.cell(row_idx, 8).value = rec["remarks"]
        
        for c in range(1, 9):
            cell = ws_car.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = "[$-3409]dd-mmm-yy;@"
            elif c == 5:
                cell.number_format = "hh:mm AM/PM"
            elif c == 6:
                cell.number_format = "@"
            else:
                cell.number_format = "General"
                
    if ws_car.max_row > len(all_car_sorted) + 1:
        ws_car.delete_rows(len(all_car_sorted) + 2, ws_car.max_row - (len(all_car_sorted) + 1))
        
    print(f"Nov Car Summ: Successfully populated {len(all_car_sorted)} rows.", flush=True)
    
    # --- Write Vectras (9 Columns) ---
    vec_headers = ["#", "Route", "BusNo.", "Date", "Time", "Geofence", "Zone Position", "NB / SB", "Remarks"]
    for c in range(1, 12):
        if c <= len(vec_headers):
            cell = ws_vec.cell(1, c)
            cell.value = vec_headers[c-1]
            cell.font = copy(header_font)
            cell.fill = copy(header_fill)
            cell.alignment = copy(header_align)
        else:
            cell = ws_vec.cell(1, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            
    # Clear old data rows
    for r in range(2, max(ws_vec.max_row + 1, len(all_vec_sorted) + 20)):
        for c in range(1, 12):
            cell = ws_vec.cell(r, c)
            cell.value = None
            cell.border = Border()
            cell.fill = PatternFill(fill_type=None)
            
    for idx, rec in enumerate(all_vec_sorted, 1):
        row_idx = idx + 1
        ws_vec.cell(row_idx, 1).value = idx
        ws_vec.cell(row_idx, 2).value = rec["route"]
        ws_vec.cell(row_idx, 3).value = rec["bus_no"]
        ws_vec.cell(row_idx, 4).value = datetime.datetime(rec["date"].year, rec["date"].month, rec["date"].day, 0, 0)
        ws_vec.cell(row_idx, 5).value = rec["time"]
        ws_vec.cell(row_idx, 6).value = rec["geofence"]
        ws_vec.cell(row_idx, 7).value = rec["position"]
        ws_vec.cell(row_idx, 8).value = rec["nb_sb"]
        ws_vec.cell(row_idx, 9).value = rec["remarks"]
        
        for c in range(1, 10):
            cell = ws_vec.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = "[$-3409]dd-mmm-yy;@"
            elif c == 5:
                cell.number_format = "hh:mm AM/PM"
            elif c in [6, 7]:
                cell.number_format = "@"
            else:
                cell.number_format = "General"
                
    if ws_vec.max_row > len(all_vec_sorted) + 1:
        ws_vec.delete_rows(len(all_vec_sorted) + 2, ws_vec.max_row - (len(all_vec_sorted) + 1))
        
    print(f"Nov Vec Summ: Successfully populated {len(all_vec_sorted)} rows.", flush=True)
    
    # Save Workbook
    wb.save(MASTER_FILE)
    print(f"\n[SAVED SUCCESSFULLY]", flush=True)
    print(f"Master file saved to: {MASTER_FILE}", flush=True)
    
    # Post-Verification
    print(f"\n=== POST-EXECUTION VERIFICATION ===", flush=True)
    wb_v = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    assert wb_v["Nov Car Summ"].max_row == len(all_car_sorted) + 1, "Cartrack row count mismatch!"
    assert wb_v["Nov Vec Summ"].max_row == len(all_vec_sorted) + 1, "Vectras row count mismatch!"
    
    # Check sequential numbering
    for i, r in enumerate(range(2, len(all_car_sorted) + 2), 1):
        assert wb_v["Nov Car Summ"].cell(r, 1).value == i, f"Cartrack sequential gap at row {r}"
    for i, r in enumerate(range(2, len(all_vec_sorted) + 2), 1):
        assert wb_v["Nov Vec Summ"].cell(r, 1).value == i, f"Vectras sequential gap at row {r}"
        
    print(f"Cartrack Verification: Exactly {len(all_car_sorted)} rows, sequential 1 to {len(all_car_sorted)}.")
    print(f"Vectras Verification:  Exactly {len(all_vec_sorted)} rows, sequential 1 to {len(all_vec_sorted)}.")
    wb_v.close()
    print("ALL VERIFICATIONS PASSED WITH ZERO ERRORS!", flush=True)

if __name__ == "__main__":
    execute_pipeline()
