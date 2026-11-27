import os, sys, glob, re
import win32com.client as win32

# Paths (as per the SOP)
source_folder = r"C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026"
dest_path = r"C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route Report - 2026\Out of route report_November 2026.xlsx"

if not os.path.isdir(source_folder):
    print(f"Source folder not found: {source_folder}")
    sys.exit(1)

# Helpers to split Object/Description and DateTime strings

def split_combo(txt):
    m = re.match(r"^(\S+)\s+(\d+)$", txt.strip())
    if m:
        return m.group(1), m.group(2)
    return txt.strip(), ''

def split_dt(dt):
    parts = dt.strip().split()
    if len(parts) >= 2:
        return parts[0], parts[1]
    return dt.strip(), ''

excel = win32.DispatchEx('Excel.Application')
excel.Visible = False
excel.DisplayAlerts = False

# ---------- Process Vectras (Vec) ----------
vec_data = []
vec_files = glob.glob(os.path.join(source_folder, '*Vec*.xls*'))
for f in vec_files:
    wb = excel.Workbooks.Open(f, False, True)
    ws = wb.Worksheets(1)
    used = ws.UsedRange
    rows = used.Rows.Count
    for r in range(2, rows+1):
        obj = ws.Cells(r, 2).Text   # Object
        zone_in = ws.Cells(r, 3).Text   # Zone In (date+time)
        zone_name = ws.Cells(r, 4).Text
        zone_pos = ws.Cells(r, 5).Text
        address = ws.Cells(r, 6).Text
        route, body = split_combo(obj)
        date, time = split_dt(zone_in)
        vec_data.append([route, body, date, time, zone_name, zone_pos, address])
    wb.Close(False)

# ---------- Process Cartrack (Car) ----------
car_data = []
car_files = glob.glob(os.path.join(source_folder, '*Car*.xls*'))
for f in car_files:
    wb = excel.Workbooks.Open(f, False, True)
    ws = wb.Worksheets(1)
    used = ws.UsedRange
    rows = used.Rows.Count
    for r in range(2, rows+1):
        group = ws.Cells(r, 2).Text
        if not re.search(r'out[- ]of[- ]route group', group, re.IGNORECASE):
            continue
        desc = ws.Cells(r, 3).Text   # Description
        arr = ws.Cells(r, 4).Text    # Arrival Time
        geofence = ws.Cells(r, 5).Text
        route, body = split_combo(desc)
        date, time = split_dt(arr)
        car_data.append([route, body, date, time, geofence, ''])
    wb.Close(False)

# Sort data
vec_data.sort(key=lambda x: (x[0], int(x[1]) if x[1].isdigit() else x[1], x[2], x[3]))
car_data.sort(key=lambda x: (x[0], int(x[1]) if x[1].isdigit() else x[1], x[2], x[3]))

# ---------- Create output workbook ----------
out_wb = excel.Workbooks.Add()
# Vec sheet
vec_ws = out_wb.Worksheets(1)
vec_ws.Name = 'Vec'
vec_headers = ['Route','BodyNumber','Date','Time','Geofence','Address','Extra']
for c, h in enumerate(vec_headers, start=1):
    vec_ws.Cells(1, c).Value2 = h
for r_idx, row in enumerate(vec_data, start=2):
    for c_idx, val in enumerate(row, start=1):
        vec_ws.Cells(r_idx, c_idx).Value2 = val
# Car sheet
car_ws = out_wb.Worksheets.Add()
car_ws.Name = 'Car'
car_headers = ['Route','BodyNumber','Date','Time','Geofence','Notes']
for c, h in enumerate(car_headers, start=1):
    car_ws.Cells(1, c).Value2 = h
for r_idx, row in enumerate(car_data, start=2):
    for c_idx, val in enumerate(row, start=1):
        car_ws.Cells(r_idx, c_idx).Value2 = val

# Ensure destination folder exists
dest_dir = os.path.dirname(dest_path)
if not os.path.isdir(dest_dir):
    os.makedirs(dest_dir, exist_ok=True)

# Save as .xlsx (Excel infers format from extension)
out_wb.SaveAs(dest_path)
out_wb.Close(False)
excel.Quit()
print(f"✅ Finished – report written to {dest_path}")
