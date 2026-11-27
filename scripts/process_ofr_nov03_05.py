"""
Process Out of Route (OFR) Reports for Nov 03-05, 2026
Implements SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx (Updated)
Vectras: 9 columns (includes Zone Position in Col G)
Cartrack: 8 columns (NO Address/Position; Col G is NB/SB, Col H is Remarks)
"""

import os
import re
import datetime
import xlrd
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy

# Paths
PORTAL_DIR = r"C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026"
CAR_RAW = os.path.join(PORTAL_DIR, "OFR - Nov 03-05 Car.xls")
VEC_RAW = os.path.join(PORTAL_DIR, "OFR - Nov 03-05 Vec.xls")

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.xlsx"

def parse_vectras_raw(vec_path):
    with open(vec_path, 'rb') as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath('//table')
    
    events = []
    for i, table in enumerate(tables):
        txt = table.text_content()
        if 'Object:' in txt:
            obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
            obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
            if i + 1 < len(tables):
                event_table = tables[i+1]
                rows = event_table.xpath('.//tr[td]')
                for tr in rows:
                    cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                    if len(cells) >= 7 and cells[0] != 'Zone in':
                        m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', obj_name)
                        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                        dt = datetime.datetime.strptime(cells[0], '%Y-%m-%d %H:%M:%S')
                        events.append({
                            'route': r_text,
                            'bus_no': b_no,
                            'date': dt.date(),
                            'time': dt.time(),
                            'geofence': cells[5],
                            'position': cells[6],
                            'nb_sb': None,
                            'remarks': None
                        })
    return events

def parse_cartrack_raw(car_path):
    wb = xlrd.open_workbook(car_path)
    ws = wb.sheet_by_index(0)
    
    events = []
    cur_geo = None
    for r in range(ws.nrows):
        val0 = str(ws.cell_value(r, 0)).strip()
        if val0.lower().startswith('out of route'):
            cur_geo = val0
        elif val0.lower().startswith('geofence:'):
            cand = str(ws.cell_value(r+2, 0)).strip() if r+2 < ws.nrows else ''
            if not cand.lower().startswith('out of route'):
                cur_geo = None
            else:
                cur_geo = cand
                
        if cur_geo and 'out of route' in cur_geo.lower():
            desc = str(ws.cell_value(r, 1)).strip()
            arrival = ws.cell_value(r, 3)
            if desc and desc not in ['Description', 'Total'] and isinstance(arrival, (int, float)):
                m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', desc)
                r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (desc, 0)
                dt = xlrd.xldate_as_datetime(arrival, wb.datemode)
                events.append({
                    'route': r_text,
                    'bus_no': b_no,
                    'date': dt.date(),
                    'time': dt.time(),
                    'geofence': cur_geo,
                    'nb_sb': None,
                    'remarks': None
                })
    return events

def execute_pipeline():
    print("--- 1. Parsing Raw Portal Reports ---")
    vec_new = parse_vectras_raw(VEC_RAW)
    print(f"Vectras parsed: {len(vec_new)} events")
    
    car_new = parse_cartrack_raw(CAR_RAW)
    print(f"Cartrack parsed: {len(car_new)} events")
    
    print("\n--- 2. Loading Master Consolidated File ---")
    wb = openpyxl.load_workbook(MASTER_FILE)
    
    vec_ws = wb['Nov Vec Summ']
    car_ws = wb['Nov Car Summ']
        
    # Standardize Cartrack Header to 8 columns
    header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    vec_headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'Zone Position', 'NB / SB', 'Remarks']
    car_headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'NB / SB', 'Remarks']
    
    for c, h in enumerate(vec_headers, 1):
        vec_ws.cell(1, c).value = h
        
    for c in range(1, 11):
        if c <= len(car_headers):
            cell = car_ws.cell(1, c)
            cell.value = car_headers[c-1]
            cell.font = copy(header_font)
            cell.fill = copy(header_fill)
            cell.alignment = copy(header_align)
        else:
            cell = car_ws.cell(1, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()

    # Column widths for 8-column Cartrack
    car_ws.column_dimensions['A'].width = 6.5
    car_ws.column_dimensions['B'].width = 19.5
    car_ws.column_dimensions['C'].width = 13.5
    car_ws.column_dimensions['D'].width = 12.0
    car_ws.column_dimensions['E'].width = 14.0
    car_ws.column_dimensions['F'].width = 28.0
    car_ws.column_dimensions['G'].width = 15.0  # NB / SB
    car_ws.column_dimensions['H'].width = 50.0  # Remarks
    car_ws.column_dimensions['I'].width = 9.0

    print("\n--- 3. Extracting and Retaining Valid November Records ---")
    # Vectras existing November rows
    vec_retained = []
    for r in range(2, vec_ws.max_row + 1):
        d_val = vec_ws.cell(r, 4).value
        if d_val:
            d_str = str(d_val)[:10]
            if d_str.startswith('2026-11-02'): # Nov 02 original
                if isinstance(d_val, datetime.datetime):
                    d_obj = d_val.date()
                elif isinstance(d_val, datetime.date):
                    d_obj = d_val
                else:
                    d_obj = datetime.date.fromisoformat(str(d_val)[:10])
                    
                t_val = vec_ws.cell(r, 5).value
                if isinstance(t_val, datetime.time):
                    t_obj = t_val
                elif isinstance(t_val, datetime.datetime):
                    t_obj = t_val.time()
                else:
                    t_obj = datetime.time.fromisoformat(str(t_val).strip())
                    
                vec_retained.append({
                    'route': str(vec_ws.cell(r, 2).value).strip(),
                    'bus_no': int(vec_ws.cell(r, 3).value),
                    'date': d_obj,
                    'time': t_obj,
                    'geofence': str(vec_ws.cell(r, 6).value).strip() if vec_ws.cell(r, 6).value else '',
                    'position': str(vec_ws.cell(r, 7).value).strip() if vec_ws.cell(r, 7).value else '',
                    'nb_sb': str(vec_ws.cell(r, 8).value).strip() if vec_ws.cell(r, 8).value else None,
                    'remarks': str(vec_ws.cell(r, 9).value).strip() if vec_ws.cell(r, 9).value else None
                })
    print(f"Retained Vectras November records (Nov 02): {len(vec_retained)}")

    # Cartrack existing November rows (original Nov 01-02 from backup)
    bak_file = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.backup.xlsx"
    wb_bak = openpyxl.load_workbook(bak_file, data_only=True)
    car_bak_ws = wb_bak['Oct Car Summ']
    
    car_retained = []
    for r in range(2, car_bak_ws.max_row + 1):
        d_val = car_bak_ws.cell(r, 4).value
        if d_val:
            d_str = str(d_val)[:10]
            if d_str.startswith('2026-11'):
                if isinstance(d_val, datetime.datetime):
                    d_obj = d_val.date()
                elif isinstance(d_val, datetime.date):
                    d_obj = d_val
                else:
                    d_obj = datetime.date.fromisoformat(str(d_val)[:10])
                    
                t_val = car_bak_ws.cell(r, 5).value
                if isinstance(t_val, datetime.time):
                    t_obj = t_val
                elif isinstance(t_val, datetime.datetime):
                    t_obj = t_val.time()
                else:
                    t_obj = datetime.time.fromisoformat(str(t_val).strip())
                    
                nb_val = car_bak_ws.cell(r, 7).value
                rem_val = car_bak_ws.cell(r, 8).value
                
                car_retained.append({
                    'route': str(car_bak_ws.cell(r, 2).value).strip(),
                    'bus_no': int(car_bak_ws.cell(r, 3).value),
                    'date': d_obj,
                    'time': t_obj,
                    'geofence': str(car_bak_ws.cell(r, 6).value).strip() if car_bak_ws.cell(r, 6).value else '',
                    'nb_sb': str(nb_val).strip() if nb_val else None,
                    'remarks': str(rem_val).strip() if rem_val else None
                })
    print(f"Retained Cartrack November records (Nov 01-02): {len(car_retained)}")

    print("\n--- 4. Combining and Sorting All Records ---")
    all_vec = vec_retained + vec_new
    all_car = car_retained + car_new
    
    sort_key = lambda x: (str(x['route']).lower(), int(x['bus_no']), x['date'], x['time'])
    all_vec_sorted = sorted(all_vec, key=sort_key)
    all_car_sorted = sorted(all_car, key=sort_key)
    
    print(f"Total Vectras records: {len(all_vec_sorted)}")
    print(f"Total Cartrack records: {len(all_car_sorted)}")

    print("\n--- 5. Writing to Sheets with Formatting ---")
    font_text = Font(name='Arial', size=10)
    font_general = Font(name='Calibri', size=11)
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    align_center = Alignment(horizontal='center', vertical='center')

    # 5.A Write Vectras (9 columns)
    for r in range(2, max(vec_ws.max_row + 1, len(all_vec_sorted) + 20)):
        for c in range(1, 10):
            vec_ws.cell(r, c).value = None
            vec_ws.cell(r, c).border = Border()
            vec_ws.cell(r, c).fill = PatternFill(fill_type=None)
            
    for idx, rec in enumerate(all_vec_sorted, 1):
        row_idx = idx + 1
        vec_ws.cell(row_idx, 1).value = idx
        vec_ws.cell(row_idx, 2).value = rec['route']
        vec_ws.cell(row_idx, 3).value = rec['bus_no']
        vec_ws.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
        vec_ws.cell(row_idx, 5).value = rec['time']
        vec_ws.cell(row_idx, 6).value = rec['geofence']
        vec_ws.cell(row_idx, 7).value = rec['position']
        vec_ws.cell(row_idx, 8).value = rec['nb_sb']
        vec_ws.cell(row_idx, 9).value = rec['remarks']
        
        for c in range(1, 10):
            cell = vec_ws.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif c == 5:
                cell.number_format = 'hh:mm AM/PM'
            elif c in [6, 7]:
                cell.number_format = '@'
            else:
                cell.number_format = 'General'

    # 5.B Write Cartrack (8 columns strictly)
    for r in range(2, max(car_ws.max_row + 1, len(all_car_sorted) + 20)):
        for c in range(1, 11):
            car_ws.cell(r, c).value = None
            car_ws.cell(r, c).border = Border()
            car_ws.cell(r, c).fill = PatternFill(fill_type=None)
            
    for idx, rec in enumerate(all_car_sorted, 1):
        row_idx = idx + 1
        car_ws.cell(row_idx, 1).value = idx
        car_ws.cell(row_idx, 2).value = rec['route']
        car_ws.cell(row_idx, 3).value = rec['bus_no']
        car_ws.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
        car_ws.cell(row_idx, 5).value = rec['time']
        car_ws.cell(row_idx, 6).value = rec['geofence']
        car_ws.cell(row_idx, 7).value = rec['nb_sb']       # Col G is NB / SB!
        car_ws.cell(row_idx, 8).value = rec['remarks']     # Col H is Remarks!
        
        for c in range(1, 9):
            cell = car_ws.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif c == 5:
                cell.number_format = 'hh:mm AM/PM'
            elif c == 6:
                cell.number_format = '@'
            else:
                cell.number_format = 'General'

    # Trim empty rows
    if vec_ws.max_row > len(all_vec_sorted) + 1:
        vec_ws.delete_rows(len(all_vec_sorted) + 2, vec_ws.max_row - (len(all_vec_sorted) + 1))
    if car_ws.max_row > len(all_car_sorted) + 1:
        car_ws.delete_rows(len(all_car_sorted) + 2, car_ws.max_row - (len(all_car_sorted) + 1))
        
    wb.save(MASTER_FILE)
    print("\n--- Pipeline Successfully Updated & Saved! ---")

if __name__ == '__main__':
    execute_pipeline()
