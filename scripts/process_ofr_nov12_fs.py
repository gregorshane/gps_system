"""
Process Out of Route (OFR) Reports for Nov 12, 2026 - Five Star Dedicated
Implements SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx
Vectras (Nov Vec Summ): 9 columns (includes Zone Position in Col G)
Cartrack (Nov Car Summ): 8 columns (NO Address/Position; Col G is NB/SB, Col H is Remarks)
"""

import os
import re
import datetime
import xlrd
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.xlsx"
CAR_RAW = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 12 Car.xls"
VEC_RAW = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 12 Vec.xls"

if not os.path.exists(CAR_RAW):
    CAR_RAW = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 12 Car.xls"
if not os.path.exists(VEC_RAW):
    VEC_RAW = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 12 Vec.xls"

def parse_vectras_nov12(vec_path):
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

def parse_cartrack_nov12(car_path):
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

def inspect_and_simulate():
    print("=== 1. PARSING RAW FILES ===")
    v_events = parse_vectras_nov12(VEC_RAW)
    c_events = parse_cartrack_nov12(CAR_RAW)
    print(f"Vectras Nov 12 raw events parsed: {len(v_events)}")
    print(f"Cartrack Nov 12 raw events parsed: {len(c_events)}")
    
    print("\n=== 2. READING MASTER WORKBOOK ===")
    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    
    # Existing Cartrack
    ws_car = wb['Nov Car Summ']
    c_existing = []
    for r in range(2, ws_car.max_row + 1):
        d_val = ws_car.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_car.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            c_existing.append({
                'route': str(ws_car.cell(r, 2).value).strip(),
                'bus_no': int(ws_car.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws_car.cell(r, 6).value).strip() if ws_car.cell(r, 6).value else '',
                'nb_sb': str(ws_car.cell(r, 7).value).strip() if ws_car.cell(r, 7).value else None,
                'remarks': str(ws_car.cell(r, 8).value).strip() if ws_car.cell(r, 8).value else None
            })
            
    # Existing Vectras
    ws_vec = wb['Nov Vec Summ']
    v_existing = []
    for r in range(2, ws_vec.max_row + 1):
        d_val = ws_vec.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_vec.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            v_existing.append({
                'route': str(ws_vec.cell(r, 2).value).strip(),
                'bus_no': int(ws_vec.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws_vec.cell(r, 6).value).strip() if ws_vec.cell(r, 6).value else '',
                'position': str(ws_vec.cell(r, 7).value).strip() if ws_vec.cell(r, 7).value else '',
                'nb_sb': str(ws_vec.cell(r, 8).value).strip() if ws_vec.cell(r, 8).value else None,
                'remarks': str(ws_vec.cell(r, 9).value).strip() if ws_vec.cell(r, 9).value else None
            })
            
    print(f"Existing Cartrack rows: {len(c_existing)}")
    print(f"Existing Vectras rows: {len(v_existing)}")
    
    # Duplicate checks
    c_existing_dates = {e['date'].isoformat() for e in c_existing}
    c_new_dates = {e['date'].isoformat() for e in c_events}
    c_dups = c_existing_dates.intersection(c_new_dates)
    print(f"Cartrack Duplicate Check: {'PASSED (0 duplicates)' if not c_dups else 'WARNING duplicates: ' + str(c_dups)}")
    
    v_existing_dates = {e['date'].isoformat() for e in v_existing}
    v_new_dates = {e['date'].isoformat() for e in v_events}
    v_dups = v_existing_dates.intersection(v_new_dates)
    print(f"Vectras Duplicate Check: {'PASSED (0 duplicates)' if not v_dups else 'WARNING duplicates: ' + str(v_dups)}")
    
    # Total projections
    print(f"\nProjected Cartrack Total: {len(c_existing)} + {len(c_events)} = {len(c_existing) + len(c_events)} rows")
    print(f"Projected Vectras Total: {len(v_existing)} + {len(v_events)} = {len(v_existing) + len(v_events)} rows")
    
    if v_events:
        print(f"\n=== ALL {len(v_events)} VECTRAS EVENTS FOR NOV 12 ===")
        for idx, ev in enumerate(v_events, 1):
            print(f"{idx:2d}. Bus {ev['bus_no']:<5} {ev['route']:<12} | {ev['date']} {ev['time']} | {ev['geofence']} | {ev['position']}")
            
    if c_events:
        print("\n=== SAMPLE CARTRACK EVENTS (FIRST 5) ===")
        for ev in c_events[:5]:
            print(f"Bus {ev['bus_no']} ({ev['route']}): {ev['date']} {ev['time']} | {ev['geofence']}")

def execute():
    import shutil
    backup_path = MASTER_FILE.replace('.xlsx', '.backup_nov11.xlsx')
    shutil.copy2(MASTER_FILE, backup_path)
    print(f"Safety backup created at: {backup_path}")
    print("Executing OFR Nov 12 insertion...")
    wb = openpyxl.load_workbook(MASTER_FILE)
    
    # 1. Parse Raw Events
    v_new = parse_vectras_nov12(VEC_RAW)
    c_new = parse_cartrack_nov12(CAR_RAW)
    
    # 2. Extract Existing Events
    ws_car = wb['Nov Car Summ']
    c_existing = []
    for r in range(2, ws_car.max_row + 1):
        d_val = ws_car.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_car.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            c_existing.append({
                'route': str(ws_car.cell(r, 2).value).strip(),
                'bus_no': int(ws_car.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws_car.cell(r, 6).value).strip() if ws_car.cell(r, 6).value else '',
                'nb_sb': str(ws_car.cell(r, 7).value).strip() if ws_car.cell(r, 7).value else None,
                'remarks': str(ws_car.cell(r, 8).value).strip() if ws_car.cell(r, 8).value else None
            })
            
    ws_vec = wb['Nov Vec Summ']
    v_existing = []
    for r in range(2, ws_vec.max_row + 1):
        d_val = ws_vec.cell(r, 4).value
        if d_val:
            d_obj = d_val.date() if isinstance(d_val, datetime.datetime) else (d_val if isinstance(d_val, datetime.date) else datetime.date.fromisoformat(str(d_val)[:10]))
            t_val = ws_vec.cell(r, 5).value
            t_obj = t_val if isinstance(t_val, datetime.time) else (t_val.time() if isinstance(t_val, datetime.datetime) else datetime.time.fromisoformat(str(t_val).strip()))
            v_existing.append({
                'route': str(ws_vec.cell(r, 2).value).strip(),
                'bus_no': int(ws_vec.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws_vec.cell(r, 6).value).strip() if ws_vec.cell(r, 6).value else '',
                'position': str(ws_vec.cell(r, 7).value).strip() if ws_vec.cell(r, 7).value else '',
                'nb_sb': str(ws_vec.cell(r, 8).value).strip() if ws_vec.cell(r, 8).value else None,
                'remarks': str(ws_vec.cell(r, 9).value).strip() if ws_vec.cell(r, 9).value else None
            })
            
    # 3. Combine and Sort (Date -> Route -> Bus No -> Time)
    sort_key = lambda x: (x['date'], str(x['route']).lower(), int(x['bus_no']), x['time'])
    all_car_sorted = sorted(c_existing + c_new, key=sort_key)
    all_vec_sorted = sorted(v_existing + v_new, key=sort_key)
    
    # 4. Styling definitions
    font_text = Font(name='Arial', size=10)
    font_general = Font(name='Calibri', size=11)
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    align_center = Alignment(horizontal='center', vertical='center')
    
    # 5. Write Nov Car Summ (8 columns)
    if len(c_new) > 0:
        header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        car_headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'NB / SB', 'Remarks']
        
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
                
        for r in range(2, max(ws_car.max_row + 1, len(all_car_sorted) + 20)):
            for c in range(1, 12):
                cell = ws_car.cell(r, c)
                cell.value = None
                cell.border = Border()
                cell.fill = PatternFill(fill_type=None)
                
        for idx, rec in enumerate(all_car_sorted, 1):
            row_idx = idx + 1
            ws_car.cell(row_idx, 1).value = idx
            ws_car.cell(row_idx, 2).value = rec['route']
            ws_car.cell(row_idx, 3).value = rec['bus_no']
            ws_car.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
            ws_car.cell(row_idx, 5).value = rec['time']
            ws_car.cell(row_idx, 6).value = rec['geofence']
            ws_car.cell(row_idx, 7).value = rec['nb_sb']
            ws_car.cell(row_idx, 8).value = rec['remarks']
            
            for c in range(1, 9):
                cell = ws_car.cell(row_idx, c)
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
                    
        if ws_car.max_row > len(all_car_sorted) + 1:
            ws_car.delete_rows(len(all_car_sorted) + 2, ws_car.max_row - (len(all_car_sorted) + 1))
        print(f"Nov Car Summ: Updated with {len(all_car_sorted)} rows.")
    else:
        print(f"Nov Car Summ: 0 new Cartrack events for Nov 12. Tab preserved untouched ({len(c_existing)} rows).")
        
    # 6. Write Nov Vec Summ (9 columns)
    if len(v_new) > 0:
        header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        vec_headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'Zone Position', 'NB / SB', 'Remarks']
        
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
                
        for r in range(2, max(ws_vec.max_row + 1, len(all_vec_sorted) + 20)):
            for c in range(1, 12):
                cell = ws_vec.cell(r, c)
                cell.value = None
                cell.border = Border()
                cell.fill = PatternFill(fill_type=None)
                
        for idx, rec in enumerate(all_vec_sorted, 1):
            row_idx = idx + 1
            ws_vec.cell(row_idx, 1).value = idx
            ws_vec.cell(row_idx, 2).value = rec['route']
            ws_vec.cell(row_idx, 3).value = rec['bus_no']
            ws_vec.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
            ws_vec.cell(row_idx, 5).value = rec['time']
            ws_vec.cell(row_idx, 6).value = rec['geofence']
            ws_vec.cell(row_idx, 7).value = rec['position']
            ws_vec.cell(row_idx, 8).value = rec['nb_sb']
            ws_vec.cell(row_idx, 9).value = rec['remarks']
            
            for c in range(1, 10):
                cell = ws_vec.cell(row_idx, c)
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
                    
        if ws_vec.max_row > len(all_vec_sorted) + 1:
            ws_vec.delete_rows(len(all_vec_sorted) + 2, ws_vec.max_row - (len(all_vec_sorted) + 1))
        print(f"Nov Vec Summ: Updated with {len(all_vec_sorted)} rows.")
    else:
        print(f"Nov Vec Summ: 0 new Vectras events for Nov 12. Tab preserved untouched ({len(v_existing)} rows).")
        
    wb.save(MASTER_FILE)
    print(f"SUCCESS: Master file successfully updated and saved to {MASTER_FILE}!")

if __name__ == '__main__':
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == '--execute':
        execute()
    else:
        inspect_and_simulate()
