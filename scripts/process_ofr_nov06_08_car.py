"""
Process Cartrack Out of Route Report for Nov 06-08, 2026
Implements SOP_Cleaning_OFR_and_Out_of_Route_Report_11092026.02.docx (Updated)
Strictly Cartrack (Nov Car Summ) - 8 columns:
A: #
B: Route
C: Bus No.
D: Date
E: Time
F: Geofence
G: NB / SB
H: Remarks
"""

import os
import re
import datetime
import xlrd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.xlsx"
CAR_RAW = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\OFR - Nov 06-08 Car.xls"

def parse_cartrack_nov06_08(car_path):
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

def run():
    print("--- 1. Parsing Cartrack Nov 06-08 Raw Export ---")
    new_events = parse_cartrack_nov06_08(CAR_RAW)
    print(f"Extracted new Cartrack events: {len(new_events)}")
    for ev in new_events:
        print(f"  {ev['date']} | {ev['route']} {ev['bus_no']} | {ev['time']} | {ev['geofence']}")

    print("\n--- 2. Reading Existing Nov Car Summ from Master File ---")
    wb = openpyxl.load_workbook(MASTER_FILE)
    ws = wb['Nov Car Summ']
    
    existing_events = []
    for r in range(2, ws.max_row + 1):
        d_val = ws.cell(r, 4).value
        if d_val:
            if isinstance(d_val, datetime.datetime):
                d_obj = d_val.date()
            elif isinstance(d_val, datetime.date):
                d_obj = d_val
            else:
                d_obj = datetime.date.fromisoformat(str(d_val)[:10])
                
            t_val = ws.cell(r, 5).value
            if isinstance(t_val, datetime.time):
                t_obj = t_val
            elif isinstance(t_val, datetime.datetime):
                t_obj = t_val.time()
            else:
                t_obj = datetime.time.fromisoformat(str(t_val).strip())
                
            existing_events.append({
                'route': str(ws.cell(r, 2).value).strip(),
                'bus_no': int(ws.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws.cell(r, 6).value).strip() if ws.cell(r, 6).value else '',
                'nb_sb': str(ws.cell(r, 7).value).strip() if ws.cell(r, 7).value else None,
                'remarks': str(ws.cell(r, 8).value).strip() if ws.cell(r, 8).value else None
            })
    print(f"Existing Nov Car Summ records (Nov 01-05): {len(existing_events)}")

    # Pre-append duplicate check
    existing_dates = {e['date'].isoformat() for e in existing_events}
    new_dates = {e['date'].isoformat() for e in new_events}
    duplicates = existing_dates.intersection(new_dates)
    if duplicates:
        print(f"WARNING: Potential duplicate dates detected: {duplicates}")
    else:
        print(f"Duplicate Check Passed: No dates in Nov 06-08 exist in existing records ({sorted(new_dates)})")

    print("\n--- 3. Combining and Sorting All Cartrack Records ---")
    all_events = existing_events + new_events
    
    # 4-Level Ascending Sort: Date -> Route -> Bus No -> Time
    sort_key = lambda x: (x['date'], str(x['route']).lower(), int(x['bus_no']), x['time'])
    all_sorted = sorted(all_events, key=sort_key)
    print(f"Total Cartrack records to write: {len(all_sorted)}")

    print("\n--- 4. Writing to Nov Car Summ (Strict 8-Column Layout) ---")
    # Formatting setup
    header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    car_headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'NB / SB', 'Remarks']
    for c in range(1, 12):
        if c <= len(car_headers):
            cell = ws.cell(1, c)
            cell.value = car_headers[c-1]
            cell.font = copy(header_font)
            cell.fill = copy(header_fill)
            cell.alignment = copy(header_align)
        else:
            cell = ws.cell(1, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()

    # Column widths
    ws.column_dimensions['A'].width = 6.5
    ws.column_dimensions['B'].width = 19.5
    ws.column_dimensions['C'].width = 13.5
    ws.column_dimensions['D'].width = 12.0
    ws.column_dimensions['E'].width = 14.0
    ws.column_dimensions['F'].width = 28.0
    ws.column_dimensions['G'].width = 15.0
    ws.column_dimensions['H'].width = 50.0
    ws.column_dimensions['I'].width = 9.0

    font_text = Font(name='Arial', size=10)
    font_general = Font(name='Calibri', size=11)
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    align_center = Alignment(horizontal='center', vertical='center')

    # Clear sheet rows
    for r in range(2, max(ws.max_row + 1, len(all_sorted) + 20)):
        for c in range(1, 12):
            cell = ws.cell(r, c)
            cell.value = None
            cell.border = Border()
            cell.fill = PatternFill(fill_type=None)

    for idx, rec in enumerate(all_sorted, 1):
        row_idx = idx + 1
        ws.cell(row_idx, 1).value = idx
        ws.cell(row_idx, 2).value = rec['route']
        ws.cell(row_idx, 3).value = rec['bus_no']
        ws.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
        ws.cell(row_idx, 5).value = rec['time']
        ws.cell(row_idx, 6).value = rec['geofence']
        ws.cell(row_idx, 7).value = rec['nb_sb']
        ws.cell(row_idx, 8).value = rec['remarks']

        for c in range(1, 9):
            cell = ws.cell(row_idx, c)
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
    if ws.max_row > len(all_sorted) + 1:
        ws.delete_rows(len(all_sorted) + 2, ws.max_row - (len(all_sorted) + 1))

    wb.save(MASTER_FILE)
    print(f"\n--- Successfully saved {len(all_sorted)} records to Nov Car Summ! ---")

if __name__ == '__main__':
    run()
