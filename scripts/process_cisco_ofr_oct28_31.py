"""
Process CISCO Out of Route Report for Oct 28-31, 2026
Implements SOP_CISCO_Cleaning_OFR_and_Out_of_Route_Report.docx
Vectras Only (9 Columns: A to I)
"""

import os
import re
import datetime
from lxml import html
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy

PORTAL_DIR = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route - Portal Report"
RAW_FILES = [
    "OFR - Oct 29 - 31.xls",
    "OFR - Oct 29 - 31 SF.xls",
    "OFR - Oct 29 - 31 SQ.xls"
]

BASE_MASTER = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Out of Route Report\CISCO OFR Report_October.xlsx"
DEST_MASTER_PRIMARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route Report\CISCO OFR Report_October.xlsx"
DEST_MASTER_SECONDARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Out of Route Report\CISCO OFR Report_October.xlsx"

def parse_vectras_file(fpath):
    with open(fpath, 'rb') as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath('//table')
    records = []
    for i, table in enumerate(tables):
        txt = table.text_content()
        if 'Object:' in txt:
            obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
            obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
            if i + 1 < len(tables):
                for tr in tables[i+1].xpath('.//tr[td]'):
                    cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                    if len(cells) >= 7 and cells[0] != 'Zone in':
                        m = re.match(r'^([A-Za-z\s\.-]+?)\s*(\d+)$', obj_name)
                        r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                        dt = datetime.datetime.strptime(cells[0], '%Y-%m-%d %H:%M:%S')
                        records.append({
                            'route': r_text,
                            'bus_no': b_no,
                            'date': dt.date(),
                            'time': dt.time(),
                            'geofence': cells[5],
                            'position': cells[6],
                            'nb_sb': None,
                            'remarks': None
                        })
    return records

def run():
    print("--- 1. Parsing and De-duplicating Raw CISCO Vectras Files ---")
    unique_new_events = {}
    total_parsed = 0
    for fname in RAW_FILES:
        fpath = os.path.join(PORTAL_DIR, fname)
        recs = parse_vectras_file(fpath)
        total_parsed += len(recs)
        print(f"  Parsed {fname}: {len(recs)} events")
        for r in recs:
            key = (r['route'].lower(), int(r['bus_no']), r['date'].isoformat(), r['time'].isoformat(), r['geofence'])
            if key not in unique_new_events:
                unique_new_events[key] = r

    print(f"\nTotal raw events parsed: {total_parsed}")
    print(f"Total unique events after de-duplication: {len(unique_new_events)}")

    # Check date distribution
    dates_cnt = {}
    for r in unique_new_events.values():
        d_str = r['date'].isoformat()
        dates_cnt[d_str] = dates_cnt.get(d_str, 0) + 1
    print("\nDate distribution of new unique events:")
    for d, c in sorted(dates_cnt.items()):
        print(f"  {d}: {c} events")

    print("\n--- 2. Reading Existing Baseline Master File ---")
    wb = openpyxl.load_workbook(BASE_MASTER)
    ws = wb['October']
    
    existing_records = []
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

            existing_records.append({
                'route': str(ws.cell(r, 2).value).strip(),
                'bus_no': int(ws.cell(r, 3).value),
                'date': d_obj,
                'time': t_obj,
                'geofence': str(ws.cell(r, 6).value).strip() if ws.cell(r, 6).value else '',
                'position': str(ws.cell(r, 7).value).strip() if ws.cell(r, 7).value else '',
                'nb_sb': str(ws.cell(r, 8).value).strip() if ws.cell(r, 8).value else None,
                'remarks': str(ws.cell(r, 9).value).strip() if ws.cell(r, 9).value else None
            })
    print(f"Existing records in baseline (Oct 04 to Oct 27): {len(existing_records)}")

    print("\n--- 3. Combining and Sorting All Records ---")
    all_records = existing_records + list(unique_new_events.values())
    
    # 4-Level Ascending Sort: Date -> Route -> Bus No -> Time
    sort_key = lambda x: (x['date'], str(x['route']).lower(), int(x['bus_no']), x['time'])
    all_sorted = sorted(all_records, key=sort_key)
    print(f"Total October records to write: {len(all_sorted)}")

    print("\n--- 4. Populating Sheet with Formatting ---")
    font_text = Font(name='Arial', size=10)
    font_general = Font(name='Calibri', size=11)
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')

    headers = ['#', 'Route', 'BusNo.', 'Date', 'Time', 'Geofence', 'Zone Position', 'NB / SB', 'Remarks']
    for c, h in enumerate(headers, 1):
        ws.cell(1, c).value = h

    # Clear existing rows
    for r in range(2, max(ws.max_row + 1, len(all_sorted) + 20)):
        for c in range(1, 10):
            cell = ws.cell(r, c)
            cell.value = None
            cell.border = Border()
            cell.fill = PatternFill(fill_type=None)

    for idx, rec in enumerate(all_sorted, 1):
        row_idx = idx + 1
        ws.cell(row_idx, 1).value = str(idx)
        ws.cell(row_idx, 2).value = rec['route']
        ws.cell(row_idx, 3).value = rec['bus_no']
        ws.cell(row_idx, 4).value = datetime.datetime(rec['date'].year, rec['date'].month, rec['date'].day, 0, 0)
        ws.cell(row_idx, 5).value = rec['time']
        ws.cell(row_idx, 6).value = rec['geofence']
        ws.cell(row_idx, 7).value = rec['position']
        ws.cell(row_idx, 8).value = rec['nb_sb']
        ws.cell(row_idx, 9).value = rec['remarks']

        for c in range(1, 10):
            cell = ws.cell(row_idx, c)
            cell.font = copy(font_text if c in [2, 3] else font_general)
            cell.alignment = copy(align_left if c == 2 else align_center)
            cell.border = copy(thin_border)
            if c == 4:
                cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif c == 5:
                cell.number_format = 'h:mm AM/PM'
            elif c in [2, 6, 7]:
                cell.number_format = '@'
            else:
                cell.number_format = 'General'

    # Trim empty rows
    if ws.max_row > len(all_sorted) + 1:
        ws.delete_rows(len(all_sorted) + 2, ws.max_row - (len(all_sorted) + 1))

    # Save to Primary Destination
    wb.save(DEST_MASTER_PRIMARY)
    print(f"Saved primary master file: {DEST_MASTER_PRIMARY}")

    # Save to Secondary Destination (keep in sync)
    wb.save(DEST_MASTER_SECONDARY)
    print(f"Saved secondary master file: {DEST_MASTER_SECONDARY}")
    print("\n--- Pipeline Successfully Completed! ---")

if __name__ == '__main__':
    run()
