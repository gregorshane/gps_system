"""
Process CISCO Out of Route Report for November 01-11, 2026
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
    "OFR - Nov 01-05 SF.xls",
    "OFR - Nov 01-05 SQ.xls",
    "OFR - Nov 01-05.xls",
    "OFR - Nov 06-08 SF.xls",
    "OFR - Nov 06-08 SQ.xls",
    "OFR - Nov 06-08.xls",
    "OFR - Nov 09 SF.xls",
    "OFR - Nov 09 SQ.xls",
    "OFR - Nov 09.xls",
    "OFR - Nov 10 SF.xls",
    "OFR - Nov 10 SQ.xls",
    "OFR - Nov 10.xls",
    "OFR - Nov 11 SF.xls",
    "OFR - Nov 11 SQ.xls",
    "OFR - Nov 11.xls"
]

DEST_MASTER_PRIMARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route Report\CISCO OFR Report_November.xlsx"
DEST_MASTER_SECONDARY = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Out of Route Report\CISCO OFR Report_November.xlsx"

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
                            'remarks': None,
                            'raw_file': os.path.basename(fpath)
                        })
    return records

def populate_sheet(ws, sorted_records):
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

    # Clear any residual rows beyond header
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

    # Trim empty rows if any
    if ws.max_row > len(sorted_records) + 1:
        ws.delete_rows(len(sorted_records) + 2, ws.max_row - (len(sorted_records) + 1))

def run():
    print("=== 1. Parsing and De-duplicating Raw CISCO Vectras Files (Nov 01 - 11) ===")
    unique_new_events = {}
    total_parsed = 0
    file_stats = {}
    
    for fname in RAW_FILES:
        fpath = os.path.join(PORTAL_DIR, fname)
        if not os.path.exists(fpath):
            print(f"  WARNING: File missing - {fname}")
            continue
        recs = parse_vectras_file(fpath)
        total_parsed += len(recs)
        file_stats[fname] = len(recs)
        print(f"  Parsed {fname}: {len(recs)} events")
        for r in recs:
            key = (r['route'].lower(), int(r['bus_no']), r['date'].isoformat(), r['time'].isoformat(), r['geofence'])
            if key not in unique_new_events:
                unique_new_events[key] = r

    print(f"\nTotal raw events parsed: {total_parsed}")
    print(f"Total unique events after de-duplication: {len(unique_new_events)}")
    print(f"Duplicates resolved: {total_parsed - len(unique_new_events)}")

    # Check date distribution
    dates_cnt = {}
    for r in unique_new_events.values():
        d_str = r['date'].isoformat()
        dates_cnt[d_str] = dates_cnt.get(d_str, 0) + 1
    print("\nDate distribution of unique events (Nov 01 to Nov 11):")
    for d, c in sorted(dates_cnt.items()):
        print(f"  {d}: {c} events")

    print("\n=== 2. Applying Mandatory 4-Level Ascending Sort ===")
    print("Priority: Route (A-Z) -> Bus No (0-9) -> Date (Oldest to Newest) -> Time (Earliest to Latest)")
    sort_key = lambda x: (str(x['route']).lower(), int(x['bus_no']), x['date'], x['time'])
    all_sorted = sorted(unique_new_events.values(), key=sort_key)
    print(f"Total records ready for master workbook: {len(all_sorted)}")

    print("\n=== 3. Updating Primary Destination Master File ===")
    print(f"Path: {DEST_MASTER_PRIMARY}")
    wb1 = openpyxl.load_workbook(DEST_MASTER_PRIMARY)
    
    # Locate or create 'November' sheet
    sheet_name = 'November'
    if sheet_name not in wb1.sheetnames:
        # Check if 'Nov Vec Summ' exists or active
        for candidate in ['Nov Vec Summ', 'Sheet1']:
            if candidate in wb1.sheetnames:
                sheet_name = candidate
                break
    
    ws1 = wb1[sheet_name]
    print(f"Target sheet in primary master: '{ws1.title}' (prior rows: {ws1.max_row})")
    populate_sheet(ws1, all_sorted)
    wb1.save(DEST_MASTER_PRIMARY)
    print(f"Successfully saved Primary Master File: {DEST_MASTER_PRIMARY}")

    print("\n=== 4. Synchronizing Secondary Master File ===")
    print(f"Path: {DEST_MASTER_SECONDARY}")
    if os.path.exists(DEST_MASTER_SECONDARY):
        wb2 = openpyxl.load_workbook(DEST_MASTER_SECONDARY)
        # In secondary, rename 'October' to 'November' if needed, or target 'November'
        if 'November' in wb2.sheetnames:
            ws2 = wb2['November']
        elif 'October' in wb2.sheetnames:
            ws2 = wb2['October']
            ws2.title = 'November'
            print("Renamed sheet 'October' to 'November' in secondary master.")
        else:
            ws2 = wb2.active
        
        print(f"Target sheet in secondary master: '{ws2.title}' (prior rows: {ws2.max_row})")
        populate_sheet(ws2, all_sorted)
        wb2.save(DEST_MASTER_SECONDARY)
        print(f"Successfully saved Secondary Master File: {DEST_MASTER_SECONDARY}")

    print("\n=== 5. Verification & Summary ===")
    # Verify primary saved file
    v_wb = openpyxl.load_workbook(DEST_MASTER_PRIMARY, data_only=True)
    v_ws = v_wb['November']
    print(f"Verification - Sheet: {v_ws.title}")
    print(f"Verification - Total Rows (including header): {v_ws.max_row}")
    print(f"Verification - Total Data Records: {v_ws.max_row - 1}")
    print(f"First row: {[v_ws.cell(2, c).value for c in range(1, 10)]}")
    print(f"Last row: {[v_ws.cell(v_ws.max_row, c).value for c in range(1, 10)]}")
    print("\n--- Pipeline Successfully Completed! ---")

if __name__ == '__main__':
    run()
