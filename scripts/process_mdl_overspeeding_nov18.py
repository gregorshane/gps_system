import os
import sys
import re
import json
import datetime
from collections import defaultdict
from lxml import html
import openpyxl
from copy import copy
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Paths
RAW_PORTAL_PATH = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 18.xls"
MASTER_REPORT_PATH = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Report\November 2026\MDL OS Report from November 11-17, 2026.xlsx"
VERIFIED_PEAKS_PATH = r"C:\Users\USER\Desktop\AIBrain\scripts\mdl_nov18_macro_verified.json"

def parse_duration_to_seconds(dur_str):
    dur_str = dur_str.strip()
    secs = 0
    m_h = re.search(r'(\d+)\s*h', dur_str)
    m_m = re.search(r'(\d+)\s*min', dur_str)
    m_s = re.search(r'(\d+)\s*s', dur_str)
    if m_h: secs += int(m_h.group(1)) * 3600
    if m_m: secs += int(m_m.group(1)) * 60
    if m_s: secs += int(m_s.group(1))
    return secs

def map_mdl_geofence(coords, place):
    p = re.sub(r'\s+', ' ', place.lower().strip())
    
    # 1. Expressways
    if 'north luzon expressway' in p or 'nlex' in p:
        loc = p.replace('north luzon expressway', '').replace('nlex', '')
        if any(w in loc for w in ['valenzuela', 'caloocan', 'quezon city']):
            return ('NLEX-V', 'Expressway')
        elif any(w in loc for w in ['bulacan', 'bocaue', 'guiguinto', 'pulilan', 'balagtas', 'marilao', 'sta. rita', 'santa rita']):
            return ('NLEX-BU', 'Expressway')
        return ('NLEX-P', 'Expressway') # Pampanga (San Fernando, Mexico, Angeles, San Simon, Apalit, Mabalacat)
        
    if 'subic-clark-tarlac expressway' in p or 'sctex' in p:
        loc = p.replace('subic-clark-tarlac expressway', '').replace('sctex', '')
        if any(w in loc for w in ['bamban', 'capas', 'tarlac', 'concepcion']):
            return ('SCTEX-T', 'Expressway')
        elif any(w in loc for w in ['pampanga', 'mabalacat', 'clark', 'porac', 'floridablanca']):
            return ('SCTEX-P', 'Expressway')
        elif any(w in loc for w in ['bataan', 'dinalupihan', 'hermosa']):
            return ('SCTEX-B', 'Expressway')
        return ('SCTEX-P', 'Expressway')
        
    if 'tarlac-pangasinan-la union expressway' in p or 'tplex' in p:
        loc = p.replace('tarlac-pangasinan-la union expressway', '').replace('tplex', '')
        if any(w in loc for w in ['pangasinan', 'rosales', 'urdaneta', 'binalonan', 'pozorrubio', 'sison']):
            return ('TPLEX-P', 'Expressway')
        elif any(w in loc for w in ['nueva ecija', 'cuyapo']):
            return ('TPLEX-NE', 'Expressway')
        elif any(w in loc for w in ['la union', 'rosario', 'tubao']):
            return ('TPLEX-LU', 'Expressway')
        elif any(w in loc for w in ['tarlac', 'gerona', 'paniqui', 'ramos', 'anao', 'victoria', 'batang-batang']):
            return ('TPLEX-T', 'Expressway')
        return ('TPLEX-T', 'Expressway')
        
    # 2. Outside Expressway
    # Ilocos Norte
    if any(w in p for w in ['ilocos norte', 'laoag', 'san nicolas', 'batac', 'badoc', 'pinili', 'currimao']):
        return ('MNR-IN', 'Outside Expressway')
        
    # Ilocos Sur
    if any(w in p for w in ['ilocos sur', 'vigan', 'candon', 'tagudin', 'narvacan', 'sulvec', 'santa', 'mabilbila', 'basug', 'dan-ar', 'gabur', 'tallaoen', 'bayugao', 'olo-olo', 'villa quirino', 'san lucas', 'namnama']):
        return ('MAH-IS', 'Outside Expressway')
        
    # La Union
    if any(w in p for w in ['la union', 'san fernando', 'balaoan', 'bangar', 'bacnotan', 'san juan', 'aringay', 'caba', 'bauang', 'sto. tomas', 'santo tomas', 'rosario', 'bungol', 'calungbuyan', 'san blas']):
        return ('MAH-LU', 'Outside Expressway')
        
    # Pangasinan
    if any(w in p for w in ['pangasinan', 'rosales', 'urdaneta', 'villasis', 'carmen', 'binalonan', 'pozorrubio']):
        if 'carmen east-west' in p:
            return ('MNR-P', 'Outside Expressway')
        return ('MAH-P', 'Outside Expressway')
        
    # Tarlac
    if 'tarlac' in p:
        return ('MAH-T', 'Outside Expressway')
        
    # Pampanga
    if any(w in p for w in ['pampanga', 'angeles', 'san fernando', 'abacan']):
        return ('MAH-P', 'Outside Expressway')
        
    # Bulacan
    if any(w in p for w in ['bulacan', 'guiguinto', 'tiaong']):
        return ('MAH-BU', 'Outside Expressway')
        
    return ('MAH-LU', 'Outside Expressway')

def main():
    print("="*80)
    print("MDL OVERSPEEDING AUDIT & WORKBOOK GENERATOR — NOV 18, 2026")
    print("="*80)
    
    # 1. Load verified peaks
    print(f"Loading verified peaks from: {VERIFIED_PEAKS_PATH}")
    with open(VERIFIED_PEAKS_PATH, 'r', encoding='utf-8') as f:
        verified_peaks_list = json.load(f)
    
    # Map peaks by (bus, time, speed)
    peaks_lookup = {}
    for p in verified_peaks_list:
        key = (p['bus'], p['time'], p['speed'])
        peaks_lookup[key] = p
    print(f"Loaded {len(peaks_lookup)} verified peak events.")
    
    # 2. Parse Raw Telemetry File
    print(f"\nParsing raw telemetry from: {RAW_PORTAL_PATH}")
    tree = html.fromstring(open(RAW_PORTAL_PATH, 'rb').read())
    
    records = []
    current_bus = None
    current_route = None
    
    for t in tree.xpath('//table'):
        rs = t.xpath('.//tr')
        if not rs:
            continue
        fc = [td.text_content().strip() for td in rs[0].xpath('./th|./td')]
        if len(fc) >= 2 and fc[0].lower().startswith('object'):
            parts = fc[1].split()
            current_bus = parts[-1]
            current_route = ' '.join(parts[:-1])
        elif len(fc) >= 6 and 'start' in fc[0].lower():
            for r in rs[1:]:
                c = [td.text_content().strip() for td in r.xpath('./td|./th')]
                if len(c) >= 6:
                    start_str = c[0]
                    end_str = c[1]
                    dur_str = c[2]
                    spd_str = c[3]
                    pos_str = c[5]
                    
                    spd = int(re.search(r'(\d+)', spd_str).group(1)) if re.search(r'(\d+)', spd_str) else 0
                    dur_secs = parse_duration_to_seconds(dur_str)
                    
                    if ' - ' in pos_str:
                        coords, place = pos_str.split(' - ', 1)
                    else:
                        coords, place = "", pos_str
                    coords = coords.strip()
                    place = place.strip()
                    
                    # Parse start datetime
                    dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")
                    d_obj = datetime.datetime(dt.year, dt.month, dt.day, 0, 0)
                    t_obj = datetime.time(dt.hour, dt.minute, dt.second)
                    time_str = dt.strftime("%H:%M:%S")
                    
                    # Geofence & Road type
                    acronym, road_type = map_mdl_geofence(coords, place)
                    
                    # Expressway speed purge rule: <= 90 kph
                    if road_type == 'Expressway' and spd <= 90:
                        print(f"PURGING: Bus {current_bus} @ {time_str} - Speed {spd} kph on {road_type}")
                        continue
                    
                    records.append({
                        'bus': current_bus,
                        'route': current_route,
                        'start_str': start_str,
                        'dt': dt,
                        'date_obj': d_obj,
                        'time_obj': t_obj,
                        'time_str': time_str,
                        'dur_secs': dur_secs,
                        'speed': spd,
                        'coords': coords,
                        'place': place,
                        'acronym': acronym,
                        'road_type': road_type
                    })
    
    print(f"Extracted {len(records)} valid records (all >= 91 kph).")
    
    # 3. Sort records: Bus No. Ascending, then Time Ascending
    records.sort(key=lambda x: (int(x['bus']) if x['bus'].isdigit() else 999999, x['dt']))
    
    # 4. Identify winning peak row per bus and attach peak info
    peak_count = 0
    for r in records:
        key = (r['bus'], r['time_str'], r['speed'])
        if key in peaks_lookup:
            p_info = peaks_lookup[key]
            r['is_peak'] = True
            r['driver'] = p_info['driver']
            r['code_no'] = p_info['code_no']
            r['macro_dir'] = p_info['macro_dir']
            peak_count += 1
        else:
            r['is_peak'] = False
            r['driver'] = None
            r['code_no'] = None
            r['macro_dir'] = None
            
    print(f"Flagged {peak_count} winning peak rows out of {len(records)} records.")
    assert peak_count == 12, f"Expected 12 peaks, found {peak_count}"
    
    # 5. Open Master Workbook and populate 'Nov 18'
    print(f"\nOpening master workbook: {MASTER_REPORT_PATH}")
    wb = openpyxl.load_workbook(MASTER_REPORT_PATH)
    print(f"Existing sheets: {wb.sheetnames}")
    
    # Capture styling reference from 'Nov 11' row 1
    ref_ws = wb['Nov 11']
    ref_header_fill = ref_ws.cell(1, 1).fill
    ref_header_font = Font(name='Calibri', size=11, bold=True, color='000000')
    
    # Standard styling definitions
    data_font = Font(name='Calibri', size=11, bold=False, color='000000')
    data_border = Border(
        left=Side(style='thin', color='FFD9D9D9'),
        right=Side(style='thin', color='FFD9D9D9'),
        top=Side(style='thin', color='FFD9D9D9'),
        bottom=Side(style='thin', color='FFD9D9D9')
    )
    header_border = Border(
        left=Side(style='thin', color='FFD9D9D9'),
        right=Side(style='thin', color='FFD9D9D9'),
        top=Side(style='thin', color='FFD9D9D9'),
        bottom=Side(style='thin', color='FFD9D9D9')
    )
    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')
    yellow_fill = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    
    # Replace sheet 'Nov 18'
    if 'Nov 18' in wb.sheetnames:
        idx = wb.sheetnames.index('Nov 18')
        wb.remove(wb['Nov 18'])
        ws = wb.create_sheet('Nov 18', idx)
    else:
        ws = wb.create_sheet('Nov 18')
        
    # Copy column widths from Nov 11
    col_widths = {
        'A': 6.43,
        'B': 21.0,
        'C': 21.14,
        'D': 21.14,
        'E': 18.0,
        'F': 17.71,
        'G': 20.29,
        'H': 20.29,
        'I': 23.14,
        'J': 136.14,
        'K': 23.29,
        'L': 17.86,
        'M': 14.29,
        'N': 18.71,
        'O': 24.0
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
        
    # Headers strictly matching 15-column MDL layout
    # Col N is 'Remarks' (Location Acronym) and Col O is 'Geofence' (Road Classification)
    headers = [
        '#', 'Remarks ', 'Driver', 'Code No.', 'Route', 'Bus No.',
        'Date', 'Time', 'Coordinates', 'Place ', 'Speed', 'Duration',
        'NB/SB', 'Remarks', 'Geofence'
    ]
    
    ws.row_dimensions[1].height = 25
    for col_idx, h_text in enumerate(headers, 1):
        cell = ws.cell(1, col_idx, h_text)
        cell.fill = copy(ref_header_fill)
        cell.font = ref_header_font
        cell.alignment = align_center
        cell.border = header_border
        
    # Populate 68 data rows
    for row_idx, r in enumerate(records, 1):
        sheet_row = row_idx + 1
        ws.row_dimensions[sheet_row].height = 20
        
        # Row values
        row_values = [
            str(row_idx),                                       # Col A: #
            'Overspeeding',                                     # Col B: Remarks 
            r['driver'] if r['is_peak'] else None,              # Col C: Driver (peak only)
            r['code_no'] if r['is_peak'] else None,             # Col D: Code No. (peak only)
            r['route'],                                         # Col E: Route
            int(r['bus']),                                      # Col F: Bus No.
            r['date_obj'],                                      # Col G: Date
            r['time_obj'],                                      # Col H: Time
            r['coords'],                                        # Col I: Coordinates
            r['place'],                                         # Col J: Place 
            r['speed'],                                         # Col K: Speed
            datetime.timedelta(seconds=r['dur_secs']),          # Col L: Duration
            r['macro_dir'] if r['is_peak'] else None,           # Col M: NB/SB (peak only)
            r['acronym'],                                       # Col N: Remarks (Location Acronym)
            r['road_type']                                      # Col O: Geofence (Road Classification)
        ]
        
        for col_idx, val in enumerate(row_values, 1):
            cell = ws.cell(sheet_row, col_idx, val)
            cell.font = data_font
            cell.border = data_border
            
            # Alignments
            if col_idx == 10: # Place
                cell.alignment = align_left
            else:
                cell.alignment = align_center
                
            # Number Formats
            if col_idx == 7: # Date
                cell.number_format = '[$-3409]dd-mmm-yy;@'
            elif col_idx == 8: # Time
                cell.number_format = '[$-409]h:mm:ss AM/PM;@'
            elif col_idx == 12: # Duration
                cell.number_format = '[h]:mm:ss'
            else:
                cell.number_format = 'General'
                
            # Highlight winning peak speed in Yellow
            if col_idx == 11 and r['is_peak']:
                cell.fill = yellow_fill
                
    # Save Workbook
    print(f"\nSaving updated workbook to: {MASTER_REPORT_PATH}")
    wb.save(MASTER_REPORT_PATH)
    print("Workbook saved successfully!")
    
    # 6. Verification
    print("\n" + "="*80)
    print("VERIFICATION OF GENERATED REPORT")
    print("="*80)
    wb_v = openpyxl.load_workbook(MASTER_REPORT_PATH)
    ws_v = wb_v['Nov 18']
    print(f"Sheet 'Nov 18' max_row: {ws_v.max_row} (expected 69)")
    print(f"Sheet 'Nov 18' max_column: {ws_v.max_column} (expected 15)")
    assert ws_v.max_row == 69, f"Expected 69 rows, got {ws_v.max_row}"
    assert ws_v.max_column == 15, f"Expected 15 columns, got {ws_v.max_column}"
    
    yellow_peaks_found = 0
    drivers_found = 0
    codes_found = 0
    dirs_found = 0
    
    print("\nVerified Peak Events on Sheet 'Nov 18':")
    for r in range(2, 70):
        spd_cell = ws_v.cell(r, 11)
        driver_cell = ws_v.cell(r, 3)
        code_cell = ws_v.cell(r, 4)
        dir_cell = ws_v.cell(r, 13)
        bus_cell = ws_v.cell(r, 6)
        time_cell = ws_v.cell(r, 8)
        acro_cell = ws_v.cell(r, 14)
        geo_cell = ws_v.cell(r, 15)
        
        is_yellow = spd_cell.fill and spd_cell.fill.fill_type == 'solid' and spd_cell.fill.fgColor.value == 'FFFFFF00'
        if is_yellow:
            yellow_peaks_found += 1
            print(f"Row {r:2d} | Bus {bus_cell.value:5d} | Time: {time_cell.value} | Speed: {spd_cell.value} kph | Dir: {dir_cell.value:2s} | Code: {code_cell.value:2s} | Driver: {driver_cell.value:28s} | {acro_cell.value:8s} | {geo_cell.value}")
        if driver_cell.value is not None:
            drivers_found += 1
        if code_cell.value is not None:
            codes_found += 1
        if dir_cell.value is not None:
            dirs_found += 1
            
    print(f"\nVerification Counts:")
    print(f"  Yellow Highlights (Col K): {yellow_peaks_found} / 12")
    print(f"  Drivers Tagged (Col C):    {drivers_found} / 12")
    print(f"  Code No. Tagged (Col D):   {codes_found} / 12")
    print(f"  NB/SB Tagged (Col M):      {dirs_found} / 12")
    
    assert yellow_peaks_found == 12
    assert drivers_found == 12
    assert codes_found == 12
    assert dirs_found == 12
    
    print("\nALL VERIFICATIONS PASSED PERFECTLY!")

if __name__ == '__main__':
    main()
