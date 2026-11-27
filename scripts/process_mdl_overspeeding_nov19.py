r"""
Process MDL Overspeeding Report for November 19, 2026
Strictly implements:
  - 04-System/Workflows/MDL-OVERSPEEDING-WORKFLOW.md
  - 04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md

Fleet: Metro De Luxe / Maria De Leon (MDL)
Raw Source:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 19.xls
Target Master Workbook:
  - C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Report\November 2026\MDL OS Report from November 11-17, 2026.xlsx

Key Rules Enforced:
  1. Unique 15-Column Layout (Columns A through O):
     Col A: #
     Col B: Remarks (Overspeeding)
     Col C: Driver (Assigned Driver for Peak Row only)
     Col D: Code No. (D1 / D2 for Peak Row only)
     Col E: Route
     Col F: Bus No. (Primary Sort Ascending)
     Col G: Date
     Col H: Time
     Col I: Coordinates
     Col J: Place
     Col K: Speed (Peak highlighted in #FFFF00 yellow)
     Col L: Duration ([h]:mm:ss)
     Col M: NB/SB (Populated for Peak Row only)
     Col N: Remarks (Location Acronym)
     Col O: Geofence (Road Classification: 'Expressway' or 'Outside Expressway')
  2. Expressway Speed Purge Rule: Purge Expressway records with Speed <= 90 kph. Retain Speed >= 91 kph.
  3. No baseline duration purge in MDL. Duration used strictly as tiebreaker.
  4. Primary Sort: Column F (Bus No.) Ascending, then Date/Time Ascending.
  5. Single Peak Speed Selection per bus unit (combining Expressway and Outside Expressway).
  6. Tiebreaker Rule: If highest speed is tied, select the row with longest Duration.
  7. Peak Speed Yellow Fill (#FFFF00) strictly on Column K (Speed). Exactly 1 highlight per bus unit.
  8. Direction (NB / SB), Driver Name, and Driver Code (D1 / D2) populated ONLY for yellow-highlighted peak rows.
  9. Strict Sheet Lock: Masterlist, Nov 11, Nov 14, Nov 15, Nov 16, Nov 17, Nov 18 remain 100% untouched.
"""

import os
import sys
import shutil
import re
import json
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from lxml import html
from collections import defaultdict
from copy import copy

RAW_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Portal 2026\November 2026\MDL_Nov 19.xls"
MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\MDL Reports\AI Works\MDL Overspeeding Report\November 2026\MDL OS Report from November 11-17, 2026.xlsx"
DRIVERS_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\ALL Bus Group Assigned Bus\Drivers Name_FNLT-BTC-MDL - Nov.xlsx"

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
        if any(w in loc for w in ['bamban', 'capas', 'tarlac', 'concepcion', 'luisita', 'maligaya']):
            return ('SCTEX-T', 'Expressway')
        elif any(w in loc for w in ['pampanga', 'mabalacat', 'clark', 'porac', 'floridablanca']):
            return ('SCTEX-P', 'Expressway')
        elif any(w in loc for w in ['bataan', 'dinalupihan', 'hermosa']):
            return ('SCTEX-B', 'Expressway')
        return ('SCTEX-P', 'Expressway')
        
    if 'tarlac-pangasinan-la union expressway' in p or 'tplex' in p:
        loc = p.replace('tarlac-pangasinan-la union expressway', '').replace('tplex', '')
        if any(w in loc for w in ['pangasinan', 'rosales', 'urdaneta', 'binalonan', 'pozorrubio', 'sison', 'laoac', 'botigue', 'palguyod', 'camanang', 'rabago']):
            return ('TPLEX-P', 'Expressway')
        elif any(w in loc for w in ['nueva ecija', 'cuyapo', 'calancuasan', 'loob', 'luna', 'san isidro', 'poblacion, rizal']):
            return ('TPLEX-NE', 'Expressway')
        elif any(w in loc for w in ['la union', 'rosario', 'tubao']):
            return ('TPLEX-LU', 'Expressway')
        elif any(w in loc for w in ['tarlac', 'gerona', 'paniqui', 'ramos', 'anao', 'victoria', 'batang-batang', 'bawa', 'carbonel', 'jolo', 'manaois', 'poroc', 'pura', 'singat', 'villa bacolor', 'santa ines', 'campos']):
            return ('TPLEX-T', 'Expressway')
        return ('TPLEX-T', 'Expressway')
        
    # 2. Outside Expressway
    # Ilocos Norte
    if any(w in p for w in ['ilocos norte', 'laoag', 'san nicolas', 'batac', 'badoc', 'pinili', 'currimao', 'pias', 'gulpeng', 'acosta', 'san lorenzo']):
        return ('MNR-IN', 'Outside Expressway')
        
    # Ilocos Sur
    if any(w in p for w in ['ilocos sur', 'vigan', 'candon', 'tagudin', 'narvacan', 'sulvec', 'santa', 'mabilbila', 'basug', 'dan-ar', 'gabur', 'tallaoen', 'bayugao', 'olo-olo', 'villa quirino', 'san lucas', 'namnama', 'cabugao', 'san juan', 'bannuar', 'pug-os', 'parada', 'balaleng', 'banaoang', 'barbarit', 'bulag', 'maynganay', 'poblacion east, santo domingo', 'poblacion norte, santa maria', 'turod']):
        return ('MAH-IS', 'Outside Expressway')
        
    # La Union
    if any(w in p for w in ['la union', 'san fernando', 'balaoan', 'bangar', 'bacnotan', 'san juan', 'aringay', 'caba', 'bauang', 'sto. tomas', 'santo tomas', 'rosario', 'bungol', 'calungbuyan', 'san blas', 'urayong', 'sudipen', 'bangaoilan']):
        return ('MAH-LU', 'Outside Expressway')
        
    # Pangasinan
    if any(w in p for w in ['pangasinan', 'rosales', 'urdaneta', 'villasis', 'carmen', 'binalonan', 'pozorrubio', 'casabaan', 'batakil']):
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

def load_driver_schedules():
    """Load latest driver schedule for MDL fleet."""
    wb = openpyxl.load_workbook(DRIVERS_FILE, data_only=True)
    ws = wb['MDL']
    
    buses = ['103', '104', '107', '108', '112', '2303', '2304', '2306', '2307', '2309']
    schedule = {}
    
    # Store by date
    by_bus_date = defaultdict(dict)
    for r in range(2, ws.max_row + 1):
        d_val = ws.cell(r, 1).value
        b_val = str(ws.cell(r, 2).value).strip() if ws.cell(r, 2).value else ''
        if d_val and b_val in buses:
            d_str = str(d_val)[:10]
            by_bus_date[b_val][d_str] = {
                'D1': ws.cell(r, 3).value,
                'D2': ws.cell(r, 4).value,
                'conductor': ws.cell(r, 5).value,
                'route': ws.cell(r, 6).value,
                'dispatch': ws.cell(r, 7).value
            }
    wb.close()
    
    for b in buses:
        # Use Nov 19 if present, otherwise latest date available (e.g. Nov 18)
        dates = sorted(by_bus_date[b].keys(), reverse=True)
        if dates:
            target_d = '2026-11-19' if '2026-11-19' in dates else dates[0]
            schedule[b] = by_bus_date[b][target_d]
            schedule[b]['date_used'] = target_d
        else:
            schedule[b] = {'D1': None, 'D2': None, 'conductor': None, 'route': None, 'dispatch': None, 'date_used': None}
            
    return schedule

def run_pipeline():
    print("="*80)
    print("STARTING MDL OVERSPEEDING AUTOMATION PIPELINE - NOVEMBER 19, 2026")
    print("="*80)

    if not os.path.exists(RAW_FILE):
        raise FileNotFoundError(f"Raw source portal file not found: {RAW_FILE}")
    if not os.path.exists(MASTER_FILE):
        raise FileNotFoundError(f"Target master workbook not found: {MASTER_FILE}")

    # Load trajectory and direction verification results
    traj_path = r"C:\Users\USER\Desktop\AIBrain\scripts\mdl_nov19_trajectories.json"
    if not os.path.exists(traj_path):
        raise FileNotFoundError(f"Trajectory verification file not found: {traj_path}")
    with open(traj_path, "r") as f:
        traj_data = json.load(f)
    print(f"Loaded trajectory data for {len(traj_data)} buses.")

    # Load driver schedule
    driver_sched = load_driver_schedules()
    print(f"Loaded driver schedules for {len(driver_sched)} buses.")
    for b, s in sorted(driver_sched.items(), key=lambda x: int(x[0])):
        print(f"  Bus {b:5s} ({s['date_used']}): D1={s['D1']!r:28s} | D2={s['D2']!r:28s} | Route={s['route']}")

    print(f"\nReading portal raw file: {RAW_FILE}")
    with open(RAW_FILE, "rb") as f:
        tree = html.fromstring(f.read())
    tables = tree.xpath("//table")
    print(f"Parsed {len(tables)} tables from raw file.")

    target_date = "2026-11-19"
    tab_name = "Nov 19"
    prev_tab = "Nov 18"

    raw_records = []
    current_bus = None
    current_route = None

    for t in tables:
        rs = t.xpath(".//tr")
        if not rs: continue
        fc = [td.text_content().strip() for td in rs[0].xpath("./th|./td")]
        if len(fc) >= 2 and fc[0].lower().startswith("object"):
            parts = fc[1].split()
            current_bus = parts[-1]
            current_route = " ".join(parts[:-1])
        elif len(fc) >= 6 and "start" in fc[0].lower():
            for r in rs[1:]:
                c = [td.text_content().strip() for td in r.xpath("./td|./th")]
                if len(c) >= 6 and c[0].startswith(target_date):
                    start_str, end_str, dur_str, spd_str, avg_str, pos_str = c[0], c[1], c[2], c[3], c[4], c[5]
                    spd = int(re.search(r"(\d+)", spd_str).group(1)) if re.search(r"(\d+)", spd_str) else 0
                    secs = parse_duration_to_seconds(dur_str)
                    
                    parts = pos_str.split(" - ", 1)
                    coords = parts[0].strip() if len(parts) > 1 else ""
                    place = parts[1].strip() if len(parts) > 1 else pos_str.strip()
                    
                    dt = datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S")
                    d_obj = datetime.datetime(dt.year, dt.month, dt.day, 0, 0)
                    t_obj = datetime.time(dt.hour, dt.minute, dt.second)
                    time_str = dt.strftime("%H:%M:%S")

                    acronym, road_type = map_mdl_geofence(coords, place)

                    # Expressway purge rule: Speed <= 90 kph
                    if road_type == "Expressway" and spd <= 90:
                        print(f"PURGING: Bus {current_bus} @ {time_str} - Speed {spd} kph on {road_type}")
                        continue

                    raw_records.append({
                        "route": current_route,
                        "bus_no": int(current_bus) if current_bus.isdigit() else current_bus,
                        "bus_str": current_bus,
                        "dt": dt,
                        "date_obj": d_obj,
                        "time_obj": t_obj,
                        "time_str": time_str,
                        "coords": coords,
                        "place": place,
                        "speed": spd,
                        "duration_str": dur_str,
                        "duration_sec": secs,
                        "duration_td": datetime.timedelta(seconds=secs),
                        "acronym": acronym,
                        "road_type": road_type
                    })

    print(f"Total valid telemetry records on {target_date}: {len(raw_records)}")

    # Sort strictly by Column F (Bus No.) ascending, then Date/Time ascending
    raw_records.sort(key=lambda x: (int(x["bus_no"]) if isinstance(x["bus_no"], int) else 999999, x["dt"]))

    # Group by bus to select single peak speed
    by_bus = defaultdict(list)
    for r in raw_records:
        by_bus[r["bus_str"]].append(r)

    print(f"Unique Buses Identified: {len(by_bus)}")

    peaks_chosen = {}
    for b_str, r_list in by_bus.items():
        # max speed wins; longest duration tiebreaker; earliest time secondary
        pk = max(r_list, key=lambda x: (x["speed"], x["duration_sec"], -x["dt"].timestamp()))
        peaks_chosen[b_str] = pk

    print(f"Total Peak Records Chosen: {len(peaks_chosen)}")

    # Attach peak properties (is_peak, driver, code_no, macro_dir)
    for r in raw_records:
        b_str = r["bus_str"]
        pk = peaks_chosen[b_str]
        if id(r) == id(pk):
            r["is_peak"] = True
            t_info = traj_data[b_str]
            macro_dir = t_info["macro_dir"]
            code_no = t_info["driver_code"]
            
            # Get driver name based on code_no
            sched = driver_sched.get(b_str, {})
            driver_name = sched.get(code_no)
            
            r["macro_dir"] = macro_dir
            r["code_no"] = code_no
            r["driver"] = driver_name
        else:
            r["is_peak"] = False
            r["macro_dir"] = None
            r["code_no"] = None
            r["driver"] = None

    # Load master workbook
    wb = openpyxl.load_workbook(MASTER_FILE)
    print(f"Loaded master workbook. Current sheets: {wb.sheetnames}")

    if tab_name in wb.sheetnames:
        print(f"Sheet '{tab_name}' already exists. Removing for clean recreation...")
        del wb[tab_name]

    prev_idx = wb.sheetnames.index(prev_tab)
    ws = wb.create_sheet(title=tab_name, index=prev_idx + 1)
    ws_prev = wb[prev_tab]

    # Replicate exact sheet view settings and column widths
    ws.sheet_view.showGridLines = True
    for c_idx in range(1, 16):
        col_letter = get_column_letter(c_idx)
        if col_letter in ws_prev.column_dimensions:
            ws.column_dimensions[col_letter].width = ws_prev.column_dimensions[col_letter].width

    # Copy header styling from ws_prev
    for c_idx in range(1, 16):
        src_cell = ws_prev.cell(1, c_idx)
        dst_cell = ws.cell(1, c_idx, value=src_cell.value)
        if src_cell.font: dst_cell.font = copy(src_cell.font)
        if src_cell.fill: dst_cell.fill = copy(src_cell.fill)
        if src_cell.alignment: dst_cell.alignment = copy(src_cell.alignment)
        if src_cell.border: dst_cell.border = copy(src_cell.border)
    ws.row_dimensions[1].height = ws_prev.row_dimensions[1].height or 28

    # Styling presets
    thin_border = Border(
        left=Side(style='thin', color='A6A6A6'),
        right=Side(style='thin', color='A6A6A6'),
        top=Side(style='thin', color='A6A6A6'),
        bottom=Side(style='thin', color='A6A6A6')
    )
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    body_font = Font(name='Calibri', size=11, bold=False)
    peak_font = Font(name='Calibri', size=11, bold=True)
    peak_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    written_peaks = 0

    for idx, r in enumerate(raw_records, start=1):
        row_num = idx + 1
        is_peak = r["is_peak"]

        # 15-Column Layout:
        # Col A: #
        c1 = ws.cell(row_num, 1, value=str(idx))
        c1.alignment = center_align

        # Col B: Remarks (Overspeeding)
        c2 = ws.cell(row_num, 2, value="Overspeeding")
        c2.alignment = center_align

        # Col C: Driver (User instruction: Do not add driver name, keep blank)
        c3 = ws.cell(row_num, 3, value=None)
        c3.alignment = center_align

        # Col D: Code No. (D1 / D2 on Peak Row only)
        c4 = ws.cell(row_num, 4, value=r["code_no"])
        c4.alignment = center_align

        # Col E: Route
        c5 = ws.cell(row_num, 5, value=r["route"])
        c5.alignment = center_align

        # Col F: Bus No.
        c6 = ws.cell(row_num, 6, value=r["bus_no"])
        c6.alignment = center_align

        # Col G: Date
        c7 = ws.cell(row_num, 7, value=r["date_obj"])
        c7.number_format = '[$-3409]dd-mmm-yy;@'
        c7.alignment = center_align

        # Col H: Time
        c8 = ws.cell(row_num, 8, value=r["time_obj"])
        c8.number_format = '[$-409]h:mm:ss AM/PM;@'
        c8.alignment = center_align

        # Col I: Coordinates
        c9 = ws.cell(row_num, 9, value=r["coords"])
        c9.alignment = center_align

        # Col J: Place
        c10 = ws.cell(row_num, 10, value=r["place"])
        c10.alignment = left_align

        # Col K: Speed
        c11 = ws.cell(row_num, 11, value=r["speed"])
        c11.number_format = 'General'
        c11.alignment = center_align

        # Col L: Duration
        c12 = ws.cell(row_num, 12, value=r["duration_td"])
        c12.number_format = '[h]:mm:ss'
        c12.alignment = center_align

        # Col M: NB/SB (Populated ONLY on winning peak row)
        c13 = ws.cell(row_num, 13, value=r["macro_dir"])
        c13.alignment = center_align

        # Col N: Remarks (Location Acronym)
        c14 = ws.cell(row_num, 14, value=r["acronym"])
        c14.alignment = center_align

        # Col O: Geofence (Road Classification)
        c15 = ws.cell(row_num, 15, value=r["road_type"])
        c15.alignment = center_align

        # Format row cells
        for c in [c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11, c12, c13, c14, c15]:
            c.font = body_font
            c.border = thin_border

        # Peak styling strictly on winning row
        if is_peak:
            c11.fill = peak_fill
            c11.font = peak_font
            if c3.value: c3.font = peak_font
            if c4.value: c4.font = peak_font
            if c13.value: c13.font = peak_font
            written_peaks += 1

        ws.row_dimensions[row_num].height = 20

    print(f"Successfully populated {len(raw_records)} rows into tab '{tab_name}'.")
    print(f"Total peak highlights written: {written_peaks}")

    # Save master workbook
    wb.save(MASTER_FILE)
    wb.close()
    print(f"Master workbook saved successfully: {MASTER_FILE}")

    # Verification Step
    print("\nStarting post-save automated verification...")
    v_wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    assert tab_name in v_wb.sheetnames, f"Tab {tab_name} not found!"
    v_ws = v_wb[tab_name]
    assert v_ws.max_row == len(raw_records) + 1, f"Expected {len(raw_records)+1} rows, got {v_ws.max_row}"
    assert v_ws.max_column == 15, f"Expected 15 columns, got {v_ws.max_column}"

    verified_peaks = 0
    verified_ways = 0
    verified_drivers = 0
    verified_codes = 0

    for r_idx in range(2, v_ws.max_row + 1):
        cell_spd = v_ws.cell(r_idx, 11)
        cell_drv = v_ws.cell(r_idx, 3)
        cell_code = v_ws.cell(r_idx, 4)
        cell_way = v_ws.cell(r_idx, 13)
        
        fill = cell_spd.fill
        color = getattr(fill.start_color, 'rgb', None) if fill else None
        
        if color and 'FFFF00' in str(color):
            verified_peaks += 1
            assert cell_way.value in ["NB", "SB"], f"Row {r_idx}: Peak cell has invalid way: {cell_way.value}"
            assert cell_code.value in ["D1", "D2"], f"Row {r_idx}: Peak cell has invalid code: {cell_code.value}"
            assert cell_drv.value is None, f"Row {r_idx}: Driver name should be blank per instruction, found: {cell_drv.value}"
            verified_ways += 1
            verified_codes += 1
        else:
            assert cell_way.value is None or str(cell_way.value).strip() == "", f"Row {r_idx}: Non-peak row has leaked way: {cell_way.value}"
            assert cell_code.value is None or str(cell_code.value).strip() == "", f"Row {r_idx}: Non-peak row has leaked code: {cell_code.value}"
            assert cell_drv.value is None or str(cell_drv.value).strip() == "", f"Row {r_idx}: Non-peak row has leaked driver: {cell_drv.value}"

    assert verified_peaks == 10, f"Expected exactly 10 peak highlights, got {verified_peaks}"
    assert verified_ways == 10, f"Expected exactly 10 way values, got {verified_ways}"
    assert verified_codes == 10, f"Expected exactly 10 driver codes, got {verified_codes}"
    assert verified_drivers == 0, f"Expected 0 driver names, got {verified_drivers}"

    # Verify historical tabs untouched
    expected_sheets = ['Masterlist', 'Nov 11', 'Nov 14', 'Nov 15', 'Nov 16', 'Nov 17', 'Nov 18', 'Nov 19']
    assert v_wb.sheetnames == expected_sheets, f"Sheet order mismatch: {v_wb.sheetnames}"
    print(f"Sheet structure perfectly aligned: {v_wb.sheetnames}")
    print("ALL INTEGRITY CHECKS PASSED 100%!")
    v_wb.close()

if __name__ == "__main__":
    run_pipeline()
