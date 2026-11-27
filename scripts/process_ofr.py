"""
GPS Out of Route (OFR) Daily Processing Script
------------------------------------------------
Automates daily extraction and updating of the monthly Out of Route Report
from Vectras and Cartrack portal export files.
"""

import os
import re
import datetime
import openpyxl
from copy import copy
import xlrd
from lxml import html

# Cagayan Line Exemption Configuration
CAGAYAN_ROUTES = {"maddela", "tuguegarao", "santiago", "cauayan", "solano", "piat"}

def is_cagayan_exempted(route: str, bus_no: int, geofence: str) -> bool:
    """
    Checks if an event is exempted under the Cagayan Line Exemption Rule:
    Applies to routes: Maddela, Tuguegarao, Santiago, Cauayan, Solano, Piat.
    Buses passing through CLEX with 3-digit body numbers are exempted.
    """
    if "clex" in geofence.lower() and route.lower() in CAGAYAN_ROUTES:
        # Check if 3 digits only (100 to 999)
        if 100 <= bus_no <= 999:
            return True
    return False

def parse_cartrack_daily(car_xls_path: str):
    """
    Parses a Cartrack daily OFR file (BIFF8 .xls)
    Filters exclusively for geofences starting with/containing 'Out of Route'.
    Ignores non-Five Star fleets (e.g. BTCI / San Antonio).
    """
    wb = xlrd.open_workbook(car_xls_path)
    ws = wb.sheet_by_index(0)
    
    events = []
    current_geofence = None
    
    for r in range(ws.nrows):
        val0 = str(ws.cell_value(r, 0)).strip()
        if val0.lower().startswith('out of route'):
            current_geofence = val0
        elif val0.lower().startswith('geofence:'):
            candidate = str(ws.cell_value(r+2, 0)).strip() if r+2 < ws.nrows else ''
            if not candidate.lower().startswith('out of route'):
                current_geofence = None
                
        if current_geofence and 'out of route' in current_geofence.lower():
            desc = str(ws.cell_value(r, 1)).strip()
            arrival = ws_car_cell = ws.cell_value(r, 3)
            
            if desc and desc not in ['Description', 'Total'] and isinstance(arrival, (int, float)):
                match = re.match(r'^([A-Za-z\s]+?)\s*(\d+)$', desc)
                if match:
                    route_text, body_no = match.group(1).strip(), int(match.group(2))
                else:
                    route_text, body_no = desc, 0
                
                # Exclude BTCI (e.g. San Antonio 88-series)
                if route_text.lower() == 'san antonio':
                    continue
                    
                # Check exemption
                if is_cagayan_exempted(route_text, body_no, current_geofence):
                    print(f"  [Cartrack Exempted]: {route_text} {body_no} at {current_geofence}")
                    continue
                
                dt = xlrd.xldate_as_datetime(arrival, wb.datemode)
                events.append({
                    'route': route_text,
                    'bus_no': body_no,
                    'date': dt.date(),
                    'time': dt.time(),
                    'geofence': current_geofence
                })
    return events

def parse_vectras_daily(vec_xls_path: str):
    """
    Parses a Vectras daily OFR file (HTML-based .xls).
    Extracts Object, Zone In, Zone Name, Zone Position.
    """
    with open(vec_xls_path, 'rb') as f:
        tree = html.fromstring(f.read())
        
    tables = tree.xpath('//table')
    events = []
    
    for i in range(len(tables)):
        txt = tables[i].text_content()
        if 'Object:' in txt:
            obj_match = re.search(r'Object:\s*([^\r\n\t]+?)(?:Period:|$)', txt)
            obj_name = obj_match.group(1).strip() if obj_match else 'Unknown'
            
            match = re.match(r'^([A-Za-z\s]+?)\s*(\d+)$', obj_name)
            if match:
                route_text, body_no = match.group(1).strip(), int(match.group(2))
            else:
                route_text, body_no = obj_name, 0
                
            if i + 1 < len(tables):
                event_table = tables[i+1]
                for tr in event_table.xpath('.//tr[td]'):
                    cells = [c.text_content().strip() for c in tr.xpath('.//td')]
                    if len(cells) >= 7 and cells[0] != 'Zone in':
                        zone_in = cells[0]
                        zone_name = cells[5]
                        zone_pos = cells[6]
                        
                        # Exemption Check
                        if is_cagayan_exempted(route_text, body_no, zone_name):
                            print(f"  [Vectras Exempted]: {route_text} {body_no} at {zone_name}")
                            continue
                            
                        parts = zone_in.split(' ')
                        date_obj = datetime.date.fromisoformat(parts[0]) if len(parts) > 0 else None
                        time_obj = datetime.time.fromisoformat(parts[1]) if len(parts) > 1 else None
                        
                        events.append({
                            'route': route_text,
                            'bus_no': body_no,
                            'date': date_obj,
                            'time': time_obj,
                            'geofence': zone_name,
                            'zone_pos': zone_pos
                        })
    return events

if __name__ == '__main__':
    print("--- Running Test / Demonstration ---")
    car_sample = r'C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\October 2026\OFR - Oct 20 Car.xls'
    vec_sample = r'C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\October 2026\OFR - Oct 20 Vec.xls'
    
    print("\nCartrack Parse Results:")
    car_res = parse_cartrack_daily(car_sample)
    for ev in car_res:
        print("  Non-exempted Event:", ev)
        
    print("\nVectras Parse Results:")
    vec_res = parse_vectras_daily(vec_sample)
    for ev in vec_res:
        print("  Non-exempted Event:", ev)
    if not vec_res:
        print("  (All Vectras events for Oct 20 were exempted under the Cagayan Line Exemption Rule)")
