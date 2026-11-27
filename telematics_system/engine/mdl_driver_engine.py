"""
MDL Driver Code Engine (D1 vs D2)
Authority: MDL-OVERSPEEDING-WORKFLOW.md
Checkpoint: Bataan Transit, SFDO La Union (Quezon Ave, Agtarap Compound)
GPS: 16.627353°, 120.317670°

Rule:
- D1: Ping occurred BEFORE reaching SFDO La Union checkpoint along trip.
- D2: Ping occurred AFTER / ONCE passing SFDO La Union checkpoint along trip.
"""
import openpyxl

SFDO_LAT = 16.627353
SFDO_LON = 120.317670

def evaluate_mdl_driver_code(lat: float, direction: str) -> str:
    """
    Evaluates D1 vs D2 based on latitude and travel direction.
    """
    if lat is None:
        return "D1"
    
    dir_clean = str(direction).strip().upper()
    
    if dir_clean == "SB":
        # Heading South from Ilocos towards Manila
        # North of SFDO (Lat > 16.627353) is BEFORE reaching checkpoint -> D1
        # South of SFDO (Lat <= 16.627353) is AFTER passing checkpoint -> D2
        return "D1" if lat > SFDO_LAT else "D2"
    elif dir_clean == "NB":
        # Heading North from Manila towards Ilocos
        # South of SFDO (Lat < 16.627353) is BEFORE reaching checkpoint -> D1
        # North of SFDO (Lat >= 16.627353) is AFTER passing checkpoint -> D2
        return "D1" if lat < SFDO_LAT else "D2"
    
    return "D1"

def load_mdl_drivers_lookup(driver_file_path: str) -> dict:
    """
    Reads the Drivers Name Excel file and maps Bus No. to Assigned Driver Name.
    """
    drivers_map = {}
    try:
        wb = openpyxl.load_workbook(driver_file_path, data_only=True)
        # Search sheets for MDL
        for sheet_name in wb.sheetnames:
            if "MDL" in sheet_name.upper():
                ws = wb[sheet_name]
                for r in range(2, ws.max_row + 1):
                    bus_val = ws.cell(r, 1).value or ws.cell(r, 2).value
                    driver_val = ws.cell(r, 3).value or ws.cell(r, 4).value
                    if bus_val and driver_val:
                        bus_str = str(bus_val).strip()
                        drivers_map[bus_str] = str(driver_val).strip()
    except Exception as e:
        print(f"Driver masterlist notice: {e}")
    return drivers_map
