import xlrd

car_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 19 Car.xls"
wb = xlrd.open_workbook(car_path)
ws = wb.sheet_by_index(0)

print(f"Total rows in Cartrack xls: {ws.nrows}")

geofence_headers = []
for r in range(ws.nrows):
    val0 = str(ws.cell_value(r, 0)).strip()
    if "out of route" in val0.lower():
        geofence_headers.append((r, val0))

print(f"Found {len(geofence_headers)} Out of Route geofence headers:")
for r, g in geofence_headers:
    print(f"  Row {r}: {g}")
