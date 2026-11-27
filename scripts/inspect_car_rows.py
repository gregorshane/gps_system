import xlrd

car_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 19 Car.xls"
wb = xlrd.open_workbook(car_path)
ws = wb.sheet_by_index(0)

for r in range(2490, 2620):
    row_vals = [ws.cell_value(r, c) for c in range(min(ws.ncols, 8))]
    if any(row_vals):
        print(f"R{r:4d}: {row_vals}")
