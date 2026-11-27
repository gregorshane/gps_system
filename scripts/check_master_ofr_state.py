import openpyxl

master_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route Report - 2026\Out of Route Report_November.xlsx"

wb = openpyxl.load_workbook(master_path, data_only=True)
print("Sheets in workbook:", wb.sheetnames)

ws_vec = wb["Nov Vec Summ"]
print("\n--- Nov Vec Summ ---")
print(f"Max row: {ws_vec.max_row}, Max col: {ws_vec.max_column}")
header_vec = [ws_vec.cell(1, c).value for c in range(1, 11)]
print("Header:", header_vec)

# Check last 10 rows
last_rows_vec = []
for r in range(max(1, ws_vec.max_row - 10), ws_vec.max_row + 1):
    row_vals = [ws_vec.cell(r, c).value for c in range(1, 10)]
    last_rows_vec.append((r, row_vals))
for r, vals in last_rows_vec:
    print(f"Row {r}: {vals}")

ws_car = wb["Nov Car Summ"]
print("\n--- Nov Car Summ ---")
print(f"Max row: {ws_car.max_row}, Max col: {ws_car.max_column}")
header_car = [ws_car.cell(1, c).value for c in range(1, 10)]
print("Header:", header_car)

last_rows_car = []
for r in range(max(1, ws_car.max_row - 10), ws_car.max_row + 1):
    row_vals = [ws_car.cell(r, c).value for c in range(1, 9)]
    last_rows_car.append((r, row_vals))
for r, vals in last_rows_car:
    print(f"Row {r}: {vals}")
