import openpyxl

master_path = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\November 2026\BTCI OS Report from November 11-17, 2026-AI.xlsx"

wb = openpyxl.load_workbook(master_path, data_only=True)
print("Sheets in BTCI master workbook:", wb.sheetnames)

for s in wb.sheetnames:
    ws = wb[s]
    print(f"Sheet '{s}': max_row={ws.max_row}, max_col={ws.max_column}")
    if ws.max_row > 1:
        first_row = [ws.cell(1, c).value for c in range(1, min(ws.max_column + 1, 14))]
        sample_row = [ws.cell(2, c).value for c in range(1, min(ws.max_column + 1, 14))]
        print(f"   Header: {first_row}")
        print(f"   Row 2 : {sample_row}")
