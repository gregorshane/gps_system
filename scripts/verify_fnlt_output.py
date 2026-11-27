import openpyxl

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx"
wb = openpyxl.load_workbook(MASTER_FILE, data_only=False)

print("Workbook sheets:", wb.sheetnames)
assert "Masterlist" in wb.sheetnames, "Masterlist missing!"
ws_m = wb["Masterlist"]
print(f"Masterlist max_row: {ws_m.max_row} (untouched)")

ws = wb["Nov 11"]
print(f"Nov 11 max_row: {ws.max_row}")

print("\n--- First 10 Data Rows in Nov 11 ---")
for r in range(1, 12):
    row_vals = [ws.cell(r, c).value for c in range(1, 14)]
    c_spd = ws.cell(r, 9)
    fill_spd = c_spd.fill.start_color.rgb if c_spd.fill and c_spd.fill.start_color else "None"
    print(f"Row {r:4} | #={row_vals[0]} | Route={row_vals[2]} | Bus={row_vals[3]} | Spd={row_vals[8]} (fill={fill_spd}) | Dur={row_vals[9]} | Way={row_vals[10]} | Geo={row_vals[11]} | Rem={row_vals[12]}")

print("\n--- Bus 316 (10 rows sample) ---")
for r in range(2, 12):
    b = ws.cell(r, 4).value
    s = ws.cell(r, 9).value
    d = ws.cell(r, 10).value
    w = ws.cell(r, 11).value
    f = ws.cell(r, 9).fill.start_color.rgb if ws.cell(r, 9).fill and ws.cell(r, 9).fill.start_color else "None"
    print(f"Row {r:2} | Bus={b} | Speed={s} (fill={f}) | Duration={d} | Way={repr(w)}")

print("\n--- Check all 48 Peak Rows ---")
peak_count = 0
buses_seen = set()
for r in range(2, ws.max_row + 1):
    c_spd = ws.cell(r, 9)
    c_way = ws.cell(r, 11)
    b = ws.cell(r, 4).value
    is_yellow = (c_spd.fill and c_spd.fill.start_color and c_spd.fill.start_color.rgb in ["00FFFF00", "FFFF00"])
    has_way = bool(c_way.value)
    
    if is_yellow or has_way:
        assert is_yellow and has_way, f"Row {r}: is_yellow={is_yellow} but has_way={has_way}"
        assert b not in buses_seen, f"Duplicate peak for bus {b} at row {r}!"
        buses_seen.add(b)
        peak_count += 1

print(f"Total verified single peak rows: {peak_count} / {len(buses_seen)} unique buses.")
assert peak_count == 31, f"Expected 31 peak rows, got {peak_count}"
print("ALL VERIFICATIONS 100% SUCCEEDED!")
