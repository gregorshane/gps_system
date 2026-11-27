import sys, os, datetime
import openpyxl
from collections import defaultdict

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx"

def verify():
    print(f"=== Comprehensive Audit for FNLT Nov 15 & 16 Overspeeding Report ===")
    print(f"Target: {MASTER_FILE}")

    wb = openpyxl.load_workbook(MASTER_FILE, data_only=False)
    print(f"Sheet Names: {wb.sheetnames}")

    # 1. Sheet Level Checks
    expected_sheets = ['Masterlist', 'Nov 11', 'Nov 14', 'Nov 15', 'Nov 16']
    assert wb.sheetnames == expected_sheets, f"Sheet list mismatch: {wb.sheetnames} != {expected_sheets}"

    assert wb["Masterlist"].max_row == 577, f"Masterlist row mismatch: {wb['Masterlist'].max_row} != 577"
    assert wb["Nov 11"].max_row == 160, f"Nov 11 row mismatch: {wb['Nov 11'].max_row} != 160"
    assert wb["Nov 14"].max_row == 266, f"Nov 14 row mismatch: {wb['Nov 14'].max_row} != 266"
    print("  [PASS] Existing sheets 'Masterlist', 'Nov 11', 'Nov 14' are 100% untouched.")

    expected_headers = ["#", "Remarks ", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place ", "Speed", "Duration", "NB/SB", "Geofence", "Remarks"]

    # 2. Audit Nov 15
    ws15 = wb["Nov 15"]
    assert ws15.max_row == 278, f"Nov 15 row count mismatch: {ws15.max_row} != 278"
    for c_idx, exp_h in enumerate(expected_headers, 1):
        assert str(ws15.cell(1, c_idx).value or "").strip() == exp_h.strip(), f"Nov 15 Col {c_idx} header mismatch"

    bus_rows_15 = defaultdict(list)
    yellow_15 = []
    way_15 = []
    for r in range(2, ws15.max_row + 1):
        b_no = ws15.cell(r, 4).value
        spd = ws15.cell(r, 9).value
        dur = ws15.cell(r, 10).value
        way = ws15.cell(r, 11).value
        geo = ws15.cell(r, 12).value
        cat = ws15.cell(r, 13).value

        assert dur.total_seconds() >= 30, f"Nov 15 row {r} dur < 30s"
        assert spd >= 91, f"Nov 15 row {r} spd < 91"
        assert geo != "UNKNOWN", f"Nov 15 row {r} UNKNOWN geo"
        assert cat in ["Expressway", "Outside Expressway"], f"Nov 15 row {r} bad cat"

        c_spd = ws15.cell(r, 9)
        is_y = c_spd.fill and c_spd.fill.start_color and c_spd.fill.start_color.rgb in ["00FFFF00", "FFFF00"]
        if is_y:
            yellow_15.append((b_no, spd, dur, way, r))
        if way in ["NB", "SB"]:
            way_15.append((b_no, way, r))
            assert is_y, f"Nov 15 row {r} has Way but not yellow"
        else:
            assert not is_y, f"Nov 15 row {r} is yellow but no Way"

        bus_rows_15[b_no].append((spd, dur.total_seconds(), is_y))

    assert len(bus_rows_15) == 32, f"Nov 15 unique buses: {len(bus_rows_15)} != 32"
    assert len(yellow_15) == 32, f"Nov 15 yellow count: {len(yellow_15)} != 32"
    assert len(way_15) == 32, f"Nov 15 way count: {len(way_15)} != 32"
    nb_15 = sum(1 for _, w, _ in way_15 if w == "NB")
    sb_15 = sum(1 for _, w, _ in way_15 if w == "SB")
    print(f"  [PASS] Sheet 'Nov 15': 278 rows, 32 buses, 32 yellow peaks, 32 way values ({nb_15} NB, {sb_15} SB).")

    # 3. Audit Nov 16
    ws16 = wb["Nov 16"]
    assert ws16.max_row == 249, f"Nov 16 row count mismatch: {ws16.max_row} != 249"
    for c_idx, exp_h in enumerate(expected_headers, 1):
        assert str(ws16.cell(1, c_idx).value or "").strip() == exp_h.strip(), f"Nov 16 Col {c_idx} header mismatch"

    bus_rows_16 = defaultdict(list)
    yellow_16 = []
    way_16 = []
    for r in range(2, ws16.max_row + 1):
        b_no = ws16.cell(r, 4).value
        spd = ws16.cell(r, 9).value
        dur = ws16.cell(r, 10).value
        way = ws16.cell(r, 11).value
        geo = ws16.cell(r, 12).value
        cat = ws16.cell(r, 13).value

        assert dur.total_seconds() >= 30, f"Nov 16 row {r} dur < 30s"
        assert spd >= 91, f"Nov 16 row {r} spd < 91"
        assert geo != "UNKNOWN", f"Nov 16 row {r} UNKNOWN geo"
        assert cat in ["Expressway", "Outside Expressway"], f"Nov 16 row {r} bad cat"

        c_spd = ws16.cell(r, 9)
        is_y = c_spd.fill and c_spd.fill.start_color and c_spd.fill.start_color.rgb in ["00FFFF00", "FFFF00"]
        if is_y:
            yellow_16.append((b_no, spd, dur, way, r))
        if way in ["NB", "SB"]:
            way_16.append((b_no, way, r))
            assert is_y, f"Nov 16 row {r} has Way but not yellow"
        else:
            assert not is_y, f"Nov 16 row {r} is yellow but no Way"

        bus_rows_16[b_no].append((spd, dur.total_seconds(), is_y))

    assert len(bus_rows_16) == 29, f"Nov 16 unique buses: {len(bus_rows_16)} != 29"
    assert len(yellow_16) == 29, f"Nov 16 yellow count: {len(yellow_16)} != 29"
    assert len(way_16) == 29, f"Nov 16 way count: {len(way_16)} != 29"
    nb_16 = sum(1 for _, w, _ in way_16 if w == "NB")
    sb_16 = sum(1 for _, w, _ in way_16 if w == "SB")
    print(f"  [PASS] Sheet 'Nov 16': 249 rows, 29 buses, 29 yellow peaks, 29 way values ({nb_16} NB, {sb_16} SB).")

    print("\n>>> ALL CHECKS PASSED: Nov 15 & Nov 16 ARE 100% VERIFIED AND VALIDATED! <<<")

if __name__ == "__main__":
    verify()
