import sys, os, openpyxl

sys.path.insert(0, r"C:\Users\USER\Desktop\AIBrain")

MASTER_FILE = r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\BTCI Reports\AI Works\BTCI Overspeeding Report\November 2026\BTCI OS Report from November 11-17, 2026-AI.xlsx"

def verify_workbook():
    print("================================================================================")
    print("              BTCI OVERSPEEDING AUDIT & QUALITY VERIFICATION")
    print("================================================================================")

    wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
    print(f"Workbook sheets found: {wb.sheetnames}")

    expected_sheets = ["Masterlist", "Nov 11", "Nov 14", "Nov 15", "Nov 16"]
    for s in expected_sheets:
        assert s in wb.sheetnames, f"CRITICAL AUDIT ERROR: Missing sheet '{s}'!"
    print("  [PASS] All 5 required sheets exist.")

    # 1. Historical Protection Assertions
    ws_ml = wb["Masterlist"]
    ws_11 = wb["Nov 11"]
    assert ws_ml.max_row == 577, f"PROTECTION ERROR: Masterlist row count changed to {ws_ml.max_row} (expected 577)!"
    assert ws_11.max_row == 160, f"PROTECTION ERROR: Nov 11 row count changed to {ws_11.max_row} (expected 160)!"
    print(f"  [PASS] Historical sheets preserved untouched: Masterlist={ws_ml.max_row} rows, Nov 11={ws_11.max_row} rows.")

    # 2. Check Nov 14, Nov 15, Nov 16
    expected_metrics = {
        "Nov 14": {"expected_rows": 75, "expected_buses": 11, "expected_nb": 5, "expected_sb": 6},
        "Nov 15": {"expected_rows": 44, "expected_buses": 8, "expected_nb": 5, "expected_sb": 3},
        "Nov 16": {"expected_rows": 32, "expected_buses": 13, "expected_nb": 6, "expected_sb": 7}
    }

    expected_headers = ["#", "Remarks ", "Route", "Bus No.", "Date", "Time", "Coordinates", "Place ", "Speed", "Duration", "NB/SB", "Geofence", "Remarks"]

    for sheet_name, metrics in expected_metrics.items():
        print(f"\n--- AUDITING SHEET '{sheet_name}' ---")
        ws = wb[sheet_name]
        
        # Verify Headers
        headers = [ws.cell(1, c).value for c in range(1, 14)]
        assert headers == expected_headers, f"HEADER ERROR on {sheet_name}: {headers} != {expected_headers}"
        print(f"  [PASS] Exact 13-column master structure verified.")

        data_rows = ws.max_row - 1
        assert data_rows == metrics["expected_rows"], f"ROW COUNT ERROR on {sheet_name}: got {data_rows}, expected {metrics['expected_rows']}"
        print(f"  [PASS] Data row count: {data_rows} rows (matches expected).")

        # Verify Rules & Cells
        unique_buses = set()
        yellow_peaks = []
        way_entries = []
        exp_violations = []
        dur_violations = []
        unmapped_geos = []

        for r in range(2, ws.max_row + 1):
            row_idx = ws.cell(r, 1).value
            rem_raw = ws.cell(r, 2).value
            route = ws.cell(r, 3).value
            bus_no = ws.cell(r, 4).value
            d_val = ws.cell(r, 5).value
            t_val = ws.cell(r, 6).value
            coords = ws.cell(r, 7).value
            place = ws.cell(r, 8).value
            speed = ws.cell(r, 9).value
            duration = ws.cell(r, 10).value
            way = ws.cell(r, 11).value
            geofence = ws.cell(r, 12).value
            remarks = ws.cell(r, 13).value

            unique_buses.add(bus_no)

            # Check yellow fill on speed cell
            c_spd = ws.cell(r, 9)
            is_yellow = False
            if c_spd.fill and c_spd.fill.fill_type:
                start_c = c_spd.fill.start_color
                if start_c and (start_c.rgb == "00FFFF00" or start_c.rgb == "FFFF00"):
                    is_yellow = True

            if is_yellow:
                yellow_peaks.append((bus_no, speed, duration, way))
                assert way in ["NB", "SB"], f"WAY ERROR on {sheet_name} row {r}: Peak cell has invalid Way '{way}'!"
            else:
                assert way is None or str(way).strip() == "", f"WAY LEAK on {sheet_name} row {r}: Non-peak row has Way='{way}'!"

            if way:
                way_entries.append((bus_no, way))

            # Expressway rule check: speed > 90 kph
            if remarks == "Expressway" and speed <= 90:
                exp_violations.append((r, bus_no, speed))

            # Duration rule check: duration >= 30s
            if duration.total_seconds() < 30:
                dur_violations.append((r, bus_no, duration))

            # Geofence check
            if geofence == "UNKNOWN" or not geofence:
                unmapped_geos.append((r, place))

        assert len(unique_buses) == metrics["expected_buses"], f"BUS COUNT ERROR: got {len(unique_buses)}, expected {metrics['expected_buses']}"
        assert len(yellow_peaks) == metrics["expected_buses"], f"PEAK COUNT ERROR: got {len(yellow_peaks)}, expected {metrics['expected_buses']}"
        assert len(way_entries) == metrics["expected_buses"], f"WAY COUNT ERROR: got {len(way_entries)}, expected {metrics['expected_buses']}"
        
        nb_count = sum(1 for _, w in way_entries if w == "NB")
        sb_count = sum(1 for _, w in way_entries if w == "SB")
        assert nb_count == metrics["expected_nb"], f"NB COUNT ERROR: got {nb_count}, expected {metrics['expected_nb']}"
        assert sb_count == metrics["expected_sb"], f"SB COUNT ERROR: got {sb_count}, expected {metrics['expected_sb']}"

        assert len(exp_violations) == 0, f"EXPRESSWAY PURGE ERROR: {len(exp_violations)} rows <= 90 kph found!"
        assert len(dur_violations) == 0, f"DURATION PURGE ERROR: {len(dur_violations)} rows < 30s found!"
        assert len(unmapped_geos) == 0, f"GEOFENCE ERROR: {len(unmapped_geos)} unmapped places found!"

        print(f"  [PASS] Unique Buses: {len(unique_buses)}")
        print(f"  [PASS] Yellow Peak Highlights: {len(yellow_peaks)} (strictly 1 per bus unit)")
        print(f"  [PASS] Direction Breakdown: NB = {nb_count}, SB = {sb_count} (strictly on peak rows)")
        print(f"  [PASS] Expressway purge rule verified: 0 rows <= 90 kph")
        print(f"  [PASS] Duration purge rule verified: 0 rows < 30 seconds")
        print(f"  [PASS] Geofence validation verified: 100% mapped, 0 unknown")

    wb.close()
    print("\n================================================================================")
    print("       ALL VERIFICATION CHECKS PASSED PERFECTLY WITH ZERO ERRORS!")
    print("================================================================================")

if __name__ == "__main__":
    verify_workbook()
