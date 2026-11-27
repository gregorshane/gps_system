import openpyxl

wb = openpyxl.load_workbook(r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\ALL Bus Group Assigned Bus\Drivers Name_FNLT-BTC-MDL - Nov.xlsx", data_only=True)
ws = wb['MDL']

drivers = {}
for row in ws.iter_rows(values_only=True):
    date_val = row[0]
    if date_val and '2026-11-18' in str(date_val):
        bus_no = str(row[1]).strip()
        d1 = str(row[2]).strip() if row[2] else ""
        d2 = str(row[3]).strip() if row[3] else ""
        conductor = str(row[4]).strip() if row[4] else ""
        route = str(row[5]).strip() if row[5] else ""
        dispatch_time = str(row[6]).strip() if row[6] else ""
        drivers[bus_no] = {
            'D1': d1,
            'D2': d2,
            'conductor': conductor,
            'route': route,
            'dispatch': dispatch_time
        }
        print(f"Bus {bus_no}: D1='{d1}' | D2='{d2}' | Conductor='{conductor}' | Route='{route}' | Dispatch='{dispatch_time}'")

target_buses = ['103', '104', '106', '107', '108', '110', '112', '2302', '2303', '2304', '2306', '2307']
print("\n" + "="*80)
print("MATCHING TARGET BUSES TO DRIVER SCHEDULE")
print("="*80)
for b in target_buses:
    if b in drivers:
        d = drivers[b]
        print(f"Bus {b:5s}: D1: {d['D1']:30s} | D2: {d['D2']:30s} | Route: {d['route']:20s} | Dispatch: {d['dispatch']}")
    else:
        print(f"Bus {b:5s}: NOT FOUND IN DRIVER SCHEDULE")
