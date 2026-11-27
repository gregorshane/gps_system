import urllib.request, urllib.parse, http.cookiejar, json
import datetime, re, os
import openpyxl

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({'cmd': 'login', 'username': 'axcel_mdl', 'password': 'axcelaigemini', 'mobile': 'false'}).encode('utf-8')
opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}), timeout=15)

# Load Object IMEIs
req_obj = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/settings.objects.php', data=urllib.parse.urlencode({'cmd': 'object_data_get'}).encode('utf-8'), headers={'User-Agent': 'Mozilla/5.0'})
with opener.open(req_obj, timeout=15) as resp:
    objects_data = json.loads(resp.read().decode('utf-8')).get('data', {})

bus_to_imei = {obj.get('name', '').split()[-1]: imei for imei, obj in objects_data.items() if obj.get('name')}

# Load Driver Schedule
wb_drv = openpyxl.load_workbook(r"C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\ALL Bus Group Assigned Bus\Drivers Name_FNLT-BTC-MDL - Nov.xlsx", data_only=True)
ws_drv = wb_drv['MDL']
driver_schedule = {}
for row in ws_drv.iter_rows(values_only=True):
    date_val = row[0]
    if date_val and '2026-11-18' in str(date_val):
        b_no = str(row[1]).strip()
        driver_schedule[b_no] = {
            'D1': str(row[2]).strip() if row[2] else "",
            'D2': str(row[3]).strip() if row[3] else "",
            'conductor': str(row[4]).strip() if row[4] else "",
            'route': str(row[5]).strip() if row[5] else "",
            'dispatch': str(row[6]).strip() if row[6] else ""
        }

SFDO_LAT = 16.627353
SFDO_LON = 120.317670

peaks = [
    {'bus': '103', 'route': 'Laoag', 'dt_str': '2026-11-18 14:19:25', 'speed': 93, 'dur': '11 s', 'coords': '17.447005 °, 120.442933 °', 'place': 'Route 2, Sulvec, Ilocos Sur'},
    {'bus': '104', 'route': 'Laoag', 'dt_str': '2026-11-18 19:31:05', 'speed': 93, 'dur': '14 s', 'coords': '16.982203 °, 120.453101 °', 'place': 'Route 2, Gabur Sur, Ilocos Sur'},
    {'bus': '106', 'route': 'Laoag', 'dt_str': '2026-11-18 23:16:37', 'speed': 93, 'dur': '14 s', 'coords': '15.527756 °, 120.656173 °', 'place': 'Tarlac-Pangasinan-La Union Expressway, Batang-batang, Tarlac City'},
    {'bus': '107', 'route': 'Laoag', 'dt_str': '2026-11-18 14:43:33', 'speed': 97, 'dur': '12 s', 'coords': '17.524613 °, 120.445220 °', 'place': 'Route 2, Magsaysay District, Basug, Ilocos Sur'},
    {'bus': '108', 'route': 'Laoag', 'dt_str': '2026-11-18 23:50:10', 'speed': 106, 'dur': '34 s', 'coords': '17.266140 °, 120.445073 °', 'place': 'Route 2, Poblacion Norte, Dan-ar, Ilocos Sur'},
    {'bus': '110', 'route': 'Laoag', 'dt_str': '2026-11-18 20:17:32', 'speed': 98, 'dur': '4 min 32 s', 'coords': '15.870170 °, 120.608930 °', 'place': 'Carmen East-West Diversion Road, San Bartolome, Rosales, Pangasinan'},
    {'bus': '112', 'route': 'Laoag', 'dt_str': '2026-11-18 23:18:35', 'speed': 95, 'dur': '14 s', 'coords': '15.775543 °, 120.640931 °', 'place': 'Tarlac-Pangasinan-La Union Expressway, Loob, Cuyapo, Nueva Ecija'},
    {'bus': '2302', 'route': 'Nueva Era', 'dt_str': '2026-11-18 03:41:11', 'speed': 92, 'dur': '11 s', 'coords': '14.990275 °, 120.749823 °', 'place': 'San Simon Interchange Bridge, North Luzon Expressway, Pampanga'},
    {'bus': '2303', 'route': 'Nueva Era', 'dt_str': '2026-11-18 21:37:44', 'speed': 94, 'dur': '26 s', 'coords': '14.835881 °, 120.898136 °', 'place': 'Tiaong, Guiguinto, Bulacan'},
    {'bus': '2304', 'route': 'Solsona', 'dt_str': '2026-11-18 00:08:03', 'speed': 95, 'dur': '10 s', 'coords': '17.490611 °, 120.437063 °', 'place': 'Route 2, Magsaysay District, Mabilbila Sur, Ilocos Sur'},
    {'bus': '2306', 'route': 'Nueva Era', 'dt_str': '2026-11-18 23:13:04', 'speed': 92, 'dur': '9 s', 'coords': '17.517026 °, 120.443393 °', 'place': 'Route 2, Magsaysay District, Mabilbila Sur, Ilocos Sur'},
    {'bus': '2307', 'route': 'Laoag', 'dt_str': '2026-11-18 00:11:59', 'speed': 92, 'dur': '12 s', 'coords': '16.962025 °, 120.444713 °', 'place': 'National Highway 2, Tallaoen, Ilocos Sur'},
]

print("="*95, flush=True)
print("MACRO TRAJECTORY AUDIT: 12 PEAK EVENTS", flush=True)
print("="*95, flush=True)

macro_results = []
for p in peaks:
    bus = p['bus']
    imei = bus_to_imei.get(bus)
    dt = datetime.datetime.strptime(p['dt_str'], '%Y-%m-%d %H:%M:%S')
    dt_from = (dt - datetime.timedelta(hours=1, minutes=30)).strftime('%Y-%m-%d %H:%M:%S')
    dt_to = (dt + datetime.timedelta(hours=1, minutes=30)).strftime('%Y-%m-%d %H:%M:%S')
    
    post_data = urllib.parse.urlencode({
        'cmd': 'route_data_get',
        'imei': imei,
        'dtf': dt_from,
        'dtt': dt_to,
        'min_stop_duration': '1'
    }).encode('utf-8')
    
    req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
    with opener.open(req, timeout=15) as resp:
        res = json.loads(resp.read().decode('utf-8'))
    pts = res.get('data', {}).get('route', [])
    
    # Analyze macro progression from first point to last point
    if pts:
        p_first = pts[0]
        p_last = pts[-1]
        lat_start = float(p_first[1])
        lat_end = float(p_last[1])
        time_start = p_first[0]
        time_end = p_last[0]
        lat_diff = lat_end - lat_start
        
        # Closest point to peak
        exact_pt = min(pts, key=lambda x: abs((datetime.datetime.strptime(x[0], '%Y-%m-%d %H:%M:%S') - dt).total_seconds()))
        cur_lat = float(exact_pt[1])
        cur_lon = float(exact_pt[2])
        cur_angle = exact_pt[4]
        
        if lat_diff > 0.05:
            macro_dir = "NB"
        elif lat_diff < -0.05:
            macro_dir = "SB"
        else:
            # check heading angle
            macro_dir = "NB" if (cur_angle < 90 or cur_angle > 270) else "SB"
    else:
        macro_dir = "UNKNOWN"
        lat_start, lat_end = 0, 0
        cur_lat, cur_lon, cur_angle = 0, 0, 0
        time_start, time_end = "", ""
        
    # Checkpoint logic: SFDO La Union (16.627353, 120.317670)
    if macro_dir == "SB":
        code_no = "D1" if cur_lat >= SFDO_LAT else "D2"
    elif macro_dir == "NB":
        code_no = "D1" if cur_lat <= SFDO_LAT else "D2"
    else:
        code_no = "D1"
        
    sched = driver_schedule.get(bus, {})
    driver_name = sched.get(code_no, "")
    dispatch_info = f"{sched.get('route')} ({sched.get('dispatch')})"
    
    item = {
        'bus': bus,
        'route': p['route'],
        'time': p['dt_str'].split()[1],
        'speed': p['speed'],
        'dur': p['dur'],
        'coords': p['coords'],
        'place': p['place'],
        'cur_lat': cur_lat,
        'cur_lon': cur_lon,
        'cur_angle': cur_angle,
        'lat_start': lat_start,
        'lat_end': lat_end,
        'time_start': time_start,
        'time_end': time_end,
        'macro_dir': macro_dir,
        'code_no': code_no,
        'driver': driver_name,
        'dispatch': dispatch_info
    }
    macro_results.append(item)
    print(f"Bus {bus:5s} | Time: {item['time']} | Speed: {p['speed']} kph | Lat: {cur_lat:.4f}")
    print(f"  Macro: {time_start.split()[1]} (Lat {lat_start:.4f}) -> {time_end.split()[1]} (Lat {lat_end:.4f}) [dLat: {lat_diff:+.4f}]")
    print(f"  --> DIRECTION: {macro_dir:2s} | CHECKPOINT: {code_no:2s} | DRIVER: '{driver_name}'")
    print(f"      Dispatch: {dispatch_info}")
    print()

with open(r"C:\Users\USER\Desktop\AIBrain\scripts\mdl_nov18_macro_verified.json", "w") as f:
    json.dump(macro_results, f, indent=2)
print("Saved to mdl_nov18_macro_verified.json", flush=True)
