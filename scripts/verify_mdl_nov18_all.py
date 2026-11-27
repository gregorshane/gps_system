import urllib.request, urllib.parse, http.cookiejar, json
import datetime, re, os, sys
import openpyxl

print("Starting verification...", flush=True)

# 1. Connect to Vectras WTrackLite with axcel_mdl
cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({
    'cmd': 'login',
    'username': 'axcel_mdl',
    'password': 'axcelaigemini',
    'mobile': 'false'
}).encode('utf-8')
opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}), timeout=15)
print("Logged in successfully.", flush=True)

# 2. Get Object IMEIs
req_obj = urllib.request.Request(
    'https://wtracklite2.vectras-inc.com/func/settings.objects.php',
    data=urllib.parse.urlencode({'cmd': 'object_data_get'}).encode('utf-8'),
    headers={'User-Agent': 'Mozilla/5.0'}
)
with opener.open(req_obj, timeout=15) as resp:
    objects_data = json.loads(resp.read().decode('utf-8')).get('data', {})

name_to_imei = {}
bus_to_imei = {}
for imei, obj in objects_data.items():
    name = obj.get('name', '').strip()
    name_to_imei[name] = imei
    parts = name.split()
    if parts:
        bus_no = parts[-1]
        bus_to_imei[bus_no] = imei
print(f"Loaded {len(bus_to_imei)} bus IMEIs.", flush=True)

# 3. Load Driver Schedule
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

print("="*90, flush=True)
print("VECTRAS TELEMETRY VERIFICATION — NB/SB & D1/D2 DRIVER ASSIGNMENT", flush=True)
print("="*90, flush=True)

results = []

for p in peaks:
    bus = p['bus']
    imei = bus_to_imei.get(bus)
    dt = datetime.datetime.strptime(p['dt_str'], '%Y-%m-%d %H:%M:%S')
    dt_from = (dt - datetime.timedelta(hours=1)).strftime('%Y-%m-%d %H:%M:%S')
    dt_to = (dt + datetime.timedelta(hours=1)).strftime('%Y-%m-%d %H:%M:%S')
    
    post_data = urllib.parse.urlencode({
        'cmd': 'route_data_get',
        'imei': imei,
        'dtf': dt_from,
        'dtt': dt_to,
        'min_stop_duration': '1'
    }).encode('utf-8')
    
    try:
        req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
        with opener.open(req, timeout=10) as resp:
            res = json.loads(resp.read().decode('utf-8'))
        route_pts = res.get('data', {}).get('route', [])
    except Exception as e:
        print(f"Error fetching route for Bus {bus}: {e}", flush=True)
        route_pts = []
    
    exact_pt = None
    min_diff = 999999
    idx_closest = -1
    for i, pt in enumerate(route_pts):
        pt_dt = datetime.datetime.strptime(pt[0], '%Y-%m-%d %H:%M:%S')
        diff = abs((pt_dt - dt).total_seconds())
        if diff < min_diff:
            min_diff = diff
            exact_pt = pt
            idx_closest = i
            
    dir_str = "UNKNOWN"
    if route_pts and idx_closest != -1:
        pt_before = route_pts[max(0, idx_closest - 10)]
        pt_after = route_pts[min(len(route_pts) - 1, idx_closest + 10)]
        lat_before = float(pt_before[1])
        lat_after = float(pt_after[1])
        lat_diff = lat_after - lat_before
        angle = exact_pt[4] if exact_pt else 0
        
        # Progression check
        if lat_diff > 0.003:
            dir_str = "NB"
        elif lat_diff < -0.003:
            dir_str = "SB"
        elif 0 <= angle <= 60 or 300 <= angle <= 360:
            dir_str = "NB"
        elif 120 <= angle <= 240:
            dir_str = "SB"
        else:
            dir_str = "NB" if (angle < 90 or angle > 270) else "SB"
            
        cur_lat = float(exact_pt[1])
        cur_lon = float(exact_pt[2])
    else:
        m_c = re.findall(r'[\d\.]+', p['coords'])
        cur_lat = float(m_c[0])
        cur_lon = float(m_c[1])
        # fallback based on dispatch schedule
        sched_r = driver_schedule.get(bus, {}).get('route', '')
        if 'LAOAG-AVENIDA' in sched_r or 'ERA-AVENIDA' in sched_r or 'SOLSONA-AVENIDA' in sched_r:
            dir_str = "SB"
        else:
            dir_str = "NB"
        
    code_no = ""
    if dir_str == "SB":
        code_no = "D1" if cur_lat >= SFDO_LAT else "D2"
    elif dir_str == "NB":
        code_no = "D1" if cur_lat <= SFDO_LAT else "D2"
        
    sched = driver_schedule.get(bus, {})
    driver_name = sched.get(code_no, "")
    dispatch_info = f"{sched.get('route')} ({sched.get('dispatch')})"
    
    res_dict = {
        'bus': bus,
        'route': p['route'],
        'time': p['dt_str'].split()[1],
        'speed': p['speed'],
        'dur': p['dur'],
        'coords': p['coords'],
        'place': p['place'],
        'angle': exact_pt[4] if exact_pt else 'N/A',
        'cur_lat': cur_lat,
        'dir': dir_str,
        'code_no': code_no,
        'driver': driver_name,
        'dispatch': dispatch_info
    }
    results.append(res_dict)
    
    print(f"Bus {bus:5s} | Peak: {p['dt_str']} | Spd: {p['speed']:3d} kph | Ang: {res_dict['angle']}° | Lat: {cur_lat:.4f} | Dir: {dir_str:2s} | Reliever: {code_no:2s} | Driver: '{driver_name}'", flush=True)

# Save results to json
with open(r"C:\Users\USER\Desktop\AIBrain\scripts\mdl_nov18_verified.json", "w") as f:
    json.dump(results, f, indent=2)
print("All verifications saved to mdl_nov18_verified.json", flush=True)
