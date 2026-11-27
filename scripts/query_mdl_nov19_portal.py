import urllib.request, urllib.parse, http.cookiejar, json
import datetime

# Target buses and peak timestamps
peaks = {
    '103': {'time': '09:02:04', 'dt': '2026-11-19 09:02:04', 'lat': 15.3825, 'lon': 120.6599, 'spd': 96, 'place': 'SCTEX-T Maligaya'},
    '104': {'time': '20:33:51', 'dt': '2026-11-19 20:33:51', 'lat': 15.6185, 'lon': 120.6307, 'spd': 93, 'place': 'TPLEX-T Singat Pura'},
    '107': {'time': '02:31:04', 'dt': '2026-11-19 02:31:04', 'lat': 17.9621, 'lon': 120.4801, 'spd': 97, 'place': 'MNR-IN Gulpeng Pinili'},
    '108': {'time': '00:21:42', 'dt': '2026-11-19 00:21:42', 'lat': 17.4963, 'lon': 120.4385, 'spd': 115, 'place': 'MAH-IS Mabilbila Sur'},
    '112': {'time': '23:44:18', 'dt': '2026-11-19 23:44:18', 'lat': 16.0209, 'lon': 120.5804, 'spd': 93, 'place': 'MAH-P Binalonan'},
    '2303': {'time': '00:26:38', 'dt': '2026-11-19 00:26:38', 'lat': 16.1021, 'lon': 120.5361, 'spd': 93, 'place': 'TPLEX-P Botigue Laoac'},
    '2304': {'time': '00:53:03', 'dt': '2026-11-19 00:53:03', 'lat': 15.7608, 'lon': 120.6363, 'spd': 94, 'place': 'TPLEX-NE Loob Cuyapo'},
    '2306': {'time': '00:24:18', 'dt': '2026-11-19 00:24:18', 'lat': 16.9005, 'lon': 120.4512, 'spd': 93, 'place': 'MAH-LU Sudipen'},
    '2307': {'time': '23:41:18', 'dt': '2026-11-19 23:41:18', 'lat': 18.0287, 'lon': 120.5409, 'spd': 92, 'place': 'MNR-IN Pias Norte'},
    '2309': {'time': '01:26:21', 'dt': '2026-11-19 01:26:21', 'lat': 16.1450, 'lon': 120.5236, 'spd': 92, 'place': 'MAH-P Batakil Pozorrubio'}
}

imeis = {
    '103': '869731050298009',
    '104': '869731050310010',
    '107': '869731050060573',
    '108': '869671077911129',
    '112': '869731050273366',
    '2303': '869731050318237',
    '2304': '869731050003524',
    '2306': '869731050048115',
    '2307': '869731050103621',
    '2309': '869731050017938'
}

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({
    'cmd': 'login',
    'username': 'axcel_mdl',
    'password': 'axcelaigemini',
    'mobile': 'false'
}).encode('utf-8')

opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}))
print('Logged in successfully to axcel_mdl.')

# Checkpoint coordinates
# Bataan Transit, SFDO La Union: 16.627353 °, 120.317670 °
SFDO_LAT = 16.627353
SFDO_LON = 120.317670

results = {}

for bus, pk in sorted(peaks.items(), key=lambda x: int(x[0])):
    imei = imeis[bus]
    dt_obj = datetime.datetime.strptime(pk['dt'], '%Y-%m-%d %H:%M:%S')
    dtf = (dt_obj - datetime.timedelta(minutes=30)).strftime('%Y-%m-%d %H:%M:%S')
    dtt = (dt_obj + datetime.timedelta(minutes=30)).strftime('%Y-%m-%d %H:%M:%S')

    post_data = urllib.parse.urlencode({
        'cmd': 'route_data_get',
        'imei': imei,
        'dtf': dtf,
        'dtt': dtt,
        'min_stop_duration': '1'
    }).encode('utf-8')
    req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
    res = json.loads(opener.open(req).read().decode('utf-8'))
    pts = res.get('data', {}).get('route', [])
    print(f"\n==================== BUS {bus} ({pk['place']}) ====================")
    print(f"Peak: {pk['dt']} | Lat:{pk['lat']}, Lon:{pk['lon']} | Speed:{pk['spd']} kph")
    print(f"Total telemetry route points in window: {len(pts)}")
    if pts:
        # Find closest point to peak time
        closest_pt = min(pts, key=lambda p: abs((datetime.datetime.strptime(p[0], '%Y-%m-%d %H:%M:%S') - dt_obj).total_seconds()))
        print(f"Closest point: {closest_pt[0]} | Lat:{closest_pt[1]}, Lon:{closest_pt[2]} | Speed:{closest_pt[5]} | Angle:{closest_pt[4]}")
        # Print first, peak, and last
        first_pt = pts[0]
        last_pt = pts[-1]
        print(f"  First pt: {first_pt[0]} | Lat:{first_pt[1]}, Lon:{first_pt[2]} | Angle:{first_pt[4]}")
        print(f"  Peak  pt: {closest_pt[0]} | Lat:{closest_pt[1]}, Lon:{closest_pt[2]} | Angle:{closest_pt[4]}")
        print(f"  Last  pt: {last_pt[0]} | Lat:{last_pt[1]}, Lon:{last_pt[2]} | Angle:{last_pt[4]}")

        # Macro direction: compare first and last lat
        d_lat = float(last_pt[1]) - float(first_pt[1])
        macro_dir = "NB" if d_lat > 0 else "SB"
        print(f"  --> Macro Direction: {macro_dir} (d_lat={d_lat:+.5f})")

        # Determine D1 vs D2
        # Checkpoint: 16.627353 N
        peak_lat = float(closest_pt[1])
        if macro_dir == "SB":
            # Coming from Ilocos heading South to Manila
            # North of checkpoint (lat > 16.627) => Before SFDO => D1
            # South of checkpoint (lat < 16.627) => After SFDO => D2
            driver_code = "D1" if peak_lat > SFDO_LAT else "D2"
        else:
            # NB: Coming from Manila heading North to Ilocos
            # South of checkpoint (lat < 16.627) => Before SFDO => D1
            # North of checkpoint (lat > 16.627) => After SFDO => D2
            driver_code = "D1" if peak_lat < SFDO_LAT else "D2"

        print(f"  --> Driver Code: {driver_code} (Peak Lat: {peak_lat:.4f} vs SFDO: {SFDO_LAT:.4f})")
        results[bus] = {
            'macro_dir': macro_dir,
            'driver_code': driver_code,
            'angle': closest_pt[4],
            'peak_lat': peak_lat,
            'peak_lon': float(closest_pt[2])
        }
    else:
        print("  NO ROUTE POINTS RETURNED!")

with open('scripts/mdl_nov19_trajectories.json', 'w') as f:
    json.dump(results, f, indent=2)
print("\nSaved trajectory analysis to scripts/mdl_nov19_trajectories.json")
