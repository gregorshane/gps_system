import urllib.request, urllib.parse, http.cookiejar, json

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({
    'cmd': 'login',
    'username': 'axcel_btci',
    'password': 'axcelaigemini',
    'mobile': 'false'
}).encode('utf-8')

opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}))
print('Logged in successfully.')

req_obj = urllib.request.Request(
    'https://wtracklite2.vectras-inc.com/func/settings.objects.php',
    data=urllib.parse.urlencode({'cmd': 'object_data_get'}).encode('utf-8'),
    headers={'User-Agent': 'Mozilla/5.0'}
)
with opener.open(req_obj, timeout=15) as resp:
    objects_data = json.loads(resp.read().decode('utf-8')).get('data', {})

print(f"Loaded {len(objects_data)} objects.")

targets = {}
for imei, obj in objects_data.items():
    name = obj.get('name', '')
    for b in ['758', '2610']:
        if b in name:
            print(f"Match for {b}: name='{name}', imei='{imei}'")
            targets[b] = (imei, name)

windows = {
    '758': ('2026-11-19 19:30:00', '2026-11-19 21:30:00'),
    '2610': ('2026-11-19 07:30:00', '2026-11-19 09:30:00')
}

for b, (imei, name) in targets.items():
    dtf, dtt = windows[b]
    post_data = urllib.parse.urlencode({
        'cmd': 'route_data_get',
        'imei': imei,
        'dtf': dtf,
        'dtt': dtt,
        'min_stop_duration': '1'
    }).encode('utf-8')
    req_route = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
    res = json.loads(opener.open(req_route).read().decode('utf-8'))
    print(f"\n--- Bus {b} ({name}) route data ---")
    if res.get('success'):
        pts = res.get('data', {}).get('route', [])
        print(f"Found {len(pts)} route points:")
        for pt in pts:
            # pt is a list: [dt, lat, lng, alt, angle, speed, ...]
            print(f"  {pt[0]} | Lat: {pt[1]}, Lon: {pt[2]} | Speed: {pt[5]} kph | Angle: {pt[4]}")
    else:
        print("route_data_get error:", res)
