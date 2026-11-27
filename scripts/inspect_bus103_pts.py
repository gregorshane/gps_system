import urllib.request, urllib.parse, http.cookiejar, json

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({'cmd': 'login', 'username': 'axcel_mdl', 'password': 'axcelaigemini', 'mobile': 'false'}).encode('utf-8')
opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}))

post_data = urllib.parse.urlencode({
    'cmd': 'route_data_get',
    'imei': '869731050298009',
    'dtf': '2026-11-18 14:10:00',
    'dtt': '2026-11-18 14:30:00',
    'min_stop_duration': '1'
}).encode('utf-8')

req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
resp = opener.open(req)
res = json.loads(resp.read().decode('utf-8'))
pts = res.get('data', {}).get('route', [])
print(f"Total points: {len(pts)}")
for p in pts:
    if '14:18' in p[0] or '14:19' in p[0] or '14:20' in p[0]:
        print(f"Time: {p[0]} | Lat: {p[1]} | Lon: {p[2]} | Heading: {p[4]}° | Speed: {p[5]} kph")
