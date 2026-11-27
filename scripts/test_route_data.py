import urllib.request, urllib.parse, http.cookiejar, json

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

# Test Bus 103 (IMEI 869731050298009)
# Peak at 2026-11-18 14:19:25
# 2-hour window: 2026-11-18 13:00:00 to 2026-11-18 15:30:00
post_data = urllib.parse.urlencode({
    'cmd': 'route_data_get',
    'imei': '869731050298009',
    'dtf': '2026-11-18 13:00:00',
    'dtt': '2026-11-18 15:30:00',
    'min_stop_duration': '1'
}).encode('utf-8')

req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/history.php', data=post_data, headers={'User-Agent': 'Mozilla/5.0'})
with opener.open(req) as resp:
    res = json.loads(resp.read().decode('utf-8'))
    print('route_data_get success:', res.get('success'))
    if res.get('success'):
        data = res.get('data', {})
        print('Data keys:', list(data.keys()) if isinstance(data, dict) else type(data))
        if 'route' in data:
            print('Total route points:', len(data['route']))
            # print points around 14:19:25
            for pt in data['route'][:10]:
                print('  Point:', pt)
