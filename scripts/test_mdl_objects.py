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

req = urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'})
opener.open(req)

# Get user items / devices
req2 = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/fn_common.php?cmd=load_user_data', headers={'User-Agent': 'Mozilla/5.0'})
try:
    with opener.open(req2) as resp:
        data = json.loads(resp.read().decode('utf-8'))
        print('User data keys:', list(data.keys()) if isinstance(data, dict) else type(data))
        if 'objects' in data:
            print('Total objects:', len(data['objects']))
            for obj in list(data['objects'].items())[:5]:
                print('Sample object:', obj)
except Exception as e:
    print('Error loading user data:', e)
