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

req = urllib.request.Request(
    'https://wtracklite2.vectras-inc.com/func/settings.objects.php',
    data=urllib.parse.urlencode({'cmd': 'object_data_get'}).encode('utf-8'),
    headers={'User-Agent': 'Mozilla/5.0'}
)

with opener.open(req) as resp:
    res = json.loads(resp.read().decode('utf-8'))
    print('Success:', res.get('success'))
    data = res.get('data', {})
    print('Total objects in MDL account:', len(data))
    for imei, obj in sorted(data.items(), key=lambda x: x[1].get('name', '')):
        print(f"  IMEI: {imei} | Name: '{obj.get('name')}' | Active: {obj.get('active')}")
