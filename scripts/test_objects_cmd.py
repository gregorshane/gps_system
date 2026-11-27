import urllib.request, urllib.parse, http.cookiejar, re, json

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

# Check func/fn_objects.php or func/objects.php?cmd=load_objects
req = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/objects.php?cmd=load_objects', headers={'User-Agent': 'Mozilla/5.0'})
try:
    with opener.open(req) as resp:
        content = resp.read().decode('utf-8')
        print('objects.php?cmd=load_objects response length:', len(content))
        data = json.loads(content)
        print('Data type:', type(data))
        if isinstance(data, list):
            for item in data[:5]:
                print('Item:', item)
        elif isinstance(data, dict):
            for k, v in list(data.items())[:5]:
                print('Key:', k, 'Val:', v)
except Exception as e:
    print('Error:', e)
