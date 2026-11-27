import urllib.request, urllib.parse, http.cookiejar, re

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
html = opener.open(urllib.request.Request('https://wtracklite2.vectras-inc.com/map.php', headers={'User-Agent': 'Mozilla/5.0'})).read().decode('utf-8', errors='ignore')

matches = re.findall(r'settingsObjectData\s*=\s*([^;]+);', html)
print('settingsObjectData matches:', len(matches))
if matches:
    print('Match snippet:', matches[0][:500])
else:
    # search for imei in html
    imeis = re.findall(r'\b\d{15}\b', html)
    print('15-digit IMEIs in html:', len(imeis))
    for m in re.finditer(r'var\s+settings[A-Za-z0-9_]*\s*=\s*([^;]+);', html):
        print('Settings var:', m.group(0)[:200])
