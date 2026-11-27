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

selects = re.findall(r'<select[^>]*id=["\']([^"\']+)["\'][^>]*>', html)
print('Select elements:', selects)

for s in selects:
    if 'object' in s.lower() or 'history' in s.lower():
        # find the whole select block
        m = re.search(r'<select[^>]*id=["\']' + s + r'["\'][^>]*>(.*?)</select>', html, re.S)
        if m:
            print(f'Select {s} content:', m.group(1)[:500])
