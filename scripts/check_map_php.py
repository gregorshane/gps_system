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

req = urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'})
opener.open(req)

req_map = urllib.request.Request('https://wtracklite2.vectras-inc.com/map.php', headers={'User-Agent': 'Mozilla/5.0'})
with opener.open(req_map) as resp:
    html = resp.read().decode('utf-8', errors='ignore')

print('map.php length:', len(html))
scripts = re.findall(r'<script[^>]*src=["\']([^"\']+)["\']', html)
for s in scripts:
    print('Script:', s)

for m in re.finditer(r'func\/[\w\.]+\.php', html):
    print('Endpoint:', m.group(0))
