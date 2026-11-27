import urllib.request, urllib.parse, http.cookiejar, json

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
login_data = urllib.parse.urlencode({
    'cmd': 'login',
    'username': 'axcel',
    'password': 'axcelaigemini',
    'mobile': 'false'
}).encode('utf-8')

req = urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'})
with opener.open(req) as resp:
    res = resp.read().decode('utf-8')
    print('Login response:', res)

# If success, fetch index.php to see history js scripts
req_idx = urllib.request.Request('https://wtracklite2.vectras-inc.com/index.php', headers={'User-Agent': 'Mozilla/5.0'})
with opener.open(req_idx) as resp:
    html_idx = resp.read().decode('utf-8', errors='ignore')
    print('Index HTML length:', len(html_idx))

# Find history endpoints
import re
for m in re.finditer(r'func\/[\w\.]+\.php', html_idx):
    print('Endpoint:', m.group(0))

for s in re.findall(r'src=["\']([^"\']*history[^"\']*)["\']', html_idx, re.I):
    print('History script:', s)
