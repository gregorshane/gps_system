import re

with open(r"C:\Users\USER\Desktop\AIBrain\scripts\check_map_php.py", 'r') as f:
    pass

# Read saved map.php
# Let's save map.php content and search inside it
import urllib.request, urllib.parse, http.cookiejar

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

# Search for history ajax
matches = re.findall(r'(\w+\.php[^\s"\']*)', html)
print('PHP files found:', set(matches))

# Look for embedded objects JSON
obj_matches = re.findall(r'var\s+objects\s*=\s*([^;]+);', html)
print('var objects found:', len(obj_matches))

# Look for history functions
for m in re.finditer(r'function\s+history\w+', html, re.I):
    print('Function:', m.group(0))
