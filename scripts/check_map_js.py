import urllib.request, re

req = urllib.request.Request('https://wtracklite2.vectras-inc.com/js/map.js', headers={'User-Agent': 'Mozilla/5.0'})
with urllib.request.urlopen(req) as resp:
    js = resp.read().decode('utf-8', errors='ignore')

print('map.js length:', len(js))
# find all .php calls
endpoints = set(re.findall(r'[\w\/\.]+\.php', js))
for ep in sorted(endpoints):
    print('Endpoint:', ep)
