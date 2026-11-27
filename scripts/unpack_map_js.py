import urllib.request, re

req = urllib.request.Request('https://wtracklite2.vectras-inc.com/js/map.js', headers={'User-Agent': 'Mozilla/5.0'})
with urllib.request.urlopen(req) as resp:
    js_text = resp.read().decode('utf-8', errors='ignore')

match = re.search(r"\}\('(.*)',(\d+),(\d+),'(.*?)'\.split\('\|'\)", js_text)
if match:
    p, a, c, k = match.groups()
    a, c = int(a), int(c)
    k = k.split('|')
    def baseN(num, b):
        return ((num == 0) and "0") or (baseN(num // b, b).lstrip("0") + "0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"[num % b])
    d = {baseN(i, a): (k[i] if i < len(k) and k[i] else baseN(i, a)) for i in range(c)}
    decoded = re.sub(r'\b\w+\b', lambda m: d.get(m.group(0), m.group(0)), p)
    
    endpoints = set(re.findall(r'[\w\/\.]+\.php', decoded))
    print('Endpoints in unpacked map.js:')
    for ep in sorted(endpoints):
        print(' ', ep)
    
    # Search for history load function
    for m in re.finditer(r'function\s+historyLoad[^\)]*\)[^\{]*\{[^\}]{1,300}', decoded):
        print('\nHistoryLoad snippet:', m.group(0))
