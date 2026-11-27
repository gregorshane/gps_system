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

m = re.search(r'<select[^>]*id=["\']side_panel_history_object_list["\'][^>]*>(.*?)</select>', html, re.S)
if m:
    print('Found side_panel_history_object_list:')
    print(m.group(1))
else:
    print('Not found directly in HTML, checking JS population...')
    # search where side_panel_history_object_list is referenced
    for m2 in re.finditer(r'side_panel_history_object_list[^\;]+;', html):
        print('JS ref:', m2.group(0))
