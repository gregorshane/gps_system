import urllib.request, urllib.parse, http.cookiejar, json

cj = http.cookiejar.CookieJar()
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))

# Try logging in with axcel or axcel_mdl
for user in ['axcel', 'axcel_mdl', 'axcel_fnlt', 'axcel_btci']:
    login_url = 'https://wtracklite2.vectras-inc.com/func/connect.php'
    login_data = urllib.parse.urlencode({
        'cmd': 'login',
        'username': user,
        'password': 'axcelaigemini',
        'mobile': 'false'
    }).encode('utf-8')
    try:
        resp = opener.open(urllib.request.Request(login_url, data=login_data, headers={'User-Agent': 'Mozilla/5.0'}))
        res = resp.read().decode('utf-8')
        print(f"User {user}: login response = {res}")
        if 'true' in res.lower():
            # Get objects
            req_obj = urllib.request.Request('https://wtracklite2.vectras-inc.com/func/settings.objects.php', 
                                            data=urllib.parse.urlencode({'cmd': 'object_data_get'}).encode('utf-8'),
                                            headers={'User-Agent': 'Mozilla/5.0'})
            res_obj = opener.open(req_obj).read().decode('utf-8')
            objs = json.loads(res_obj)
            print(f"User {user}: total objects = {len(objs.get('data', [])) if isinstance(objs.get('data'), list) else len(objs)}")
            # Search for 758 or 2610
            data_list = objs.get('data', []) if isinstance(objs.get('data'), list) else (list(objs.values()) if isinstance(objs, dict) else [])
            for item in data_list:
                if isinstance(item, dict) and any(k in str(item.values()) for k in ['758', '2610']):
                    print(f"   Found match in {user}:", item.get('name'), item.get('imei'))
    except Exception as e:
        print(f"User {user}: error = {e}")
