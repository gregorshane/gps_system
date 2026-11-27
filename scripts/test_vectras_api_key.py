import urllib.request
import urllib.parse

api_url = "https://wtracklite2.vectras-inc.com/api/api.php"
keys = {
    "FNLT": "DCEEC6D6D37D3315ECF8311D222701FB",
    "BTCI": "B24D04BA8793DB07C754E7C9991A31F2",
    "MDL": "CA89EB96E14728240528AE3DB4DC7AFE",
    "CISCO": "8BFA0BC1C0F672CB586C6C62D4ABDCD0"
}

for name, key in keys.items():
    for api_type in ["user", "server", ""]:
        params = {"ver": "1.0", "key": key, "cmd": "USER_GET_OBJECTS"}
        if api_type: params["api"] = api_type
        url = f"{api_url}?{urllib.parse.urlencode(params)}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with urllib.request.urlopen(req, timeout=10) as resp:
                txt = resp.read().decode('utf-8')
                print(f"[{name}] api={api_type} -> {txt[:100].strip()}")
        except Exception as e:
            print(f"[{name}] error: {e}")
