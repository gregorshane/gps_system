import os, base64, json, urllib.request, urllib.parse, urllib.error

def load_env(env_path=".env"):
    config = {}
    if os.path.exists(env_path):
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    config[k.strip()] = v.strip()
    return config

config = load_env()
api_url = config.get("CARTRACK_API_URL", "https://fleetapi-ph.cartrack.com/rest")
user = config.get("CARTRACK_USERNAME", "")
pwd = config.get("CARTRACK_PASSWORD", "")
auth_b64 = base64.b64encode(f"{user}:{pwd}".encode('utf-8')).decode('utf-8')
headers = {"Authorization": f"Basic {auth_b64}", "Accept": "application/json"}

def probe(url):
    print(f"\nProbing: {url}")
    try:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=15) as resp:
            print(f"Status: {resp.getcode()} OK")
            res = json.loads(resp.read().decode('utf-8'))
            print("Data count:", len(res.get("data", [])))
            if res.get("data"):
                print("First item:", json.dumps(res["data"][0], indent=2)[:400])
            print("Meta:", res.get("meta"))
    except urllib.error.HTTPError as e:
        print(f"HTTP {e.code}: {e.read().decode('utf-8')[:400]}")

# Try direct timestamp
probe(f"{api_url}/geofences/visits?filter[enter_timestamp]=2026-11-19%2012:00:00&limit=5")
# Try geofences masterlist
probe(f"{api_url}/geofences?limit=5")
