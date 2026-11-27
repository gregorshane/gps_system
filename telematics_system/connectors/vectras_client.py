import urllib.request
import urllib.parse
import http.cookiejar
import json
import re
from datetime import datetime, timedelta

class VectrasClient:
    def __init__(self, base_url="https://wtracklite2.vectras-inc.com", api_key=None):
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cj))
        self.logged_in_user = None

    def query_native_api(self, cmd, extra_params=None):
        """Query wtracklite2 api.php using the User API Key."""
        if not self.api_key:
            return None
        params = {
            "api": "user",
            "ver": "1.0",
            "key": self.api_key,
            "cmd": cmd
        }
        if extra_params:
            params.update(extra_params)
        url = f"{self.base_url}/api/api.php?{urllib.parse.urlencode(params)}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                data = resp.read().decode("utf-8")
                return json.loads(data)
        except Exception as e:
            return None

    def login(self, username, password):
        """Session-based login to Vectras WTrackLite."""
        login_url = f"{self.base_url}/func/connect.php"
        login_data = urllib.parse.urlencode({
            "cmd": "login",
            "username": username,
            "password": password,
            "mobile": "false"
        }).encode("utf-8")
        req = urllib.request.Request(
            login_url,
            data=login_data,
            headers={"User-Agent": "Mozilla/5.0"}
        )
        try:
            with self.opener.open(req, timeout=20) as resp:
                text = resp.read().decode("utf-8")
                try:
                    res_json = json.loads(text)
                    if isinstance(res_json, dict) and res_json.get("success") is True:
                        self.logged_in_user = username
                        return True
                except Exception:
                    pass
                if text.strip().lower() == "true" or '"success":true' in text.replace(" ", ""):
                    self.logged_in_user = username
                    return True
                return False
        except Exception:
            return False

    def get_objects(self):
        """Fetch all bus objects with names and IMEIs."""
        # Try native API first
        res = self.query_native_api("USER_GET_OBJECTS")
        if res and isinstance(res, dict) and "data" in res:
            return res.get("data", {})

        # Fallback to session
        url = f"{self.base_url}/func/settings.objects.php"
        data = urllib.parse.urlencode({"cmd": "object_data_get"}).encode("utf-8")
        req = urllib.request.Request(url, data=data, headers={"User-Agent": "Mozilla/5.0"})
        with self.opener.open(req, timeout=20) as resp:
            res = json.loads(resp.read().decode("utf-8"))
            return res.get("data", {})

    def get_route_trajectory(self, imei, dt_center: datetime, window_minutes=30):
        """
        Pull GPS breadcrumb points around dt_center (-window to +window).
        Returns points list with lat, lon, speed, angle, dt.
        """
        dtf = (dt_center - timedelta(minutes=window_minutes)).strftime("%Y-%m-%d %H:%M:%S")
        dtt = (dt_center + timedelta(minutes=window_minutes)).strftime("%Y-%m-%d %H:%M:%S")

        # Session connector
        url = f"{self.base_url}/func/history.php"
        post_data = urllib.parse.urlencode({
            "cmd": "route_data_get",
            "imei": imei,
            "dtf": dtf,
            "dtt": dtt,
            "min_stop_duration": "1"
        }).encode("utf-8")
        req = urllib.request.Request(url, data=post_data, headers={"User-Agent": "Mozilla/5.0"})
        with self.opener.open(req, timeout=25) as resp:
            res = json.loads(resp.read().decode("utf-8"))
            return res.get("data", {}).get("route", [])
