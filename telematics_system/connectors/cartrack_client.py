import base64
import json
import urllib.request
import urllib.parse
import urllib.error
from datetime import datetime, date

class CartrackClient:
    def __init__(self, api_url, username, password):
        self.api_url = api_url.rstrip("/")
        self.username = username
        self.password = password
        auth_bytes = f"{username}:{password}".encode("utf-8")
        self.auth_header = f"Basic {base64.b64encode(auth_bytes).decode('utf-8')}"

    def _get(self, endpoint, params=None):
        qs = ("?" + urllib.parse.urlencode(params)) if params else ""
        url = f"{self.api_url}{endpoint}{qs}"
        req = urllib.request.Request(
            url,
            headers={
                "Authorization": self.auth_header,
                "Accept": "application/json",
                "User-Agent": "AIBrain-Telematics/1.0"
            }
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode("utf-8"))

    def get_vehicles(self):
        """Fetch all vehicles to map vehicle_id to registration and description."""
        vehicles = {}
        page = 1
        while True:
            res = self._get("/vehicles", {"page": page, "limit": 100})
            data = res.get("data", [])
            for v in data:
                v_id = v.get("vehicle_id")
                vehicles[v_id] = {
                    "registration": v.get("registration", ""),
                    "description": v.get("client_vehicle_description") or v.get("registration", "")
                }
            meta = res.get("meta", {})
            if page >= meta.get("last_page", 1):
                break
            page += 1
        return vehicles

    def get_geofence_visits(self, target_date: date):
        """
        Pull all geofence visits for target_date.
        Filters for 'Out of Route - ' geofences in Five Star.
        """
        t_str = target_date.strftime("%Y-%m-%d")
        dt_start = f"{t_str} 00:00:00"
        
        # Paginate through geofence visits
        visits = []
        page = 1
        while True:
            params = {
                "filter[enter_timestamp]": dt_start,
                "page": page,
                "limit": 100
            }
            try:
                res = self._get("/geofences/visits", params)
                data = res.get("data", [])
                visits.extend(data)
                meta = res.get("meta", {})
                if page >= meta.get("last_page", 1) or len(data) == 0:
                    break
                page += 1
            except urllib.error.HTTPError as e:
                break
        return visits
