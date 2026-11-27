import os
import time
import json
import urllib.request
import urllib.parse
import http.cookiejar
from datetime import date, timedelta
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()

class VectrasDownloader:
    """
    Automated Vectras WTrackLite Portal Report Downloader & RPA Engine.
    Strictly follows Read-Only / Export-Only SOP:
    - Never mutates or deletes templates or accounts.
    - Only generates and downloads reports.
    """
    def __init__(self, base_url="https://wtracklite2.vectras-inc.com"):
        self.base_url = base_url.rstrip("/")
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cj))

    def login(self, username, password) -> bool:
        login_url = f"{self.base_url}/func/connect.php"
        login_data = urllib.parse.urlencode({
            "cmd": "login",
            "username": username,
            "password": password,
            "mobile": "false"
        }).encode("utf-8")
        req = urllib.request.Request(login_url, data=login_data, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with self.opener.open(req, timeout=20) as resp:
                text = resp.read().decode("utf-8")
                try:
                    res_json = json.loads(text)
                    if isinstance(res_json, dict) and res_json.get("success") is True:
                        return True
                except Exception:
                    pass
                return '"success":true' in text.replace(" ", "").lower()
        except Exception:
            return False

    def get_generated_reports(self, limit=20) -> list:
        url = f"{self.base_url}/func/reports.php?cmd=generated_list_get&rows={limit}&page=1&sidx=dt_report&sord=desc"
        req = urllib.request.Request(url, headers={
            "User-Agent": "Mozilla/5.0",
            "X-Requested-With": "XMLHttpRequest"
        })
        try:
            with self.opener.open(req, timeout=20) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return data.get("rows", [])
        except Exception:
            return []

    def download_report(self, report_id: int, save_path: Path) -> bool:
        down_url = f"{self.base_url}/func/reports.php?cmd=generated_download&id={report_id}"
        req = urllib.request.Request(down_url, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with self.opener.open(req, timeout=30) as resp:
                content = resp.read()
                save_path.parent.mkdir(parents=True, exist_ok=True)
                with open(save_path, "wb") as f:
                    f.write(content)
                return True
        except Exception:
            return False

    def download_latest_oor_report(self, username, password, save_dir: Path, target_date_str: str) -> tuple[bool, str]:
        """
        Logs in, finds the latest generated Out of Route report, and saves it.
        """
        if not self.login(username, password):
            return False, f"Login failed for {username}."

        rows = self.get_generated_reports(limit=25)
        for r in rows:
            cell = r.get("cell", [])
            rep_name = cell[1] if len(cell) > 1 else ""
            if "out of route" in rep_name.lower():
                r_id = r.get("id")
                out_name = f"OFR - {target_date_str} Vec.xls"
                out_path = save_dir / out_name
                ok = self.download_report(r_id, out_path)
                if ok:
                    return True, str(out_path)
                else:
                    return False, f"Failed to download report ID {r_id}."
        return False, "No generated Out of Route report found in portal queue."
