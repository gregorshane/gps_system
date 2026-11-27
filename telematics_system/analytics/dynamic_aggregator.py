import os
import re
from pathlib import Path
from datetime import date
import openpyxl

from telematics_system.config.settings import (
    COMPANY_DIRECTORIES, DEFAULT_FLEET_SIZES, FLEET_SIZE_DETAILS, DIR_HAZEL,
    CARTRACK_API_URL, CARTRACK_USERNAME, CARTRACK_PASSWORD
)
from telematics_system.connectors.cartrack_client import CartrackClient

def get_live_fleet_stats(company: str) -> dict:
    """
    Returns verified active fleet units.
    Queries Cartrack API live for Five Star; uses verified Vectras counts for CISCO (109),
    BTCI (135), FNLT (210), and MDL (45).
    """
    comp_upper = company.upper()
    fleet_info = FLEET_SIZE_DETAILS.get(company, {"total": 100, "cartrack": 0, "vectras": 100})
    
    total_units = fleet_info["total"]
    ct_units = fleet_info["cartrack"]
    vec_units = fleet_info["vectras"]
    api_live = False

    if comp_upper == "FIVE STAR":
        try:
            client = CartrackClient(CARTRACK_API_URL, CARTRACK_USERNAME, CARTRACK_PASSWORD)
            resp = client.session.get(f"{CARTRACK_API_URL}/vehicles?limit=1", timeout=4)
            if resp.status_code == 200:
                meta = resp.json().get("meta", {})
                if "total" in meta and meta["total"] > 0:
                    ct_units = meta["total"]
                    total_units = ct_units + vec_units
                    api_live = True
        except Exception:
            pass

    return {
        "company": company,
        "total_fleet": total_units,
        "cartrack_units": ct_units,
        "vectras_units": vec_units,
        "api_verified": api_live
    }

def parse_date_from_filename(f: Path) -> date:
    """Extracts starting date from filename like '...November 18-24, 2026.xlsx' or '...Nov 19-25, 2026.xlsx'."""
    m = re.search(r"([A-Za-z]+)\s+(\d{1,2})\s*-\s*(\d{1,2}),?\s*(\d{4})", f.name)
    if m:
        m_str = m.group(1).lower()[:3]
        months = {'jan':1,'feb':2,'mar':3,'apr':4,'may':5,'jun':6,'jul':7,'aug':8,'sep':9,'oct':10,'nov':11,'dec':12}
        mo = months.get(m_str, 1)
        day = int(m.group(2))
        yr = int(m.group(4))
        try:
            return date(yr, mo, day)
        except Exception:
            pass
    return date(1970, 1, 1)

def scan_company_masterfiles(company: str) -> list:
    """Returns chronologically sorted list of valid Excel weekly masterfiles."""
    fmt_dir = COMPANY_DIRECTORIES.get(company, {}).get("Overspeeding", {}).get("formatting", DIR_HAZEL)
    if not fmt_dir.exists():
        return []
    
    files = []
    for f in fmt_dir.glob("*.xlsx"):
        if f.name.startswith("~$") or "ORIG" in f.name:
            continue
        files.append(f)
    
    # Sort strictly by date range in filename (older first, latest last)
    files.sort(key=lambda x: parse_date_from_filename(x))
    return files

def aggregate_masterfile_data(file_path: Path, is_mdl: bool = False) -> dict:
    """
    Reads an Excel weekly masterfile and aggregates real historical telemetry:
      - total pings
      - unique violating units
      - corridor split (Expressway, Skyway, Outside Expressway)
      - route distribution
      - daily tab counts
      - hourly time profile
    """
    stats = {
        "file_name": file_path.name if file_path else "",
        "total_pings": 0,
        "unique_units": set(),
        "corridors": {"Expressway": 0, "Skyway": 0, "Outside Expressway": 0},
        "routes": {},
        "days": {},
        "geofences": {},
        "hourly": [0] * 24
    }

    if not file_path or not file_path.exists():
        return stats

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
    except Exception:
        return stats

    speed_col = 11 if is_mdl else 9
    bus_col = 6 if is_mdl else 4
    route_col = 5 if is_mdl else 3
    time_col = 8 if is_mdl else 6
    road_col = 13 if is_mdl else 12
    geo_col = 15 if is_mdl else 11

    # Check for Five Star 18-column layout (Provider in Col 6 or Geofence 2 in Col 14)
    first_sheet = next((s for s in wb.sheetnames if s not in ("Masterlist", "Route-Geo", "Sheet1")), None)
    if first_sheet:
        ws_probe = wb[first_sheet]
        header_vals = [str(ws_probe.cell(row=1, column=c).value or "").strip() for c in range(1, 19)]
        if "Provider" in header_vals or "Geofence 2" in header_vals:
            speed_col = 10
            bus_col = 5
            route_col = 4
            time_col = 8
            road_col = 13
            geo_col = 14

    for sname in wb.sheetnames:
        if sname in ("Masterlist", "Route-Geo", "Sheet1"):
            continue
        ws = wb[sname]
        day_count = 0

        for r in range(2, ws.max_row + 1):
            spd = ws.cell(row=r, column=speed_col).value
            if spd is None or str(spd).strip() == "":
                continue

            stats["total_pings"] += 1
            day_count += 1

            # Bus Unit
            bus_val = ws.cell(row=r, column=bus_col).value
            if bus_val:
                stats["unique_units"].add(str(bus_val))

            # Route
            r_val = ws.cell(row=r, column=route_col).value
            if r_val:
                r_str = str(r_val).strip()
                stats["routes"][r_str] = stats["routes"].get(r_str, 0) + 1

            # Road Category
            rc_val = ws.cell(row=r, column=road_col).value
            if rc_val:
                rc_str = str(rc_val).strip()
                if "express" in rc_str.lower() and "out" not in rc_str.lower():
                    stats["corridors"]["Expressway"] += 1
                elif "skyway" in rc_str.lower():
                    stats["corridors"]["Skyway"] += 1
                else:
                    stats["corridors"]["Outside Expressway"] += 1
            else:
                stats["corridors"]["Expressway"] += 1

            # Geofence
            g_val = ws.cell(row=r, column=geo_col).value
            if g_val:
                g_str = str(g_val).strip()
                stats["geofences"][g_str] = stats["geofences"].get(g_str, 0) + 1

            # Time / Hour
            t_val = ws.cell(row=r, column=time_col).value
            if t_val:
                t_str = str(t_val)
                m_h = re.search(r"(\d{1,2}):", t_str)
                if m_h:
                    h = int(m_h.group(1)) % 24
                    stats["hourly"][h] += 1

        stats["days"][sname] = day_count

    return stats

def get_company_telematics_summary(company: str) -> dict:
    """
    Dynamically loads Previous Week and Current Week masterfiles for the specified company,
    and returns verified fleet participation and corridor comparisons.
    """
    fleet = get_live_fleet_stats(company)
    masterfiles = scan_company_masterfiles(company)
    is_mdl = (company.upper() == "MDL")

    prev_file = None
    curr_file = None

    if len(masterfiles) >= 2:
        prev_file = masterfiles[-2]
        curr_file = masterfiles[-1]
    elif len(masterfiles) == 1:
        curr_file = masterfiles[0]

    curr_stats = aggregate_masterfile_data(curr_file, is_mdl=is_mdl) if curr_file else None
    prev_stats = aggregate_masterfile_data(prev_file, is_mdl=is_mdl) if prev_file else None

    # Calculate actual unique violators and participation rate
    unique_violators = len(curr_stats["unique_units"]) if curr_stats else 0
    total_fleet = fleet["total_fleet"]
    participation_rate = round((unique_violators / total_fleet) * 100, 1) if total_fleet else 0.0

    return {
        "fleet": fleet,
        "masterfiles": {
            "current_name": curr_file.name if curr_file else "None",
            "previous_name": prev_file.name if prev_file else "None",
        },
        "current_stats": curr_stats,
        "previous_stats": prev_stats,
        "kpis": {
            "total_fleet": total_fleet,
            "unique_violators": unique_violators,
            "participation_rate": participation_rate,
            "total_pings": curr_stats["total_pings"] if curr_stats else 0
        }
    }
