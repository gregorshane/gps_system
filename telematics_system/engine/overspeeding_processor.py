import re
import datetime
from collections import defaultdict
from telematics_system.engine.geofence_mapper import map_geofence_and_classification
from telematics_system.engine.direction_engine import determine_direction_by_origin, resolve_telematics_direction
from telematics_system.engine.mdl_driver_engine import evaluate_mdl_driver_code, load_mdl_drivers_lookup
from telematics_system.config.settings import DRIVERS_MASTER_FILE

def get_speed_bracket(spd: int) -> str:
    if spd <= 90:
        return "81 kph - 90 kph"
    elif spd <= 100:
        return "91 kph - 100 kph"
    elif spd <= 110:
        return "101 kph - 110 kph"
    elif spd <= 120:
        return "111 kph - 120 kph"
    else:
        return "121 kph and above"

def map_fs_line_route(route_text: str, bus_no: str) -> tuple:
    r_clean = str(route_text or "").strip()
    r_lower = r_clean.lower()
    for l_cand in ["cagayan", "dagupan", "nueva ecija", "tarlac", "western"]:
        if r_lower.startswith(l_cand):
            line_title = l_cand.title()
            route_part = r_clean[len(l_cand):].strip()
            return line_title, route_part if route_part else line_title

    if any(k in r_lower for k in ["tuguegarao", "maddela", "santiago", "cauayan", "solano", "piat", "ilagan", "roxas"]):
        return "Cagayan", r_clean if r_clean else "Tuguegarao"
    if any(k in r_lower for k in ["bolinao", "alaminos", "agno", "lingayen", "urbiztondo"]):
        return "Western", r_clean if r_clean else "Bolinao"
    if any(k in r_lower for k in ["cabanatuan", "san jose", "guimba", "munoz", "muñoz", "gapan", "zaragoza", "palayan", "dingalan", "baler"]):
        return "Nueva Ecija", r_clean if r_clean else "Cabanatuan"
    if any(k in r_lower for k in ["tarlac", "camiling", "gerona", "capas", "paniqui"]):
        return "Tarlac", r_clean if r_clean else "Tarlac"
    if any(k in r_lower for k in ["dagupan", "san carlos", "urdaneta", "tayug", "manaoag", "binalonan", "pozorrubio"]):
        return "Dagupan", r_clean if r_clean else "Dagupan"

    return "Dagupan", r_clean if r_clean else "Dagupan"

def parse_duration_to_seconds(dur_str: str) -> int:
    s = str(dur_str).strip()
    secs = 0
    m_h = re.search(r'(\d+)\s*h', s)
    m_m = re.search(r'(\d+)\s*min', s)
    m_s = re.search(r'(\d+)\s*s', s)
    if m_h: secs += int(m_h.group(1)) * 3600
    if m_m: secs += int(m_m.group(1)) * 60
    if m_s: secs += int(m_s.group(1))
    if not (m_h or m_m or m_s) and ":" in s:
        parts = s.split(":")
        if len(parts) == 3:
            secs = int(parts[0]) * 3600 + int(parts[1]) * 60 + int(parts[2])
        elif len(parts) == 2:
            secs = int(parts[0]) * 60 + int(parts[1])
    return secs

def format_seconds_to_duration(secs: int) -> str:
    h = secs // 3600
    m = (secs % 3600) // 60
    s = secs % 60
    return f"{h}:{m:02d}:{s:02d}"

def process_overspeeding_records(raw_records: list, fleet: str, target_date_str: str) -> dict:
    """
    Applies SOP rules for CISCO, FNLT, BTCI, and MDL.
    Returns:
      - 'records': cleaned and sorted records ready for Excel
      - 'summary': metrics for the dashboard
    """
    fleet_upper = fleet.upper()
    drivers_map = load_mdl_drivers_lookup(str(DRIVERS_MASTER_FILE)) if fleet_upper == "MDL" else {}
    
    cleaned_rows = []
    purged_duration_count = 0
    purged_expressway_count = 0
    
    for r in raw_records:
        spd = int(r.get("speed", 0))
        dur_secs = parse_duration_to_seconds(r.get("duration", "0s"))
        place = r.get("place", "")
        geo, road_cat = map_geofence_and_classification(place, fleet=fleet_upper)
        
        # 1. Fleet-Specific Qualification & Duration Filters
        if fleet_upper in ("FIVE STAR", "FS"):
            # Authority: System_Dev_Bug_Report_FS_Overspeeding_Nov24_QA-v1 & System_Dev_Addendum_FS_Overspeeding_SameDay_Append-v1
            # - Expressway: >= 81 kph & >= 30 sec
            # - Skyway: >= 61 kph & >= 30 sec
            # - Outside Expressway: >= 81 kph & > 1 min (> 60 sec)
            if road_cat == "Expressway":
                if spd < 81 or dur_secs < 30:
                    purged_duration_count += 1
                    continue
            elif road_cat == "Skyway":
                if spd < 61 or dur_secs < 30:
                    purged_duration_count += 1
                    continue
            else:  # Outside Expressway
                if spd < 81 or dur_secs <= 60:
                    purged_duration_count += 1
                    continue
        elif fleet_upper == "CISCO":
            if dur_secs <= 60:
                purged_duration_count += 1
                continue
            if road_cat == "Expressway" and spd <= 90:
                purged_expressway_count += 1
                continue
        elif fleet_upper in ("BTCI", "FNLT", "MDL"):
            # Authority: SOP FNLT, BTCI, & MDL (Complete Guides 11192026 & v2):
            # - NO baseline duration filtering (Duration is strictly a tiebreaker for peak speed).
            # - Purge Expressway rows where Speed <= 90 kph. Retain all Outside Expressway rows.
            if road_cat == "Expressway" and spd <= 90:
                purged_expressway_count += 1
                continue
            
        r_copy = dict(r)
        r_copy["speed"] = spd
        r_copy["duration_secs"] = dur_secs
        r_copy["duration_str"] = format_seconds_to_duration(dur_secs)
        r_copy["geofence"] = geo
        r_copy["road_cat"] = road_cat
        r_copy["is_peak"] = False
        r_copy["way"] = ""
        r_copy["code_no"] = ""
        r_copy["driver_name"] = drivers_map.get(str(r.get("bus_no")), "") if fleet_upper == "MDL" else ""

        # Five Star Specific Fields
        if fleet_upper in ("FIVE STAR", "FS"):
            line, route = map_fs_line_route(r.get("route", ""), str(r.get("bus_no", "")))
            r_copy["line"] = line
            r_copy["route"] = route
            r_copy["avg_speed"] = get_speed_bracket(spd)
            r_copy["provider"] = r.get("provider", "Vectras")
            
            d_val = r.get("date", target_date_str)
            try:
                d_obj = datetime.datetime.strptime(str(d_val), "%Y-%m-%d").date()
                r_copy["date_formatted"] = d_obj.strftime("%d-%b-%y")
                r_copy["days"] = d_obj.strftime("%a")
            except Exception:
                r_copy["date_formatted"] = str(d_val)
                r_copy["days"] = "Mon"
                
            t_val = str(r.get("time", ""))
            try:
                t_obj = datetime.datetime.strptime(t_val, "%H:%M:%S").time()
                r_copy["time_formatted"] = t_obj.strftime("%I:%M:%S %p").lstrip("0")
                r_copy["event_time"] = t_obj.strftime("%p")
            except Exception:
                r_copy["time_formatted"] = t_val
                r_copy["event_time"] = "AM"

        cleaned_rows.append(r_copy)

    # Map all raw pings by bus to retain full day's trajectory context for direction resolution
    all_pings_by_bus = defaultdict(list)
    for r in raw_records:
        b_key = str(r.get("bus_no", "")).strip()
        if b_key:
            all_pings_by_bus[b_key].append(r)

    # For Five Star, populate Column P (NB/SB) for EVERY surviving row per SOP
    if fleet_upper in ("FIVE STAR", "FS"):
        for r_row in cleaned_rows:
            b_str = str(r_row.get("bus_no", "")).strip()
            bus_pings = all_pings_by_bus.get(b_str, [r_row])
            r_row["way"] = resolve_telematics_direction(
                bus_no=b_str,
                peak_time=str(r_row.get("time", "")),
                bus_events=bus_pings,
                route=str(r_row.get("route", "")),
                fleet=fleet_upper,
                peak_coords=str(r_row.get("coords", ""))
            )

    # 3. Peak Speed Highlighting & Tiebreaking
    by_bus = defaultdict(list)
    for row in cleaned_rows:
        by_bus[row["bus_no"]].append(row)

    peak_count = 0
    for bus_no, bus_rows in by_bus.items():
        bus_str = str(bus_no).strip()
        bus_all_pings = all_pings_by_bus.get(bus_str, bus_rows)

        if fleet_upper in ("CISCO", "FIVE STAR", "FS"):
            # CISCO & Five Star: Dual Category (Expressway peak and Outside Expressway peak)
            for cat in ["Expressway", "Outside Expressway"]:
                cat_rows = [x for x in bus_rows if x["road_cat"] == cat]
                if cat_rows:
                    cat_rows.sort(key=lambda x: (x["speed"], x["duration_secs"]), reverse=True)
                    winning_row = cat_rows[0]
                    winning_row["is_peak"] = True
                    peak_count += 1
                    if fleet_upper == "CISCO":
                        winning_row["way"] = resolve_telematics_direction(
                            bus_no=bus_str,
                            peak_time=str(winning_row.get("time", "")),
                            bus_events=bus_all_pings,
                            route=str(winning_row.get("route", "")),
                            fleet=fleet_upper,
                            peak_coords=str(winning_row.get("coords", ""))
                        )
        else:
            # FNLT, BTCI, MDL: Single Peak across all valid rows
            bus_rows.sort(key=lambda x: (x["speed"], x["duration_secs"]), reverse=True)
            winning_row = bus_rows[0]
            winning_row["is_peak"] = True
            peak_count += 1
            
            # Dynamic trajectory direction resolution (resolves NB vs SB accurately)
            lat = winning_row.get("lat")
            way = resolve_telematics_direction(
                bus_no=bus_str,
                peak_time=str(winning_row.get("time", "")),
                bus_events=bus_all_pings,
                route=str(winning_row.get("route", "")),
                fleet=fleet_upper,
                peak_coords=str(winning_row.get("coords", ""))
            )
            winning_row["way"] = way
            
            # MDL D1/D2
            if fleet_upper == "MDL":
                winning_row["code_no"] = evaluate_mdl_driver_code(lat, way)

    # 4. Mandatory Sorting
    def safe_bus_key(b_val):
        m = re.search(r'(\d+)', str(b_val))
        return (int(m.group(1)) if m else 999999, str(b_val))

    if fleet_upper in ("FIVE STAR", "FS"):
        # Primary: Line A-Z -> Route A-Z -> Bus No. Asc -> Time Chronological
        cleaned_rows.sort(key=lambda x: (
            str(x.get("line", "")).lower(),
            str(x.get("route", "")).lower(),
            safe_bus_key(x.get("bus_no", 0)),
            str(x.get("time", ""))
        ))
    elif fleet_upper == "CISCO":
        # Route A-Z -> Bus No. Asc -> Time Chronological
        cleaned_rows.sort(key=lambda x: (x.get("route", "").lower(), safe_bus_key(x.get("bus_no", 0)), str(x.get("time", ""))))
    else:
        # Bus No. Asc -> Time Chronological
        cleaned_rows.sort(key=lambda x: (safe_bus_key(x.get("bus_no", 0)), str(x.get("time", ""))))

    # 5. Re-index Column A (#)
    for idx, row in enumerate(cleaned_rows, 1):
        row["index"] = idx

    return {
        "records": cleaned_rows,
        "summary": {
            "total_raw": len(raw_records),
            "retained": len(cleaned_rows),
            "purged_duration": purged_duration_count,
            "purged_expressway": purged_expressway_count,
            "peak_highlights": peak_count,
            "bus_units_count": len(by_bus)
        }
    }
