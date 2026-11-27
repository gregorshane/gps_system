"""
Five Star Daily Idle Report Processing Engine (v2 - November 27, 2026 SOP Standard)
Personas: Axcel (cleaning & threshold filtering) and Kian (automated generation & ingestion).

12-Column Output Schema:
Col A: #               (Sequential counter 1, 2, 3...)
Col B: Remarks         ("Idle" fixed value)
Col C: Line            (Cagayan, Pangasinan/Dagupan, Nueva Ecija, Tarlac, Western)
Col D: Route           (Tuguegarao, Maddela, Bolinao, Cabanatuan, Tarlac, etc.)
Col E: Bus No.         (Numeric bus body number)
Col F: GPS Provider    ("Cartrack" or "Vectras")
Col G: Date            (Start Date MM/DD/YYYY)
Col H: Time            (Start Time HH:MM:SS)
Col I: Place           (Street/municipality address)
Col J: Geofence        (System geofence name)
Col K: Duration        ([h]:mm:ss formatted)
Col L: Geofence 2      (Terminal, Garage, Holding Area, Shop)

Allowed Duration Exemption Thresholds (Purge if <=):
- Avenida Terminal: 90m (01:30:00)
- Caloocan Terminal: 90m (01:30:00)
- Cabanatuan Terminal: 60m (01:00:00)
- Cubao Terminal: Cagayan = 90m (01:30:00); Others = 60m (01:00:00)
- Pasay Terminal: Cagayan = 90m (01:30:00); Others = 60m (01:00:00)
- Dagupan, Tarlac, Maddela, Piat, Santiago, Tuguegarao, Agno, Alaminos, Anda, Bolinao,
  San Antonio, San Carlos, Tayug Terminals: 60m (01:00:00)
- Cubao Holding Area: 30m (00:30:00)
- Cabanatuan Holding Area: 30m (00:30:00)
- All Garage locations: 30m (00:30:00)
- All Shop locations: 60m (01:00:00)
"""

import re
from datetime import datetime, time
from typing import List, Dict, Any, Tuple
from telematics_system.engine.overspeeding_processor import map_fs_line_route


def parse_idle_duration_to_seconds(dur: Any) -> int:
    """
    Parses any duration format into total seconds:
    - Text: '17 h 16 min 40 s', '1 h 25 min', '45 min 10 s', '30 s', '0 s'
    - HH:MM:SS: '01:30:00', '0:10:53', '00:05:00'
    - datetime.time object
    - float / int seconds
    """
    if dur is None:
        return 0
    if isinstance(dur, (int, float)):
        # If small float (e.g., fraction of day like 0.05), convert to day seconds
        if isinstance(dur, float) and dur < 1.0 and dur > 0.0:
            return int(round(dur * 86400))
        return int(dur)
    if isinstance(dur, time):
        return dur.hour * 3600 + dur.minute * 60 + dur.second

    s = str(dur).strip()
    if not s or s == "0" or s == "0 s":
        return 0

    # Vectras text format: e.g., '1 h 15 min 20 s', '40 min', '12 s'
    if any(unit in s for unit in ["h", "min", "s"]):
        secs = 0
        m_h = re.search(r'(\d+)\s*h', s)
        m_m = re.search(r'(\d+)\s*min', s)
        m_s = re.search(r'(\d+)\s*s', s)
        if m_h:
            secs += int(m_h.group(1)) * 3600
        if m_m:
            secs += int(m_m.group(1)) * 60
        if m_s:
            secs += int(m_s.group(1))
        return secs

    # Cartrack HH:MM:SS or H:MM:SS format
    parts = s.split(":")
    if len(parts) == 3:
        try:
            h, m, sec = int(parts[0]), int(parts[1]), int(parts[2])
            return h * 3600 + m * 60 + sec
        except ValueError:
            pass
    elif len(parts) == 2:
        try:
            m, sec = int(parts[0]), int(parts[1])
            return m * 60 + sec
        except ValueError:
            pass

    return 0


def format_seconds_to_duration_str(secs: int) -> str:
    """Formats seconds into strict [h]:mm:ss format (e.g. 01:30:00)."""
    h = secs // 3600
    rem = secs % 3600
    m = rem // 60
    s = rem % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


def classify_geofence_2(geofence: str, place: str = "") -> str:
    """
    Derives Geofence 2 category from Column J (Geofence) or Place.
    Categories: Terminal, Garage, Holding Area, Shop, or blank.
    """
    combined = f"{geofence} {place}".lower()
    
    # Priority matching
    if "holding area" in combined:
        return "Holding Area"
    if "garage" in combined:
        return "Garage"
    if "shop" in combined or "repair" in combined or "maintenance" in combined:
        return "Shop"
    if "terminal" in combined or "bus stop" in combined:
        return "Terminal"
    
    return ""


def get_allowed_idle_seconds(line: str, geofence: str, geofence_2: str) -> int:
    """
    Returns allowed duration in seconds based on SOP Table 4.
    If idle duration is <= allowed duration, row must be deleted/purged.
    """
    geo_lower = str(geofence or "").strip().lower()
    line_lower = str(line or "").strip().lower()
    is_cagayan = ("cagayan" in line_lower)

    # 1. Avenida Terminal: 90 mins (5400s)
    if "avenida" in geo_lower:
        return 5400

    # 2. Caloocan Terminal: 90 mins (5400s)
    if "caloocan" in geo_lower:
        return 5400

    # 3. Cubao Terminal: Cagayan = 90 mins (5400s); Other lines = 60 mins (3600s)
    if "cubao" in geo_lower and "holding" not in geo_lower:
        return 5400 if is_cagayan else 3600

    # 4. Pasay Terminal: Cagayan = 90 mins (5400s); Other lines = 60 mins (3600s)
    if "pasay" in geo_lower:
        return 5400 if is_cagayan else 3600

    # 5. Holding Areas: 30 mins (1800s)
    if "holding area" in geo_lower or geofence_2 == "Holding Area":
        return 1800

    # 6. All Garages: 30 mins (1800s)
    if "garage" in geo_lower or geofence_2 == "Garage":
        return 1800

    # 7. All Shops: 60 mins (3600s)
    if "shop" in geo_lower or geofence_2 == "Shop":
        return 3600

    # 8. Specific Standard Terminals (60 mins = 3600s)
    # Cabanatuan, Dagupan, Tarlac, Maddela, Piat, Santiago, Tuguegarao, Agno,
    # Alaminos, Anda, Bolinao, San Antonio, San Carlos, Tayug
    std_terminals = [
        "cabanatuan", "dagupan", "tarlac", "maddela", "piat", "santiago",
        "tuguegarao", "agno", "alaminos", "anda", "bolinao", "san antonio",
        "san carlos", "tayug"
    ]
    if any(t in geo_lower for t in std_terminals) or geofence_2 == "Terminal":
        return 3600

    # Outside geofence or untagged roadside stop
    return 0


def process_fs_idle_records(raw_records: List[Dict[str, Any]], target_date_str: str = None) -> Dict[str, Any]:
    """
    Processes, cleans, standardizes, filters, and formats Five Star Idle records
    according to SOP v2 (Nov 27, 2026).
    """
    total_raw = len(raw_records)
    purged_zero = 0
    purged_compliant = 0
    retained_records = []

    for r in raw_records:
        provider = str(r.get("provider") or "").strip().upper()
        if not provider:
            provider = "CARTRACK" if "car" in str(r.get("source_file", "")).lower() else "VECTRAS"
        provider_display = "Cartrack" if provider == "CARTRACK" else "Vectras"

        # 1. Parse Duration
        raw_dur = r.get("duration")
        dur_secs = parse_idle_duration_to_seconds(raw_dur)

        # 2. Zero-Idle Filter (Critical for Vectras 0 s Stopped rows)
        if dur_secs <= 0:
            purged_zero += 1
            continue

        # 3. Line & Route Mapping
        raw_route = str(r.get("route") or "").strip()
        bus_no_val = r.get("bus_no", 0)
        try:
            bus_no_int = int(re.sub(r"[^\d]", "", str(bus_no_val))) if bus_no_val else 0
        except Exception:
            bus_no_int = 0

        line, route = map_fs_line_route(raw_route, str(bus_no_int))

        # 4. Geofence & Geofence 2 Classification
        geofence = str(r.get("geofence") or "").strip()
        place = str(r.get("place") or r.get("position") or "").strip()

        # If geofence is blank but place matches a known geofence name (Vectras Stop position pattern)
        if not geofence and place:
            for cand_geo in ["Denver Garage", "Holding Area Cubao", "Mirasol Garage", "Cabanatuan Terminal", "Avenida Terminal", "Caloocan Terminal"]:
                if cand_geo.lower() in place.lower():
                    geofence = cand_geo
                    break

        geofence_2 = classify_geofence_2(geofence, place)

        # 5. Threshold Exemption Evaluation (Purge if <= allowed)
        allowed_secs = get_allowed_idle_seconds(line, geofence, geofence_2)
        if dur_secs <= allowed_secs:
            purged_compliant += 1
            continue

        # 6. Standardize Date & Time
        d_val = str(r.get("date") or "").strip()
        t_val = str(r.get("time") or "").strip()

        # If date is in YYYY-MM-DD, convert to MM/DD/YYYY for masterfile
        d_formatted = d_val
        m_dt = re.match(r"^(\d{4})-(\d{2})-(\d{2})", d_val)
        if m_dt:
            d_formatted = f"{m_dt.group(2)}/{m_dt.group(3)}/{m_dt.group(1)}"

        t_formatted = t_val[:8] if len(t_val) >= 8 else t_val

        # Duration string
        dur_str = format_seconds_to_duration_str(dur_secs)

        retained_records.append({
            "remarks": "Idle",
            "line": line,
            "route": route,
            "bus_no": bus_no_int,
            "provider": provider_display,
            "date": d_formatted,
            "time": t_formatted,
            "place": place,
            "geofence": geofence,
            "duration": dur_str,
            "duration_secs": dur_secs,
            "geofence_2": geofence_2,
            "raw_date": d_val,
            "raw_time": t_val
        })

    # 7. Sorting: Line -> Route -> Bus No -> Time
    retained_records.sort(key=lambda x: (
        x["line"].lower(),
        x["route"].lower(),
        x["bus_no"],
        x["raw_time"]
    ))

    # 8. Renumber Sequential Index (Col A: #)
    for idx, item in enumerate(retained_records, 1):
        item["index"] = idx

    return {
        "summary": {
            "total_raw": total_raw,
            "purged_zero": purged_zero,
            "purged_compliant": purged_compliant,
            "retained": len(retained_records)
        },
        "records": retained_records
    }
