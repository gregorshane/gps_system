"""
Approved Direction Rules Engine (NB / SB)
Authority:
- Universal Addendum: SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md
- Out-of-Route Universal Addendum: Universal_Addendum_OFR_NB_SB_Classification.docx
- Approved Routing Logic (2026-11-20):
  1. Manila Line: Outbound from Manila = NB | Inbound to Manila = SB
  2. BTCI & FNLT (Mariveles & Balanga Lines):
     - Outbound from Mariveles = NB | Inbound to Mariveles = SB
     - Outbound from Balanga = NB | Inbound to Balanga = SB
  3. MDL (Nueva Era, Laoag, Solsona Lines):
     - Outbound from Nueva Era = SB | Inbound to Nueva Era = NB
     - Outbound from Laoag = SB | Inbound to Laoag = NB
     - Outbound from Solsona = SB | Inbound to Solsona = NB
"""

import re
import datetime

def determine_direction_from_angle(angle) -> str:
    """
    Determines NB vs SB based on azimuth compass heading angle:
    - 270° <= angle <= 360° or 0° <= angle <= 90° -> NB (Northward compass heading)
    - 90° < angle < 270° -> SB (Southward compass heading)
    Returns None if angle is invalid/missing.
    """
    if angle is None:
        return None
    try:
        if isinstance(angle, str):
            m = re.search(r"[-+]?\d*\.?\d+", angle)
            if not m:
                return None
            ang = float(m.group(0))
        else:
            ang = float(angle)

        ang = ang % 360
        if 270 <= ang <= 360 or 0 <= ang <= 90:
            return "NB"
        elif 90 < ang < 270:
            return "SB"
    except (ValueError, TypeError):
        pass
    return None

def parse_lat_lon(coord_str: str):
    """Parses latitude and longitude from coordinate string (e.g., '15.870150 °, 120.606971 °')."""
    if not coord_str:
        return None, None
    m = re.findall(r"[-+]?\d*\.\d+|\d+", str(coord_str))
    if len(m) >= 2:
        try:
            return float(m[0]), float(m[1])
        except ValueError:
            pass
    return None, None

def determine_direction_by_origin(route_name: str, origin_terminal: str, is_outbound: bool) -> str:
    r_lower = str(route_name).lower()
    o_lower = str(origin_terminal).lower()

    # 1. Manila Line
    if any(m in o_lower for m in ["cubao", "avenida", "pasay", "caloocan", "manila"]):
        return "NB" if is_outbound else "SB"

    # 2. BTCI & FNLT Bataan Lines
    if "mariveles" in r_lower or "mariveles" in o_lower:
        return "NB" if is_outbound else "SB"
    if "balanga" in r_lower or "balanga" in o_lower:
        return "NB" if is_outbound else "SB"

    # 3. MDL Northern Ilocos Lines
    if any(loc in r_lower or loc in o_lower for loc in ["nueva era", "laoag", "solsona"]):
        # Outbound from northern terminus heading south towards Manila is SB!
        return "SB" if is_outbound else "NB"

    # Default fallback based on outbound
    return "NB" if is_outbound else "SB"

def determine_direction_from_trajectory(route_pts: list, peak_dt_str: str) -> str:
    """
    Evaluates telemetry vector points [lat, lon, dt, angle] around peak timestamp.
    Uses latitude progression and azimuth heading angle.
    """
    if not route_pts or len(route_pts) < 2:
        return "NB"  # Default safe

    # Try to locate peak point
    peak_idx = None
    for i, pt in enumerate(route_pts):
        if pt.get("dt") == peak_dt_str or pt.get("time") == peak_dt_str:
            peak_idx = i
            break

    if peak_idx is not None:
        ang_val = route_pts[peak_idx].get("angle") or route_pts[peak_idx].get("heading")
        ang_dir = determine_direction_from_angle(ang_val)
        if ang_dir:
            return ang_dir

    # Macro latitude delta check
    first_lat = float(route_pts[0].get("lat", 0))
    last_lat = float(route_pts[-1].get("lat", 0))
    if last_lat > first_lat + 0.002:
        return "NB"
    elif last_lat < first_lat - 0.002:
        return "SB"

    return "NB"

CORRIDOR_RANKS = [
    ('cagayan', 18.0), ('tuguegarao', 17.6), ('aparri', 18.3), ('alcala', 17.9), ('enrile', 17.5),
    ('piat', 17.8), ('solana', 17.6), ('lasam', 18.0), ('camalaniugan', 18.2), ('buguey', 18.3),
    ('isabela', 17.0), ('ilagan', 17.1), ('cauayan', 16.9), ('santiago', 16.7), ('roxas', 17.1), ('jones', 16.6), ('san mateo', 16.9),
    ('quirino', 16.3), ('maddela', 16.3), ('diffun', 16.4), ('cabarroguis', 16.5),
    ('nueva vizcaya', 16.3), ('solano', 16.5), ('bayombong', 16.3), ('santa fe', 16.1), ('aritao', 16.2), ('bambang', 16.3),
    ('la union', 16.5), ('san fernando, la union', 16.6), ('agoo', 16.3), ('rosario', 16.2), ('bauang', 16.5),
    ('pangasinan', 16.0), ('dagupan', 16.0), ('urdaneta', 15.9), ('rosales', 15.8), ('carmen', 15.8), ('alaminos', 16.1),
    ('bolinao', 16.3), ('binalonan', 16.0), ('pozorrubio', 16.1), ('sison', 16.1), ('san carlos', 15.9), ('lingayen', 16.0),
    ('nueva ecija', 15.6), ('carranglan', 15.9), ('san jose', 15.7), ('lupao', 15.7), ('muñoz', 15.7), ('munoz', 15.7),
    ('talavera', 15.5), ('cabanatuan', 15.4), ('gapan', 15.3), ('san leonardo', 15.3), ('santa rosa', 15.4), ('aliaga', 15.5), ('zaragoza', 15.4),
    ('tarlac', 15.4), ('paniqui', 15.6), ('gerona', 15.5), ('tarlac city', 15.4), ('victoria', 15.5), ('pura', 15.6), ('concepcion', 15.3), ('capas', 15.3), ('bamban', 15.2),
    ('pampanga', 15.0), ('mabalacat', 15.2), ('angeles', 15.1), ('mexico', 15.0), ('san fernando', 15.0), ('san simon', 14.9), ('apalit', 14.9),
    ('bulacan', 14.8), ('pulilan', 14.9), ('calumpit', 14.9), ('malolos', 14.8), ('guiguinto', 14.8), ('balagtas', 14.8), ('bocaue', 14.8), ('marilao', 14.7), ('meycauayan', 14.7),
    ('valenzuela', 14.7), ('caloocan', 14.6), ('quezon city', 14.6), ('manila', 14.6), ('cubao', 14.6), ('pasay', 14.5)
]

def get_corridor_lat(place_str: str):
    p = str(place_str or '').lower()
    for name, lat in CORRIDOR_RANKS:
        if name in p:
            return lat
    return None

def normalize_time_str(t_str: str) -> str:
    s = str(t_str or "").strip()
    for fmt in ("%H:%M:%S", "%I:%M:%S %p", "%H:%M", "%I:%M %p"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%H:%M:%S")
        except Exception:
            pass
    return s

def resolve_telematics_direction(
    bus_no: str,
    peak_time: str,
    bus_events: list,
    route: str = "",
    fleet: str = "",
    peak_coords: str = ""
) -> str:
    """
    Rigorously resolves overspeeding direction (NB / SB) using:
    0. Compass heading / azimuth angle from telemetry.
    1. Telemetry latitude progression over time around the peak timestamp (+/- 45 min window).
    2. Local neighbor ping deltas.
    3. Session / daily macro latitude progression.
    4. Text corridor ranking (Corridor Progression) when GPS coordinates are omitted in exports.
    5. SOP Origin & Destination rules / Universal Addendum:
       - Outbound from Metro Manila to Province = NB.
       - Inbound from Province to Metro Manila = SB.
    """
    cur_t = normalize_time_str(str(peak_time or "").strip())

    # 0. Azimuth heading angle check (Primary ground truth)
    if bus_events:
        for ev in bus_events:
            t = normalize_time_str(str(ev.get("time") or "").strip())
            if t == cur_t or not cur_t:
                ang_val = ev.get("angle") or ev.get("heading") or ev.get("course")
                ang_dir = determine_direction_from_angle(ang_val)
                if ang_dir:
                    return ang_dir

    if peak_coords:
        m_ang = re.search(r"Angle:\s*(\d+(?:\.\d+)?)", str(peak_coords), re.I)
        if m_ang:
            ang_dir = determine_direction_from_angle(m_ang.group(1))
            if ang_dir:
                return ang_dir

    valid_evs = []
    for ev in bus_events:
        t = normalize_time_str(str(ev.get("time") or "").strip())
        lat = ev.get("lat")
        lon = ev.get("lon")
        if lat is None:
            c_str = ev.get("coords") or ev.get("position") or ""
            lat, lon = parse_lat_lon(c_str)
        # If coordinates are missing from export (address-only), derive corridor latitude
        if lat is None:
            lat = get_corridor_lat(ev.get("place") or "")
            lon = 120.5
        if t and lat is not None:
            valid_evs.append({"time": t, "lat": lat, "lon": lon, "ev": ev})

    if valid_evs:
        valid_evs.sort(key=lambda x: x["time"])

        # 1. Surrounding +/- 45-min window around peak
        try:
            cur_dt = datetime.datetime.strptime(cur_t, "%H:%M:%S")
            window_pts = [
                e for e in valid_evs
                if abs((datetime.datetime.strptime(e["time"], "%H:%M:%S") - cur_dt).total_seconds()) <= 2700
            ]
            if len(window_pts) >= 2:
                w_delta = window_pts[-1]["lat"] - window_pts[0]["lat"]
                if abs(w_delta) >= 0.05:
                    return "NB" if w_delta > 0 else "SB"
        except Exception:
            pass

        # 2. Immediate neighbor delta around peak index
        exact_idx = None
        for i, e in enumerate(valid_evs):
            if e["time"] == cur_t:
                exact_idx = i
                break
        if exact_idx is not None and len(valid_evs) > 1:
            cur_lat = valid_evs[exact_idx]["lat"]
            prev_pts = valid_evs[:exact_idx]
            next_pts = valid_evs[exact_idx + 1:]
            if prev_pts and abs(cur_lat - prev_pts[-1]["lat"]) >= 0.05:
                return "NB" if cur_lat > prev_pts[-1]["lat"] else "SB"
            if next_pts and abs(next_pts[0]["lat"] - cur_lat) >= 0.05:
                return "NB" if next_pts[0]["lat"] > cur_lat else "SB"

        # 3. Macro progression for the full day/session
        if len(valid_evs) >= 2:
            m_delta = valid_evs[-1]["lat"] - valid_evs[0]["lat"]
            if abs(m_delta) >= 0.1:
                return "NB" if m_delta > 0 else "SB"

    # 4. Fallback based on route name / fleet SOP origin-destination rules
    r_str = str(route or "").strip().upper()
    f_upper = str(fleet or "").strip().upper()

    # Compound route string (e.g. LAOAG-AVENIDA, CUBAO-DAGUPAN, DAGUPAN-BAGUIO)
    if "-" in r_str:
        origin, dest = [p.strip() for p in r_str.split("-", 1)]
        # Northern terminus destination checks (Baguio / La Trinidad / Benguet)
        if any(b in dest for b in ["BAGUIO", "LA TRINIDAD", "BENGUET"]):
            return "NB"
        if any(b in origin for b in ["BAGUIO", "LA TRINIDAD", "BENGUET"]):
            return "SB"

        if any(m in origin for m in ["CUB", "AVE", "PAS", "CAL", "MNL", "MANILA"]):
            return "NB"
        if any(m in dest for m in ["CUB", "AVE", "PAS", "CAL", "MNL", "MANILA"]):
            return "SB"

    # MDL fleet specific (Laoag, Nueva Era, Solsona)
    if f_upper == "MDL" or any(loc in r_str for loc in ["NUEVA ERA", "LAOAG", "SOLSONA"]):
        try:
            t_norm = normalize_time_str(str(peak_time))
            hr = int(t_norm.split(":")[0])
            if 0 <= hr <= 14:
                return "SB"
        except Exception:
            pass
        return "SB"

    # Distinguish depot unit label (e.g. 'DAGUPAN 3501', 'CABANATUAN 3588') from active route
    is_depot_unit_label = bool(re.match(r"^[A-Z\s]+?\s+\d+$", r_str))

    # Provincial origins list
    provincial_origins = [
        "DAGUPAN", "SAN CARLOS", "ALAMINOS", "BOLINAO", "AGNO", "LINGAYEN", "TAYUG",
        "URDANETA", "MANAOAG", "ROSALES", "BINALONAN", "POZORRUBIO", "URBIZTONDO",
        "TUGUEGARAO", "ROXAS", "ILAGAN", "SANTIAGO", "SOLANO", "MADDELA", "JONES",
        "SAN JOSE", "CABANATUAN", "TARLAC", "DINGALAN", "PANTABANGAN", "BALER",
        "SAN ANTONIO", "GUIMBA", "MUNOZ", "MUÑOZ", "GAPAN", "ZARAGOZA", "PALAYAN",
        "MARIVELES", "BALANGA", "LAOAG", "VIGAN", "SAN FERNANDO", "AGOO", "STA CRUZ", "SANTA CRUZ"
    ]
    if not is_depot_unit_label and any(p in r_str for p in provincial_origins):
        try:
            t_norm = normalize_time_str(str(peak_time))
            hr = int(t_norm.split(":")[0])
            # Morning inbound trips from province to Manila are SB
            if 0 <= hr <= 12:
                return "SB"
            else:
                return "NB"
        except Exception:
            pass

    # Default safe fallback
    return "NB"

def classify_oor_direction(
    route: str,
    position: str = "",
    date: str = "",
    time: str = "",
    sibling_events: list = None,
    angle: float = None
) -> str:
    """
    Classifies Out-of-Route direction as 'NB' or 'SB' following Universal Addendum:
    Authority: Universal_Addendum_OFR_NB_SB_Classification.docx & SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md

    Logic:
    0. Azimuth heading angle check (Primary ground truth from telematics).
    1. Check explicit route codes (Origin-Destination pairs like 'LAOAG-AVENIDA', 'CUB-URB', 'Ave-Mar', etc.).
    2. Northern terminus destinations (e.g. trips towards Baguio / La Trinidad / Benguet -> NB).
    3. Check trajectory / coordinate progression among sibling events for the same bus on the same date:
       - Latitude decreasing over time (heading south toward Manila) -> SB
       - Latitude increasing over time (heading north toward province) -> NB
    4. Check route origin (Manila dispatch -> NB).
    5. Safe default -> SB for provincial inbound units.
    """
    # 0. Primary ground truth: Azimuth angle
    ang_dir = determine_direction_from_angle(angle)
    if ang_dir:
        return ang_dir

    if position:
        m_ang = re.search(r"Angle:\s*(\d+(?:\.\d+)?)", str(position), re.I)
        if m_ang:
            ang_dir = determine_direction_from_angle(m_ang.group(1))
            if ang_dir:
                return ang_dir

    cur_t = str(time or "").strip()
    if sibling_events:
        for ev in sibling_events:
            if str(ev.get("time", "")).strip() == cur_t:
                ev_ang = ev.get("angle") or ev.get("heading")
                ang_dir = determine_direction_from_angle(ev_ang)
                if ang_dir:
                    return ang_dir

    r_str = str(route or "").strip().upper()

    # 1. Hyphenated / compound route code checks
    if "-" in r_str:
        origin, dest = [p.strip() for p in r_str.split("-", 1)]
        # Northern terminus destination checks (Baguio / La Trinidad / Benguet)
        if any(b in dest for b in ["BAGUIO", "LA TRINIDAD", "BENGUET"]):
            return "NB"
        if any(b in origin for b in ["BAGUIO", "LA TRINIDAD", "BENGUET"]):
            return "SB"

        # Outbound from Manila terminals
        if any(m in origin for m in ["CUB", "AVE", "PAS", "CAL", "MNL", "MANILA"]):
            return "NB"
        # Inbound toward Manila terminals
        if any(m in dest for m in ["CUB", "AVE", "PAS", "CAL", "MNL", "MANILA"]):
            return "SB"
        # Special route pairs
        if "LA UNION" in origin and "MARIVELES" in dest:
            return "SB"
        if "MARIVELES" in origin and "LA UNION" in dest:
            return "NB"

    if any(b in r_str for b in ["TO BAGUIO", "PAPUNTA BAGUIO", "BAGUIO BOUND"]):
        return "NB"

    # 2. Sibling events trajectory progression check (latitude delta over time)
    if sibling_events and len(sibling_events) > 1:
        valid = []
        for ev in sibling_events:
            t = str(ev.get("time", ""))
            pos = ev.get("position", "") or ev.get("coords", "")
            lat, lon = parse_lat_lon(pos)
            if t and lat is not None:
                valid.append((t, lat, lon))
        valid.sort(key=lambda x: x[0])

        cur_lat, cur_lon = parse_lat_lon(position)

        if len(valid) >= 2 and cur_lat is not None:
            prev_ev = None
            next_ev = None
            for i, (t, lat, lon) in enumerate(valid):
                if t == cur_t:
                    if i > 0:
                        prev_ev = valid[i-1]
                    if i < len(valid) - 1:
                        next_ev = valid[i+1]
                    break

            lat_delta = 0.0
            if prev_ev and abs(cur_lat - prev_ev[1]) > 0.005:
                lat_delta = cur_lat - prev_ev[1]
            elif next_ev and abs(next_ev[1] - cur_lat) > 0.005:
                lat_delta = next_ev[1] - cur_lat
            elif abs(valid[-1][1] - valid[0][1]) > 0.005:
                lat_delta = valid[-1][1] - valid[0][1]

            if lat_delta > 0.005:
                return "NB"
            elif lat_delta < -0.005:
                return "SB"

    # 3. Route origin check (Authority: Universal_Addendum_OFR_NB_SB_Classification_V1.docx)
    # Manila dispatch / outbound -> NB
    if any(m in r_str for m in ["CUBAO", "AVENIDA", "PASAY", "CALOOCAN", "MANILA"]):
        return "NB"

    # Distinguish depot unit label (e.g., 'DAGUPAN 3501', 'CABANATUAN 3588') from active route
    is_depot_unit_label = bool(re.match(r"^[A-Z\s]+?\s+\d+$", r_str))

    # Provincial origins (Northern / Central Luzon, Bataan, Cagayan) heading inbound toward Manila -> SB
    if not is_depot_unit_label:
        provincial_origins = [
            "DAGUPAN", "SAN CARLOS", "ALAMINOS", "BOLINAO", "AGNO", "LINGAYEN", "TAYUG",
            "URDANETA", "MANAOAG", "ROSALES", "BINALONAN", "POZORRUBIO", "URBIZTONDO",
            "TUGUEGARAO", "ROXAS", "ILAGAN", "SANTIAGO", "SOLANO", "MADDELA", "JONES",
            "SAN JOSE", "CABANATUAN", "TARLAC", "DINGALAN", "PANTABANGAN", "BALER",
            "SAN ANTONIO", "GUIMBA", "MUNOZ", "MUÑOZ", "GAPAN", "ZARAGOZA", "PALAYAN",
            "MARIVELES", "BALANGA", "LAOAG", "VIGAN", "SAN FERNANDO", "AGOO", "STA CRUZ", "SANTA CRUZ"
        ]
        if any(p in r_str for p in provincial_origins):
            return "SB"

    # 4. Standard safe default for OFR (units inbound from province toward terminals)
    return "SB"

