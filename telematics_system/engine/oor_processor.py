import re
from datetime import datetime
from collections import defaultdict
from telematics_system.engine.direction_engine import classify_oor_direction

def is_exempted_five_star_ofr(route: str, geofence: str) -> bool:
    """
    Authority: Addendum_Five_Star_Route_Exemptions_11132026.docx
    1. Dingalan -> Pangatian
    2. Pantabangan -> Baluga
    3. San Jose -> Talavera or Sto. Niño
    """
    if not route or not geofence:
        return False
    r = str(route).strip().lower()
    g = str(geofence).strip().lower()

    if r == "dingalan" and "pangatian" in g:
        return True
    if r == "pantabangan" and "baluga" in g:
        return True
    if r == "san jose":
        if "talavera" in g or ("sto" in g and ("nino" in g or "niño" in g)):
            return True
    return False

def process_oor_records(raw_records: list, company: str, provider: str = "VECTRAS") -> dict:
    """
    Processes Out of Route for Five Star, CISCO, or other bus groups.
    Authority:
    - Main OFR SOPs (Five Star & CISCO)
    - Universal Addendum: Universal_Addendum_OFR_NB_SB_Classification.docx
    provider: 'CARTRACK' or 'VECTRAS'
    """
    cleaned = []
    exempted = []
    
    for r in raw_records:
        route = r.get("route", "").strip()
        bus_no = r.get("bus_no", 0)
        geofence = r.get("geofence", "").strip()
        
        # Check exemption for Five Star
        if company.upper() == "FIVE STAR" and is_exempted_five_star_ofr(route, geofence):
            exempted.append(r)
            continue
            
        cleaned.append(dict(r))

    # Group by (date, bus_no) to analyze trajectory/progression for NB / SB classification
    bus_groups = defaultdict(list)
    for r in cleaned:
        key = (str(r.get("date", "")), str(r.get("bus_no", "")))
        bus_groups[key].append(r)

    # Universal Addendum: Classify NB / SB for every retained record
    for r in cleaned:
        if not r.get("nb_sb"):
            key = (str(r.get("date", "")), str(r.get("bus_no", "")))
            siblings = bus_groups.get(key, [])
            r["nb_sb"] = classify_oor_direction(
                route=r.get("route", ""),
                position=r.get("position", "") or r.get("coords", ""),
                date=str(r.get("date", "")),
                time=str(r.get("time", "")),
                sibling_events=siblings,
                angle=r.get("angle") or r.get("heading")
            )

    # 4-Level Sorting
    # FS: Date -> Route -> Bus No. -> Time
    # CISCO: Route -> Bus No. -> Date -> Time
    if company.upper() == "CISCO":
        cleaned.sort(key=lambda x: (
            str(x.get("route", "")).lower(),
            int(x.get("bus_no", 0)),
            str(x.get("date", "")),
            str(x.get("time", ""))
        ))
    else:
        cleaned.sort(key=lambda x: (
            str(x.get("date", "")),
            str(x.get("route", "")).lower(),
            int(x.get("bus_no", 0)),
            str(x.get("time", ""))
        ))

    for idx, row in enumerate(cleaned, 1):
        row["index"] = idx

    return {
        "records": cleaned,
        "exempted": exempted,
        "summary": {
            "total_raw": len(raw_records),
            "retained": len(cleaned),
            "exempted_count": len(exempted)
        }
    }
