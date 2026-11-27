import os, re, datetime, xlrd
from lxml import html
from collections import Counter

car_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 17-18 Car.xls"
vec_path = r"C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\Out of Route - Portal Report\November 2026\OFR - Nov 17-18 Vec.xls"

def is_exempted_five_star_ofr(route: str, geofence: str) -> bool:
    if not route or not geofence:
        return False
    r = str(route).strip().lower()
    g = str(geofence).strip().lower()
    if r == "dingalan" and "pangatian" in g: return True
    if r == "pantabangan" and "baluga" in g: return True
    if r == "san jose":
        if "talavera" in g: return True
        if "sto" in g and ("nino" in g or "niño" in g): return True
    return False

# 1. Parse Vectras
with open(vec_path, "rb") as f:
    tree = html.fromstring(f.read())
tables = tree.xpath("//table")
v_retained = []
v_exempted = []
v_dates = Counter()

for i, table in enumerate(tables):
    txt = table.text_content()
    if "Object:" in txt and i + 1 < len(tables):
        obj_match = re.search(r"Object:\s*([^\r\n\t]+?)(?:Period:|$)", txt)
        obj_name = obj_match.group(1).strip() if obj_match else "Unknown"
        event_table = tables[i+1]
        for tr in event_table.xpath(".//tr[td]"):
            cells = [c.text_content().strip() for c in tr.xpath(".//td")]
            if len(cells) >= 7 and cells[0] != "Zone in":
                m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", obj_name)
                r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (obj_name, 0)
                dt = datetime.datetime.strptime(cells[0], "%Y-%m-%d %H:%M:%S")
                ev = {
                    "route": r_text,
                    "bus_no": b_no,
                    "date": dt.date(),
                    "time": dt.time(),
                    "geofence": cells[5],
                    "position": cells[6]
                }
                v_dates[str(dt.date())] += 1
                if is_exempted_five_star_ofr(r_text, cells[5]):
                    v_exempted.append(ev)
                else:
                    v_retained.append(ev)

print("=== VECTRAS RAW ===")
print(f"Total raw events: {len(v_retained) + len(v_exempted)}")
print(f"Date counts: {v_dates}")
print(f"Exempted count: {len(v_exempted)}")
for e in v_exempted:
    print(f"  EXEMPTED: Route={e['route']} Bus={e['bus_no']} Date={e['date']} Geo={e['geofence']}")
print(f"Retained count: {len(v_retained)}")

# 2. Parse Cartrack
wb_car = xlrd.open_workbook(car_path)
ws_car = wb_car.sheet_by_index(0)
c_retained = []
c_exempted = []
c_dates = Counter()
cur_geo = None

for r in range(ws_car.nrows):
    val0 = str(ws_car.cell_value(r, 0)).strip()
    if val0.lower().startswith("out of route"):
        cur_geo = val0
    elif val0.lower().startswith("geofence:"):
        cand = str(ws_car.cell_value(r+2, 0)).strip() if r+2 < ws_car.nrows else ""
        if not cand.lower().startswith("out of route"):
            cur_geo = None
        else:
            cur_geo = cand
            
    if cur_geo and "out of route" in cur_geo.lower():
        desc = str(ws_car.cell_value(r, 1)).strip()
        arrival = ws_car.cell_value(r, 3)
        if desc and desc not in ["Description", "Total"] and isinstance(arrival, (int, float)):
            m = re.match(r"^([A-Za-z\s\.-]+?)\s*(\d+)$", desc)
            r_text, b_no = (m.group(1).strip(), int(m.group(2))) if m else (desc, 0)
            dt = xlrd.xldate_as_datetime(arrival, wb_car.datemode)
            ev = {
                "route": r_text,
                "bus_no": b_no,
                "date": dt.date(),
                "time": dt.time(),
                "geofence": cur_geo
            }
            c_dates[str(dt.date())] += 1
            if is_exempted_five_star_ofr(r_text, cur_geo):
                c_exempted.append(ev)
            else:
                c_retained.append(ev)

print("\n=== CARTRACK RAW ===")
print(f"Total raw events: {len(c_retained) + len(c_exempted)}")
print(f"Date counts: {c_dates}")
print(f"Exempted count: {len(c_exempted)}")
for e in c_exempted:
    print(f"  EXEMPTED: Route={e['route']} Bus={e['bus_no']} Date={e['date']} Geo={e['geofence']}")
print("\nAll 15 Vectras Nov 17 events:")
for e in v_retained + v_exempted:
    if str(e['date']) == '2026-11-17':
        ex = is_exempted_five_star_ofr(e['route'], e['geofence'])
        print(f"  {e['time']} | {e['route']:15s} Bus {e['bus_no']:4d} | {e['geofence']:28s} | Exempt={ex}")

for idx, e in enumerate(c_retained, 1):
    print(f"{idx:2d}. {e['date']} {e['time']} | {e['route']:15s} Bus {e['bus_no']:4d} | {e['geofence']}")

print("\n=== RETAINED VECTRAS (19 rows) ===")
for idx, e in enumerate(v_retained, 1):
    print(f"{idx:2d}. {e['date']} {e['time']} | {e['route']:15s} Bus {e['bus_no']:4d} | {e['geofence']:30s} | {e['position']}")

