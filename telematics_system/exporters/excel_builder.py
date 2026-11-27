import os
import re
import datetime
import openpyxl
from collections import defaultdict
from pathlib import Path
from openpyxl.styles import Font, Alignment, PatternFill, Side, Border
from openpyxl.utils import get_column_letter
from telematics_system.config.settings import validate_masterfile_for_task

FILL_YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
FONT_HEADER = Font(name="Calibri", size=10, bold=True)
FONT_DATA = Font(name="Calibri", size=10, bold=False)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")

class MasterfileTypeMismatchError(ValueError):
    """Raised when target masterfile filename does not match active report task (VAL-01 / VAL-02)."""
    pass

class HeaderSchemaMismatchError(ValueError):
    """Raised when target worksheet column headers do not match module schema (VAL-04)."""
    pass

def validate_sheet_headers_for_task(ws, expected_task: str) -> tuple[bool, str]:
    """
    Secondary Defense (VAL-04): Verifies that target worksheet column headers match
    the expected column structure for that module before appending or writing.
    Authority: System Addendum v3, Section 2.1 (Nov 27, 2026).
    """
    if ws.max_row < 1:
        return True, ""
        
    first_row_vals = [str(cell.value or "").strip().lower() for cell in ws[1] if cell.value is not None]
    if not first_row_vals:
        return True, ""
        
    norm_task = "Out of Route" if expected_task in ("OOR", "OFR", "Out of Route") else expected_task
    
    has_speed = any("speed" in v for v in first_row_vals)
    has_idle_kw = any("idle" in v or "idling" in v or "engine idle" in v or "gps provider" in v or "geofence 2" in v for v in first_row_vals)
    has_oor_kw = any("zone position" in v or "out of route" in v or "ofr" in v for v in first_row_vals)
    
    if norm_task == "Overspeeding":
        if has_idle_kw or not has_speed:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Idle headers and cannot accept Overspeeding data."
        if has_oor_kw and not has_speed:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Out of Route headers and cannot accept Overspeeding data."
            
    elif norm_task == "Idle":
        if has_speed:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Overspeeding Speed headers and cannot accept Idle data."
        if has_oor_kw:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Out of Route headers and cannot accept Idle data."
            
    elif norm_task == "Out of Route":
        if has_speed:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Overspeeding Speed headers and cannot accept Out of Route data."
        if has_idle_kw:
            return False, f"Header Schema Mismatch (VAL-04): Sheet '{ws.title}' has Idle headers and cannot accept Out of Route data."
            
    return True, ""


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

def normalize_time_for_sort(t_val):
    s = str(t_val or "").strip()
    for fmt in ("%I:%M:%S %p", "%I:%M %p", "%H:%M:%S", "%H:%M"):
        try:
            return datetime.datetime.strptime(s, fmt).time()
        except Exception:
            pass
    return datetime.time(23, 59, 59)

def safe_bus_sort_key(b_val):
    m = re.search(r'(\d+)', str(b_val))
    return (int(m.group(1)) if m else 999999, str(b_val))

def merge_and_write_fs_overspeeding_sheet(ws, new_records: list):
    """
    Non-Destructive Same-Day Multi-Provider Append Logic (Vectras & Cartrack)
    per System_Dev_Addendum_FS_Overspeeding_SameDay_Append-v1:
      1. Reads existing rows into memory if worksheet tab already contains data.
      2. Appends new records with composite key deduplication: [Provider + Bus No. + Date + Time + Speed].
      3. Re-applies 4-level sorting: Line (A-Z) -> Route (A-Z) -> Bus No. (Asc) -> Time (Chronological).
      4. Re-indexes sequential '#' from 1 to N.
      5. Recalculates dual-category Yellow (#FFFF00) peak highlights on Column J (Speed).
    """
    headers = [
        "#", "Remarks", "Line", "Route", "Bus No.", "Provider",
        "Date", "Time", "Place", "Speed", "Duration", "Ave. Speed",
        "Geofence", "Geofence 2", "Event Time", "Days", "NB/SB", "Coordinates"
    ]

    existing_rows = []
    existing_keys = set()

    # Step 1 & 2: Read existing records if tab has rows
    if ws.max_row > 1:
        header_vals = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        is_18_col = ("Geofence 2" in header_vals)

        for r_idx in range(2, ws.max_row + 1):
            row_vals = [ws.cell(r_idx, c).value for c in range(1, 19)]
            if not any(row_vals):
                continue

            p_val = str(row_vals[5] or "Vectras").strip()
            b_val = str(row_vals[4] or "").strip()
            d_val = str(row_vals[6] or "").strip()
            t_val = str(row_vals[7] or "").strip()
            s_val = int(row_vals[9]) if str(row_vals[9] or "").strip().isdigit() else 0

            comp_key = (p_val.upper(), b_val, d_val, t_val, str(s_val))
            if comp_key in existing_keys:
                continue
            existing_keys.add(comp_key)

            if is_18_col:
                road_cat = str(row_vals[12] or "").strip()
                geo = str(row_vals[13] or "").strip()
                ev_time = str(row_vals[14] or "").strip()
                days = str(row_vals[15] or "").strip()
                way = str(row_vals[16] or "").strip()
                coords = str(row_vals[17] or "").strip()
            else:
                road_cat = str(row_vals[12] or "").strip()
                geo = ""
                ev_time = str(row_vals[13] or "").strip()
                days = str(row_vals[14] or "").strip()
                way = str(row_vals[15] or "").strip()
                coords = str(row_vals[16] or "").strip()

            existing_rows.append({
                "line": str(row_vals[2] or "").strip(),
                "route": str(row_vals[3] or "").strip(),
                "bus_no": b_val,
                "provider": p_val,
                "date_formatted": d_val,
                "time_formatted": t_val,
                "place": str(row_vals[8] or "").strip(),
                "speed": s_val,
                "duration_str": str(row_vals[10] or "").strip(),
                "avg_speed": str(row_vals[11] or "").strip(),
                "road_cat": road_cat,
                "geofence": geo,
                "event_time": ev_time,
                "days": days,
                "way": way,
                "coords": coords
            })

    # Step 3: Append new records with deduplication
    for r in new_records:
        n_prov = str(r.get("provider", "Vectras")).strip()
        n_bus = str(r.get("bus_no", "")).strip()
        n_date = str(r.get("date_formatted", r.get("date", ""))).strip()
        n_time = str(r.get("time_formatted", r.get("time", ""))).strip()
        n_spd = int(r.get("speed", 0))

        comp_key = (n_prov.upper(), n_bus, n_date, n_time, str(n_spd))
        if comp_key in existing_keys:
            continue
        existing_keys.add(comp_key)

        existing_rows.append({
            "line": str(r.get("line", "")).strip(),
            "route": str(r.get("route", "")).strip(),
            "bus_no": n_bus,
            "provider": n_prov,
            "date_formatted": n_date,
            "time_formatted": n_time,
            "place": str(r.get("place", "")).strip(),
            "speed": n_spd,
            "duration_str": str(r.get("duration_str", "")).strip(),
            "avg_speed": str(r.get("avg_speed", "")).strip(),
            "road_cat": str(r.get("road_cat", "")).strip(),
            "geofence": str(r.get("geofence", "")).strip(),
            "event_time": str(r.get("event_time", "")).strip(),
            "days": str(r.get("days", "")).strip(),
            "way": str(r.get("way", "")).strip(),
            "coords": str(r.get("coords", "")).strip()
        })

    # Step 4: Re-Apply 4-Level Sorting across combined dataset
    existing_rows.sort(key=lambda x: (
        str(x.get("line", "")).lower(),
        str(x.get("route", "")).lower(),
        safe_bus_sort_key(x.get("bus_no", 0)),
        normalize_time_for_sort(x.get("time_formatted", ""))
    ))

    # Step 5: Re-Index Column A (#) & Recalculate Peak Highlights (Col J)
    by_bus = defaultdict(list)
    for idx, r in enumerate(existing_rows, 1):
        r["index"] = idx
        r["is_peak"] = False
        by_bus[str(r.get("bus_no", "")).strip()].append(r)

    for bus_id, bus_items in by_bus.items():
        for cat in ["Expressway", "Outside Expressway"]:
            cat_rows = [x for x in bus_items if cat.lower() in str(x.get("road_cat", "")).lower()]
            if cat_rows:
                cat_rows.sort(key=lambda x: (
                    int(x.get("speed", 0)),
                    parse_duration_to_seconds(x.get("duration_str", "0s"))
                ), reverse=True)
                cat_rows[0]["is_peak"] = True

    # Step 6: Write out to worksheet
    ws.delete_rows(1, ws.max_row + 1)
    ws.append(headers)
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER

    for row_idx, r in enumerate(existing_rows, 2):
        vals = [
            r["index"], "Overspeeding", r.get("line", ""), r.get("route", ""),
            r["bus_no"], r.get("provider", "Vectras"), r.get("date_formatted", ""),
            r.get("time_formatted", ""), r.get("place", ""),
            r["speed"], r["duration_str"], r.get("avg_speed", ""),
            r.get("road_cat", ""), r.get("geofence", ""), r.get("event_time", ""), r.get("days", ""),
            r.get("way", ""), r.get("coords", "")
        ]
        ws.append(vals)
        if r["is_peak"]:
            ws.cell(row=row_idx, column=10).fill = FILL_YELLOW
            ws.cell(row=row_idx, column=10).font = Font(name="Calibri", size=10, bold=True)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = FONT_DATA
            c.border = Border()

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

    return True

def build_overspeeding_sheet(master_path: str, sheet_name: str, records: list, fleet: str) -> bool:
    fleet_upper = fleet.upper()
    master_p = Path(master_path)

    # Pre-Commit Masterfile Type & Filename Guardrail (VAL-01, VAL-02, VAL-03)
    is_valid, inf_type, err_msg = validate_masterfile_for_task(fleet, "Overspeeding", master_p)
    if not is_valid:
        raise MasterfileTypeMismatchError(err_msg)

    master_p.parent.mkdir(parents=True, exist_ok=True)

    if master_p.exists():
        wb = openpyxl.load_workbook(master_p)
    else:
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

    if fleet_upper in ("FIVE STAR", "FS"):
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            h_valid, h_err = validate_sheet_headers_for_task(ws, "Overspeeding")
            if not h_valid:
                wb.close()
                raise HeaderSchemaMismatchError(h_err)
        else:
            ws = wb.create_sheet(title=sheet_name)
        merge_and_write_fs_overspeeding_sheet(ws, records)
        wb.save(master_p)
        wb.close()
        return True

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        h_valid, h_err = validate_sheet_headers_for_task(ws, "Overspeeding")
        if not h_valid:
            wb.close()
            raise HeaderSchemaMismatchError(h_err)
        ws.delete_rows(1, ws.max_row + 1)
    else:
        ws = wb.create_sheet(title=sheet_name)

    # Headers based on fleet SOP
    if fleet_upper == "MDL":
        headers = [
            "#", "Remarks", "DriverName1", "CodeNo", "Route", "BusNo",
            "Date", "Time", "Coordinates", "Place", "Speed", "Duration",
            "NB/SB", "Remarks", "Geofence"
        ]
    elif fleet_upper in ("BTCI", "FNLT"):
        headers = [
            "#", "Remarks", "Route", "Bus No.", "Date", "Time",
            "Coordinates", "Place", "Speed", "Duration", "Way (NB / SB)", "Geofence", "Remarks"
        ]
    else:  # CISCO
        headers = [
            "#", "Remarks", "Route", "Bus No.", "Date", "Time",
            "Coordinates", "Place", "Speed", "Duration", "Geofence", "Remarks"
        ]

    ws.append(headers)
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER

    for row_idx, r in enumerate(records, 2):
        if fleet_upper == "MDL":
            vals = [
                r["index"], "Overspeeding", r.get("driver_name", "") if r["is_peak"] else "",
                r.get("code_no", "") if r["is_peak"] else "", r.get("route", ""),
                r["bus_no"], r.get("date", ""), r.get("time", ""),
                r.get("coords", ""), r.get("place", ""), r["speed"],
                r["duration_str"], r.get("way", "") if r["is_peak"] else "",
                r["geofence"], r["road_cat"]
            ]
            ws.append(vals)
            # Yellow fill strictly on Speed (Col K = Col 11)
            if r["is_peak"]:
                ws.cell(row=row_idx, column=11).fill = FILL_YELLOW
                ws.cell(row=row_idx, column=11).font = Font(name="Calibri", size=10, bold=True)
        elif fleet_upper in ("BTCI", "FNLT"):
            vals = [
                r["index"], "Overspeeding", r.get("route", ""), r["bus_no"],
                r.get("date", ""), r.get("time", ""), r.get("coords", ""),
                r.get("place", ""), r["speed"], r["duration_str"],
                r.get("way", "") if r["is_peak"] else "", r["geofence"], r["road_cat"]
            ]
            ws.append(vals)
            # Yellow fill strictly on Speed (Col I = Col 9)
            if r["is_peak"]:
                ws.cell(row=row_idx, column=9).fill = FILL_YELLOW
                ws.cell(row=row_idx, column=9).font = Font(name="Calibri", size=10, bold=True)
        else:  # CISCO
            vals = [
                r["index"], "Overspeeding", r.get("route", ""), r["bus_no"],
                r.get("date", ""), r.get("time", ""), r.get("coords", ""),
                r.get("place", ""), r["speed"], r["duration_str"],
                r["geofence"], r["road_cat"]
            ]
            ws.append(vals)
            # Yellow fill strictly on Speed (Col I = Col 9)
            if r["is_peak"]:
                ws.cell(row=row_idx, column=9).fill = FILL_YELLOW
                ws.cell(row=row_idx, column=9).font = Font(name="Calibri", size=10, bold=True)

        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = FONT_DATA
            c.border = Border()  # Strict no-borders rule

    # Auto column widths
    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

    wb.save(master_p)
    wb.close()
    return True

def append_oor_records_to_master(master_path: str, sheet_name: str, records: list, is_cartrack: bool, company: str = "Five Star") -> bool:
    master_p = Path(master_path)

    # Pre-Commit Masterfile Type & Filename Guardrail (VAL-01, VAL-02, VAL-03)
    is_valid, inf_type, err_msg = validate_masterfile_for_task(company, "Out of Route", master_p)
    if not is_valid:
        raise MasterfileTypeMismatchError(err_msg)

    master_p.parent.mkdir(parents=True, exist_ok=True)

    if master_p.exists():
        wb = openpyxl.load_workbook(master_p)
    else:
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        h_valid, h_err = validate_sheet_headers_for_task(ws, "Out of Route")
        if not h_valid:
            wb.close()
            raise HeaderSchemaMismatchError(h_err)
    else:
        ws = wb.create_sheet(title=sheet_name)
        if is_cartrack:
            # Cartrack 8 Columns: Col G is NB/SB, Col H is Remarks
            headers = ["#", "Route", "BusNo.", "Date", "Time", "Geofence", "NB / SB", "Remarks"]
        else:
            # Vectras 9 Columns: Col G is Zone Position, Col H is NB/SB, Col I is Remarks
            headers = ["#", "Route", "BusNo.", "Date", "Time", "Geofence", "Zone Position", "NB / SB", "Remarks"]
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            ws.cell(row=1, column=c).font = FONT_HEADER
            ws.cell(row=1, column=c).alignment = ALIGN_CENTER

    # Find last continuous index and last populated row
    last_num = 0
    last_row = 1
    for r_idx in range(ws.max_row, 1, -1):
        v = ws.cell(row=r_idx, column=1).value
        if v is not None and str(v).strip() != "":
            if last_row == 1:
                last_row = r_idx
            if isinstance(v, (int, float)):
                last_num = int(v)
                break
            elif str(v).strip().isdigit():
                last_num = int(str(v).strip())
                break
    start_idx = last_num + 1

    for r in records:
        d_raw = r.get("date", "")
        if isinstance(d_raw, str) and len(d_raw) >= 10:
            try:
                d_val = datetime.date.fromisoformat(d_raw[:10])
            except Exception:
                d_val = d_raw
        else:
            d_val = d_raw

        t_raw = r.get("time", "")
        if isinstance(t_raw, str) and len(t_raw) >= 5:
            try:
                t_val = datetime.time.fromisoformat(t_raw.strip())
            except Exception:
                t_val = t_raw
        else:
            t_val = t_raw

        if is_cartrack:
            vals = [
                start_idx, r.get("route", ""), r.get("bus_no", ""),
                d_val, t_val,
                r.get("geofence", ""), r.get("nb_sb", "") or "", r.get("remarks", "") or ""
            ]
        else:
            vals = [
                start_idx, r.get("route", ""), r.get("bus_no", ""),
                d_val, t_val,
                r.get("geofence", ""), r.get("position", "") or "",
                r.get("nb_sb", "") or "", r.get("remarks", "") or ""
            ]
        ws.append(vals)
        for c_idx in range(1, len(vals) + 1):
            cell = ws.cell(row=ws.max_row, column=c_idx)
            cell.font = FONT_DATA
            cell.border = Border()
            if is_cartrack:
                if c_idx in [1, 3, 7]:  # #, Bus No, NB/SB
                    cell.alignment = ALIGN_CENTER
                elif c_idx == 4:  # Date
                    cell.alignment = ALIGN_CENTER
                    cell.number_format = "[$-3409]dd\\-mmm\\-yy;@"
                elif c_idx == 5:  # Time
                    cell.alignment = ALIGN_CENTER
                    cell.number_format = "hh:mm\\ AM/PM"
                else:
                    cell.alignment = ALIGN_LEFT
            else:
                if c_idx in [1, 3, 8]:  # #, Bus No, NB/SB
                    cell.alignment = ALIGN_CENTER
                elif c_idx == 4:  # Date
                    cell.alignment = ALIGN_CENTER
                    cell.number_format = "[$-3409]dd\\-mmm\\-yy;@"
                elif c_idx == 5:  # Time
                    cell.alignment = ALIGN_CENTER
                    cell.number_format = "hh:mm\\ AM/PM"
                else:
                    cell.alignment = ALIGN_LEFT
        start_idx += 1

    wb.save(master_p)
    wb.close()
    return True

def build_multi_date_overspeeding_sheets(master_path: str, date_records_map: dict, fleet: str) -> list:
    """
    Creates/updates individual daily sheet tabs for each date in date_records_map.
    date_records_map: { 'Nov 20': records_20, 'Nov 21': records_21, ... }
    Authority: For Kian - System Addendum - Daily Report.docx
    """
    fleet_upper = fleet.upper()
    master_p = Path(master_path)

    # Pre-Commit Masterfile Type & Filename Guardrail (VAL-01, VAL-02, VAL-03)
    is_valid, inf_type, err_msg = validate_masterfile_for_task(fleet, "Overspeeding", master_p)
    if not is_valid:
        raise MasterfileTypeMismatchError(err_msg)

    master_p.parent.mkdir(parents=True, exist_ok=True)

    if master_p.exists():
        wb = openpyxl.load_workbook(master_p)
    else:
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

    # Headers based on fleet SOP
    if fleet_upper in ("FIVE STAR", "FS"):
        headers = [
            "#", "Remarks", "Line", "Route", "Bus No.", "Provider",
            "Date", "Time", "Place", "Speed", "Duration", "Ave. Speed",
            "Geofence", "Geofence 2", "Event Time", "Days", "NB/SB", "Coordinates"
        ]
    elif fleet_upper == "MDL":
        headers = [
            "#", "Remarks", "DriverName1", "CodeNo", "Route", "BusNo",
            "Date", "Time", "Coordinates", "Place", "Speed", "Duration",
            "NB/SB", "Remarks", "Geofence"
        ]
    elif fleet_upper in ("BTCI", "FNLT"):
        headers = [
            "#", "Remarks", "Route", "Bus No.", "Date", "Time",
            "Coordinates", "Place", "Speed", "Duration", "Way (NB / SB)", "Geofence", "Remarks"
        ]
    else:  # CISCO
        headers = [
            "#", "Remarks", "Route", "Bus No.", "Date", "Time",
            "Coordinates", "Place", "Speed", "Duration", "Geofence", "Remarks"
        ]

    created_tabs = []
    for sheet_name, records in date_records_map.items():
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(title=sheet_name)

        if fleet_upper in ("FIVE STAR", "FS"):
            merge_and_write_fs_overspeeding_sheet(ws, records)
            created_tabs.append(sheet_name)
            continue

        ws.delete_rows(1, ws.max_row + 1)
        ws.append(headers)
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER

        for row_idx, r in enumerate(records, 2):
            if fleet_upper == "MDL":
                vals = [
                    r["index"], "Overspeeding", r.get("driver_name", "") if r["is_peak"] else "",
                    r.get("code_no", "") if r["is_peak"] else "", r.get("route", ""),
                    r["bus_no"], r.get("date", ""), r.get("time", ""),
                    r.get("coords", ""), r.get("place", ""), r["speed"],
                    r["duration_str"], r.get("way", "") if r["is_peak"] else "",
                    r["geofence"], r["road_cat"]
                ]
                ws.append(vals)
                if r["is_peak"]:
                    ws.cell(row=row_idx, column=11).fill = FILL_YELLOW
                    ws.cell(row=row_idx, column=11).font = Font(name="Calibri", size=10, bold=True)
            elif fleet_upper in ("BTCI", "FNLT"):
                vals = [
                    r["index"], "Overspeeding", r.get("route", ""), r["bus_no"],
                    r.get("date", ""), r.get("time", ""), r.get("coords", ""),
                    r.get("place", ""), r["speed"], r["duration_str"],
                    r.get("way", "") if r["is_peak"] else "", r["geofence"], r["road_cat"]
                ]
                ws.append(vals)
                if r["is_peak"]:
                    ws.cell(row=row_idx, column=9).fill = FILL_YELLOW
                    ws.cell(row=row_idx, column=9).font = Font(name="Calibri", size=10, bold=True)
            else:
                vals = [
                    r["index"], "Overspeeding", r.get("route", ""), r["bus_no"],
                    r.get("date", ""), r.get("time", ""), r.get("coords", ""),
                    r.get("place", ""), r["speed"], r["duration_str"],
                    r["geofence"], r["road_cat"]
                ]
                ws.append(vals)
                if r["is_peak"]:
                    ws.cell(row=row_idx, column=9).fill = FILL_YELLOW
                    ws.cell(row=row_idx, column=9).font = Font(name="Calibri", size=10, bold=True)

            for col_idx in range(1, len(headers) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.font = FONT_DATA
                c.border = Border()  # Strict no-borders rule

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

        created_tabs.append(sheet_name)

    wb.save(master_p)
    wb.close()
    return created_tabs


def append_fs_idle_records_to_master(master_path: str, sheet_name: str, records: list, company: str = "Five Star") -> bool:
    """
    Appends cleaned Five Star Idle records into the masterfile sheet (e.g. 'Nov 18')
    strictly adhering to the 12-column layout (Cols A to L) defined in SOP v2 (Nov 27, 2026).
    Columns:
    Col A: #
    Col B: Remarks
    Col C: Line
    Col D: Route
    Col E: Bus No.
    Col F: GPS Provider
    Col G: Date
    Col H: Time
    Col I: Place
    Col J: Geofence
    Col K: Duration
    Col L: Geofence 2
    """
    master_p = Path(master_path)

    # Pre-Commit Masterfile Type & Filename Guardrail (VAL-01, VAL-02, VAL-03)
    is_valid, inf_type, err_msg = validate_masterfile_for_task(company, "Idle", master_p)
    if not is_valid:
        raise MasterfileTypeMismatchError(err_msg)

    master_p.parent.mkdir(parents=True, exist_ok=True)

    if master_p.exists() and master_p.stat().st_size > 0:
        wb = openpyxl.load_workbook(master_p)
    else:
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])

    headers = [
        "#", "Remarks", "Line", "Route", "Bus No.", "GPS Provider",
        "Date", "Time", "Place", "Geofence", "Duration", "Geofence 2"
    ]

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        h_valid, h_err = validate_sheet_headers_for_task(ws, "Idle")
        if not h_valid:
            wb.close()
            raise HeaderSchemaMismatchError(h_err)
    else:
        ws = wb.create_sheet(title=sheet_name)

    # If sheet is empty or has fewer than 1 row with headers, populate headers
    first_row_vals = [str(c.value or "").strip().lower() for c in ws[1]] if ws.max_row >= 1 else []
    has_headers = any("#" in v or "line" in v for v in first_row_vals)

    if not has_headers:
        ws.delete_rows(1, ws.max_row + 1)
        ws.append(headers)
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
        start_row = 2
    else:
        # Find next available row
        start_row = ws.max_row + 1

    for r_idx, r in enumerate(records, start_row):
        vals = [
            r.get("index", r_idx - 1),
            r.get("remarks", "Idle"),
            r.get("line", ""),
            r.get("route", ""),
            r.get("bus_no", ""),
            r.get("provider", ""),
            r.get("date", ""),
            r.get("time", ""),
            r.get("place", ""),
            r.get("geofence", ""),
            r.get("duration", ""),
            r.get("geofence_2", "")
        ]
        ws.append(vals)
        for c_idx in range(1, len(vals) + 1):
            cell = ws.cell(row=ws.max_row, column=c_idx)
            cell.font = FONT_DATA
            cell.border = Border()  # No cell borders
            if c_idx in [1, 2, 5, 6, 7, 8, 11, 12]:  # #, Remarks, Bus No, Provider, Date, Time, Duration, Geofence 2
                cell.alignment = ALIGN_CENTER
            else:
                cell.alignment = ALIGN_LEFT

    # Sequence Reset: ensure Column A is strictly numbered sequentially 1..N
    for row_num in range(2, ws.max_row + 1):
        ws.cell(row=row_num, column=1, value=row_num - 1)

    # Auto-adjust column widths
    for col in ws.columns:
        col_cells = [str(c.value or "") for c in col]
        max_len = max(len(c) for c in col_cells) if col_cells else 10
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

    wb.save(master_p)
    wb.close()
    return True

