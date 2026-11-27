import os
import re
from pathlib import Path
from dotenv import load_dotenv
from datetime import date, timedelta

BASE_DIR = Path(__file__).resolve().parent.parent.parent
load_dotenv(BASE_DIR / ".env")

# Cartrack API Configuration (Five Star)
CARTRACK_API_URL = os.getenv("CARTRACK_API_URL", "https://fleetapi-ph.cartrack.com/rest")
CARTRACK_USERNAME = os.getenv("CARTRACK_USERNAME", "PANG00002")
CARTRACK_PASSWORD = os.getenv("CARTRACK_PASSWORD", "0c077e07afbe316edc72dc15bd84b071163c4644d47bb94479d2cae8fc7d352d")

# Vectras Native User API Keys
VECTRAS_API_URL = os.getenv("VECTRAS_API_URL", "https://wtracklite2.vectras-inc.com/api/api.php")
VECTRAS_API_KEYS = {
    "FNLT": os.getenv("VECTRAS_FNLT_API_KEY", "DCEEC6D6D37D3315ECF8311D222701FB"),
    "BTCI": os.getenv("VECTRAS_BTCI_API_KEY", "B24D04BA8793DB07C754E7C9991A31F2"),
    "MDL": os.getenv("VECTRAS_MDL_API_KEY", "CA89EB96E14728240528AE3DB4DC7AFE"),
    "CISCO": os.getenv("VECTRAS_CISCO_API_KEY", "8BFA0BC1C0F672CB586C6C62D4ABDCD0")
}

# Vectras Programmatic Fallback Session Credentials
VECTRAS_BASE_URL = os.getenv("VECTRAS_BASE_URL", "https://wtracklite2.vectras-inc.com")
VECTRAS_CREDENTIALS = {
    "Five Star": {"user": os.getenv("VECTRAS_FS_USER", "fivestar"), "pass": os.getenv("VECTRAS_FS_PASS", "PangasinanfivestarGPS@2026")},
    "FS": {"user": os.getenv("VECTRAS_FS_USER", "fivestar"), "pass": os.getenv("VECTRAS_FS_PASS", "PangasinanfivestarGPS@2026")},
    "CISCO": {"user": os.getenv("VECTRAS_CISCO_USER", "luzoncisco"), "pass": os.getenv("VECTRAS_CISCO_PASS", "LCTI2012")},
    "BTCI": {"user": os.getenv("VECTRAS_BTCI_USER", "bataantransit"), "pass": os.getenv("VECTRAS_BTCI_PASS", "BataantransitGPS@2026")},
    "FNLT": {"user": os.getenv("VECTRAS_FNLT_USER", "firstnorth"), "pass": os.getenv("VECTRAS_FNLT_PASS", "FirstnorthGPS@2026")},
    "MDL": {"user": os.getenv("VECTRAS_MDL_USER", "mariadeleon"), "pass": os.getenv("VECTRAS_MDL_PASS", "MariadeleonGPS@2026")}
}

# Master Hazel Directories
DIR_HAZEL = Path(r"C:\Hazel File\Report\Overspeeding")
DIR_IDLE = Path(r"C:\Hazel File\Report\Idling")

COMPANY_DIRECTORIES = {
    "Five Star": {
        "OOR": {
            "raw": (DIR_HAZEL / "OUT OF ROUTE - FS" / "Out of Route - Portal Report" / "November 2026") if (DIR_HAZEL / "OUT OF ROUTE - FS" / "Out of Route - Portal Report").exists() else (DIR_HAZEL / "OUT OF ROUTE - FS" / "FS Out of Route - Portal Report" / "November 2026"),
            "formatting": DIR_HAZEL / "OUT OF ROUTE - FS" / "Out of Route Report - 2026"
        },
        "Overspeeding": {
            "raw": DIR_HAZEL / "OVERSPEEDING FS" / "FS Reports" / "AI Works" / "FS Overspeeding Portal 2026" / "November 2026",
            "formatting": DIR_HAZEL / "OVERSPEEDING FS" / "FS Reports" / "AI Works" / "FS Overspeeding Report" / "November 2026"
        },
        "Idle": {
            "raw": (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Portal 2026" / "November 2026") if (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Portal 2026" / "November 2026").exists() else (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Portal 2026"),
            "formatting": (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Report" / "November 2026") if (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Report" / "November 2026").exists() else (DIR_HAZEL / "IDLING REPORT - FS" / "AI Works" / "FS Idle Report")
        }
    },
    "CISCO": {
        "Overspeeding": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "CISCO Reports" / "AI REPORTS" / "Cisco Overspeeding Portal 2026" / "November",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "CISCO Reports" / "AI REPORTS" / "Cisco Overspeeding Reports"
        },
        "OOR": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "CISCO Reports" / "AI REPORTS" / "CISCO Out of Route - Portal Report",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "CISCO Reports" / "AI REPORTS" / "CISCO Out of Route Report"
        },
        "Idle": {
            "raw": DIR_IDLE / "Downloads Idling Report 2026",
            "formatting": DIR_IDLE / "Idle Report 2026"
        }
    },
    "BTCI": {
        "Overspeeding": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "BTCI Reports" / "AI Works" / "BTCI Overspeeding Portal 2026" / "November 2026",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "BTCI Reports" / "AI Works" / "BTCI Overspeeding Report" / "November 2026"
        },
        "OOR": {
            "raw": DIR_HAZEL / "OUT OF ROUTE - FS" / "BTCI Out of Route - Portal Report",
            "formatting": DIR_HAZEL / "OUT OF ROUTE - FS" / "BTCI Out of Route Report"
        },
        "Idle": {
            "raw": DIR_IDLE / "Downloads Idling Report 2026",
            "formatting": DIR_IDLE / "Idle Report 2026"
        }
    },
    "FNLT": {
        "Overspeeding": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "FNLT Reports" / "AI Works" / "FNLT Overspeeding Portal 2026" / "November 2026",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "FNLT Reports" / "AI Works" / "FNLT Overspeeding Report" / "November 2026"
        },
        "OOR": {
            "raw": DIR_HAZEL / "OUT OF ROUTE - FS" / "FNLT Out of Route - Portal Report",
            "formatting": DIR_HAZEL / "OUT OF ROUTE - FS" / "FNLT Out of Route Report"
        },
        "Idle": {
            "raw": DIR_IDLE / "Downloads Idling Report 2026",
            "formatting": DIR_IDLE / "Idle Report 2026"
        }
    },
    "MDL": {
        "Overspeeding": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "MDL Reports" / "AI Works" / "MDL Overspeeding Portal 2026" / "November 2026",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "NB & SB Route" / "MDL Reports" / "AI Works" / "MDL Overspeeding Report" / "November 2026"
        },
        "OOR": {
            "raw": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "MDL Reports" / "Out_of_route" / "OFR Portal Report",
            "formatting": DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "MDL Reports" / "Out_of_route" / "OFR Report"
        },
        "Idle": {
            "raw": DIR_IDLE / "Downloads Idling Report 2026",
            "formatting": DIR_IDLE / "Idle Report 2026"
        }
    }
}

# Standard Active Fleet Size (Verified with Live Cartrack API and Vectras)
DEFAULT_FLEET_SIZES = {
    "Five Star": 544,
    "CISCO": 109,
    "BTCI": 135,
    "FNLT": 210,
    "MDL": 45
}

FLEET_SIZE_DETAILS = {
    "Five Star": {"total": 544, "cartrack": 296, "vectras": 248},
    "CISCO": {"total": 109, "cartrack": 0, "vectras": 109},
    "BTCI": {"total": 135, "cartrack": 0, "vectras": 135},
    "FNLT": {"total": 210, "cartrack": 0, "vectras": 210},
    "MDL": {"total": 45, "cartrack": 0, "vectras": 45}
}

# Default Starting Report Ranges per Company
DEFAULT_STARTING_RANGES = {
    "CISCO": "Nov 19–25, 2026",
    "BTCI": "Nov 18–24, 2026",
    "FNLT": "Nov 18–24, 2026",
    "MDL": "Nov 18–24, 2026",
    "Five Star": "Nov 19–25, 2026"
}

# Driver Masterlist File
DRIVERS_MASTER_FILE = DIR_HAZEL / "FNLT-BATAAN-MDL-CISCO" / "ALL Bus Group Assigned Bus" / "Drivers Name_FNLT-BTC-MDL - Nov.xlsx"

# Checkpoint Constants
SFDO_LA_UNION_COORDS = (16.627353, 120.317670)

MONTHS_MAP = {
    'jan': 1, 'january': 1,
    'feb': 2, 'february': 2,
    'mar': 3, 'march': 3,
    'apr': 4, 'april': 4,
    'may': 5,
    'jun': 6, 'june': 6,
    'jul': 7, 'july': 7,
    'aug': 8, 'august': 8,
    'sep': 9, 'september': 9,
    'oct': 10, 'october': 10,
    'nov': 11, 'november': 11,
    'dec': 12, 'december': 12
}

def parse_filename_date_interval(filename: str) -> tuple[date, date] | None:
    """
    Universal Filename Interval Parser (Authority: Addendum v2, Nov 27, 2026).
    Extracts (start_date, end_date) from 7-day weekly workbook filenames regardless of:
    - Same-month range: 'November 18-24, 2026'
    - Implicit next-month range: 'November 25-01, 2026' (rolls end month to December)
    - Explicit next-month range: 'November 25 - Dec 01, 2026' or 'November 25 - December 01, 2026'
    - Spacing around hyphens, casing, or trailing suffixes like '-AI', '(1)', etc.
    """
    name = str(filename or "")
    if name.startswith("~$") or "ORIG" in name:
        return None

    # Format A: Explicit two-month pattern (e.g., 'November 25 - Dec 01, 2026')
    mA = re.search(r"([A-Za-z]+)\s+(\d{1,2})\s*-\s*([A-Za-z]+)\s+(\d{1,2}),?\s*(\d{4})", name)
    if mA:
        m1_str, s_day = mA.group(1).lower()[:3], int(mA.group(2))
        m2_str, e_day = mA.group(3).lower()[:3], int(mA.group(4))
        yr = int(mA.group(5))
        m1 = MONTHS_MAP.get(m1_str)
        m2 = MONTHS_MAP.get(m2_str)
        if m1 and m2:
            try:
                yr2 = yr + 1 if m2 < m1 else yr
                return date(yr, m1, s_day), date(yr2, m2, e_day)
            except ValueError:
                pass

    # Format B: Single-month prefix pattern (e.g., 'November 18-24, 2026' or 'November 25-01, 2026')
    mB = re.search(r"([A-Za-z]+)\s+(\d{1,2})\s*-\s*(\d{1,2}),?\s*(\d{4})", name)
    if mB:
        m1_str, s_day, e_day, yr = mB.group(1).lower()[:3], int(mB.group(2)), int(mB.group(3)), int(mB.group(4))
        m1 = MONTHS_MAP.get(m1_str)
        if m1:
            try:
                d_start = date(yr, m1, s_day)
                if e_day >= s_day:
                    d_end = date(yr, m1, e_day)
                else:
                    m2 = 1 if m1 == 12 else m1 + 1
                    yr2 = yr + 1 if m1 == 12 else yr
                    d_end = date(yr2, m2, e_day)
                return d_start, d_end
            except ValueError:
                pass

    return None

def resolve_weekly_masterfile(company: str, target_date: date) -> Path:
    """
    Scans the formatting directory for an existing masterfile whose date range covers target_date.
    Authority: System Development Addendum v2 (Nov 27, 2026).
    Uses Universal Filename Interval Parser to match both explicit/implicit cross-month
    and same-month formats regardless of spacing or '-AI' suffixes.
    Only if no existing workbook covers target_date will it generate a new weekly file.
    """
    comp_upper = company.upper()
    fmt_dir = COMPANY_DIRECTORIES.get(company, {}).get("Overspeeding", {}).get("formatting", DIR_HAZEL)

    # 1. Prioritize scanning existing weekly masterfiles covering target_date
    if fmt_dir.exists():
        candidates = []
        for f in fmt_dir.glob("*.xlsx"):
            interval = parse_filename_date_interval(f.name)
            if interval:
                d_start, d_end = interval
                if d_start <= target_date <= d_end:
                    candidates.append((d_start, d_end, f))

        if candidates:
            # Sort candidates by earliest start_date to maintain stable primary cycle
            candidates.sort(key=lambda x: (x[0], x[1]))
            return candidates[0][2]

    # 2. If target_date is not covered by any existing file, generate new rolling 7-day cycle
    yr = target_date.year
    m_abbr = target_date.strftime("%b")
    m_full = target_date.strftime("%B")
    
    cycle_start = target_date
    cycle_end = target_date + timedelta(days=6)
    
    s_d = cycle_start.strftime("%d")
    e_d = cycle_end.strftime("%d")

    # If cycle spans across months, use explicit or clean cross-month label
    if cycle_end.month != cycle_start.month:
        date_span = f"{m_full} {s_d} - {cycle_end.strftime('%b')} {e_d}, {yr}"
    else:
        date_span = f"{m_full} {s_d}-{e_d}, {yr}"

    if comp_upper == "CISCO":
        filename = f"SQBLI & LCTI OS_{date_span}.xlsx"
    elif comp_upper == "BTCI":
        filename = f"BTCI OS Report from {date_span}-AI.xlsx"
    elif comp_upper == "FNLT":
        filename = f"FNLT OS Report from {date_span}.xlsx"
    elif comp_upper == "MDL":
        filename = f"MDL OS Report from {date_span}.xlsx"
    elif comp_upper in ("FIVE STAR", "FS"):
        filename = f"FS OS Report from {date_span}-AI.xlsx"
    else:
        filename = f"{company} OS Report_{date_span}.xlsx"

    return fmt_dir / filename

def resolve_target_masterfile(company: str, task: str, target_date: date) -> Path:
    """
    Resolves the destination masterfile for Overspeeding (weekly 7-day rolling),
    Out of Route (monthly consolidated report), or Idle reports.
    """
    if task == "Overspeeding":
        return resolve_weekly_masterfile(company, target_date)
    elif task == "Idle":
        fmt_dir = COMPANY_DIRECTORIES.get(company, {}).get("Idle", {}).get("formatting", DIR_IDLE)
        m_full = target_date.strftime("%B")
        
        # 1. Check existing weekly masterfiles in formatting directory covering target_date
        if fmt_dir.exists():
            candidates = []
            for f in fmt_dir.glob("*.xlsx"):
                if f.name.startswith("~$") or "ORIG" in f.name:
                    continue
                interval = parse_filename_date_interval(f.name)
                if interval:
                    d_start, d_end = interval
                    if d_start <= target_date <= d_end:
                        candidates.append((d_start, d_end, f))
            if candidates:
                candidates.sort(key=lambda x: (x[0], x[1]))
                return candidates[0][2]

            # 2. Check for month-based filename
            for f in fmt_dir.glob("*.xlsx"):
                if f.name.startswith("~$") or "ORIG" in f.name:
                    continue
                if m_full.lower() in f.name.lower():
                    return f

        # 3. Default to weekly span filename
        cycle_start = target_date
        cycle_end = target_date + timedelta(days=6)
        s_d = cycle_start.strftime("%d")
        e_d = cycle_end.strftime("%d")
        yr = target_date.year
        if cycle_end.month != cycle_start.month:
            date_span = f"{m_full} {s_d} - {cycle_end.strftime('%b')} {e_d}, {yr}"
        else:
            date_span = f"{m_full} {s_d}-{e_d}, {yr}"

        if company in ("Five Star", "FS"):
            filename = f"FS Idle Report from {date_span}-AI.xlsx"
        else:
            filename = f"{company} Idle Report_{m_full}.xlsx"
        return fmt_dir / filename
    else:
        # Out of Route (OOR)
        fmt_dir = COMPANY_DIRECTORIES.get(company, {}).get("OOR", {}).get("formatting", DIR_HAZEL)
        m_full = target_date.strftime("%B")
        if company == "Five Star":
            filename = f"Out of Route Report_{m_full}.xlsx"
        elif company == "CISCO":
            filename = f"CISCO OFR Report_{m_full}.xlsx"
        elif company == "MDL":
            filename = f"MDL OFR Report_{m_full}.xlsx"
        else:
            filename = f"{company} OFR Report_{m_full}.xlsx"

        # Check if existing file exists in directory
        if fmt_dir.exists():
            for f in fmt_dir.glob("*.xlsx"):
                if f.name.startswith("~$") or "ORIG" in f.name:
                    continue
                if m_full.lower() in f.name.lower():
                    return f

        return fmt_dir / filename


# =========================================================================
# SYSTEM ADDENDUM v3: PRE-COMMIT MASTERFILE & FILENAME VALIDATION GUARDRAIL
# Authority: For Kian & Axcel - System Addendum v3 (Nov 27, 2026)
# Rules: VAL-01, VAL-02, VAL-03
# =========================================================================

def infer_report_type_from_filename(filename: str) -> str:
    """
    Infers whether a given filename belongs to 'Idle', 'Overspeeding', or 'Out of Route'.
    Authority: System Addendum v3 (Nov 27, 2026).
    """
    fn = str(filename or "").lower()
    
    # Check Idle first
    if "idle" in fn or "idling" in fn:
        return "Idle"
        
    # Check Out of Route / OFR / OOR
    if "out of route" in fn or "out_of_route" in fn or re.search(r'(?i)\b(ofr|oor)\b', fn):
        return "Out of Route"
        
    # Check Overspeeding / OS
    if "overspeeding" in fn or re.search(r'(?i)(?:^|[\s_\-])os(?:[\s_\-\.]|$)', fn):
        return "Overspeeding"
        
    return "Unknown"

def validate_masterfile_for_task(company: str, task: str, target_file_path: str | Path) -> tuple[bool, str, str]:
    """
    Two-way validation gate comparing (A) active UI module / task and (B) target destination workbook filename.
    Authority: System Addendum v3, VAL-01, VAL-02, VAL-03 (Nov 27, 2026).
    
    Returns:
        (is_valid, inferred_type, error_message)
    """
    p = Path(target_file_path)
    fn = p.name
    fn_lower = fn.lower()
    inferred_type = infer_report_type_from_filename(fn)
    
    norm_task = "Out of Route" if task in ("OOR", "OFR", "Out of Route") else task
    
    # 1. Module-Specific Token Matching (VAL-01, VAL-02)
    if norm_task == "Overspeeding":
        # Must contain 'Overspeeding' or standalone 'OS'
        has_os = ("overspeeding" in fn_lower) or bool(re.search(r'(?i)(?:^|[\s_\-])os(?:[\s_\-\.]|$)', fn))
        has_forbidden_idle = ("idle" in fn_lower) or ("idling" in fn_lower)
        has_forbidden_oor = ("out of route" in fn_lower) or ("out_of_route" in fn_lower) or bool(re.search(r'(?i)\b(ofr|oor)\b', fn))
        
        if has_forbidden_idle or (not has_os and inferred_type == "Idle"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Overspeeding], but target file [{fn}] "
                f"belongs to [Idle]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Idle", err
            
        if has_forbidden_oor or (not has_os and inferred_type == "Out of Route"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Overspeeding], but target file [{fn}] "
                f"belongs to [Out of Route]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Out of Route", err
            
        if not has_os:
            err = (
                f"Masterfile Type Mismatch: Active module is [Overspeeding], but target file [{fn}] "
                f"does not contain required 'Overspeeding' or 'OS' identifier."
            )
            return False, inferred_type, err

    elif norm_task == "Idle":
        # Must contain 'Idle' or 'Idling'
        has_idle = ("idle" in fn_lower) or ("idling" in fn_lower)
        has_forbidden_os = ("overspeeding" in fn_lower) or bool(re.search(r'(?i)(?:^|[\s_\-])os(?:[\s_\-\.]|$)', fn))
        has_forbidden_oor = ("out of route" in fn_lower) or ("out_of_route" in fn_lower) or bool(re.search(r'(?i)\b(ofr|oor)\b', fn))
        
        if has_forbidden_os or (not has_idle and inferred_type == "Overspeeding"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Idle], but target file [{fn}] "
                f"belongs to [Overspeeding]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Overspeeding", err
            
        if has_forbidden_oor or (not has_idle and inferred_type == "Out of Route"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Idle], but target file [{fn}] "
                f"belongs to [Out of Route]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Out of Route", err
            
        if not has_idle:
            err = (
                f"Masterfile Type Mismatch: Active module is [Idle], but target file [{fn}] "
                f"does not contain required 'Idle' or 'Idling' identifier."
            )
            return False, inferred_type, err

    elif norm_task == "Out of Route":
        # Must contain 'Out of Route', 'OFR', or 'OOR'
        has_oor = ("out of route" in fn_lower) or ("out_of_route" in fn_lower) or bool(re.search(r'(?i)\b(ofr|oor)\b', fn))
        has_forbidden_os = ("overspeeding" in fn_lower) or bool(re.search(r'(?i)(?:^|[\s_\-])os(?:[\s_\-\.]|$)', fn))
        has_forbidden_idle = ("idle" in fn_lower) or ("idling" in fn_lower)
        
        if has_forbidden_os or (not has_oor and inferred_type == "Overspeeding"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Out of Route], but target file [{fn}] "
                f"belongs to [Overspeeding]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Overspeeding", err
            
        if has_forbidden_idle or (not has_oor and inferred_type == "Idle"):
            err = (
                f"Masterfile Type Mismatch: Active module is [Out of Route], but target file [{fn}] "
                f"belongs to [Idle]. Operation blocked to prevent wrong data transposition."
            )
            return False, "Idle", err
            
        if not has_oor:
            err = (
                f"Masterfile Type Mismatch: Active module is [Out of Route], but target file [{fn}] "
                f"does not contain required 'Out of Route', 'OFR', or 'OOR' identifier."
            )
            return False, inferred_type, err

    # 2. Company Prefix Cross-Check (VAL-03)
    comp_kws = {
        "CISCO": ["CISCO", "LCTI", "SQBLI", "SQLBI"],
        "Five Star": ["FIVE STAR", "FIVESTAR", "_FS", "-FS", " FS", "FS "],
        "BTCI": ["BTCI", "BATAAN"],
        "FNLT": ["FNLT", "FIRST NORTH"],
        "MDL": ["MDL", "MARIA DE LEON"]
    }
    
    fn_upper = fn.upper()
    
    # Check if target filename matches other companies
    for other_comp, kws in comp_kws.items():
        if other_comp != company and any(k in fn_upper for k in kws):
            # Special case for Five Star where FS is also checked
            if company in ("Five Star", "FS") and other_comp in ("Five Star", "FS"):
                continue
            err = (
                f"Company Masterfile Mismatch: Active company is [{company}], but target file [{fn}] "
                f"contains identifiers for [{other_comp}]. Operation blocked to prevent cross-company contamination."
            )
            return False, inferred_type, err

    return True, inferred_type, ""

