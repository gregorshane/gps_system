# Clean OFR Reports and Fill Out‑of‑Route Report
# ------------------------------------------------
# Language: Python 3 (requires pandas and openpyxl)
# This script processes the newest daily OFR Excel files (Vectras and Cartrack)
# and appends the relevant data to the monthly Out‑of‑Route report.

import os
import re
import pandas as pd
from datetime import datetime

# ---------------------------------------------------------------------
# USER CONFIGURATION – adjust if needed
# ---------------------------------------------------------------------
# Folder where the daily portal reports are stored (October 2026)
PORTAL_REPORT_DIR = r"C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\October 2026"

# Path to the monthly Out‑of‑Route report (formatting file)
OUT_OF_ROUTE_REPORT = r"C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route Report - 2026\\Out of route report_October 2026.xlsx"

# Log file that records which dates have already been processed
PROCESSED_LOG = os.path.join(os.path.dirname(OUT_OF_ROUTE_REPORT), "processed_days.log")

# ---------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------
def read_processed_log():
    """Return a set of dates (YYYY‑MM‑DD) that have already been processed."""
    if not os.path.exists(PROCESSED_LOG):
        return set()
    with open(PROCESSED_LOG, "r", encoding="utf-8") as f:
        return {line.strip() for line in f if line.strip()}

def write_processed_log(date_str):
    with open(PROCESSED_LOG, "a", encoding="utf-8") as f:
        f.write(date_str + "\n")

def newest_report_file():
    """Find the newest .xlsx or .xls file in the portal report folder.
    The function picks the file with the latest modification timestamp.
    """
    files = [f for f in os.listdir(PORTAL_REPORT_DIR) if f.lower().endswith(('.xlsx', '.xls'))]
    if not files:
        raise FileNotFoundError("No Excel files found in portal report directory.")
    files.sort(key=lambda f: os.path.getmtime(os.path.join(PORTAL_REPORT_DIR, f)), reverse=True)
    return os.path.join(PORTAL_REPORT_DIR, files[0])

def split_object(obj):
    """Split a string like 'ROUTE 123' into (route_text, body_number)."""
    match = re.search(r"(.*?)(\d+)", str(obj))
    if not match:
        return (str(obj).strip(), "")
    route = match.group(1).strip()
    number = match.group(2).lstrip('0')
    return route, number

def split_datetime(dt):
    """Return (date_str, time_str) from a datetime-like value.
    Output format: YYYY‑MM‑DD and HH:MM:SS.
    """
    dt = pd.to_datetime(dt)
    return dt.strftime('%Y-%m-%d'), dt.strftime('%H:%M:%S')

# ---------------------------------------------------------------------
# MAIN PROCESSING
# ---------------------------------------------------------------------
def process_latest_ofr():
    processed_dates = read_processed_log()
    latest_file = newest_report_file()
    print(f"Processing file: {latest_file}")

    # Infer report date from filename (looks for YYYY‑MM‑DD)
    date_match = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(latest_file))
    if not date_match:
        raise ValueError("Cannot determine report date from filename.")
    report_date = date_match.group(1)
    if report_date in processed_dates:
        print(f"Date {report_date} already processed – skipping.")
        return

    # Load the portal workbook (two sheets expected)
    portal_wb = pd.ExcelFile(latest_file)
    df_vec = portal_wb.parse('OFR-Vec')
    df_car = portal_wb.parse('OFR-Car')

    # ---------- Part 1 – Vectras (OFR-Vec → Oct Vec Summ) ----------
    vec_needed = ['Object', 'Zone In', 'Zone Name', 'Zone Position']
    df_vec = df_vec[vec_needed].copy()
    df_vec[['Route', 'BodyNumber']] = df_vec['Object'].apply(lambda x: pd.Series(split_object(x)))
    df_vec[['Date', 'Time']] = df_vec['Zone In'].apply(lambda x: pd.Series(split_datetime(x)))
    df_vec_out = df_vec.rename(columns={
        'Route': 'B',
        'BodyNumber': 'C',
        'Date': 'D',
        'Time': 'E',
        'Zone Name': 'F',
        'Zone Position': 'G'
    })[['B','C','D','E','F','G']]

    # ---------- Part 2 – Cartrack (OFR-Car → Oct Car Summ) ----------
    # Keep only rows where Geofence Name is not empty (out‑of‑route groups)
    df_car = df_car[df_car['Geofence Name'].notna()]
    car_needed = ['Description', 'Arrival Time', 'Geofence Name']
    df_car = df_car[car_needed].copy()
    df_car[['Route', 'BodyNumber']] = df_car['Description'].apply(lambda x: pd.Series(split_object(x)))
    df_car[['Date', 'Time']] = df_car['Arrival Time'].apply(lambda x: pd.Series(split_datetime(x)))
    df_car_out = df_car.rename(columns={
        'Route': 'B',
        'BodyNumber': 'C',
        'Date': 'D',
        'Time': 'E',
        'Geofence Name': 'F'
    })[['B','C','D','E','F']]

    # ---------- Append to monthly Out‑of‑Route workbook ----------
    writer = pd.ExcelWriter(OUT_OF_ROUTE_REPORT, engine='openpyxl', mode='a', if_sheet_exists='overlay')
    vec_sheet = 'Oct Vec Summ'
    car_sheet = 'Oct Car Summ'
    existing_vec = pd.read_excel(OUT_OF_ROUTE_REPORT, sheet_name=vec_sheet)
    existing_car = pd.read_excel(OUT_OF_ROUTE_REPORT, sheet_name=car_sheet)
    combined_vec = pd.concat([existing_vec, df_vec_out], ignore_index=True)
    combined_car = pd.concat([existing_car, df_car_out], ignore_index=True)
    combined_vec.sort_values(by=['B','C','D','E'], inplace=True)
    combined_car.sort_values(by=['B','C','D','E'], inplace=True)
    combined_vec.to_excel(writer, sheet_name=vec_sheet, index=False)
    combined_car.to_excel(writer, sheet_name=car_sheet, index=False)
    writer.save()

    write_processed_log(report_date)
    print(f"Finished processing {report_date} and updated the monthly report.")

if __name__ == "__main__":
    process_latest_ofr()
