import subprocess, csv, io

try:
    out = subprocess.check_output(['tasklist', '/v', '/fo', 'csv']).decode('latin1', errors='ignore')
    reader = csv.reader(io.StringIO(out))
    header = next(reader)
    print("Columns:", header)
    for row in reader:
        if len(row) >= 9:
            pname, pid, wtitle = row[0], row[1], row[8]
            if any(k in pname.lower() or k in wtitle.lower() for k in ['excel', 'fnlt', 'report', 'wps', 'office', 'sheet', 'calc', 'et']):
                print(f"PID {pid:6}: {pname:25} | Title: {wtitle}")
except Exception as e:
    print("Error:", e)
