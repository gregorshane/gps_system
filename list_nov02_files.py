import os, json, sys
source_folder = r"C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026"
if not os.path.isdir(source_folder):
    print('Source folder not found')
    sys.exit(1)
files = [f for f in os.listdir(source_folder) if os.path.isfile(os.path.join(source_folder, f))]
# Filter for files that likely belong to Nov 02 (contain '02' or '2026-11-02')
filtered = [f for f in files if '02' in f or '2026-11-02' in f]
print(json.dumps({"all": files, "nov02": filtered}, indent=2))
