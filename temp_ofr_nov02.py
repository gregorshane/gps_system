import pandas as pd, os, sys
src_path = r'C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026\OFR - Nov 02 Vec.xls'
out_dir = r'C:\Users\USER\Desktop\AIBrain\02-Journal\Daily BAU Reports\Out of Route (OFR)'
os.makedirs(out_dir, exist_ok=True)
out_path = os.path.join(out_dir, '2026-11-02 - Daily Out of Route Report.md')
# Read first sheet
try:
    df = pd.read_excel(src_path, engine='xlrd')
except Exception as e:
    print('Error reading Excel:', e)
    sys.exit(1)
# Select columns B-G (1-indexed columns 2-7)
selected = df.iloc[:, 1:7].copy()
# Rename columns for readability
selected.columns = [f'Col{chr(66+i)}' for i in range(selected.shape[1])]
# Sort by first four columns if they exist
sort_cols = selected.columns[:4]
selected = selected.sort_values(by=list(sort_cols)).reset_index(drop=True)
# Convert to markdown table
try:
    md_table = selected.to_markdown(index=False)
except Exception:
    # fallback simple conversion
    md_table = selected.to_string(index=False)
content = f"# Daily Out of Route Report for 2026-11-02\n\n{md_table}\n"
with open(out_path, 'w', encoding='utf-8') as f:
    f.write(content)
print('Report written to', out_path)
