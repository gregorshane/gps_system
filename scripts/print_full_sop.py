import zipfile
import xml.etree.ElementTree as ET
import sys
import os

docx_path = r"C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FNLT - BTCI OS REPORT\SOP BTCI\SOP_BTCI_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx"

with zipfile.ZipFile(docx_path) as z:
    with z.open("word/document.xml") as f:
        tree = ET.fromstring(f.read())

ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

all_lines = []
for p in tree.iter(f"{{{ns['w']}}}p"):
    texts = [node.text for node in p.iter(f"{{{ns['w']}}}t") if node.text]
    line = "".join(texts).strip()
    if line:
        all_lines.append(line)

print("=" * 80)
print("FULL TEXT OF UPDATED BTCI SOP (11/19/2026)")
print("=" * 80)
for idx, line in enumerate(all_lines, 1):
    print(f"{idx:3d}: {line}")
