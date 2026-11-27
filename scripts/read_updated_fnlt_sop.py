import zipfile
import xml.etree.ElementTree as ET
import sys
import os

docx_path = r"C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FNLT - BTCI OS REPORT\SOP FNLT\SOP_FNLT_Telemetry_Peak_Speed_and_NBSB_Direction_Guide_Complete_11192026.docx"

if not os.path.exists(docx_path):
    print(f"Error: {docx_path} does not exist.")
    sys.exit(1)

with zipfile.ZipFile(docx_path) as z:
    with z.open("word/document.xml") as f:
        tree = ET.fromstring(f.read())

ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

paragraphs = []
for p in tree.iter(f"{{{ns['w']}}}p"):
    texts = [node.text for node in p.iter(f"{{{ns['w']}}}t") if node.text]
    line = "".join(texts).strip()
    if line:
        paragraphs.append(line)

print(f"Total Paragraphs: {len(paragraphs)}\n")
for i, p in enumerate(paragraphs, 1):
    print(f"[{i:03d}] {p}")
