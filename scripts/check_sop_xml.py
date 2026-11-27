import docx
import zipfile
import xml.etree.ElementTree as ET

docx_path = r'C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\CISCO OVERSPEEDING\SOP_CISCO_End_to_End_Overspeeding_Workflow_11162026.docx'

with zipfile.ZipFile(docx_path) as z:
    for name in z.namelist():
        if name.endswith('.xml'):
            content = z.read(name)
            root = ET.fromstring(content)
            texts = [node.text for node in root.iter() if node.text]
            full_str = ' '.join(texts)
            for term in ['1 min', 'minute', 'below', 'purge', 'delete', 'phase 2']:
                if term in full_str.lower():
                    print(f'Found "{term}" in {name}')

print("\n--- Inspecting word/document.xml all paragraphs & tables with page-like structure ---")
doc = docx.Document(docx_path)
for p_idx, p in enumerate(doc.paragraphs):
    print(f"P{p_idx:02d}: {p.text}")

print("\n--- Tables ---")
for t_idx, t in enumerate(doc.tables):
    print(f"--- Table {t_idx} ---")
    for r_idx, r in enumerate(t.rows):
        row_str = " | ".join(c.text.strip().replace('\n', ' ') for c in r.cells)
        print(f"  R{r_idx}: {row_str}")
