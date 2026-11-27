import zipfile
import xml.etree.ElementTree as ET

pptx_path = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints\Weekly Report from Nov 02-08, 2026-AI.pptx"

with zipfile.ZipFile(pptx_path, 'r') as z:
    slide_names = [f for f in z.namelist() if f.startswith('ppt/slides/slide') and f.endswith('.xml')]
    slide_names.sort(key=lambda x: int(''.join(filter(str.isdigit, x.split('/')[-1]))))
    print(f"Total slides: {len(slide_names)}")
    
    for sidx, sname in enumerate(slide_names, 1):
        tree = ET.fromstring(z.read(sname))
        texts = []
        for elem in tree.iter():
            if elem.tag.endswith('}t') and elem.text and elem.text.strip():
                texts.append(elem.text.strip())
        print(f"\n=== SLIDE {sidx} ({sname}) ===")
        print("Text count:", len(texts))
        for t in texts:
            print("  -", t)
            
        # Check rels for charts
        rels_name = sname.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels'
        if rels_name in z.namelist():
            rtree = ET.fromstring(z.read(rels_name))
            for rel in rtree:
                target = rel.attrib.get('Target', '')
                if 'chart' in target:
                    print("  Embedded Chart:", target)
