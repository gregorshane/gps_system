import zipfile
import xml.etree.ElementTree as ET

pptx_path = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints\Weekly Report from Nov 02-08, 2026-AI.pptx"

with zipfile.ZipFile(pptx_path, 'r') as z:
    for cnum in range(1, 8):
        cname = f'ppt/charts/chart{cnum}.xml'
        tree = ET.fromstring(z.read(cname))
        ns = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart', 'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        
        titles = []
        for t in tree.findall('.//c:title', ns):
            titles.append(' '.join([x.text for x in t.iter() if x.text and x.text.strip()]))
            
        print(f"\n================ CHART {cnum} (Slide {cnum+1}) ================")
        print("Title:", titles)
        
        for sidx, ser in enumerate(tree.findall('.//c:ser', ns)):
            tx_elem = ser.find('.//c:tx//c:v', ns)
            sname = tx_elem.text if tx_elem is not None else f"Series {sidx}"
            
            cat_pts = ser.findall('.//c:cat//c:pt', ns)
            cats = [p.find('c:v', ns).text for p in cat_pts if p.find('c:v', ns) is not None]
            
            val_pts = ser.findall('.//c:val//c:pt', ns)
            vals = [p.find('c:v', ns).text for p in val_pts if p.find('c:v', ns) is not None]
            
            print(f"  Series '{sname}':")
            if cats:
                print(f"    Categories ({len(cats)}): {cats}")
            print(f"    Values ({len(vals)}): {vals}")
