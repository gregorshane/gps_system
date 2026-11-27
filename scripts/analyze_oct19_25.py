import zipfile
import xml.etree.ElementTree as ET

pptx_path = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\October 2026\PowerPoints\Weekly Report from Oct 19-25, 2026.pptx"

with zipfile.ZipFile(pptx_path, 'r') as z:
    for sidx in range(2, 7):
        tree = ET.fromstring(z.read(f'ppt/slides/slide{sidx}.xml'))
        ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main', 'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        print(f"\n=== SLIDE {sidx} ===")
        shapes = tree.findall('.//p:sp', ns)
        for i, sp in enumerate(shapes):
            txt = ' '.join(sp.itertext()).strip()
            xfrm = sp.find('.//a:xfrm', ns)
            off = xfrm.find('a:off', ns) if xfrm is not None else None
            ext = xfrm.find('a:ext', ns) if xfrm is not None else None
            pos = (off.attrib.get('x'), off.attrib.get('y')) if off is not None else None
            dims = (ext.attrib.get('cx'), ext.attrib.get('cy')) if ext is not None else None
            print(f"  Shape {i} [pos={pos}, dims={dims}]: '{txt[:100]}'")
