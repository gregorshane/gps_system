"""
Process Weekly Fleet Telemetry PowerPoint for Oct 19-25, 2026 - Five Star Dedicated
Implements SOP Version 3.0 (Weekly_Report_PowerPoint_SOP_version 03.docx)
Inserts bottom text-box insights with data verification and external weather context.
"""

import os
import shutil
import zipfile
import xml.etree.ElementTree as ET

PPTX_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\October 2026\PowerPoints\Weekly Report from Oct 19-25, 2026.pptx"
BACKUP_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\October 2026\PowerPoints\Weekly Report from Oct 19-25, 2026.backup_pre_ai.pptx"

# Register OpenXML Namespaces
ET.register_namespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
ET.register_namespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

INSIGHTS = {
    2: [
        "Overall fleet overspeeding incidents dropped by 23.0% (from 61.0K to 47.0K), driven by substantial declines across both expressway and provincial road networks during this period.",
        "However, expressway operations remained the primary contributor, accounting for 81.2% (38.2K) of weekly violations despite a 20.0% reduction from 47.7K, while provincial road incidents fell 33.2% (from 13.0K to 8.7K) as adverse weather and localized flooding curtailed travel speeds."
    ],
    3: [
        "Fleet-wide behavioral frequency showed widespread improvement per trip across nearly all sectors; however, Cagayan Line (16.16) and Western Line (12.92) remained the highest incident producers per trip, while San Isidro was the lone division recording a per-trip increase from 5.68 to 7.13."
    ],
    4: [
        "Weekly volume remained concentrated in key Northern Luzon routes, with Dagupan Line serving as top contributor at 29.4% (13.8K) and Western Line following at 21.6% (10.1K), jointly representing 50.9% of total fleet occurrences.",
        "Persistent recurring incidence was heavily concentrated along the SCTEX–TPLEX corridor, particularly segments from SCTEX Mabalacat Pampanga connecting through TPLEX Victoria and Rosales."
    ],
    5: [
        "Day-to-day operations deviated significantly from typical weekend surges due to Severe Tropical Storm Kristine. While Monday and Tuesday maintained high volumes (8.8K and 8.4K), severe incident drops occurred on Wednesday (5.0K) and Friday–Saturday (4.9K and 5.4K) as storm landfall, heavy rainfall, and trip cancellations suppressed normal weekend highway speeds."
    ],
    6: [
        "Time-of-day distribution maintained a pronounced midday peak, with operations between 10:00 AM and 5:00 PM accounting for 39.3% (18.5K out of 47.0K total incidents). Highest violation density clustered specifically between 12:00 PM and 3:00 PM, reflecting peak transit schedules and highway conditions between terminal departures."
    ]
}

def create_tx_body(bullets):
    txBody = ET.Element(f'{{{P_NS}}}txBody')
    ET.SubElement(txBody, f'{{{A_NS}}}bodyPr', {'rtlCol': '0', 'anchor': 'ctr'})
    ET.SubElement(txBody, f'{{{A_NS}}}lstStyle')
    
    for b_text in bullets:
        p = ET.SubElement(txBody, f'{{{A_NS}}}p')
        pPr = ET.SubElement(p, f'{{{A_NS}}}pPr', {'marL': '285750', 'indent': '-285750', 'algn': 'just'})
        ET.SubElement(pPr, f'{{{A_NS}}}buFont', {'typeface': 'Arial', 'panose': '020B0604020202020204', 'pitchFamily': '34', 'charset': '0'})
        ET.SubElement(pPr, f'{{{A_NS}}}buChar', {'char': '•'})
        
        r = ET.SubElement(p, f'{{{A_NS}}}r')
        rPr = ET.SubElement(r, f'{{{A_NS}}}rPr', {'lang': 'en-US', 'dirty': '0'})
        ET.SubElement(rPr, f'{{{A_NS}}}latin', {'typeface': 'Helvetica Neue', 'panose': '02000503040000020004', 'pitchFamily': '50', 'charset': '-52'})
        t = ET.SubElement(r, f'{{{A_NS}}}t')
        t.text = b_text
        
        endParaRPr = ET.SubElement(p, f'{{{A_NS}}}endParaRPr', {'lang': 'en-US', 'dirty': '0'})
        ET.SubElement(endParaRPr, f'{{{A_NS}}}latin', {'typeface': 'Helvetica Neue', 'panose': '02000503040000020004', 'pitchFamily': '50', 'charset': '-52'})
        
    return txBody

def update_presentation():
    if not os.path.exists(BACKUP_PATH):
        shutil.copy2(PPTX_PATH, BACKUP_PATH)
        print(f"Safety backup created at: {BACKUP_PATH}")
    else:
        print(f"Backup already exists at: {BACKUP_PATH}")
        
    temp_pptx = PPTX_PATH + ".temp"
    
    with zipfile.ZipFile(PPTX_PATH, 'r') as zin, zipfile.ZipFile(temp_pptx, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            content = zin.read(item.filename)
            
            # Check if this file is one of the slides 2-6
            is_target_slide = False
            for sidx in range(2, 7):
                if item.filename == f'ppt/slides/slide{sidx}.xml':
                    is_target_slide = True
                    tree = ET.fromstring(content)
                    ns = {'p': P_NS, 'a': A_NS}
                    
                    # Locate bottom text box
                    updated = False
                    for sp in tree.findall('.//p:sp', ns):
                        xfrm = sp.find('.//a:xfrm', ns)
                        if xfrm is not None:
                            off = xfrm.find('a:off', ns)
                            ext = xfrm.find('a:ext', ns)
                            if off is not None and ext is not None:
                                y = int(off.attrib.get('y', 0))
                                cx = int(ext.attrib.get('cx', 0))
                                if y > 5000000 and cx > 10000000:
                                    # Found target bottom text box
                                    old_txBody = sp.find('p:txBody', ns)
                                    if old_txBody is not None:
                                        sp.remove(old_txBody)
                                    new_txBody = create_tx_body(INSIGHTS[sidx])
                                    sp.append(new_txBody)
                                    updated = True
                                    print(f"Slide {sidx}: Bottom text-box successfully updated with {len(INSIGHTS[sidx])} bullet(s).")
                                    break
                    if not updated:
                        print(f"WARNING: Bottom text-box not found on Slide {sidx}!")
                    content = ET.tostring(tree, encoding='utf-8', xml_declaration=True)
                    break
            
            zout.writestr(item, content)
            
    # Replace original PPTX with updated temp
    shutil.move(temp_pptx, PPTX_PATH)
    print(f"\nSUCCESS: Presentation updated successfully at {PPTX_PATH}!")

def verify_updated_pptx():
    print("\n=== VERIFYING UPDATED PRESENTATION ===")
    with zipfile.ZipFile(PPTX_PATH, 'r') as z:
        for sidx in range(2, 7):
            tree = ET.fromstring(z.read(f'ppt/slides/slide{sidx}.xml'))
            ns = {'p': P_NS, 'a': A_NS}
            for sp in tree.findall('.//p:sp', ns):
                xfrm = sp.find('.//a:xfrm', ns)
                if xfrm is not None:
                    off = xfrm.find('a:off', ns)
                    ext = xfrm.find('a:ext', ns)
                    if off is not None and ext is not None:
                        y = int(off.attrib.get('y', 0))
                        cx = int(ext.attrib.get('cx', 0))
                        if y > 5000000 and cx > 10000000:
                            texts = [t.text for t in sp.findall('.//a:t', ns) if t.text]
                            print(f"\n[Slide {sidx} Verified Insight]")
                            for t in texts:
                                print(f" • {t}")

if __name__ == '__main__':
    update_presentation()
    verify_updated_pptx()
