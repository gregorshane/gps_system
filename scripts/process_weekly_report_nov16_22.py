"""
Process Weekly Fleet Telemetry PowerPoint for Nov 16-22, 2026 - Five Star Dedicated
Implements SOP Version 3.0 (Weekly_Report_PowerPoint_SOP_version 03.docx)
Inserts bottom text-box insights across 7 graph slides (5 weekly + 2 monthly).
Revised to remove anachronistic weather references and focus strictly on operational fleet telemetry.
"""

import os
import shutil
import zipfile
import xml.etree.ElementTree as ET

PPTX_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 16-22, 2026\Weekly Report from Nov 16-22, 2026.pptx"
BACKUP_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 16-22, 2026\Weekly Report from Nov 16-22, 2026.backup_pre_ai.pptx"

# AI Works destination for synchronization per SOP
AI_WORKS_DIR = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints"
AI_WORKS_TARGET = os.path.join(AI_WORKS_DIR, "Weekly Report from Nov 16-22, 2026-AI.pptx")

# Register OpenXML Namespaces
ET.register_namespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
ET.register_namespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

INSIGHTS = {
    2: [
        "Total fleet overspeeding incidents contracted slightly by 1.9% (from 65.7K to 64.4K), indicating steady operational performance and improved driver speed regulation across major arterial routes compared to the preceding week.",
        "Expressway operations continued as the primary venue, representing 74.5% (48.0K) of all violations despite a 2.7% dip from 49.3K, while provincial road incidents held steady at 15.8K (24.5%) and Skyway recorded a 16.6% increase to 598 events."
    ],
    3: [
        "Fleet behavioral frequency maintained distinct corridor disparity led by long-haul routes; Cagayan Line posted the highest exposure at 21.99 incidents per trip (up 7.4% from 20.47), followed by secondary high-incident clusters on Dagupan (14.09), San Carlos (13.68), Western (13.13), and Pantabangan (12.98), whereas San Isidro achieved the lowest exposure at 2.33."
    ],
    4: [
        "Incident volume remained heavily concentrated in northern trunk lines, led by Dagupan Line at 29.2% (18.8K), Western Line at 18.5% (11.9K), and San Carlos at 15.6% (10.1K), with these three routes collectively generating 63.3% of the fleet's 64.4K weekly incidents.",
        "Recurring violations occurred predominantly along expressway transit corridors, specifically the SCTEX Mabalacat–Tarlac segment and TPLEX trunk sections through Rosales and Urdaneta, driven by high-speed bypass conditions and rapid turnaround schedules between regional terminals."
    ],
    5: [
        "Day-to-day telemetry exhibited regular operational cycling across the 7-day period. Incident volumes were lower during early-week dispatches on Monday and Tuesday (averaging ~8.8K daily), then climbed steadily mid-week to peak on Thursday at 10.1K incidents (15.7% of total volume) due to mid-week regional transit demand and heightened bus turnarounds before moderating into the weekend."
    ],
    6: [
        "Hourly incident distribution maintained a pronounced midday elevation between 11:00 AM and 3:00 PM, which contributed 23.0% (14.8K) of weekly violations and peaked at 12:00 PM (3.1K) and 1:00 PM (3.1K). A secondary early-morning peak occurred between 3:00 AM and 4:00 AM (averaging ~2.9K) driven by unobstructed expressway cruising on early long-haul dispatches."
    ],
    7: [
        "Multi-month geofence tracking confirms that expressway corridors consistently constitute the vast majority of fleet overspeeding events, steadily capturing between 75% and 79% of total monthly infractions across August through November.",
        "Through November 24, month-to-date volume has reached 164.3K expressway and 52.6K provincial incidents (218.6K total), already matching 84.7% of October's all-time quarterly high (258.1K) with final end-of-month holiday transit still to be consolidated."
    ],
    8: [
        "Monthly fleet volume maintained steady baseline levels across August (190.8K) and September (195.0K) before expanding significantly by 32.4% in October (258.1K) due to escalated fleet deployment and heightened regional passenger demand.",
        "With 218.6K incidents logged through November 24 at a run rate of ~9.1K daily infractions, November is on trajectory to reach approximately 273K total violations, positioning it to surpass October as peak year-end holiday and seasonal transit volumes mount."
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
            
            # Check if this file is one of the slides 2-8
            for sidx in range(2, 9):
                if item.filename == f'ppt/slides/slide{sidx}.xml':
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
    print(f"\nSUCCESS: Target presentation updated at {PPTX_PATH}!")
    
    # Sync to AI Works target folder if path exists or create it
    os.makedirs(AI_WORKS_DIR, exist_ok=True)
    shutil.copy2(PPTX_PATH, AI_WORKS_TARGET)
    print(f"SUCCESS: Synchronized AI copy to: {AI_WORKS_TARGET}")

def verify_updated_pptx():
    print("\n=== VERIFYING UPDATED PRESENTATION ===")
    with zipfile.ZipFile(PPTX_PATH, 'r') as z:
        for sidx in range(2, 9):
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

if __name__ == "__main__":
    update_presentation()
    verify_updated_pptx()
