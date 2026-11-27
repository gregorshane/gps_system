"""
Process Weekly Fleet Telemetry PowerPoint for Nov 16-22, 2026 - Idling Events
Implements SOP Version 3.0 (Weekly_Report_PowerPoint_SOP_version 03.docx)
Inserts bottom text-box insights across 6 slides (Slides 2 to 7).
"""

import os
import shutil
import zipfile
import xml.etree.ElementTree as ET

PPTX_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 16-22, 2026\Weekly Report from Nov 16-22, 2026 - Idling.pptx"
BACKUP_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 16-22, 2026\Weekly Report from Nov 16-22, 2026 - Idling.backup_pre_ai.pptx"

# AI Works destination for synchronization per SOP
AI_WORKS_DIR = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints"
AI_WORKS_TARGET = os.path.join(AI_WORKS_DIR, "Weekly Report from Nov 16-22, 2026 - Idling-AI.pptx")

# Register OpenXML Namespaces
ET.register_namespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
ET.register_namespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

INSIGHTS = {
    2: [
        "Fleet idling incidents across operating lines declined by 22.3% (from 913 to 709), led by Dagupan Line at 26.0% (184), Nueva Ecija at 19.9% (141), and San Carlos at 16.1% (114), collectively representing 61.9% of total line-based events.",
        "Terminal and Garage geofences remained the primary venues across all lines, with notable improvements observed in Western Line (-50.4% from 113 to 56) and Cagayan Line (-32.8% from 58 to 39), reflecting tighter idle time enforcement before dispatch."
    ],
    3: [
        "Hourly idling maintained a pronounced daytime elevation between 8:00 AM and 3:00 PM, contributing 43.7% (351 of 804) of total incidents and peaking at 12:00 PM (57 events) during passenger boarding and midday bus turnaround. A secondary operational cluster occurred between 4:00 AM and 5:00 AM (averaging ~36 events) corresponding with early morning engine pre-checks and terminal queue departures."
    ],
    4: [
        "Daily idling operations concentrated heavily mid-week, maintaining a steady baseline from Monday to Wednesday (~146 daily average) before surging to a weekly peak on Thursday with 203 incidents (25.2% of the total 804 events). This Thursday peak coincided with heightened bus dispatch turnarounds and terminal staging ahead of end-of-week provincial transit rotations."
    ],
    5: [
        "Overall weekly fleet idling decreased by 20.3% (from 1,009 to 804 incidents), achieving broad-based reductions across all six geofence categories led by significant declines in Garage (-25.6%) and Holding Area (-20.8%).",
        "Terminal geofences remained the largest overall venue, accounting for 47.6% (383) of weekly violations, followed by Garage at 30.3% (244) and Holding Area at 15.2% (122), underscoring the critical need for continued driver compliance monitoring during pre-departure waiting and passenger loading."
    ],
    6: [
        "Multi-month telemetry reveals that Terminal and Garage geofences consistently generate the overwhelming majority of fleet idling events, steadily accounting for over 75% of cumulative monthly volumes.",
        "Terminal idling reached its highest monthly volume at 1,722 events, while Garage events peaked at 1,156, emphasizing that sustained idling mitigation requires prioritized supervisory controls and automated idling alerts at primary hub terminals."
    ],
    7: [
        "Monthly idling volume through late November escalated to 3,612 incidents, while average idle duration lengthened to 1 hour, 25 minutes, and 3 seconds (up from 1:17:03 in September), indicating extended engine-on layovers during operational turnaround.",
        "Peak single-event duration remained severely elevated at 14 hours and 29 minutes, closely matching September's record (14:33:00) and highlighting critical instances of overnight or off-duty stationary idling that require immediate terminal dispatch intervention."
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
            
            # Check if this file is one of the slides 2-7
            for sidx in range(2, 8):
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
    print(f"\nSUCCESS: Target Idling presentation updated at {PPTX_PATH}!")
    
    # Sync to AI Works target folder if path exists or create it
    os.makedirs(AI_WORKS_DIR, exist_ok=True)
    shutil.copy2(PPTX_PATH, AI_WORKS_TARGET)
    print(f"SUCCESS: Synchronized AI copy to: {AI_WORKS_TARGET}")

def verify_updated_pptx():
    print("\n=== VERIFYING UPDATED PRESENTATION ===")
    with zipfile.ZipFile(PPTX_PATH, 'r') as z:
        for sidx in range(2, 8):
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
