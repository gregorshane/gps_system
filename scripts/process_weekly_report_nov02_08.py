"""
Process Weekly Fleet Telemetry PowerPoint for Nov 02-08, 2026 - Five Star Dedicated
Implements SOP Version 3.0 (Weekly_Report_PowerPoint_SOP_version 03.docx)
Inserts bottom text-box insights across 7 graph slides (5 weekly + 2 monthly).
"""

import os
import shutil
import zipfile
import xml.etree.ElementTree as ET

PPTX_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints\Weekly Report from Nov 02-08, 2026-AI.pptx"
BACKUP_PATH = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\November 2026\PowerPoints\Weekly Report from Nov 02-08, 2026-AI.backup_pre_ai.pptx"
SYNC_TARGET = r"C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\Nov 2026\Weekly Report from Nov 02-08, 2026\Weekly Report from Nov 02-08, 2026.pptx"

# Register OpenXML Namespaces
ET.register_namespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
ET.register_namespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

INSIGHTS = {
    2: [
        "Overall fleet overspeeding incidents expanded by 4.5% (from 63.0K to 65.8K), driven primarily by an increase in expressway violations during the post-Undas holiday travel period.",
        "Expressway operations remained the predominant venue, accounting for 76.0% (50.0K) of total weekly incidents following a 10.9% rise from 45.1K, while provincial road violations declined 12.7% (from 17.6K to 15.3K) as municipal traffic and post-weather road conditions moderated speeds."
    ],
    3: [
        "Fleet behavioral frequency reflected distinct line-by-line variations, with Cagayan Line recording the highest exposure at 24.30 incidents per trip (up 18.2% from 20.56) and Western Line remaining second at 15.50, while Nueva Ecija experienced a notable 35.4% surge to 11.09 incidents per trip."
    ],
    4: [
        "Incident volumes remained heavily concentrated in major northern corridors, led by Dagupan Line at 28.7% (18.9K), Western Line at 18.5% (12.1K), and Nueva Ecija at 18.1% (11.9K), collectively representing 65.3% of the 65.8K weekly total.",
        "Recurring violations clustered predominantly along expressways, particularly the SCTEX Mabalacat–Tarlac corridor and TPLEX segments reaching Rosales, driven by rapid bus turnarounds during heavy provincial transit."
    ],
    5: [
        "Day-to-day operations exhibited an exceptional early-week volume concentration driven by the Undas holiday return rush. Operations from Sunday to Tuesday generated 45.8% (30.2K of the 65.8K total incidents), peaking on Tuesday at 11.0K as high fleet deployment and tight turnaround schedules between terminals amplified speeding exposure."
    ],
    6: [
        "Hourly incident patterns maintained a prominent midday concentration, peaking between 11:00 AM and 3:00 PM with 1:00 PM recording the day's highest single-hour volume at 3.3K incidents. This midday elevation corresponds with peak expressway cruising conditions and daytime scheduled departures connecting regional hubs."
    ],
    7: [
        "Long-term telemetry demonstrates that expressway operations consistently serve as the primary source of speed violations, steadily accounting for 76% to 79% of all monthly incidents across August through November.",
        "October recorded the quarterly peak with 200.6K expressway incidents (258.1K total), while month-to-date telemetry for November (through Nov 11) has already accumulated 73.9K expressway and 22.6K provincial incidents, sustaining an elevated early-month pace."
    ],
    8: [
        "Monthly fleet volume trended steadily through August (190.8K) and September (195.0K) before experiencing a sharp 32.4% surge in October (258.1K), reflecting heightened fleet utilization and regional dispatch demands.",
        "Through November 11, the fleet has accumulated 97.3K incidents, averaging ~8.8K daily violations; this positions November on an annualized trajectory to match or surpass October's peak levels as year-end transit volumes build."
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
            is_target_slide = False
            for sidx in range(2, 9):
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
    
    # Sync to target folder if it exists
    if os.path.exists(os.path.dirname(SYNC_TARGET)):
        shutil.copy2(PPTX_PATH, SYNC_TARGET)
        print(f"Synced copy to: {SYNC_TARGET}")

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

if __name__ == '__main__':
    update_presentation()
    verify_updated_pptx()
