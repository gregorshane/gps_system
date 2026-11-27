import zipfile, sys, re, os
docx_path = r"C:\\Gregor File\\GPS TEAM WHEREABOUTS\\GPS DEVICE CONCERNS\\GPS Out of Route\\Cleaning the OFR Reports and Filling in the Out of Route Report.docx"
if not os.path.exists(docx_path):
    print('File not found')
    sys.exit(1)
with zipfile.ZipFile(docx_path) as z:
    with z.open('word/document.xml') as f:
        xml = f.read().decode('utf-8')
# Remove XML tags
text = re.sub(r'<[^>]+>', ' ', xml)
# Collapse whitespace
text = re.sub(r'\s+', ' ', text).strip()
print(text)
