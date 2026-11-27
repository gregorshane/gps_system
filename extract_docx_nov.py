import zipfile, sys, re, os

docx_path = r"C:\\Gregor File\\GPS TEAM WHEREABOUTS\\GPS DEVICE CONCERNS\\GPS Out of Route\\Cleaning the OFR Reports and Filling in the Out of Route Report_November Instruction.docx"

if not os.path.exists(docx_path):
    print('File not found')
    sys.exit(1)

with zipfile.ZipFile(docx_path) as z:
    try:
        with z.open('word/document.xml') as f:
            xml = f.read().decode('utf-8')
    except KeyError:
        print('document.xml not found in the DOCX')
        sys.exit(1)

# Strip XML tags
text = re.sub(r'<[^>]+>', ' ', xml)
# Collapse whitespace
text = re.sub(r'\s+', ' ', text).strip()
print(text)
