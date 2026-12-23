# Replaces the author fields Excel writes into the file (docProps/core.xml) with the GitHub handle, keeping every other part
# byte-for-byte (so Excel's saved values stay). Run after the workbook has been opened and saved in Excel.
import re, shutil, sys, zipfile
from pathlib import Path

HANDLE = 'JulianCHG'
src = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent / 'workbook' / 'hr-headcount-dashboard.xlsx'
tmp = src.with_suffix('.tmp.xlsx')
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'docProps/core.xml':
            t = data.decode('utf-8')
            t = re.sub(r'<dc:creator>[^<]*</dc:creator>', f'<dc:creator>{HANDLE}</dc:creator>', t)
            t = re.sub(r'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', f'<cp:lastModifiedBy>{HANDLE}</cp:lastModifiedBy>', t)
            data = t.encode('utf-8')
        if item.filename == 'xl/workbook.xml':   # Excel stores the folder it was saved from (reveals the PC user name)
            t = data.decode('utf-8')
            t = re.sub(r'<mc:AlternateContent[^>]*>\s*<mc:Choice[^>]*>\s*<x15ac:absPath[^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>', '', t)
            t = re.sub(r'<x15ac:absPath[^>]*/>', '', t)
            data = t.encode('utf-8')
        if item.filename == 'docProps/app.xml':
            t = data.decode('utf-8')
            t = re.sub(r'<(Company|Manager)>[^<]*</\1>', r'<\1></\1>', t)
            data = t.encode('utf-8')
        zout.writestr(item, data)
shutil.move(tmp, src)
with zipfile.ZipFile(src) as z:
    print(re.findall(r'<(dc:creator|cp:lastModifiedBy)>([^<]*)<', z.read('docProps/core.xml').decode()))
