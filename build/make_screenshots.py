# Turns the Excel PDF exports in build/pdf/ (made by Excel from the sample workbook) into cropped PNGs in screenshots/.
# Needs: pypdfium2 (comes with pdfplumber), pillow.
from pathlib import Path
import pypdfium2 as pdfium
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / 'screenshots'; OUT.mkdir(exist_ok=True)
for i, (name, max_h) in enumerate([('Weekly report', 0), ('Headcount by role', 0), ('Checks', 0), ('Pending onboard', 0), ('Production', 900)], 1):
    page = pdfium.PdfDocument(str(ROOT / 'build' / 'pdf' / f'{name}.pdf'))[0]
    img = page.render(scale=2.2).to_pil().convert('RGB')
    bbox = ImageChops.difference(img, Image.new('RGB', img.size, 'white')).getbbox()   # crop page margins
    img = img.crop((max(0, bbox[0] - 30), max(0, bbox[1] - 30), min(img.width, bbox[2] + 30), min(img.height, bbox[3] + 30)))
    if max_h and img.height > max_h: img = img.crop((0, 0, img.width, max_h))
    p = OUT / f'0{i}-{name.lower().replace(" ", "-")}.png'; img.save(p, optimize=True); print(p.name, img.size)
