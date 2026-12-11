# Turns two of the sample PDFs into image-only "scans" for OCR practice.
import io
import os
import random

import pypdfium2 as pdfium
from PIL import Image, ImageFilter

random.seed(7)
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "sample_pdfs")
JOBS = [("level1_basic_employee_list.pdf", "scan1_employee_list.pdf", 0.8),
        ("level2_borderless_bank_statement.pdf", "scan2_bank_statement.pdf", -1.2)]


def make_scan(src, dst, tilt):
    pages = []
    for page in pdfium.PdfDocument(src):
        img = page.render(scale=200 / 72).to_pil().convert("L")
        img = img.rotate(tilt, expand=True, fillcolor=255)
        px = img.load()
        for _ in range(img.width * img.height // 60):   # some grain
            x, y = random.randrange(img.width), random.randrange(img.height)
            px[x, y] = random.randint(120, 200)
        img = img.filter(ImageFilter.GaussianBlur(0.6))
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=55)
        pages.append(Image.open(buf))
    pages[0].save(dst, save_all=True, append_images=pages[1:], resolution=200)


for src, dst, tilt in JOBS:
    make_scan(os.path.join(SRC, src), os.path.join(SRC, dst), tilt)
    print("made", dst)
