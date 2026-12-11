import numpy as np
import pypdfium2 as pdfium
import pytesseract
from PIL import Image, ImageFilter

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
DPI = 300


def render(pdf_path):
    for page in pdfium.PdfDocument(pdf_path):
        yield page.render(scale=DPI / 72).to_pil().convert("L")


def find_tilt(img):
    # the right angle gives the sharpest text rows
    small = img.resize((img.width // 4, img.height // 4))
    best, best_score = 0.0, -1
    for angle in np.arange(-3, 3.01, 0.1):
        rotated = np.asarray(small.rotate(angle, fillcolor=255)) < 128
        score = rotated.sum(axis=1).var()
        if score > best_score:
            best, best_score = angle, score
    return round(float(best), 1)


def clean(img):
    """Returns (grey, bw, tilt). grey reads better, bw is better for finding lines."""
    tilt = find_tilt(img)
    grey = img.rotate(tilt, expand=True, fillcolor=255, resample=Image.BICUBIC)
    grey = grey.filter(ImageFilter.MedianFilter(3))
    bw = grey.point(lambda p: 255 if p > 150 else 0)
    return grey, bw, tilt


def best_read(versions, box, whitelist=None):
    return max((ocr_cell(v, box, pad=8, whitelist=whitelist) for v in versions),
               key=lambda tc: tc[1])


def ocr_words(img, min_conf=30):
    d = pytesseract.image_to_data(img, config="--psm 6",
                                  output_type=pytesseract.Output.DICT)
    words = []
    for i, text in enumerate(d["text"]):
        if text.strip() and float(d["conf"][i]) >= min_conf:
            words.append({"text": text, "x0": d["left"][i], "x1": d["left"][i] + d["width"][i],
                          "top": d["top"][i], "bottom": d["top"][i] + d["height"][i],
                          "conf": float(d["conf"][i])})
    return words


def _line_positions(mask_sums, min_len):
    hits = np.where(mask_sums >= min_len)[0]
    groups = np.split(hits, np.where(np.diff(hits) > 3)[0] + 1) if len(hits) else []
    return [int(g.mean()) for g in groups]


def grid_cells(img):
    """Find table lines and return rows of cell boxes (x0, y0, x1, y1)."""
    import cv2
    a = np.asarray(img)
    ink = (a < 128).astype(np.uint8)
    horiz = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((1, 80), np.uint8))
    vert = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((80, 1), np.uint8))
    ys = _line_positions(horiz.sum(axis=1), min_len=horiz.sum(axis=1).max() * 0.6)
    xs = _line_positions(vert.sum(axis=0), min_len=vert.sum(axis=0).max() * 0.6)
    return [[(xs[c], ys[r], xs[c + 1], ys[r + 1]) for c in range(len(xs) - 1)]
            for r in range(len(ys) - 1)]


def ocr_cell(img, box, pad=6, whitelist=None):
    """Returns (text, lowest word confidence)."""
    x0, y0, x1, y1 = box
    # crop inside the borders, otherwise tesseract reads the lines as | or l
    crop = img.crop((x0 + pad, y0 + pad, x1 - pad, y1 - pad))
    big = crop.resize((crop.width * 2, crop.height * 2), Image.LANCZOS)
    framed = Image.new("L", (big.width + 40, big.height + 40), 255)
    framed.paste(big, (20, 20))
    config = "--psm 7"
    if whitelist:
        config += f" -c tessedit_char_whitelist={whitelist}"
    d = pytesseract.image_to_data(framed, config=config, output_type=pytesseract.Output.DICT)
    words = [(t, float(c)) for t, c in zip(d["text"], d["conf"]) if t.strip()]
    if not words:
        return "", 0.0
    return " ".join(t for t, _ in words), min(c for _, c in words)


def group_lines(words, tolerance=15):
    lines = []
    for w in sorted(words, key=lambda w: w["top"]):
        if lines and abs(lines[-1][0]["top"] - w["top"]) <= tolerance:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [sorted(line, key=lambda w: w["x0"]) for line in lines]
