"""Scanned-PDF -> editable Word (.docx) conversion using OCR.

Why this exists
---------------
pdf2docx can only rebuild text that is *already* in the PDF.  A scanned PDF has
no text at all (each page is just one big picture), so pdf2docx has nothing to
convert and falls back to dropping that picture into Word.

This module fixes that:

  1. Detects which pages are scans (no text layer, but a picture).
  2. Renders those pages, cleans them up (colour stamp-paper removal, de-skew).
  3. Runs Tesseract OCR to get every word with its position.
  4. Rebuilds real Word paragraphs from those words: reflowed text, bold,
     underline, font size, alignment (left / centre / right / justified),
     indents, line spacing, and tabbed layouts such as "LESSOR ... LESSEE".
  5. Keeps everything that is NOT body text as a picture: the page image with
     only the converted text erased (stamp-paper banner, rubber stamps, seals,
     signatures, logos, photos, ruled lines) is placed full-page BEHIND the text
     in the section header, so it can't be deleted by editing the body.
     Lines that OCR can't read cleanly or that are part of artwork (e.g. a
     Tamil/Hindi line under a stamp-paper banner) stay in the picture.

Pages that already contain text (in mixed PDFs) go through the same layout
builder using the PDF's own text, so one output document can contain both.

Requirements
------------
  pip install pytesseract            (the others come with pdf2docx)
  + the Tesseract program itself:
      Windows: https://github.com/UB-Mannheim/tesseract/wiki  (installer)
      macOS:   brew install tesseract
      Linux:   sudo apt install tesseract-ocr

Optional environment variables
------------------------------
  TESSERACT_CMD         full path to tesseract(.exe) if it is not auto-found
  DOCMERGE_OCR_LANGS    e.g. "eng+tam+hin" (languages must be installed)
"""
from __future__ import annotations

import math
import os
import re
import shutil
import statistics
from dataclasses import dataclass, field
from typing import List, Optional

import cv2
import numpy as np


class OCRUnavailableError(RuntimeError):
    """Tesseract (or its language data) is missing."""


# --------------------------------------------------------------------------- #
# Tesseract discovery
# --------------------------------------------------------------------------- #
_INSTALL_HELP = (
    "Scanned PDFs need the Tesseract OCR engine, which was not found. "
    "Install it (Windows installer: https://github.com/UB-Mannheim/tesseract/wiki), "
    "then restart the app. If it is installed in a custom folder, set the "
    "TESSERACT_CMD environment variable to the full path of tesseract.exe."
)


def _windows_candidates():
    roots = [os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"),
             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs")]
    return [os.path.join(r, "Tesseract-OCR", "tesseract.exe") for r in roots if r]


def _get_tesseract():
    """Return (pytesseract module, 'eng+...' language string)."""
    try:
        import pytesseract
    except ImportError as e:  # pragma: no cover
        raise OCRUnavailableError(
            "The 'pytesseract' package is missing. Run: pip install pytesseract") from e

    cmd = os.environ.get("TESSERACT_CMD") or shutil.which("tesseract")
    if not cmd:
        cmd = next((c for c in _windows_candidates() if os.path.isfile(c)), None)
    if not cmd:
        raise OCRUnavailableError(_INSTALL_HELP)
    pytesseract.pytesseract.tesseract_cmd = cmd

    try:
        installed = set(pytesseract.get_languages(config=""))
    except Exception as e:
        raise OCRUnavailableError(f"Tesseract was found at {cmd} but could not run: {e}") from e

    wanted = [l for l in os.environ.get("DOCMERGE_OCR_LANGS", "eng").split("+") if l]
    langs = [l for l in wanted if l in installed]
    if not langs:
        if "eng" not in installed:
            raise OCRUnavailableError(
                "Tesseract has no English language data installed (eng.traineddata).")
        langs = ["eng"]
    return pytesseract, "+".join(langs)


# --------------------------------------------------------------------------- #
# Data model
# --------------------------------------------------------------------------- #
@dataclass
class Word:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    conf: float = 100.0
    bold: bool = False
    italic: bool = False
    size_pt: Optional[float] = None      # known only for text-layer pages
    font: str = ""                        # "" = default font
    gh: Optional[float] = None            # refined glyph height (for font size only)
    exact: bool = False                   # size_pt is real (text layer), not estimated
    underline: bool = False

    @property
    def h(self):
        return self.y1 - self.y0

    @property
    def hh(self):
        """glyph height used for font-size estimation"""
        return self.gh if self.gh else self.h

    @property
    def yc(self):
        return (self.y0 + self.y1) / 2


@dataclass
class Row:
    """One visual line of text (possibly several tab-separated segments)."""
    segments: List[List[Word]]
    x0: float = 0
    x1: float = 0
    y0: float = 0
    y1: float = 0
    yc: float = 0
    h: float = 0                  # robust glyph height (px)
    size_pt: Optional[float] = None
    cls: str = "left"             # left | center | right

    @property
    def words(self):
        return [w for s in self.segments for w in s]

    @property
    def tabbed(self):
        return len(self.segments) > 1

    @property
    def text(self):
        return " ".join(w.text for w in self.words)


@dataclass
class PageData:
    width_pt: float
    height_pt: float
    scale: float                  # px per pt
    rows: List[Row] = field(default_factory=list)
    scanned: bool = False
    note: str = ""
    background: Optional[bytes] = None   # picture layer (JPEG), if the page has one


# --------------------------------------------------------------------------- #
# Page classification & rendering
# --------------------------------------------------------------------------- #
def page_is_scanned(page) -> bool:
    """True if the page is a picture of a document rather than real text.

    Two cases: (1) no text layer at all, just an image (typical scanner output);
    (2) a full-page image with an *invisible* text layer on top (a "searchable
    PDF" made by OCR software).  Case 2 looks like text to most tools, but
    converters such as pdf2docx skip invisible text and return only the image.
    A normal page that merely has a background photo has *visible* text and is
    not treated as a scan."""
    text = re.sub(r"\s", "", page.get_text("text"))
    if len(text) < 20:
        return bool(page.get_images(full=False))
    area = page.rect.width * page.rect.height
    full_page_image = any(
        (i["bbox"][2] - i["bbox"][0]) * (i["bbox"][3] - i["bbox"][1]) >= 0.7 * area
        for i in page.get_image_info())
    if not full_page_image:
        return False
    traces = page.get_texttrace()
    total = sum(len(t.get("chars", ())) for t in traces)
    hidden = sum(len(t.get("chars", ())) for t in traces if t.get("type") == 3)
    return total > 0 and hidden / total > 0.8


def pdf_has_scanned_pages(pdf_path) -> bool:
    import pymupdf
    doc = pymupdf.open(pdf_path)
    try:
        return any(page_is_scanned(p) for p in doc)
    finally:
        doc.close()


def _render(page, dpi):
    import pymupdf
    # keep memory sane for very large sheets
    w_in, h_in = page.rect.width / 72, page.rect.height / 72
    dpi = min(dpi, math.sqrt(40e6 / max(w_in * h_in, 1e-6)))
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR), pix.width / page.rect.width


# --------------------------------------------------------------------------- #
# Image clean-up
# --------------------------------------------------------------------------- #
def _to_clean_gray(img_bgr):
    """Grayscale for OCR.  On colourful scans (stamp paper, coloured seals,
    blue-ink signatures) use the darkest colour channel and white-out the pale
    tints: dark text of ANY colour survives, pastel backgrounds vanish."""
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    if (hsv[..., 1] > 60).mean() > 0.03:
        g = img_bgr.min(axis=2)
        return np.where(g > 150, 255, g).astype(np.uint8)
    return cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)


def _estimate_skew(gray):
    small = cv2.resize(gray, None, fx=0.25, fy=0.25, interpolation=cv2.INTER_AREA)
    _, bw = cv2.threshold(small, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    h, w = bw.shape

    def score(a):
        m = cv2.getRotationMatrix2D((w / 2, h / 2), a, 1.0)
        r = cv2.warpAffine(bw, m, (w, h), flags=cv2.INTER_NEAREST)
        return float(np.var(np.diff(r.sum(axis=1, dtype=np.float64))))

    base = score(0.0)
    if base <= 0:
        return 0.0
    coarse = max(np.arange(-4, 4.01, 0.5), key=score)
    fine = max(np.arange(coarse - 0.5, coarse + 0.51, 0.1), key=score)
    return float(fine) if abs(fine) >= 0.3 and score(fine) > base * 1.03 else 0.0


def _rotate(gray, angle):
    h, w = gray.shape[:2]
    m = cv2.getRotationMatrix2D((w / 2, h / 2), angle, 1.0)
    return cv2.warpAffine(gray, m, (w, h), flags=cv2.INTER_CUBIC,
                          borderMode=cv2.BORDER_CONSTANT, borderValue=(255, 255, 255))


# --------------------------------------------------------------------------- #
# Word sources
# --------------------------------------------------------------------------- #
def _ocr_words(pytesseract, gray, langs) -> List[Word]:
    d = pytesseract.image_to_data(
        gray, lang=langs, config="--psm 3 --dpi 300",
        output_type=pytesseract.Output.DICT, timeout=240)
    out = []
    for i, t in enumerate(d["text"]):
        t = t.strip()
        try:
            conf = float(d["conf"][i])
        except (TypeError, ValueError):
            continue
        if not t or conf < 0:
            continue
        x, y, w, h = d["left"][i], d["top"][i], d["width"][i], d["height"][i]
        out.append(Word(x, y, x + w, y + h, t, conf))
    return out


def _quality(words: List[Word]) -> int:
    """How many real-looking words did OCR find?  (used to compare orientations)"""
    return sum(1 for w in words if w.conf >= 70 and sum(c.isalpha() for c in w.text) >= 3)


def _detect_rotation(pytesseract, gray) -> int:
    """0/90/180/270: clockwise turn needed to make the page upright (0 if unsure)."""
    try:
        small = gray
        if max(gray.shape) > 2200:                      # OSD doesn't need full resolution
            f = 2200 / max(gray.shape)
            small = cv2.resize(gray, None, fx=f, fy=f, interpolation=cv2.INTER_AREA)
        osd = pytesseract.image_to_osd(small, output_type=pytesseract.Output.DICT, timeout=60)
        rot, conf = int(osd.get("rotate", 0)), float(osd.get("orientation_conf", 0))
        return rot if rot in (90, 180, 270) and conf >= 5 else 0
    except Exception:                                   # osd.traineddata missing, too little text, ...
        return 0


def _ocr_page(pytesseract, img_bgr, langs):
    """OCR one rendered page.  Returns (words, img_bgr, gray) where img/gray are
    the re-oriented, de-skewed versions that the word boxes refer to."""
    gray = _to_clean_gray(img_bgr)

    rot = _detect_rotation(pytesseract, gray)
    candidate = None
    if rot:
        code = {90: cv2.ROTATE_90_CLOCKWISE, 180: cv2.ROTATE_180,
                270: cv2.ROTATE_90_COUNTERCLOCKWISE}[rot]
        candidate = (cv2.rotate(img_bgr, code), cv2.rotate(gray, code))

    def run(img, g):
        angle = _estimate_skew(g)
        if angle:                   # rotate both: gray feeds OCR, colour feeds stamp filter
            img, g = _rotate(img, angle), _rotate(g, angle)
        return _ocr_words(pytesseract, g, langs), img, g

    best = run(img_bgr, gray)
    if candidate:                   # only trust the rotation if it really reads better
        alt = run(*candidate)
        if _quality(alt[0]) > _quality(best[0]):
            best = alt
    return best
