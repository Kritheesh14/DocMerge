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


def _text_layer_words(page, scale) -> List[Word]:
    """Words (with real font size / bold / italic) from a page's own text."""
    out = []
    raw = page.get_text("rawdict")
    for block in raw.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                flags, size = span.get("flags", 0), float(span.get("size", 12))
                fname = span.get("font", "")
                bold = bool(flags & 16) or "bold" in fname.lower()
                italic = bool(flags & 2) or "italic" in fname.lower() or "oblique" in fname.lower()
                font = "Arial" if re.search(r"arial|helvet|calibri|verdana|tahoma|sans", fname, re.I) else ""
                cur, box = "", None

                def flush():
                    nonlocal cur, box
                    if cur and box:
                        out.append(Word(box[0] * scale, box[1] * scale, box[2] * scale,
                                        box[3] * scale, cur, 100.0, bold, italic, size, font, exact=True))
                    cur, box = "", None

                for ch in span.get("chars", []):
                    c = ch["c"]
                    if c.isspace():
                        flush()
                        continue
                    x0, y0, x1, y1 = ch["bbox"]
                    cur += c
                    box = [x0, y0, x1, y1] if box is None else [
                        min(box[0], x0), min(box[1], y0), max(box[2], x1), max(box[3], y1)]
                flush()
    return out


# --------------------------------------------------------------------------- #
# Bold detection for scanned words (stroke thickness via distance transform)
# --------------------------------------------------------------------------- #
def _mark_bold(gray, words: List[Word]):
    thr, _ = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    ink = (gray < thr).astype(np.uint8)
    H, W = ink.shape
    metric = {}
    for i, w in enumerate(words):
        x0, y0 = max(int(w.x0), 0), max(int(w.y0), 0)
        x1, y1 = min(int(w.x1), W), min(int(w.y1), H)
        if x1 - x0 < 4 or y1 - y0 < 4:
            continue
        crop = ink[y0:y1, x0:x1]
        if int(crop.sum()) < 40:
            continue
        dist = cv2.distanceTransform(crop, cv2.DIST_L2, 3)
        metric[i] = float(dist[crop > 0].mean())
    reliable = [m for i, m in metric.items() if words[i].conf >= 70 and len(words[i].text) >= 2]
    if len(reliable) < 8:
        return
    baseline = float(np.percentile(reliable, 25))       # "regular" stroke weight
    for i, m in metric.items():
        words[i].bold = m >= baseline * 1.17


def _refine_outlier_heights(gray, words: List[Word]):
    """Tesseract boxes that touch neighbouring scribble/script come out far too
    tall.  For those, re-measure height from where the ink really is."""
    hs = [w.h for w in words if w.conf >= 70]
    if len(hs) < 8:
        return
    med = statistics.median(hs)
    thr, _ = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    H, W = gray.shape
    for w in words:
        if w.h <= 1.35 * med:
            continue
        x0, x1 = max(int(w.x0), 0), min(int(w.x1), W)
        y0, y1 = max(int(w.y0), 0), min(int(w.y1), H)
        if x1 - x0 < 4 or y1 - y0 < 4:
            continue
        proj = (gray[y0:y1, x0:x1] < thr).sum(axis=1).astype(float)
        if proj.max() <= 0:
            continue
        rows_ = np.where(proj >= 0.25 * proj.max())[0]
        if rows_.size:
            refined = float(rows_[-1] - rows_[0] + 1)
            w.gh = max(refined, med)      # never shrink below a normal glyph height


_FONTS = {}


def _estimate_sizes_from_widths(words: List[Word], scale: float):
    """Pick the Times-New-Roman point size at which each word would be as wide
    as it is on the scan.  Width (unlike glyph height) is immune to stray marks
    and to justified spacing, and makes Word wrap lines where the original did."""
    import pymupdf
    if not _FONTS:
        _FONTS["r"], _FONTS["b"] = pymupdf.Font("tiro"), pymupdf.Font("tibo")
    for w in words:
        if w.conf < 85 or len(w.text) < 4 or not all(ord(c) < 0x250 for c in w.text):
            continue
        try:
            unit = _FONTS["b" if w.bold else "r"].text_length(w.text, fontsize=1)
        except Exception:
            continue
        if unit > 0:
            w.size_pt = (w.x1 - w.x0) / scale / unit


def _smooth_bold(row_words: List[Word]):
    """Short tokens ("M.", "of") sandwiched between bold words are bold too."""
    for i in range(1, len(row_words) - 1):
        w = row_words[i]
        if (not w.bold and len(w.text) <= 3
                and row_words[i - 1].bold and row_words[i + 1].bold):
            w.bold = True


# --------------------------------------------------------------------------- #
# Words -> rows
# --------------------------------------------------------------------------- #
def _clean_scan_words(words: List[Word], img_bgr=None, gray=None,
                      drop_stamps: bool = True) -> List[Word]:
    keep = []
    hs = [w.h for w in words if w.conf >= 70]
    med_h = statistics.median(hs) if hs else 0
    for w in words:
        alnum = any(c.isalnum() for c in w.text)
        if w.conf < 55 or (not alnum and w.conf < 85):
            continue
        if alnum and med_h and w.h < 0.4 * med_h:        # stray dots / specks
            continue
        keep.append(w)
    return _drop_stamp_ink(keep, img_bgr, gray) if drop_stamps else keep


def _drop_stamp_ink(words: List[Word], img_bgr, gray) -> List[Word]:
    """Rubber stamps, seals and pen signatures are usually vivid blue/violet/red,
    while typed body text is near-black.  If most of the page is dark text, drop
    the vividly coloured words (they only ever OCR as garbage)."""
    if img_bgr is None or gray is None or not words:
        return words
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    if (hsv[..., 1] > 60).mean() <= 0.03:                 # not a colour scan
        return words
    thr, _ = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
    H, W = gray.shape
    vivid = {}
    for i, w in enumerate(words):
        x0, y0 = max(int(w.x0), 0), max(int(w.y0), 0)
        x1, y1 = min(int(w.x1), W), min(int(w.y1), H)
        if x1 <= x0 or y1 <= y0:
            continue
        ink = gray[y0:y1, x0:x1] < thr
        if int(ink.sum()) < 30:
            continue
        s_med = float(np.median(hsv[y0:y1, x0:x1, 1][ink]))
        v_med = float(np.median(hsv[y0:y1, x0:x1, 2][ink]))
        vivid[i] = s_med >= 150 and v_med >= 55
    if len(vivid) < 8 or sum(vivid.values()) > 0.4 * len(vivid):
        return words              # mostly coloured text (e.g. a brochure): keep it all
    return [w for i, w in enumerate(words) if not vivid.get(i, False)]


def _build_rows(words: List[Word], scanned: bool) -> List[Row]:
    if not words:
        return []
    med_h = statistics.median(w.h for w in words)
    tol = 0.7 * med_h
    seg_gap = 3.2 * med_h
    conf_floor = 60.0
    if scanned:
        # adapt to scan quality: clean scans can be strict, poor ones must be lenient
        conf_floor = max(55.0, min(72.0, 0.8 * statistics.median(w.conf for w in words)))

    rows_words, cur, cur_yc = [], [], 0.0
    for w in sorted(words, key=lambda w: w.yc):
        if cur and w.yc - cur_yc > tol:
            rows_words.append(cur)
            cur = []
        cur.append(w)
        cur_yc = sum(x.yc for x in cur) / len(cur)
    if cur:
        rows_words.append(cur)

    rows = []
    for rw in rows_words:
        rw.sort(key=lambda w: w.x0)
        # row-level noise filter for scans: drop low-confidence / tiny junk lines
        if scanned:
            mean_conf = sum(w.conf for w in rw) / len(rw)
            alnum = sum(c.isalnum() for w in rw for c in w.text)
            if mean_conf < conf_floor or alnum < 2:
                continue
        _smooth_bold(rw)
        segs, seg, reach = [], [rw[0]], rw[0].x1
        for b in rw[1:]:
            if b.x0 - reach > seg_gap:
                segs.append(seg)
                seg = []
            seg.append(b)
            reach = max(reach, b.x1)
        segs.append(seg)
        if scanned and len(segs) > 1:
            # a lone short, not-very-confident fragment far from the text is
            # almost always stamp/seal debris ("ar", "i", "7") - not a column
            segs = [sg for sg in segs
                    if not (len(sg) == 1 and sum(c.isalnum() for c in sg[0].text) <= 3
                            and sg[0].conf < 92)] or segs
            rw = [w for sg in segs for w in sg]

        hs = sorted(w.hh for w in rw)
        m = statistics.median(hs)
        hs = [h for h in hs if h <= 1.6 * m] or hs
        sizes = [w.size_pt for w in rw if w.size_pt]
        if scanned and sizes:
            m_s = statistics.median(sizes)
            sizes = [v for v in sizes if 0.8 * m_s <= v <= 1.25 * m_s]
        r = Row(
            segments=segs,
            x0=min(w.x0 for w in rw), x1=max(w.x1 for w in rw),
            y0=min(w.y0 for w in rw), y1=max(w.y1 for w in rw),
            yc=statistics.median(w.yc for w in rw),
            h=float(np.percentile(hs, 40)),
            size_pt=statistics.median(sizes) if sizes else None,
        )
        rows.append(r)
    rows.sort(key=lambda r: r.yc)
    return rows


# --------------------------------------------------------------------------- #
# Rows -> paragraphs
# --------------------------------------------------------------------------- #
@dataclass
