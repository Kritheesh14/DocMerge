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
class Para:
    rows: List[Row]
    align: str = "left"           # left | center | right | justify
    left_indent: float = 0        # px
    first_indent: float = 0       # px (can be negative = hanging)
    size_pt: float = 12
    space_before_pt: float = 0
    line_mult: float = 1.0


def _page_geometry(rows: List[Row], page_w_px: float):
    single = [r for r in rows if not r.tabbed]
    wide = [r for r in single if (r.x1 - r.x0) > 0.5 * page_w_px]
    pool = wide or single or rows
    left = statistics.median(r.x0 for r in pool)
    right = statistics.median(r.x1 for r in pool)
    if not wide:
        # only short lines (a title + a few items): assume symmetric margins
        left = float(np.percentile([r.x0 for r in pool], 10))
        right = max(float(np.percentile([r.x1 for r in pool], 90)), page_w_px - left)
    return left, right


def _classify_rows(rows, page_w_px, left, right):
    cx = page_w_px / 2
    for r in rows:
        r.cls = "left"
        if r.tabbed:
            continue
        free_l, free_r = r.x0 - left, right - r.x1
        if abs((r.x0 + r.x1) / 2 - cx) < 0.03 * page_w_px and free_l > 0.06 * page_w_px \
                and free_r > 0.06 * page_w_px:
            r.cls = "center"
        elif free_r < 0.02 * page_w_px and free_l > 0.25 * page_w_px:
            r.cls = "right"


def _build_paragraphs(rows, page_w_px, left, right, size_of, pitch_px, scale):
    paras: List[Para] = []
    prev: Optional[Row] = None
    cur: List[Row] = []

    def should_break(p: Row, r: Row) -> bool:
        if p.tabbed or r.tabbed or p.cls != r.cls:
            return True
        sp, sr = size_of(p), size_of(r)
        if abs(sp - sr) > 0.15 * max(sp, sr):
            return True
        if r.yc - p.yc > 1.3 * pitch_px:
            return True
        if r.cls == "left":
            if p.x1 < right - 0.10 * page_w_px:          # previous line ended early
                return True
            if r.x0 > p.x0 + 0.03 * page_w_px:           # new line is indented
                return True
        return False

    def close():
        if cur:
            paras.append(Para(rows=list(cur)))
            cur.clear()

    for r in rows:
        if prev is not None and should_break(prev, r):
            close()
        cur.append(r)
        prev = r
    close()

    # per-paragraph formatting
    for p in paras:
        first = p.rows[0]
        p.size_pt = size_of(first)
        cls = first.cls
        if cls in ("center", "right"):
            p.align = cls
        elif first.tabbed:
            p.align = "left"
        else:
            rest_left = min(r.x0 for r in p.rows[1:]) if len(p.rows) > 1 else first.x0
            li = rest_left - left
            if len(p.rows) == 1:
                fi = first.x0 - left
                if fi > 0.1 * page_w_px:
                    p.left_indent, p.first_indent = fi, 0
                else:
                    p.left_indent, p.first_indent = 0, (fi if fi > 0.012 * page_w_px else 0)
            else:
                p.left_indent = max(li, 0) if li > 0.02 * page_w_px else 0
                fi = first.x0 - (left + p.left_indent)
                p.first_indent = fi if abs(fi) > 0.012 * page_w_px else 0
            if len(p.rows) >= 2 and all(r.x1 >= right - 0.025 * page_w_px for r in p.rows[:-1]):
                p.align = "justify"
    return paras


def _join_row_texts(rows: List[Row]):
    """Reflow rows into one list of (Word, glue, strip_hyphen); hyphenated line
    breaks are re-joined and tokens that touch on the page ("(" + "12.10") stay glued."""
    items = []
    for ri, r in enumerate(rows):
        ws = r.words
        for wi, w in enumerate(ws):
            glue = " "
            if wi < len(ws) - 1 and ws[wi + 1].x0 - w.x1 < 0.12 * max(w.h, 1):
                glue = ""
            if wi == len(ws) - 1 and ri < len(rows) - 1:
                nxt = rows[ri + 1].words[0].text if rows[ri + 1].words else ""
                if re.search(r"[A-Za-z]{2}-$", w.text) and nxt[:1].islower():
                    glue = ""
                    items.append((w, glue, True))     # True = strip trailing hyphen
                    continue
            items.append((w, glue, False))
    return items


# --------------------------------------------------------------------------- #
# Text layer vs. picture layer
# --------------------------------------------------------------------------- #
def _dark_ink(img_bgr):
    """Near-black, colourless pixels = typed/printed text.  Dark blue/violet stamp
    ink, coloured artwork and pale tints are NOT matched, so erasing text never
    damages stamps or pictures that happen to overlap it."""
    mx = img_bgr.max(axis=2).astype(np.int16)
    mn = img_bgr.min(axis=2).astype(np.int16)
    return (mx < 100) & ((mx - mn) < 70), (mx - mn)


def _big_graphic_zones(img_bgr):
    """Mask of large coloured areas (stamp-paper banner, photos, coloured logos),
    grown by a margin.  Small stamps/seals/signatures are deliberately not
    included - only things big enough to be the page's 'artwork'."""
    H, W = img_bgr.shape[:2]
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    col = ((hsv[..., 1] > 50) & (hsv[..., 2] > 100)).astype(np.uint8)
    col = cv2.morphologyEx(col, cv2.MORPH_CLOSE, np.ones((25, 25), np.uint8))
    n, labels, stats, _ = cv2.connectedComponentsWithStats(col, connectivity=8)
    zones = np.zeros((H, W), np.uint8)
    for i in range(1, n):
        if stats[i, cv2.CC_STAT_AREA] >= 0.01 * H * W:
            zones[labels == i] = 1
    if zones.any():
        zones = cv2.dilate(zones, np.ones((161, 161), np.uint8))   # ~0.27 inch margin at 300 dpi
    return zones > 0


def _drop_unreadable_rows(rows: List[Row], img_bgr) -> List[Row]:
    """Decide, line by line, whether a line is body text or part of a picture.

    A line is left as picture when much of its dark ink was NOT recognised as
    words AND it sits against large artwork (e.g. the Tamil/Devanagari line
    printed under a stamp-paper banner), or when almost none of its ink was
    readable at all.  Ordinary lines - even ones with a signature or seal
    touching them - stay editable text."""
    dark, _ = _dark_ink(img_bgr)
    zones = _big_graphic_zones(img_bgr)
    H, W = dark.shape
    keep = []
    for r in rows:
        y0, y1 = max(int(r.y0), 0), min(int(r.y1) + 1, H)
        x0, x1 = max(int(r.x0) - 300, 0), min(int(r.x1) + 300, W)
        total = int(dark[y0:y1, x0:x1].sum())
        if total < 300:
            keep.append(r)
            continue
        covered = sum(int(dark[max(int(w.y0), 0):min(int(w.y1) + 1, H),
                               max(int(w.x0), 0):min(int(w.x1) + 1, W)].sum()) for w in r.words)
        unread = 1 - covered / total
        near_art = bool(zones[y0:y1, max(int(r.x0), 0):min(int(r.x1), W)].any())
        if unread > 0.75 or (unread > 0.30 and near_art):
            continue
        keep.append(r)
    return keep


def _detect_underlines(img_bgr, words: List[Word]):
    """Find a drawn line right beneath a word.  The word is flagged `underline` (so
    Word underlines it) and the line is erased from the picture with the text."""
    H, W = img_bgr.shape[:2]
    mx = img_bgr.max(axis=2).astype(np.int16)
    spread = mx - img_bgr.min(axis=2).astype(np.int16)
    for w in words:
        x0, x1 = max(int(w.x0), 0), min(int(w.x1), W)
        ya, yb = int(w.y1) + 1, min(int(w.y1 + 0.55 * w.h) + 1, H)
        if x1 - x0 < 8 or yb - ya < 3:
            continue
        paper = float(np.percentile(mx[max(int(w.y0), 0):min(int(w.y1), H), x0:x1], 90))
        band = (mx[ya:yb, x0:x1] < 0.8 * paper) & (spread[ya:yb, x0:x1] < 90)
        if (band.mean(axis=1) >= 0.8).any():
            w.underline = True


def _erase_words(img_bgr, words: List[Word]):
    """Return a copy of the page with the text pixels of `words` painted over with
    the local paper colour.  Everything else (stamps, banners, photos, signatures,
    logos) is left exactly as scanned.  The ink threshold adapts to each word so
    light anti-aliased strokes disappear too (no ghost text behind the real text),
    while strongly coloured pixels (stamp ink) are never touched."""
    out = img_bgr.copy()
    H, W = out.shape[:2]
    mx_all = img_bgr.max(axis=2).astype(np.int16)
    spread_all = mx_all - img_bgr.min(axis=2).astype(np.int16)
    kernel = np.ones((11, 11), np.uint8)
    for w in words:
        x0, y0 = max(int(w.x0) - 3, 0), max(int(w.y0) - 3, 0)
        x1, y1 = min(int(w.x1) + 4, W), min(int(w.y1) + 4 + (int(0.6 * w.h) if w.underline else 0), H)
        if x1 <= x0 or y1 <= y0:
            continue
        mx, spread = mx_all[y0:y1, x0:x1], spread_all[y0:y1, x0:x1]
        paper_lvl = float(np.percentile(mx, 90))
        ink = (mx < 0.80 * paper_lvl) & (spread < 90)      # clearly darker than paper, not stamp-coloured
        if int(ink.sum()) < 5:
            continue
        grown = (cv2.dilate(ink.astype(np.uint8), kernel) > 0) & (spread < 90) & (mx < 0.975 * paper_lvl)
        grown |= ink
        patch = out[y0:y1, x0:x1]
        paper_px = img_bgr[y0:y1, x0:x1][~grown]
        paper = np.percentile(paper_px, 90, axis=0) if paper_px.size > 30 else 255
        patch[grown] = paper
    return out


def _has_graphics(img_bgr) -> bool:
    """Is there anything left on the page besides blank paper (banner, stamp,
    photo, logo, signature, ruled lines ...)?"""
    H, W = img_bgr.shape[:2]
    m = max(int(0.02 * min(H, W)), 1)
    inner = img_bgr[m:H - m, m:W - m]
    hsv = cv2.cvtColor(inner, cv2.COLOR_BGR2HSV)
    gray = cv2.cvtColor(inner, cv2.COLOR_BGR2GRAY)
    ink = ((gray < 190) | ((hsv[..., 1] > 45) & (hsv[..., 2] > 60))).astype(np.uint8)
    ink = cv2.morphologyEx(ink, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    return ink.mean() > 0.004


def _encode_background(img_bgr, max_side=2600, quality=82) -> bytes:
    h, w = img_bgr.shape[:2]
    f = min(1.0, max_side / max(h, w))
    if f < 1.0:
        img_bgr = cv2.resize(img_bgr, None, fx=f, fy=f, interpolation=cv2.INTER_AREA)
    ok, buf = cv2.imencode(".jpg", img_bgr, [cv2.IMWRITE_JPEG_QUALITY, quality])
    return buf.tobytes()


def _digital_background(src_doc, page_no, dpi) -> Optional[bytes]:
    """Picture layer of a normal (text-layer) page: the page with its text removed."""
    import pymupdf
    tmp = pymupdf.open()
    try:
        tmp.insert_pdf(src_doc, from_page=page_no, to_page=page_no)
        pg = tmp[0]
        pg.add_redact_annot(pg.rect)
        pg.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                            text=pymupdf.PDF_REDACT_TEXT_REMOVE)
        img, _ = _render(pg, min(dpi, 200))
    except Exception:
        return None
    finally:
        tmp.close()
    return _encode_background(img) if _has_graphics(img) else None


def _add_page_picture(section, jpg: bytes, width_pt, height_pt):
    """Put the picture layer BEHIND the text, full-page, as a floating image in
    the section's first-page header (so editing the body can never delete it)."""
    import io
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Pt

    section.different_first_page_header_footer = True
    hdr = section.first_page_header
    hdr.is_linked_to_previous = False
    par = hdr.paragraphs[0]
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.line_spacing = Pt(1)          # keep header from pushing the body down
    run = par.add_run()
    run.font.size = Pt(1)
    run.add_picture(io.BytesIO(jpg), width=Pt(width_pt), height=Pt(height_pt))

    inline = run._r.xpath(".//wp:inline")[0]
    graphic = inline.xpath("./a:graphic")[0]
    doc_pr = inline.xpath("./wp:docPr")[0]
    cx, cy = inline.xpath("./wp:extent")[0].get("cx"), inline.xpath("./wp:extent")[0].get("cy")
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic")} distT="0" distB="0" distL="0" distR="0" '
        f'simplePos="0" relativeHeight="0" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'<wp:docPr id="{doc_pr.get("id")}" name="Page picture (stamps, logos, images)"/>'
        f'<wp:cNvGraphicFramePr/></wp:anchor>')
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


# --------------------------------------------------------------------------- #
# Public entry point
# --------------------------------------------------------------------------- #
def analyse_pdf(pdf_path, dpi=300, skip_stamps=None):
    """Phases 1+2, shared by the Word and PowerPoint builders.

    Reads every page (OCR for scans, the text layer for normal pages), works out
    rows, bold/underline, font sizes and the picture layer.  Returns
    (pages, body_pt, make_size_of)."""
    if skip_stamps is None:
        skip_stamps = os.environ.get("DOCMERGE_KEEP_STAMPS", "0") != "1"
    import pymupdf

    src = pymupdf.open(pdf_path)
    pages: List[PageData] = []
    try:
        if src.page_count == 0:
            raise ValueError("The PDF has no pages.")
        ocr = None  # created lazily, only if a scanned page exists

        # ---------------- phase 1: get words + rows for every page ----------
        mixed_doc = any(page_is_scanned(p) for p in src)
        for page in src:
            scanned = page_is_scanned(page)
            img, scale = _render(page, dpi)
            pd = PageData(page.rect.width, page.rect.height, scale, scanned=scanned)
            if scanned:
                if ocr is None:
                    ocr = _get_tesseract()
                pyt, langs = ocr
                words, img, gray = _ocr_page(pyt, img, langs)
                words = _clean_scan_words(words, img, gray, skip_stamps)
                _refine_outlier_heights(gray, words)
                _mark_bold(gray, words)
                _estimate_sizes_from_widths(words, scale)
                if gray.shape[1] != int(round(pd.width_pt * scale)):   # rotated by orientation fix
                    pd.width_pt, pd.height_pt = gray.shape[1] / scale, gray.shape[0] / scale
                pd.rows = _drop_unreadable_rows(_build_rows(words, True), img)
                kept = [w for r in pd.rows for w in r.words]
                _detect_underlines(img, kept)
                # picture layer = the scan with ONLY the converted text erased
                residue = _erase_words(img, kept)
                if _has_graphics(residue):
                    pd.background = _encode_background(residue)
                if not pd.rows and not pd.background:
                    pd.note = "[No text could be recognised on this page]"
            else:
                words = _text_layer_words(page, scale)
                pd.rows = _build_rows(words, False)
                if mixed_doc:
                    pd.background = _digital_background(src, page.number, dpi)
            pages.append(pd)
    finally:
        src.close()

    # ---------------- phase 2: document-wide font calibration --------------
    # Row sizes come from word widths (scans) or the PDF itself (text pages).
    # Snap rows close to the body size onto it so the document stays tidy.
    all_sizes = [r.size_pt for p in pages for r in p.rows if r.size_pt and not r.tabbed]
    body_pt = round(2 * statistics.median(all_sizes)) / 2 if all_sizes else 12.0
    body_pt = min(max(body_pt, 8.0), 16.0)
    scan_hs = [r.h for p in pages if p.scanned for r in p.rows if not r.tabbed]
    body_h = statistics.median(scan_hs) if scan_hs else None

    def make_size_of(p: PageData):
        def size_of(r: Row):
            if r.size_pt:
                v = round(2 * r.size_pt) / 2
                return body_pt if abs(v - body_pt) <= 0.10 * body_pt else min(max(v, 6.0), 72.0)
            if body_h and p.scanned:                      # fall back to glyph height
                ratio = r.h / body_h
                if abs(ratio - 1) < 0.12:
                    return body_pt
                return min(max(round(2 * body_pt * ratio) / 2, 6.0), 48.0)
            return body_pt
        return size_of

    return pages, body_pt, make_size_of


def pdf_to_docx_ocr(pdf_path, output_path, dpi=300, font="Times New Roman",
                    skip_stamps=None):
    """Convert a (partly) scanned PDF to a Word file with real, editable text.

    skip_stamps: ignore vividly coloured ink (rubber stamps, seals, pen
        signatures) when the rest of the page is dark text.  Default True;
        set the environment variable DOCMERGE_KEEP_STAMPS=1 to turn it off.
    """
    if skip_stamps is None:
        skip_stamps = os.environ.get("DOCMERGE_KEEP_STAMPS", "0") != "1"
    import pymupdf
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.shared import Pt, Emu

    pages, body_pt, make_size_of = analyse_pdf(pdf_path, dpi, skip_stamps)

    # ---------------- phase 3: write the Word file -------------------------
    doc = Document()
    for z in doc.settings.element.findall(qn("w:zoom")):   # python-docx template quirk
        if z.get(qn("w:percent")) is None:
            z.set(qn("w:percent"), "100")
    normal = doc.styles["Normal"]
    normal.font.name = font
    normal.font.size = Pt(body_pt)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.widow_control = False

    align_map = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                 "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}

    def px2pt(v, pg):
        return v / pg.scale

    for pi, pg in enumerate(pages):
        section = doc.sections[0] if pi == 0 else doc.add_section(WD_SECTION.NEW_PAGE)
        section.page_width, section.page_height = Pt(pg.width_pt), Pt(pg.height_pt)
        W_px = pg.width_pt * pg.scale
        rows = pg.rows
        if pg.background:
            _add_page_picture(section, pg.background, pg.width_pt, pg.height_pt)
        else:
            # Pages without a picture get their own EMPTY first-page header.  Word
            # otherwise lets a section inherit the previous section's header, so a
            # logo from page 1 could show up on later pages (especially after the
            # document is merged with others).
            section.different_first_page_header_footer = True
            section.first_page_header.is_linked_to_previous = False

        if not rows:
            for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
                setattr(section, m, Pt(54))
            if pg.note:
                para = doc.add_paragraph()
                run = para.add_run(pg.note)
                run.italic = True
            else:
                doc.add_paragraph()
            continue

        left, right = _page_geometry(rows, W_px)
        _classify_rows(rows, W_px, left, right)
        size_of = make_size_of(pg)

        # typical line pitch inside a paragraph (px)
        ref_h = statistics.median(r.h for r in rows)
        diffs = [b.yc - a.yc for a, b in zip(rows, rows[1:])
                 if not a.tabbed and not b.tabbed and a.cls == b.cls
                 and 1.0 * ref_h < b.yc - a.yc < 4.0 * ref_h]
        if diffs:
            low = float(np.percentile(diffs, 20))
            tight = [d for d in diffs if d <= 1.2 * low]    # line-to-line, not para-to-para
            pitch_px = float(statistics.median(tight))
        else:
            pitch_px = 1.45 * ref_h
        pitch_pt = px2pt(pitch_px, pg)

        paras = _build_paragraphs(rows, W_px, left, right, size_of, pitch_px, pg.scale)

        # line spacing as a Word "multiple" (single spacing ~= 1.15 x font size)
        body_here = statistics.median(p.size_pt for p in paras)
        mult = pitch_pt / (1.15 * body_here)
        mult = 1.0 if mult < 1.07 else min(round(mult * 20) / 20, 3.0)

        # margins
        lm = max(px2pt(left, pg), 18.0)
        rm = max(pg.width_pt - px2pt(right, pg), 18.0)
        lm, rm = min(lm, pg.width_pt * 0.3), min(rm, pg.width_pt * 0.3)
        section.left_margin, section.right_margin = Pt(lm), Pt(rm)
        first_lh = (mult if len(paras[0].rows) > 1 else 1.0) * 1.15 * paras[0].size_pt
        section.top_margin = Pt(max(px2pt(rows[0].yc, pg) - 0.6 * first_lh, 18.0))
        section.bottom_margin = Pt(28)
        section.header_distance = Pt(12)
        section.footer_distance = Pt(12)

        prev_yc = None
        for p in paras:
            first = p.rows[0]
            par = doc.add_paragraph()
            pf = par.paragraph_format
            pf.alignment = align_map[p.align]
            pf.left_indent = Pt(px2pt(p.left_indent, pg)) if p.left_indent else None
            if p.first_indent:
                pf.first_line_indent = Pt(px2pt(p.first_indent, pg))
            multi = len(p.rows) > 1
            p_mult = mult if (multi or p.size_pt <= body_here * 1.1) else 1.0
            pf.line_spacing = p_mult
            lh_pt = p_mult * 1.15 * p.size_pt
            if prev_yc is not None:
                gap_pt = px2pt(first.yc - prev_yc, pg)
                pf.space_before = Pt(max(0.0, round(gap_pt - lh_pt, 1)))
            prev_yc = p.rows[-1].yc

            def add_run(text, w):
                if not text:
                    return None
                run = par.add_run(text)
                run.bold = True if w.bold else None
                run.italic = True if w.italic else None
                run.underline = True if w.underline else None
                sz = round(2 * w.size_pt) / 2 if (w.exact and w.size_pt) else p.size_pt
                if abs(sz - normal.font.size.pt) > 0.01:
                    run.font.size = Pt(sz)
                if w.font:
                    run.font.name = w.font
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), w.font)
                return run

            if first.tabbed:                       # e.g. LESSOR ......... LESSEE
                for seg in first.segments:
                    pf.tab_stops.add_tab_stop(Pt(max(px2pt(seg[0].x0 - left, pg), 1.0)),
                                              WD_TAB_ALIGNMENT.LEFT)
                for si, seg in enumerate(first.segments):
                    if si > 0 or seg[0].x0 - left > 0.02 * W_px:
                        par.add_run("\t")
                    for wi, w in enumerate(seg):
                        touching = wi < len(seg) - 1 and seg[wi + 1].x0 - w.x1 < 0.12 * max(w.h, 1)
                        add_run(w.text + (" " if wi < len(seg) - 1 and not touching else ""), w)
            else:
                items = _join_row_texts(p.rows)
                # merge neighbouring words that share the same formatting into runs
                buf, buf_w = "", None
                for w, glue, strip_hyph in items:
                    txt = w.text[:-1] if strip_hyph else w.text
                    key = (w.bold, w.italic, w.font, w.size_pt, w.underline)
                    if buf_w is not None and key != (buf_w.bold, buf_w.italic, buf_w.font, buf_w.size_pt, buf_w.underline):
                        add_run(buf, buf_w)
                        buf = ""
                    buf_w = w if buf == "" else buf_w
                    buf += txt + glue
                add_run(buf.rstrip(), buf_w) if buf_w is not None else None

    doc.save(output_path)
    return output_path


# --------------------------------------------------------------------------- #
# PowerPoint output
# --------------------------------------------------------------------------- #
def _line_pitch_px(rows: List[Row]) -> float:
    """Typical baseline-to-baseline distance inside a paragraph (px)."""
    ref_h = statistics.median(r.h for r in rows)
    diffs = [b.yc - a.yc for a, b in zip(rows, rows[1:])
             if not a.tabbed and not b.tabbed and a.cls == b.cls
             and 1.0 * ref_h < b.yc - a.yc < 4.0 * ref_h]
    if not diffs:
        return 1.45 * ref_h
    low = float(np.percentile(diffs, 20))
    return float(statistics.median([d for d in diffs if d <= 1.2 * low]))


def pdf_to_pptx_ocr(pdf_path, output_path, dpi=300, font="Times New Roman",
                    skip_stamps=None):
    """Convert a (partly) scanned PDF to PowerPoint: one slide per page.

    Same engine as the Word converter.  Each slide gets
      * the picture layer full-slide, at the back (stamps, logos, photos, ...),
      * the body text as real text boxes at their original positions.
    """
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
    from pptx.util import Emu, Pt
    import io

    pages, body_pt, make_size_of = analyse_pdf(pdf_path, dpi, skip_stamps)
    E = 12700                                              # EMU per point
    prs = Presentation()
    prs.slide_width = Emu(int(pages[0].width_pt * E))
    prs.slide_height = Emu(int(pages[0].height_pt * E))
    blank = prs.slide_layouts[6]
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                 "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}

    for pg in pages:
        slide = prs.slides.add_slide(blank)
        k = min(prs.slide_width / (pg.width_pt * E), prs.slide_height / (pg.height_pt * E))
        px = lambda v: v / pg.scale * k * E                 # page px -> slide EMU
        pt_ = lambda v: v / pg.scale * k                    # page px -> slide points

        if pg.background:
            slide.shapes.add_picture(io.BytesIO(pg.background), 0, 0,
                                     prs.slide_width, prs.slide_height)
        rows = pg.rows
        if not rows:
            if pg.note:
                tb = slide.shapes.add_textbox(Emu(int(36 * E)), Emu(int(36 * E)),
                                              Emu(int(400 * E)), Emu(int(30 * E)))
                tb.text_frame.text = pg.note
            continue

        W_px = pg.width_pt * pg.scale
        left, right = _page_geometry(rows, W_px)
        _classify_rows(rows, W_px, left, right)
        size_of = make_size_of(pg)
        pitch_px = _line_pitch_px(rows)
        paras = _build_paragraphs(rows, W_px, left, right, size_of, pitch_px, pg.scale)

        def style_run(run, w, size):
            f = run.font
            f.name = font
            f.size = Pt(min(max(round(2 * (w.size_pt if (w.exact and w.size_pt) else size) * k) / 2, 4), 200))
            f.bold = True if w.bold else None
            f.italic = True if w.italic else None
            f.underline = True if w.underline else None
            f.color.rgb = RGBColor(0, 0, 0)
            if w.font:
                f.name = w.font

        for p in paras:
            first = p.rows[0]
            n = len(p.rows)
            line_pt = pt_(pitch_px) if n > 1 else max(pt_(first.h) * 1.45, p.size_pt * k * 1.2)
            top_px = first.yc - (0.5 * line_pt / k * pg.scale)
            if first.tabbed:                       # each tab segment = its own box
                for seg in first.segments:
                    x0, x1 = min(w.x0 for w in seg), max(w.x1 for w in seg)
                    tb = slide.shapes.add_textbox(Emu(int(px(x0))), Emu(int(px(top_px))),
                                                  Emu(int(px(x1 - x0) * 1.08 + 20 * E)), Emu(int(line_pt * E)))
                    tf = tb.text_frame
                    tf.word_wrap = False
                    tf.auto_size = MSO_AUTO_SIZE.NONE
                    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                    par = tf.paragraphs[0]
                    par.line_spacing = Pt(line_pt)
                    for wi, w in enumerate(seg):
                        run = par.add_run()
                        run.text = w.text + (" " if wi < len(seg) - 1 else "")
                        style_run(run, w, p.size_pt)
                continue

            if p.align in ("center", "right"):
                bx0, bx1 = left, right
            else:
                bx0 = left + p.left_indent
                bx1 = max(right, max(r.x1 for r in p.rows))
            width = px(bx1 - bx0) * 1.03                   # tiny slack so lines don't wrap early
            tb = slide.shapes.add_textbox(Emu(int(px(bx0))), Emu(int(px(top_px))),
                                          Emu(int(width)), Emu(int(line_pt * n * E)))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            par = tf.paragraphs[0]
            par.alignment = align_map[p.align]
            par.line_spacing = Pt(line_pt)
            if p.first_indent and p.align in ("left", "justify"):
                pPr = par._p.get_or_add_pPr()
                pPr.set("marL", "0")
                pPr.set("indent", str(int(px(p.first_indent))))

            buf, buf_w = "", None
            for w, glue, strip_hyph in _join_row_texts(p.rows):
                txt = w.text[:-1] if strip_hyph else w.text
                key = (w.bold, w.italic, w.font, w.size_pt, w.underline)
                if buf_w is not None and key != (buf_w.bold, buf_w.italic, buf_w.font, buf_w.size_pt, buf_w.underline):
                    run = par.add_run(); run.text = buf; style_run(run, buf_w, p.size_pt); buf = ""
                buf_w = w if buf == "" else buf_w
                buf += txt + glue
            if buf_w is not None:
                run = par.add_run(); run.text = buf.rstrip(); style_run(run, buf_w, p.size_pt)

    prs.save(output_path)
    return output_path
