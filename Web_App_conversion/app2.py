import io
import os
import shutil
import socket
import subprocess
import tempfile
import time
import uuid
import zipfile
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file, session

app = Flask(__name__)
app.secret_key = os.urandom(24)

UPLOAD_FOLDER = tempfile.mkdtemp(prefix="merger_")
PDF_EXTS, PPT_EXTS, WORD_EXTS = {".pdf"}, {".pptx", ".ppt"}, {".docx", ".doc"}
ALLOWED_EXTENSIONS = PDF_EXTS | PPT_EXTS | WORD_EXTS
MAX_FILES = 20

# Point-to-EMU conversion factor used when laying out converted PPTX slides
PT_TO_EMU = 12700


def allowed(filename):
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


def kind_of(name_or_ext):
    """'pdf' | 'ppt' | 'word' for a filename or extension (None if unsupported)."""
    ext = name_or_ext.lower() if name_or_ext.startswith(".") else Path(name_or_ext).suffix.lower()
    return "pdf" if ext in PDF_EXTS else "ppt" if ext in PPT_EXTS else "word" if ext in WORD_EXTS else None


def session_dir(sid):
    d = Path(UPLOAD_FOLDER) / sid
    d.mkdir(parents=True, exist_ok=True)
    return d


@app.after_request
def no_cache(resp):
    """Always serve fresh HTML/CSS/JS so UI updates show up without a hard refresh."""
    if request.path == "/" or request.path.startswith("/static/"):
        resp.headers["Cache-Control"] = "no-store"
    return resp


@app.route("/")
def index():
    if "sid" not in session:
        session["sid"] = str(uuid.uuid4())
    return render_template("index.html", v=int(time.time()))


@app.route("/upload", methods=["POST"])
def upload():
    sid = session.get("sid", str(uuid.uuid4()))
    session["sid"] = sid
    sdir = session_dir(sid)

    order_file = sdir / "order.txt"
    files = order_file.read_text().splitlines() if order_file.exists() else []

    if len(files) >= MAX_FILES:
        return jsonify({"error": f"Maximum {MAX_FILES} files allowed."}), 400

    uploaded = request.files.getlist("files")
    added = []
    for f in uploaded:
        if len(files) >= MAX_FILES:
            break
        if not f.filename or not allowed(f.filename):
            continue
        safe_name = f"{uuid.uuid4().hex}_{Path(f.filename).name}"
        dest = sdir / safe_name
        f.save(dest)
        entry = f"{safe_name}|||{f.filename}"
        files.append(entry)
        added.append({"id": safe_name, "name": f.filename,
                      "ext": Path(f.filename).suffix.lower()})

    order_file.write_text("\n".join(files))
    return jsonify({"added": added, "total": len(files)})


@app.route("/files")
def list_files():
    sid = session.get("sid")
    if not sid:
        return jsonify({"files": []})
    sdir = session_dir(sid)
    order_file = sdir / "order.txt"
    if not order_file.exists():
        return jsonify({"files": []})
    result = []
    for line in order_file.read_text().splitlines():
        if "|||" not in line:
            continue
        safe, orig = line.split("|||", 1)
        result.append({"id": safe, "name": orig,
                        "ext": Path(orig).suffix.lower()})
    return jsonify({"files": result})


@app.route("/reorder", methods=["POST"])
def reorder():
    sid = session.get("sid")
    if not sid:
        return jsonify({"ok": False}), 400
    sdir = session_dir(sid)
    order_file = sdir / "order.txt"
    new_ids = request.json.get("ids", [])
    if not order_file.exists():
        return jsonify({"ok": False}), 400

    mapping = {}
    for line in order_file.read_text().splitlines():
        if "|||" in line:
            safe, orig = line.split("|||", 1)
            mapping[safe] = orig

    new_lines = [f"{nid}|||{mapping[nid]}" for nid in new_ids if nid in mapping]
    order_file.write_text("\n".join(new_lines))
    return jsonify({"ok": True})


@app.route("/remove", methods=["POST"])
def remove():
    sid = session.get("sid")
    if not sid:
        return jsonify({"ok": False}), 400
    sdir = session_dir(sid)
    order_file = sdir / "order.txt"
    file_id = request.json.get("id")
    if not order_file.exists():
        return jsonify({"ok": False}), 400

    lines = order_file.read_text().splitlines()
    new_lines = [l for l in lines if not l.startswith(file_id + "|||")]
    order_file.write_text("\n".join(new_lines))

    target = sdir / file_id
    if target.exists():
        target.unlink()
    return jsonify({"ok": True})


@app.route("/clear", methods=["POST"])
def clear():
    sid = session.get("sid")
    if not sid:
        return jsonify({"ok": True})
    sdir = session_dir(sid)
    if sdir.exists():
        shutil.rmtree(sdir)
    sdir.mkdir(parents=True, exist_ok=True)
    return jsonify({"ok": True})


@app.route("/merge", methods=["POST"])
def merge():
    sid = session.get("sid")
    if not sid:
        return jsonify({"error": "No session"}), 400
    sdir = session_dir(sid)
    order_file = sdir / "order.txt"
    if not order_file.exists():
        return jsonify({"error": "No files uploaded"}), 400

    entries = [(line.split("|||")[0], line.split("|||")[1])
               for line in order_file.read_text().splitlines() if "|||" in line]
    if len(entries) < 2:
        return jsonify({"error": "Upload at least 2 files"}), 400

    req_data = request.get_json(silent=True) or {}
    custom_name = req_data.get("filename", "").strip()
    if not custom_name:
        custom_name = "merged"

    paths = [str(sdir / safe) for safe, _ in entries]
    kinds = {kind_of(orig) for _, orig in entries}
    all_pdf, all_pptx, all_word = kinds <= {"pdf"}, kinds <= {"ppt"}, kinds <= {"word"}

    # mode comes from the console: pdf | pptx | docx | mixed (omitted = auto-detect)
    mode = (req_data.get("mode") or "auto").lower()
    if mode == "pdf" and not all_pdf:
        return jsonify({"error": "Queue has files that aren't PDFs. Use Mixed."}), 400
    if mode in ("pptx", "ppt") and not all_pptx:
        return jsonify({"error": "Queue has files that aren't presentations. Use Mixed."}), 400
    if mode in ("docx", "word") and not all_word:
        return jsonify({"error": "Queue has files that aren't Word documents. Use Mixed."}), 400
    use_mixed = mode == "mixed" or (mode == "auto" and not (all_pdf or all_pptx or all_word))

    tmpdir = tempfile.mkdtemp(prefix="merge_")
    try:
        if not use_mixed and all_pdf:
            out, mime, dl_name = merge_pdfs(paths), "application/pdf", f"{custom_name}.pdf"
        elif not use_mixed and all_pptx:
            out, mime, dl_name = (merge_pptx(paths), PPTX_MIME, f"{custom_name}.pptx")
        elif not use_mixed and all_word:
            out, mime, dl_name = (merge_docx(paths), DOCX_MIME, f"{custom_name}.docx")
        else:
            # any mix of PDF / PowerPoint / Word -> one PDF
            pdf_paths = [p if kind_of(orig) == "pdf" else office_to_pdf(p, tmpdir)
                         for p, (_, orig) in zip(paths, entries)]
            out, mime, dl_name = merge_pdfs(pdf_paths), "application/pdf", f"{custom_name}.pdf"

        return send_file(out, mimetype=mime,
                         as_attachment=True, download_name=dl_name)
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


@app.route("/convert/<kind>", methods=["POST"])
def convert(kind):
    """Convert files to Word (kind=word), PowerPoint (kind=ppt) or PDF (kind=pdf).

    Accepts PDF, PowerPoint and Word files.  Anything that isn't a PDF is first
    turned into a PDF, then converted on to the target.  Files that are already
    in the target format are skipped.  Takes either JSON {"ids": [...]} naming
    files already in the session queue (used by the console), or a legacy
    multipart upload with a single "file".  One result is returned directly;
    several are returned as a zip."""
    targets = {  # kind -> (output ext, mime, PDF->target function, kind of file to skip)
        "word": (".docx", DOCX_MIME, pdf_to_docx, "word"),
        "ppt":  (".pptx", PPTX_MIME, pdf_to_pptx, "ppt"),
        "pdf":  (".pdf", "application/pdf", None, "pdf"),
    }
    if kind not in targets:
        return jsonify({"error": "Unknown conversion."}), 404
    ext, mime, fn, skip_kind = targets[kind]

    tmpdir = tempfile.mkdtemp(prefix="conv_")
    try:
        sources = []  # (path, display stem, original filename)
        f = request.files.get("file")
        if f:
            if not f.filename or not allowed(f.filename):
                return jsonify({"error": "Please provide a PDF, PowerPoint or Word file."}), 400
            src = os.path.join(tmpdir, "input" + Path(f.filename).suffix.lower())
            f.save(src)
            sources.append((src, Path(f.filename).stem, f.filename))
        else:
            sid = session.get("sid")
            order_file = session_dir(sid) / "order.txt" if sid else None
            if not order_file or not order_file.exists():
                return jsonify({"error": "No files uploaded"}), 400
            mapping = dict(line.split("|||", 1) for line in order_file.read_text().splitlines() if "|||" in line)
            for fid in (request.get_json(silent=True) or {}).get("ids", []):
                orig = mapping.get(fid)
                if orig and allowed(orig):
                    sources.append((str(session_dir(sid) / fid), Path(orig).stem, orig))

        sources = [s_ for s_ in sources if kind_of(s_[2]) != skip_kind]   # already in target format
        if not sources:
            return jsonify({"error": "Nothing to convert: those files are already in that format."}), 400

        results, used = [], set()
        for i, (src, stem, orig) in enumerate(sources):
            name, n = f"{stem}{ext}", 2
            while name in used:
                name, n = f"{stem} ({n}){ext}", n + 1
            used.add(name)
            out = os.path.join(tmpdir, f"out_{i}{ext}")
            try:
                if kind == "pdf":                      # Word / PowerPoint -> PDF
                    shutil.copyfile(office_to_pdf(src, tmpdir), out)
                else:
                    pdf = src if kind_of(orig) == "pdf" else office_to_pdf(src, tmpdir)
                    fn(pdf, out)
            except Exception as e:
                return jsonify({"error": f"Conversion failed for {orig}: {e}"}), 500
            results.append((out, name))

        if len(results) == 1:
            data = io.BytesIO(Path(results[0][0]).read_bytes())
            return send_file(data, mimetype=mime, as_attachment=True, download_name=results[0][1])
        data = io.BytesIO()
        with zipfile.ZipFile(data, "w", zipfile.ZIP_DEFLATED) as z:
            for out, name in results:
                z.write(out, name)
        data.seek(0)
        return send_file(data, mimetype="application/zip", as_attachment=True,
                         download_name=f"converted_{kind}.zip")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def pdf_to_docx(pdf_path, output_path):
    """Convert a PDF into an editable Word document.

    * Normal PDFs (real text) -> pdf2docx, which preserves layout, tables, images.
    * Scanned PDFs (pages that are only pictures, or a picture with a hidden
      OCR layer) -> OCR via ocr_docx.py, so the text comes out as real,
      editable Word paragraphs instead of one big image.  Mixed PDFs are handled
      page by page.
    """
    from ocr_docx import pdf_has_scanned_pages, pdf_to_docx_ocr

    if pdf_has_scanned_pages(pdf_path):
        return pdf_to_docx_ocr(pdf_path, output_path)

    from pdf2docx import Converter

    cv = Converter(pdf_path)
    try:
        cv.convert(output_path)
    finally:
        cv.close()
    return output_path


def pdf_to_pptx(pdf_path, output_path):
    """Convert a PDF into a PowerPoint deck, one slide per page. Text is
    rebuilt as real, editable text boxes positioned to match the original
    layout (best-effort — not a pixel-perfect image copy), and any raster
    images on the page are placed at their original position and size."""
    # Scanned pages (a picture with no real text, or a hidden OCR layer) go through
    # the OCR engine: real, editable text boxes over the page's picture layer
    # (stamps, logos, photos).  Normal PDFs keep using the exact-position path below.
    from ocr_docx import pdf_has_scanned_pages, pdf_to_pptx_ocr
    if pdf_has_scanned_pages(pdf_path):
        return pdf_to_pptx_ocr(pdf_path, output_path)

    import pymupdf
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor

    doc = pymupdf.open(pdf_path)
    try:
        if doc.page_count == 0:
            raise ValueError("The PDF has no pages.")

        prs = Presentation()
        first_page = doc[0]
        prs.slide_width = Emu(int(first_page.rect.width * PT_TO_EMU))
        prs.slide_height = Emu(int(first_page.rect.height * PT_TO_EMU))
        blank_layout = prs.slide_layouts[6]

        for page in doc:
            slide = prs.slides.add_slide(blank_layout)

            # Place images first so text boxes render above them.
            for img_info in page.get_image_info(xrefs=True):
                xref = img_info.get("xref", 0)
                bbox = img_info["bbox"]
                if not xref or bbox[2] <= bbox[0] or bbox[3] <= bbox[1]:
                    continue
                try:
                    image_bytes = doc.extract_image(xref)["image"]
                    slide.shapes.add_picture(
                        io.BytesIO(image_bytes),
                        Emu(int(bbox[0] * PT_TO_EMU)),
                        Emu(int(bbox[1] * PT_TO_EMU)),
                        Emu(int((bbox[2] - bbox[0]) * PT_TO_EMU)),
                        Emu(int((bbox[3] - bbox[1]) * PT_TO_EMU)),
                    )
                except Exception:
                    pass  # skip images pptx/pillow can't decode (e.g. some CMYK/JBIG2)

            for block in page.get_text("dict").get("blocks", []):
                if block.get("type") != 0:
                    continue  # skip image blocks, already handled above
                bx0, by0, bx1, by1 = block["bbox"]
                if bx1 <= bx0 or by1 <= by0:
                    continue

                textbox = slide.shapes.add_textbox(
                    Emu(int(bx0 * PT_TO_EMU)), Emu(int(by0 * PT_TO_EMU)),
                    Emu(int(max(bx1 - bx0, 10) * PT_TO_EMU)),
                    Emu(int(max(by1 - by0, 10) * PT_TO_EMU)),
                )
                tf = textbox.text_frame
                tf.word_wrap = True
                for margin in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
                    setattr(tf, margin, 0)

                first_para = True
                for line in block.get("lines", []):
                    para = tf.paragraphs[0] if first_para else tf.add_paragraph()
                    first_para = False
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if not text:
                            continue
                        run = para.add_run()
                        run.text = text
                        run.font.size = Pt(max(span.get("size", 12), 6))
                        flags = span.get("flags", 0)
                        run.font.bold = bool(flags & (1 << 4))
                        run.font.italic = bool(flags & (1 << 1))
                        font_name = span.get("font", "")
                        if font_name:
                            run.font.name = font_name.split("-")[0].split(",")[0]
                        color_int = span.get("color", 0)
                        try:
                            run.font.color.rgb = RGBColor(
                                (color_int >> 16) & 255,
                                (color_int >> 8) & 255,
                                color_int & 255,
                            )
                        except Exception:
                            pass

        prs.save(output_path)
        return output_path
    finally:
        doc.close()


def merge_pdfs(paths):
    from pypdf import PdfWriter, PdfReader
    writer = PdfWriter()
    for p in paths:
        for page in PdfReader(p).pages:
            writer.add_page(page)
    out = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
    writer.write(out)
    out.close()
    return out.name


def merge_pptx(paths):
    import copy
    from pptx import Presentation
    tmp = tempfile.mkdtemp(prefix="pptx_")
    try:
        paths = [ensure_modern(p, tmp) for p in paths]
        return _merge_pptx_modern(paths, copy, Presentation)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _merge_pptx_modern(paths, copy, Presentation):
    base = Presentation(paths[0])
    for p in paths[1:]:
        src = Presentation(p)
        for slide in src.slides:
            layout_idx = min(
                len(base.slide_layouts) - 1,
                src.slides.index(slide)
            )
            new_slide = base.slides.add_slide(base.slide_layouts[layout_idx])
            for ph in new_slide.placeholders:
                ph._element.getparent().remove(ph._element)
            for shape in slide.shapes:
                new_slide.shapes._spTree.insert(2, copy.deepcopy(shape._element))
    out = tempfile.NamedTemporaryFile(suffix=".pptx", delete=False)
    out.close()
    base.save(out.name)
    return out.name


def pptx_to_pdf(pptx_path, out_dir):
    import win32com.client
    import pythoncom
    
    pythoncom.CoInitialize()
    
    abs_pptx_path = os.path.abspath(pptx_path)
    output_pdf_path = os.path.abspath(os.path.join(out_dir, Path(pptx_path).stem + ".pdf"))
    
    powerpoint = None
    presentation = None
    try:
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        presentation = powerpoint.Presentations.Open(abs_pptx_path, WithWindow=False)
        presentation.SaveAs(output_pdf_path, FileFormat=32)
        
    except Exception as e:
        raise RuntimeError(f"Native Windows PowerPoint conversion failed: {str(e)}")
    finally:
        if presentation:
            presentation.Close()
        if powerpoint:
            powerpoint.Quit()
        pythoncom.CoUninitialize()
            
    if not os.path.exists(output_pdf_path):
        raise FileNotFoundError("PowerPoint completed execution, but the output PDF path is missing.")
        
    return output_pdf_path


def docx_to_pdf(docx_path, out_dir):
    """Word (.docx/.doc) -> PDF using the installed Microsoft Word (Windows)."""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    abs_in = os.path.abspath(docx_path)
    out_pdf = os.path.abspath(os.path.join(out_dir, Path(docx_path).stem + ".pdf"))
    word = doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(abs_in, ReadOnly=True, AddToRecentFiles=False, Visible=False)
        doc.SaveAs2(out_pdf, FileFormat=17)          # 17 = wdFormatPDF
    except Exception as e:
        raise RuntimeError(f"Native Windows Word conversion failed: {e}")
    finally:
        if doc:
            doc.Close(False)
        if word:
            word.Quit(False)
        pythoncom.CoUninitialize()
    if not os.path.exists(out_pdf):
        raise FileNotFoundError("Word finished, but the output PDF is missing.")
    return out_pdf


def _soffice_path():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def libreoffice_convert(src, out_dir, fmt):
    """Convert with LibreOffice (headless).  fmt: 'pdf' | 'docx' | 'pptx'."""
    exe = _soffice_path()
    if not exe:
        raise RuntimeError("LibreOffice was not found")
    profile = tempfile.mkdtemp(prefix="lo_profile_")        # private profile: no lock clashes
    try:
        subprocess.run([exe, "--headless", "--norestore", f"-env:UserInstallation={Path(profile).as_uri()}",
                        "--convert-to", fmt, "--outdir", out_dir, os.path.abspath(src)],
                       check=True, capture_output=True, timeout=300)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(f"LibreOffice failed: {e.stderr.decode(errors='ignore')[:200]}")
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    out = os.path.join(out_dir, Path(src).stem + "." + fmt)
    if not os.path.exists(out):
        raise FileNotFoundError("LibreOffice finished, but produced no output file.")
    return out


def office_to_pdf(path, out_dir):
    """Any PowerPoint or Word file -> PDF.  Uses Microsoft Office when it's
    installed (best fidelity); otherwise falls back to LibreOffice."""
    com = docx_to_pdf if kind_of(path) == "word" else pptx_to_pdf
    try:
        return com(path, out_dir)
    except Exception as com_err:
        try:
            return libreoffice_convert(path, out_dir, "pdf")
        except Exception as lo_err:
            raise RuntimeError(
                f"Couldn't convert {Path(path).name.split('_', 1)[-1]} to PDF. This needs Microsoft "
                f"Office (Windows) or LibreOffice installed. ({com_err}; fallback: {lo_err})")


def ensure_modern(path, out_dir):
    """Legacy .doc / .ppt -> .docx / .pptx (python-docx and python-pptx can't read
    the old binary formats).  Modern files are returned untouched."""
    ext = Path(path).suffix.lower()
    if ext not in (".doc", ".ppt"):
        return path
    fmt = "docx" if ext == ".doc" else "pptx"
    try:
        return libreoffice_convert(path, out_dir, fmt)
    except Exception as lo_err:
        # try the installed Microsoft Office instead
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        out = os.path.abspath(os.path.join(out_dir, Path(path).stem + "." + fmt))
        app_ = obj = None
        try:
            if fmt == "docx":
                app_ = win32com.client.DispatchEx("Word.Application"); app_.Visible = False
                obj = app_.Documents.Open(os.path.abspath(path), ReadOnly=True)
                obj.SaveAs2(out, FileFormat=16)           # wdFormatXMLDocument
            else:
                app_ = win32com.client.DispatchEx("PowerPoint.Application")
                obj = app_.Presentations.Open(os.path.abspath(path), WithWindow=False)
                obj.SaveAs(out, 24)                       # ppSaveAsOpenXMLPresentation
            return out
        except Exception as com_err:
            raise RuntimeError(f"Couldn't open the legacy {ext} file ({lo_err}; {com_err}). "
                               f"Save it as {'.docx' if fmt == 'docx' else '.pptx'} and try again.")
        finally:
            if obj:
                obj.Close(*([False] if fmt == "docx" else []))
            if app_:
                app_.Quit()
            pythoncom.CoUninitialize()


def merge_docx(paths):
    """Append Word documents one after another (each starts on a new page).
    Styles, images, numbering and headers/footers are carried across."""
    from docx import Document
    from docxcompose.composer import Composer

    tmp = tempfile.mkdtemp(prefix="docx_")
    try:
        docs = [ensure_modern(p, tmp) for p in paths]
        master = Document(docs[0])
        composer = Composer(master)
        for p in docs[1:]:
            master.add_page_break()
            composer.append(Document(p))
        out = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
        out.close()
        composer.save(out.name)
        return out.name
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


BUILD = "dusk-glass + neural-noise"


@app.route("/__build")
def build_info():
    """Open /__build in the browser to see which copy of the app is answering."""
    return jsonify({"build": BUILD, "folder": str(Path(__file__).resolve().parent)})


def _free_port(start):
    """First port from `start` that nothing is listening on (a stale server on 5000
    would otherwise keep answering with the old UI, with no error shown)."""
    for p in range(start, start + 20):
        with socket.socket() as s:
            s.settimeout(0.3)
            if s.connect_ex(("127.0.0.1", p)) != 0:
                return p
    return start


if __name__ == "__main__":
    if os.environ.get("WERKZEUG_RUN_MAIN") != "true":  # runs once, not again in the reloader child
        want = int(os.environ.get("PORT", 5000))
        port = _free_port(want)
        os.environ["PORT"] = str(port)
        print("\n  Merge Studio build: " + BUILD)
        print("  Serving from:       " + str(Path(__file__).resolve().parent))
        if port != want:
            print(f"  Port {want} is already taken (an older copy may still be running).")
        print(f"  Open:               http://localhost:{port}\n")
    app.run(debug=True, port=int(os.environ["PORT"]))
