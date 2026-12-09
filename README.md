# DocMerge

DocMerge is a Flask-based document merging and conversion application.

## Features
- Upload and queue PDF, PowerPoint (`.ppt` / `.pptx`) and Word (`.doc` / `.docx`) files.
- Reorder, remove and clear queued files.
- Merge PDF, PowerPoint and Word documents.
- Merge mixed document types into a single PDF.
- Convert supported Office documents to PDF.
- Convert PDF files into editable Word or PowerPoint output.
- Detect scanned PDF pages and use OCR-based reconstruction.

## Project structure
- `Web_App_conversion/app2.py` — Flask routes, merging and conversion orchestration.
- `Web_App_conversion/ocr_docx.py` — OCR, layout reconstruction and editable exports.
- `Web_App_conversion/templates/` — Flask HTML templates.
- `Web_App_conversion/static/` — JavaScript, CSS and browser assets.
- `Web_App_conversion/requirements.txt` — Python dependencies.
- `Web_App_conversion/TestFiles/Deploy1/` — retained desktop prototype.

## Setup
Install Python dependencies:

```bash
python -m pip install -r Web_App_conversion/requirements.txt
```

OCR conversion also requires the Tesseract executable and language data. Office-to-PDF conversion requires Microsoft Office on Windows or LibreOffice on supported platforms.

## Run
```bash
cd Web_App_conversion
python app2.py
```

Open the local address printed by Flask.

## Notes
Conversion fidelity depends on the source document structure, fonts, images and OCR quality. OCR reconstruction is best-effort; complex layouts may require manual formatting corrections.

