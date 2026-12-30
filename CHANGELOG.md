# Changelog

## v1.2.0 — OCR completeness fixes

- Remove red round/square stamps before OCR so dates and body text under the stamp are recognized; keep red letterheads.
- Add column-aware XY-cut reading order for multi-column pages and dense layouts.
- Raise scanned-page render resolution to 220 DPI, detector input cap to 3200 px, and lower text/box thresholds for small and faded print.
- Preserve the original page when OCR finds too little text (e.g. only a page number or watermark).
- Add regression fixtures for red seals, multi-column reading order, mixed digital/scanned documents, and editable OCR output.

## v1.1.0 — Scanned pages become editable

- Add RapidOCR (PP-OCRv6) + ONNX Runtime OCR for scanned/image-only PDFs.
- Replace OCR pages with real editable text pages in the generated Word document.
- Handle mixed documents page by page while keeping digital pages' layout and tables.
- Prompt for passwords on encrypted PDFs and support OCR on encrypted scans.
- Show per-page OCR progress in the GUI; bundle OCR models for fully offline use.

## v1.0.0 — Initial release

- Single-file Windows GUI for batch PDF → DOCX conversion using pdf2docx / PyMuPDF.
- Drag-and-drop files/folders, file picker, unique output names, optional output folder.
- Background conversion, atomic output with DOCX validation, encrypted PDF handling, error reporting.
