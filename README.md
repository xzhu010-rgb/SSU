# ADVENTURE SSU Workspace

Browser-based clinical trial site-startup tracker UI.

## Local preview

Serve this repository root over HTTP (for example, `python3 -m http.server 8765`) and open `http://localhost:8765/`. Click **Import Excel** to load your own compatible `.xlsx` tracker. The original workbook and live center records are intentionally not included in this public repository.

The app runs processing and edits in the browser. It supports conversation-style milestone proposals, spreadsheet import/export, and local document text extraction. PDF scans without a text layer are not OCR-processed.

Third-party browser libraries are under `dist/vendor/`; see `THIRD_PARTY.txt` for licenses.
