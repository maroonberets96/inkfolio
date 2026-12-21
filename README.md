# InkFolio

An offline PDF reader, form filler, signer, and document assembly app for Windows and the browser.

InkFolio runs completely locally with no cloud uploads and no external network calls. Original files are never modified in place — every edit, filled form, signature, or combined pack saves to a new copy.

## Features

### Reading & Navigation
- **Tabbed reader**: Open multiple PDFs in one window. Opening a PDF from Windows Explorer while InkFolio is running adds it as a new tab in the existing window (single-instance socket hand-off).
- **Side panel**: Page thumbnail previews and document bookmarks.
- **Search, zoom & print**: In-document text search, zoom controls, native print dialog, and a recent-files start screen.
- **Sticky notes**: Hover over PDF comments/annotations to inspect note text.

### Forms
- Automatically detects interactive AcroForm fields (text inputs, checkboxes, dropdowns) and shows a form banner.
- Saves filled responses flattened onto the page so answers print reliably and cannot be accidentally altered afterward.

### Signing & Approvals
- **Signature profile**: Draw a signature, type a name, or import a signature photo on white paper, paired with your name and role (stored locally on your PC).
- **Date & approval stamps**: Insert today's date or dated stamps (`Approved`, `Reviewed`, `Received`, `Paid`, `Rejected`, `Draft`) with signer name, role, and timestamp.
- **Sign-here requests**: Place role-labelled `"Sign here"` fields on a PDF. When the recipient opens the document in InkFolio, a banner jumps straight to each requested field for one-click signing.
- **Signing record page**: Appends and updates a summary page at the end of the PDF recording each signer's name, role, action, page number, timestamp, and Windows username. *(Note: these are visual signature images with an audit page, not cryptographic/PKI digital certificates.)*

### Combining, Splitting & Page Editing
- **Board packs & combining**: Merge multiple PDFs, images (JPG, PNG, WebP, TIFF, BMP, GIF), and Office documents into one PDF with automatic bookmarks per source file.
- **Internal agenda links**: Draw clickable link boxes on an agenda page pointing to specific papers in the pack — links automatically track target pages even if you reorder files before saving.
- **Extract & split**: Select individual pages to export, or split every page, every *N* pages, or custom page ranges (`1-3, 4-9`).
- **Page editor**: Add text, standard PDF sticky notes, highlights, underlines, strikethroughs, freehand/shape drawings (pen, box, circle, line, arrow), links, images, signatures, and **true redactions (black-outs)**. Pages containing redactions or password protections are rasterised on export so blacked-out text is permanently removed.
- **Microsoft Office conversion (desktop app)**: Converts Word (`.doc`, `.docx`, `.rtf`, `.odt`, `.txt`), Excel (`.xls`, `.xlsx`, `.csv`, `.ods`), and PowerPoint (`.ppt`, `.pptx`, `.odp`) files to PDF locally via Office COM automation.
- **Save options**: Optional page numbering (multiple positions and formats, skip cover pages), top/bottom header and footer text, and ~150 DPI image compression for smaller email attachments.

## Keyboard Shortcuts

| Shortcut | Action |
| --- | --- |
| `Ctrl + W` | Close current tab |
| `Ctrl + Tab` | Switch tab |
| `Ctrl + +` / `Ctrl + -` | Zoom in / out |
| `Ctrl + F` | Find text in PDF |
| `Ctrl + P` | Print |
| `Ctrl + S` | Save a copy |
| `Ctrl + Z` | Undo page arrangement change |
| `Page Up` / `Page Down` | Previous / next page in editor |

## Architecture

InkFolio splits cleanly into a self-contained browser frontend and a thin Windows desktop shell:

```text
inkfolio/
├── requirements.txt                # Python dependencies for desktop app & build
└── source/
    ├── folio.src.html              # Complete UI, reader, editor, signing & PDF builder
    ├── folio_app.py                # Windows WebView2 shell (pywebview), native dialogs, Office COM
    ├── build.ps1                   # Bundles logos + pdf.js + pdf-lib into standalone InkFolio.html
    ├── build_app.bat               # Builds InkFolio.html, desktop app, and InkFolio Setup.exe
    ├── icon.ico                    # Application icon
    ├── pdf_doc.ico                 # File association icon for .pdf files
    ├── branding/                   # Light/dark brand icons embedded by build.ps1
    ├── installer/
    │   ├── setup_app.py            # Per-user Windows installer & uninstaller (no admin required)
    │   ├── setup_logo.png          # Installer sidebar graphic
    │   ├── version_app.txt         # Windows version metadata for InkFolio.exe
    │   └── version_setup.txt       # Windows version metadata for InkFolio Setup.exe
    └── vendor/                     # Offline copies of pdf.js 4.10.38 and pdf-lib 1.17.1 + licences
```

## Quick Start

### Option 1: Standalone Browser Version (No Python Required)
Build the single-file offline HTML bundle with PowerShell on Windows:

```powershell
powershell -ExecutionPolicy Bypass -File .\source\build.ps1
```

This generates `InkFolio.html` in the repository root. Open it in Microsoft Edge or Google Chrome. All reading, form filling, signing, annotation, and combining features work offline in the browser (Office file conversion and OS file-association tabs require the desktop app).

### Option 2: Run the Windows Desktop App from Source
Requires Windows 10/11 (with Microsoft Edge WebView2) and Python 3.10+.

```powershell
pip install -r requirements.txt
powershell -ExecutionPolicy Bypass -File .\source\build.ps1
python .\source\folio_app.py
```

### Option 3: Build the Windows Installer (`InkFolio Setup.exe`)
Close any running InkFolio window and run:

```cmd
source\build_app.bat
```

This runs four steps:
1. Bundles `InkFolio.html` with `source\build.ps1`.
2. Packages `folio_app.py` with PyInstaller.
3. Archives the application bundle into a payload zip.
4. Packages `source\installer\setup_app.py` into a single-file `InkFolio Setup.exe`.

The installer installs per-user into `%LOCALAPPDATA%\Programs\InkFolio` with no administrator rights required, registers `.pdf` `"Open with"` / Default Apps support, and registers a standard uninstaller in **Settings > Apps > Installed apps**.

**Silent deployment flags (for IT administrators):**
```cmd
"InkFolio Setup.exe" --silent
"InkFolio Setup.exe" --silent --no-desktop
"InkFolio Setup.exe" --silent --dir "C:\Custom\Path"
"Uninstall InkFolio.exe" --uninstall --silent
```

To bump the version before building a release, update the version string in `source\folio_app.py`, `source\installer\setup_app.py`, `source\installer\version_app.txt`, and `source\installer\version_setup.txt`.

## Local Data & Privacy

- **Application install**: `%LOCALAPPDATA%\Programs\InkFolio`
- **User settings**: `%LOCALAPPDATA%\InkFolio\settings.json` (recent file paths, saved signature profile, last save preferences)
- **Logs & temp files**: `%LOCALAPPDATA%\InkFolio\error.log`, `setup.log`, and `converted\` (cleared automatically on each Office conversion)
- No telemetry, no analytics, and no outbound network requests.

## Known Limits

- Existing text inside a PDF cannot be directly reflowed or edited; InkFolio adds overlays, form values, annotations, and redactions on top.
- Added text and form answers support standard Latin characters, numbers, and common symbols (including `£` and `€`).
- No built-in OCR for scanned documents.
- Office conversion requires Microsoft Word, Excel, or PowerPoint installed locally on Windows.

## Third-Party Licences

- [pdf.js](https://mozilla.github.io/pdf.js/) v4.10.38 — Apache License 2.0 (`source/vendor/pdfjs-LICENSE.txt`)
- [pdf-lib](https://pdf-lib.js.org/) v1.17.1 — MIT License (`source/vendor/pdf-lib-LICENSE.md`)

---

Designed & built by [Yafa Studio](https://yafastudio.com)
