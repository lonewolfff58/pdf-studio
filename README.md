# PDF Studio

A modern, fast, **100% offline** desktop app to convert, edit, compress, and protect PDFs and everyday office files. Every file stays on your computer — nothing is ever uploaded.

- **12 offline PDF tools**
- **66 convertible file formats** (small office, big office & daily life)
- **Light & Dark themes** with live page previews & drag-and-drop
- **Crash-safe & resumable** — recovers unfinished batch conversions and queues automatically after an unexpected close or crash
- **Free & open-source engines** with guided official install links

---

## Features & Tools

### Convert
- **Convert to PDF** — Office documents, spreadsheets, slides, Visio, Publisher, SVG, photos (including AVIF, JFIF, ICO, JP2, optional HEIC), emails (EML, optional MSG), MHTML, Markdown, JSON/XML/YAML/logs, XPS/OXPS, EPUB, FB2, and CBZ archives.
- **Change format** — Convert between images (`png`, `jpg`, `webp`, `avif`, `jfif`, `bmp`, `tiff`, `ico`, `jp2`), Office formats (`docx`, `odt`, `rtf`, `xlsx`, `ods`, `csv`, `pptx`, `odp`, `html`, `txt`), and `pdf`.
- **Photos to one PDF** — Combine multiple images in your exact order.
- **PDF to Word** — Turn PDFs into editable `.docx` files (all pages or selected pages).
- **PDF to JPG** — Export every page as a crisp high-resolution JPG image.

### Edit Pages
- **Merge PDFs** — Join multiple PDFs with drag/reorder controls and instant async page count preview.
- **Remove pages** — Delete selected pages with clickable thumbnail previews.
- **Extract pages** — Save selected pages into a new PDF.
- **Rotate pages** — Turn selected pages 90° clockwise.

### Size & Security
- **Compress PDF** — Auto-shrink images/streams/duplicate objects, or target an exact size in KB (`100 KB`, `250 KB`, `500 KB`, `1 MB`, or custom).
- **Protect PDF** — Encrypt with an **AES-256** opening password.
- **Unlock PDF** — Remove a password you know.

---

## Supported Formats (66)

| Category | Extensions |
|---|---|
| **Images** | `.jpg`, `.jpeg`, `.jfif`, `.png`, `.bmp`, `.gif`, `.tif`, `.tiff`, `.webp`, `.avif`, `.ico`, `.jp2`, `.j2k`, `.heic`*, `.heif`* |
| **Spreadsheets** | `.xls`, `.xlsx`, `.xlsm`, `.xlsb`, `.xltx`, `.xlt`, `.csv`, `.tsv`, `.ods` |
| **Documents & Slides** | `.doc`, `.docx`, `.docm`, `.dotx`, `.dotm`, `.odt`, `.rtf`, `.txt`, `.wps`, `.wpd`, `.ppt`, `.pptx`, `.pptm`, `.pps`, `.ppsx`, `.potx`, `.odp` |
| **Diagrams, Print & Vector** | `.vsd`, `.vsdx`, `.pub`, `.svg` |
| **Web, Email & Data** | `.html`, `.htm`, `.xhtml`, `.mhtml`, `.mht`, `.eml`, `.msg`*, `.md`, `.markdown`, `.json`, `.xml`, `.yaml`, `.yml`, `.ini`, `.cfg`, `.log` |
| **E-books, XPS & Archives** | `.xps`, `.oxps`, `.epub`, `.fb2`, `.cbz` |

*\*Optional engines (`pillow-heif` for `.heic`/`.heif`, `extract-msg` for `.msg`).*

---

## Optional Free & Open-Source Engines

PDF Studio runs completely offline and checks which engines are available on your PC under **Settings → Installed engines**:

- **LibreOffice** *(Recommended, MPL-2.0)* — Required for Office, Visio, Publisher, SVG, HTML, spreadsheets, Markdown, EML, and JSON/XML → PDF conversions.
  - Download: https://www.libreoffice.org/download/download-libreoffice/
  - If missing, PDF Studio alerts you and offers a 1-click install via Windows `winget` or opens the official site.
- **PyPDFium2** — Page previews, PDF to JPG, and target-size compression.
- **PyMuPDF** — XPS, OXPS, EPUB, and FB2 conversion.
- **pdf2docx** — PDF to editable `.docx` conversion.
- **tkinterdnd2** — Drag-and-drop files into the window.
- **pillow-heif** *(Optional)* — `.heic` / `.heif` photo support.
- **extract-msg** *(Optional)* — Outlook `.msg` email support.

> **Note:** If you download `PDFStudio.exe`, Windows SmartScreen may show an "Unknown publisher" warning because the binary is not code-signed. Click **More info → Run anyway** if you trust the release.

---

## Download (Windows)

Grab the latest standalone **`PDFStudio.exe`** from the **Releases** tab on GitHub — no Python installation required.

---

## Run from Source

1. **Install Python 3.10+** and dependencies:
   ```powershell
   python -m pip install -r requirements.txt
   ```
   *(Optional)* Install HEIC/MSG support:
   ```powershell
   python -m pip install pillow-heif extract-msg
   ```
2. **Install LibreOffice** (free & open source) from https://www.libreoffice.org/download/download-libreoffice/
3. **Run PDF Studio:**
   ```powershell
   python pdf_studio.py
   ```

---

## Build Standalone Windows `.exe`

```powershell
python -m pip install pyinstaller
python -m PyInstaller PDFStudio.spec --noconfirm --clean
```
The compiled executable will be created at `dist/PDFStudio.exe` with `app_icon.ico` embedded.

---

## Privacy & Local Storage

PDF Studio sends **zero data** over the network. Small local files are stored in your user home folder:
- `~/.pdf_studio_config.json` — theme & default save folder
- `~/.pdf_studio_recent.json` — recent output file list
- `~/.pdf_studio_session.json` — crash-recovery checkpoint (passwords are **never** saved)
- `~/.pdf_studio_crash.log` — rotated error log for troubleshooting
- `~/pdf_studio_feedback.txt` — locally saved feedback drafts

---

## Author

Built by **Lonewolf** — feel free to open an issue or share feedback!
