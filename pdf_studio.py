"""PDF Studio — Local, private PDF & file converter.
Needs: pip install customtkinter pillow pypdf openpyxl cryptography pypdfium2 tkinterdnd2
Optional: pdf2docx (PDF to Word), docx2pdf (Word engine for .docx), LibreOffice (Office/HTML/text).
"""
import base64
import contextlib
import csv
import datetime
import email
import email.policy
import html as html_mod
import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
import warnings
import webbrowser
import xml.dom.minidom
import zipfile
from pathlib import Path
from tkinter import filedialog, messagebox
from urllib.parse import quote

# Windowed .exe has no console, but some libraries still attempt to write stdout/stderr.
sys.stdout = sys.stdout or open(os.devnull, "w")
sys.stderr = sys.stderr or open(os.devnull, "w")

# Silence noisy deprecation warnings from pdf2docx -> fitz
warnings.filterwarnings("ignore", category=FutureWarning, module="fitz")

import customtkinter as ctk

try:  # Without pypdfium2, previews and PDF-to-image features are disabled gracefully.
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.properties import PageSetupProperties
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageSequence
from pypdf import PdfReader, PdfWriter

try:  # Optional HEIC/HEIF support for modern iPhone/Android photos.
    import pillow_heif
    pillow_heif.register_heif_opener()
    HEIF_OK = True
except ImportError:
    pillow_heif = None
    HEIF_OK = False

try:  # PyMuPDF (installed with pdf2docx) powers XPS, OXPS, EPUB & FB2 conversion.
    import pymupdf
except ImportError:
    pymupdf = None

try:  # Optional Outlook .msg email support.
    import extract_msg
except ImportError:
    extract_msg = None

try:  # Drag and drop is optional.
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None
    DND_FILES = None

# ---------------------------------------------------------------------------
# App metadata & constants
# ---------------------------------------------------------------------------
APP_NAME = "PDF Studio"
APP_VERSION = "2.0"
MY_NAME = "Lonewolf"
MY_EMAIL = "lonewolflone58@proton.me"

PDF_LOCK = threading.Lock()  # pdfium must not run concurrently across threads
CONFIG = Path.home() / ".pdf_studio_config.json"
RECENT = Path.home() / ".pdf_studio_recent.json"
SESSION = Path.home() / ".pdf_studio_session.json"
CRASH_LOG = Path.home() / ".pdf_studio_crash.log"
FEEDBACK_FILE = Path.home() / "pdf_studio_feedback.txt"

# Tier 1 + Tier 2 + Tier 3 supported format groups
IMAGES = {
    ".jpg", ".jpeg", ".jfif", ".png", ".bmp", ".gif",
    ".tif", ".tiff", ".webp", ".avif", ".ico", ".jp2", ".j2k",
    ".heic", ".heif",
}
SHEETS = {
    ".xls", ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xlt",
    ".csv", ".tsv", ".ods",
}
OFFICE = {
    ".txt", ".rtf", ".html", ".htm", ".xhtml", ".mhtml", ".mht",
    ".doc", ".docx", ".docm", ".dotx", ".dotm", ".odt", ".wps", ".wpd",
    ".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".potx", ".odp",
    ".vsd", ".vsdx", ".pub", ".svg",
}
RICH_TEXT = {".md", ".markdown", ".eml", ".msg"}
CODE_DATA = {".json", ".xml", ".log", ".yaml", ".yml", ".ini", ".cfg"}
EBOOK_XPS = {".xps", ".oxps", ".epub", ".fb2"}
ARCHIVES = {".cbz"}
CONVERTIBLE = IMAGES | SHEETS | OFFICE | RICH_TEXT | CODE_DATA | EBOOK_XPS | ARCHIVES

FORMATS = [
    "docx", "pdf", "odt", "rtf", "txt", "html",
    "xlsx", "ods", "csv", "pptx", "odp",
    "jpg", "png", "webp", "avif", "jfif", "bmp", "tiff", "ico", "jp2",
]
PICTURES = {"jpg", "png", "webp", "avif", "jfif", "bmp", "tiff", "ico", "jp2"}
FAMILIES = (
    (
        {".doc", ".docx", ".docm", ".dotx", ".dotm", ".odt", ".wps", ".wpd",
         ".rtf", ".txt", ".html", ".htm", ".xhtml"},
        {"docx", "odt", "rtf", "txt", "html"},
    ),
    (SHEETS, {"xlsx", "ods", "csv", "html"}),
    ({".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".potx", ".odp"}, {"pptx", "odp"}),
)

# ---------------------------------------------------------------------------
# Design system (light, dark)
# ---------------------------------------------------------------------------
BG = ("#F3F5FA", "#0D1017")
CARD = ("#FFFFFF", "#161B26")
CARD_ALT = ("#F7F9FD", "#1D2332")
CARD_HOVER = ("#F5F6FF", "#1E2538")
SIDE = ("#FFFFFF", "#111520")
LINE = ("#E2E7F0", "#262E3F")
LINE_STRONG = ("#CBD5E1", "#334155")
SOFT = ("#ECEEFF", "#22264A")
TEXT = ("#141C2B", "#EDF2F7")
MUTED = ("#64748B", "#94A3B8")
ACCENT = ("#5B50F0", "#6E66FF")
HOVER = ("#4A3FD8", "#5B50F0")

SUCCESS = ("#059669", "#10B981")
SUCCESS_SOFT = ("#ECFDF5", "#102A22")
DANGER = ("#DC2626", "#F87171")
DANGER_SOFT = ("#FEF2F2", "#331818")
WARN = ("#D97706", "#F59E0B")
WARN_SOFT = ("#FFFBEB", "#312310")

# Category palettes: (icon_fg, icon_soft_light, icon_soft_dark)
CAT_COLORS = {
    "Convert": ("#5B50F0", "#EEF0FF", "#232748"),
    "Edit pages": ("#0D9488", "#E6F7F5", "#132B29"),
    "Size & security": ("#E11D48", "#FDECEF", "#321922"),
}

GROUPS = (
    ("Convert", ("convert", "format", "photos", "word", "jpg")),
    ("Edit pages", ("merge", "remove", "extract", "rotate")),
    ("Size & security", ("compress", "protect", "unlock")),
)

TOOL_CATEGORY = {key: cat for cat, keys in GROUPS for key in keys}

TOOLS = {
    # key: (name, description, action button text)
    "convert": ("Convert to PDF", "Office, photos, HEIC, SVG, EML, XPS, EPUB & more", "Choose files"),
    "format": ("Change format", "Save files as DOCX, PDF, JPG, XLSX & more", "Choose files"),
    "photos": ("Photos to one PDF", "Combine multiple pictures in your order", "Choose photos"),
    "word": ("PDF to Word", "Turn a PDF into an editable .docx file", "Choose PDF"),
    "jpg": ("PDF to JPG", "Export every page as a crisp JPG image", "Choose PDF"),
    "merge": ("Merge PDFs", "Join multiple PDFs in your exact order", "Choose PDFs"),
    "remove": ("Remove pages", "Delete specific pages with live preview", "Choose PDF"),
    "extract": ("Extract pages", "Save selected pages into a new PDF", "Choose PDF"),
    "rotate": ("Rotate pages", "Turn selected pages 90° clockwise", "Choose PDF"),
    "compress": ("Compress PDF", "Shrink size automatically or under KB", "Choose PDF"),
    "protect": ("Protect PDF", "Encrypt with AES-256 open password", "Choose PDF"),
    "unlock": ("Unlock PDF", "Remove a password that you know", "Choose PDF"),
}

FONT_FAMILY = "Segoe UI" if os.name == "nt" else None


def ui_font(size, bold=False):
    kw = {"size": size, "weight": "bold" if bold else "normal"}
    if FONT_FAMILY:
        kw["family"] = FONT_FAMILY
    return ctk.CTkFont(**kw)


def pil_font(size, bold=True):
    candidates = (
        ("C:/Windows/Fonts/segoeuib.ttf", "C:/Windows/Fonts/segoeui.ttf")
        if bold
        else ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/segoeuib.ttf")
    )
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                pass
    return ImageFont.load_default(size=size)


# ---------------------------------------------------------------------------
# Atomic persistence, crash logging & session recovery (always UTF-8)
# ---------------------------------------------------------------------------
def _atomic_write_text(path, text):
    """Write via sibling temp file + os.replace so crashes never corrupt JSON."""
    p = Path(path)
    tmp = p.with_name(f".{p.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    try:
        tmp.write_text(text, encoding="utf-8")
        os.replace(tmp, p)
    except OSError:
        tmp.unlink(missing_ok=True)


def log_crash(exc_type, exc_val, exc_tb, context=""):
    try:
        if CRASH_LOG.exists() and CRASH_LOG.stat().st_size > 256 * 1024:
            # Keep only the latest ~100 KB so the log never grows unbounded.
            tail = CRASH_LOG.read_text(encoding="utf-8", errors="replace")[-100_000:]
            _atomic_write_text(CRASH_LOG, tail)
        stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        tb_txt = "".join(traceback.format_exception(exc_type, exc_val, exc_tb))
        entry = f"\n[{stamp}] {context}\n{tb_txt}{'-' * 60}\n"
        with open(CRASH_LOG, "a", encoding="utf-8") as fh:
            fh.write(entry)
    except OSError:
        pass


def load_config():
    try:
        data = json.loads(CONFIG.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_config(updates):
    cfg = load_config()
    cfg.update(updates)
    _atomic_write_text(CONFIG, json.dumps(cfg, indent=2, ensure_ascii=False))


def load_recent():
    try:
        data = json.loads(RECENT.read_text(encoding="utf-8"))
        if not isinstance(data, list):
            return []
        seen, out = set(), []
        for item in data:
            if not isinstance(item, str) or item in seen:
                continue
            seen.add(item)
            if Path(item).exists():
                out.append(item)
        return out
    except (OSError, ValueError):
        return []


def save_recent(new_paths):
    items = []
    seen = set()
    for p in [str(x) for x in new_paths] + load_recent():
        if p not in seen and Path(p).exists():
            seen.add(p)
            items.append(p)
        if len(items) >= 24:
            break
    _atomic_write_text(RECENT, json.dumps(items, ensure_ascii=False))


def clear_recent():
    _atomic_write_text(RECENT, "[]")


def save_session(data):
    """Save active job/queue checkpoint atomically (never saves passwords)."""
    if not isinstance(data, dict) or not data.get("tool"):
        clear_session()
        return
    clean = dict(data)
    if clean.get("tool") in ("protect", "unlock"):
        clean["value"] = ""
    clean["saved_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _atomic_write_text(SESSION, json.dumps(clean, ensure_ascii=False))


def load_session():
    """Load recoverable session, filtering out files that no longer exist."""
    try:
        data = json.loads(SESSION.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(data, dict) or data.get("tool") not in TOOLS:
        return None
    raw_files = data.get("files") or []
    existing = [p for p in raw_files if isinstance(p, str) and Path(p).is_file()]
    if not existing:
        clear_session()
        return None
    data["files"] = existing
    return data


def clear_session():
    try:
        SESSION.unlink(missing_ok=True)
    except OSError:
        pass


def format_size(num_bytes):
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    if num_bytes < 1024 * 1024 * 1024:
        return f"{num_bytes / (1024 * 1024):.2f} MB"
    return f"{num_bytes / (1024 * 1024 * 1024):.2f} GB"


def format_ranges(pages):
    """Turn a set/iterable of page numbers into compact ranges like '1-3, 5, 8-10'."""
    nums = sorted(set(pages))
    if not nums:
        return ""
    ranges = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"{start}-{prev}" if start != prev else str(start))
            start = prev = n
    ranges.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(ranges)


def natural_sort_key(path):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", Path(path).name)]


def has_module(name):
    import importlib.util
    return importlib.util.find_spec(name) is not None


# ---------------------------------------------------------------------------
# LibreOffice & document engine
# ---------------------------------------------------------------------------
def find_soffice():
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(p).exists():
            return p
    return shutil.which("soffice")


FROZEN = getattr(sys, "frozen", False)
SOFFICE = find_soffice()
WINGET = shutil.which("winget") if os.name == "nt" else None

# Free & open-source engine registry with official download sources
ENGINE_INFO = {
    "libreoffice": {
        "name": "LibreOffice",
        "desc": "Free & open-source — Office, Visio, Publisher, SVG, HTML & spreadsheets",
        "url": "https://www.libreoffice.org/download/download-libreoffice/",
        "winget_id": "TheDocumentFoundation.LibreOffice",
        "pip": None,
        "license": "MPL-2.0",
    },
    "pypdfium2": {
        "name": "PyPDFium2",
        "desc": "Page thumbnails, PDF to JPG & target-size compression",
        "url": "https://pypi.org/project/pypdfium2/",
        "winget_id": None,
        "pip": "pypdfium2",
        "license": "Apache-2.0 / BSD",
    },
    "pymupdf": {
        "name": "PyMuPDF",
        "desc": "XPS, OXPS, EPUB & FB2 document conversion",
        "url": "https://pypi.org/project/pymupdf/",
        "winget_id": None,
        "pip": "pymupdf",
        "license": "AGPL-3.0",
    },
    "tkinterdnd2": {
        "name": "Drag & Drop (tkinterdnd2)",
        "desc": "Drop files directly into any tool window",
        "url": "https://pypi.org/project/tkinterdnd2/",
        "winget_id": None,
        "pip": "tkinterdnd2",
        "license": "MIT",
    },
    "pdf2docx": {
        "name": "PDF to Word (pdf2docx)",
        "desc": "Convert PDFs into editable .docx files",
        "url": "https://pypi.org/project/pdf2docx/",
        "winget_id": None,
        "pip": "pdf2docx",
        "license": "MIT",
    },
    "pillow-heif": {
        "name": "HEIC/HEIF (pillow-heif)",
        "desc": "iPhone & smartphone HEIC/HEIF photo support",
        "url": "https://pypi.org/project/pillow-heif/",
        "winget_id": None,
        "pip": "pillow-heif",
        "license": "BSD-3",
    },
    "extract-msg": {
        "name": "Outlook MSG (extract-msg)",
        "desc": "Microsoft Outlook .msg email support",
        "url": "https://pypi.org/project/extract-msg/",
        "winget_id": None,
        "pip": "extract-msg",
        "license": "GPL-3.0",
    },
}


class MissingEngineError(ValueError):
    """Raised when an optional free open-source engine is not installed."""

    def __init__(self, engine_key, message=None):
        self.engine_key = engine_key
        info = ENGINE_INFO.get(engine_key, {})
        super().__init__(message or f"{info.get('name', engine_key)} is not installed.")


def refresh_engines():
    """Re-scan the system for LibreOffice, winget, and optional Python engines."""
    global SOFFICE, WINGET, pdfium, pymupdf, pillow_heif, HEIF_OK, extract_msg
    import importlib
    importlib.invalidate_caches()
    SOFFICE = find_soffice()
    WINGET = shutil.which("winget") if os.name == "nt" else None
    if pdfium is None:
        try:
            pdfium = importlib.import_module("pypdfium2")
        except ImportError:
            pass
    if pymupdf is None:
        try:
            pymupdf = importlib.import_module("pymupdf")
        except ImportError:
            pass
    if not HEIF_OK:
        try:
            pillow_heif = importlib.import_module("pillow_heif")
            pillow_heif.register_heif_opener()
            HEIF_OK = True
        except ImportError:
            pass
    if extract_msg is None:
        try:
            extract_msg = importlib.import_module("extract_msg")
        except ImportError:
            pass


def engine_ready(key, dnd_active=False):
    if key == "libreoffice":
        return bool(SOFFICE)
    if key == "pypdfium2":
        return pdfium is not None
    if key == "pymupdf":
        return pymupdf is not None
    if key == "tkinterdnd2":
        return bool(dnd_active or has_module("tkinterdnd2"))
    if key == "pdf2docx":
        return has_module("pdf2docx")
    if key == "pillow-heif":
        return HEIF_OK
    if key == "extract-msg":
        return extract_msg is not None
    return False


def can_auto_install(key):
    info = ENGINE_INFO.get(key)
    if not info:
        return False
    if info.get("winget_id"):
        return bool(WINGET)
    if info.get("pip"):
        return not FROZEN
    return False


def install_engine_cmd(key):
    info = ENGINE_INFO.get(key)
    if not info:
        return None
    if info.get("winget_id") and WINGET:
        return [
            WINGET, "install", "--id", info["winget_id"], "-e",
            "--accept-package-agreements", "--accept-source-agreements",
        ]
    if info.get("pip") and not FROZEN:
        return [sys.executable, "-m", "pip", "install", info["pip"]]
    return None


def unique_path(path):
    n, out = 1, Path(path)
    while out.exists():
        out = out.with_name(f"{Path(path).stem}_{n}{Path(path).suffix}")
        n += 1
    return out


def find_converted(outdir, expected_stem, ext):
    """Locate converted file even if LibreOffice altered filename characters."""
    exact = Path(outdir) / f"{expected_stem}.{ext}"
    if exact.exists() and exact.stat().st_size > 0:
        return exact
    matches = sorted(Path(outdir).glob(f"*.{ext}"))
    for m in matches:
        if m.stat().st_size > 0:
            return m
    return None


def run_soffice(target, src, outdir):
    if not SOFFICE:
        raise MissingEngineError(
            "libreoffice",
            "LibreOffice is needed to convert this file type. Install it from libreoffice.org.",
        )
    Path(outdir).mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        r = subprocess.run(
            [
                SOFFICE,
                f"-env:UserInstallation={Path(profile).as_uri()}",
                "--headless",
                "--convert-to",
                target,
                "--outdir",
                str(outdir),
                str(src),
            ],
            capture_output=True,
            text=True,
            timeout=180,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    if r.returncode:
        raise RuntimeError(r.stderr.strip() or r.stdout.strip() or "LibreOffice conversion failed.")


def _pil_save_kwargs(fmt):
    if fmt in ("jpg", "jfif"):
        return {"format": "JPEG", "quality": 92}
    if fmt == "webp":
        return {"quality": 92}
    if fmt == "avif":
        return {"quality": 85}
    if fmt == "ico":
        return {"format": "ICO"}
    if fmt == "jp2":
        return {"format": "JPEG2000"}
    return {}


def _extract_ico_best(img):
    sizes = img.info.get("sizes")
    if sizes and hasattr(img, "ico"):
        largest = max(sizes, key=lambda sz: sz[0] * sz[1])
        return img.ico.getimage(largest).convert("RGBA")
    return img.convert("RGBA")


def load_images(path):
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".heic", ".heif") and not HEIF_OK:
        raise MissingEngineError(
            "pillow-heif",
            "pillow-heif is needed for HEIC/HEIF photos.",
        )
    pages = []
    with Image.open(path) as img:
        if ext == ".ico":
            rgba = _extract_ico_best(img)
            page = Image.new("RGB", rgba.size, "white")
            page.paste(rgba, mask=rgba)
            pages.append(page)
        else:
            for frame in ImageSequence.Iterator(img):
                rgba = ImageOps.exif_transpose(frame).convert("RGBA")
                page = Image.new("RGB", rgba.size, "white")
                page.paste(rgba, mask=rgba)
                pages.append(page)
    if not pages:
        raise ValueError(f"{path.name}: no readable image frames found.")
    return pages


def _read_text_safe(path):
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "utf-8", "utf-16", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _wrap_html(title, body_html, extra_css=""):
    t = html_mod.escape(title)
    return (
        "<!DOCTYPE html><html><head><meta charset='utf-8'>"
        f"<title>{t}</title>"
        "<style>"
        "body{font-family:'Segoe UI',Arial,sans-serif;font-size:10.5pt;color:#141C2B;"
        "line-height:1.55;margin:26px;}"
        "h1,h2,h3,h4{color:#141C2B;margin:14px 0 6px;}"
        "h1{font-size:18pt;border-bottom:2px solid #E2E7F0;padding-bottom:6px;}"
        "h2{font-size:14pt;}h3{font-size:12pt;}"
        "pre,code{font-family:Consolas,'Courier New',monospace;background:#F3F5FA;"
        "border-radius:4px;}"
        "code{padding:1px 4px;font-size:9.5pt;}"
        "pre{padding:12px;border:1px solid #E2E7F0;white-space:pre-wrap;"
        "word-break:break-word;font-size:9pt;}"
        "blockquote{border-left:3px solid #5B50F0;margin:8px 0;padding:4px 12px;"
        "color:#475569;background:#F8FAFC;}"
        "table{border-collapse:collapse;width:100%;margin:10px 0;font-size:9.5pt;}"
        "th,td{border:1px solid #CBD5E1;padding:6px 8px;text-align:left;}"
        "th{background:#EEF0FF;font-weight:bold;}"
        "hr{border:0;border-top:1px solid #CBD5E1;margin:14px 0;}"
        ".meta{background:#F3F5FA;border:1px solid #E2E7F0;border-radius:6px;"
        "padding:10px 14px;margin-bottom:16px;font-size:9.5pt;}"
        ".meta div{margin:2px 0;}"
        ".subj{font-size:15pt;font-weight:bold;margin:0 0 8px;}"
        + extra_css
        + "</style></head><body>"
        + body_html
        + "</body></html>"
    )


def _inline_md(text):
    esc = html_mod.escape(text)
    code_spans = []

    def _stash_code(m):
        code_spans.append(f"<code>{m.group(1)}</code>")
        return f"\x00CODE{len(code_spans) - 1}\x00"

    # Protect inline code spans so bold/italic regexes never corrupt code contents.
    esc = re.sub(r"`([^`]+)`", _stash_code, esc)
    esc = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", esc)
    esc = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", esc)
    esc = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"<a href='\2'>\1</a>", esc)
    for idx, snippet in enumerate(code_spans):
        esc = esc.replace(f"\x00CODE{idx}\x00", snippet)
    return esc


def markdown_to_html(md_text, title="Document"):
    try:
        import markdown as md_lib
        body = md_lib.markdown(md_text, extensions=["tables", "fenced_code"])
        return _wrap_html(title, body)
    except ImportError:
        pass

    lines = md_text.splitlines()
    out = []
    in_code = False
    code_buf = []
    in_ul = False
    in_ol = False
    in_table = False

    def close_lists():
        nonlocal in_ul, in_ol
        if in_ul:
            out.append("</ul>")
            in_ul = False
        if in_ol:
            out.append("</ol>")
            in_ol = False

    def close_table():
        nonlocal in_table
        if in_table:
            out.append("</tbody></table>")
            in_table = False

    i = 0
    while i < len(lines):
        line = lines[i]
        if line.strip().startswith("```"):
            close_lists()
            close_table()
            if in_code:
                out.append(f"<pre>{html_mod.escape(chr(10).join(code_buf))}</pre>")
                code_buf = []
                in_code = False
            else:
                in_code = True
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue

        stripped = line.strip()
        if not stripped:
            close_lists()
            close_table()
            i += 1
            continue

        if re.match(r"^[-*_]{3,}$", stripped):
            close_lists()
            close_table()
            out.append("<hr>")
            i += 1
            continue

        m_head = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if m_head:
            close_lists()
            close_table()
            lvl = len(m_head.group(1))
            out.append(f"<h{lvl}>{_inline_md(m_head.group(2))}</h{lvl}>")
            i += 1
            continue

        if stripped.startswith("|") and stripped.endswith("|"):
            close_lists()
            cells = [c.strip() for c in stripped.strip("|").split("|")]
            if not in_table:
                out.append("<table><thead><tr>" + "".join(f"<th>{_inline_md(c)}</th>" for c in cells) + "</tr></thead><tbody>")
                in_table = True
                if i + 1 < len(lines) and re.match(r"^[\s|:-]+$", lines[i + 1]):
                    i += 2
                    continue
            else:
                out.append("<tr>" + "".join(f"<td>{_inline_md(c)}</td>" for c in cells) + "</tr>")
            i += 1
            continue
        else:
            close_table()

        if stripped.startswith(">"):
            close_lists()
            out.append(f"<blockquote>{_inline_md(re.sub(r'^>\s?', '', stripped))}</blockquote>")
            i += 1
            continue

        m_ul = re.match(r"^[-*+]\s+(.+)$", stripped)
        if m_ul:
            if in_ol:
                out.append("</ol>")
                in_ol = False
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            out.append(f"<li>{_inline_md(m_ul.group(1))}</li>")
            i += 1
            continue

        m_ol = re.match(r"^\d+\.\s+(.+)$", stripped)
        if m_ol:
            if in_ul:
                out.append("</ul>")
                in_ul = False
            if not in_ol:
                out.append("<ol>")
                in_ol = True
            out.append(f"<li>{_inline_md(m_ol.group(1))}</li>")
            i += 1
            continue

        close_lists()
        out.append(f"<p>{_inline_md(stripped)}</p>")
        i += 1

    if in_code and code_buf:
        out.append(f"<pre>{html_mod.escape(chr(10).join(code_buf))}</pre>")
    close_lists()
    close_table()
    return _wrap_html(title, "\n".join(out))


def code_data_to_html(src):
    src = Path(src)
    ext = src.suffix.lower()
    text = _read_text_safe(src)
    if ext == ".json":
        try:
            text = json.dumps(json.loads(text), indent=2, ensure_ascii=False)
        except ValueError:
            pass
    elif ext == ".xml":
        try:
            parsed = xml.dom.minidom.parseString(text.encode("utf-8"))
            text = parsed.toprettyxml(indent="  ")
        except Exception:
            pass
    body = f"<h3>{html_mod.escape(src.name)}</h3><pre>{html_mod.escape(text)}</pre>"
    return _wrap_html(src.name, body)


def _decode_part_text(part):
    try:
        val = part.get_content()
    except Exception:
        val = part.get_payload(decode=True)
    if isinstance(val, bytes):
        charset = part.get_content_charset() or "utf-8"
        try:
            return val.decode(charset, errors="replace")
        except LookupError:
            return val.decode("utf-8", errors="replace")
    return str(val or "")


def _collect_inline_images(msg):
    resources = {}
    for part in msg.walk():
        ctype = part.get_content_type()
        if not ctype.startswith("image/"):
            continue
        payload = part.get_payload(decode=True)
        if not payload:
            continue
        data_uri = f"data:{ctype};base64,{base64.b64encode(payload).decode('ascii')}"
        cid = (part.get("Content-ID") or "").strip("<>")
        loc = (part.get("Content-Location") or "").strip()
        if cid:
            resources[f"cid:{cid}"] = data_uri
        if loc:
            resources[loc] = data_uri
    return resources


def _inject_email_header(body_html, header_html):
    """Avoid nesting duplicate <html>/<body> documents when emails carry full HTML."""
    m = re.search(r"<body[^>]*>", body_html, flags=re.IGNORECASE)
    if m:
        pos = m.end()
        return body_html[:pos] + header_html + body_html[pos:]
    return None


def _format_email_html(subject, sender, to, cc, date_str, attachments, body_html):
    subj = html_mod.escape(subject or "(No subject)")
    meta_rows = []
    for label, val in (("From", sender), ("To", to), ("Cc", cc), ("Date", date_str)):
        if val:
            meta_rows.append(f"<div><strong>{label}:</strong> {html_mod.escape(str(val))}</div>")
    if attachments:
        att_txt = ", ".join(html_mod.escape(a) for a in attachments)
        meta_rows.append(f"<div><strong>Attachments:</strong> {att_txt}</div>")
    header = (
        "<div class='meta' style=\"font-family:'Segoe UI',Arial,sans-serif;"
        "background:#F3F5FA;border:1px solid #E2E7F0;border-radius:6px;"
        "padding:10px 14px;margin:12px 12px 16px;font-size:9.5pt;color:#141C2B;\">"
        f"<div class='subj' style='font-size:14pt;font-weight:bold;margin:0 0 6px;'>{subj}</div>"
        f"{''.join(meta_rows)}</div>"
    )
    injected = _inject_email_header(body_html, header)
    if injected is not None:
        return injected
    return _wrap_html(subject or "Email", header + body_html)


def eml_to_html(src):
    raw = Path(src).read_bytes()
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    subject = msg.get("subject", "")
    sender = msg.get("from", "")
    to = msg.get("to", "")
    cc = msg.get("cc", "")
    date_str = msg.get("date", "")
    attachments = []
    html_part = None
    text_part = None
    resources = _collect_inline_images(msg) if msg.is_multipart() else {}

    if msg.is_multipart():
        for part in msg.walk():
            disp = str(part.get_content_disposition() or "").lower()
            fname = part.get_filename()
            if fname or disp == "attachment":
                if fname:
                    attachments.append(fname)
                continue
            ctype = part.get_content_type()
            if ctype == "text/html" and html_part is None:
                html_part = _decode_part_text(part)
            elif ctype == "text/plain" and text_part is None:
                text_part = _decode_part_text(part)
    else:
        ctype = msg.get_content_type()
        if ctype == "text/html":
            html_part = _decode_part_text(msg)
        else:
            text_part = _decode_part_text(msg)

    if html_part is not None:
        for key, uri in resources.items():
            html_part = html_part.replace(key, uri)
        body = html_part
    else:
        body = f"<pre>{html_mod.escape(text_part or '')}</pre>"
    return _format_email_html(subject, sender, to, cc, date_str, attachments, body)


def eml_to_text(src):
    raw = Path(src).read_bytes()
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    lines = []
    for label, key in (("Subject", "subject"), ("From", "from"), ("To", "to"), ("Cc", "cc"), ("Date", "date")):
        val = msg.get(key)
        if val:
            lines.append(f"{label}: {val}")
    lines.append("")
    text_part = None
    html_part = None
    if msg.is_multipart():
        for part in msg.walk():
            disp = str(part.get_content_disposition() or "").lower()
            if disp == "attachment":
                continue
            ctype = part.get_content_type()
            if ctype == "text/plain" and text_part is None:
                text_part = _decode_part_text(part)
            elif ctype == "text/html" and html_part is None:
                html_part = _decode_part_text(part)
    else:
        if msg.get_content_type() == "text/html":
            html_part = _decode_part_text(msg)
        else:
            text_part = _decode_part_text(msg)
    if text_part is not None:
        lines.append(text_part)
    elif html_part is not None:
        stripped = re.sub(r"<[^>]+>", " ", html_part)
        lines.append(re.sub(r"\s+", " ", html_mod.unescape(stripped)).strip())
    return "\n".join(lines)


def msg_to_html(src):
    if extract_msg is None:
        raise MissingEngineError(
            "extract-msg",
            "extract-msg is needed for Outlook .msg email files.",
        )
    m = extract_msg.Message(str(src))
    try:
        attachments = [
            getattr(a, "longFilename", None) or getattr(a, "shortFilename", None) or "attachment"
            for a in (getattr(m, "attachments", None) or [])
        ]
        html_body = getattr(m, "htmlBody", None)
        if html_body:
            if isinstance(html_body, bytes):
                html_body = html_body.decode("utf-8", errors="replace")
            body = html_body
        else:
            body = f"<pre>{html_mod.escape(str(getattr(m, 'body', '') or ''))}</pre>"
        return _format_email_html(
            getattr(m, "subject", ""),
            getattr(m, "sender", ""),
            getattr(m, "to", ""),
            getattr(m, "cc", ""),
            str(getattr(m, "date", "") or ""),
            attachments,
            body,
        )
    finally:
        try:
            m.close()
        except Exception:
            pass


def mhtml_to_html(src):
    raw = Path(src).read_bytes()
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    main_html = None
    for part in msg.walk():
        if part.get_content_type() == "text/html" and main_html is None:
            main_html = _decode_part_text(part)
            break
    if main_html is None:
        raise ValueError("No HTML content found inside this MHTML file.")
    for key, uri in _collect_inline_images(msg).items():
        main_html = main_html.replace(key, uri)
    return main_html


def tsv_to_xlsx(tsv_src, xlsx_dst):
    text = _read_text_safe(tsv_src)
    wb = Workbook()
    try:
        ws = wb.active
        for row in csv.reader(io.StringIO(text), delimiter="\t"):
            ws.append(row)
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        wb.save(xlsx_dst)
    finally:
        wb.close()


def ebook_xps_to_pdf(src, out):
    if pymupdf is None:
        raise MissingEngineError(
            "pymupdf",
            "PyMuPDF is needed for XPS, OXPS, EPUB & FB2 files.",
        )
    doc = pymupdf.open(str(src))
    try:
        pdf_bytes = doc.convert_to_pdf()
        Path(out).write_bytes(pdf_bytes)
    except Exception:
        Path(out).unlink(missing_ok=True)
        raise
    finally:
        doc.close()
    if not Path(out).exists() or Path(out).stat().st_size == 0:
        Path(out).unlink(missing_ok=True)
        raise RuntimeError(f"Could not convert {Path(src).name} to PDF.")
    return out


def cbz_to_pdf(src, out):
    src = Path(src)
    pages = []
    try:
        zf = zipfile.ZipFile(src, "r")
    except zipfile.BadZipFile:
        raise ValueError(f"{src.name}: not a valid CBZ/ZIP archive.")
    with zf:
        names = [
            n for n in zf.namelist()
            if not n.endswith("/")
            and "__MACOSX" not in n
            and Path(n).suffix.lower() in IMAGES
        ]
        names.sort(key=natural_sort_key)
        if not names:
            raise ValueError(f"{src.name}: no images found inside this CBZ archive.")
        with tempfile.TemporaryDirectory() as t:
            for i, name in enumerate(names):
                ext = Path(name).suffix.lower()
                dest = Path(t) / f"page_{i:05d}{ext}"
                dest.write_bytes(zf.read(name))
                pages.extend(load_images(dest))
    if not pages:
        raise ValueError("No readable images found inside this CBZ archive.")
    try:
        pages[0].save(out, "PDF", save_all=True, append_images=pages[1:])
    except Exception:
        Path(out).unlink(missing_ok=True)
        raise
    return out


def images_to_pdf(files, out):
    if not files:
        raise ValueError("Choose at least one image.")
    pages = [p for f in files for p in load_images(f)]
    if not pages:
        raise ValueError("No readable image frames found.")
    try:
        pages[0].save(out, "PDF", save_all=True, append_images=pages[1:])
    except Exception:
        Path(out).unlink(missing_ok=True)
        raise
    return out


def word_to_pdf(src, out):
    """Use Microsoft Word when available. False means fall back to LibreOffice."""
    com_inited = False
    try:
        from docx2pdf import convert
        if os.name == "nt":
            import pythoncom
            pythoncom.CoInitialize()
            com_inited = True
        convert(str(src), str(out))
    except (Exception, SystemExit):
        Path(out).unlink(missing_ok=True)
        return False
    finally:
        if com_inited:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
    return out.exists() and out.stat().st_size > 0


def open_pdf(path, password=""):
    reader = PdfReader(str(path))
    if reader.is_encrypted and not reader.decrypt(password):
        raise ValueError(f"{Path(path).name}: password needed or incorrect.")
    return reader


def pdf_page_count(path):
    try:
        with open(path, "rb") as fh:
            reader = PdfReader(fh)
            if reader.is_encrypted:
                return None
            return len(reader.pages)
    except Exception:
        return None


def image_dims(path):
    try:
        with Image.open(path) as img:
            return img.size
    except Exception:
        return None


def parse_pages(text, total):
    if total < 1:
        raise ValueError("This PDF has no pages.")
    pages = set()
    for part in filter(None, text.replace(" ", "").split(",")):
        if "-" in part:
            pieces = part.split("-")
            if len(pieces) != 2 or not pieces[0].isdigit() or not pieces[1].isdigit():
                raise ValueError(f"'{part}' is not a valid page range (e.g. 2-5).")
            a, b = sorted((int(pieces[0]), int(pieces[1])))
        else:
            if not part.isdigit():
                raise ValueError(f"'{part}' is not a valid page number.")
            a = b = int(part)
        if a < 1 or b > total:
            raise ValueError(f"Pages must be between 1 and {total}.")
        pages.update(range(a, b + 1))
    if not pages:
        raise ValueError("Type the page numbers first, for example 1, 3-5.")
    return pages


def open_doc(path):
    if pdfium is None:
        raise MissingEngineError(
            "pypdfium2",
            "PyPDFium2 is needed for page previews, PDF to JPG & target-size compression.",
        )
    return pdfium.PdfDocument(str(path))


def render_page(doc, index, scale):
    return doc[index].render(scale=scale).to_pil().convert("RGB")


def pdf_to_word(src, out, pages=""):
    with open(src, "rb") as fh:
        reader = PdfReader(fh)
        if reader.is_encrypted and not reader.decrypt(""):
            raise ValueError(f"{Path(src).name}: password needed or incorrect.")
        total = len(reader.pages)
    chosen = [n - 1 for n in sorted(parse_pages(pages, total))] if pages.strip() else None
    try:
        from pdf2docx import Converter
    except ImportError:
        raise MissingEngineError(
            "pdf2docx",
            "pdf2docx is needed to convert PDFs into editable Word (.docx) files.",
        )
    job = Converter(str(src))
    try:
        job.convert(str(out), pages=chosen)
    except Exception:
        Path(out).unlink(missing_ok=True)
        raise
    finally:
        job.close()
    if not out.exists() or out.stat().st_size == 0:
        out.unlink(missing_ok=True)
        raise RuntimeError("PDF to Word did not produce a valid file.")
    return out


def _fit_workbook_landscape(xlsx_src, xlsx_dst):
    wb = load_workbook(xlsx_src)
    try:
        for ws in wb.worksheets:
            ws.page_setup.orientation = "landscape"
            ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
            ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        wb.save(xlsx_dst)
    finally:
        wb.close()


def convert_one(src, folder):
    src = Path(src)
    if not src.exists():
        raise FileNotFoundError(f"{src.name} was moved or deleted.")
    ext = src.suffix.lower()
    out = unique_path(folder / f"{src.stem}.pdf")
    if ext in IMAGES:
        return images_to_pdf([src], out)
    if ext in EBOOK_XPS:
        return ebook_xps_to_pdf(src, out)
    if ext in ARCHIVES:
        return cbz_to_pdf(src, out)
    if ext not in CONVERTIBLE:
        raise ValueError(f"'{ext}' files are not supported.")
    if ext == ".docx" and word_to_pdf(src, out):
        return out
    with tempfile.TemporaryDirectory() as t:
        tmp, source = Path(t), src
        if ext in RICH_TEXT:
            if ext in (".md", ".markdown"):
                html_str = markdown_to_html(_read_text_safe(src), src.stem)
            elif ext == ".eml":
                html_str = eml_to_html(src)
            else:
                html_str = msg_to_html(src)
            source = tmp / "input.html"
            source.write_text(html_str, encoding="utf-8")
        elif ext in CODE_DATA:
            source = tmp / "input.html"
            source.write_text(code_data_to_html(src), encoding="utf-8")
        elif ext in (".mhtml", ".mht"):
            source = tmp / "input.html"
            source.write_text(mhtml_to_html(src), encoding="utf-8")
        elif ext in SHEETS:
            fitted = tmp / "input.xlsx"
            used_direct = False
            if ext == ".tsv":
                tsv_to_xlsx(src, fitted)
                source = fitted
                used_direct = True
            elif ext == ".xlsx":
                try:
                    _fit_workbook_landscape(src, fitted)
                    source = fitted
                    used_direct = True
                except Exception:
                    used_direct = False
            if not used_direct:
                run_soffice("xlsx", src, tmp / "a")
                mid = find_converted(tmp / "a", src.stem, "xlsx")
                if not mid:
                    raise RuntimeError("LibreOffice could not prepare the spreadsheet.")
                _fit_workbook_landscape(mid, fitted)
                source = fitted
        elif src.stem.startswith("-"):
            # Guard LibreOffice CLI against filenames starting with '-'.
            safe_src = tmp / f"input{ext}"
            shutil.copy2(src, safe_src)
            source = safe_src
        run_soffice("pdf", source, tmp / "b")
        made = find_converted(tmp / "b", source.stem, "pdf")
        if not made:
            raise RuntimeError("LibreOffice did not produce a PDF file.")
        shutil.copy2(made, out)
    return out


def pdf_to_jpg(src, folder, progress):
    with open(src, "rb") as fh:
        reader = PdfReader(fh)
        if reader.is_encrypted and not reader.decrypt(""):
            raise ValueError(f"{Path(src).name}: password needed or incorrect.")
    out = []
    with PDF_LOCK:
        doc = open_doc(src)
        try:
            count = len(doc)
            if count == 0:
                raise ValueError("This PDF has no pages.")
            for i in range(count):
                path = unique_path(folder / f"{src.stem}_page{i + 1}.jpg")
                render_page(doc, i, 2).save(path, quality=92)
                out.append(path)
                progress(i + 1, count)
        finally:
            doc.close()
    return out


def compress_to_size(src, out, kb, progress):
    with open(src, "rb") as fh:
        reader = PdfReader(fh)
        if reader.is_encrypted and not reader.decrypt(""):
            raise ValueError(f"{Path(src).name}: password needed or incorrect.")
    if src.stat().st_size <= kb * 1024:
        raise ValueError(f"The file is already under {kb} KB.")
    steps = ((150, 75), (120, 60), (100, 50), (80, 40), (60, 35), (45, 30))
    with PDF_LOCK:
        doc = open_doc(src)
        try:
            count = len(doc)
            if count == 0:
                raise ValueError("This PDF has no pages.")
            for n, (dpi, quality) in enumerate(steps, 1):
                pages = [render_page(doc, i, dpi / 72) for i in range(count)]
                data = io.BytesIO()
                pages[0].save(
                    data,
                    "PDF",
                    save_all=True,
                    append_images=pages[1:],
                    resolution=dpi,
                    quality=quality,
                )
                progress(n, len(steps))
                if data.tell() <= kb * 1024:
                    out.write_bytes(data.getvalue())
                    return out
        finally:
            doc.close()
    raise ValueError(f"Could not compress under {kb} KB. Try a larger target size.")


def change_format(src, fmt, folder):
    src = Path(src)
    if not src.exists():
        raise FileNotFoundError(f"{src.name} was moved or deleted.")
    ext = src.suffix.lower()
    if ext == f".{fmt}":
        raise ValueError(f"It is already a .{fmt} file.")
    out = unique_path(folder / f"{src.stem}.{fmt}")
    if fmt == "pdf" and ext in CONVERTIBLE:
        return [convert_one(src, folder)]
    if ext in IMAGES and fmt in PICTURES:
        if ext in (".heic", ".heif") and not HEIF_OK:
            raise MissingEngineError(
                "pillow-heif",
                "pillow-heif is needed for HEIC/HEIF photos.",
            )
        if fmt in ("png", "webp", "tiff", "ico", "avif"):
            with Image.open(src) as img:
                if ext == ".ico":
                    pages = [_extract_ico_best(img)]
                else:
                    pages = [
                        ImageOps.exif_transpose(f).convert("RGBA")
                        for f in ImageSequence.Iterator(img)
                    ]
        else:
            pages = load_images(src)
        if not pages:
            raise ValueError(f"{src.name}: no readable frames found.")
        save_kw = _pil_save_kwargs(fmt)
        outs = []
        for i, page in enumerate(pages, 1):
            if fmt == "ico" and max(page.size) > 256:
                page = page.copy()
                page.thumbnail((256, 256), Image.Resampling.LANCZOS)
            path = (
                out
                if len(pages) == 1
                else unique_path(folder / f"{src.stem}_page{i}.{fmt}")
            )
            page.save(path, **save_kw)
            outs.append(path)
        return outs
    if ext in RICH_TEXT | CODE_DATA | {".mhtml", ".mht"} and fmt == "html":
        if ext in (".md", ".markdown"):
            html_str = markdown_to_html(_read_text_safe(src), src.stem)
        elif ext == ".eml":
            html_str = eml_to_html(src)
        elif ext == ".msg":
            html_str = msg_to_html(src)
        elif ext in (".mhtml", ".mht"):
            html_str = mhtml_to_html(src)
        else:
            html_str = code_data_to_html(src)
        out.write_text(html_str, encoding="utf-8")
        return [out]
    if ext == ".eml" and fmt == "txt":
        out.write_text(eml_to_text(src), encoding="utf-8")
        return [out]
    if ext in CODE_DATA | {".md", ".markdown", ".tsv"} and fmt == "txt":
        out.write_text(_read_text_safe(src), encoding="utf-8")
        return [out]
    if ext in EBOOK_XPS and fmt == "txt":
        if pymupdf is None:
            raise MissingEngineError(
                "pymupdf",
                "PyMuPDF is needed for XPS, OXPS, EPUB & FB2 files.",
            )
        doc = pymupdf.open(str(src))
        try:
            out.write_text("\n\n".join(pg.get_text() for pg in doc), encoding="utf-8")
        finally:
            doc.close()
        return [out]
    if ext == ".pdf":
        with open(src, "rb") as fh:
            reader = PdfReader(fh)
            if reader.is_encrypted and not reader.decrypt(""):
                raise ValueError(f"{src.name}: password needed or incorrect.")
            if fmt == "txt":
                out.write_text(
                    "\n\n".join(pg.extract_text() or "" for pg in reader.pages),
                    encoding="utf-8",
                )
                return [out]
        if fmt == "docx":
            return [pdf_to_word(src, out)]
        if fmt in PICTURES:
            outs = []
            save_kw = _pil_save_kwargs(fmt)
            with PDF_LOCK:
                doc = open_doc(src)
                try:
                    for i in range(len(doc)):
                        path = unique_path(folder / f"{src.stem}_page{i + 1}.{fmt}")
                        render_page(doc, i, 2).save(path, **save_kw)
                        outs.append(path)
                finally:
                    doc.close()
            return outs
    elif any(ext in sources and fmt in targets for sources, targets in FAMILIES):
        with tempfile.TemporaryDirectory() as t:
            src_to_use = src
            if ext == ".tsv":
                src_to_use = Path(t) / f"{src.stem}.xlsx"
                tsv_to_xlsx(src, src_to_use)
            target = "txt:Text (encoded):UTF8" if fmt == "txt" else fmt
            run_soffice(target, src_to_use, Path(t))
            made = find_converted(t, src.stem, fmt)
            if not made:
                raise ValueError("LibreOffice could not convert this file.")
            shutil.copy2(made, out)
        return [out]
    raise ValueError(f"{ext} cannot be converted to .{fmt}.")


def pdf_task(tool, files, value, folder, progress, missing=None, on_file_done=None):
    if not files:
        raise ValueError("Choose at least one file.")
    src = Path(files[0])
    folder = Path(folder) if folder else src.parent

    if tool == "photos":
        out = unique_path(folder / "merged_photos.pdf")
        pages = []
        for n, f in enumerate(files, 1):
            pages.extend(load_images(f))
            progress(n, len(files))
        if not pages:
            raise ValueError("No readable images found.")
        try:
            pages[0].save(out, "PDF", save_all=True, append_images=pages[1:])
        except Exception:
            out.unlink(missing_ok=True)
            raise
        return [out], [], None

    if tool in ("convert", "format"):
        done, failed, pending = [], [], [str(p) for p in files]
        for n, f in enumerate(files, 1):
            hit_missing = False
            try:
                if tool == "format":
                    done.extend(change_format(f, value, folder))
                else:
                    done.append(convert_one(f, folder))
            except MissingEngineError as e:
                hit_missing = True
                if missing is not None and e.engine_key not in missing:
                    missing.append(e.engine_key)
                failed.append(f"{Path(f).name}: {e}")
            except Exception as e:
                failed.append(f"{Path(f).name}: {e}")
            if not hit_missing and str(f) in pending:
                pending.remove(str(f))
            if on_file_done is not None:
                try:
                    on_file_done(list(pending))
                except Exception:
                    pass
            progress(n, len(files))
        return done, failed, None

    if tool == "word":
        out = unique_path(folder / f"{src.stem}.docx")
        return [pdf_to_word(src, out, value)], [], None

    if tool == "jpg":
        return pdf_to_jpg(src, folder, progress), [], None

    suffix = {
        "merge": "merged",
        "remove": "edited",
        "extract": "extracted",
        "rotate": "rotated",
        "compress": "small",
        "protect": "protected",
        "unlock": "unlocked",
    }[tool]
    out = unique_path(folder / f"{src.stem}_{suffix}.pdf")
    meta = None

    if tool == "compress" and value.strip():
        clean = value.strip()
        if not clean.isdigit() or int(clean) < 1:
            raise ValueError("Enter target size in KB as a whole number (e.g. 200).")
        orig_sz = src.stat().st_size
        result = compress_to_size(src, out, int(clean), progress)
        meta = (orig_sz, result.stat().st_size)
        return [result], [], meta

    writer = PdfWriter()
    # Keep reader file handles open until writer.write() completes to avoid closed-stream seeks.
    with contextlib.ExitStack() as stack:
        if tool == "merge":
            for n, f in enumerate(files, 1):
                fh = stack.enter_context(open(f, "rb"))
                reader = PdfReader(fh)
                if reader.is_encrypted and not reader.decrypt(""):
                    raise ValueError(f"{Path(f).name}: password needed or incorrect.")
                writer.append(reader)
                progress(n, len(files))
        elif tool in ("remove", "extract", "rotate"):
            fh = stack.enter_context(open(src, "rb"))
            reader = PdfReader(fh)
            if reader.is_encrypted and not reader.decrypt(""):
                raise ValueError(f"{src.name}: password needed or incorrect.")
            total = len(reader.pages)
            chosen = parse_pages(value, total)
            if tool == "remove" and len(chosen) == total:
                raise ValueError("You cannot remove every page from a PDF.")
            for i, page in enumerate(reader.pages, 1):
                if tool == "rotate" and i in chosen:
                    page.rotate(90)
                if tool == "rotate" or (i in chosen) == (tool == "extract"):
                    writer.add_page(page)
                progress(i, total)
        elif tool == "unlock":
            fh = stack.enter_context(open(src, "rb"))
            reader = PdfReader(fh)
            if not reader.is_encrypted:
                raise ValueError("This PDF is not password-protected.")
            if not reader.decrypt(value):
                raise ValueError("Incorrect password. Please try again.")
            writer.clone_document_from_reader(reader)
        elif tool == "protect":
            if len(value) < 4:
                raise ValueError("Use a password of at least 4 characters.")
            fh = stack.enter_context(open(src, "rb"))
            reader = PdfReader(fh)
            if reader.is_encrypted and not reader.decrypt(""):
                raise ValueError(f"{src.name}: unlock this PDF first before protecting it.")
            writer.clone_document_from_reader(reader)
            writer.encrypt(value, algorithm="AES-256")
        elif tool == "compress":
            orig_sz = src.stat().st_size
            fh = stack.enter_context(open(src, "rb"))
            reader = PdfReader(fh)
            if reader.is_encrypted and not reader.decrypt(""):
                raise ValueError(f"{src.name}: password needed or incorrect.")
            writer.clone_document_from_reader(reader)
            total = len(writer.pages)
            for n, page in enumerate(writer.pages, 1):
                for img in page.images:
                    try:
                        if img.image.mode in ("RGB", "L"):
                            img.replace(img.image, quality=60)
                    except Exception:
                        pass
                try:
                    page.compress_content_streams()
                except Exception:
                    pass
                progress(n, max(total, 1))
            try:
                writer.compress_identical_objects(remove_duplicates=True, remove_unreferenced=True)
            except Exception:
                pass

        try:
            with open(out, "wb") as f:
                writer.write(f)
        except Exception:
            out.unlink(missing_ok=True)
            raise

    if tool == "compress":
        new_sz = out.stat().st_size
        if new_sz >= orig_sz:
            out.unlink(missing_ok=True)
            raise ValueError("This PDF is already compact. Try entering a target size in KB.")
        meta = (orig_sz, new_sz)

    return [out], [], meta


# ---------------------------------------------------------------------------
# Vector icon generator (3× supersampled crisp icons via Pillow)
# ---------------------------------------------------------------------------
def _hex_rgba(hx, alpha=255):
    hx = hx.lstrip("#")
    return (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16), alpha)


def make_logo_pil(px=128):
    """Render a crisp, modern diagonal-gradient PDF Studio icon."""
    s = px * 4
    # Smooth diagonal gradient (deep indigo -> electric violet -> subtle sky glow)
    grad = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    gp = grad.load()
    c1 = (67, 56, 202)    # #4338CA
    c2 = (109, 94, 248)   # #6D5EF8
    c3 = (139, 92, 246)   # #8B5CF6
    for y in range(s):
        ty = y / (s - 1)
        for x in range(s):
            tx = x / (s - 1)
            t = 0.55 * tx + 0.45 * ty
            if t < 0.55:
                u = t / 0.55
                r = int(c1[0] + (c2[0] - c1[0]) * u)
                g = int(c1[1] + (c2[1] - c1[1]) * u)
                b = int(c1[2] + (c2[2] - c1[2]) * u)
            else:
                u = (t - 0.55) / 0.45
                r = int(c2[0] + (c3[0] - c2[0]) * u)
                g = int(c2[1] + (c3[1] - c2[1]) * u)
                b = int(c2[2] + (c3[2] - c2[2]) * u)
            # Subtle top-right radial glow (#38BDF8)
            dx = tx - 0.85
            dy = ty - 0.14
            dist = (dx * dx + dy * dy) ** 0.5
            glow = max(0.0, 1.0 - dist / 0.72) ** 2 * 0.42
            r = min(255, int(r + (56 - r) * glow))
            g = min(255, int(g + (189 - g) * glow))
            b = min(255, int(b + (248 - b) * glow))
            gp[x, y] = (r, g, b, 255)

    mask = Image.new("L", (s, s), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, s - 1, s - 1), radius=int(s * 0.26), fill=255)

    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    img.paste(grad, (0, 0), mask)

    # Frosted back sheet (slightly tilted for modern depth)
    back = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    bd = ImageDraw.Draw(back)
    bd.rounded_rectangle(
        (int(s * 0.24), int(s * 0.20), int(s * 0.68), int(s * 0.78)),
        radius=int(s * 0.075),
        fill=(255, 255, 255, 92),
    )
    back = back.rotate(10, resample=Image.Resampling.BICUBIC, center=(s // 2, s // 2))
    img = Image.alpha_composite(img, back)

    # Soft shadow under front document sheet
    shadow = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.rounded_rectangle(
        (int(s * 0.30), int(s * 0.24), int(s * 0.77), int(s * 0.85)),
        radius=int(s * 0.07),
        fill=(20, 14, 70, 75),
    )
    img = Image.alpha_composite(img, shadow)

    # Front folded-corner document sheet
    x0, y0, x1, y1 = int(s * 0.31), int(s * 0.21), int(s * 0.76), int(s * 0.81)
    fold = int(s * 0.145)
    rad = int(s * 0.055)
    d = ImageDraw.Draw(img)
    # Main crisp white polygon with notched top-right corner
    sheet = [
        (x0 + rad, y0),
        (x1 - fold, y0),
        (x1, y0 + fold),
        (x1, y1 - rad),
        (x1 - rad, y1),
        (x0 + rad, y1),
        (x0, y1 - rad),
        (x0, y0 + rad),
    ]
    d.polygon(sheet, fill=(255, 255, 255, 252))
    # Rounded outer corners on the 3 non-folded corners
    for cx, cy in ((x0 + rad, y0 + rad), (x0 + rad, y1 - rad), (x1 - rad, y1 - rad)):
        d.ellipse((cx - rad, cy - rad, cx + rad, cy + rad), fill=(255, 255, 255, 252))

    # Folded dog-ear flap
    d.polygon(
        [(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)],
        fill=_hex_rgba("#DCE2FF"),
    )

    # Clean modern accent badge bar + subtle lines inside the sheet
    d.rounded_rectangle(
        (int(s * 0.385), int(s * 0.39), int(s * 0.565), int(s * 0.455)),
        radius=int(s * 0.03),
        fill=_hex_rgba("#E11D48"),
    )
    for y_frac, w_frac, alpha in ((0.52, 0.295, 235), (0.605, 0.295, 190), (0.69, 0.20, 145)):
        d.rounded_rectangle(
            (int(s * 0.385), int(s * y_frac), int(s * (0.385 + w_frac)), int(s * (y_frac + 0.048))),
            radius=int(s * 0.024),
            fill=_hex_rgba("#5B50F0", alpha),
        )

    # Subtle glossy inner border ring
    border_layer = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    ImageDraw.Draw(border_layer).rounded_rectangle(
        (1, 1, s - 2, s - 2),
        radius=int(s * 0.26),
        outline=(255, 255, 255, 62),
        width=max(2, s // 64),
    )
    img = Image.alpha_composite(img, border_layer)

    return img.resize((px, px), Image.Resampling.LANCZOS)


def make_logo(size=36):
    pil = make_logo_pil(size * 2)
    return ctk.CTkImage(pil, size=(size, size))


def make_tool_icon(key, size=44):
    cat = TOOL_CATEGORY[key]
    fg_hex, light_bg, dark_bg = CAT_COLORS[cat]

    def draw_one(bg_hex):
        s = size * 3
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((0, 0, s - 1, s - 1), radius=int(s * 0.28), fill=_hex_rgba(bg_hex))
        fg = _hex_rgba(fg_hex)
        w = max(5, int(s * 0.058))
        cx, cy = s // 2, s // 2

        if key == "convert":
            # Document + crisp PDF label
            d.rounded_rectangle((s * 0.25, s * 0.18, s * 0.75, s * 0.82), radius=s * 0.08, outline=fg, width=w)
            d.rounded_rectangle((s * 0.20, s * 0.50, s * 0.80, s * 0.76), radius=s * 0.07, fill=fg)
            d.text((cx, s * 0.63), "PDF", fill="white", anchor="mm", font=pil_font(int(s * 0.165), True))
            d.line((s * 0.36, s * 0.34, s * 0.64, s * 0.34), fill=fg, width=w)
        elif key == "format":
            # Two opposite swap arrows
            d.line((s * 0.26, s * 0.38, s * 0.74, s * 0.38), fill=fg, width=w)
            d.line((s * 0.60, s * 0.25, s * 0.74, s * 0.38, s * 0.60, s * 0.50), fill=fg, width=w, joint="curve")
            d.line((s * 0.74, s * 0.64, s * 0.26, s * 0.64), fill=fg, width=w)
            d.line((s * 0.40, s * 0.52, s * 0.26, s * 0.64, s * 0.40, s * 0.77), fill=fg, width=w, joint="curve")
        elif key == "photos":
            # Stacked image frame with mountain & sun
            d.rounded_rectangle((s * 0.20, s * 0.22, s * 0.72, s * 0.68), radius=s * 0.07, outline=fg, width=max(4, w - 1))
            d.rounded_rectangle((s * 0.28, s * 0.32, s * 0.82, s * 0.78), radius=s * 0.07, fill=_hex_rgba(bg_hex), outline=fg, width=w)
            d.ellipse((s * 0.60, s * 0.42, s * 0.72, s * 0.54), fill=fg)
            d.polygon([(s * 0.34, s * 0.71), (s * 0.49, s * 0.52), (s * 0.62, s * 0.71)], fill=fg)
            d.polygon([(s * 0.52, s * 0.71), (s * 0.64, s * 0.57), (s * 0.75, s * 0.71)], fill=fg)
        elif key == "word":
            # Document + W pill
            d.rounded_rectangle((s * 0.26, s * 0.18, s * 0.76, s * 0.82), radius=s * 0.08, outline=fg, width=w)
            d.line((s * 0.38, s * 0.33, s * 0.64, s * 0.33), fill=fg, width=max(4, w - 1))
            d.rounded_rectangle((s * 0.18, s * 0.46, s * 0.60, s * 0.74), radius=s * 0.07, fill=fg)
            d.text((s * 0.39, s * 0.60), "W", fill="white", anchor="mm", font=pil_font(int(s * 0.19), True))
        elif key == "jpg":
            # Picture + JPG badge
            d.rounded_rectangle((s * 0.20, s * 0.20, s * 0.80, s * 0.68), radius=s * 0.08, outline=fg, width=w)
            d.ellipse((s * 0.58, s * 0.30, s * 0.69, s * 0.41), fill=fg)
            d.polygon([(s * 0.28, s * 0.62), (s * 0.44, s * 0.42), (s * 0.58, s * 0.62)], fill=fg)
            d.rounded_rectangle((s * 0.22, s * 0.56, s * 0.78, s * 0.80), radius=s * 0.07, fill=fg)
            d.text((cx, s * 0.68), "JPG", fill="white", anchor="mm", font=pil_font(int(s * 0.16), True))
        elif key == "merge":
            # Two overlapping pages joined with +
            d.rounded_rectangle((s * 0.20, s * 0.19, s * 0.58, s * 0.66), radius=s * 0.07, outline=fg, width=w)
            d.rounded_rectangle((s * 0.42, s * 0.34, s * 0.80, s * 0.81), radius=s * 0.07, fill=_hex_rgba(bg_hex), outline=fg, width=w)
            d.line((s * 0.61, s * 0.49, s * 0.61, s * 0.66), fill=fg, width=w)
            d.line((s * 0.525, s * 0.575, s * 0.695, s * 0.575), fill=fg, width=w)
        elif key == "remove":
            # Document with X
            d.rounded_rectangle((s * 0.25, s * 0.18, s * 0.75, s * 0.82), radius=s * 0.08, outline=fg, width=w)
            d.line((s * 0.39, s * 0.40, s * 0.61, s * 0.62), fill=fg, width=w)
            d.line((s * 0.61, s * 0.40, s * 0.39, s * 0.62), fill=fg, width=w)
        elif key == "extract":
            # Document with arrow popping right
            d.rounded_rectangle((s * 0.20, s * 0.20, s * 0.64, s * 0.80), radius=s * 0.08, outline=fg, width=w)
            d.line((s * 0.46, s * 0.50, s * 0.82, s * 0.50), fill=fg, width=w)
            d.line((s * 0.68, s * 0.36, s * 0.82, s * 0.50, s * 0.68, s * 0.64), fill=fg, width=w, joint="curve")
        elif key == "rotate":
            # Clockwise circular arrow
            d.arc((s * 0.22, s * 0.22, s * 0.78, s * 0.78), start=-45, end=255, fill=fg, width=w)
            d.polygon([(s * 0.62, s * 0.18), (s * 0.82, s * 0.30), (s * 0.62, s * 0.42)], fill=fg)
        elif key == "compress":
            # Inward arrows squeezing center bar
            d.line((s * 0.26, s * 0.50, s * 0.74, s * 0.50), fill=fg, width=w)
            d.line((s * 0.50, s * 0.16, s * 0.50, s * 0.40), fill=fg, width=w)
            d.line((s * 0.36, s * 0.28, s * 0.50, s * 0.41, s * 0.64, s * 0.28), fill=fg, width=w, joint="curve")
            d.line((s * 0.50, s * 0.84, s * 0.50, s * 0.60), fill=fg, width=w)
            d.line((s * 0.36, s * 0.72, s * 0.50, s * 0.59, s * 0.64, s * 0.72), fill=fg, width=w, joint="curve")
        elif key == "protect":
            # Closed padlock
            d.arc((s * 0.33, s * 0.18, s * 0.67, s * 0.54), start=180, end=0, fill=fg, width=w)
            d.rounded_rectangle((s * 0.25, s * 0.43, s * 0.75, s * 0.81), radius=s * 0.09, fill=fg)
            d.ellipse((cx - s * 0.06, s * 0.55, cx + s * 0.06, s * 0.67), fill="white")
        elif key == "unlock":
            # Open padlock
            d.arc((s * 0.39, s * 0.16, s * 0.75, s * 0.52), start=180, end=355, fill=fg, width=w)
            d.line((s * 0.39, s * 0.32, s * 0.39, s * 0.45), fill=fg, width=w)
            d.rounded_rectangle((s * 0.23, s * 0.43, s * 0.73, s * 0.81), radius=s * 0.09, fill=fg)
            d.ellipse((s * 0.48 - s * 0.06, s * 0.55, s * 0.48 + s * 0.06, s * 0.67), fill="white")
        return img

    return ctk.CTkImage(light_image=draw_one(light_bg), dark_image=draw_one(dark_bg), size=(size, size))


def make_nav_icon(kind, size=18):
    def draw_one(color_hex):
        s = size * 4
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        c = _hex_rgba(color_hex)
        w = max(5, int(s * 0.085))
        if kind == "home":
            d.line((s * 0.14, s * 0.48, s * 0.50, s * 0.16, s * 0.86, s * 0.48), fill=c, width=w, joint="curve")
            d.rounded_rectangle((s * 0.24, s * 0.44, s * 0.76, s * 0.84), radius=s * 0.06, outline=c, width=w)
        elif kind == "recent":
            d.ellipse((s * 0.14, s * 0.14, s * 0.86, s * 0.86), outline=c, width=w)
            d.line((s * 0.50, s * 0.30, s * 0.50, s * 0.52, s * 0.67, s * 0.62), fill=c, width=w, joint="curve")
        elif kind == "feedback":
            d.rounded_rectangle((s * 0.14, s * 0.20, s * 0.86, s * 0.70), radius=s * 0.12, outline=c, width=w)
            d.polygon([(s * 0.28, s * 0.68), (s * 0.28, s * 0.86), (s * 0.48, s * 0.68)], fill=c)
        elif kind == "settings":
            d.ellipse((s * 0.24, s * 0.24, s * 0.76, s * 0.76), outline=c, width=w)
            d.ellipse((s * 0.40, s * 0.40, s * 0.60, s * 0.60), fill=c)
            for dx, dy in ((0, -0.34), (0, 0.34), (-0.34, 0), (0.34, 0)):
                d.ellipse(
                    (s * (0.5 + dx - 0.08), s * (0.5 + dy - 0.08), s * (0.5 + dx + 0.08), s * (0.5 + dy + 0.08)),
                    fill=c,
                )
        elif kind == "upload":
            d.line((s * 0.50, s * 0.66, s * 0.50, s * 0.18), fill=c, width=w)
            d.line((s * 0.30, s * 0.38, s * 0.50, s * 0.18, s * 0.70, s * 0.38), fill=c, width=w, joint="curve")
            d.line((s * 0.18, s * 0.68, s * 0.18, s * 0.82, s * 0.82, s * 0.82, s * 0.82, s * 0.68), fill=c, width=w, joint="curve")
        return img

    return ctk.CTkImage(light_image=draw_one("#334155"), dark_image=draw_one("#CBD5E1"), size=(size, size))


def make_upload_badge(size=52):
    def draw_one(bg_hex, fg_hex):
        s = size * 3
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.ellipse((0, 0, s - 1, s - 1), fill=_hex_rgba(bg_hex))
        c = _hex_rgba(fg_hex)
        w = max(5, int(s * 0.06))
        d.line((s * 0.50, s * 0.64, s * 0.50, s * 0.28), fill=c, width=w)
        d.line((s * 0.34, s * 0.44, s * 0.50, s * 0.28, s * 0.66, s * 0.44), fill=c, width=w, joint="curve")
        d.line((s * 0.26, s * 0.60, s * 0.26, s * 0.72, s * 0.74, s * 0.72, s * 0.74, s * 0.60), fill=c, width=w, joint="curve")
        return img

    return ctk.CTkImage(
        light_image=draw_one("#EEF0FF", "#5B50F0"),
        dark_image=draw_one("#232748", "#8B84FF"),
        size=(size, size),
    )


def make_ext_badge(ext, size=38):
    ext = ext.lstrip(".").upper()[:4] or "FILE"
    palette = {
        "PDF": ("#E11D48", "#FDECEF", "#321922"),
        "DOCX": ("#2563EB", "#EFF6FF", "#172554"),
        "DOC": ("#2563EB", "#EFF6FF", "#172554"),
        "XLSX": ("#059669", "#ECFDF5", "#064E3B"),
        "CSV": ("#059669", "#ECFDF5", "#064E3B"),
        "JPG": ("#D97706", "#FFFBEB", "#451A03"),
        "PNG": ("#7C3AED", "#F5F3FF", "#2E1065"),
    }
    fg_h, l_bg, d_bg = palette.get(ext, ("#5B50F0", "#EEF0FF", "#232748"))

    def draw_one(bg_hex):
        s = size * 3
        img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((0, 0, s - 1, s - 1), radius=int(s * 0.26), fill=_hex_rgba(bg_hex))
        d.text((s // 2, s // 2), ext, fill=_hex_rgba(fg_h), anchor="mm", font=pil_font(int(s * 0.27), True))
        return img

    return ctk.CTkImage(light_image=draw_one(l_bg), dark_image=draw_one(d_bg), size=(size, size))


# ---------------------------------------------------------------------------
# Reusable flicker-free hover helper
# ---------------------------------------------------------------------------
def _pointer_inside(widget):
    try:
        px, py = widget.winfo_pointerxy()
        x0, y0 = widget.winfo_rootx(), widget.winfo_rooty()
        return x0 <= px <= x0 + widget.winfo_width() and y0 <= py <= y0 + widget.winfo_height()
    except Exception:
        return False


def bind_card_click_hover(card, command, hover_bg=CARD_HOVER, base_bg=CARD, hover_border=ACCENT, base_border=LINE):
    """Make an entire CTkFrame clickable with smooth flicker-free hover."""
    def on_enter(_=None):
        card.configure(fg_color=hover_bg, border_color=hover_border)

    def on_leave(_=None):
        if not _pointer_inside(card):
            card.configure(fg_color=base_bg, border_color=base_border)

    def on_click(_=None):
        command()

    def attach(widget):
        widget.bind("<Enter>", on_enter, add="+")
        widget.bind("<Leave>", on_leave, add="+")
        widget.bind("<Button-1>", on_click, add="+")
        try:
            widget.configure(cursor="hand2")
        except Exception:
            pass
        for child in widget.winfo_children():
            attach(child)

    attach(card)


# ---------------------------------------------------------------------------
# Main Application
# ---------------------------------------------------------------------------
class App(ctk.CTk, *((TkinterDnD.DnDWrapper,) if TkinterDnD else ())):
    def __init__(self):
        cfg = load_config()
        saved_mode = cfg.get("appearance", "System")
        if saved_mode not in ("System", "Light", "Dark"):
            saved_mode = "System"
        self.appearance_mode = saved_mode
        ctk.set_appearance_mode(saved_mode)

        super().__init__(fg_color=BG)
        self.title(APP_NAME)
        self.geometry("1040x700")
        self.minsize(820, 580)

        saved_folder = cfg.get("folder", "")
        self.out_dir = Path(saved_folder) if saved_folder and Path(saved_folder).is_dir() else None
        self.out_dir_var = ctk.StringVar(value=self._folder_label())

        self.busy = False
        self.tool = None
        self.entry = None
        self.order = []
        self.src = None
        self.first = 0
        self.total = 0
        self.checks = {}
        self.page_cards = {}
        self._preview_gen = 0
        self._order_gen = 0
        self._meta_cache = {}
        self._progress_indeterminate = False
        self._search_after = None
        self._poll_after = None
        self._current_nav = "Home"
        self._last_saved = []
        self._category_filter = "All"
        self._ui_queue = queue.Queue()
        self._closing = False
        self._recovery_bar = None

        # Cache icons so switching views is instant.
        self.logo_img = make_logo(38)
        try:
            from PIL import ImageTk
            self._win_icon = ImageTk.PhotoImage(make_logo_pil(64))
            self.iconphoto(False, self._win_icon)
        except Exception:
            pass
        self.tool_icons = {k: make_tool_icon(k, 44) for k in TOOLS}
        self.tool_icons_sm = {k: make_tool_icon(k, 38) for k in TOOLS}
        self.nav_icons = {k: make_nav_icon(k, 17) for k in ("home", "recent", "feedback", "settings")}
        self.upload_img = make_upload_badge(40)
        self._ext_icons = {}

        # Optional drag-and-drop
        self.dnd_active = False
        if TkinterDnD:
            try:
                self.TkdndVersion = TkinterDnD._require(self)
                self.drop_target_register(DND_FILES)
                self.dnd_bind("<<Drop>>", self.on_drop)
                self.dnd_active = True
            except (RuntimeError, AttributeError):
                self.dnd_active = False

        self._build_shell()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.show_home()
        self._check_recovery()
        self._poll_ui_queue()

    def report_callback_exception(self, exc_type, exc_val, exc_tb):
        log_crash(exc_type, exc_val, exc_tb, context="Tk callback")
        try:
            if self.winfo_exists() and hasattr(self, "status"):
                self.status.configure(text="Recovered from an unexpected error (details saved to crash log).")
        except Exception:
            pass

    def _on_close(self):
        if self.busy:
            if not messagebox.askyesno(
                APP_NAME,
                "A file task is still running.\n\nIf you close now, remaining files will be saved so you can resume next time. Close anyway?",
            ):
                return
        self._closing = True
        self._preview_gen += 1
        self._order_gen += 1
        for aid in (self._search_after, self._poll_after):
            if aid is not None:
                try:
                    self.after_cancel(aid)
                except Exception:
                    pass
        try:
            self.destroy()
        except Exception:
            pass

    def _enqueue_ui(self, fn):
        """Thread-safe way for worker threads to schedule UI updates."""
        if not getattr(self, "_closing", False):
            self._ui_queue.put(fn)

    def _poll_ui_queue(self):
        if getattr(self, "_closing", False) or not self.winfo_exists():
            return
        # Drain up to 20 callbacks per frame so heavy batches never cause UI lag.
        for _ in range(20):
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception as e:
                log_crash(type(e), e, e.__traceback__, context="UI queue")
        if not self._closing and self.winfo_exists():
            self._poll_after = self.after(20, self._poll_ui_queue)

    def _check_recovery(self):
        sess = load_session()
        if not sess:
            return
        tool = sess["tool"]
        files = sess["files"]
        kind = sess.get("kind", "queue")
        name = TOOLS[tool][0]
        if kind == "batch":
            msg = f"↻  Recovered {len(files)} unfinished file(s) from {name}"
            btn_txt = "Resume"
        else:
            msg = f"↻  Recovered your previous {name} session ({len(files)} file(s))"
            btn_txt = "Restore"

        bar = ctk.CTkFrame(
            self,
            fg_color=WARN_SOFT,
            corner_radius=12,
            border_width=1,
            border_color=WARN,
        )
        self._recovery_bar = bar

        ctk.CTkLabel(
            bar, text=msg, text_color=WARN, font=ui_font(12, True), anchor="w"
        ).pack(side="left", padx=16, pady=9, fill="x", expand=True)

        def discard():
            clear_session()
            bar.destroy()
            self._recovery_bar = None
            self.status.configure(text="Previous session discarded.")

        def restore():
            bar.destroy()
            self._recovery_bar = None
            saved_folder = sess.get("folder") or ""
            if saved_folder and Path(saved_folder).is_dir():
                self.out_dir = Path(saved_folder)
                self.out_dir_var.set(self._folder_label())
            self.show_tool(tool)
            saved_val = sess.get("value") or ""
            if self.entry is not None and saved_val:
                if tool == "format":
                    if saved_val in FORMATS:
                        self.entry.set(saved_val)
                elif tool not in ("protect", "unlock"):
                    self.entry.delete(0, "end")
                    self.entry.insert(0, saved_val)
            paths = [Path(p) for p in files]
            if kind == "batch":
                self.run(paths)
            elif tool in ("merge", "photos"):
                self.order = paths
                self.draw_order()
            elif tool in ("remove", "extract", "rotate"):
                self.src = paths[0]
                self.first = int(sess.get("first") or 0)
                self.draw_preview()
                if self.entry is not None and saved_val:
                    self.sync_checks()

        self.secondary_button(bar, "Discard", discard, width=82, height=30).pack(
            side="right", padx=(4, 12)
        )
        self.button(
            bar, btn_txt, restore, width=90, height=30, fg_color=WARN, hover_color="#B45309"
        ).pack(side="right", padx=4)
        bar.grid(row=1, column=2, sticky="ew", padx=28, pady=(4, 4))

    def _folder_label(self):
        return str(self.out_dir) if self.out_dir else "Same folder as original file"

    def _ext_icon(self, ext):
        key = ext.lower()
        if key not in self._ext_icons:
            self._ext_icons[key] = make_ext_badge(key, 38)
        return self._ext_icons[key]

    def _build_shell(self):
        self.grid_columnconfigure(2, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sidebar
        side = ctk.CTkFrame(self, width=220, corner_radius=0, fg_color=SIDE)
        side.grid(row=0, column=0, rowspan=3, sticky="ns")
        side.pack_propagate(False)

        # Subtle vertical divider between sidebar & content
        ctk.CTkFrame(self, width=1, corner_radius=0, fg_color=LINE).grid(
            row=0, column=1, rowspan=3, sticky="ns"
        )

        # Brand header
        brand = ctk.CTkFrame(side, fg_color="transparent")
        brand.pack(fill="x", padx=18, pady=(22, 20))
        ctk.CTkLabel(brand, text="", image=self.logo_img).pack(side="left", padx=(0, 11))
        brand_txt = ctk.CTkFrame(brand, fg_color="transparent")
        brand_txt.pack(side="left", fill="x")
        ctk.CTkLabel(brand_txt, text=APP_NAME, font=ui_font(19, True), text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(brand_txt, text="Local & Private", font=ui_font(11), text_color=MUTED).pack(anchor="w")

        # Navigation items
        self.nav = {}
        self.nav_bars = {}
        nav_items = (
            ("Home", "home", self.show_home),
            ("Recent files", "recent", self.show_recent),
            ("Feedback", "feedback", self.show_feedback),
            ("Settings", "settings", self.show_settings),
        )
        for name, icon_key, cmd in nav_items:
            holder = ctk.CTkFrame(side, fg_color="transparent")
            holder.pack(fill="x", padx=12, pady=2)
            indicator = ctk.CTkFrame(holder, width=3, height=22, corner_radius=2, fg_color="transparent")
            indicator.pack(side="left", padx=(0, 5))
            btn = ctk.CTkButton(
                holder,
                text=f"  {name}",
                image=self.nav_icons[icon_key],
                compound="left",
                anchor="w",
                height=40,
                corner_radius=10,
                fg_color="transparent",
                hover_color=SOFT,
                text_color=TEXT,
                font=ui_font(13, True),
                command=cmd,
            )
            btn.pack(side="left", fill="x", expand=True)
            self.nav[name] = btn
            self.nav_bars[name] = indicator

        # Sidebar footer status card
        footer = ctk.CTkFrame(side, fg_color=CARD_ALT, corner_radius=12, border_width=1, border_color=LINE)
        footer.pack(side="bottom", fill="x", padx=14, pady=16)

        lo_row = ctk.CTkFrame(footer, fg_color="transparent")
        lo_row.pack(fill="x", padx=12, pady=(10, 4))
        self.lo_dot = ctk.CTkLabel(lo_row, text="●", text_color=SUCCESS if SOFFICE else WARN, font=ui_font(11))
        self.lo_dot.pack(side="left")
        self.lo_lbl = ctk.CTkLabel(
            lo_row,
            text="LibreOffice Ready" if SOFFICE else "LibreOffice Missing · Fix",
            text_color=TEXT if SOFFICE else WARN,
            font=ui_font(11, True),
        )
        self.lo_lbl.pack(side="left", padx=(6, 0))
        if not SOFFICE:
            for w in (lo_row, self.lo_dot, self.lo_lbl):
                w.configure(cursor="hand2")
                w.bind("<Button-1>", lambda _e: self.show_settings())
        self._lo_row = lo_row

        dnd_row = ctk.CTkFrame(footer, fg_color="transparent")
        dnd_row.pack(fill="x", padx=12, pady=(0, 6))
        ctk.CTkLabel(dnd_row, text="●", text_color=SUCCESS, font=ui_font(11)).pack(side="left")
        ctk.CTkLabel(
            dnd_row,
            text="100% offline" + (" · DnD" if self.dnd_active else ""),
            text_color=MUTED,
            font=ui_font(11),
        ).pack(side="left", padx=(6, 0))

        ctk.CTkFrame(footer, height=1, fg_color=LINE).pack(fill="x", padx=10, pady=(2, 6))
        ctk.CTkLabel(
            footer,
            text=f"v{APP_VERSION} · Made by {MY_NAME}",
            text_color=MUTED,
            font=ui_font(11),
        ).pack(anchor="w", padx=12, pady=(0, 10))

        # Main scrollable area
        self.page = ctk.CTkScrollableFrame(
            self,
            fg_color="transparent",
            corner_radius=0,
            scrollbar_button_color=LINE_STRONG,
            scrollbar_button_hover_color=MUTED,
        )
        self.page.grid(row=0, column=2, sticky="nsew", padx=22, pady=(16, 4))

        # Result toast banner (row 1, hidden when inactive)
        self.banner = ctk.CTkFrame(
            self,
            fg_color=SUCCESS_SOFT,
            corner_radius=12,
            border_width=1,
            border_color=SUCCESS,
        )

        # Bottom status bar + progress bar
        status_wrap = ctk.CTkFrame(self, fg_color="transparent")
        status_wrap.grid(row=2, column=2, sticky="ew", padx=28, pady=(4, 12))
        status_wrap.grid_columnconfigure(0, weight=1)

        self.status = ctk.CTkLabel(
            status_wrap,
            text="Ready · All processing happens locally on this computer.",
            text_color=MUTED,
            font=ui_font(12),
            anchor="w",
        )
        self.status.grid(row=0, column=0, sticky="ew")

        self.bar = ctk.CTkProgressBar(
            status_wrap,
            height=6,
            corner_radius=3,
            progress_color=ACCENT,
            fg_color=LINE,
        )

    # -----------------------------------------------------------------------
    # Widget factories & navigation helpers
    # -----------------------------------------------------------------------
    def button(self, parent, text, cmd, **kw):
        defaults = {
            "fg_color": ACCENT,
            "hover_color": HOVER,
            "text_color": "#FFFFFF",
            "height": 38,
            "corner_radius": 10,
            "font": ui_font(13, True),
        }
        defaults.update(kw)
        return ctk.CTkButton(parent, text=text, command=cmd, **defaults)

    def secondary_button(self, parent, text, cmd, **kw):
        defaults = {
            "fg_color": CARD_ALT,
            "hover_color": SOFT,
            "text_color": TEXT,
            "border_width": 1,
            "border_color": LINE,
            "height": 36,
            "corner_radius": 10,
            "font": ui_font(12, True),
        }
        defaults.update(kw)
        return ctk.CTkButton(parent, text=text, command=cmd, **defaults)

    def _reset_scroll(self):
        try:
            self.page._parent_canvas.yview_moveto(0)
        except Exception:
            pass

    def clear(self, nav_key):
        if self._search_after is not None:
            try:
                self.after_cancel(self._search_after)
            except Exception:
                pass
            self._search_after = None
        self.tool = None
        self.entry = None
        self.src = None
        self.checks = {}
        self.page_cards = {}
        self._preview_gen += 1  # cancel any stale thumbnail renders
        self._order_gen += 1    # cancel any stale queue metadata loads
        self._current_nav = nav_key
        self.banner.grid_remove()

        for name, btn in self.nav.items():
            active = name == nav_key
            btn.configure(
                fg_color=SOFT if active else "transparent",
                text_color=ACCENT if active else TEXT,
            )
            self.nav_bars[name].configure(fg_color=ACCENT if active else "transparent")

        for w in self.page.winfo_children():
            w.destroy()
        self._reset_scroll()

    # -----------------------------------------------------------------------
    # HOME VIEW
    # -----------------------------------------------------------------------
    def show_home(self):
        self.clear("Home")

        # Hero header
        hero = ctk.CTkFrame(self.page, fg_color="transparent")
        hero.pack(fill="x", padx=6, pady=(0, 10))
        ctk.CTkLabel(
            hero,
            text="What would you like to do?",
            font=ui_font(25, True),
            text_color=TEXT,
        ).pack(anchor="w")
        ctk.CTkLabel(
            hero,
            text=f"{len(TOOLS)} offline tools to convert, edit, compress and protect your files · {len(CONVERTIBLE)} formats",
            font=ui_font(13),
            text_color=MUTED,
        ).pack(anchor="w", pady=(2, 0))

        # Pill search bar with visible placeholder & clear button
        search_box = ctk.CTkFrame(
            self.page,
            fg_color=CARD,
            corner_radius=23,
            border_width=1,
            border_color=LINE,
            height=46,
        )
        search_box.pack(fill="x", padx=6, pady=(0, 10))
        search_box.pack_propagate(False)

        ctk.CTkLabel(search_box, text="⌕", font=ui_font(18), text_color=MUTED).pack(
            side="left", padx=(16, 4)
        )

        # Do NOT bind textvariable on CTkEntry — CTk hides placeholder_text when set.
        search_entry = ctk.CTkEntry(
            search_box,
            border_width=0,
            corner_radius=0,
            fg_color="transparent",
            font=ui_font(13),
            text_color=TEXT,
            placeholder_text="Search tools (e.g. merge, compress, word, jpg)...",
            placeholder_text_color=MUTED,
        )
        search_entry.pack(side="left", fill="both", expand=True, padx=(2, 16), pady=8)

        def clear_search():
            search_entry.delete(0, "end")
            draw()
            search_entry.focus_set()

        clear_btn = ctk.CTkButton(
            search_box,
            text="✕",
            width=28,
            height=28,
            corner_radius=14,
            fg_color="transparent",
            hover_color=SOFT,
            text_color=MUTED,
            font=ui_font(12, True),
            command=clear_search,
        )

        # Category filter chips
        chip_row = ctk.CTkFrame(self.page, fg_color="transparent")
        chip_row.pack(fill="x", padx=6, pady=(0, 6))
        chips = {}

        def select_cat(cat):
            self._category_filter = cat
            for c_name, btn in chips.items():
                is_on = c_name == cat
                btn.configure(
                    fg_color=ACCENT if is_on else CARD,
                    hover_color=HOVER if is_on else SOFT,
                    text_color="#FFFFFF" if is_on else TEXT,
                    border_color=ACCENT if is_on else LINE,
                )
            draw()

        for cat_name in ("All", "Convert", "Edit pages", "Size & security"):
            count = len(TOOLS) if cat_name == "All" else len(dict(GROUPS)[cat_name])
            btn = ctk.CTkButton(
                chip_row,
                text=f"{cat_name}  ({count})",
                height=32,
                corner_radius=16,
                border_width=1,
                border_color=ACCENT if cat_name == self._category_filter else LINE,
                fg_color=ACCENT if cat_name == self._category_filter else CARD,
                hover_color=HOVER if cat_name == self._category_filter else SOFT,
                text_color="#FFFFFF" if cat_name == self._category_filter else TEXT,
                font=ui_font(12, True),
                command=lambda c=cat_name: select_cat(c),
            )
            btn.pack(side="left", padx=(0, 8))
            chips[cat_name] = btn

        body = ctk.CTkFrame(self.page, fg_color="transparent")
        body.pack(fill="x", pady=(4, 14))

        first_match = [None]

        def draw():
            for w in body.winfo_children():
                w.destroy()
            q = search_entry.get().strip().lower()
            if q:
                clear_btn.pack(side="right", padx=(0, 10))
            else:
                clear_btn.pack_forget()

            first_match[0] = None
            for title, keys in GROUPS:
                if self._category_filter != "All" and self._category_filter != title:
                    continue
                hits = [k for k in keys if q in f"{TOOLS[k][0]} {TOOLS[k][1]} {title}".lower()]
                if not hits:
                    continue
                if first_match[0] is None:
                    first_match[0] = hits[0]

                fg_hex, _, _ = CAT_COLORS[title]
                hdr = ctk.CTkFrame(body, fg_color="transparent")
                hdr.pack(fill="x", padx=6, pady=(12, 4))
                ctk.CTkFrame(hdr, width=4, height=15, corner_radius=2, fg_color=fg_hex).pack(
                    side="left", padx=(0, 8)
                )
                ctk.CTkLabel(hdr, text=title, font=ui_font(14, True), text_color=TEXT).pack(side="left")

                grid = ctk.CTkFrame(body, fg_color="transparent")
                grid.pack(fill="x")
                grid.grid_columnconfigure((0, 1), weight=1, uniform="toolcol")

                for i, key in enumerate(hits):
                    t_name, t_desc, _ = TOOLS[key]
                    card = ctk.CTkFrame(
                        grid,
                        fg_color=CARD,
                        corner_radius=14,
                        border_width=1,
                        border_color=LINE,
                    )
                    card.grid(row=i // 2, column=i % 2, sticky="ew", padx=6, pady=5)

                    inner = ctk.CTkFrame(card, fg_color="transparent")
                    inner.pack(fill="both", expand=True, padx=14, pady=11)

                    ctk.CTkLabel(inner, text="", image=self.tool_icons[key]).pack(
                        side="left", padx=(0, 12)
                    )

                    txt = ctk.CTkFrame(inner, fg_color="transparent")
                    txt.pack(side="left", fill="both", expand=True)
                    ctk.CTkLabel(
                        txt, text=t_name, font=ui_font(14, True), text_color=TEXT, anchor="w"
                    ).pack(fill="x", pady=(1, 1))
                    ctk.CTkLabel(
                        txt, text=t_desc, font=ui_font(12), text_color=MUTED, anchor="w"
                    ).pack(fill="x")

                    ctk.CTkLabel(
                        inner, text="›", font=ui_font(21), text_color=MUTED
                    ).pack(side="right", padx=(6, 2))

                    bind_card_click_hover(card, lambda k=key: self.show_tool(k))

            if not body.winfo_children():
                empty = ctk.CTkFrame(body, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
                empty.pack(fill="x", padx=6, pady=24)
                ctk.CTkLabel(
                    empty,
                    text="No matching tools found",
                    font=ui_font(15, True),
                    text_color=TEXT,
                ).pack(pady=(22, 4))
                ctk.CTkLabel(
                    empty,
                    text="Try searching for “merge”, “compress”, “word”, or “jpg”.",
                    font=ui_font(12),
                    text_color=MUTED,
                ).pack(pady=(0, 14))
                self.secondary_button(
                    empty, "Clear search", lambda: (clear_search(), select_cat("All"))
                ).pack(pady=(0, 22))

        def on_query_change(_=None):
            if self._search_after is not None:
                try:
                    self.after_cancel(self._search_after)
                except Exception:
                    pass
            self._search_after = self.after(60, draw)

        for ev in ("<KeyRelease>", "<<Paste>>", "<<Cut>>", "<<Clear>>"):
            search_entry.bind(ev, on_query_change)
        search_entry.bind(
            "<Return>",
            lambda _e: self.show_tool(first_match[0]) if first_match[0] else None,
        )
        draw()

    # -----------------------------------------------------------------------
    # TOOL VIEW
    # -----------------------------------------------------------------------
    def show_tool(self, key):
        name, desc, action = TOOLS[key]
        self.clear("Home")
        self.tool = key
        self.order = []
        self.src = None
        self.first = 0
        self.total = 0

        # Top header bar with Back button
        top = ctk.CTkFrame(self.page, fg_color="transparent")
        top.pack(fill="x", padx=6, pady=(0, 14))

        self.secondary_button(top, "←  Back", self.show_home, width=90, height=34).pack(
            side="left", padx=(0, 14)
        )
        ctk.CTkLabel(top, text="", image=self.tool_icons_sm[key]).pack(side="left", padx=(0, 12))
        title_box = ctk.CTkFrame(top, fg_color="transparent")
        title_box.pack(side="left")
        ctk.CTkLabel(title_box, text=name, font=ui_font(22, True), text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(title_box, text=desc, font=ui_font(12), text_color=MUTED).pack(anchor="w")

        # Main Drop Zone card
        drop_card = ctk.CTkFrame(
            self.page,
            fg_color=CARD,
            corner_radius=16,
            border_width=1,
            border_color=LINE,
        )
        drop_card.pack(fill="x", padx=6, pady=(0, 10))

        # Compact horizontal Drop Zone card
        zone = ctk.CTkFrame(
            drop_card,
            fg_color=CARD_ALT,
            corner_radius=12,
            border_width=1,
            border_color=LINE_STRONG,
        )
        zone.pack(fill="x", padx=16, pady=(12, 8))

        zone_row = ctk.CTkFrame(zone, fg_color="transparent")
        zone_row.pack(fill="x", padx=16, pady=10)

        ctk.CTkLabel(zone_row, text="", image=self.upload_img).pack(side="left", padx=(0, 14))

        z_txt = ctk.CTkFrame(zone_row, fg_color="transparent")
        z_txt.pack(side="left", fill="x", expand=True)
        zone_title = (
            "Drag & drop files anywhere in this window"
            if self.dnd_active
            else "Select files from your computer"
        )
        ctk.CTkLabel(z_txt, text=zone_title, font=ui_font(13, True), text_color=TEXT).pack(anchor="w")

        all_exts = self.allowed(key)
        preferred = (
            ".pdf", ".docx", ".xlsx", ".pptx", ".jpg", ".png",
            ".heic", ".svg", ".eml", ".md", ".epub", ".xps", ".vsdx", ".pub", ".cbz",
        )
        ordered = [e for e in preferred if e in all_exts] + sorted(all_exts - set(preferred))
        ext_summary = "  ·  ".join(e.upper().lstrip(".") for e in ordered[:9])
        if len(ordered) > 9:
            ext_summary += f"  ·  +{len(ordered) - 9} more"
        ctk.CTkLabel(
            z_txt, text=ext_summary, font=ui_font(11), text_color=MUTED, wraplength=440, anchor="w"
        ).pack(anchor="w", pady=(2, 0))

        self.button(zone_row, action, self.choose, width=165, height=38).pack(side="right", padx=(12, 0))

        # Tool-specific options inside drop_card
        self._build_tool_options(drop_card, key)

        # Save location row
        self._build_folder_bar(drop_card)

        # Dynamic preview / queue container
        if key in ("merge", "photos", "remove", "extract", "rotate"):
            self.preview = ctk.CTkFrame(self.page, fg_color="transparent")
            self.preview.pack(fill="x", padx=6, pady=(4, 16))
            if key in ("remove", "extract", "rotate") and self.entry is not None:
                self.entry.bind("<KeyRelease>", lambda _e: self.sync_checks())

    def _build_tool_options(self, parent, key):
        labels = {
            "remove": ("Pages to remove", "e.g. 2, 5, 8-10"),
            "extract": ("Pages to extract", "e.g. 1, 3-5"),
            "rotate": ("Pages to rotate 90° clockwise", "e.g. 2, 4-6"),
            "word": ("Pages to convert (leave empty for all)", "e.g. 1-5"),
            "compress": ("Target size in KB (optional — leave empty for auto)", "e.g. 200"),
            "protect": ("New password (min 4 characters)", "Enter password"),
            "unlock": ("Current PDF password", "Enter password"),
        }

        if key in labels:
            opt = ctk.CTkFrame(parent, fg_color="transparent")
            opt.pack(fill="x", padx=20, pady=(0, 8))

            label_text, placeholder = labels[key]
            ctk.CTkLabel(opt, text=label_text, font=ui_font(12, True), text_color=TEXT).pack(
                anchor="w", pady=(0, 5)
            )

            row = ctk.CTkFrame(opt, fg_color="transparent")
            row.pack(fill="x")

            is_pw = key in ("protect", "unlock")
            self.entry = ctk.CTkEntry(
                row,
                height=38,
                width=300,
                corner_radius=10,
                border_width=1,
                border_color=LINE_STRONG,
                fg_color=CARD_ALT,
                font=ui_font(13),
                placeholder_text=placeholder,
                show="•" if is_pw else "",
            )
            self.entry.pack(side="left")

            if is_pw:
                shown = [False]

                def toggle_pw():
                    shown[0] = not shown[0]
                    self.entry.configure(show="" if shown[0] else "•")
                    pw_btn.configure(text="Hide" if shown[0] else "Show")

                pw_btn = self.secondary_button(row, "Show", toggle_pw, width=72, height=38)
                pw_btn.pack(side="left", padx=(8, 0))

            if key == "compress":
                for preset_label, preset_val in (
                    ("Auto", ""),
                    ("100 KB", "100"),
                    ("250 KB", "250"),
                    ("500 KB", "500"),
                    ("1 MB", "1024"),
                ):
                    def _apply_preset(v=preset_val):
                        self.entry.delete(0, "end")
                        if v:
                            self.entry.insert(0, v)

                    self.secondary_button(
                        row, preset_label, _apply_preset, width=68, height=34
                    ).pack(side="left", padx=(6, 0))

        elif key == "format":
            opt = ctk.CTkFrame(parent, fg_color="transparent")
            opt.pack(fill="x", padx=22, pady=(2, 12))
            ctk.CTkLabel(opt, text="Target format", font=ui_font(12, True), text_color=TEXT).pack(
                anchor="w", pady=(0, 5)
            )
            row = ctk.CTkFrame(opt, fg_color="transparent")
            row.pack(fill="x")
            self.entry = ctk.CTkOptionMenu(
                row,
                values=FORMATS,
                width=180,
                height=38,
                corner_radius=10,
                fg_color=ACCENT,
                button_color=HOVER,
                button_hover_color=HOVER,
                font=ui_font(13, True),
            )
            self.entry.set("docx")
            self.entry.pack(side="left")
            ctk.CTkLabel(
                row,
                text="PDF → docx/txt/jpg/avif · Images → png/webp/avif/ico/jfif/pdf · Docs/EML/MD → pdf/html",
                font=ui_font(11),
                text_color=MUTED,
            ).pack(side="left", padx=(14, 0))

    def _build_folder_bar(self, parent):
        ctk.CTkFrame(parent, height=1, fg_color=LINE).pack(fill="x", padx=16, pady=(2, 0))
        bar = ctk.CTkFrame(parent, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=8)

        info = ctk.CTkFrame(bar, fg_color="transparent")
        info.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(info, text="Save location", font=ui_font(11, True), text_color=MUTED).pack(
            anchor="w"
        )
        ctk.CTkLabel(
            info,
            textvariable=self.out_dir_var,
            font=ui_font(12),
            text_color=TEXT,
            anchor="w",
            wraplength=420,
        ).pack(anchor="w")

        self.secondary_button(
            bar, "Use original", lambda: self.set_folder(False), width=108, height=34
        ).pack(side="right", padx=(6, 0))
        self.secondary_button(
            bar, "Change folder", lambda: self.set_folder(True), width=118, height=34
        ).pack(side="right")

    def set_folder(self, pick):
        chosen = filedialog.askdirectory() if pick else ""
        if pick and not chosen:
            return
        self.out_dir = Path(chosen) if chosen else None
        self.out_dir_var.set(self._folder_label())
        save_config({"folder": chosen})
        self.status.configure(text=f"Save location updated: {self._folder_label()}")

    # -----------------------------------------------------------------------
    # File selection & drag-and-drop
    # -----------------------------------------------------------------------
    def allowed(self, key):
        if key == "photos":
            return IMAGES
        if key == "format":
            return CONVERTIBLE | {".pdf"}
        return CONVERTIBLE if key == "convert" else {".pdf"}

    def choose(self, append=False):
        if self.busy:
            self.status.configure(text="Please wait for the current task to finish.")
            return
        key = self.tool
        if not key:
            return
        types = [("Supported files", " ".join(f"*{e}" for e in sorted(self.allowed(key))))]
        if key in ("convert", "format", "photos", "merge"):
            files = filedialog.askopenfilenames(filetypes=types)
        else:
            one = filedialog.askopenfilename(filetypes=types)
            files = [one] if one else []
        if files:
            self.use_files([Path(f) for f in files], append=append)

    def on_drop(self, event):
        if self.busy:
            self.status.configure(text="Please wait for the current task to finish.")
            return
        try:
            raw = self.tk.splitlist(event.data)
        except Exception:
            return
        files = [Path(f) for f in raw if Path(f).is_file()]
        if not self.tool:
            self.status.configure(text="Open a tool first, then drop your files.")
            return
        good = [f for f in files if f.suffix.lower() in self.allowed(self.tool)]
        if not good:
            self.status.configure(text="These files are not supported by the current tool.")
            return
        self.use_files(good, append=(self.tool in ("merge", "photos")))

    def use_files(self, paths, append=False):
        if self.busy:
            return
        if self.tool in ("remove", "extract", "rotate"):
            self.src = paths[0]
            self.first = 0
            if self.entry is not None:
                self.entry.delete(0, "end")
            self.draw_preview()
        elif self.tool in ("merge", "photos"):
            if append and self.order:
                existing = {os.path.normcase(os.path.abspath(str(p))) for p in self.order}
                for p in paths:
                    key_p = os.path.normcase(os.path.abspath(str(p)))
                    if key_p not in existing:
                        self.order.append(p)
                        existing.add(key_p)
            else:
                self.order = list(paths)
            self.draw_order()
        else:
            self.run(sorted(paths, key=natural_sort_key))

    # -----------------------------------------------------------------------
    # Queue view for Merge PDFs & Photos to one PDF
    # -----------------------------------------------------------------------
    def _save_ui_session(self):
        if not self.tool:
            return
        if self.tool in ("merge", "photos"):
            if self.order:
                save_session({
                    "kind": "queue",
                    "tool": self.tool,
                    "files": [str(p) for p in self.order],
                    "folder": str(self.out_dir) if self.out_dir else "",
                    "value": "",
                })
            else:
                clear_session()
        elif self.tool in ("remove", "extract", "rotate") and self.src:
            save_session({
                "kind": "queue",
                "tool": self.tool,
                "files": [str(self.src)],
                "folder": str(self.out_dir) if self.out_dir else "",
                "value": self.entry.get() if self.entry is not None else "",
                "first": self.first,
            })

    def _file_meta_cached(self, path, is_pdf):
        try:
            st = path.stat()
            sig = (str(path), st.st_mtime_ns, st.st_size, is_pdf)
        except OSError:
            return "File unavailable"
        if sig in self._meta_cache:
            return self._meta_cache[sig]
        parts = [format_size(st.st_size)]
        if is_pdf:
            cnt = pdf_page_count(path)
            parts.append(f"{cnt} page{'s' if cnt != 1 else ''}" if cnt is not None else "Encrypted / unreadable")
        else:
            dims = image_dims(path)
            if dims:
                parts.append(f"{dims[0]} × {dims[1]} px")
        txt = "  ·  ".join(parts)
        if len(self._meta_cache) > 500:
            self._meta_cache.clear()
        self._meta_cache[sig] = txt
        return txt

    def draw_order(self):
        self._order_gen += 1
        gen = self._order_gen
        for w in self.preview.winfo_children():
            w.destroy()
        self._save_ui_session()
        if not self.order:
            return

        hdr = ctk.CTkFrame(self.preview, fg_color="transparent")
        hdr.pack(fill="x", pady=(10, 8))

        noun = "PDF" if self.tool == "merge" else "photo"
        plural = "" if len(self.order) == 1 else "s"
        ctk.CTkLabel(
            hdr,
            text=f"{len(self.order)} {noun}{plural} ready",
            font=ui_font(15, True),
            text_color=TEXT,
        ).pack(side="left")

        self.secondary_button(
            hdr, "Clear all", self._clear_order, width=84, height=32, text_color=DANGER
        ).pack(side="right", padx=(6, 0))
        self.secondary_button(
            hdr, "Sort A–Z", self._sort_order, width=84, height=32
        ).pack(side="right", padx=(6, 0))
        self.secondary_button(
            hdr, "+ Add more", lambda: self.choose(append=True), width=102, height=32
        ).pack(side="right")

        is_pdf = self.tool == "merge"
        meta_labels = []
        for i, path in enumerate(self.order):
            row = ctk.CTkFrame(
                self.preview,
                fg_color=CARD,
                corner_radius=12,
                border_width=1,
                border_color=LINE,
            )
            row.pack(fill="x", pady=4)

            num = ctk.CTkLabel(
                row,
                text=str(i + 1),
                width=28,
                height=28,
                corner_radius=14,
                fg_color=SOFT,
                text_color=ACCENT,
                font=ui_font(12, True),
            )
            num.pack(side="left", padx=(12, 10), pady=10)

            info = ctk.CTkFrame(row, fg_color="transparent")
            info.pack(side="left", fill="x", expand=True, pady=8)
            ctk.CTkLabel(
                info, text=path.name, text_color=TEXT, font=ui_font(13, True), anchor="w"
            ).pack(fill="x")

            meta_lbl = ctk.CTkLabel(
                info, text="Loading info…", text_color=MUTED, font=ui_font(11), anchor="w"
            )
            meta_lbl.pack(fill="x")
            meta_labels.append((path, meta_lbl))

            # Compact reorder / remove controls
            self.secondary_button(
                row,
                "✕",
                lambda idx=i: self.move(idx, 0),
                width=34,
                height=32,
                text_color=DANGER,
            ).pack(side="right", padx=(4, 12))
            self.secondary_button(
                row,
                "↓",
                lambda idx=i: self.move(idx, 1),
                width=34,
                height=32,
                state="normal" if i < len(self.order) - 1 else "disabled",
            ).pack(side="right", padx=3)
            self.secondary_button(
                row,
                "↑",
                lambda idx=i: self.move(idx, -1),
                width=34,
                height=32,
                state="normal" if i > 0 else "disabled",
            ).pack(side="right", padx=3)

        action_lbl = (
            f"Merge {len(self.order)} PDFs"
            if self.tool == "merge"
            else f"Create PDF from {len(self.order)} photo{plural}"
        )
        self.button(
            self.preview, action_lbl, self.run_order, width=250, height=42
        ).pack(pady=(16, 4))

        # Load file metadata asynchronously so large queues render with zero lag.
        def load_meta():
            for p, lbl in meta_labels:
                if gen != self._order_gen or self._closing:
                    break
                txt = self._file_meta_cached(p, is_pdf)

                def _apply(w=lbl, t=txt):
                    if gen == self._order_gen and w.winfo_exists():
                        w.configure(text=t)

                self._enqueue_ui(_apply)

        threading.Thread(target=load_meta, daemon=True).start()

    def _clear_order(self):
        self.order = []
        self.draw_order()

    def _sort_order(self):
        self.order.sort(key=natural_sort_key)
        self.draw_order()

    def move(self, i, step):
        if step == 0:
            if 0 <= i < len(self.order):
                del self.order[i]
        elif 0 <= i + step < len(self.order):
            self.order[i], self.order[i + step] = self.order[i + step], self.order[i]
        self.draw_order()

    def run_order(self):
        if self.busy:
            return
        if self.tool == "merge" and len(self.order) < 2:
            messagebox.showinfo("Merge PDFs", "Please add at least two PDF files to merge.")
            return
        if not self.order:
            messagebox.showinfo(TOOLS[self.tool][0], "Please add at least one file.")
            return
        self.run(list(self.order))

    # -----------------------------------------------------------------------
    # Visual thumbnail preview grid (async rendering, click card to toggle)
    # -----------------------------------------------------------------------
    def draw_preview(self):
        for w in self.preview.winfo_children():
            w.destroy()
        self.checks = {}
        self.page_cards = {}
        self._preview_gen += 1
        gen = self._preview_gen

        try:
            with open(self.src, "rb") as fh:
                reader = PdfReader(fh)
                if reader.is_encrypted and not reader.decrypt(""):
                    raise ValueError(f"{self.src.name}: password needed or incorrect.")
                total = len(reader.pages)
        except Exception as e:
            messagebox.showerror("Preview", str(e))
            return

        if total == 0:
            messagebox.showerror("Preview", "This PDF has no pages.")
            return

        self.total = total
        end_idx = min(self.first + 12, total)
        shown_count = end_idx - self.first

        # Header row
        hdr = ctk.CTkFrame(self.preview, fg_color="transparent")
        hdr.pack(fill="x", pady=(10, 8))

        left = ctk.CTkFrame(hdr, fg_color="transparent")
        left.pack(side="left")
        ctk.CTkLabel(
            left,
            text=f"{self.src.name}",
            font=ui_font(14, True),
            text_color=TEXT,
        ).pack(anchor="w")
        ctk.CTkLabel(
            left,
            text=f"Showing pages {self.first + 1}–{end_idx} of {total} · Click any page to toggle",
            font=ui_font(11),
            text_color=MUTED,
        ).pack(anchor="w")

        self.sel_pill = ctk.CTkLabel(
            hdr,
            text="0 selected",
            corner_radius=12,
            fg_color=SOFT,
            text_color=ACCENT,
            font=ui_font(11, True),
            padx=12,
            pady=4,
        )
        self.sel_pill.pack(side="right", padx=(6, 0))

        self.secondary_button(hdr, "Invert", self._invert_pages, width=68, height=30).pack(
            side="right", padx=3
        )
        self.secondary_button(hdr, "Clear", self._clear_pages, width=62, height=30).pack(
            side="right", padx=3
        )
        self.secondary_button(hdr, "All", self._select_all_pages, width=52, height=30).pack(
            side="right", padx=3
        )

        # 4-column thumbnail grid
        grid = ctk.CTkFrame(self.preview, fg_color="transparent")
        grid.pack(fill="x", pady=4)
        grid.grid_columnconfigure((0, 1, 2, 3), weight=1, uniform="thumbcol")

        img_labels = {}
        for n in range(shown_count):
            page_num = self.first + n + 1
            cell = ctk.CTkFrame(
                grid,
                fg_color=CARD,
                corner_radius=12,
                border_width=2,
                border_color=LINE,
                cursor="hand2",
            )
            cell.grid(row=n // 4, column=n % 4, padx=6, pady=6, sticky="nsew")

            ph = ctk.CTkLabel(
                cell,
                text="Loading..." if pdfium else f"Page {page_num}",
                width=114,
                height=140,
                fg_color=CARD_ALT,
                corner_radius=8,
                text_color=MUTED,
                font=ui_font(11),
            )
            ph.pack(padx=10, pady=(8, 4))
            img_labels[page_num] = ph

            box = ctk.CTkCheckBox(
                cell,
                text=f"Page {page_num}",
                width=92,
                checkbox_width=18,
                checkbox_height=18,
                corner_radius=5,
                fg_color=ACCENT,
                hover_color=HOVER,
                text_color=TEXT,
                font=ui_font(12, True),
                command=lambda p=page_num: self.toggle(p),
            )
            box.pack(pady=(0, 8))
            self.checks[page_num] = box
            self.page_cards[page_num] = cell

            # Clicking the thumbnail image also toggles the checkbox
            ph.bind("<Button-1>", lambda _e, p=page_num: self.toggle(p))
            cell.bind("<Button-1>", lambda _e, p=page_num: self.toggle(p))

        # Pagination + action bar
        footer = ctk.CTkFrame(self.preview, fg_color="transparent")
        footer.pack(fill="x", pady=(10, 4))

        if total > 12:
            nav = ctk.CTkFrame(footer, fg_color="transparent")
            nav.pack(pady=(0, 10))
            self.secondary_button(
                nav,
                "← Previous",
                lambda: self.turn(-12),
                width=110,
                state="normal" if self.first > 0 else "disabled",
            ).pack(side="left", padx=6)
            ctk.CTkLabel(
                nav,
                text=f"Page {self.first // 12 + 1} of {(total - 1) // 12 + 1}",
                font=ui_font(12),
                text_color=MUTED,
            ).pack(side="left", padx=10)
            self.secondary_button(
                nav,
                "Next →",
                lambda: self.turn(12),
                width=110,
                state="normal" if self.first + 12 < total else "disabled",
            ).pack(side="left", padx=6)

        self.action_btn = self.button(
            footer,
            TOOLS[self.tool][0],
            lambda: self.run([self.src]),
            width=240,
            height=42,
        )
        self.action_btn.pack(pady=4)

        self.sync_checks()

        # Render thumbnails asynchronously so large PDFs never freeze the UI
        if pdfium:
            src_path = self.src
            start_idx = self.first

            def render_worker():
                def _show_fallback(msg="Preview unavailable"):
                    def _fb():
                        if gen != self._preview_gen or not self.winfo_exists():
                            return
                        for lbl in img_labels.values():
                            if lbl.winfo_exists() and lbl.cget("text") == "Loading...":
                                lbl.configure(text=msg)
                    self._enqueue_ui(_fb)

                if not PDF_LOCK.acquire(timeout=10):
                    _show_fallback("Busy — try again")
                    return
                doc = None
                try:
                    doc = open_doc(src_path)
                    for offset in range(shown_count):
                        if gen != self._preview_gen:
                            break
                        idx = start_idx + offset
                        pil_img = render_page(doc, idx, 0.28)
                        ratio = min(114 / pil_img.width, 140 / pil_img.height)
                        sz = (max(1, int(pil_img.width * ratio)), max(1, int(pil_img.height * ratio)))
                        page_num = idx + 1

                        def _apply(p=page_num, im=pil_img, size=sz):
                            if gen != self._preview_gen or not self.winfo_exists():
                                return
                            lbl = img_labels.get(p)
                            if lbl and lbl.winfo_exists():
                                lbl.configure(
                                    text="",
                                    image=ctk.CTkImage(im, size=size),
                                    fg_color="transparent",
                                )

                        self._enqueue_ui(_apply)
                except Exception:
                    _show_fallback()
                finally:
                    if doc is not None:
                        try:
                            doc.close()
                        except Exception:
                            pass
                    PDF_LOCK.release()

            threading.Thread(target=render_worker, daemon=True).start()

    def turn(self, step):
        self.first = max(0, min(self.first + step, max(0, self.total - 1)))
        self.draw_preview()

    def selected(self):
        if not self.total or self.entry is None:
            return set()
        try:
            return parse_pages(self.entry.get(), self.total)
        except ValueError:
            return set()

    def _set_pages(self, pages):
        if self.entry is None:
            return
        self.entry.delete(0, "end")
        if pages:
            self.entry.insert(0, format_ranges(pages))
        self.sync_checks()

    def _select_all_pages(self):
        if self.total:
            self._set_pages(set(range(1, self.total + 1)))

    def _clear_pages(self):
        self._set_pages(set())

    def _invert_pages(self):
        if self.total:
            self._set_pages(set(range(1, self.total + 1)) - self.selected())

    def toggle(self, page):
        if self.entry is None:
            return
        if self.entry.get().strip() and not self.selected():
            self.entry.delete(0, "end")
        pages = self.selected() ^ {page}
        self._set_pages(pages)

    def sync_checks(self):
        if not self.checks:
            return
        pages = self.selected()
        for n, box in self.checks.items():
            if n in pages:
                box.select()
                self.page_cards[n].configure(border_color=ACCENT, fg_color=SOFT)
            else:
                box.deselect()
                self.page_cards[n].configure(border_color=LINE, fg_color=CARD)
        if hasattr(self, "sel_pill") and self.sel_pill.winfo_exists():
            self.sel_pill.configure(text=f"{len(pages)} selected")
        if hasattr(self, "action_btn") and self.action_btn.winfo_exists() and self.tool:
            base = TOOLS[self.tool][0]
            if pages:
                verb = base.split()[0]
                self.action_btn.configure(
                    text=f"{verb} {len(pages)} page{'s' if len(pages) != 1 else ''}"
                )
            else:
                self.action_btn.configure(text=base)
        self._save_ui_session()

    # -----------------------------------------------------------------------
    # Background job execution & result banner
    # -----------------------------------------------------------------------
    def run(self, paths):
        if self.busy:
            return
        key = self.tool
        if not key:
            return
        folder = self.out_dir
        value = self.entry.get() if self.entry is not None else ""

        self.busy = True
        self.banner.grid_remove()
        if self._recovery_bar is not None:
            try:
                self._recovery_bar.destroy()
            except Exception:
                pass
            self._recovery_bar = None
        self.status.configure(text=f"Working on {TOOLS[key][0]}… please wait.")
        self.bar.configure(mode="indeterminate")
        self.bar.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.bar.start()
        self._progress_indeterminate = True

        # Save initial crash-recovery checkpoint (never saves passwords).
        path_strs = [str(p) for p in paths]
        if key in ("convert", "format"):
            save_session({
                "kind": "batch",
                "tool": key,
                "files": path_strs,
                "folder": str(folder) if folder else "",
                "value": value,
            })

        def on_file_done(remaining):
            if key in ("convert", "format"):
                if remaining:
                    save_session({
                        "kind": "batch",
                        "tool": key,
                        "files": remaining,
                        "folder": str(folder) if folder else "",
                        "value": value,
                    })
                else:
                    clear_session()

        def progress(done, total):
            if total <= 0:
                return

            def _update():
                if not self.busy or not self.winfo_exists():
                    return
                if self._progress_indeterminate:
                    self.bar.stop()
                    self.bar.configure(mode="determinate")
                    self._progress_indeterminate = False
                self.bar.set(min(1.0, max(0.0, done / total)))

            self._enqueue_ui(_update)

        def work():
            missing = []
            try:
                done, failed, meta = pdf_task(
                    key, paths, value, folder, progress, missing=missing, on_file_done=on_file_done
                )
            except MissingEngineError as e:
                missing.append(e.engine_key)
                done, failed, meta = [], [str(e)], None
            except Exception as e:
                log_crash(type(e), e, e.__traceback__, context=f"task:{key}")
                done, failed, meta = [], [str(e)], None
            self._enqueue_ui(lambda d=done, f=failed, m=meta, ms=missing: self.finish(d, f, m, ms))

        threading.Thread(target=work, daemon=True).start()

    def finish(self, done, failed, meta=None, missing=None):
        self.busy = False
        try:
            if self._progress_indeterminate:
                self.bar.stop()
                self._progress_indeterminate = False
            self.bar.grid_remove()
        except Exception:
            pass
        # Clear recovery checkpoint once the active run completes cleanly.
        if not missing:
            clear_session()

        if done:
            save_recent(done)
            self._last_saved = done
            self.status.configure(
                text=f"Done · {len(done)} file(s) saved"
                + (f", {len(failed)} failed." if failed else ".")
            )
            self.show_banner(done, meta)
        else:
            self.status.configure(text=f"No files saved · {len(failed)} issue(s).")

        if missing:
            self.show_missing_engine_dialog(missing[0])
            return

        if failed:
            shown = "\n".join(f"• {msg}" for msg in failed[:8])
            if len(failed) > 8:
                shown += f"\n...and {len(failed) - 8} more."
            messagebox.showwarning(APP_NAME, f"Could not complete:\n\n{shown}")

    def _update_sidebar_lo(self):
        if not hasattr(self, "lo_dot"):
            return
        if SOFFICE:
            self.lo_dot.configure(text_color=SUCCESS)
            self.lo_lbl.configure(text="LibreOffice Ready", text_color=TEXT)
        else:
            self.lo_dot.configure(text_color=WARN)
            self.lo_lbl.configure(text="LibreOffice Missing · Fix", text_color=WARN)
            for w in (self._lo_row, self.lo_dot, self.lo_lbl):
                w.configure(cursor="hand2")
                w.bind("<Button-1>", lambda _e: self.show_settings())

    def start_engine_install(self, engine_key, on_finish=None):
        info = ENGINE_INFO.get(engine_key)
        if not info:
            return
        cmd = install_engine_cmd(engine_key)
        if not cmd:
            webbrowser.open(info["url"])
            self.status.configure(text=f"Opened official download page for {info['name']}.")
            return
        if getattr(self, "_installing_engine", None):
            self.status.configure(text="Another engine install is already running. Please wait…")
            return
        self._installing_engine = engine_key
        self.status.configure(text=f"Installing {info['name']} from official source… please wait.")
        self.bar.configure(mode="indeterminate")
        self.bar.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.bar.start()
        self._progress_indeterminate = True

        def worker():
            ok = False
            err = ""
            try:
                r = subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    timeout=600,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                ok = r.returncode == 0
                if not ok:
                    err = (r.stderr or r.stdout or "Installer returned an error.").strip()
            except Exception as e:
                err = str(e)
            refresh_engines()

            def done_ui():
                self._installing_engine = None
                if self._progress_indeterminate:
                    self.bar.stop()
                    self._progress_indeterminate = False
                self.bar.grid_remove()
                self._update_sidebar_lo()
                ready = engine_ready(engine_key, self.dnd_active)
                if ok or ready:
                    self.status.configure(text=f"{info['name']} installed successfully!")
                    messagebox.showinfo(
                        APP_NAME,
                        f"{info['name']} is now installed"
                        + (" and ready to use!" if ready else ". Restart PDF Studio if it still shows missing."),
                    )
                else:
                    self.status.configure(text=f"Could not install {info['name']}. Opening official site helps.")
                    if messagebox.askyesno(
                        APP_NAME,
                        f"Automatic install of {info['name']} did not finish:\n\n{err[:300]}\n\nOpen the official website to download it manually?",
                    ):
                        webbrowser.open(info["url"])
                if on_finish:
                    on_finish()
                elif self.tool is None and self._current_nav == "Settings":
                    self.show_settings()

            self._enqueue_ui(done_ui)

        threading.Thread(target=worker, daemon=True).start()

    def show_missing_engine_dialog(self, engine_key):
        info = ENGINE_INFO.get(engine_key)
        if not info:
            return
        dlg = ctk.CTkToplevel(self)
        dlg.title(f"{info['name']} required")
        dlg.geometry("480x270")
        dlg.resizable(False, False)
        dlg.configure(fg_color=BG)
        dlg.transient(self)
        dlg.grab_set()

        card = ctk.CTkFrame(dlg, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        card.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            card,
            text="Free & Open Source",
            corner_radius=10,
            fg_color=SUCCESS_SOFT,
            text_color=SUCCESS,
            font=ui_font(10, True),
            padx=10,
            pady=2,
        ).pack(anchor="w", padx=20, pady=(18, 6))

        ctk.CTkLabel(
            card,
            text=f"{info['name']} is not installed",
            font=ui_font(16, True),
            text_color=TEXT,
            anchor="w",
        ).pack(anchor="w", padx=20, pady=(0, 4))

        ctk.CTkLabel(
            card,
            text=info["desc"] + ".\n\nInstall it from its official source to unlock this feature.",
            font=ui_font(12),
            text_color=MUTED,
            justify="left",
            wraplength=390,
        ).pack(anchor="w", padx=20, pady=(4, 14))

        btns = ctk.CTkFrame(card, fg_color="transparent")
        btns.pack(fill="x", padx=20, pady=(4, 16))

        if can_auto_install(engine_key):
            self.button(
                btns,
                "Install now",
                lambda: (dlg.destroy(), self.start_engine_install(engine_key)),
                width=124,
                height=36,
            ).pack(side="left", padx=(0, 8))

        self.secondary_button(
            btns,
            "Visit official site",
            lambda: webbrowser.open(info["url"]),
            width=136,
            height=36,
        ).pack(side="left", padx=(0, 8))

        self.secondary_button(btns, "Close", dlg.destroy, width=78, height=36).pack(side="right")

        ctk.CTkLabel(
            card,
            text=f"License: {info['license']}  ·  Official source only",
            font=ui_font(10),
            text_color=MUTED,
        ).pack(anchor="w", padx=20, pady=(0, 12))

    def show_banner(self, done, meta=None):
        for w in self.banner.winfo_children():
            w.destroy()

        if len(done) == 1:
            msg = f"✓  Saved {done[0].name}"
            if meta and len(meta) == 2:
                orig_sz, new_sz = meta
                pct = int(round((1 - new_sz / max(orig_sz, 1)) * 100))
                msg += f"  ({format_size(orig_sz)} → {format_size(new_sz)}, -{pct}%)"
        else:
            dest_label = done[0].parent.name or str(done[0].parent)
            msg = f"✓  Saved {len(done)} files to {dest_label}"

        ctk.CTkLabel(
            self.banner,
            text=msg,
            text_color=SUCCESS,
            font=ui_font(13, True),
            anchor="w",
        ).pack(side="left", padx=16, pady=11, fill="x", expand=True)

        self.secondary_button(
            self.banner, "✕", self.banner.grid_remove, width=34, height=32
        ).pack(side="right", padx=(4, 12))
        self.secondary_button(
            self.banner,
            "Open folder",
            lambda: self.open_path(done[0].parent),
            width=102,
            height=32,
        ).pack(side="right", padx=4)
        if len(done) == 1:
            self.button(
                self.banner,
                "Open file",
                lambda: self.open_path(done[0]),
                width=92,
                height=32,
                fg_color=SUCCESS,
                hover_color="#047857",
            ).pack(side="right", padx=4)

        self.banner.grid(row=1, column=2, sticky="ew", padx=28, pady=(4, 4))

    def open_path(self, target):
        p = Path(target)
        if not p.exists():
            messagebox.showwarning(APP_NAME, f"File or folder no longer exists:\n{p}")
            return
        try:
            if os.name == "nt":
                os.startfile(str(p))
            else:
                opener = "open" if os.uname().sysname == "Darwin" else "xdg-open"
                subprocess.Popen([opener, str(p)])
        except OSError as e:
            messagebox.showerror(APP_NAME, f"Could not open:\n{e}")

    # -----------------------------------------------------------------------
    # RECENT FILES VIEW
    # -----------------------------------------------------------------------
    def show_recent(self):
        self.clear("Recent files")
        files = [Path(p) for p in load_recent()]

        hdr = ctk.CTkFrame(self.page, fg_color="transparent")
        hdr.pack(fill="x", padx=6, pady=(0, 14))
        left = ctk.CTkFrame(hdr, fg_color="transparent")
        left.pack(side="left")
        ctk.CTkLabel(left, text="Recent files", font=ui_font(24, True), text_color=TEXT).pack(
            anchor="w"
        )
        ctk.CTkLabel(
            left,
            text=f"{len(files)} file{'s' if len(files) != 1 else ''} created with {APP_NAME}",
            font=ui_font(12),
            text_color=MUTED,
        ).pack(anchor="w")

        if files:
            def _clear():
                if messagebox.askyesno("Clear history", "Clear the recent files list? (Your files will not be deleted.)"):
                    clear_recent()
                    self.show_recent()

            self.secondary_button(hdr, "Clear history", _clear, width=112, height=34, text_color=DANGER).pack(
                side="right", pady=4
            )

        if not files:
            empty = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
            empty.pack(fill="x", padx=6, pady=12)
            ctk.CTkLabel(
                empty, text="No recent files yet", font=ui_font(15, True), text_color=TEXT
            ).pack(pady=(28, 4))
            ctk.CTkLabel(
                empty,
                text="Files you convert, merge, or compress will appear here for quick access.",
                font=ui_font(12),
                text_color=MUTED,
            ).pack(pady=(0, 16))
            self.button(empty, "Browse tools", self.show_home, width=150).pack(pady=(0, 28))
            return

        for p in files:
            card = ctk.CTkFrame(
                self.page, fg_color=CARD, corner_radius=12, border_width=1, border_color=LINE
            )
            card.pack(fill="x", padx=6, pady=4)

            ctk.CTkLabel(card, text="", image=self._ext_icon(p.suffix)).pack(
                side="left", padx=(14, 12), pady=10
            )
            info = ctk.CTkFrame(card, fg_color="transparent")
            info.pack(side="left", fill="x", expand=True, pady=10)
            ctk.CTkLabel(
                info, text=p.name, font=ui_font(13, True), text_color=TEXT, anchor="w"
            ).pack(fill="x")

            meta_bits = []
            try:
                st = p.stat()
                meta_bits.append(format_size(st.st_size))
                dt = datetime.datetime.fromtimestamp(st.st_mtime).strftime("%b %d, %H:%M")
                meta_bits.append(dt)
            except OSError:
                pass
            meta_bits.append(str(p.parent))
            ctk.CTkLabel(
                info, text="  ·  ".join(meta_bits), font=ui_font(11), text_color=MUTED, anchor="w"
            ).pack(fill="x")

            self.secondary_button(
                card, "Folder", lambda d=p.parent: self.open_path(d), width=76, height=32
            ).pack(side="right", padx=(4, 12))
            self.button(
                card, "Open", lambda f=p: self.open_path(f), width=74, height=32
            ).pack(side="right", padx=4)

    # -----------------------------------------------------------------------
    # FEEDBACK VIEW
    # -----------------------------------------------------------------------
    def show_feedback(self):
        self.clear("Feedback")

        ctk.CTkLabel(self.page, text="Feedback", font=ui_font(24, True), text_color=TEXT).pack(
            anchor="w", padx=6
        )
        ctk.CTkLabel(
            self.page,
            text="Found a bug or have an idea? Share your thoughts below.",
            font=ui_font(12),
            text_color=MUTED,
        ).pack(anchor="w", padx=6, pady=(2, 14))

        card = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        card.pack(fill="x", padx=6, pady=(0, 12))

        ctk.CTkLabel(card, text="Your message", font=ui_font(13, True), text_color=TEXT).pack(
            anchor="w", padx=20, pady=(18, 6)
        )
        box = ctk.CTkTextbox(
            card,
            height=170,
            corner_radius=10,
            border_width=1,
            border_color=LINE_STRONG,
            fg_color=CARD_ALT,
            text_color=TEXT,
            font=ui_font(13),
            wrap="word",
        )
        box.pack(fill="x", padx=20)

        bottom = ctk.CTkFrame(card, fg_color="transparent")
        bottom.pack(fill="x", padx=20, pady=(12, 18))

        count_lbl = ctk.CTkLabel(bottom, text="0 characters", font=ui_font(11), text_color=MUTED)
        count_lbl.pack(side="left")

        def update_count(_=None):
            n = len(box.get("1.0", "end").strip())
            count_lbl.configure(text=f"{n} character{'s' if n != 1 else ''}")

        for ev in ("<KeyRelease>", "<<Paste>>", "<<Cut>>"):
            box.bind(ev, lambda _e: self.after(10, update_count))

        def send():
            text = box.get("1.0", "end").strip()
            if not text:
                messagebox.showinfo("Feedback", "Please write your message first.")
                return
            stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            try:
                with open(FEEDBACK_FILE, "a", encoding="utf-8") as f:
                    f.write(f"[{stamp}]\n{text}\n---\n")
            except OSError as e:
                messagebox.showerror("Feedback", f"Could not save feedback: {e}")
                return
            note = f"Saved locally to:\n{FEEDBACK_FILE}"
            if MY_EMAIL:
                body_text = text[:1400]
                opened = webbrowser.open(
                    f"mailto:{MY_EMAIL}?subject={quote('PDF Studio feedback')}&body={quote(body_text)}"
                )
                if opened:
                    note = "Draft opened in your email app (also saved locally)."
            box.delete("1.0", "end")
            update_count()
            messagebox.showinfo("Thank you!", note)

        self.button(bottom, "Send feedback", send, width=150).pack(side="right")

        # Contact card
        contact = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        contact.pack(fill="x", padx=6, pady=4)
        row = ctk.CTkFrame(contact, fg_color="transparent")
        row.pack(fill="x", padx=20, pady=16)
        info = ctk.CTkFrame(row, fg_color="transparent")
        info.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(info, text="Developer email", font=ui_font(12, True), text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(info, text=MY_EMAIL or "Not configured", font=ui_font(12), text_color=MUTED).pack(anchor="w")

        def copy_email():
            self.clipboard_clear()
            self.clipboard_append(MY_EMAIL)
            self.status.configure(text=f"Copied {MY_EMAIL} to clipboard.")

        if MY_EMAIL:
            self.secondary_button(row, "Copy email", copy_email, width=106, height=34).pack(
                side="right", padx=(6, 0)
            )

    # -----------------------------------------------------------------------
    # SETTINGS VIEW
    # -----------------------------------------------------------------------
    def show_settings(self):
        self.clear("Settings")

        ctk.CTkLabel(self.page, text="Settings", font=ui_font(24, True), text_color=TEXT).pack(
            anchor="w", padx=6
        )
        ctk.CTkLabel(
            self.page,
            text="Customize appearance, default save location and inspect optional engines.",
            font=ui_font(12),
            text_color=MUTED,
        ).pack(anchor="w", padx=6, pady=(2, 14))

        # Appearance card
        app_card = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        app_card.pack(fill="x", padx=6, pady=(0, 12))
        app_row = ctk.CTkFrame(app_card, fg_color="transparent")
        app_row.pack(fill="x", padx=20, pady=18)

        lbl_box = ctk.CTkFrame(app_row, fg_color="transparent")
        lbl_box.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(lbl_box, text="Appearance", font=ui_font(14, True), text_color=TEXT).pack(anchor="w")
        ctk.CTkLabel(
            lbl_box, text="Choose light, dark, or match your system theme.", font=ui_font(12), text_color=MUTED
        ).pack(anchor="w")

        # Custom pill toggle for crisp contrast in both Light and Dark modes
        toggle_wrap = ctk.CTkFrame(
            app_row,
            fg_color=CARD_ALT,
            corner_radius=10,
            border_width=1,
            border_color=LINE,
        )
        toggle_wrap.pack(side="right")
        theme_btns = {}

        def change_theme(mode):
            self.appearance_mode = mode
            ctk.set_appearance_mode(mode)
            save_config({"appearance": mode})
            for m, b in theme_btns.items():
                on = m == mode
                b.configure(
                    fg_color=ACCENT if on else "transparent",
                    hover_color=HOVER if on else SOFT,
                    text_color="#FFFFFF" if on else TEXT,
                )
            self.status.configure(text=f"Theme changed to {mode}.")

        for m in ("System", "Light", "Dark"):
            on = m == self.appearance_mode
            b = ctk.CTkButton(
                toggle_wrap,
                text=m,
                width=74,
                height=30,
                corner_radius=8,
                fg_color=ACCENT if on else "transparent",
                hover_color=HOVER if on else SOFT,
                text_color="#FFFFFF" if on else TEXT,
                font=ui_font(12, True),
                command=lambda mode=m: change_theme(mode),
            )
            b.pack(side="left", padx=3, pady=3)
            theme_btns[m] = b

        # Default folder card
        folder_card = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        folder_card.pack(fill="x", padx=6, pady=(0, 12))
        ctk.CTkLabel(folder_card, text="Default output folder", font=ui_font(14, True), text_color=TEXT).pack(
            anchor="w", padx=20, pady=(18, 2)
        )
        ctk.CTkLabel(
            folder_card,
            textvariable=self.out_dir_var,
            font=ui_font(12),
            text_color=MUTED,
            wraplength=580,
            anchor="w",
        ).pack(anchor="w", padx=20, pady=(0, 12))
        f_btns = ctk.CTkFrame(folder_card, fg_color="transparent")
        f_btns.pack(anchor="w", padx=20, pady=(0, 18))
        self.button(f_btns, "Change folder", lambda: self.set_folder(True), width=136, height=34).pack(
            side="left", padx=(0, 8)
        )
        self.secondary_button(
            f_btns, "Use original folder", lambda: self.set_folder(False), width=150, height=34
        ).pack(side="left")

        # Engine / dependencies status card (free & open-source engines only)
        dep_card = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        dep_card.pack(fill="x", padx=6, pady=(0, 12))

        dep_hdr = ctk.CTkFrame(dep_card, fg_color="transparent")
        dep_hdr.pack(fill="x", padx=20, pady=(14, 8))
        ctk.CTkLabel(
            dep_hdr, text="Installed engines (Free & Open Source)", font=ui_font(14, True), text_color=TEXT
        ).pack(side="left")

        def recheck():
            refresh_engines()
            self._update_sidebar_lo()
            self.show_settings()
            self.status.configure(text="Engine status refreshed.")

        self.secondary_button(dep_hdr, "Re-check", recheck, width=90, height=30).pack(side="right")

        for eng_key, info in ENGINE_INFO.items():
            ok = engine_ready(eng_key, self.dnd_active)
            r = ctk.CTkFrame(dep_card, fg_color="transparent")
            r.pack(fill="x", padx=20, pady=4)
            txt = ctk.CTkFrame(r, fg_color="transparent")
            txt.pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(txt, text=info["name"], font=ui_font(12, True), text_color=TEXT).pack(anchor="w")
            ctk.CTkLabel(
                txt, text=f"{info['desc']} · {info['license']}", font=ui_font(11), text_color=MUTED
            ).pack(anchor="w")

            if ok:
                ctk.CTkLabel(
                    r,
                    text="Ready",
                    corner_radius=10,
                    fg_color=SUCCESS_SOFT,
                    text_color=SUCCESS,
                    font=ui_font(11, True),
                    padx=10,
                    pady=2,
                ).pack(side="right")
            else:
                self.secondary_button(
                    r,
                    "Visit site",
                    lambda u=info["url"]: webbrowser.open(u),
                    width=82,
                    height=28,
                ).pack(side="right", padx=(6, 0))
                if can_auto_install(eng_key):
                    self.button(
                        r,
                        "Install",
                        lambda k=eng_key: self.start_engine_install(k, on_finish=self.show_settings),
                        width=70,
                        height=28,
                        font=ui_font(11, True),
                    ).pack(side="right", padx=(6, 0))
                ctk.CTkLabel(
                    r,
                    text="Not installed",
                    corner_radius=10,
                    fg_color=WARN_SOFT,
                    text_color=WARN,
                    font=ui_font(11, True),
                    padx=10,
                    pady=2,
                ).pack(side="right")
        ctk.CTkFrame(dep_card, height=12, fg_color="transparent").pack()

        # About card
        about = ctk.CTkFrame(self.page, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        about.pack(fill="x", padx=6, pady=(0, 14))
        ctk.CTkLabel(about, text=f"{APP_NAME} v{APP_VERSION}", font=ui_font(14, True), text_color=TEXT).pack(
            anchor="w", padx=20, pady=(16, 2)
        )
        ctk.CTkLabel(
            about,
            text=f"Built by {MY_NAME}. Every file stays 100% on your computer — nothing is ever uploaded.",
            font=ui_font(12),
            text_color=MUTED,
        ).pack(anchor="w", padx=20, pady=(0, 16))


if __name__ == "__main__":
    def _global_excepthook(exc_type, exc_val, exc_tb):
        log_crash(exc_type, exc_val, exc_tb, context="uncaught main")

    def _thread_excepthook(args):
        log_crash(args.exc_type, args.exc_value, args.exc_traceback, context=f"thread:{args.thread.name}")

    sys.excepthook = _global_excepthook
    threading.excepthook = _thread_excepthook
    App().mainloop()
