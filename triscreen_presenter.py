#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TriScreen Deck Presenter Pro
----------------------------
Live-event 3-monitor PDF & PowerPoint (PPT/PPTX/PPTM/PPSX) presenter console.

  - Screen 1: Control Console, Multi-Folder Queue (Playlist), Preview & Next Cue
  - Screen 2: Program Output (Frameless Fullscreen for Projector / LED Wall)
  - Screen 3: Speaker View (Confidence Monitor: Current, Next, Notes, Clock/Timer)

Architecture Notes (Production Reliability):
  * PyMuPDF (`import pymupdf`) is NOT thread-safe, so every document handle and
    page render executes strictly on the main GUI thread with a bounded LRU cache.
  * PowerPoint conversion runs in an isolated QThread worker:
      - Windows: win32com.client.DispatchEx("PowerPoint.Application") with
        pythoncom.CoInitialize()/CoUninitialize() so the operator's own open
        PowerPoint windows are never touched or closed.
      - Fallback (macOS / Linux / Windows without Office): LibreOffice headless
        (`soffice --headless --convert-to pdf`) + `python-pptx` notes extraction.
  * Converted PDFs and extracted notes are cached on disk using a SHA-256 key
    from (resolved_path, file_size, mtime_ns), written atomically.
  * Multi-monitor placement uses explicit frameless screen geometry anchored
    via QWindow.setScreen() to avoid Qt6/Windows DPI snap-to-primary quirks.
"""

from __future__ import annotations

import collections
import ctypes
import hashlib
import json
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

# --- PDF Engine (PyMuPDF >= 1.24 recommended import, fallback to legacy fitz) ---
try:
    import pymupdf  # type: ignore
except ImportError:  # pragma: no cover
    import fitz as pymupdf  # type: ignore

# --- Optional PowerPoint XML Notes Reader (cross-platform) ---
try:
    from pptx import Presentation as PptxPresentation  # type: ignore
except ImportError:
    PptxPresentation = None

# --- Optional Windows PowerPoint COM Automation ---
HAS_WIN32COM = False
if sys.platform == "win32":
    try:
        import pythoncom  # type: ignore
        import pywintypes  # type: ignore  # noqa: F401
        import win32com.client  # type: ignore

        HAS_WIN32COM = True
    except ImportError:
        HAS_WIN32COM = False

# --- Qt6 UI ---
from PyQt6.QtCore import (
    QEvent,
    QObject,
    QRect,
    QRectF,
    QSize,
    Qt,
    QThread,
    QTimer,
    pyqtSignal,
)
from PyQt6.QtGui import (
    QColor,
    QFont,
    QGuiApplication,
    QIcon,
    QImage,
    QKeyEvent,
    QPainter,
    QPen,
    QPixmap,
    QScreen,
)
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QAbstractSpinBox,
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListView,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QSlider,
    QSpinBox,
    QSplitter,
    QStatusBar,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

APP_NAME = "TriScreen Deck Presenter Pro"
APP_VERSION = "1.0.0"
APP_ID = "RatkieTools.TriScreenDeckPresenter.1"

PDF_EXTS = {".pdf"}
PPT_EXTS = {".ppt", ".pptx", ".pptm", ".pps", ".ppsx"}
SUPPORTED_EXTS = PDF_EXTS | PPT_EXTS


# =============================================================================
# Paths, Logging & Persistence Helpers
# =============================================================================
def resource_path(rel_path: str) -> Path:
    """Resolve asset paths safely for both source run and PyInstaller frozen exe."""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / rel_path
    return Path(__file__).resolve().parent / rel_path


def get_app_data_dir() -> Path:
    """Return a writable per-user app data directory across OSes."""
    if sys.platform == "win32":
        root = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA")
        base = Path(root) if root else Path.home() / "AppData" / "Local"
        path = base / "TriScreenDeckPresenter"
    elif sys.platform == "darwin":
        path = Path.home() / "Library" / "Application Support" / "TriScreenDeckPresenter"
    else:
        xdg = os.environ.get("XDG_DATA_HOME")
        base = Path(xdg) if xdg else Path.home() / ".local" / "share"
        path = base / "triscreen_deck_presenter"
    path.mkdir(parents=True, exist_ok=True)
    return path


def get_cache_dir() -> Path:
    cdir = get_app_data_dir() / "cache"
    cdir.mkdir(parents=True, exist_ok=True)
    return cdir


def get_notes_dir() -> Path:
    ndir = get_app_data_dir() / "notes"
    ndir.mkdir(parents=True, exist_ok=True)
    return ndir


def setup_logging() -> logging.Logger:
    log_file = get_app_data_dir() / "presenter.log"
    logger = logging.getLogger("TriScreenPresenter")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        fh = logging.FileHandler(log_file, encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(fh)
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(logging.Formatter("[%(levelname)s] %(message)s"))
        logger.addHandler(sh)
    return logger


LOG = setup_logging()


def compute_file_cache_key(file_path: Path) -> str:
    """Compute a deterministic cache key from resolved path, size, and mtime."""
    st = file_path.stat()
    raw = f"{file_path.resolve()}|{st.st_size}|{st.st_mtime_ns}".encode("utf-8", "ignore")
    return hashlib.sha256(raw).hexdigest()[:24]


def find_libreoffice() -> Optional[str]:
    """Locate LibreOffice CLI (`soffice`) if installed."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    return None


def get_preferred_thai_font() -> str:
    if sys.platform == "win32":
        return "Leelawadee UI"
    if sys.platform == "darwin":
        return "Thonburi"
    return "Noto Sans Thai"


def load_app_icon() -> QIcon:
    for fname in ("app_icon.ico", "app_icon.png"):
        p = resource_path(fname)
        if p.exists():
            return QIcon(str(p))
    return QIcon()


# =============================================================================
# Data Model & Persistent Settings
# =============================================================================
@dataclass
class DeckItem:
    source_path: str
    display_name: str = ""
    pdf_path: Optional[str] = None
    page_count: int = 0
    status: str = "PENDING"  # PENDING, CONVERTING, READY, MISSING, ERROR
    error_msg: str = ""
    cache_key: str = ""
    converted_by: str = ""
    notes_auto: List[str] = field(default_factory=list)
    notes_user: Dict[str, str] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if not self.display_name:
            self.display_name = Path(self.source_path).name

    @property
    def is_ppt(self) -> bool:
        return Path(self.source_path).suffix.lower() in PPT_EXTS

    @property
    def ext_badge(self) -> str:
        return Path(self.source_path).suffix.upper().lstrip(".") or "FILE"

    def get_note(self, page_idx: int) -> str:
        key = str(page_idx)
        if key in self.notes_user:
            return self.notes_user[key]
        if 0 <= page_idx < len(self.notes_auto):
            return self.notes_auto[page_idx]
        return ""

    def set_user_note(self, page_idx: int, text: str) -> None:
        key = str(page_idx)
        self.notes_user[key] = text
        self.save_user_notes()

    def _user_notes_path(self) -> Optional[Path]:
        if not self.cache_key:
            try:
                p = Path(self.source_path)
                if p.exists():
                    self.cache_key = compute_file_cache_key(p)
            except OSError:
                return None
        if not self.cache_key:
            return None
        return get_notes_dir() / f"{self.cache_key}.user.json"

    def load_user_notes(self) -> None:
        np = self._user_notes_path()
        if np and np.exists():
            try:
                data = json.loads(np.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    self.notes_user = {str(k): str(v) for k, v in data.items()}
            except Exception as exc:
                LOG.warning("Failed reading user notes %s: %s", np, exc)

    def save_user_notes(self) -> None:
        np = self._user_notes_path()
        if not np:
            return
        try:
            tmp = np.with_suffix(".tmp")
            tmp.write_text(json.dumps(self.notes_user, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(tmp, np)
        except Exception as exc:
            LOG.warning("Failed saving user notes %s: %s", np, exc)


def default_settings() -> dict:
    return {
        "program_screen_idx": 1,
        "speaker_screen_idx": 2,
        "program_screen_name": "",
        "speaker_screen_name": "",
        "always_on_top": True,
        "fit_mode": "FIT",
        "transition_mode": "CUT",
        "auto_advance_deck": True,
        "notes_font_size": 20,
        "timer_minutes": 15,
        "last_dir": str(Path.home()),
        "last_queue_file": "",
    }


def load_settings() -> dict:
    cfg = default_settings()
    sp = get_app_data_dir() / "settings.json"
    if sp.exists():
        try:
            loaded = json.loads(sp.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                cfg.update(loaded)
        except Exception as exc:
            LOG.warning("Could not load settings.json: %s", exc)
    return cfg


def save_settings(cfg: dict) -> None:
    sp = get_app_data_dir() / "settings.json"
    try:
        tmp = sp.with_suffix(".tmp")
        tmp.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, sp)
    except Exception as exc:
        LOG.warning("Could not save settings.json: %s", exc)


# =============================================================================
# PowerPoint Notes Extraction & Conversion Helpers (Background-Safe)
# =============================================================================
def extract_notes_with_pptx(pptx_path: Path) -> List[str]:
    """Extract speaker notes from OOXML PPTX/PPTM/PPSX files cross-platform."""
    if PptxPresentation is None:
        return []
    if pptx_path.suffix.lower() not in {".pptx", ".pptm", ".ppsx"}:
        return []
    notes: List[str] = []
    try:
        prs = PptxPresentation(str(pptx_path))
        for slide in prs.slides:
            txt = ""
            if slide.has_notes_slide:
                tf = slide.notes_slide.notes_text_frame
                if tf is not None:
                    txt = (tf.text or "").strip()
            notes.append(txt)
    except Exception as exc:
        LOG.warning("python-pptx notes read failed for %s: %s", pptx_path, exc)
    return notes


def convert_ppt_windows_com(src_path: Path, dst_pdf: Path) -> Tuple[List[str], str]:
    """Convert PPT/PPTX to PDF and extract speaker notes via isolated PowerPoint COM."""
    if not HAS_WIN32COM:
        raise RuntimeError("pywin32 ไม่พร้อมใช้งานบนระบบนี้")

    pythoncom.CoInitialize()
    ppt_app = None
    pres = None
    notes: List[str] = []
    tmp_pdf = dst_pdf.with_suffix(".tmp.pdf")
    try:
        if tmp_pdf.exists():
            tmp_pdf.unlink(missing_ok=True)
        # DispatchEx spawns an isolated instance so user's open decks stay untouched.
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            ppt_app.DisplayAlerts = 0  # ppAlertsNone
        except Exception:
            pass

        pres = ppt_app.Presentations.Open(
            str(src_path.resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )

        # Extract speaker notes (1-based COM index)
        try:
            slide_count = int(pres.Slides.Count)
            for idx in range(1, slide_count + 1):
                note_txt = ""
                try:
                    slide = pres.Slides(idx)
                    for shp in slide.NotesPage.Shapes:
                        try:
                            # 2 == ppPlaceholderBody
                            if int(shp.PlaceholderFormat.Type) == 2:
                                if shp.HasTextFrame and shp.TextFrame.HasText:
                                    note_txt = str(shp.TextFrame.TextRange.Text).strip()
                                    break
                        except Exception:
                            continue
                except Exception:
                    note_txt = ""
                notes.append(note_txt)
        except Exception as exc:
            LOG.warning("COM notes extraction partial failure: %s", exc)

        # Export to PDF (ppFixedFormatTypePDF = 2; PrintRange=None avoids pywin32 bug)
        exported = False
        try:
            pres.ExportAsFixedFormat(str(tmp_pdf.resolve()), 2, PrintRange=None)
            exported = tmp_pdf.exists() and tmp_pdf.stat().st_size > 100
        except Exception as exp_exc:
            LOG.warning("ExportAsFixedFormat failed (%s), falling back to SaveAs(32)", exp_exc)

        if not exported:
            pres.SaveAs(str(tmp_pdf.resolve()), 32)  # ppSaveAsPDF = 32
            if not (tmp_pdf.exists() and tmp_pdf.stat().st_size > 100):
                raise RuntimeError("PowerPoint ไม่ได้สร้างไฟล์ PDF ผลลัพธ์")

        os.replace(tmp_pdf, dst_pdf)
        return notes, "PowerPoint COM"
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
            del pres
        if ppt_app is not None:
            try:
                ppt_app.Quit()
            except Exception:
                pass
            del ppt_app
        if tmp_pdf.exists():
            try:
                tmp_pdf.unlink()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def convert_ppt_libreoffice(src_path: Path, dst_pdf: Path) -> Tuple[List[str], str]:
    """Convert PPT/PPTX to PDF via headless LibreOffice CLI."""
    soffice = find_libreoffice()
    if not soffice:
        raise RuntimeError(
            "ไม่พบ Microsoft PowerPoint (COM) หรือ LibreOffice สำหรับแปลงไฟล์ PPT/PPTX"
        )
    notes = extract_notes_with_pptx(src_path)
    with tempfile.TemporaryDirectory(prefix="triscreen_lo_") as td:
        cmd = [
            soffice,
            "--headless",
            "--norestore",
            "--nolockcheck",
            "--convert-to",
            "pdf",
            "--outdir",
            td,
            str(src_path.resolve()),
        ]
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=180,
            text=True,
        )
        produced = Path(td) / f"{src_path.stem}.pdf"
        if not produced.exists():
            pdfs = list(Path(td).glob("*.pdf"))
            if pdfs:
                produced = pdfs[0]
        if proc.returncode != 0 or not produced.exists():
            detail = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(f"LibreOffice แปลงไฟล์ล้มเหลว: {detail[:300]}")
        tmp_dst = dst_pdf.with_suffix(".tmp.pdf")
        shutil.copy2(produced, tmp_dst)
        os.replace(tmp_dst, dst_pdf)
    return notes, "LibreOffice"


class DeckConvertWorker(QThread):
    """Background worker to convert PPT/PPTX into cached PDFs without freezing UI."""

    finished_ok = pyqtSignal(str, str, list, str, str)  # source_path, pdf_path, notes, cache_key, engine
    finished_err = pyqtSignal(str, str)  # source_path, error_message

    def __init__(self, source_path: str, parent: Optional[QObject] = None) -> None:
        super().__init__(parent)
        self.source_path = source_path

    def run(self) -> None:
        src = Path(self.source_path)
        if not src.exists():
            self.finished_err.emit(self.source_path, "ไม่พบไฟล์ต้นฉบับ")
            return
        try:
            cache_key = compute_file_cache_key(src)
            cached_pdf = get_cache_dir() / f"{cache_key}.pdf"
            cached_notes = get_cache_dir() / f"{cache_key}.notes.auto.json"

            if cached_pdf.exists() and cached_pdf.stat().st_size > 100:
                notes: List[str] = []
                if cached_notes.exists():
                    try:
                        data = json.loads(cached_notes.read_text(encoding="utf-8"))
                        if isinstance(data, list):
                            notes = [str(x) for x in data]
                    except Exception:
                        pass
                if not notes:
                    notes = extract_notes_with_pptx(src)
                self.finished_ok.emit(
                    self.source_path, str(cached_pdf), notes, cache_key, "Cache"
                )
                return

            last_err = ""
            notes = []
            engine = ""

            if HAS_WIN32COM:
                try:
                    notes, engine = convert_ppt_windows_com(src, cached_pdf)
                    if not any(n.strip() for n in notes):
                        # Secondary OOXML check if COM returned blank
                        alt = extract_notes_with_pptx(src)
                        if any(n.strip() for n in alt):
                            notes = alt
                except Exception as exc:
                    last_err = str(exc)
                    LOG.warning("Windows COM convert failed for %s: %s", src, exc)

            if not engine:
                try:
                    notes, engine = convert_ppt_libreoffice(src, cached_pdf)
                except Exception as exc:
                    msg = f"{exc}"
                    if last_err:
                        msg = f"PowerPoint COM: {last_err} | LibreOffice: {exc}"
                    self.finished_err.emit(self.source_path, msg)
                    return

            try:
                cached_notes.write_text(
                    json.dumps(notes, ensure_ascii=False, indent=2), encoding="utf-8"
                )
            except Exception:
                pass

            self.finished_ok.emit(
                self.source_path, str(cached_pdf), notes, cache_key, engine
            )
        except Exception as exc:
            LOG.error("Convert worker crash: %s\n%s", exc, traceback.format_exc())
            self.finished_err.emit(self.source_path, str(exc))


# =============================================================================
# Single-Threaded PyMuPDF Render Engine with Bounded LRU Cache
# =============================================================================
class PdfRenderEngine:
    """Thread-safe ONLY on main Qt GUI thread (by design for MuPDF stability)."""

    def __init__(self, max_cached_pixmaps: int = 48, max_open_docs: int = 12) -> None:
        self._docs: "collections.OrderedDict[str, pymupdf.Document]" = collections.OrderedDict()
        self._pix_cache: "collections.OrderedDict[Tuple[str, int, int, int], QPixmap]" = collections.OrderedDict()
        self._max_pix = max_cached_pixmaps
        self._max_docs = max_open_docs

    def _get_doc(self, pdf_path: str) -> pymupdf.Document:
        if pdf_path in self._docs:
            self._docs.move_to_end(pdf_path)
            return self._docs[pdf_path]
        doc = pymupdf.open(pdf_path)
        self._docs[pdf_path] = doc
        while len(self._docs) > self._max_docs:
            old_path, old_doc = self._docs.popitem(last=False)
            try:
                old_doc.close()
            except Exception:
                pass
            # Purge cached pixmaps for evicted doc
            stale = [k for k in self._pix_cache if k[0] == old_path]
            for k in stale:
                self._pix_cache.pop(k, None)
        return doc

    def get_page_count(self, pdf_path: str) -> int:
        doc = self._get_doc(pdf_path)
        return int(len(doc))

    def render_page(
        self,
        pdf_path: str,
        page_idx: int,
        target_w: int,
        target_h: int,
        dpr: float = 1.0,
        use_cache: bool = True,
    ) -> Optional[QPixmap]:
        if not pdf_path or not Path(pdf_path).exists():
            return None
        dpr = max(1.0, min(dpr, 3.0))
        phys_w = max(64, min(int(target_w * dpr), 3840))
        phys_h = max(64, min(int(target_h * dpr), 2160))

        # Bucket dimensions to 16px multiples for high cache hit rate during resizing
        bw = max(64, ((phys_w + 15) // 16) * 16)
        bh = max(64, ((phys_h + 15) // 16) * 16)
        key = (pdf_path, page_idx, bw, bh)

        if use_cache and key in self._pix_cache:
            self._pix_cache.move_to_end(key)
            return self._pix_cache[key]

        try:
            doc = self._get_doc(pdf_path)
            if page_idx < 0 or page_idx >= len(doc):
                return None
            page = doc[page_idx]
            rect = page.rect
            if rect.width <= 0 or rect.height <= 0:
                return None
            scale = min(bw / rect.width, bh / rect.height)
            mat = pymupdf.Matrix(scale, scale)
            pix = page.get_pixmap(matrix=mat, colorspace=pymupdf.csRGB, alpha=False)
            # .copy() decouples Qt pixel memory from MuPDF buffer lifetime
            qimg = QImage(
                pix.samples,
                pix.width,
                pix.height,
                pix.stride,
                QImage.Format.Format_RGB888,
            ).copy()
            qpix = QPixmap.fromImage(qimg)
            qpix.setDevicePixelRatio(dpr)

            if use_cache:
                self._pix_cache[key] = qpix
                while len(self._pix_cache) > self._max_pix:
                    self._pix_cache.popitem(last=False)
            return qpix
        except Exception as exc:
            LOG.error("Render error %s page %d: %s", pdf_path, page_idx, exc)
            return None

    def close_doc(self, pdf_path: str) -> None:
        doc = self._docs.pop(pdf_path, None)
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        stale = [k for k in self._pix_cache if k[0] == pdf_path]
        for k in stale:
            self._pix_cache.pop(k, None)

    def close_all(self) -> None:
        for doc in self._docs.values():
            try:
                doc.close()
            except Exception:
                pass
        self._docs.clear()
        self._pix_cache.clear()


# =============================================================================
# Reusable Display Widgets
# =============================================================================
class SlideCanvas(QWidget):
    """Crisp slide display canvas supporting FIT/FILL, Blackout/Whiteout, and Crossfade."""

    def __init__(self, placeholder_text: str = "", border_color: str = "", parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._current_pix: Optional[QPixmap] = None
        self._prev_pix: Optional[QPixmap] = None
        self._fade_alpha: float = 1.0
        self._mode: str = "LIVE"  # LIVE, BLACKOUT, WHITEOUT
        self._fit_mode: str = "FIT"  # FIT, FILL
        self._placeholder = placeholder_text
        self._border_color = border_color
        self._fade_timer = QTimer(self)
        self._fade_timer.setInterval(16)  # ~60fps
        self._fade_timer.timeout.connect(self._tick_fade)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent, True)

    def set_border_color(self, hex_color: str) -> None:
        self._border_color = hex_color
        self.update()

    def set_fit_mode(self, mode: str) -> None:
        self._fit_mode = mode if mode in ("FIT", "FILL") else "FIT"
        self.update()

    def set_output_mode(self, mode: str) -> None:
        self._mode = mode
        self.update()

    def set_pixmap(self, pixmap: Optional[QPixmap], fade: bool = False, duration_ms: int = 240) -> None:
        if not fade or self._current_pix is None or pixmap is None or self._mode != "LIVE":
            self._fade_timer.stop()
            self._prev_pix = None
            self._current_pix = pixmap
            self._fade_alpha = 1.0
            self.update()
            return
        self._prev_pix = self._current_pix
        self._current_pix = pixmap
        self._fade_alpha = 0.0
        self._fade_step = 16.0 / max(80.0, float(duration_ms))
        self._fade_timer.start()
        self.update()

    def _tick_fade(self) -> None:
        self._fade_alpha = min(1.0, self._fade_alpha + self._fade_step)
        if self._fade_alpha >= 1.0:
            self._fade_timer.stop()
            self._prev_pix = None
        self.update()

    def _draw_pixmap_scaled(self, painter: QPainter, pix: QPixmap, w: int, h: int, opacity: float) -> None:
        if pix.isNull():
            return
        dpr = max(1.0, pix.devicePixelRatio())
        pw = pix.width() / dpr
        ph = pix.height() / dpr
        if pw <= 0 or ph <= 0:
            return
        if self._fit_mode == "FILL":
            scale = max(w / pw, h / ph)
        else:
            scale = min(w / pw, h / ph)
        dw = pw * scale
        dh = ph * scale
        dx = (w - dw) / 2.0
        dy = (h - dh) / 2.0
        painter.setOpacity(opacity)
        painter.drawPixmap(QRectF(dx, dy, dw, dh), pix, QRectF(0, 0, pix.width(), pix.height()))
        painter.setOpacity(1.0)

    def paintEvent(self, event) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        w, h = self.width(), self.height()

        if self._mode == "BLACKOUT":
            p.fillRect(0, 0, w, h, QColor("#000000"))
        elif self._mode == "WHITEOUT":
            p.fillRect(0, 0, w, h, QColor("#FFFFFF"))
        else:
            p.fillRect(0, 0, w, h, QColor("#090C10"))
            if self._prev_pix is not None and self._fade_alpha < 1.0:
                self._draw_pixmap_scaled(p, self._prev_pix, w, h, 1.0)
                self._draw_pixmap_scaled(p, self._current_pix, w, h, self._fade_alpha)  # type: ignore[arg-type]
            elif self._current_pix is not None:
                self._draw_pixmap_scaled(p, self._current_pix, w, h, 1.0)
            elif self._placeholder:
                p.setPen(QColor("#6E7681"))
                f = p.font()
                f.setPointSize(12)
                p.setFont(f)
                p.drawText(QRect(12, 12, max(10, w - 24), max(10, h - 24)), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, self._placeholder)

        if self._border_color:
            pen = QPen(QColor(self._border_color), 3)
            p.setPen(pen)
            p.drawRect(1, 1, max(1, w - 3), max(1, h - 3))
        p.end()


# =============================================================================
# Queue List Widget (External Multi-Folder Drag&Drop + Internal Reorder)
# =============================================================================
class QueueListWidget(QListWidget):
    files_dropped = pyqtSignal(list)
    order_changed = pyqtSignal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setDropIndicatorShown(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.setSpacing(3)

    def dragEnterEvent(self, event) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            paths = []
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    paths.append(url.toLocalFile())
            event.acceptProposedAction()
            if paths:
                self.files_dropped.emit(paths)
        else:
            super().dropEvent(event)
            QTimer.singleShot(0, self.order_changed.emit)


# =============================================================================
# Screen Placement Utility (Qt6 Multi-Monitor DPI Safe)
# =============================================================================
def place_frameless_on_screen(win: QWidget, screen: QScreen, stay_on_top: bool = True) -> None:
    """Place a frameless fullscreen window reliably onto `screen` across Windows DPIs."""
    flags = Qt.WindowType.Window | Qt.WindowType.FramelessWindowHint
    if stay_on_top:
        flags |= Qt.WindowType.WindowStaysOnTopHint
    win.hide()
    win.setWindowFlags(flags)
    geo = screen.geometry()
    win.createWinId()
    handle = win.windowHandle()
    if handle is not None:
        handle.setScreen(screen)
    win.setGeometry(geo)
    win.move(geo.topLeft())
    win.resize(geo.size())
    win.show()
    if handle is not None:
        handle.setScreen(screen)
    # Re-apply after Windows WM maps the frame (prevents snap-to-primary bug)
    QTimer.singleShot(60, lambda: _reinforce_geometry(win, screen))


def _reinforce_geometry(win: QWidget, screen: QScreen) -> None:
    if not win.isVisible():
        return
    geo = screen.geometry()
    handle = win.windowHandle()
    if handle is not None:
        handle.setScreen(screen)
    if win.geometry() != geo:
        win.setGeometry(geo)


# =============================================================================
# Identify Screens Overlay Window (Shows Monitor Number on Every Display)
# =============================================================================
class IdentifyOverlayWindow(QWidget):
    def __init__(self, index: int, screen: QScreen) -> None:
        super().__init__()
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        self.setWindowFlags(
            Qt.WindowType.Window
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
        )
        geo = screen.geometry()
        badge_w, badge_h = 360, 220
        bx = geo.x() + (geo.width() - badge_w) // 2
        by = geo.y() + (geo.height() - badge_h) // 2
        self.setGeometry(bx, by, badge_w, badge_h)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        card = QFrame()
        card.setStyleSheet(
            "QFrame { background-color: rgba(13, 17, 23, 235);"
            " border: 4px solid #00D2FF; border-radius: 18px; }"
        )
        cl = QVBoxLayout(card)
        cl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_num = QLabel(str(index + 1))
        lbl_num.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_num.setStyleSheet("color: #00D2FF; font-size: 86px; font-weight: 800; border: none; background: transparent;")
        lbl_info = QLabel(f"{screen.name()}  •  {geo.width()}×{geo.height()}")
        lbl_info.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_info.setStyleSheet("color: #E6EDF3; font-size: 16px; font-weight: 600; border: none; background: transparent;")
        cl.addWidget(lbl_num)
        cl.addWidget(lbl_info)
        lay.addWidget(card)


# =============================================================================
# Screen 2: Program Output Window (Audience / Projector / LED Wall)
# =============================================================================
class ProgramOutputWindow(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} — Program Output (Screen 2)")
        self.setWindowIcon(load_app_icon())
        self.setCursor(Qt.CursorShape.BlankCursor)
        self.setStyleSheet("background-color: #000000;")

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.canvas = SlideCanvas(placeholder_text="")
        self.canvas.setCursor(Qt.CursorShape.BlankCursor)
        lay.addWidget(self.canvas)

        self._render_cb = None

    def set_resize_callback(self, cb) -> None:
        self._render_cb = cb

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        if self._render_cb and self.isVisible():
            QTimer.singleShot(50, self._render_cb)


# =============================================================================
# Screen 3: Speaker View Window (Confidence Monitor)
# =============================================================================
class SpeakerViewWindow(QWidget):
    slide_clicked = pyqtSignal(int)

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} — Speaker View (Screen 3)")
        self.setWindowIcon(load_app_icon())
        self.setStyleSheet(
            """
            QWidget { background-color: #0A0E14; color: #E6EDF3; }
            QFrame#TopBar { background-color: #131922; border-bottom: 2px solid #233040; }
            QLabel#Clock { font-size: 30px; font-weight: 700; color: #E6EDF3; }
            QLabel#Elapsed { font-size: 24px; font-weight: 700; color: #58A6FF; }
            QLabel#Countdown { font-size: 32px; font-weight: 800; color: #10B981; }
            QLabel#DeckTitle { font-size: 16px; font-weight: 600; color: #C9D1D9; }
            QLabel#SlideCounter { font-size: 20px; font-weight: 700; color: #00D2FF; }
            QTextEdit#NotesBox {
                background-color: #111820;
                border: 1px solid #233040;
                border-radius: 8px;
                padding: 12px;
                color: #F0F6FC;
            }
            QProgressBar {
                background-color: #1A232E;
                border: none;
                border-radius: 4px;
                height: 8px;
            }
            QProgressBar::chunk {
                background-color: #10B981;
                border-radius: 4px;
            }
            """
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 10, 14, 12)
        root.setSpacing(10)

        # Top telemetry bar
        top = QFrame()
        top.setObjectName("TopBar")
        top.setFixedHeight(68)
        tl = QHBoxLayout(top)
        tl.setContentsMargins(16, 6, 16, 6)
        tl.setSpacing(24)

        self.lbl_clock = QLabel("00:00:00")
        self.lbl_clock.setObjectName("Clock")

        elapsed_box = QVBoxLayout()
        el_cap = QLabel("ELAPSED")
        el_cap.setStyleSheet("font-size: 10px; color: #8B949E; font-weight: 700; letter-spacing: 1px;")
        self.lbl_elapsed = QLabel("00:00")
        self.lbl_elapsed.setObjectName("Elapsed")
        elapsed_box.addWidget(el_cap)
        elapsed_box.addWidget(self.lbl_elapsed)

        cd_box = QVBoxLayout()
        cd_cap = QLabel("REMAINING")
        cd_cap.setStyleSheet("font-size: 10px; color: #8B949E; font-weight: 700; letter-spacing: 1px;")
        self.lbl_countdown = QLabel("15:00")
        self.lbl_countdown.setObjectName("Countdown")
        cd_box.addWidget(cd_cap)
        cd_box.addWidget(self.lbl_countdown)

        info_box = QVBoxLayout()
        self.lbl_deck = QLabel("No Active Deck")
        self.lbl_deck.setObjectName("DeckTitle")
        self.lbl_counter = QLabel("Slide 0 / 0")
        self.lbl_counter.setObjectName("SlideCounter")
        info_box.addWidget(self.lbl_deck, alignment=Qt.AlignmentFlag.AlignRight)
        info_box.addWidget(self.lbl_counter, alignment=Qt.AlignmentFlag.AlignRight)

        self.lbl_tally = QLabel("STANDBY")
        self.lbl_tally.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_tally.setMinimumWidth(135)
        self.lbl_tally.setFixedHeight(42)
        self.set_tally("STANDBY")

        tl.addWidget(self.lbl_clock)
        tl.addLayout(elapsed_box)
        tl.addLayout(cd_box)
        tl.addStretch(1)
        tl.addLayout(info_box)
        tl.addWidget(self.lbl_tally)
        root.addWidget(top)

        # Main split: Current Live Slide (left ~62%) | Next Slide + Notes (right ~38%)
        body = QSplitter(Qt.Orientation.Horizontal)
        body.setHandleWidth(8)

        left_wrap = QWidget()
        ll = QVBoxLayout(left_wrap)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.setSpacing(4)
        cur_cap = QLabel("CURRENT SLIDE (ON AIR)")
        cur_cap.setStyleSheet("font-size: 12px; font-weight: 700; color: #10B981; letter-spacing: 1px;")
        self.cur_canvas = SlideCanvas(placeholder_text="รอสไลด์...", border_color="#10B981")
        ll.addWidget(cur_cap)
        ll.addWidget(self.cur_canvas, stretch=1)

        right_wrap = QWidget()
        rl = QVBoxLayout(right_wrap)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.setSpacing(8)

        self.lbl_next_cap = QLabel("NEXT SLIDE")
        self.lbl_next_cap.setStyleSheet("font-size: 12px; font-weight: 700; color: #00D2FF; letter-spacing: 1px;")
        self.next_canvas = SlideCanvas(placeholder_text="จบสไลด์ชุดนี้", border_color="#2A3A4D")
        self.next_canvas.setMinimumHeight(180)

        notes_cap = QLabel("SPEAKER NOTES")
        notes_cap.setStyleSheet("font-size: 12px; font-weight: 700; color: #F59E0B; letter-spacing: 1px;")
        self.notes_view = QTextEdit()
        self.notes_view.setObjectName("NotesBox")
        self.notes_view.setReadOnly(True)
        self.notes_view.setPlaceholderText("ไม่มีบันทึกสำหรับสไลด์นี้")
        self.set_notes_font_size(20)

        rl.addWidget(self.lbl_next_cap)
        rl.addWidget(self.next_canvas, stretch=4)
        rl.addWidget(notes_cap)
        rl.addWidget(self.notes_view, stretch=5)

        body.addWidget(left_wrap)
        body.addWidget(right_wrap)
        body.setStretchFactor(0, 62)
        body.setStretchFactor(1, 38)
        root.addWidget(body, stretch=1)

        # Progress bar
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        root.addWidget(self.progress)

    def set_tally(self, state: str) -> None:
        colors = {
            "LIVE": ("#10B981", "#052E1D", "●  LIVE"),
            "FROZEN": ("#F59E0B", "#3B2805", "❄  FROZEN"),
            "BLACKOUT": ("#EF4444", "#3B0A0A", "■  BLACKOUT"),
            "WHITEOUT": ("#E6EDF3", "#30363D", "□  WHITEOUT"),
            "STANDBY": ("#8B949E", "#21262D", "○  STANDBY"),
        }
        fg, bg, txt = colors.get(state, colors["STANDBY"])
        self.lbl_tally.setText(txt)
        self.lbl_tally.setStyleSheet(
            f"color: {fg}; background-color: {bg}; border: 2px solid {fg};"
            " border-radius: 8px; font-size: 15px; font-weight: 800; padding: 0 10px;"
        )
        border = {"LIVE": "#10B981", "FROZEN": "#F59E0B", "BLACKOUT": "#EF4444", "WHITEOUT": "#FFFFFF"}.get(
            state, "#30363D"
        )
        self.cur_canvas.set_border_color(border)

    def set_notes_font_size(self, pt: int) -> None:
        f = QFont(get_preferred_thai_font(), max(12, min(pt, 48)))
        self.notes_view.setFont(f)

    def update_timers(self, wall_str: str, elapsed_str: str, rem_str: str, rem_sec: int, running: bool) -> None:
        self.lbl_clock.setText(wall_str)
        self.lbl_elapsed.setText(elapsed_str)
        self.lbl_countdown.setText(rem_str)
        if rem_sec < 0:
            col = "#EF4444"
        elif rem_sec <= 60:
            col = "#EF4444" if (datetime.now().second % 2 == 0 or not running) else "#FCA5A5"
        elif rem_sec <= 300:
            col = "#F59E0B"
        else:
            col = "#10B981"
        self.lbl_countdown.setStyleSheet(f"font-size: 32px; font-weight: 800; color: {col};")


# =============================================================================
# Screen 1: Main Control Console & Queue Manager
# =============================================================================
class MainControlWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.cfg = load_settings()
        self.renderer = PdfRenderEngine(max_cached_pixmaps=64, max_open_docs=14)
        self.deck_queue: List[DeckItem] = []
        self._convert_queue: List[str] = []
        self._active_worker: Optional[DeckConvertWorker] = None

        # Cue vs Live state (supports Freeze & Preview-Ahead)
        self.cue_deck_idx: int = -1
        self.cue_page_idx: int = 0
        self.live_deck_idx: int = -1
        self.live_page_idx: int = 0

        self.outputs_live: bool = False
        self.frozen: bool = False
        self.output_mode: str = "LIVE"  # LIVE, BLACKOUT, WHITEOUT
        self._strip_token: int = 0
        self._strip_pending: List[int] = []
        self._strip_pdf_path: str = ""
        self._updating_notes_editor: bool = False

        # Timer state
        self.timer_running: bool = False
        self.elapsed_sec: int = 0
        self.target_sec: int = int(self.cfg.get("timer_minutes", 15)) * 60

        # Secondary windows
        self.program_win = ProgramOutputWindow()
        self.program_win.set_resize_callback(self._refresh_program_output)
        self.speaker_win = SpeakerViewWindow()
        self.speaker_win.set_notes_font_size(int(self.cfg.get("notes_font_size", 20)))
        self._identify_windows: List[IdentifyOverlayWindow] = []

        self.setWindowTitle(f"{APP_NAME} v{APP_VERSION}")
        self.setWindowIcon(load_app_icon())
        self.resize(1380, 840)
        self._apply_dark_theme()
        self._build_ui()
        self._refresh_screens(initial=True)
        self._update_status_summary()

        # Global clock / presentation timer
        self._clock_timer = QTimer(self)
        self._clock_timer.setInterval(1000)
        self._clock_timer.timeout.connect(self._tick_timers)
        self._clock_timer.start()
        self._tick_timers(advance=False)

        # Hot-plug display listeners
        app = QGuiApplication.instance()
        if app is not None:
            app.screenAdded.connect(lambda _s: self._refresh_screens(initial=False))
            app.screenRemoved.connect(lambda _s: self._refresh_screens(initial=False))
            app.installEventFilter(self)

        # Thumbnail lazy batch timer
        self._thumb_timer = QTimer(self)
        self._thumb_timer.setInterval(18)
        self._thumb_timer.timeout.connect(self._render_next_thumb_batch)

        # Restore last queue hint if valid
        last_q = self.cfg.get("last_queue_file", "")
        if last_q and Path(last_q).exists():
            self.statusBar().showMessage(f"พร้อมใช้งาน  |  คิวล่าสุด: {Path(last_q).name} (กด Load Show เพื่อเปิด)")
        else:
            conv_note = "PowerPoint COM" if HAS_WIN32COM else ("LibreOffice" if find_libreoffice() else "PDF Only (ติดตั้ง LibreOffice เพื่อเปิด PPT)")
            self.statusBar().showMessage(f"พร้อมใช้งาน  |  PPT Engine: {conv_note}")

    # ------------------------------------------------------------------
    # Theme & UI Construction
    # ------------------------------------------------------------------
    def _apply_dark_theme(self) -> None:
        font_family = get_preferred_thai_font()
        self.setStyleSheet(
            f"""
            QMainWindow, QWidget {{
                background-color: #0D1117;
                color: #E6EDF3;
                font-family: "{font_family}", "Segoe UI", "Tahoma", sans-serif;
                font-size: 13px;
            }}
            QFrame#Panel {{
                background-color: #161B22;
                border: 1px solid #262E3A;
                border-radius: 8px;
            }}
            QLabel#SectionTitle {{
                color: #8B949E;
                font-size: 11px;
                font-weight: 800;
                letter-spacing: 0.8px;
            }}
            QPushButton {{
                background-color: #21262D;
                border: 1px solid #363E4B;
                border-radius: 6px;
                padding: 6px 10px;
                color: #E6EDF3;
                font-weight: 600;
            }}
            QPushButton:hover {{ background-color: #30363D; border-color: #58A6FF; }}
            QPushButton:pressed {{ background-color: #1A2029; }}
            QPushButton:disabled {{ color: #6E7681; background-color: #161B22; border-color: #262E3A; }}
            QPushButton#GoLiveBtn {{
                background-color: #0E7A55;
                border: 1px solid #10B981;
                color: #FFFFFF;
                font-size: 14px;
                font-weight: 800;
                padding: 10px;
            }}
            QPushButton#GoLiveBtn:hover {{ background-color: #10B981; }}
            QPushButton#StopLiveBtn {{
                background-color: #8F2222;
                border: 1px solid #EF4444;
                color: #FFFFFF;
                font-size: 14px;
                font-weight: 800;
                padding: 10px;
            }}
            QPushButton#TakeBtn {{
                background-color: #0369A1;
                border: 1px solid #00D2FF;
                color: #FFFFFF;
                font-weight: 800;
            }}
            QListWidget {{
                background-color: #0F141B;
                border: 1px solid #262E3A;
                border-radius: 6px;
                padding: 4px;
            }}
            QListWidget::item {{
                border-radius: 5px;
                padding: 6px 8px;
                margin-bottom: 2px;
            }}
            QListWidget::item:selected {{
                background-color: #16384F;
                border: 1px solid #00D2FF;
                color: #FFFFFF;
            }}
            QLineEdit, QComboBox, QSpinBox, QPlainTextEdit {{
                background-color: #0F141B;
                border: 1px solid #30363D;
                border-radius: 6px;
                padding: 5px 8px;
                color: #E6EDF3;
            }}
            QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus {{
                border-color: #00D2FF;
            }}
            QStatusBar {{
                background-color: #131820;
                border-top: 1px solid #262E3A;
                color: #9BA5B1;
            }}
            """
        )

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        main_vbox = QVBoxLayout(central)
        main_vbox.setContentsMargins(10, 10, 10, 6)
        main_vbox.setSpacing(8)

        # Top workspace: Left (Queue) | Center (Preview & Transport) | Right (Routing & Timer & Notes)
        top_split = QSplitter(Qt.Orientation.Horizontal)
        top_split.setHandleWidth(8)

        # ---------------- LEFT: MULTI-FOLDER QUEUE ----------------
        left_panel = QFrame()
        left_panel.setObjectName("Panel")
        ll = QVBoxLayout(left_panel)
        ll.setContentsMargins(10, 10, 10, 10)
        ll.setSpacing(6)

        q_head = QHBoxLayout()
        q_title = QLabel("SHOW QUEUE (ลากไฟล์ PDF/PPT ข้ามโฟลเดอร์มาวางได้)")
        q_title.setObjectName("SectionTitle")
        q_head.addWidget(q_title)
        q_head.addStretch(1)
        self.lbl_qcount = QLabel("0 files")
        self.lbl_qcount.setStyleSheet("color: #00D2FF; font-weight: 700; font-size: 11px;")
        q_head.addWidget(self.lbl_qcount)
        ll.addLayout(q_head)

        # Queue actions row 1
        r1 = QHBoxLayout()
        btn_add_files = QPushButton("+ Add Files")
        btn_add_files.clicked.connect(self.action_add_files)
        btn_add_folder = QPushButton("+ Add Folder")
        btn_add_folder.clicked.connect(self.action_add_folder)
        r1.addWidget(btn_add_files)
        r1.addWidget(btn_add_folder)
        ll.addLayout(r1)

        # Filter box
        self.txt_filter = QLineEdit()
        self.txt_filter.setPlaceholderText("ค้นหาไฟล์ในคิว...")
        self.txt_filter.textChanged.connect(self._apply_queue_filter)
        ll.addWidget(self.txt_filter)

        # Queue List
        self.queue_list = QueueListWidget()
        self.queue_list.files_dropped.connect(self.add_paths)
        self.queue_list.order_changed.connect(self._sync_queue_from_widget)
        self.queue_list.itemSelectionChanged.connect(self._on_queue_selection_changed)
        self.queue_list.itemDoubleClicked.connect(lambda _item: self._take_cue_live())
        self.queue_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.queue_list.customContextMenuRequested.connect(self._show_queue_context_menu)
        ll.addWidget(self.queue_list, stretch=1)

        # Reorder & Delete row
        r2 = QHBoxLayout()
        btn_up = QPushButton("▲")
        btn_up.setToolTip("เลื่อนขึ้น")
        btn_up.clicked.connect(lambda: self._move_selected_deck(-1))
        btn_dn = QPushButton("▼")
        btn_dn.setToolTip("เลื่อนลง")
        btn_dn.clicked.connect(lambda: self._move_selected_deck(1))
        btn_del = QPushButton("Remove")
        btn_del.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn_del.clicked.connect(self._remove_selected_deck)
        btn_clr = QPushButton("Clear")
        btn_clr.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        btn_clr.clicked.connect(self._clear_queue)
        r2.addWidget(btn_up)
        r2.addWidget(btn_dn)
        r2.addWidget(btn_del)
        r2.addWidget(btn_clr)
        ll.addLayout(r2)

        # Save / Load Show JSON
        r3 = QHBoxLayout()
        btn_save_q = QPushButton("Save Show (.json)")
        btn_save_q.clicked.connect(self.action_save_show)
        btn_load_q = QPushButton("Load Show")
        btn_load_q.clicked.connect(self.action_load_show)
        r3.addWidget(btn_save_q)
        r3.addWidget(btn_load_q)
        ll.addLayout(r3)

        # ---------------- CENTER: PREVIEW & TRANSPORT ----------------
        center_panel = QFrame()
        center_panel.setObjectName("Panel")
        cl = QVBoxLayout(center_panel)
        cl.setContentsMargins(10, 10, 10, 10)
        cl.setSpacing(8)

        # Tally / header bar
        c_head = QHBoxLayout()
        self.lbl_center_deck = QLabel("ยังไม่ได้เลือกไฟล์")
        self.lbl_center_deck.setStyleSheet("font-size: 14px; font-weight: 700; color: #F0F6FC;")
        self.lbl_center_state = QLabel("STANDBY")
        self.lbl_center_state.setStyleSheet(
            "background-color: #21262D; color: #8B949E; border: 1px solid #363E4B;"
            " border-radius: 5px; padding: 3px 10px; font-size: 11px; font-weight: 800;"
        )
        c_head.addWidget(self.lbl_center_deck, stretch=1)
        c_head.addWidget(self.lbl_center_state)
        cl.addLayout(c_head)

        # Dual preview row: Main Cue/Preview (big) + Next Preview (side)
        prev_row = QHBoxLayout()
        prev_row.setSpacing(8)

        cue_wrap = QVBoxLayout()
        self.lbl_cue_cap = QLabel("PROGRAM / CUE PREVIEW")
        self.lbl_cue_cap.setObjectName("SectionTitle")
        self.preview_canvas = SlideCanvas(placeholder_text="เพิ่มไฟล์ PDF หรือ PPT/PPTX ทางด้านซ้าย", border_color="#00D2FF")
        self.preview_canvas.setMinimumHeight(250)
        cue_wrap.addWidget(self.lbl_cue_cap)
        cue_wrap.addWidget(self.preview_canvas, stretch=1)

        nxt_wrap = QVBoxLayout()
        self.lbl_preview_next_cap = QLabel("NEXT SLIDE")
        self.lbl_preview_next_cap.setObjectName("SectionTitle")
        self.preview_next_canvas = SlideCanvas(placeholder_text="จบชุดสไลด์", border_color="#30363D")
        self.preview_next_canvas.setMinimumWidth(200)
        self.preview_next_canvas.setMaximumWidth(300)
        nxt_wrap.addWidget(self.lbl_preview_next_cap)
        nxt_wrap.addWidget(self.preview_next_canvas, stretch=1)

        prev_row.addLayout(cue_wrap, stretch=3)
        prev_row.addLayout(nxt_wrap, stretch=1)
        cl.addLayout(prev_row, stretch=1)

        # Transport Controls
        nav_row = QHBoxLayout()
        nav_row.setSpacing(6)
        btn_first = QPushButton("|◀")
        btn_first.setFixedWidth(44)
        btn_first.setToolTip("สไลด์แรก (Home)")
        btn_first.clicked.connect(self.first_slide)
        btn_prev = QPushButton("◀ PREV")
        btn_prev.setToolTip("ก่อนหน้า (← / PageUp)")
        btn_prev.clicked.connect(self.prev_slide)

        self.spin_slide = QSpinBox()
        self.spin_slide.setRange(0, 0)
        self.spin_slide.setFixedWidth(68)
        self.spin_slide.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.spin_slide.editingFinished.connect(self._on_spin_slide_entered)
        self.lbl_total_slides = QLabel("/ 0")
        self.lbl_total_slides.setStyleSheet("color: #8B949E; font-weight: 700; min-width: 36px;")

        btn_next = QPushButton("NEXT ▶")
        btn_next.setToolTip("ถัดไป (→ / Space / PageDown)")
        btn_next.clicked.connect(self.next_slide)
        btn_last = QPushButton("▶|")
        btn_last.setFixedWidth(44)
        btn_last.setToolTip("สไลด์สุดท้าย (End)")
        btn_last.clicked.connect(self.last_slide)

        self.btn_take = QPushButton("TAKE LIVE ⏎")
        self.btn_take.setObjectName("TakeBtn")
        self.btn_take.setToolTip("ส่งสไลด์ที่ Cue ขึ้นจอ 2 ทันที (สำคัญเวลา Freeze อยู่)")
        self.btn_take.clicked.connect(self._take_cue_live)

        nav_row.addWidget(btn_first)
        nav_row.addWidget(btn_prev, stretch=1)
        nav_row.addWidget(self.spin_slide)
        nav_row.addWidget(self.lbl_total_slides)
        nav_row.addWidget(btn_next, stretch=1)
        nav_row.addWidget(btn_last)
        nav_row.addWidget(self.btn_take)
        cl.addLayout(nav_row)

        # Live Override Row (Blackout / Whiteout / Freeze / Fit / Fade)
        ov_row = QHBoxLayout()
        ov_row.setSpacing(6)
        self.btn_blackout = QPushButton("BLACKOUT (B)")
        self.btn_blackout.setCheckable(True)
        self.btn_blackout.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_blackout.clicked.connect(self.toggle_blackout)

        self.btn_whiteout = QPushButton("WHITEOUT (W)")
        self.btn_whiteout.setCheckable(True)
        self.btn_whiteout.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_whiteout.clicked.connect(self.toggle_whiteout)

        self.btn_freeze = QPushButton("FREEZE (F)")
        self.btn_freeze.setCheckable(True)
        self.btn_freeze.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_freeze.clicked.connect(self.toggle_freeze)

        self.cmb_fit = QComboBox()
        self.cmb_fit.addItems(["FIT", "FILL"])
        self.cmb_fit.setCurrentText(self.cfg.get("fit_mode", "FIT"))
        self.cmb_fit.setToolTip("สัดส่วนภาพบนจอ 2")
        self.cmb_fit.currentTextChanged.connect(self._on_fit_changed)

        self.cmb_trans = QComboBox()
        self.cmb_trans.addItems(["CUT", "FADE 250ms"])
        if self.cfg.get("transition_mode", "CUT") == "FADE":
            self.cmb_trans.setCurrentIndex(1)
        self.cmb_trans.currentIndexChanged.connect(self._on_trans_changed)

        ov_row.addWidget(self.btn_blackout, stretch=1)
        ov_row.addWidget(self.btn_whiteout, stretch=1)
        ov_row.addWidget(self.btn_freeze, stretch=1)
        ov_row.addWidget(self.cmb_fit)
        ov_row.addWidget(self.cmb_trans)
        cl.addLayout(ov_row)

        # ---------------- RIGHT: SCREEN ROUTING, TIMER & NOTES ----------------
        right_panel = QFrame()
        right_panel.setObjectName("Panel")
        rl = QVBoxLayout(right_panel)
        rl.setContentsMargins(10, 10, 10, 10)
        rl.setSpacing(8)

        rt_lbl = QLabel("DISPLAY ROUTING (3 SCREENS)")
        rt_lbl.setObjectName("SectionTitle")
        rl.addWidget(rt_lbl)

        grid = QGridLayout()
        grid.setSpacing(6)
        grid.addWidget(QLabel("จอ 2 (Output):"), 0, 0)
        self.cmb_prog_screen = QComboBox()
        self.cmb_prog_screen.currentIndexChanged.connect(self._save_screen_prefs)
        grid.addWidget(self.cmb_prog_screen, 0, 1)

        grid.addWidget(QLabel("จอ 3 (Speaker):"), 1, 0)
        self.cmb_spk_screen = QComboBox()
        self.cmb_spk_screen.currentIndexChanged.connect(self._save_screen_prefs)
        grid.addWidget(self.cmb_spk_screen, 1, 1)
        rl.addLayout(grid)

        scr_btns = QHBoxLayout()
        btn_id = QPushButton("Identify")
        btn_id.setToolTip("แสดงเลขจอ 1, 2, 3 บนทุกจอที่ต่ออยู่")
        btn_id.clicked.connect(self.identify_screens)
        btn_swap = QPushButton("Swap 2↔3")
        btn_swap.clicked.connect(self.swap_output_screens)
        btn_ref = QPushButton("↻")
        btn_ref.setFixedWidth(34)
        btn_ref.setToolTip("ตรวจจับจอใหม่อีกครั้ง")
        btn_ref.clicked.connect(lambda: self._refresh_screens(initial=False))
        scr_btns.addWidget(btn_id, stretch=1)
        scr_btns.addWidget(btn_swap, stretch=1)
        scr_btns.addWidget(btn_ref)
        rl.addLayout(scr_btns)

        self.chk_ontop = QCheckBox("Always on Top (กัน Taskbar บังจอ 2)")
        self.chk_ontop.setChecked(bool(self.cfg.get("always_on_top", True)))
        self.chk_ontop.toggled.connect(self._on_ontop_toggled)
        rl.addWidget(self.chk_ontop)

        self.chk_auto_next = QCheckBox("ข้ามไปไฟล์ถัดไปอัตโนมัติเมื่อจบสไลด์")
        self.chk_auto_next.setChecked(bool(self.cfg.get("auto_advance_deck", True)))
        self.chk_auto_next.toggled.connect(self._on_auto_next_toggled)
        rl.addWidget(self.chk_auto_next)

        self.btn_go_live = QPushButton("▶  GO LIVE  (เปิดจอ 2 + จอ 3)")
        self.btn_go_live.setObjectName("GoLiveBtn")
        self.btn_go_live.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_go_live.clicked.connect(self.toggle_outputs_live)
        rl.addWidget(self.btn_go_live)

        # Separator
        sep1 = QFrame()
        sep1.setFrameShape(QFrame.Shape.HLine)
        sep1.setStyleSheet("color: #262E3A;")
        rl.addWidget(sep1)

        # Timer section
        tm_lbl = QLabel("SPEAKER TIMER (แสดงผลที่จอ 3)")
        tm_lbl.setObjectName("SectionTitle")
        rl.addWidget(tm_lbl)

        self.lbl_ctrl_timer = QLabel("00:00  |  REM 15:00")
        self.lbl_ctrl_timer.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_ctrl_timer.setStyleSheet(
            "background-color: #0F141B; border: 1px solid #262E3A; border-radius: 6px;"
            " font-size: 16px; font-weight: 800; color: #10B981; padding: 6px;"
        )
        rl.addWidget(self.lbl_ctrl_timer)

        tm_row = QHBoxLayout()
        tm_row.addWidget(QLabel("นาที:"))
        self.spin_timer_min = QSpinBox()
        self.spin_timer_min.setRange(1, 240)
        self.spin_timer_min.setValue(int(self.cfg.get("timer_minutes", 15)))
        self.spin_timer_min.valueChanged.connect(self._on_timer_min_changed)
        self.btn_tm_toggle = QPushButton("Start")
        self.btn_tm_toggle.clicked.connect(self.toggle_timer)
        btn_tm_reset = QPushButton("Reset")
        btn_tm_reset.clicked.connect(self.reset_timer)
        tm_row.addWidget(self.spin_timer_min)
        tm_row.addWidget(self.btn_tm_toggle, stretch=1)
        tm_row.addWidget(btn_tm_reset)
        rl.addLayout(tm_row)

        # Separator
        sep2 = QFrame()
        sep2.setFrameShape(QFrame.Shape.HLine)
        sep2.setStyleSheet("color: #262E3A;")
        rl.addWidget(sep2)

        # Live editable Speaker Notes
        nt_head = QHBoxLayout()
        nt_lbl = QLabel("SPEAKER NOTES (แก้ไขแล้วขึ้นจอ 3 ทันที)")
        nt_lbl.setObjectName("SectionTitle")
        nt_head.addWidget(nt_lbl)
        nt_head.addStretch(1)
        rl.addLayout(nt_head)

        self.txt_notes = QPlainTextEdit()
        self.txt_notes.setPlaceholderText("พิมพ์โน้ตผู้บรรยาย / คิวเสียง / คิวไฟ...")
        self.txt_notes.textChanged.connect(self._on_notes_edited)
        rl.addWidget(self.txt_notes, stretch=1)

        fs_row = QHBoxLayout()
        fs_row.addWidget(QLabel("ขนาดตัวอักษรจอ 3:"))
        self.sld_notes_fs = QSlider(Qt.Orientation.Horizontal)
        self.sld_notes_fs.setRange(14, 42)
        self.sld_notes_fs.setValue(int(self.cfg.get("notes_font_size", 20)))
        self.lbl_notes_fs = QLabel(f"{self.sld_notes_fs.value()} pt")
        self.sld_notes_fs.valueChanged.connect(self._on_notes_fs_changed)
        fs_row.addWidget(self.sld_notes_fs, stretch=1)
        fs_row.addWidget(self.lbl_notes_fs)
        rl.addLayout(fs_row)

        top_split.addWidget(left_panel)
        top_split.addWidget(center_panel)
        top_split.addWidget(right_panel)
        top_split.setStretchFactor(0, 26)
        top_split.setStretchFactor(1, 48)
        top_split.setStretchFactor(2, 26)
        top_split.setSizes([330, 680, 340])
        main_vbox.addWidget(top_split, stretch=1)

        # ---------------- BOTTOM: SLIDE THUMBNAIL STRIP ----------------
        strip_panel = QFrame()
        strip_panel.setObjectName("Panel")
        strip_panel.setFixedHeight(148)
        sl = QVBoxLayout(strip_panel)
        sl.setContentsMargins(8, 6, 8, 6)
        sl.setSpacing(4)

        self.lbl_strip_cap = QLabel("SLIDE STRIP  •  คีย์ลัด: ←/→/Space/PageDown เปลี่ยนสไลด์ | B จอดำ | W จอขาว | F Freeze | F5 Go Live")
        self.lbl_strip_cap.setObjectName("SectionTitle")
        sl.addWidget(self.lbl_strip_cap)

        self.slide_strip = QListWidget()
        self.slide_strip.setViewMode(QListView.ViewMode.IconMode)
        self.slide_strip.setFlow(QListView.Flow.LeftToRight)
        self.slide_strip.setWrapping(False)
        self.slide_strip.setMovement(QListView.Movement.Static)
        self.slide_strip.setResizeMode(QListView.ResizeMode.Adjust)
        self.slide_strip.setIconSize(QSize(136, 78))
        self.slide_strip.setGridSize(QSize(150, 102))
        self.slide_strip.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.slide_strip.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.slide_strip.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.slide_strip.itemClicked.connect(self._on_strip_clicked)
        sl.addWidget(self.slide_strip, stretch=1)
        main_vbox.addWidget(strip_panel)

        self.setStatusBar(QStatusBar())

    # ------------------------------------------------------------------
    # Multi-Screen Discovery & Routing
    # ------------------------------------------------------------------
    def _refresh_screens(self, initial: bool = False) -> None:
        screens = QGuiApplication.screens()
        self.cmb_prog_screen.blockSignals(True)
        self.cmb_spk_screen.blockSignals(True)
        self.cmb_prog_screen.clear()
        self.cmb_spk_screen.clear()

        for i, sc in enumerate(screens):
            g = sc.geometry()
            prim = " [Primary]" if sc == QGuiApplication.primaryScreen() else ""
            label = f"จอ {i + 1}: {sc.name()} ({g.width()}×{g.height()}){prim}"
            self.cmb_prog_screen.addItem(label, i)
            self.cmb_spk_screen.addItem(label, i)

        # Smart defaults: Mon 2 for Program, Mon 3 for Speaker (or best available)
        if len(screens) >= 3:
            def_prog, def_spk = 1, 2
        elif len(screens) == 2:
            def_prog, def_spk = 1, 0
        else:
            def_prog, def_spk = 0, 0

        if initial:
            p_name = self.cfg.get("program_screen_name", "")
            s_name = self.cfg.get("speaker_screen_name", "")
            p_idx = next((i for i, s in enumerate(screens) if s.name() == p_name), None)
            s_idx = next((i for i, s in enumerate(screens) if s.name() == s_name), None)
            if p_idx is None:
                cand = int(self.cfg.get("program_screen_idx", def_prog))
                p_idx = cand if 0 <= cand < len(screens) else def_prog
            if s_idx is None:
                cand = int(self.cfg.get("speaker_screen_idx", def_spk))
                s_idx = cand if 0 <= cand < len(screens) else def_spk
        else:
            p_idx = min(max(0, self.cmb_prog_screen.currentIndex()), max(0, len(screens) - 1))
            s_idx = min(max(0, self.cmb_spk_screen.currentIndex()), max(0, len(screens) - 1))

        if screens:
            self.cmb_prog_screen.setCurrentIndex(p_idx)
            self.cmb_spk_screen.setCurrentIndex(s_idx)

        self.cmb_prog_screen.blockSignals(False)
        self.cmb_spk_screen.blockSignals(False)

        if self.outputs_live:
            self._reposition_outputs()

    def _save_screen_prefs(self) -> None:
        screens = QGuiApplication.screens()
        pi = self.cmb_prog_screen.currentIndex()
        si = self.cmb_spk_screen.currentIndex()
        self.cfg["program_screen_idx"] = max(0, pi)
        self.cfg["speaker_screen_idx"] = max(0, si)
        self.cfg["program_screen_name"] = screens[pi].name() if 0 <= pi < len(screens) else ""
        self.cfg["speaker_screen_name"] = screens[si].name() if 0 <= si < len(screens) else ""
        save_settings(self.cfg)
        if self.outputs_live:
            self._reposition_outputs()

    def identify_screens(self) -> None:
        self._close_identify_overlays()
        for i, sc in enumerate(QGuiApplication.screens()):
            ov = IdentifyOverlayWindow(i, sc)
            ov.show()
            self._identify_windows.append(ov)
        QTimer.singleShot(2800, self._close_identify_overlays)

    def _close_identify_overlays(self) -> None:
        for ov in self._identify_windows:
            ov.close()
        self._identify_windows.clear()

    def swap_output_screens(self) -> None:
        pi = self.cmb_prog_screen.currentIndex()
        si = self.cmb_spk_screen.currentIndex()
        if pi == si:
            return
        self.cmb_prog_screen.blockSignals(True)
        self.cmb_spk_screen.blockSignals(True)
        self.cmb_prog_screen.setCurrentIndex(si)
        self.cmb_spk_screen.setCurrentIndex(pi)
        self.cmb_prog_screen.blockSignals(False)
        self.cmb_spk_screen.blockSignals(False)
        self._save_screen_prefs()
        self.statusBar().showMessage(f"สลับจอแล้ว: Output = จอ {si + 1}, Speaker = จอ {pi + 1}")

    def _reposition_outputs(self) -> None:
        screens = QGuiApplication.screens()
        if not screens:
            return
        pi = min(max(0, self.cmb_prog_screen.currentIndex()), len(screens) - 1)
        si = min(max(0, self.cmb_spk_screen.currentIndex()), len(screens) - 1)
        ontop = self.chk_ontop.isChecked()
        place_frameless_on_screen(self.program_win, screens[pi], stay_on_top=ontop)
        if si != pi:
            place_frameless_on_screen(self.speaker_win, screens[si], stay_on_top=ontop)
        else:
            # Fallback window if user only has 1 monitor connected
            self.speaker_win.setWindowFlags(Qt.WindowType.Window)
            self.speaker_win.resize(980, 620)
            self.speaker_win.show()
        self.raise_()
        self.activateWindow()
        QTimer.singleShot(120, self._refresh_all_views)

    def toggle_outputs_live(self) -> None:
        if not self.outputs_live:
            screens = QGuiApplication.screens()
            if len(screens) < 3:
                ans = QMessageBox.information(
                    self,
                    "ตรวจพบจอน้อยกว่า 3 จอ",
                    f"ขณะนี้ระบบตรวจพบ {len(screens)} จอ\n"
                    "โปรแกรมจะเปิดหน้าต่าง Output และ Speaker View ตามจอที่คุณเลือกไว้\n"
                    "(หากใช้กับ 1 จอ กด Esc เพื่อปิดหน้าต่างเต็มจอได้)",
                    QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
                )
                if ans != QMessageBox.StandardButton.Ok:
                    return
            self.outputs_live = True
            if self.live_deck_idx < 0 and self.cue_deck_idx >= 0:
                self.live_deck_idx = self.cue_deck_idx
                self.live_page_idx = self.cue_page_idx
            self._reposition_outputs()
            self.btn_go_live.setText("■  STOP OUTPUTS (ปิดจอ 2 + จอ 3)")
            self.btn_go_live.setObjectName("StopLiveBtn")
            self.btn_go_live.style().unpolish(self.btn_go_live)
            self.btn_go_live.style().polish(self.btn_go_live)
            self._refresh_all_views()
            self.statusBar().showMessage("ON AIR — ส่งสัญญาณไปจอ 2 และจอ 3 แล้ว")
        else:
            self.stop_outputs()

    def stop_outputs(self) -> None:
        self.outputs_live = False
        self.program_win.hide()
        self.speaker_win.hide()
        self.btn_go_live.setText("▶  GO LIVE  (เปิดจอ 2 + จอ 3)")
        self.btn_go_live.setObjectName("GoLiveBtn")
        self.btn_go_live.style().unpolish(self.btn_go_live)
        self.btn_go_live.style().polish(self.btn_go_live)
        self._update_tally_badges()
        self.statusBar().showMessage("ปิดสัญญาณจอ 2 และจอ 3 แล้ว")

    def _on_ontop_toggled(self, checked: bool) -> None:
        self.cfg["always_on_top"] = checked
        save_settings(self.cfg)
        if self.outputs_live:
            self._reposition_outputs()

    def _on_auto_next_toggled(self, checked: bool) -> None:
        self.cfg["auto_advance_deck"] = checked
        save_settings(self.cfg)

    def _on_fit_changed(self, mode: str) -> None:
        self.cfg["fit_mode"] = mode
        save_settings(self.cfg)
        self.program_win.canvas.set_fit_mode(mode)
        self.preview_canvas.set_fit_mode(mode)

    def _on_trans_changed(self, idx: int) -> None:
        self.cfg["transition_mode"] = "FADE" if idx == 1 else "CUT"
        save_settings(self.cfg)

    # ------------------------------------------------------------------
    # Multi-Folder Queue Management & Conversion Pipeline
    # ------------------------------------------------------------------
    def action_add_files(self) -> None:
        start_dir = self.cfg.get("last_dir", str(Path.home()))
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "เลือกไฟล์ PDF / PPT / PPTX จากโฟลเดอร์ต่างๆ",
            start_dir,
            "Presentations (*.pdf *.pptx *.ppt *.pptm *.ppsx *.pps);;PDF (*.pdf);;PowerPoint (*.pptx *.ppt *.pptm *.ppsx *.pps);;All Files (*.*)",
        )
        if files:
            self.cfg["last_dir"] = str(Path(files[0]).parent)
            save_settings(self.cfg)
            self.add_paths(files)

    def action_add_folder(self) -> None:
        start_dir = self.cfg.get("last_dir", str(Path.home()))
        folder = QFileDialog.getExistingDirectory(self, "เลือกโฟลเดอร์ (สแกนไฟล์ PDF และ PPT ทั้งหมดรวมโฟลเดอร์ย่อย)", start_dir)
        if folder:
            self.cfg["last_dir"] = folder
            save_settings(self.cfg)
            self.add_paths([folder])

    def add_paths(self, raw_paths: List[str]) -> None:
        discovered: List[Path] = []
        for rp in raw_paths:
            p = Path(rp)
            if p.is_dir():
                for child in sorted(p.rglob("*")):
                    if child.is_file() and child.suffix.lower() in SUPPORTED_EXTS:
                        # Ignore PowerPoint temp lock files (~$file.pptx)
                        if not child.name.startswith("~$"):
                            discovered.append(child)
            elif p.is_file() and p.suffix.lower() in SUPPORTED_EXTS and not p.name.startswith("~$"):
                discovered.append(p)

        if not discovered:
            self.statusBar().showMessage("ไม่พบไฟล์ PDF / PPT / PPTX ที่รองรับ")
            return

        existing = {str(Path(d.source_path).resolve()) for d in self.deck_queue}
        added_count = 0
        for fp in discovered:
            norm = str(fp.resolve())
            if norm in existing:
                continue
            item = DeckItem(source_path=norm, display_name=fp.name)
            try:
                item.cache_key = compute_file_cache_key(fp)
            except OSError:
                pass
            item.load_user_notes()
            self.deck_queue.append(item)
            existing.add(norm)
            added_count += 1
            if item.is_ppt:
                item.status = "PENDING"
                self._convert_queue.append(norm)
            else:
                self._probe_pdf_item(item)

        self._rebuild_queue_widget()
        self._kick_next_conversion()
        self._update_status_summary()

        # Auto-select first added ready deck if nothing active
        if self.cue_deck_idx < 0 and self.deck_queue:
            for i, d in enumerate(self.deck_queue):
                if d.status == "READY":
                    self._select_cue_deck(i, page_idx=0, auto_live=True)
                    break

        self.statusBar().showMessage(f"เพิ่ม {added_count} ไฟล์เข้าคิวแล้ว")

    def _probe_pdf_item(self, item: DeckItem) -> None:
        p = Path(item.source_path)
        if not p.exists():
            item.status = "MISSING"
            item.error_msg = "ไม่พบไฟล์ต้นฉบับ"
            return
        try:
            count = self.renderer.get_page_count(str(p))
            item.pdf_path = str(p)
            item.page_count = count
            item.status = "READY"
            item.converted_by = "PDF"
            item.error_msg = ""
        except Exception as exc:
            item.status = "ERROR"
            item.error_msg = str(exc)

    def _kick_next_conversion(self) -> None:
        if self._active_worker is not None:
            return
        while self._convert_queue:
            src_path = self._convert_queue.pop(0)
            item = self._find_deck_by_path(src_path)
            if item is None:
                continue
            item.status = "CONVERTING"
            self._refresh_queue_item_text(item)
            worker = DeckConvertWorker(src_path, self)
            worker.finished_ok.connect(self._on_convert_ok)
            worker.finished_err.connect(self._on_convert_err)
            worker.finished.connect(self._on_worker_finished)
            self._active_worker = worker
            self.statusBar().showMessage(f"กำลังแปลงไฟล์: {item.display_name} ...")
            worker.start()
            return

    def _on_convert_ok(self, src_path: str, pdf_path: str, notes: list, cache_key: str, engine: str) -> None:
        item = self._find_deck_by_path(src_path)
        if item is None:
            return
        item.cache_key = cache_key
        item.notes_auto = notes
        item.converted_by = engine
        item.load_user_notes()
        try:
            item.pdf_path = pdf_path
            item.page_count = self.renderer.get_page_count(pdf_path)
            item.status = "READY"
            item.error_msg = ""
        except Exception as exc:
            item.status = "ERROR"
            item.error_msg = str(exc)
        self._refresh_queue_item_text(item)
        self.statusBar().showMessage(f"พร้อมใช้งาน ({engine}): {item.display_name} ({item.page_count} สไลด์)")

        idx = self.deck_queue.index(item)
        if self.cue_deck_idx < 0 and item.status == "READY":
            self._select_cue_deck(idx, page_idx=0, auto_live=True)
        elif idx == self.cue_deck_idx:
            self._load_strip_for_deck(item)
            self._refresh_all_views()

    def _on_convert_err(self, src_path: str, err_msg: str) -> None:
        item = self._find_deck_by_path(src_path)
        if item is None:
            return
        item.status = "ERROR"
        item.error_msg = err_msg
        self._refresh_queue_item_text(item)
        LOG.error("Deck convert error [%s]: %s", item.display_name, err_msg)
        self.statusBar().showMessage(f"แปลงไฟล์ไม่สำเร็จ: {item.display_name}")

    def _on_worker_finished(self) -> None:
        self._active_worker = None
        self._kick_next_conversion()

    def _find_deck_by_path(self, src_path: str) -> Optional[DeckItem]:
        for d in self.deck_queue:
            if d.source_path == src_path:
                return d
        return None

    def _format_queue_row(self, idx: int, item: DeckItem) -> str:
        folder_hint = Path(item.source_path).parent.name
        if item.status == "READY":
            stat = f"{item.page_count}p"
            icon = "●"
        elif item.status == "CONVERTING":
            stat = "CONVERT..."
            icon = "◌"
        elif item.status == "PENDING":
            stat = "QUEUE"
            icon = "○"
        elif item.status == "MISSING":
            stat = "MISSING"
            icon = "✖"
        else:
            stat = "ERROR"
            icon = "!"
        live_mark = "  [ON AIR]" if (self.outputs_live and idx == self.live_deck_idx) else ""
        return f"{icon} {idx + 1:02d}. [{item.ext_badge}] {item.display_name} ({stat}){live_mark}\n      ↳ {folder_hint}"

    def _apply_row_color(self, lw_item: QListWidgetItem, item: DeckItem) -> None:
        color_map = {
            "READY": "#E6EDF3",
            "CONVERTING": "#00D2FF",
            "PENDING": "#9BA5B1",
            "MISSING": "#EF4444",
            "ERROR": "#F59E0B",
        }
        lw_item.setForeground(QColor(color_map.get(item.status, "#E6EDF3")))
        tip = f"{item.source_path}\nสถานะ: {item.status}"
        if item.converted_by:
            tip += f" ({item.converted_by})"
        if item.error_msg:
            tip += f"\nข้อผิดพลาด: {item.error_msg}"
        lw_item.setToolTip(tip)

    def _rebuild_queue_widget(self) -> None:
        self.queue_list.blockSignals(True)
        self.queue_list.clear()
        for idx, item in enumerate(self.deck_queue):
            lw = QListWidgetItem(self._format_queue_row(idx, item))
            lw.setData(Qt.ItemDataRole.UserRole, item.source_path)
            self._apply_row_color(lw, item)
            self.queue_list.addItem(lw)
        if 0 <= self.cue_deck_idx < self.queue_list.count():
            self.queue_list.setCurrentRow(self.cue_deck_idx)
        self.queue_list.blockSignals(False)
        self._apply_queue_filter(self.txt_filter.text())
        self._update_status_summary()

    def _refresh_queue_item_text(self, item: DeckItem) -> None:
        if item not in self.deck_queue:
            return
        idx = self.deck_queue.index(item)
        if idx < self.queue_list.count():
            lw = self.queue_list.item(idx)
            if lw is not None:
                lw.setText(self._format_queue_row(idx, item))
                self._apply_row_color(lw, item)

    def _refresh_all_queue_labels(self) -> None:
        for idx, item in enumerate(self.deck_queue):
            if idx < self.queue_list.count():
                lw = self.queue_list.item(idx)
                if lw is not None:
                    lw.setText(self._format_queue_row(idx, item))
                    self._apply_row_color(lw, item)

    def _apply_queue_filter(self, text: str) -> None:
        q = text.strip().lower()
        for i in range(self.queue_list.count()):
            lw = self.queue_list.item(i)
            if lw is None:
                continue
            sp = lw.data(Qt.ItemDataRole.UserRole) or ""
            lw.setHidden(bool(q) and q not in Path(sp).name.lower() and q not in str(sp).lower())

    def _sync_queue_from_widget(self) -> None:
        cue_path = self.deck_queue[self.cue_deck_idx].source_path if 0 <= self.cue_deck_idx < len(self.deck_queue) else None
        live_path = self.deck_queue[self.live_deck_idx].source_path if 0 <= self.live_deck_idx < len(self.deck_queue) else None
        by_path = {d.source_path: d for d in self.deck_queue}
        reordered = []
        for i in range(self.queue_list.count()):
            sp = self.queue_list.item(i).data(Qt.ItemDataRole.UserRole)
            if sp in by_path:
                reordered.append(by_path[sp])
        self.deck_queue = reordered
        self.cue_deck_idx = next((i for i, d in enumerate(self.deck_queue) if d.source_path == cue_path), -1)
        self.live_deck_idx = next((i for i, d in enumerate(self.deck_queue) if d.source_path == live_path), -1)
        self._refresh_all_queue_labels()
        self._refresh_all_views()

    def _move_selected_deck(self, delta: int) -> None:
        row = self.queue_list.currentRow()
        if row < 0:
            return
        new_row = row + delta
        if not (0 <= new_row < len(self.deck_queue)):
            return
        cue_path = self.deck_queue[self.cue_deck_idx].source_path if 0 <= self.cue_deck_idx < len(self.deck_queue) else None
        live_path = self.deck_queue[self.live_deck_idx].source_path if 0 <= self.live_deck_idx < len(self.deck_queue) else None
        self.deck_queue[row], self.deck_queue[new_row] = self.deck_queue[new_row], self.deck_queue[row]
        self.cue_deck_idx = next((i for i, d in enumerate(self.deck_queue) if d.source_path == cue_path), -1)
        self.live_deck_idx = next((i for i, d in enumerate(self.deck_queue) if d.source_path == live_path), -1)
        self._rebuild_queue_widget()
        self.queue_list.setCurrentRow(new_row)
        self._refresh_all_views()

    def _remove_selected_deck(self) -> None:
        row = self.queue_list.currentRow()
        if not (0 <= row < len(self.deck_queue)):
            return
        removed = self.deck_queue.pop(row)
        if removed.pdf_path:
            self.renderer.close_doc(removed.pdf_path)
        if self.cue_deck_idx == row:
            self.cue_deck_idx = min(row, len(self.deck_queue) - 1)
            self.cue_page_idx = 0
        elif self.cue_deck_idx > row:
            self.cue_deck_idx -= 1
        if self.live_deck_idx == row:
            self.live_deck_idx = self.cue_deck_idx
            self.live_page_idx = 0
        elif self.live_deck_idx > row:
            self.live_deck_idx -= 1
        self._rebuild_queue_widget()
        if 0 <= self.cue_deck_idx < len(self.deck_queue) and self.deck_queue[self.cue_deck_idx].status == "READY":
            self._load_strip_for_deck(self.deck_queue[self.cue_deck_idx])
        else:
            self._clear_strip()
        self._refresh_all_views()

    def _clear_queue(self) -> None:
        if not self.deck_queue:
            return
        if QMessageBox.question(self, "ล้างคิว", "ต้องการล้างไฟล์ทั้งหมดในคิวหรือไม่?") != QMessageBox.StandardButton.Yes:
            return
        self._convert_queue.clear()
        self.deck_queue.clear()
        self.renderer.close_all()
        self.cue_deck_idx = -1
        self.live_deck_idx = -1
        self.cue_page_idx = 0
        self.live_page_idx = 0
        self._rebuild_queue_widget()
        self._clear_strip()
        self._refresh_all_views()

    def _show_queue_context_menu(self, pos) -> None:
        lw = self.queue_list.itemAt(pos)
        if lw is None:
            return
        row = self.queue_list.row(lw)
        item = self.deck_queue[row]
        menu = QMenu(self)
        act_live = menu.addAction("ส่งขึ้นจอ 2 ทันที (Take Live)")
        act_reloc = menu.addAction("ระบุตำแหน่งไฟล์ใหม่ (Relocate)...")
        act_reconv = menu.addAction("แปลงไฟล์ใหม่ (Re-convert PPT)")
        act_open_dir = menu.addAction("เปิดโฟลเดอร์ต้นฉบับ")
        menu.addSeparator()
        act_del = menu.addAction("ลบออกจากคิว")
        act_reconv.setEnabled(item.is_ppt)

        chosen = menu.exec(self.queue_list.mapToGlobal(pos))
        if chosen == act_live:
            self._select_cue_deck(row, page_idx=0, auto_live=True)
        elif chosen == act_reloc:
            new_f, _ = QFileDialog.getOpenFileName(
                self,
                f"เลือกไฟล์ใหม่แทน {item.display_name}",
                self.cfg.get("last_dir", str(Path.home())),
                "Presentations (*.pdf *.pptx *.ppt *.pptm *.ppsx *.pps)",
            )
            if new_f:
                item.source_path = str(Path(new_f).resolve())
                item.display_name = Path(new_f).name
                item.pdf_path = None
                if item.is_ppt:
                    item.status = "PENDING"
                    self._convert_queue.append(item.source_path)
                    self._kick_next_conversion()
                else:
                    self._probe_pdf_item(item)
                self._refresh_queue_item_text(item)
        elif chosen == act_reconv and item.is_ppt:
            if item.cache_key:
                cp = get_cache_dir() / f"{item.cache_key}.pdf"
                if cp.exists():
                    cp.unlink(missing_ok=True)
            item.status = "PENDING"
            self._convert_queue.append(item.source_path)
            self._refresh_queue_item_text(item)
            self._kick_next_conversion()
        elif chosen == act_open_dir:
            folder = Path(item.source_path).parent
            if folder.exists():
                if sys.platform == "win32":
                    os.startfile(str(folder))  # type: ignore[attr-defined]
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", str(folder)])
                else:
                    subprocess.Popen(["xdg-open", str(folder)])
        elif chosen == act_del:
            self.queue_list.setCurrentRow(row)
            self._remove_selected_deck()

    def action_save_show(self) -> None:
        if not self.deck_queue:
            self.statusBar().showMessage("ไม่มีไฟล์ในคิวให้บันทึก")
            return
        path, _ = QFileDialog.getSaveFileName(
            self,
            "บันทึก Show Queue",
            self.cfg.get("last_queue_file") or str(Path.home() / "show_queue.json"),
            "Show Queue (*.json)",
        )
        if not path:
            return
        payload = {
            "version": 1,
            "saved_at": datetime.now().isoformat(timespec="seconds"),
            "items": [
                {"source_path": d.source_path, "display_name": d.display_name}
                for d in self.deck_queue
            ],
        }
        try:
            Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            self.cfg["last_queue_file"] = path
            save_settings(self.cfg)
            self.statusBar().showMessage(f"บันทึกคิวแล้ว: {path}")
        except Exception as exc:
            QMessageBox.warning(self, "บันทึกไม่สำเร็จ", str(exc))

    def action_load_show(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "เปิด Show Queue (.json)",
            self.cfg.get("last_queue_file") or str(Path.home()),
            "Show Queue (*.json)",
        )
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            items = data.get("items", [])
        except Exception as exc:
            QMessageBox.warning(self, "อ่านไฟล์คิวไม่สำเร็จ", str(exc))
            return

        self.deck_queue.clear()
        self._convert_queue.clear()
        self.renderer.close_all()
        self.cue_deck_idx = -1
        self.live_deck_idx = -1
        for entry in items:
            sp = entry.get("source_path", "")
            dn = entry.get("display_name", Path(sp).name)
            di = DeckItem(source_path=sp, display_name=dn)
            if not Path(sp).exists():
                di.status = "MISSING"
                di.error_msg = "ไม่พบไฟล์ (คลิกขวา → Relocate)"
            elif di.is_ppt:
                di.status = "PENDING"
                self._convert_queue.append(sp)
            else:
                self._probe_pdf_item(di)
            self.deck_queue.append(di)

        self.cfg["last_queue_file"] = path
        save_settings(self.cfg)
        self._rebuild_queue_widget()
        self._kick_next_conversion()
        for i, d in enumerate(self.deck_queue):
            if d.status == "READY":
                self._select_cue_deck(i, page_idx=0, auto_live=True)
                break
        self.statusBar().showMessage(f"โหลดคิวแล้ว: {Path(path).name} ({len(self.deck_queue)} ไฟล์)")

    def _update_status_summary(self) -> None:
        ready = sum(1 for d in self.deck_queue if d.status == "READY")
        self.lbl_qcount.setText(f"{ready}/{len(self.deck_queue)} ready")

    # ------------------------------------------------------------------
    # Cue / Live Selection & Navigation
    # ------------------------------------------------------------------
    def _on_queue_selection_changed(self) -> None:
        row = self.queue_list.currentRow()
        if not (0 <= row < len(self.deck_queue)):
            return
        if row == self.cue_deck_idx:
            return
        self._select_cue_deck(row, page_idx=0, auto_live=not self.frozen)

    def _select_cue_deck(self, deck_idx: int, page_idx: int = 0, auto_live: bool = True) -> None:
        if not (0 <= deck_idx < len(self.deck_queue)):
            return
        item = self.deck_queue[deck_idx]
        self.cue_deck_idx = deck_idx
        self.cue_page_idx = max(0, min(page_idx, max(0, item.page_count - 1)))

        if self.queue_list.currentRow() != deck_idx:
            self.queue_list.blockSignals(True)
            self.queue_list.setCurrentRow(deck_idx)
            self.queue_list.blockSignals(False)

        if item.status == "READY" and item.pdf_path:
            self._load_strip_for_deck(item)
            if auto_live and not self.frozen:
                self.live_deck_idx = self.cue_deck_idx
                self.live_page_idx = self.cue_page_idx
        else:
            self._clear_strip()
            self.statusBar().showMessage(
                f"{item.display_name}: สถานะ {item.status} {item.error_msg}"
            )
        self._refresh_all_queue_labels()
        self._refresh_all_views()

    def _take_cue_live(self) -> None:
        if not (0 <= self.cue_deck_idx < len(self.deck_queue)):
            return
        item = self.deck_queue[self.cue_deck_idx]
        if item.status != "READY":
            self.statusBar().showMessage(f"ไฟล์ {item.display_name} ยังไม่พร้อม ({item.status})")
            return
        self.frozen = False
        self.btn_freeze.setChecked(False)
        self.live_deck_idx = self.cue_deck_idx
        self.live_page_idx = self.cue_page_idx
        self._refresh_all_queue_labels()
        self._refresh_all_views()
        self.statusBar().showMessage(f"TAKE LIVE → {item.display_name} สไลด์ {self.live_page_idx + 1}")

    def _advance_slide(self, delta: int) -> None:
        if not (0 <= self.cue_deck_idx < len(self.deck_queue)):
            return
        cur = self.deck_queue[self.cue_deck_idx]
        if cur.status != "READY" or cur.page_count <= 0:
            return
        new_p = self.cue_page_idx + delta
        if 0 <= new_p < cur.page_count:
            self.cue_page_idx = new_p
            if not self.frozen:
                self.live_deck_idx = self.cue_deck_idx
                self.live_page_idx = self.cue_page_idx
            self._sync_strip_selection()
            self._refresh_all_views()
            return

        # Cross deck boundary
        if not self.chk_auto_next.isChecked():
            return
        step = 1 if delta > 0 else -1
        idx = self.cue_deck_idx + step
        while 0 <= idx < len(self.deck_queue):
            cand = self.deck_queue[idx]
            if cand.status == "READY" and cand.page_count > 0:
                target_p = 0 if step > 0 else cand.page_count - 1
                self._select_cue_deck(idx, page_idx=target_p, auto_live=not self.frozen)
                return
            idx += step

    def next_slide(self) -> None:
        self._advance_slide(1)

    def prev_slide(self) -> None:
        self._advance_slide(-1)

    def first_slide(self) -> None:
        if 0 <= self.cue_deck_idx < len(self.deck_queue):
            self.cue_page_idx = 0
            if not self.frozen:
                self.live_deck_idx = self.cue_deck_idx
                self.live_page_idx = 0
            self._sync_strip_selection()
            self._refresh_all_views()

    def last_slide(self) -> None:
        if 0 <= self.cue_deck_idx < len(self.deck_queue):
            cnt = self.deck_queue[self.cue_deck_idx].page_count
            if cnt > 0:
                self.cue_page_idx = cnt - 1
                if not self.frozen:
                    self.live_deck_idx = self.cue_deck_idx
                    self.live_page_idx = cnt - 1
                self._sync_strip_selection()
                self._refresh_all_views()

    def _on_spin_slide_entered(self) -> None:
        if not (0 <= self.cue_deck_idx < len(self.deck_queue)):
            return
        cnt = self.deck_queue[self.cue_deck_idx].page_count
        if cnt <= 0:
            return
        p = max(0, min(self.spin_slide.value() - 1, cnt - 1))
        self.cue_page_idx = p
        if not self.frozen:
            self.live_deck_idx = self.cue_deck_idx
            self.live_page_idx = p
        self._sync_strip_selection()
        self._refresh_all_views()

    def _on_strip_clicked(self, lw: QListWidgetItem) -> None:
        p = lw.data(Qt.ItemDataRole.UserRole)
        if isinstance(p, int):
            self.cue_page_idx = p
            if not self.frozen:
                self.live_deck_idx = self.cue_deck_idx
                self.live_page_idx = p
            self._refresh_all_views()

    def _sync_strip_selection(self) -> None:
        if 0 <= self.cue_page_idx < self.slide_strip.count():
            self.slide_strip.blockSignals(True)
            self.slide_strip.setCurrentRow(self.cue_page_idx)
            self.slide_strip.scrollToItem(self.slide_strip.item(self.cue_page_idx))
            self.slide_strip.blockSignals(False)

    # ------------------------------------------------------------------
    # Blackout / Whiteout / Freeze
    # ------------------------------------------------------------------
    def toggle_blackout(self) -> None:
        if self.output_mode == "BLACKOUT":
            self.output_mode = "LIVE"
        else:
            self.output_mode = "BLACKOUT"
        self.btn_blackout.setChecked(self.output_mode == "BLACKOUT")
        self.btn_whiteout.setChecked(self.output_mode == "WHITEOUT")
        self._refresh_all_views()

    def toggle_whiteout(self) -> None:
        if self.output_mode == "WHITEOUT":
            self.output_mode = "LIVE"
        else:
            self.output_mode = "WHITEOUT"
        self.btn_blackout.setChecked(self.output_mode == "BLACKOUT")
        self.btn_whiteout.setChecked(self.output_mode == "WHITEOUT")
        self._refresh_all_views()

    def toggle_freeze(self) -> None:
        self.frozen = not self.frozen
        self.btn_freeze.setChecked(self.frozen)
        if not self.frozen:
            # Unfreeze pushes current Cue straight to Live
            self.live_deck_idx = self.cue_deck_idx
            self.live_page_idx = self.cue_page_idx
            self._refresh_all_views()
            self.statusBar().showMessage("ยกเลิก Freeze — อัปเดตจอ 2 ตามสไลด์ที่เลือกแล้ว")
        else:
            self._update_tally_badges()
            self.statusBar().showMessage("FREEZE ค้างภาพจอ 2 — คุณเลือกดูสไลด์อื่นล่วงหน้าได้โดยไม่ขึ้นจอผู้ชม")

    def _effective_tally(self) -> str:
        if self.output_mode == "BLACKOUT":
            return "BLACKOUT"
        if self.output_mode == "WHITEOUT":
            return "WHITEOUT"
        if self.frozen:
            return "FROZEN"
        if self.outputs_live:
            return "LIVE"
        return "STANDBY"

    def _update_tally_badges(self) -> None:
        st = self._effective_tally()
        styles = {
            "LIVE": ("#10B981", "#052E1D", "●  ON AIR"),
            "FROZEN": ("#F59E0B", "#3B2805", "❄  FROZEN (จอ 2 ค้างอยู่)"),
            "BLACKOUT": ("#EF4444", "#3B0A0A", "■  BLACKOUT"),
            "WHITEOUT": ("#E6EDF3", "#30363D", "□  WHITEOUT"),
            "STANDBY": ("#8B949E", "#21262D", "○  STANDBY"),
        }
        fg, bg, txt = styles[st]
        self.lbl_center_state.setText(txt)
        self.lbl_center_state.setStyleSheet(
            f"color: {fg}; background-color: {bg}; border: 1px solid {fg};"
            " border-radius: 5px; padding: 3px 10px; font-size: 11px; font-weight: 800;"
        )
        self.speaker_win.set_tally(st)

    # ------------------------------------------------------------------
    # Rendering Pipeline (Cue, Next, Program Screen 2, Speaker Screen 3)
    # ------------------------------------------------------------------
    def _resolve_next_ref(self, deck_idx: int, page_idx: int) -> Tuple[Optional[DeckItem], int, str]:
        if not (0 <= deck_idx < len(self.deck_queue)):
            return None, -1, "NEXT SLIDE"
        cur = self.deck_queue[deck_idx]
        if page_idx + 1 < cur.page_count:
            return cur, page_idx + 1, f"NEXT SLIDE ({page_idx + 2} / {cur.page_count})"
        # Peek Slide 1 of next READY deck
        for j in range(deck_idx + 1, len(self.deck_queue)):
            nxt = self.deck_queue[j]
            if nxt.status == "READY" and nxt.page_count > 0:
                return nxt, 0, f"NEXT DECK: {nxt.display_name}"
        return None, -1, "END OF SHOW"

    def _refresh_all_views(self) -> None:
        self._update_tally_badges()
        use_fade = self.cmb_trans.currentIndex() == 1

        # 1. Monitor 1 Cue Preview & SpinBox
        if 0 <= self.cue_deck_idx < len(self.deck_queue):
            cue_item = self.deck_queue[self.cue_deck_idx]
            self.lbl_center_deck.setText(f"[{cue_item.ext_badge}] {cue_item.display_name}")
            self.spin_slide.blockSignals(True)
            self.spin_slide.setRange(1 if cue_item.page_count > 0 else 0, cue_item.page_count)
            self.spin_slide.setValue(self.cue_page_idx + 1 if cue_item.page_count > 0 else 0)
            self.spin_slide.blockSignals(False)
            self.lbl_total_slides.setText(f"/ {cue_item.page_count}")

            dpr = self.preview_canvas.devicePixelRatioF()
            cue_pix = (
                self.renderer.render_page(
                    cue_item.pdf_path,
                    self.cue_page_idx,
                    max(240, self.preview_canvas.width()),
                    max(160, self.preview_canvas.height()),
                    dpr=dpr,
                )
                if cue_item.status == "READY" and cue_item.pdf_path
                else None
            )
            self.preview_canvas.set_output_mode("LIVE" if self.frozen else self.output_mode)
            self.preview_canvas.set_pixmap(cue_pix, fade=False)
            self.lbl_cue_cap.setText("CUE PREVIEW (ยังไม่ขึ้นจอ 2 จนกว่าจะกด TAKE LIVE)" if self.frozen else "PROGRAM / CUE PREVIEW")
            self.preview_canvas.set_border_color("#F59E0B" if self.frozen else ("#10B981" if self.outputs_live else "#00D2FF"))

            # Cue Next preview
            nx_item, nx_p, nx_label = self._resolve_next_ref(self.cue_deck_idx, self.cue_page_idx)
            self.lbl_preview_next_cap.setText(nx_label)
            nx_pix = (
                self.renderer.render_page(
                    nx_item.pdf_path,
                    nx_p,
                    max(180, self.preview_next_canvas.width()),
                    max(120, self.preview_next_canvas.height()),
                    dpr=dpr,
                )
                if nx_item and nx_item.pdf_path
                else None
            )
            self.preview_next_canvas.set_pixmap(nx_pix, fade=False)

            # Notes editor synced to Cue slide
            self._updating_notes_editor = True
            self.txt_notes.setPlainText(cue_item.get_note(self.cue_page_idx))
            self._updating_notes_editor = False
        else:
            self.lbl_center_deck.setText("ยังไม่ได้เลือกไฟล์")
            self.spin_slide.blockSignals(True)
            self.spin_slide.setRange(0, 0)
            self.spin_slide.setValue(0)
            self.spin_slide.blockSignals(False)
            self.lbl_total_slides.setText("/ 0")
            self.preview_canvas.set_pixmap(None)
            self.preview_next_canvas.set_pixmap(None)
            self._updating_notes_editor = True
            self.txt_notes.setPlainText("")
            self._updating_notes_editor = False

        # 2. Monitor 2 Program Output (only update pixels when NOT frozen)
        self.program_win.canvas.set_output_mode(self.output_mode)
        if not self.frozen:
            self._refresh_program_output(fade=use_fade)

        # 3. Monitor 3 Speaker View (always tracks ON AIR live slide)
        self._refresh_speaker_view()

        # Idle pre-render next slide so live click is instantaneous
        QTimer.singleShot(30, self._prerender_adjacent)

    def _refresh_program_output(self, fade: bool = False) -> None:
        if not self.outputs_live or self.frozen:
            return
        if not (0 <= self.live_deck_idx < len(self.deck_queue)):
            self.program_win.canvas.set_pixmap(None, fade=False)
            return
        item = self.deck_queue[self.live_deck_idx]
        if item.status != "READY" or not item.pdf_path:
            return
        dpr = self.program_win.devicePixelRatioF()
        pix = self.renderer.render_page(
            item.pdf_path,
            self.live_page_idx,
            max(320, self.program_win.width()),
            max(200, self.program_win.height()),
            dpr=dpr,
        )
        self.program_win.canvas.set_fit_mode(self.cmb_fit.currentText())
        self.program_win.canvas.set_output_mode(self.output_mode)
        self.program_win.canvas.set_pixmap(pix, fade=fade)

    def _refresh_speaker_view(self) -> None:
        if not (0 <= self.live_deck_idx < len(self.deck_queue)):
            self.speaker_win.lbl_deck.setText("No Active Deck")
            self.speaker_win.lbl_counter.setText("Slide 0 / 0")
            self.speaker_win.cur_canvas.set_pixmap(None)
            self.speaker_win.next_canvas.set_pixmap(None)
            self.speaker_win.notes_view.setPlainText("")
            self.speaker_win.progress.setValue(0)
            return

        item = self.deck_queue[self.live_deck_idx]
        self.speaker_win.lbl_deck.setText(item.display_name)
        self.speaker_win.lbl_counter.setText(f"Slide {self.live_page_idx + 1} / {item.page_count}")
        pct = int(((self.live_page_idx + 1) / max(1, item.page_count)) * 100)
        self.speaker_win.progress.setValue(pct)

        dpr = self.speaker_win.devicePixelRatioF()
        cur_pix = (
            self.renderer.render_page(
                item.pdf_path,
                self.live_page_idx,
                max(280, self.speaker_win.cur_canvas.width()),
                max(180, self.speaker_win.cur_canvas.height()),
                dpr=dpr,
            )
            if item.pdf_path
            else None
        )
        self.speaker_win.cur_canvas.set_output_mode(self.output_mode if self.output_mode != "LIVE" else "LIVE")
        self.speaker_win.cur_canvas.set_pixmap(cur_pix, fade=False)

        nx_item, nx_p, nx_label = self._resolve_next_ref(self.live_deck_idx, self.live_page_idx)
        self.speaker_win.lbl_next_cap.setText(nx_label)
        nx_pix = (
            self.renderer.render_page(
                nx_item.pdf_path,
                nx_p,
                max(200, self.speaker_win.next_canvas.width()),
                max(140, self.speaker_win.next_canvas.height()),
                dpr=dpr,
            )
            if nx_item and nx_item.pdf_path
            else None
        )
        self.speaker_win.next_canvas.set_pixmap(nx_pix, fade=False)
        self.speaker_win.notes_view.setPlainText(item.get_note(self.live_page_idx))

    def _prerender_adjacent(self) -> None:
        if not self.outputs_live or not (0 <= self.live_deck_idx < len(self.deck_queue)):
            return
        item = self.deck_queue[self.live_deck_idx]
        if not item.pdf_path:
            return
        dpr = self.program_win.devicePixelRatioF()
        pw, ph = max(320, self.program_win.width()), max(200, self.program_win.height())
        nxt = self.live_page_idx + 1
        if nxt < item.page_count:
            self.renderer.render_page(item.pdf_path, nxt, pw, ph, dpr=dpr)
        else:
            nx_item, nx_p, _ = self._resolve_next_ref(self.live_deck_idx, self.live_page_idx)
            if nx_item and nx_item.pdf_path:
                self.renderer.render_page(nx_item.pdf_path, nx_p, pw, ph, dpr=dpr)

    # ------------------------------------------------------------------
    # Lazy Batched Slide Thumbnail Strip
    # ------------------------------------------------------------------
    def _clear_strip(self) -> None:
        self._strip_token += 1
        self._strip_pending.clear()
        self._thumb_timer.stop()
        self.slide_strip.clear()

    def _load_strip_for_deck(self, item: DeckItem) -> None:
        if not item.pdf_path or item.page_count <= 0:
            self._clear_strip()
            return
        if self._strip_pdf_path == item.pdf_path and self.slide_strip.count() == item.page_count:
            self._sync_strip_selection()
            return

        self._strip_token += 1
        self._strip_pdf_path = item.pdf_path
        self.slide_strip.clear()
        blank = QPixmap(136, 78)
        blank.fill(QColor("#1A222D"))
        blank_icon = QIcon(blank)
        for p in range(item.page_count):
            lw = QListWidgetItem(blank_icon, f"{p + 1}")
            lw.setData(Qt.ItemDataRole.UserRole, p)
            lw.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.slide_strip.addItem(lw)
        self._sync_strip_selection()
        self._strip_pending = list(range(item.page_count))
        self._thumb_timer.start()

    def _render_next_thumb_batch(self) -> None:
        if not self._strip_pending or not self._strip_pdf_path:
            self._thumb_timer.stop()
            return
        for _ in range(3):
            if not self._strip_pending:
                break
            p = self._strip_pending.pop(0)
            if p >= self.slide_strip.count():
                continue
            pix = self.renderer.render_page(self._strip_pdf_path, p, 136, 78, dpr=1.0, use_cache=False)
            if pix is not None:
                self.slide_strip.item(p).setIcon(QIcon(pix))

    # ------------------------------------------------------------------
    # Speaker Notes & Timer Controls
    # ------------------------------------------------------------------
    def _on_notes_edited(self) -> None:
        if self._updating_notes_editor:
            return
        if not (0 <= self.cue_deck_idx < len(self.deck_queue)):
            return
        item = self.deck_queue[self.cue_deck_idx]
        text = self.txt_notes.toPlainText()
        item.set_user_note(self.cue_page_idx, text)
        if self.cue_deck_idx == self.live_deck_idx and self.cue_page_idx == self.live_page_idx:
            self.speaker_win.notes_view.setPlainText(text)

    def _on_notes_fs_changed(self, val: int) -> None:
        self.lbl_notes_fs.setText(f"{val} pt")
        self.speaker_win.set_notes_font_size(val)
        self.cfg["notes_font_size"] = val
        save_settings(self.cfg)

    def _on_timer_min_changed(self, val: int) -> None:
        self.target_sec = val * 60
        self.cfg["timer_minutes"] = val
        save_settings(self.cfg)
        self._tick_timers(advance=False)

    def toggle_timer(self) -> None:
        self.timer_running = not self.timer_running
        self.btn_tm_toggle.setText("Pause" if self.timer_running else "Start")

    def reset_timer(self) -> None:
        self.timer_running = False
        self.elapsed_sec = 0
        self.target_sec = self.spin_timer_min.value() * 60
        self.btn_tm_toggle.setText("Start")
        self._tick_timers(advance=False)

    @staticmethod
    def _fmt_mmss(sec: int) -> str:
        sign = "-" if sec < 0 else ""
        s = abs(sec)
        h, r = divmod(s, 3600)
        m, r = divmod(r, 60)
        if h > 0:
            return f"{sign}{h:02d}:{m:02d}:{r:02d}"
        return f"{sign}{m:02d}:{r:02d}"

    def _tick_timers(self, advance: bool = True) -> None:
        if advance and self.timer_running:
            self.elapsed_sec += 1
        rem = self.target_sec - self.elapsed_sec
        wall = datetime.now().strftime("%H:%M:%S")
        el_s = self._fmt_mmss(self.elapsed_sec)
        rem_s = self._fmt_mmss(rem)
        col = "#EF4444" if rem < 0 or rem <= 60 else ("#F59E0B" if rem <= 300 else "#10B981")
        self.lbl_ctrl_timer.setText(f"{el_s}  |  REM {rem_s}")
        self.lbl_ctrl_timer.setStyleSheet(
            f"background-color: #0F141B; border: 1px solid #262E3A; border-radius: 6px;"
            f" font-size: 16px; font-weight: 800; color: {col}; padding: 6px;"
        )
        self.speaker_win.update_timers(wall, el_s, rem_s, rem, self.timer_running)

    # ------------------------------------------------------------------
    # Global Presenter Clicker / Keyboard Event Filter
    # ------------------------------------------------------------------
    def eventFilter(self, obj: QObject, event: QEvent) -> bool:
        if event.type() == QEvent.Type.KeyPress and isinstance(event, QKeyEvent):
            fw = QApplication.focusWidget()
            if isinstance(fw, (QLineEdit, QPlainTextEdit, QTextEdit, QAbstractSpinBox)):
                if event.key() == Qt.Key.Key_Escape:
                    fw.clearFocus()
                    return True
                return False

            mods = event.modifiers()
            no_mod = mods == Qt.KeyboardModifier.NoModifier
            key = event.key()

            if no_mod and key in (
                Qt.Key.Key_Right,
                Qt.Key.Key_Down,
                Qt.Key.Key_PageDown,
                Qt.Key.Key_Space,
            ):
                self.next_slide()
                return True
            if no_mod and key in (
                Qt.Key.Key_Left,
                Qt.Key.Key_Up,
                Qt.Key.Key_PageUp,
                Qt.Key.Key_Backspace,
            ):
                self.prev_slide()
                return True
            if no_mod and key == Qt.Key.Key_Home:
                self.first_slide()
                return True
            if no_mod and key == Qt.Key.Key_End:
                self.last_slide()
                return True
            if no_mod and not event.isAutoRepeat():
                if key == Qt.Key.Key_B:
                    self.toggle_blackout()
                    return True
                if key == Qt.Key.Key_W:
                    self.toggle_whiteout()
                    return True
                if key == Qt.Key.Key_F:
                    self.toggle_freeze()
                    return True
                if key == Qt.Key.Key_F5:
                    self.toggle_outputs_live()
                    return True
                if key == Qt.Key.Key_Return or key == Qt.Key.Key_Enter:
                    if self.frozen:
                        self._take_cue_live()
                    else:
                        self.next_slide()
                    return True
                if key == Qt.Key.Key_Escape:
                    if self.output_mode != "LIVE":
                        self.output_mode = "LIVE"
                        self.btn_blackout.setChecked(False)
                        self.btn_whiteout.setChecked(False)
                        self._refresh_all_views()
                        return True
                    if self.outputs_live:
                        self.stop_outputs()
                        return True
        return super().eventFilter(obj, event)

    # ------------------------------------------------------------------
    # Clean Shutdown
    # ------------------------------------------------------------------
    def closeEvent(self, event) -> None:  # noqa: N802
        if self.outputs_live:
            ans = QMessageBox.question(
                self,
                "ปิดโปรแกรมระหว่าง ON AIR?",
                "กำลังแสดงผลบนจอ 2 และจอ 3 อยู่ ต้องการปิดโปรแกรมหรือไม่?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
        self._thumb_timer.stop()
        self._clock_timer.stop()
        self._close_identify_overlays()
        self.program_win.close()
        self.speaker_win.close()
        if self._active_worker is not None and self._active_worker.isRunning():
            self._active_worker.wait(2000)
        self.renderer.close_all()
        event.accept()


# =============================================================================
# Entry Point & Global Exception Hook
# =============================================================================
def _install_excepthook() -> None:
    def _hook(exc_type, exc_val, exc_tb):
        msg = "".join(traceback.format_exception(exc_type, exc_val, exc_tb))
        LOG.critical("Unhandled exception:\n%s", msg)
        try:
            if QApplication.instance() is not None:
                QMessageBox.critical(None, APP_NAME, f"เกิดข้อผิดพลาดที่ไม่คาดคิด:\n{exc_val}\n\nดูรายละเอียดที่:\n{get_app_data_dir() / 'presenter.log'}")
        except Exception:
            pass
        sys.__excepthook__(exc_type, exc_val, exc_tb)

    sys.excepthook = _hook


def main() -> int:
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("RatkieTools")
    app.setWindowIcon(load_app_icon())
    _install_excepthook()

    win = MainControlWindow()
    win.show()

    # Optional CLI file args (drag files onto exe icon to open directly!)
    cli_paths = [a for a in sys.argv[1:] if Path(a).exists()]
    if cli_paths:
        QTimer.singleShot(120, lambda: win.add_paths(cli_paths))

    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
