r"""
Excel Overlay: a small always-on-top window for Windows that answers Excel
questions from screenshots, and anything else you ask about your screen.

Two tabs:

  Excel  Paste (Ctrl+V), drop, add or capture up to 8 screenshots of Excel
         questions. Analyze sends them to Claude together in one request and
         shows one card per question: the answer, the formula ready to copy
         and the cell it goes in, the menu steps, or the multiple-choice
         letter. The engine (prompt, request, parsing) is excel_qa.py, which
         sits beside this file.
  Ask    A question, with or without a screenshot of the screen
         (Ctrl+Enter), answered in a few sentences. Follow-ups remember the
         last 10 exchanges.

The window lives in the tray: Ctrl+Alt+Space shows or hides it from anywhere,
Esc hides it.

It uses your own Anthropic API key (console.anthropic.com > API Keys). With
no key, the first run asks for one and saves it for your Windows account
only, encrypted with Windows DPAPI, in %LOCALAPPDATA%\ExcelOverlay\ (where
settings.json lives too). An ANTHROPIC_API_KEY environment variable takes
priority. The tray menu can replace the saved key or forget it.

Run from the repository root, after `pip install -r requirements.txt`:

    python app/overlay.py                      start the app
    python app/overlay.py --excel-model ID     model for the Excel tab, this run only
    python app/overlay.py --self-test          offline check: no window on screen,
                                               no API call; exits 0 when it passes
    python app/overlay.py --version            print the version and exit

`--demo text|screen|excel` is a hidden test harness that drives the real UI
and makes real, billed API calls.

Nothing here ever prints or logs the API key, or the contents of an image.
"""

from __future__ import annotations

__version__ = "1.0.0"

import argparse
import base64
import html
import json
import os
import re
import sys
import threading
import time
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

# A windowed (no-console) build has no stdout or stderr: print() is
# harmless there, but .flush() on None is not.
if sys.stdout is None or sys.stderr is None:
    _null = open(os.devnull, "w")
    sys.stdout = sys.stdout or _null
    sys.stderr = sys.stderr or _null

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

MODEL = "claude-opus-5-5"        # the Ask tab's model (the Excel tab has its own menu)
MAX_TOKENS = 2000
EFFORT = "low"                   # snappy; this is an overlay, not a research run.
MAX_IMAGE_EDGE = 1568            # vision API's efficient ceiling
JPEG_QUALITY = 80
HISTORY_TURNS = 10               # rolling window: last 10 exchanges (20 messages)
CAPTURE_DELAY_MS = 180           # let the compositor finish hiding us

APP_NAME = "Excel Overlay"
WIN_W, WIN_H = 380, 520
EXCEL_H = 640                    # the Excel tab is taller: thumbnails + answers
EXCEL_WIDE_W = 1000              # ...and this wide while the screenshot preview is open

SYSTEM_PROMPT = (
    "You are a heads-up assistant living in a small always-on-top window on "
    "the user's Windows desktop. Answer in as few words as the question honestly "
    "allows — usually two or three sentences. Use short markdown when structure "
    "genuinely helps (a couple of bullets, a fenced code block); never pad with "
    "preamble, restatement, or offers of further help. When given a screenshot, "
    "answer from what is actually visible and say so plainly if something is "
    "unreadable."
)

# --------------------------------------------------------------------------
# Design tokens
# --------------------------------------------------------------------------

C_SHELL = "#191715"
C_CARD = "#1F1D1A"
C_CARD_HI = "#252220"
C_LINE = "#312C27"
C_LINE_SOFT = "#292522"
C_TEXT = "#EFEAE3"
C_MUTED = "#948B80"
C_FAINT = "#6E665D"
C_ACCENT = "#C9694B"
C_ACCENT_HI = "#DE8362"
C_DANGER = "#C4614B"
C_OK = "#7FA88A"
C_WARN = "#D7A552"               # "look at this before you trust it"

FONT_STACK = ["Segoe UI Variable Text", "Segoe UI", "Inter", "Arial"]
MONO_STACK = ["Cascadia Mono", "Consolas", "Courier New"]

R_CARD = 15
R_CTRL = 10

SCROLLBAR_QSS = (
    "QScrollBar:vertical{background:transparent;width:8px;margin:6px 2px 6px 0;}"
    "QScrollBar::handle:vertical{background:#3A342E;border-radius:4px;min-height:26px;}"
    "QScrollBar::handle:vertical:hover{background:#4C443C;}"
    "QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical{height:0;}"
    "QScrollBar::add-page:vertical,QScrollBar::sub-page:vertical{background:transparent;}"
)
MENU_QSS = (
    f"QMenu{{background:{C_CARD};color:{C_TEXT};border:1px solid {C_LINE};"
    "border-radius:9px;padding:5px;}"
    "QMenu::item{padding:6px 16px;border-radius:6px;}"
    f"QMenu::item:selected{{background:{C_CARD_HI};}}"
    f"QMenu::item:disabled{{color:{C_FAINT};}}"
    f"QMenu::separator{{height:1px;background:{C_LINE_SOFT};margin:4px 8px;}}"
)

# --------------------------------------------------------------------------
# Dependency check (fail loudly, with an actionable message)
# --------------------------------------------------------------------------

try:
    from PySide6.QtCore import (
        QEasingCurve, QEvent, QObject, QPoint, QPointF, QPropertyAnimation,
        QRectF, QRunnable, Qt, QThreadPool, QTimer, Property,
        Signal, Slot,
    )
    from PySide6.QtGui import (
        QAction, QBrush, QColor, QCursor, QFont, QGuiApplication,
        QIcon, QImage, QImageReader, QKeySequence, QLinearGradient, QPainter,
        QPainterPath, QPen, QPixmap, QShortcut, QTextOption,
    )
    from PySide6.QtWidgets import (
        QApplication, QFileDialog, QFrame, QGraphicsDropShadowEffect,
        QHBoxLayout, QLabel, QLineEdit, QMenu, QPlainTextEdit, QScrollArea,
        QSizePolicy, QStackedWidget, QSystemTrayIcon, QTextBrowser,
        QVBoxLayout, QWidget,
    )
except ImportError:  # pragma: no cover
    sys.stderr.write(
        "PySide6 is not installed.\n"
        "  python -m pip install -r requirements.txt\n"
    )
    raise

try:
    import mss                   # only to learn that it is installed;
    del mss                      # grab_primary imports it when it captures
    HAVE_MSS = True
except Exception:
    HAVE_MSS = False

try:
    import anthropic
except ImportError:  # pragma: no cover
    sys.stderr.write("The `anthropic` package is not installed.\n")
    raise

# excel_qa.py sits beside this file. `python app/overlay.py` already puts
# this folder on sys.path, `python -P` / `-I` do not; a frozen build bundles it.
if not getattr(sys, "frozen", False):
    _here = os.path.dirname(os.path.abspath(__file__))
    if _here not in sys.path:
        sys.path.insert(0, _here)

import excel_qa as xl            # Excel tab engine: limits, prompt, request, parsing (no Qt)


# --------------------------------------------------------------------------
# Credentials
#
# The key is the user's own, looked up in this order:
#   1. ANTHROPIC_API_KEY in this process's environment;
#   2. the key this app saved (tray: Set API key…), encrypted with Windows
#      DPAPI for the current Windows account, in %LOCALAPPDATA%\ExcelOverlay;
#   3. ANTHROPIC_API_KEY in the Windows user environment (HKCU\Environment),
#      read only, so a key set with `setx` keeps working.
# The app never writes the environment: a key put there would silently change
# every other program that reads ANTHROPIC_API_KEY. The key is never printed,
# logged, shown, or written anywhere in plain text.
# --------------------------------------------------------------------------

KEY_PATH = xl.DATA_DIR / "api_key.bin"
_KEY_ENTROPY = b"Excel Overlay API key"     # ties the encrypted blob to this app


def _dpapi(data: bytes, protect: bool) -> bytes:
    """CryptProtectData / CryptUnprotectData for the current Windows user,
    through ctypes (no extra dependency). Raises OSError on failure."""
    import ctypes
    from ctypes import wintypes

    class Blob(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD),
                    ("pbData", ctypes.POINTER(ctypes.c_char))]

    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    fn = crypt32.CryptProtectData if protect else crypt32.CryptUnprotectData
    fn.argtypes = [ctypes.POINTER(Blob), ctypes.c_void_p, ctypes.POINTER(Blob),
                   ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD,
                   ctypes.POINTER(Blob)]
    fn.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    def blob(raw: bytes) -> tuple:
        buf = ctypes.create_string_buffer(raw, len(raw))
        return Blob(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf

    src, src_buf = blob(data)
    entropy, _entropy_buf = blob(_KEY_ENTROPY)
    out = Blob()
    ui_forbidden = 0x1                          # CRYPTPROTECT_UI_FORBIDDEN
    try:
        if not fn(ctypes.byref(src), None, ctypes.byref(entropy), None, None,
                  ui_forbidden, ctypes.byref(out)):
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            return ctypes.string_at(out.pbData, out.cbData)
        finally:
            kernel32.LocalFree(ctypes.cast(out.pbData, ctypes.c_void_p))
    finally:
        ctypes.memset(src_buf, 0, len(data))    # our copy of the plain text


def _saved_key() -> Optional[str]:
    """The key this app saved, decrypted, or None."""
    if sys.platform != "win32":
        return None
    try:
        sealed = KEY_PATH.read_bytes()
    except OSError:
        return None
    try:
        value = _dpapi(sealed, protect=False).decode("utf-8").strip()
    except (OSError, UnicodeDecodeError):
        return None          # another account's file, or damaged: treat as absent
    return value or None


def save_api_key(value: str) -> None:
    """Encrypt the key for this Windows account and save it. Raises OSError."""
    if sys.platform != "win32":
        raise OSError("saving the key needs Windows")
    sealed = _dpapi(value.encode("utf-8"), protect=True)
    KEY_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp = KEY_PATH.with_suffix(".bin.tmp")
    tmp.write_bytes(sealed)
    os.replace(tmp, KEY_PATH)


def forget_saved_key() -> bool:
    """Remove the saved key file, overwriting it first. True if there was one.
    Raises OSError if it exists and can't be removed."""
    try:
        size = KEY_PATH.stat().st_size
    except OSError:
        return False
    try:
        with open(KEY_PATH, "r+b") as fh:
            fh.write(b"\0" * size)
            fh.flush()
            os.fsync(fh.fileno())
    except OSError:
        pass
    KEY_PATH.unlink()
    return True


def _user_env_key() -> Optional[str]:
    """ANTHROPIC_API_KEY from the Windows user environment. Read only."""
    if sys.platform != "win32":
        return None
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment") as h:
            value, _ = winreg.QueryValueEx(h, "ANTHROPIC_API_KEY")
    except OSError:
        return None
    return value.strip() if isinstance(value, str) and value.strip() else None


def api_key() -> Optional[str]:
    """The key to use, in the order above. Never printed."""
    return (os.environ.get("ANTHROPIC_API_KEY", "").strip()
            or _saved_key() or _user_env_key() or None)


# --------------------------------------------------------------------------
# Markdown -> Qt rich text
#
# QTextBrowser ignores document stylesheets set before setMarkdown(), so we
# render to HTML ourselves with inline styles. Small, predictable, no deps.
# --------------------------------------------------------------------------

_CODE_STYLE = (
    f"background:#16140F;border:1px solid {C_LINE};border-radius:8px;"
    f"color:#E6DFD4;font-family:'Cascadia Mono','Consolas',monospace;"
    f"font-size:11px;"
)
_INLINE_CODE = (
    # Kept a notch smaller than body text: a same-size mono chip makes every
    # line that contains one taller than its neighbours, and the paragraph
    # leading visibly desyncs from the bullet leading.
    "background:#2C2723;color:#E9C6A9;"
    "font-family:'Cascadia Mono','Consolas',monospace;font-size:10px;"
)


def _inline(text: str) -> str:
    """Escape, then apply inline markdown. Code spans are protected first."""
    spans: list[str] = []

    def stash(m: re.Match) -> str:
        spans.append(m.group(1))
        return f"\x00{len(spans) - 1}\x00"

    text = re.sub(r"`([^`]+)`", stash, text)
    text = html.escape(text, quote=False)
    text = re.sub(r"\*\*\*(.+?)\*\*\*", r"<b><i>\1</i></b>", text)
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"(?<![\w*])\*([^*\n]+)\*(?![\w*])", r"<i>\1</i>", text)
    text = re.sub(r"(?<![\w_])_([^_\n]+)_(?![\w_])", r"<i>\1</i>", text)
    text = re.sub(r"~~(.+?)~~", r"<s>\1</s>", text)
    text = re.sub(
        r"\[([^\]]+)\]\(([^)\s]+)\)",
        rf'<a href="\2" style="color:{C_ACCENT};text-decoration:none;">\1</a>',
        text,
    )

    def unstash(m: re.Match) -> str:
        code = html.escape(spans[int(m.group(1))], quote=False)
        return f'<code style="{_INLINE_CODE}">&nbsp;{code}&nbsp;</code>'

    return re.sub(r"\x00(\d+)\x00", unstash, text)


def md_to_html(src: str) -> str:
    """A deliberately small markdown subset: fences, headings, lists, quotes,
    rules, and inline emphasis/links/code."""
    out: list[str] = []
    lines = src.replace("\r\n", "\n").split("\n")
    i = 0
    list_kind: Optional[str] = None

    def close_list() -> None:
        nonlocal list_kind
        if list_kind:
            out.append(f"</{list_kind}>")
            list_kind = None

    while i < len(lines):
        line = lines[i]

        fence = re.match(r"^\s*```(\w*)\s*$", line)
        if fence:
            close_list()
            i += 1
            buf: list[str] = []
            while i < len(lines) and not re.match(r"^\s*```\s*$", lines[i]):
                buf.append(lines[i])
                i += 1
            i += 1
            body = html.escape("\n".join(buf), quote=False).replace("\n", "<br/>")
            out.append(
                f'<div style="{_CODE_STYLE}padding:9px 11px;margin:8px 0;">'
                f"{body or '&nbsp;'}</div>"
            )
            continue

        if not line.strip():
            close_list()
            i += 1
            continue

        if re.match(r"^\s*([-*_])\s*\1\s*\1[\s\-*_]*$", line):
            close_list()
            out.append(
                f'<div style="border-top:1px solid {C_LINE};margin:11px 0;"></div>'
            )
            i += 1
            continue

        head = re.match(r"^(#{1,4})\s+(.*)$", line)
        if head:
            close_list()
            level = len(head.group(1))
            size = {1: 15, 2: 14, 3: 13, 4: 12}[level]
            out.append(
                f'<div style="font-size:{size}px;font-weight:600;color:{C_TEXT};'
                f'margin:11px 0 4px 0;">{_inline(head.group(2))}</div>'
            )
            i += 1
            continue

        quote = re.match(r"^\s*>\s?(.*)$", line)
        if quote:
            close_list()
            out.append(
                f'<div style="border-left:2px solid {C_ACCENT};padding-left:9px;'
                f'color:{C_MUTED};margin:6px 0;">{_inline(quote.group(1))}</div>'
            )
            i += 1
            continue

        bullet = re.match(r"^\s*[-*+]\s+(.*)$", line)
        if bullet:
            if list_kind != "ul":
                close_list()
                out.append('<ul style="margin:4px 0 4px 0;">')
                list_kind = "ul"
            out.append(
                f'<li style="margin:1px 0;line-height:142%;">'
                f"{_inline(bullet.group(1))}</li>"
            )
            i += 1
            continue

        num = re.match(r"^\s*\d+[.)]\s+(.*)$", line)
        if num:
            if list_kind != "ol":
                close_list()
                out.append('<ol style="margin:4px 0 4px 0;">')
                list_kind = "ol"
            out.append(
                f'<li style="margin:1px 0;line-height:142%;">'
                f"{_inline(num.group(1))}</li>"
            )
            i += 1
            continue

        close_list()
        para: list[str] = []
        while i < len(lines) and lines[i].strip() and not re.match(
            r"^\s*(```|#{1,4}\s|>|[-*+]\s|\d+[.)]\s)", lines[i]
        ):
            para.append(lines[i].strip())
            i += 1
        out.append(
            f'<div style="margin:0 0 8px 0;line-height:150%;">'
            f'{_inline(" ".join(para))}</div>'
        )

    close_list()
    body = "\n".join(out)
    return (
        f'<div style="color:{C_TEXT};font-size:12px;line-height:150%;">'
        f"{body}</div>"
    )


# --------------------------------------------------------------------------
# Screen capture
# --------------------------------------------------------------------------

def grab_primary() -> Optional[QImage]:
    """Full primary monitor as a QImage. mss gives BGRA; on little-endian
    Windows that maps directly onto QImage.Format_RGB32."""
    if not HAVE_MSS:
        return None
    try:
        import mss as _mss
        factory = getattr(_mss, "MSS", None) or _mss.mss  # mss>=10 renamed it
        with factory() as sct:
            mon = sct.monitors[1]  # [0] is the virtual union of all screens
            shot = sct.grab(mon)
            img = QImage(
                bytes(shot.bgra), shot.width, shot.height,
                shot.width * 4, QImage.Format_RGB32,
            )
            return img.copy()  # detach from the buffer we're about to free
    except Exception:
        traceback.print_exc()
        return None


def image_to_jpeg_b64(img: QImage, max_edge: int = MAX_IMAGE_EDGE) -> tuple[str, int, int]:
    """Downscale to the vision API's efficient ceiling, encode JPEG, base64."""
    from PySide6.QtCore import QBuffer

    if max(img.width(), img.height()) > max_edge:
        img = img.scaled(
            max_edge, max_edge,
            Qt.KeepAspectRatio, Qt.SmoothTransformation,
        )
    buf = QBuffer()
    buf.open(QBuffer.WriteOnly)
    if not img.save(buf, "JPEG", JPEG_QUALITY):
        raise RuntimeError("Qt could not encode JPEG (imageformats plugin missing?)")
    data = bytes(buf.data())
    buf.close()
    return base64.standard_b64encode(data).decode("ascii"), img.width(), img.height()


def encode_screenshot(img: QImage, label: str = "") -> "xl.EncodedImage":
    """Encode one screenshot for the Excel tab.

    Different trade-off from image_to_jpeg_b64 on purpose. A spreadsheet is
    small text and thin gridlines, and one misread cell reference makes the
    whole answer wrong — so this keeps the image lossless (PNG) and lets it go
    up to the vision API's high-res ceiling. JPEG only if the PNG is heavy.
    Runs on the worker thread; the pixels never touch the disk.
    """
    from PySide6.QtCore import QBuffer

    if max(img.width(), img.height()) > xl.MAX_EDGE:
        img = img.scaled(
            xl.MAX_EDGE, xl.MAX_EDGE,
            Qt.KeepAspectRatio, Qt.SmoothTransformation,
        )

    def encode(source: QImage, fmt: str, quality: int = -1) -> bytes:
        buf = QBuffer()
        buf.open(QBuffer.WriteOnly)
        ok = source.save(buf, fmt, quality)
        data = bytes(buf.data())
        buf.close()
        if not ok or not data:
            raise RuntimeError(f"Qt could not encode {fmt} (imageformats plugin missing?)")
        return data

    data, media = encode(img, "PNG"), "image/png"
    if len(data) > xl.PNG_CAP_BYTES:
        flat = img
        if img.hasAlphaChannel():           # JPEG has no alpha: flatten onto white
            flat = QImage(img.size(), QImage.Format_RGB32)
            flat.fill(QColor("#FFFFFF"))
            painter = QPainter(flat)
            painter.drawImage(0, 0, img)
            painter.end()
        for quality in (90, 80, 65):
            data = encode(flat, "JPEG", quality)
            if len(data) <= xl.PNG_CAP_BYTES:
                break
        media = "image/jpeg"
    return xl.EncodedImage(
        base64.standard_b64encode(data).decode("ascii"),
        media, img.width(), img.height(), len(data), label,
    )


# --------------------------------------------------------------------------
# Requests (they run on the thread pool, off the UI thread)
# --------------------------------------------------------------------------

@dataclass
class AskJob:
    question: str
    image_b64: Optional[str]
    history: list


class WorkerSignals(QObject):
    delta = Signal(str)
    done = Signal(str, float, str)   # text, seconds, transport label
    failed = Signal(str)


class AskWorker(QRunnable):
    def __init__(self, job: AskJob, client_factory: Callable[[], "anthropic.Anthropic"]):
        super().__init__()
        self.job = job
        self.client_factory = client_factory
        self.signals = WorkerSignals()

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        try:
            content: list = []
            if self.job.image_b64:
                content.append({
                    "type": "image",
                    "source": {
                        "type": "base64",
                        "media_type": "image/jpeg",
                        "data": self.job.image_b64,
                    },
                })
            content.append({"type": "text", "text": self.job.question})
            messages = self.job.history + [{"role": "user", "content": content}]

            # No `thinking` parameter: the model decides, and effort sets how hard.
            kwargs = dict(
                model=MODEL,
                max_tokens=MAX_TOKENS,
                system=SYSTEM_PROMPT,
                output_config={"effort": EFFORT},
                messages=messages,
            )
            client = self.client_factory()
            chunks: list[str] = []
            fallback = xl.supports_fallback(MODEL)
            try:
                final = self._stream(client, kwargs, fallback, chunks)
            except anthropic.BadRequestError as exc:
                # As on the Excel tab: if the fallback option itself is what the
                # API objected to, the plain request is still a good request.
                if fallback and not chunks and "fallback" in str(exc).lower():
                    final = self._stream(client, kwargs, False, chunks)
                else:
                    raise
            except TypeError as exc:
                # An older anthropic package that doesn't know `fallbacks` yet.
                if fallback and not chunks and "fallbacks" in str(exc):
                    final = self._stream(client, kwargs, False, chunks)
                else:
                    raise

            text = "".join(chunks).strip()
            refused = getattr(final, "stop_reason", None) == "refusal"
            if not text:
                text = ("_(Claude declined to answer that one.)_" if refused
                        else "_(empty response)_")
            elif refused:
                text += "\n\n_(Claude stopped partway and declined to finish.)_"
            served = str(getattr(final, "model", "") or MODEL)
            label = ("API" if served.startswith(MODEL)
                     else f"answered by {xl.short_model(served)}")
            self.signals.done.emit(text, time.perf_counter() - started, label)

        except Exception as exc:  # noqa: BLE001 — surfaced in the UI, not swallowed
            self.signals.failed.emit(f"{type(exc).__name__}: {exc}")

    def _stream(self, client, kwargs: dict, with_fallback: bool, chunks: list):
        """One streamed request, in the same shape excel_qa sends: with the
        server-side refusal fallback where the model supports it (a declined
        request is re-run on another model instead of failing)."""
        if with_fallback:
            manager = client.beta.messages.stream(
                betas=[xl.FALLBACK_BETA], fallbacks="default", **kwargs)
        else:
            manager = client.messages.stream(**kwargs)
        with manager as stream:
            for piece in stream.text_stream:
                if piece:
                    chunks.append(piece)
                    self.signals.delta.emit(piece)
            return stream.get_final_message()


class ExcelSignals(QObject):
    # Every signal carries the job's token, so a cancelled or superseded run
    # that finishes late is ignored instead of overwriting the screen.
    phase = Signal(int, str)
    done = Signal(int, object)           # token, xl.Analysis
    failed = Signal(int, str, bool)      # token, message, retryable


class ExcelWorker(QRunnable):
    """The Excel tab's 'backend': encodes the screenshots and makes the one
    multimodal request, off the UI thread. The API key is read here, inside
    the process, by the same client factory Ask uses — it is never in the
    window, in settings.json, or in anything this prints."""

    def __init__(self, token: int, shots: list, context: str, model: str,
                 client_factory: Callable[[], "anthropic.Anthropic"]):
        super().__init__()
        self.token = token
        self.shots = shots               # [(QImage, label)], in the user's order
        self.context = context
        self.model = model
        self.client_factory = client_factory
        self.cancel = threading.Event()
        self.signals = ExcelSignals()

    @Slot()
    def run(self) -> None:
        try:
            images = [encode_screenshot(img, label) for img, label in self.shots]
            if self.cancel.is_set():
                return
            self.signals.phase.emit(self.token, "sent")
            result = xl.analyze(
                self.client_factory(), self.model, images, self.context,
                on_phase=lambda p: self.signals.phase.emit(self.token, p),
                cancel=self.cancel,
            )
            self.signals.done.emit(self.token, result)
        except xl.Cancelled:
            pass
        except xl.AnalysisError as exc:
            self.signals.failed.emit(self.token, str(exc), exc.retryable)
        except RuntimeError as exc:      # no API key, or Qt couldn't encode
            self.signals.failed.emit(self.token, str(exc)[:300], False)
        except Exception as exc:  # noqa: BLE001 — surfaced in the UI, not swallowed
            self.signals.failed.emit(
                self.token, f"{type(exc).__name__}: {str(exc)[:260]}", True)


# --------------------------------------------------------------------------
# Painted chrome
# --------------------------------------------------------------------------

def app_icon(size: int = 64) -> QIcon:
    """Rounded clay tile with a spark. Drawn, so there is no asset to lose."""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)

    grad = QLinearGradient(0, 0, 0, size)
    grad.setColorAt(0.0, QColor(C_ACCENT_HI))
    grad.setColorAt(1.0, QColor(C_ACCENT))
    p.setBrush(QBrush(grad))
    p.setPen(Qt.NoPen)
    p.drawRoundedRect(QRectF(0, 0, size, size), size * 0.26, size * 0.26)

    c = size / 2.0
    pen = QPen(QColor("#20160F"))
    pen.setCapStyle(Qt.RoundCap)
    long_r, short_r = size * 0.30, size * 0.19

    pen.setWidthF(max(1.4, size * 0.105))
    p.setPen(pen)
    p.drawLine(QPointF(c, c - long_r), QPointF(c, c + long_r))
    p.drawLine(QPointF(c - long_r, c), QPointF(c + long_r, c))

    pen.setWidthF(max(1.1, size * 0.075))
    p.setPen(pen)
    d = short_r * 0.72
    p.drawLine(QPointF(c - d, c - d), QPointF(c + d, c + d))
    p.drawLine(QPointF(c - d, c + d), QPointF(c + d, c - d))
    p.end()

    icon = QIcon()
    for s in (16, 24, 32, 48, 64):
        icon.addPixmap(pm.scaled(s, s, Qt.KeepAspectRatio, Qt.SmoothTransformation))
    if size > 64:                    # the exe's icon and the README logo ask for 256+
        icon.addPixmap(pm)
    return icon


class StatusDot(QWidget):
    """Idle dot / breathing accent while busy / red on error."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(9, 9)
        self._pulse = 0.0
        self._state = "idle"
        self._anim = QPropertyAnimation(self, b"pulse", self)
        self._anim.setDuration(1100)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.setEasingCurve(QEasingCurve.InOutSine)
        self._anim.setLoopCount(-1)

    def get_pulse(self) -> float:
        return self._pulse

    def set_pulse(self, v: float) -> None:
        self._pulse = v
        self.update()

    pulse = Property(float, get_pulse, set_pulse)

    def set_state(self, state: str) -> None:
        self._state = state
        self._anim.stop()
        self._pulse = 0.0
        if state == "busy":
            self._anim.start()
        self.update()

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        base = {
            "idle": QColor(C_FAINT),
            "busy": QColor(C_ACCENT),
            "ok": QColor(C_OK),
            "error": QColor(C_DANGER),
        }.get(self._state, QColor(C_FAINT))
        if self._state == "busy":
            t = abs(self._pulse * 2 - 1)
            halo = QColor(base)
            halo.setAlphaF(0.16 + 0.26 * (1 - t))
            p.setBrush(halo)
            p.setPen(Qt.NoPen)
            r = 4.5 + 4.0 * (1 - t)
            p.drawEllipse(QPointF(4.5, 4.5), r, r)
            base.setAlphaF(0.65 + 0.35 * (1 - t))
        p.setBrush(base)
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(4.5, 4.5), 2.7, 2.7)
        p.end()


class ProgressLine(QWidget):
    """Indeterminate 2px accent sweep under the header."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(2)
        self._pos = 0.0
        self._on = False
        self._anim = QPropertyAnimation(self, b"pos", self)
        self._anim.setDuration(1250)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.setEasingCurve(QEasingCurve.InOutQuad)
        self._anim.setLoopCount(-1)

    def get_pos(self) -> float:
        return self._pos

    def set_pos(self, v: float) -> None:
        self._pos = v
        self.update()

    pos = Property(float, get_pos, set_pos)

    def start(self) -> None:
        self._on = True
        self._anim.start()
        self.update()

    def stop(self) -> None:
        self._on = False
        self._anim.stop()
        self.update()

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        w, h = self.width(), self.height()
        p.fillRect(0, 0, w, h, QColor(C_LINE_SOFT))
        if not self._on:
            p.end()
            return
        seg = w * 0.34
        x = -seg + (w + seg) * self._pos
        grad = QLinearGradient(x, 0, x + seg, 0)
        transparent = QColor(C_ACCENT)
        transparent.setAlpha(0)
        grad.setColorAt(0.0, transparent)
        grad.setColorAt(0.5, QColor(C_ACCENT))
        grad.setColorAt(1.0, transparent)
        p.fillRect(QRectF(x, 0, seg, h), QBrush(grad))
        p.end()


class PillButton(QWidget):
    """Self-painted button so hover/press can actually animate (Qt stylesheets
    can't). Optional painted glyph, no image assets."""

    clicked = Signal()

    def __init__(self, text: str, glyph: str = "", primary: bool = False,
                 parent=None):
        super().__init__(parent)
        self.text = text
        self.glyph = glyph
        self.primary = primary
        self._hover = 0.0
        self._press = 0.0
        self._enabled = True
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(34)
        self.setAttribute(Qt.WA_Hover, True)
        f = QFont(FONT_STACK[0], 9)
        f.setFamilies(FONT_STACK)
        f.setWeight(QFont.DemiBold if primary else QFont.Medium)
        self.setFont(f)
        self._a_hover = QPropertyAnimation(self, b"hoverT", self)
        self._a_hover.setDuration(150)
        self._a_hover.setEasingCurve(QEasingCurve.OutCubic)
        self._a_press = QPropertyAnimation(self, b"pressT", self)
        self._a_press.setDuration(90)
        self._a_press.setEasingCurve(QEasingCurve.OutCubic)

    # animated properties -------------------------------------------------
    def get_hover(self) -> float:
        return self._hover

    def set_hover(self, v: float) -> None:
        self._hover = v
        self.update()

    hoverT = Property(float, get_hover, set_hover)

    def get_press(self) -> float:
        return self._press

    def set_press(self, v: float) -> None:
        self._press = v
        self.update()

    pressT = Property(float, get_press, set_press)

    # behaviour -----------------------------------------------------------
    def setEnabled(self, ok: bool) -> None:  # noqa: N802 (Qt casing)
        self._enabled = ok
        super().setEnabled(ok)
        self.setCursor(Qt.PointingHandCursor if ok else Qt.ArrowCursor)
        if not ok:
            self._a_hover.stop()
            self.set_hover(0.0)
        self.update()

    def _animate(self, anim: QPropertyAnimation, target: float) -> None:
        anim.stop()
        anim.setStartValue(anim.targetObject().property(anim.propertyName().data().decode()))
        anim.setEndValue(target)
        anim.start()

    def enterEvent(self, _e) -> None:
        if self._enabled:
            self._animate(self._a_hover, 1.0)

    def leaveEvent(self, _e) -> None:
        self._animate(self._a_hover, 0.0)

    def mousePressEvent(self, e) -> None:
        if self._enabled and e.button() == Qt.LeftButton:
            self._animate(self._a_press, 1.0)

    def mouseReleaseEvent(self, e) -> None:
        self._animate(self._a_press, 0.0)
        if self._enabled and e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.clicked.emit()

    # painting ------------------------------------------------------------
    @staticmethod
    def _lerp(a: QColor, b: QColor, t: float) -> QColor:
        return QColor(
            int(a.red() + (b.red() - a.red()) * t),
            int(a.green() + (b.green() - a.green()) * t),
            int(a.blue() + (b.blue() - a.blue()) * t),
            int(a.alpha() + (b.alpha() - a.alpha()) * t),
        )

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        squash = 0.6 * self._press
        r.adjust(squash, squash, -squash, -squash)

        if not self._enabled:
            bg, fg, border = QColor("#221F1C"), QColor(C_FAINT), QColor(C_LINE_SOFT)
        elif self.primary:
            bg = self._lerp(QColor(C_ACCENT), QColor(C_ACCENT_HI), self._hover)
            bg = self._lerp(bg, QColor("#B85F44"), self._press)
            fg, border = QColor("#1A120C"), QColor(0, 0, 0, 0)
        else:
            bg = self._lerp(QColor(C_CARD_HI), QColor("#2F2A26"), self._hover)
            bg = self._lerp(bg, QColor("#221E1B"), self._press)
            fg = self._lerp(QColor(C_MUTED), QColor(C_TEXT), self._hover)
            border = self._lerp(QColor(C_LINE), QColor("#3E3730"), self._hover)

        p.setBrush(bg)
        p.setPen(QPen(border, 1) if border.alpha() else Qt.NoPen)
        p.drawRoundedRect(r, R_CTRL, R_CTRL)

        metrics = self.fontMetrics()
        tw = metrics.horizontalAdvance(self.text)
        gw = 15 if self.glyph else 0
        total = tw + gw
        x = r.center().x() - total / 2
        cy = r.center().y()

        if self.glyph:
            self._draw_glyph(p, QPointF(x + 5.5, cy), fg)
            x += gw

        p.setPen(fg)
        p.drawText(
            QRectF(x, r.top(), tw + 2, r.height()),
            Qt.AlignVCenter | Qt.AlignLeft, self.text,
        )
        p.end()

    def _draw_glyph(self, p: QPainter, c: QPointF, color: QColor) -> None:
        pen = QPen(color, 1.35)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        if self.glyph == "screen":
            p.drawRoundedRect(QRectF(c.x() - 5.5, c.y() - 4.5, 11, 8), 1.6, 1.6)
            p.drawLine(QPointF(c.x() - 2.5, c.y() + 5.5), QPointF(c.x() + 2.5, c.y() + 5.5))
            p.drawLine(QPointF(c.x(), c.y() + 3.5), QPointF(c.x(), c.y() + 5.5))
        elif self.glyph == "stop":
            p.setPen(Qt.NoPen)
            p.setBrush(color)
            p.drawRoundedRect(QRectF(c.x() - 3.8, c.y() - 3.8, 7.6, 7.6), 1.6, 1.6)
        elif self.glyph == "send":
            path = QPainterPath()
            path.moveTo(c.x() - 4.5, c.y() - 4.0)
            path.lineTo(c.x() + 4.5, c.y())
            path.lineTo(c.x() - 4.5, c.y() + 4.0)
            path.lineTo(c.x() - 2.6, c.y())
            path.closeSubpath()
            p.setBrush(color)
            p.setPen(Qt.NoPen)
            p.drawPath(path)


class IconButton(QWidget):
    """Small circular header control (minimise / close)."""

    clicked = Signal()

    def __init__(self, kind: str, parent=None):
        super().__init__(parent)
        self.kind = kind
        self._hover = 0.0
        self.setFixedSize(22, 22)
        self.setCursor(Qt.PointingHandCursor)
        self.setAttribute(Qt.WA_Hover, True)
        self._anim = QPropertyAnimation(self, b"hoverT", self)
        self._anim.setDuration(130)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)

    def get_hover(self) -> float:
        return self._hover

    def set_hover(self, v: float) -> None:
        self._hover = v
        self.update()

    hoverT = Property(float, get_hover, set_hover)

    def enterEvent(self, _e) -> None:
        self._anim.stop()
        self._anim.setStartValue(self._hover)
        self._anim.setEndValue(1.0)
        self._anim.start()

    def leaveEvent(self, _e) -> None:
        self._anim.stop()
        self._anim.setStartValue(self._hover)
        self._anim.setEndValue(0.0)
        self._anim.start()

    def mouseReleaseEvent(self, e) -> None:
        if e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.clicked.emit()

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        if self._hover > 0.01:
            bg = QColor(C_DANGER if self.kind == "close" else "#3A3430")
            bg.setAlphaF(0.16 + 0.5 * self._hover if self.kind == "close" else 0.9 * self._hover)
            p.setBrush(bg)
            p.setPen(Qt.NoPen)
            p.drawEllipse(QRectF(1, 1, 20, 20))
        col = QColor(C_TEXT) if self._hover > 0.4 else QColor(C_MUTED)
        pen = QPen(col, 1.4)
        pen.setCapStyle(Qt.RoundCap)
        p.setPen(pen)
        c = QPointF(11, 11)
        if self.kind == "close":
            p.drawLine(QPointF(c.x() - 3.6, c.y() - 3.6), QPointF(c.x() + 3.6, c.y() + 3.6))
            p.drawLine(QPointF(c.x() - 3.6, c.y() + 3.6), QPointF(c.x() + 3.6, c.y() - 3.6))
        else:
            p.drawLine(QPointF(c.x() - 4.0, c.y()), QPointF(c.x() + 4.0, c.y()))
        p.end()


class TitleBar(QWidget):
    """Drag handle + identity + window controls."""

    def __init__(self, window: "OverlayWindow"):
        super().__init__(window)
        self.win = window
        self._drag_from: Optional[QPoint] = None
        self._grip = 0.0
        self.setFixedHeight(42)
        self.setCursor(Qt.SizeAllCursor)
        self.setAttribute(Qt.WA_Hover, True)
        self._grip_anim = QPropertyAnimation(self, b"gripT", self)
        self._grip_anim.setDuration(160)
        self._grip_anim.setEasingCurve(QEasingCurve.OutCubic)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(13, 8, 8, 0)
        lay.setSpacing(8)

        self.dot = StatusDot(self)
        lay.addWidget(self.dot)

        title = QLabel("EXCEL OVERLAY", self)
        f = QFont(FONT_STACK[0], 7)
        f.setFamilies(FONT_STACK)
        f.setWeight(QFont.DemiBold)
        f.setLetterSpacing(QFont.AbsoluteSpacing, 1.15)
        title.setFont(f)
        title.setStyleSheet(f"color:{C_MUTED};")
        lay.addWidget(title)
        lay.addSpacing(4)

        self.tab_ask = TabLink("Ask", self)
        self.tab_excel = TabLink("Excel", self)
        self.tab_ask.set_active(True)
        lay.addWidget(self.tab_ask)
        lay.addWidget(self.tab_excel)

        lay.addStretch(1)

        self.btn_min = IconButton("min", self)
        self.btn_close = IconButton("close", self)
        lay.addWidget(self.btn_min)
        lay.addWidget(self.btn_close)

    def get_grip(self) -> float:
        return self._grip

    def set_grip(self, v: float) -> None:
        self._grip = v
        self.update()

    gripT = Property(float, get_grip, set_grip)

    def enterEvent(self, _e) -> None:
        self._grip_anim.stop()
        self._grip_anim.setStartValue(self._grip)
        self._grip_anim.setEndValue(1.0)
        self._grip_anim.start()

    def leaveEvent(self, _e) -> None:
        self._grip_anim.stop()
        self._grip_anim.setStartValue(self._grip)
        self._grip_anim.setEndValue(0.0)
        self._grip_anim.start()

    def paintEvent(self, _e) -> None:
        """A centred grabber pill — the one unambiguous 'drag me' affordance."""
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        col = PillButton._lerp(QColor("#3A332D"), QColor("#6B5C50"), self._grip)
        w = 34 + 6 * self._grip
        p.setBrush(col)
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(
            QRectF(self.width() / 2 - w / 2, 5.0, w, 3.0), 1.5, 1.5
        )
        p.end()

    def mousePressEvent(self, e) -> None:
        if e.button() == Qt.LeftButton:
            self._drag_from = e.globalPosition().toPoint() - self.win.frameGeometry().topLeft()

    def mouseMoveEvent(self, e) -> None:
        if self._drag_from is not None and e.buttons() & Qt.LeftButton:
            self.win.move(e.globalPosition().toPoint() - self._drag_from)

    def mouseReleaseEvent(self, _e) -> None:
        if self._drag_from is not None:
            # Commit where the user put it, so the next hide/show returns here.
            self.win.set_home(self.win.pos())
        self._drag_from = None

    def mouseDoubleClickEvent(self, _e) -> None:
        self.win.center_on_cursor_screen()


# --------------------------------------------------------------------------
# Global hotkey bridge (keyboard lib runs on its own thread)
# --------------------------------------------------------------------------

class HotkeyBridge(QObject):
    fired = Signal()


def install_hotkey(bridge: HotkeyBridge, combo: str = "ctrl+alt+space") -> tuple[bool, str]:
    """Ctrl+Alt+Space. Degrades gracefully; never asks for elevation."""
    try:
        import keyboard
    except Exception as exc:  # noqa: BLE001
        return False, f"keyboard module unavailable ({exc})"
    try:
        keyboard.add_hotkey(combo, lambda: bridge.fired.emit())
        return True, combo
    except Exception as exc:  # noqa: BLE001
        return False, str(exc)


# --------------------------------------------------------------------------
# Main window
# --------------------------------------------------------------------------

class OverlayWindow(QWidget):
    def __init__(self, excel_model: str = ""):
        super().__init__()
        self.excel_model_override = excel_model     # --excel-model, this run only
        self.history: list = []
        self.busy = False
        self.pool = QThreadPool.globalInstance()
        self.pool.setMaxThreadCount(2)
        self._client: Optional["anthropic.Anthropic"] = None
        self._stream_buf = ""
        self._last_answer = ""
        self._render_pending = False

        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(app_icon())
        self.setWindowFlags(
            Qt.Window
            | Qt.FramelessWindowHint
            | Qt.WindowStaysOnTopHint
            | Qt.WindowMinimizeButtonHint
        )
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setFixedSize(WIN_W, WIN_H)

        self._build()
        self._wire_shortcuts()
        self._place_default()

        self._render_timer = QTimer(self)
        self._render_timer.setInterval(90)
        self._render_timer.timeout.connect(self._flush_stream)

        self._hide_hook: Optional[Callable[[], None]] = None
        self._fade = QPropertyAnimation(self, b"windowOpacity", self)
        self._fade.setDuration(150)
        self._slide = QPropertyAnimation(self, b"pos", self)
        self._slide.setDuration(190)
        self._slide.setEasingCurve(QEasingCurve.OutCubic)

    # ---- construction ---------------------------------------------------
    def _build(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 12, 14, 16)

        self.card = QFrame(self)
        self.card.setObjectName("card")
        self.card.setStyleSheet(
            f"#card{{background:{C_CARD};border:1px solid {C_LINE};"
            f"border-radius:{R_CARD}px;}}"
        )
        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(38)
        shadow.setOffset(0, 8)
        shadow.setColor(QColor(0, 0, 0, 175))
        self.card.setGraphicsEffect(shadow)
        outer.addWidget(self.card)

        col = QVBoxLayout(self.card)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(0)

        self.title_bar = TitleBar(self)
        self.title_bar.btn_close.clicked.connect(self.hide_animated)
        self.title_bar.btn_min.clicked.connect(self.hide_animated)
        col.addWidget(self.title_bar)

        self.progress = ProgressLine(self.card)
        col.addWidget(self.progress)

        self.title_bar.tab_ask.clicked.connect(lambda: self.set_page("ask"))
        self.title_bar.tab_excel.clicked.connect(lambda: self.set_page("excel"))

        self.stack = QStackedWidget(self.card)
        self.stack.setStyleSheet("QStackedWidget{background:transparent;}")
        col.addWidget(self.stack, 1)

        ask_page = QWidget(self.stack)
        body = QVBoxLayout(ask_page)
        body.setContentsMargins(13, 12, 13, 12)
        body.setSpacing(10)
        self.stack.addWidget(ask_page)

        # question box
        self.input = QPlainTextEdit(self.card)
        self.input.setPlaceholderText("Ask about anything on screen…")
        self.input.setFrameShape(QFrame.NoFrame)
        self.input.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.input.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.input.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        qf = QFont(FONT_STACK[0], 10)
        qf.setFamilies(FONT_STACK)
        self.input.setFont(qf)
        self.input.setFixedHeight(40)
        self.input.setStyleSheet(
            f"QPlainTextEdit{{background:{C_CARD_HI};color:{C_TEXT};"
            f"border:1px solid {C_LINE};border-radius:{R_CTRL}px;"
            f"padding:9px 11px;selection-background-color:{C_ACCENT};"
            f"selection-color:#1A120C;}}"
            f"QPlainTextEdit:focus{{border:1px solid #4A403A;}}"
        )
        self.input.installEventFilter(self)
        self.input.textChanged.connect(self._autosize_input)
        body.addWidget(self.input)

        # buttons
        row = QHBoxLayout()
        row.setSpacing(8)
        self.btn_ask = PillButton("Ask", glyph="send", primary=True, parent=self.card)
        self.btn_shot = PillButton("Ask with screen", glyph="screen", parent=self.card)
        self.btn_ask.clicked.connect(lambda: self.ask(with_screen=False))
        self.btn_shot.clicked.connect(lambda: self.ask(with_screen=True))
        row.addWidget(self.btn_ask, 3)
        row.addWidget(self.btn_shot, 7)
        body.addLayout(row)

        # answer pane
        self.answer = QTextBrowser(self.card)
        self.answer.setFrameShape(QFrame.NoFrame)
        self.answer.setOpenExternalLinks(True)
        self.answer.setTextInteractionFlags(
            Qt.TextSelectableByMouse | Qt.TextSelectableByKeyboard | Qt.LinksAccessibleByMouse
        )
        af = QFont(FONT_STACK[0], 10)
        af.setFamilies(FONT_STACK)
        self.answer.setFont(af)
        self.answer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.answer.setStyleSheet(
            f"QTextBrowser{{background:#1A1815;color:{C_TEXT};"
            f"border:1px solid {C_LINE_SOFT};border-radius:{R_CTRL}px;"
            f"padding:10px 12px;selection-background-color:{C_ACCENT};"
            f"selection-color:#1A120C;}}"
            + SCROLLBAR_QSS
        )
        body.addWidget(self.answer, 1)
        self._show_empty_state()

        # footer
        foot = QHBoxLayout()
        foot.setSpacing(8)
        self.meta = QLabel("", self.card)
        mf = QFont(FONT_STACK[0], 7)
        mf.setFamilies(FONT_STACK)
        self.meta.setFont(mf)
        self.meta.setStyleSheet(f"color:{C_FAINT};")
        foot.addWidget(self.meta)
        foot.addStretch(1)

        self.btn_copy = GhostLink("Copy", self.card)
        self.btn_new = GhostLink("New", self.card)
        self.btn_copy.clicked.connect(self.copy_answer)
        self.btn_new.clicked.connect(self.new_conversation)
        foot.addWidget(self.btn_copy)
        foot.addWidget(self.btn_new)
        body.addLayout(foot)

        self._build_excel_page()

    def _build_excel_page(self) -> None:
        """Second tab. The page owns its own state; the window lends it the API
        client, the thread pool, the screen-capture dance and the header's
        busy indicators, and resizes itself when the page asks for room."""
        self.excel = ExcelPage(
            client_factory=self._get_client,
            pool=self.pool,
            capture=self.grab_screen_async,
            model_override=self.excel_model_override,
            parent=self.stack,
        )
        self.stack.addWidget(self.excel)
        self.excel.busy_changed.connect(lambda _busy: self._refresh_activity())
        self.excel.outcome.connect(self._excel_outcome)
        self.excel.wide_changed.connect(lambda _wide: self._sync_size())

    # ---- pages ----------------------------------------------------------
    def set_page(self, name: str) -> None:
        index = {"ask": 0, "excel": 1}.get(name, 0)
        self.stack.setCurrentIndex(index)
        self.title_bar.tab_ask.set_active(index == 0)
        self.title_bar.tab_excel.set_active(index == 1)
        self._sync_size()
        self._focus_page()

    def _focus_page(self) -> None:
        if self.stack.currentIndex() == 1:
            self.excel.setFocus()
        else:
            self.input.setFocus()

    # ---- window size (the Excel tab needs more room than Ask) -----------
    def _sync_size(self) -> None:
        if self.stack.currentIndex() == 1:
            self._apply_size(EXCEL_WIDE_W if self.excel.wide else WIN_W, EXCEL_H)
        else:
            self._apply_size(WIN_W, WIN_H)

    def _apply_size(self, w: int, h: int) -> None:
        """Resize around the window's RIGHT edge (it lives at the right of the
        screen, so it grows leftward), then pull it back on screen if needed."""
        screen = (QGuiApplication.screenAt(self.frameGeometry().center())
                  or QGuiApplication.primaryScreen())
        area = screen.availableGeometry()
        w = min(w, area.width() - 12)
        h = min(h, area.height() - 12)
        if (w, h) == (self.width(), self.height()):
            return
        slide = getattr(self, "_slide", None)
        if slide is not None:
            slide.stop()                 # a running slide would drag it back
        self.setFixedSize(w, h)
        # Always measured from the anchor (where the normal-size window sits),
        # never from the current position: clamping a wide window and then
        # shrinking from the clamped spot would walk it across the screen.
        x = max(area.left() + 6, min(self._anchor.x() - (w - WIN_W), area.right() - w))
        y = max(area.top() + 6, min(self._anchor.y(), area.bottom() - h))
        self.set_home(QPoint(x, y), anchor=False)

    def grab_screen_async(self, done: Callable[[Optional[QImage]], None]) -> None:
        """Hide, give the compositor a beat, capture, come back — the same
        dance Ask-with-screen does, for callers that just want the image."""
        if not HAVE_MSS:
            done(None)
            return
        was_visible = self.isVisible()
        was_active = self.isActiveWindow()
        self.hide()
        QApplication.processEvents()

        def grab() -> None:
            img = grab_primary()
            if was_visible:
                self.show()
                self.raise_()
                if was_active:           # they clicked Capture here; keep typing here
                    self.activateWindow()
                    self._focus_page()
            done(img)

        QTimer.singleShot(CAPTURE_DELAY_MS, grab)

    def _refresh_activity(self) -> None:
        """Header dot + progress line reflect Ask and the Excel tab together."""
        active = self.busy or self.excel.busy
        self.title_bar.dot.set_state("busy" if active else "idle")
        if active:
            self.progress.start()
        else:
            self.progress.stop()

    def _excel_outcome(self, state: str) -> None:
        if self.busy:
            return
        self.title_bar.dot.set_state(state)
        QTimer.singleShot(1400, lambda: self._refresh_activity()
                          if not (self.busy or self.excel.busy) else None)

    def _wire_shortcuts(self) -> None:
        QShortcut(QKeySequence("Esc"), self, activated=self.hide_animated)
        QShortcut(QKeySequence("Ctrl+Alt+Space"), self, activated=self.toggle)
        QShortcut(QKeySequence("Ctrl+Shift+S"), self,
                  activated=lambda: self.ask(with_screen=True))
        QShortcut(QKeySequence("Ctrl+L"), self, activated=self.new_conversation)
        # Ctrl+V on the Excel tab adds the clipboard's image. Text boxes claim
        # Ctrl+V for themselves first, so pasting text anywhere is unaffected.
        QShortcut(QKeySequence("Ctrl+V"), self, activated=self._paste_shortcut)

    def _paste_shortcut(self) -> None:
        if self.stack.currentIndex() == 1:
            self.excel.paste()

    def _place_default(self) -> None:
        screen = QGuiApplication.primaryScreen().availableGeometry()
        self.set_home(QPoint(screen.right() - WIN_W - 26, screen.top() + 64))

    def set_home(self, p: QPoint, anchor: bool = True) -> None:
        """The window's resting position.

        Show/hide must animate to and from a *stored* point, never to
        `self.pos()`. Reading pos() while a slide is still running captures a
        mid-animation coordinate, and the window walks down the screen a little
        further on every single show/hide cycle.

        `anchor` is where the normal-size window would sit with the same right
        edge. It moves when the user places the window (drag, recentre), and
        stays put when the window merely changes size for the Excel tab.
        """
        self._home = QPoint(p)
        if anchor:
            self._anchor = QPoint(p.x() + self.width() - WIN_W, p.y())
        self.move(self._home)

    def center_on_cursor_screen(self) -> None:
        screen = QGuiApplication.screenAt(QCursor.pos()) or QGuiApplication.primaryScreen()
        g = screen.availableGeometry()
        self.set_home(QPoint(g.center().x() - self.width() // 2,
                             g.center().y() - self.height() // 2))

    # ---- state ----------------------------------------------------------
    def _show_empty_state(self) -> None:
        cap = (
            "background:#2B2622;color:#CDC3B7;"
            "font-family:'Cascadia Mono','Consolas',monospace;font-size:10px;"
        )

        def key(label: str) -> str:
            return f'<span style="{cap}">&nbsp;{label}&nbsp;</span>'

        rows = [
            ("Enter", "ask"),
            ("Ctrl + Enter", "ask with a screenshot"),
            ("Ctrl + Alt + Space", "show or hide"),
            ("Esc", "hide"),
        ]
        body = "".join(
            f'<tr><td style="padding:3px 10px 3px 0;">{key(k)}</td>'
            f'<td style="padding:3px 0;color:{C_FAINT};font-size:11px;">{v}</td></tr>'
            for k, v in rows
        )
        self.answer.setHtml(
            f'<div style="margin-top:14px;color:{C_MUTED};font-size:11px;'
            'line-height:160%;margin-bottom:14px;">'
            "Ask me anything, or let me look at what&rsquo;s on your screen."
            "</div>"
            f'<table cellspacing="0" cellpadding="0">{body}</table>'
        )

    def _autosize_input(self) -> None:
        doc_h = self.input.document().size().height()
        self.input.setFixedHeight(int(max(40, min(96, doc_h + 20))))

    def set_busy(self, busy: bool) -> None:
        self.busy = busy
        self.btn_ask.setEnabled(not busy)
        self.btn_shot.setEnabled(not busy)
        self._refresh_activity()

    # ---- interaction ----------------------------------------------------
    def eventFilter(self, obj, event) -> bool:  # noqa: N802
        if obj is self.input and event.type() == QEvent.KeyPress:
            key = event.key()
            mods = event.modifiers()
            if key in (Qt.Key_Return, Qt.Key_Enter):
                if mods & Qt.ShiftModifier:
                    return False  # newline
                self.ask(with_screen=bool(mods & Qt.ControlModifier))
                return True
        return super().eventFilter(obj, event)

    def ask(self, with_screen: bool) -> None:
        if self.busy:
            return
        question = self.input.toPlainText().strip()
        if not question:
            if with_screen:
                question = "What is on my screen right now? Be specific."
            else:
                self.input.setFocus()
                self._nudge_input()
                return

        if with_screen:
            if not HAVE_MSS:
                self._fail("mss is not installed — run: python -m pip install mss")
                return
            self.set_busy(True)
            self.meta.setText("capturing screen…")
            self.answer.setHtml(
                f'<div style="color:{C_FAINT};font-size:11px;">Looking at your screen…</div>'
            )
            was_visible = self.isVisible()
            self.hide()
            QApplication.processEvents()
            QTimer.singleShot(
                CAPTURE_DELAY_MS,
                lambda: self._capture_then_send(question, was_visible),
            )
        else:
            self._dispatch(question, None)

    def _capture_then_send(self, question: str, restore: bool) -> None:
        img = grab_primary()
        if restore:
            self.show()
            self.raise_()
        if img is None or img.isNull():
            self._fail("Screen capture failed (mss returned nothing).")
            return
        self._pending_image = img
        self._dispatch(question, img)

    def _dispatch(self, question: str, image: Optional[QImage]) -> None:
        self.set_busy(True)
        self._stream_buf = ""
        self._last_answer = ""
        self.meta.setText("thinking…")
        self.answer.setHtml(
            f'<div style="color:{C_FAINT};font-size:11px;">…</div>'
        )
        self.input.clear()
        self._autosize_input()

        image_b64 = None
        if image is not None:
            try:
                image_b64, w, h = image_to_jpeg_b64(image)
                self.meta.setText(f"thinking… · screen {w}×{h}")
            except Exception as exc:  # noqa: BLE001
                self._fail(f"Could not encode the screenshot: {exc}")
                return

        job = AskJob(
            question=question,
            image_b64=image_b64,
            history=list(self.history),
        )
        self._pending_question = question
        self._pending_had_image = image_b64 is not None

        worker = AskWorker(job, self._get_client)
        worker.signals.delta.connect(self._on_delta)
        worker.signals.done.connect(self._on_done)
        worker.signals.failed.connect(self._on_failed)
        self.pool.start(worker)
        self._render_timer.start()

    def _nudge_input(self) -> None:
        anim = QPropertyAnimation(self.input, b"pos", self)
        start = self.input.pos()
        anim.setDuration(180)
        anim.setKeyValueAt(0.0, start)
        anim.setKeyValueAt(0.25, start + QPoint(4, 0))
        anim.setKeyValueAt(0.55, start + QPoint(-3, 0))
        anim.setKeyValueAt(0.8, start + QPoint(2, 0))
        anim.setKeyValueAt(1.0, start)
        anim.start(QPropertyAnimation.DeleteWhenStopped)

    # ---- worker callbacks ----------------------------------------------
    @Slot(str)
    def _on_delta(self, piece: str) -> None:
        self._stream_buf += piece
        self._render_pending = True

    def _flush_stream(self) -> None:
        if not self._render_pending:
            return
        self._render_pending = False
        self.answer.setHtml(md_to_html(self._stream_buf))
        bar = self.answer.verticalScrollBar()
        bar.setValue(bar.maximum())

    @Slot(str, float, str)
    def _on_done(self, text: str, secs: float, transport: str) -> None:
        self._render_timer.stop()
        self._last_answer = text
        self.answer.setHtml(md_to_html(text))
        self.answer.verticalScrollBar().setValue(0)
        self.set_busy(False)
        self.title_bar.dot.set_state("ok")
        QTimer.singleShot(1400, lambda: self.title_bar.dot.set_state("idle")
                          if not self.busy else None)

        shot = " · screen" if self._pending_had_image else ""
        self.meta.setText(f"{MODEL} · {transport} · {secs:.1f}s{shot}")

        # Rolling memory. Images are replaced with a marker so a long session
        # doesn't re-upload every screenshot on every follow-up.
        user_content = self._pending_question
        if self._pending_had_image:
            user_content = f"[screenshot of my screen] {self._pending_question}"
        self.history.append({"role": "user", "content": user_content})
        self.history.append({"role": "assistant", "content": text})
        if len(self.history) > HISTORY_TURNS * 2:
            self.history = self.history[-HISTORY_TURNS * 2:]

    @Slot(str)
    def _on_failed(self, message: str) -> None:
        self._render_timer.stop()
        self._fail(message)

    def _fail(self, message: str) -> None:
        self.set_busy(False)
        self.title_bar.dot.set_state("error")
        safe = html.escape(message)
        self.answer.setHtml(
            f'<div style="color:{C_DANGER};font-size:11px;font-weight:600;'
            'margin-bottom:6px;">Something went wrong</div>'
            f'<div style="color:{C_MUTED};font-size:11px;line-height:158%;">{safe}</div>'
        )
        self.meta.setText("failed")

    # ---- client ---------------------------------------------------------
    def _get_client(self) -> "anthropic.Anthropic":
        if self._client is None:
            key = api_key()
            if not key:
                raise RuntimeError(
                    "No API key yet. Right-click the Excel Overlay tray icon "
                    "and choose Set API key."
                )
            self._client = anthropic.Anthropic(api_key=key)
        return self._client

    # ---- footer actions -------------------------------------------------
    def copy_answer(self) -> None:
        text = self._last_answer or self.answer.toPlainText()
        if text.strip():
            QApplication.clipboard().setText(text)
            self.meta.setText("copied to clipboard")

    def new_conversation(self) -> None:
        self.history.clear()
        self._last_answer = ""
        self._stream_buf = ""
        self._show_empty_state()
        self.meta.setText("new conversation")
        self.input.clear()
        self._autosize_input()
        self.input.setFocus()

    # ---- show / hide ----------------------------------------------------
    def _detach_hide_hook(self) -> None:
        """QPropertyAnimation.stop() does NOT emit finished(), so a hide that
        was interrupted by a show leaves its finished-handler connected — and
        it then fires at the end of the *show*, hiding the window the instant
        it appears. Always drop the hook before reusing the animation."""
        if self._hide_hook is not None:
            try:
                self._fade.finished.disconnect(self._hide_hook)
            except (TypeError, RuntimeError):
                pass
            self._hide_hook = None

    def show_animated(self) -> None:
        self._detach_hide_hook()
        if self.isVisible() and self.windowOpacity() > 0.99:
            self.raise_()
            self.activateWindow()
            self._focus_page()
            return
        target = QPoint(self._home)
        self.setWindowOpacity(0.0)
        self.move(target + QPoint(0, 14))
        self.show()
        self.raise_()
        self.activateWindow()
        self._focus_page()
        self._fade.stop()
        self._fade.setStartValue(0.0)
        self._fade.setEndValue(1.0)
        self._fade.start()
        self._slide.stop()
        self._slide.setStartValue(target + QPoint(0, 14))
        self._slide.setEndValue(target)
        self._slide.start()

    def hide_animated(self) -> None:
        if not self.isVisible():
            return
        self._fade.stop()
        self._slide.stop()
        self._detach_hide_hook()
        self._fade.setStartValue(self.windowOpacity())
        self._fade.setEndValue(0.0)

        def finish() -> None:
            self._detach_hide_hook()
            self.hide()
            self.move(self._home)  # always the stored home, never a mid-slide pos
            self.setWindowOpacity(1.0)

        self._hide_hook = finish
        self._fade.finished.connect(finish)
        self._fade.start()

    def toggle(self) -> None:
        """Pure visibility toggle.

        An earlier version also required isActiveWindow() before hiding, so
        pressing the hotkey while typing in another app re-showed an already
        visible window instead of dismissing it — the overlay could only be
        hidden if you first clicked it. For an always-on-top heads-up window,
        visible means hide.
        """
        if self.isVisible():
            self.hide_animated()
        else:
            self.show_animated()

    def closeEvent(self, e) -> None:  # noqa: N802
        if QApplication.instance().property("quitting"):
            e.accept()
            return
        e.ignore()
        self.hide_animated()


class GhostLink(QWidget):
    """Tiny text-only footer action with an animated underline."""

    clicked = Signal()

    def __init__(self, text: str, parent=None):
        super().__init__(parent)
        self.text = text
        self._hover = 0.0
        f = QFont(FONT_STACK[0], 8)
        f.setFamilies(FONT_STACK)
        self.setFont(f)
        self.setCursor(Qt.PointingHandCursor)
        self.setAttribute(Qt.WA_Hover, True)
        self.setFixedHeight(18)
        self.setFixedWidth(self.fontMetrics().horizontalAdvance(text) + 12)
        self._anim = QPropertyAnimation(self, b"hoverT", self)
        self._anim.setDuration(140)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)

    def get_hover(self) -> float:
        return self._hover

    def set_hover(self, v: float) -> None:
        self._hover = v
        self.update()

    hoverT = Property(float, get_hover, set_hover)

    def enterEvent(self, _e) -> None:
        self._anim.stop()
        self._anim.setStartValue(self._hover)
        self._anim.setEndValue(1.0)
        self._anim.start()

    def leaveEvent(self, _e) -> None:
        self._anim.stop()
        self._anim.setStartValue(self._hover)
        self._anim.setEndValue(0.0)
        self._anim.start()

    def mouseReleaseEvent(self, e) -> None:
        if e.button() == Qt.LeftButton and self.rect().contains(e.position().toPoint()):
            self.clicked.emit()

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        col = PillButton._lerp(QColor(C_FAINT), QColor(C_TEXT), self._hover)
        p.setPen(col)
        p.drawText(self.rect(), Qt.AlignCenter, self.text)
        if self._hover > 0.02:
            w = self.width() - 12
            under = QColor(C_ACCENT)
            under.setAlphaF(0.85 * self._hover)
            p.setPen(QPen(under, 1.1))
            y = self.height() - 3
            cx = self.width() / 2
            p.drawLine(QPointF(cx - w * self._hover / 2, y),
                       QPointF(cx + w * self._hover / 2, y))
        p.end()


class TabLink(GhostLink):
    """A GhostLink that can be the selected tab: brighter text, steady underline."""

    def __init__(self, text: str, parent=None):
        super().__init__(text, parent)
        self.active = False

    def set_active(self, on: bool) -> None:
        self.active = on
        self.update()

    def paintEvent(self, _e) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        t = 1.0 if self.active else self._hover * 0.6
        p.setPen(PillButton._lerp(QColor(C_FAINT), QColor(C_TEXT), t))
        p.drawText(self.rect(), Qt.AlignCenter, self.text)
        if self.active or self._hover > 0.02:
            under = QColor(C_ACCENT)
            under.setAlphaF(0.95 if self.active else 0.5 * self._hover)
            p.setPen(QPen(under, 1.4))
            w = (self.width() - 12) * (1.0 if self.active else self._hover)
            y = self.height() - 2.5
            cx = self.width() / 2
            p.drawLine(QPointF(cx - w / 2, y), QPointF(cx + w / 2, y))
        p.end()


# --------------------------------------------------------------------------
# Excel tab — screenshots of Excel questions in, one answer per question out
#
# Flow: paste / drop / pick / capture screenshots -> they sit in a numbered
# strip in the order they'll be sent -> Analyze sends them all in one request
# (ExcelWorker + excel_qa.analyze) -> one ResultCard per question, with a Copy
# formula button wherever there's a formula. The big preview beside the
# answers is there so each answer can be checked against what was on screen.
# --------------------------------------------------------------------------

def set_link_text(link: "GhostLink", text: str) -> None:
    link.text = text
    link.setFixedWidth(link.fontMetrics().horizontalAdvance(text) + 12)
    link.update()


def _esc(text: str) -> str:
    """Everything Claude returns is shown as text, never as markup."""
    return html.escape(text or "", quote=False).replace("\n", "<br/>")


def make_thumb(img: QImage, w: int, h: int) -> QPixmap:
    """Cover-crop from the top-left: the corner of a sheet (A1, the headers)
    is what makes one screenshot recognisable from another."""
    cover = img.scaled(w * 2, h * 2, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
    crop = cover.copy(0, 0, min(cover.width(), w * 2), min(cover.height(), h * 2))
    pm = QPixmap.fromImage(crop)
    pm.setDevicePixelRatio(2)
    return pm


class AutoText(QTextBrowser):
    """Read-only text at a fixed width, exactly as tall as its content, that
    may wrap anywhere — so a 70-character formula can't push a card wider than
    the window. Selectable, and what you select is the real text (no invisible
    wrap characters to break a formula pasted into Excel).

    The width is given, not discovered. An earlier version measured itself in
    resizeEvent and let Qt re-flow the cards around the new height; after a
    second Analyze the layout caches went stale and cards overlapped. With the
    size known before the widget is ever laid out, there is nothing to re-flow.
    """

    def __init__(self, parent=None, width: int = 200, mono: bool = False, px: int = 12):
        super().__init__(parent)
        self._w = max(40, int(width))
        self.setFrameShape(QFrame.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setWordWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
        self.setOpenLinks(False)
        self.setTextInteractionFlags(Qt.TextSelectableByMouse | Qt.TextSelectableByKeyboard)
        self.setContextMenuPolicy(Qt.NoContextMenu)
        self.setAcceptDrops(False)
        # Focus only when clicked (to select and copy). Left in the Tab chain,
        # one of these silently takes the keyboard after every re-render, and
        # then Enter stops meaning "Analyze".
        self.setFocusPolicy(Qt.ClickFocus)
        self.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
        self.document().setDocumentMargin(0)
        stack = MONO_STACK if mono else FONT_STACK
        f = QFont(stack[0])
        f.setFamilies(stack)
        f.setPixelSize(px)
        self.setFont(f)
        self.setStyleSheet(
            f"QTextBrowser{{background:transparent;border:none;padding:0;color:{C_TEXT};"
            f"selection-background-color:{C_ACCENT};selection-color:#1A120C;}}"
        )
        self.setFixedSize(self._w, px + 6)

    def _fit(self) -> None:
        doc = self.document()
        doc.setTextWidth(self._w)
        self.setFixedSize(self._w, max(1, int(doc.size().height() + 0.999) + 1))

    def set_html(self, markup: str) -> None:
        self.setHtml(markup)
        self._fit()

    def set_plain(self, text: str) -> None:
        self.setPlainText(text)
        self._fit()

    def wheelEvent(self, e) -> None:  # noqa: N802
        e.ignore()                      # the answers list scrolls, not this block


def lock_height(widget: QWidget) -> int:
    """Pin a container to the height its (already fixed-size) contents need."""
    h = widget.layout().totalMinimumSize().height()
    widget.setFixedHeight(h)
    return h


class ThumbStrip(QWidget):
    """The staged screenshots, numbered in the order they will be sent."""

    picked = Signal(int)
    removed = Signal(int)
    moved = Signal(int, int)            # from, to
    add_clicked = Signal()

    TILE_W, TILE_H, GAP, PAD = 76, 50, 6, 5

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(self.TILE_H + self.PAD * 2)
        self.setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)
        self.thumbs: list = []
        self.current = -1
        self.drop_hint = False
        self._hover = -1
        self._scroll = 0.0
        f = QFont(FONT_STACK[0], 8)
        f.setFamilies(FONT_STACK)
        self.setFont(f)

    def set_items(self, thumbs: list, current: int) -> None:
        self.thumbs = list(thumbs)
        self.current = current
        self._hover = -1
        self.reveal(current)
        self.update()

    def _content_w(self) -> float:
        n = len(self.thumbs)
        return n * self.TILE_W + max(0, n - 1) * self.GAP

    def _clamp(self) -> None:
        self._scroll = max(0.0, min(self._scroll, max(0.0, self._content_w() - self.width())))

    def reveal(self, i: int) -> None:
        if 0 <= i < len(self.thumbs):
            left = i * (self.TILE_W + self.GAP)
            right = left + self.TILE_W
            if left < self._scroll:
                self._scroll = left
            elif right > self._scroll + self.width():
                self._scroll = right - self.width()
        self._clamp()

    def _tile(self, i: int) -> QRectF:
        return QRectF(i * (self.TILE_W + self.GAP) - self._scroll, self.PAD,
                      self.TILE_W, self.TILE_H)

    def _close(self, i: int) -> QRectF:
        t = self._tile(i)
        return QRectF(t.right() - 19, t.top() + 3, 16, 16)

    def _hit(self, pos) -> int:
        for i in range(len(self.thumbs)):
            if self._tile(i).contains(pos):
                return i
        return -1

    def paintEvent(self, _e) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)

        if not self.thumbs:
            r = QRectF(self.rect()).adjusted(0.5, self.PAD + 0.5, -0.5, -self.PAD - 0.5)
            lit = self.drop_hint or self._hover == -2
            pen = QPen(QColor(C_ACCENT if lit else "#463E36"), 1)
            pen.setStyle(Qt.DashLine)
            p.setPen(pen)
            p.setBrush(QColor(C_CARD_HI) if lit else QColor(0, 0, 0, 0))
            p.drawRoundedRect(r, 9, 9)
            p.setPen(QColor(C_TEXT if lit else C_MUTED))
            p.drawText(r, Qt.AlignCenter, "Paste (Ctrl+V), drop, or click to add screenshots")
            p.end()
            return

        badge_font = QFont(self.font())
        badge_font.setPointSize(7)
        badge_font.setWeight(QFont.DemiBold)
        for i, pm in enumerate(self.thumbs):
            t = self._tile(i)
            if t.right() < 0 or t.left() > self.width():
                continue
            on = i == self.current
            clip = QPainterPath()
            clip.addRoundedRect(t, 7, 7)
            p.save()
            p.setClipPath(clip)
            p.fillRect(t, QColor("#FFFFFF"))
            p.drawPixmap(t, pm, QRectF(pm.rect()))
            if not on:
                p.fillRect(t, QColor(22, 19, 17, 86))
            p.restore()
            p.setBrush(Qt.NoBrush)
            p.setPen(QPen(QColor(C_ACCENT if on else C_LINE), 1.7 if on else 1))
            p.drawRoundedRect(t.adjusted(0.5, 0.5, -0.5, -0.5), 7, 7)

            badge = QRectF(t.left() + 4, t.top() + 4, 16, 16)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(C_ACCENT) if on else QColor(34, 30, 27, 235))
            p.drawEllipse(badge)
            p.setFont(badge_font)
            p.setPen(QColor("#1A120C") if on else QColor(C_TEXT))
            p.drawText(badge, Qt.AlignCenter, str(i + 1))

            if i == self._hover:
                c = self._close(i)
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(25, 22, 20, 235))
                p.drawEllipse(c)
                pen = QPen(QColor(C_TEXT), 1.4)
                pen.setCapStyle(Qt.RoundCap)
                p.setPen(pen)
                m = c.center()
                p.drawLine(QPointF(m.x() - 3, m.y() - 3), QPointF(m.x() + 3, m.y() + 3))
                p.drawLine(QPointF(m.x() - 3, m.y() + 3), QPointF(m.x() + 3, m.y() - 3))
        p.end()

    def mouseMoveEvent(self, e) -> None:  # noqa: N802
        hover = self._hit(e.position()) if self.thumbs else -2
        if hover != self._hover:
            self._hover = hover
            self.update()

    def leaveEvent(self, _e) -> None:  # noqa: N802
        self._hover = -1
        self.update()

    def mouseReleaseEvent(self, e) -> None:  # noqa: N802
        if e.button() != Qt.LeftButton:
            return
        if not self.thumbs:
            self.add_clicked.emit()
            return
        i = self._hit(e.position())
        if i < 0:
            return
        if self._close(i).contains(e.position()):
            self.removed.emit(i)
        else:
            self.picked.emit(i)

    def wheelEvent(self, e) -> None:  # noqa: N802
        if self._content_w() <= self.width():
            e.ignore()
            return
        delta = e.angleDelta().y() or e.angleDelta().x()
        self._scroll -= delta * 0.6
        self._clamp()
        self.update()
        e.accept()

    def contextMenuEvent(self, e) -> None:  # noqa: N802
        i = self._hit(QPointF(e.pos()))
        if i < 0:
            return
        menu = QMenu(self)
        menu.setStyleSheet(MENU_QSS)
        earlier = menu.addAction("Move earlier")
        earlier.setEnabled(i > 0)
        later = menu.addAction("Move later")
        later.setEnabled(i < len(self.thumbs) - 1)
        menu.addSeparator()
        remove = menu.addAction("Remove")
        chosen = menu.exec(e.globalPos())
        if chosen is earlier:
            self.moved.emit(i, i - 1)
        elif chosen is later:
            self.moved.emit(i, i + 1)
        elif chosen is remove:
            self.removed.emit(i)

    def resizeEvent(self, _e) -> None:  # noqa: N802
        self._clamp()


class ImageView(QWidget):
    """One screenshot at reading size, for checking an answer against it.
    Scroll to zoom, drag to move around, double-click for actual size."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pm: Optional[QPixmap] = None
        self._scale = 1.0               # widget px per image px
        self._fit = True
        self._off = QPointF(0, 0)
        self._drag: Optional[QPointF] = None
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Expanding)
        self.setMinimumHeight(120)
        f = QFont(FONT_STACK[0], 7)
        f.setFamilies(FONT_STACK)
        self.setFont(f)

    def set_image(self, img: Optional[QImage]) -> None:
        self._pm = QPixmap.fromImage(img) if img is not None and not img.isNull() else None
        self._fit = True
        self._drag = None
        self._settle()
        self.setCursor(Qt.ArrowCursor)
        self.update()

    def _inner(self) -> QRectF:
        return QRectF(self.rect()).adjusted(6, 6, -6, -6)

    def _actual(self) -> float:
        """Scale at which one image pixel is one screen pixel."""
        return 1.0 / max(1.0, self.devicePixelRatioF())

    def _fit_scale(self) -> float:
        if not self._pm or self._pm.width() == 0 or self._pm.height() == 0:
            return 1.0
        inner = self._inner()
        return max(0.01, min(inner.width() / self._pm.width(),
                             inner.height() / self._pm.height(), self._actual()))

    def _settle(self) -> None:
        """Re-fit, or keep the image from being dragged off the pane."""
        if not self._pm:
            return
        inner = self._inner()
        if self._fit:
            self._scale = self._fit_scale()
        sw, sh = self._pm.width() * self._scale, self._pm.height() * self._scale
        x, y = self._off.x(), self._off.y()
        x = inner.left() + (inner.width() - sw) / 2 if sw <= inner.width() \
            else min(inner.left(), max(x, inner.right() - sw))
        y = inner.top() + (inner.height() - sh) / 2 if sh <= inner.height() \
            else min(inner.top(), max(y, inner.bottom() - sh))
        self._off = QPointF(x, y)

    def _zoom_to(self, scale: float, anchor: QPointF) -> None:
        low = self._fit_scale()
        scale = max(low, min(scale, 4.0))
        if abs(scale - self._scale) < 1e-6:
            return
        ratio = scale / self._scale
        self._off = QPointF(anchor.x() - (anchor.x() - self._off.x()) * ratio,
                            anchor.y() - (anchor.y() - self._off.y()) * ratio)
        self._scale = scale
        self._fit = scale <= low + 1e-6
        self._settle()
        self.setCursor(Qt.ArrowCursor if self._fit else Qt.OpenHandCursor)
        self.update()

    def wheelEvent(self, e) -> None:  # noqa: N802
        if not self._pm:
            return
        self._zoom_to(self._scale * (1.2 ** (e.angleDelta().y() / 120.0)), e.position())
        e.accept()

    def mouseDoubleClickEvent(self, e) -> None:  # noqa: N802
        if not self._pm:
            return
        if self._fit:
            low = self._fit_scale()
            self._zoom_to(self._actual() if self._actual() > low * 1.15 else low * 2,
                          e.position())
        else:
            self._fit = True
            self._settle()
            self.setCursor(Qt.ArrowCursor)
            self.update()

    def mousePressEvent(self, e) -> None:  # noqa: N802
        if e.button() == Qt.LeftButton and self._pm and not self._fit:
            self._drag = e.position() - self._off
            self.setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, e) -> None:  # noqa: N802
        if self._drag is not None:
            self._off = e.position() - self._drag
            self._settle()
            self.update()

    def mouseReleaseEvent(self, _e) -> None:  # noqa: N802
        if self._drag is not None:
            self._drag = None
            self.setCursor(Qt.ArrowCursor if self._fit else Qt.OpenHandCursor)

    def resizeEvent(self, _e) -> None:  # noqa: N802
        self._settle()

    def paintEvent(self, _e) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        frame = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        shape = QPainterPath()
        shape.addRoundedRect(frame, R_CTRL, R_CTRL)
        p.fillPath(shape, QColor("#141210"))
        if not self._pm:
            p.setPen(QColor(C_FAINT))
            p.drawText(frame, Qt.AlignCenter, "No screenshot selected")
        else:
            p.save()
            p.setClipPath(shape)
            p.setRenderHint(QPainter.SmoothPixmapTransform)
            p.drawPixmap(
                QRectF(self._off.x(), self._off.y(),
                       self._pm.width() * self._scale, self._pm.height() * self._scale),
                self._pm, QRectF(self._pm.rect()),
            )
            p.restore()
            label = f"{round(self._scale / self._actual() * 100)}%"
            w = self.fontMetrics().horizontalAdvance(label) + 12
            chip = QRectF(frame.right() - w - 7, frame.bottom() - 23, w, 16)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(20, 18, 16, 215))
            p.drawRoundedRect(chip, 8, 8)
            p.setPen(QColor(C_MUTED))
            p.drawText(chip, Qt.AlignCenter, label)
        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(QColor(C_LINE_SOFT), 1))
        p.drawRoundedRect(frame, R_CTRL, R_CTRL)
        p.end()


class ResultCard(QFrame):
    """One question, one card."""

    show_shot = Signal(int)             # 0-based index of a screenshot to look at

    KIND = {
        "formula": "FORMULA",
        "steps": "MENU STEPS",
        "multiple_choice": "MULTIPLE CHOICE",
        "value": "ANSWER",
        "unclear": "NEEDS A CLEARER IMAGE",
    }

    def __init__(self, q: dict, width: int, parent=None):
        super().__init__(parent)
        self.q = q
        self.btn_copy: Optional[PillButton] = None
        self.setObjectName("qcard")
        self.setStyleSheet(
            f"#qcard{{background:#1A1815;border:1px solid {C_LINE_SOFT};"
            f"border-radius:{R_CTRL}px;}}"
        )
        self.setFixedWidth(width)
        self._text_w = width - 24       # 11 + 11 margins, 1 + 1 border
        lay = QVBoxLayout(self)
        lay.setContentsMargins(11, 9, 11, 11)
        lay.setSpacing(7)

        head = QHBoxLayout()
        head.setSpacing(7)
        number = q["number"]
        tag = QLabel(f"Q{number}" if number[:1].isdigit() else number, self)
        tag.setTextFormat(Qt.PlainText)
        tf = QFont(FONT_STACK[0], 10)
        tf.setFamilies(FONT_STACK)
        tf.setWeight(QFont.DemiBold)
        tag.setFont(tf)
        tag.setStyleSheet(f"color:{C_ACCENT_HI};")
        head.addWidget(tag)

        unclear = q["kind"] == "unclear"
        kind = QLabel(self.KIND.get(q["kind"], "ANSWER"), self)
        kf = QFont(FONT_STACK[0], 7)
        kf.setFamilies(FONT_STACK)
        kf.setWeight(QFont.DemiBold)
        kf.setLetterSpacing(QFont.AbsoluteSpacing, 0.9)
        kind.setFont(kf)
        kind.setStyleSheet(f"color:{C_WARN if unclear else C_FAINT};")
        head.addWidget(kind)
        head.addStretch(1)
        for shot in q["screenshots"][:4]:
            link = GhostLink(f"shot {shot}", self)
            link.clicked.connect(lambda s=shot: self.show_shot.emit(s - 1))
            head.addWidget(link)
        lay.addLayout(head)

        if q["question"]:
            lay.addWidget(self._text(
                f'<div style="color:{C_MUTED};font-size:11px;line-height:138%;">'
                f'{_esc(q["question"])}</div>'))

        answer = _esc(q["answer"])
        if q["option"]:
            letter = _esc(q["option"].rstrip(".) "))
            answer = f'<b style="color:{C_ACCENT_HI};">{letter}.</b> {answer}'
        if answer.strip():
            lay.addWidget(self._text(
                f'<div style="color:{C_TEXT};font-size:12px;line-height:140%;">{answer}</div>'))

        if q["formula"]:
            lay.addWidget(self._formula_box())
        elif q["cell"]:
            lay.addWidget(self._text(
                f'<div style="color:{C_MUTED};font-size:11px;">Goes in cell '
                f'<b style="color:{C_TEXT};">{_esc(q["cell"])}</b></div>'))

        if q["warning"]:
            lay.addWidget(self._text(
                f'<div style="color:{C_WARN};font-size:11px;line-height:145%;">'
                f'{_esc(q["warning"])}</div>'))

        if q["steps"]:
            rows = "".join(
                f'<tr><td width="20" style="color:{C_ACCENT_HI};padding:2px 0;">{i}.</td>'
                f'<td style="padding:2px 0;">{_esc(step)}</td></tr>'
                for i, step in enumerate(q["steps"], 1)
            )
            lay.addWidget(self._text(
                f'<table cellspacing="0" cellpadding="0" width="100%" '
                f'style="color:{C_TEXT};font-size:12px;">{rows}</table>'))

        if q["needs_clearer_image"]:
            detail = _esc(q["missing_detail"]) or "Part of this couldn&rsquo;t be read."
            lay.addWidget(self._text(
                f'<div style="color:{C_WARN};font-size:11px;font-weight:600;">'
                'Needs a clearer image</div>'
                f'<div style="color:{C_TEXT};font-size:11px;line-height:148%;margin-top:3px;">'
                f'{detail}</div>'))

        if q["explanation"]:
            lay.addWidget(self._text(
                f'<div style="color:{C_MUTED};font-size:11px;line-height:140%;">'
                f'{_esc(q["explanation"])}</div>'))

        if q["read_from_sheet"]:
            lay.addWidget(self._text(
                f'<div style="color:{C_FAINT};font-size:10px;line-height:140%;">'
                f'<span style="color:{C_MUTED};">Read from the sheet:</span> '
                f'{_esc(q["read_from_sheet"])}</div>'))

        lock_height(self)               # every child is fixed-size by now

    def _text(self, markup: str) -> AutoText:
        block = AutoText(self, width=self._text_w)
        block.set_html(markup)
        return block

    def _formula_box(self) -> QFrame:
        box = QFrame(self)
        box.setObjectName("fx")
        box.setStyleSheet(
            f"#fx{{background:#16140F;border:1px solid {C_LINE};border-radius:8px;}}")
        box.setFixedWidth(self._text_w)
        inner = self._text_w - 21       # 10 + 9 margins, 1 + 1 border
        col = QVBoxLayout(box)
        col.setContentsMargins(10, 9, 9, 9)
        col.setSpacing(8)

        code = AutoText(box, width=inner, mono=True, px=12)
        code.setStyleSheet(code.styleSheet().replace(f"color:{C_TEXT};", "color:#E9C6A9;"))
        code.set_plain(self.q["formula"])
        col.addWidget(code)

        row = QHBoxLayout()
        row.setSpacing(9)
        self.btn_copy = PillButton("Copy formula", primary=True, parent=box)
        button_w = self.btn_copy.fontMetrics().horizontalAdvance("Copy formula") + 28
        self.btn_copy.setFixedSize(button_w, 26)
        self.btn_copy.clicked.connect(self.copy_formula)
        row.addWidget(self.btn_copy, 0, Qt.AlignVCenter)
        if self.q["cell"]:
            where = AutoText(box, width=inner - button_w - 9, px=11)
            where.set_html(
                f'<div style="color:{C_MUTED};font-size:11px;">goes in '
                f'<b style="color:{C_TEXT};">{_esc(self.q["cell"])}</b></div>')
            row.addWidget(where, 0, Qt.AlignVCenter)
        row.addStretch(1)
        col.addLayout(row)
        lock_height(box)
        return box

    def copy_formula(self) -> None:
        """Exactly the formula — nothing before it, nothing after."""
        QApplication.clipboard().setText(self.q["formula"])
        if self.btn_copy is not None:
            self.btn_copy.text = "Copied"
            self.btn_copy.update()
            QTimer.singleShot(1300, self._restore_copy)

    def _restore_copy(self) -> None:
        try:
            self.btn_copy.text = "Copy formula"
            self.btn_copy.update()
        except RuntimeError:
            pass                        # the card was rebuilt in the meantime


@dataclass
class Shot:
    image: QImage
    label: str
    thumb: QPixmap
    uid: int


class ExcelPage(QWidget):
    busy_changed = Signal(bool)
    wide_changed = Signal(bool)
    outcome = Signal(str)               # "ok" / "error": a flash on the header dot

    COLUMN_W = WIN_W - 28 - 26          # same content width as the Ask tab
    SCROLLBAR_W = 8
    RESULT_W = COLUMN_W - SCROLLBAR_W - 4   # what an answer card gets, to the pixel

    def __init__(self, client_factory: Callable[[], "anthropic.Anthropic"],
                 pool: QThreadPool, capture: Callable, model_override: str = "",
                 parent=None):
        super().__init__(parent)
        self.client_factory = client_factory
        self.pool = pool
        self.capture = capture
        self.shots: list = []
        self.current = -1
        self.busy = False
        self.wide = False
        self.analysis: Optional["xl.Analysis"] = None
        self.error_text = ""
        self.error_retryable = False
        self.notice_text = ""
        self._token = 0
        self._cancel: Optional[threading.Event] = None
        self._phase = ""
        self._started = 0.0
        self._sent_sig: tuple = ()
        self._answered_sig: tuple = ()
        self._uid = 0
        self._viewed = -1
        self._loading: Optional[AutoText] = None

        prefs = xl.load_settings()
        self.model = (model_override or str(prefs.get("excel_model") or "")
                      or xl.DEFAULT_MODEL)
        self.preview_wanted = bool(prefs.get("excel_preview", True))
        self._last_dir = str(prefs.get("excel_last_dir") or "")

        self.setAcceptDrops(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self._build(str(prefs.get("excel_context") or ""))

        self._tick = QTimer(self)
        self._tick.setInterval(400)
        self._tick.timeout.connect(self._update_loading)
        self._refresh_shots()
        self._render()

    # ---- construction ---------------------------------------------------
    @staticmethod
    def _small(text: str, parent, color: str = C_FAINT, caps: bool = False) -> QLabel:
        label = QLabel(text, parent)
        f = QFont(FONT_STACK[0], 7)
        f.setFamilies(FONT_STACK)
        if caps:
            f.setWeight(QFont.DemiBold)
            f.setLetterSpacing(QFont.AbsoluteSpacing, 1.15)
        label.setFont(f)
        label.setStyleSheet(f"color:{color};")
        return label

    def _build(self, context: str) -> None:
        root = QHBoxLayout(self)
        root.setContentsMargins(13, 12, 13, 12)
        root.setSpacing(0)

        # -- preview pane (left; only while it is wanted and there is a screenshot)
        self.preview = QWidget(self)
        self.preview.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Expanding)
        pv = QVBoxLayout(self.preview)
        pv.setContentsMargins(0, 0, 12, 0)
        pv.setSpacing(7)
        head = QHBoxLayout()
        head.setSpacing(2)
        self.pv_title = self._small("", self.preview, C_MUTED)
        self.pv_title.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        head.addWidget(self.pv_title, 1)
        self.pv_earlier = GhostLink("Move earlier", self.preview)
        self.pv_later = GhostLink("Move later", self.preview)
        self.pv_remove = GhostLink("Remove", self.preview)
        self.pv_hide = GhostLink("Hide preview", self.preview)
        self.pv_earlier.clicked.connect(lambda: self._move(self.current, self.current - 1))
        self.pv_later.clicked.connect(lambda: self._move(self.current, self.current + 1))
        self.pv_remove.clicked.connect(lambda: self._remove(self.current))
        self.pv_hide.clicked.connect(lambda: self._want_preview(False))
        for link in (self.pv_earlier, self.pv_later, self.pv_remove, self.pv_hide):
            head.addWidget(link)
        pv.addLayout(head)
        self.view = ImageView(self.preview)
        pv.addWidget(self.view, 1)
        hint = self._small(
            "Scroll to zoom  ·  drag to move  ·  double-click for actual size", self.preview)
        hint.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        pv.addWidget(hint)
        root.addWidget(self.preview, 1)
        self.preview.hide()

        # -- working column (right; the whole page when the preview is closed)
        self.column = QWidget(self)
        self.column.setFixedWidth(self.COLUMN_W)
        col = QVBoxLayout(self.column)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(8)
        root.addWidget(self.column)

        top = QHBoxLayout()
        top.setSpacing(2)
        top.addWidget(self._small("SCREENSHOTS", self.column, C_MUTED, caps=True))
        top.addSpacing(6)
        self.count = self._small("", self.column)
        top.addWidget(self.count)
        top.addStretch(1)
        self.btn_paste = GhostLink("Paste", self.column)
        self.btn_add = GhostLink("Add files", self.column)
        self.btn_capture = GhostLink("Capture", self.column)
        self.btn_paste.clicked.connect(self.paste)
        self.btn_add.clicked.connect(self.browse)
        self.btn_capture.clicked.connect(self.capture_screen)
        for link in (self.btn_paste, self.btn_add, self.btn_capture):
            top.addWidget(link)
        col.addLayout(top)

        self.strip = ThumbStrip(self.column)
        self.strip.picked.connect(self._pick)
        self.strip.removed.connect(self._remove)
        self.strip.moved.connect(self._move)
        self.strip.add_clicked.connect(self.browse)
        col.addWidget(self.strip)

        self.notice = AutoText(self.column, width=self.COLUMN_W, px=11)
        self.notice.hide()
        col.addWidget(self.notice)

        self.context = QLineEdit(self.column)
        self.context.setPlaceholderText("Context (optional) — e.g. Excel 365 on Windows")
        self.context.setMaxLength(xl.MAX_CONTEXT_CHARS)
        self.context.setText(context)
        self.context.setAcceptDrops(False)
        cf = QFont(FONT_STACK[0], 9)
        cf.setFamilies(FONT_STACK)
        self.context.setFont(cf)
        self.context.setFixedHeight(30)
        self.context.setStyleSheet(
            f"QLineEdit{{background:{C_CARD_HI};color:{C_TEXT};"
            f"border:1px solid {C_LINE};border-radius:{R_CTRL}px;padding:0 10px;"
            f"selection-background-color:{C_ACCENT};selection-color:#1A120C;}}"
            f"QLineEdit:focus{{border:1px solid #4A403A;}}"
        )
        self.context.returnPressed.connect(self.analyze)
        self.context.installEventFilter(self)
        col.addWidget(self.context)

        self.btn_go = PillButton("Analyze", glyph="send", primary=True, parent=self.column)
        self.btn_go.clicked.connect(self.analyze)
        col.addWidget(self.btn_go)

        self.scroll = QScrollArea(self.column)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.setStyleSheet(
            "QScrollArea{background:transparent;border:none;}" + SCROLLBAR_QSS)
        self.scroll.verticalScrollBar().setFixedWidth(self.SCROLLBAR_W)
        # Everything in here has an explicit size (see AutoText): the list is
        # exactly as tall as its blocks and cards, set in _render.
        self.results = QWidget()
        self.results_lay = QVBoxLayout(self.results)
        self.results_lay.setContentsMargins(0, 0, 0, 0)
        self.results_lay.setSpacing(8)
        self.results_lay.addStretch(1)
        self.scroll.setWidget(self.results)
        self.results.setAutoFillBackground(False)
        self.scroll.viewport().setAutoFillBackground(False)
        col.addWidget(self.scroll, 1)

        foot = QHBoxLayout()
        foot.setSpacing(4)
        self.meta = self._small("", self.column)
        self.meta.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        foot.addWidget(self.meta, 1)
        self.btn_model = GhostLink(xl.short_model(self.model), self.column)
        self.btn_copy_all = GhostLink("Copy all", self.column)
        self.btn_clear = GhostLink("Clear", self.column)
        self.btn_model.clicked.connect(self.pick_model)
        self.btn_copy_all.clicked.connect(self.copy_all)
        self.btn_clear.clicked.connect(self.clear)
        for link in (self.btn_model, self.btn_copy_all, self.btn_clear):
            foot.addWidget(link)
        col.addLayout(foot)

    # ---- screenshots in -------------------------------------------------
    def _signature(self) -> tuple:
        return tuple(s.uid for s in self.shots)

    def _stage(self, img: Optional[QImage], label: str) -> str:
        """Validate one decoded image and add it. Returns '' or why not."""
        if xl.room_left(len(self.shots)) == 0:
            return (f"{label} was left out — the limit is {xl.MAX_IMAGES} "
                    "screenshots at a time. Remove one first.")
        if img is None or img.isNull():
            return f"{label} couldn't be decoded as an image."
        problem = xl.check_dimensions(img.width(), img.height(), label)
        if problem:
            return problem
        self._uid += 1
        self.shots.append(Shot(
            img, label, make_thumb(img, ThumbStrip.TILE_W, ThumbStrip.TILE_H), self._uid))
        return ""

    def _after_add(self, added: int, problems: list) -> None:
        if added:
            self.current = len(self.shots) - 1
        shown = problems[:4]
        if len(problems) > 4:
            shown.append(f"…and {len(problems) - 4} more left out.")
        self._set_notice("\n".join(shown))
        self._refresh_shots()
        self._render()

    def add_image(self, img: Optional[QImage], label: str) -> bool:
        problem = self._stage(img, label)
        self._after_add(0 if problem else 1, [problem] if problem else [])
        return not problem

    def add_files(self, paths: list) -> int:
        """Type and size are checked before a file is opened as an image."""
        added, problems = 0, []
        for path in paths:
            name = Path(path).name or str(path)
            problem = xl.check_image_file(path)
            if not problem:
                reader = QImageReader(path)
                reader.setDecideFormatFromContent(True)
                reader.setAutoTransform(True)
                size = reader.size()
                if size.isValid():
                    problem = xl.check_dimensions(size.width(), size.height(), name)
                if not problem:
                    problem = self._stage(reader.read(), name)
            if problem:
                problems.append(problem)
            else:
                added += 1
        self._after_add(added, problems)
        return added

    def _take(self, mime, image, label: str, nothing: str) -> None:
        """From the clipboard or a drop: local image files, or a bitmap.
        Web addresses are never fetched."""
        files = [u.toLocalFile() for u in mime.urls() if u.isLocalFile()] \
            if mime.hasUrls() else []
        if files:
            self.add_files(files)
        elif mime.hasImage():
            img = image()
            if isinstance(img, QPixmap):
                img = img.toImage()
            self.add_image(img if isinstance(img, QImage) else None, label)
        else:
            self._set_notice(nothing)

    def paste(self) -> None:
        clipboard = QApplication.clipboard()
        self._take(
            clipboard.mimeData(), clipboard.image, "pasted",
            "The clipboard doesn't hold an image. Snip one with Win+Shift+S, "
            "then press Ctrl+V here.")

    def browse(self) -> None:
        start = self._last_dir if os.path.isdir(self._last_dir) else ""
        if not start:
            shots = Path.home() / "Pictures" / "Screenshots"
            start = str(shots if shots.is_dir() else Path.home())
        paths, _ = QFileDialog.getOpenFileNames(
            self.window(), "Add screenshots", start,
            "Images (*.png *.jpg *.jpeg *.webp *.gif *.bmp);;All files (*)")
        if paths:
            self._last_dir = str(Path(paths[0]).parent)
            xl.save_settings({"excel_last_dir": self._last_dir})
            self.add_files(paths)

    def capture_screen(self) -> None:
        if xl.room_left(len(self.shots)) == 0:
            self._set_notice(f"The limit is {xl.MAX_IMAGES} screenshots at a time. "
                             "Remove one first.")
            return

        def got(img: Optional[QImage]) -> None:
            if img is None or img.isNull():
                self._set_notice("Screen capture failed. Snip with Win+Shift+S and paste instead.")
            else:
                self.add_image(img, "screen capture")

        self.capture(got)

    def dragEnterEvent(self, e) -> None:  # noqa: N802
        mime = e.mimeData()
        if mime.hasImage() or (mime.hasUrls() and any(u.isLocalFile() for u in mime.urls())):
            e.acceptProposedAction()
            self.strip.drop_hint = True
            self.strip.update()
        else:
            e.ignore()

    def dragLeaveEvent(self, _e) -> None:  # noqa: N802
        self.strip.drop_hint = False
        self.strip.update()

    def dropEvent(self, e) -> None:  # noqa: N802
        self.strip.drop_hint = False
        mime = e.mimeData()
        self._take(mime, mime.imageData, "dropped", "That drop didn't contain an image.")
        e.acceptProposedAction()

    def eventFilter(self, obj, event) -> bool:  # noqa: N802
        # Ctrl+V in the context box: an image goes to the strip, text pastes as text.
        if obj is self.context and event.type() == QEvent.KeyPress \
                and event.matches(QKeySequence.Paste):
            mime = QApplication.clipboard().mimeData()
            if mime.hasImage() or (mime.hasUrls() and any(u.isLocalFile() for u in mime.urls())):
                self.paste()
                return True
        return super().eventFilter(obj, event)

    def keyPressEvent(self, e) -> None:  # noqa: N802
        # Enter analyzes — unless the keypress bubbled up from an answer block
        # someone is selecting text in (a stray Enter there shouldn't re-send).
        if e.key() in (Qt.Key_Return, Qt.Key_Enter) and not self.busy:
            focus = QApplication.focusWidget()
            in_answer = (isinstance(focus, QTextBrowser) and focus is not self
                         and self.isAncestorOf(focus))
            if not in_answer:
                self.analyze()
                return
        super().keyPressEvent(e)

    # ---- screenshots: order, selection, preview ------------------------
    def _pick(self, i: int) -> None:
        if 0 <= i < len(self.shots):
            self.current = i
            self._want_preview(True)

    def _remove(self, i: int) -> None:
        if not 0 <= i < len(self.shots):
            return
        del self.shots[i]
        if self.current > i or self.current >= len(self.shots):
            self.current -= 1
        self._set_notice("")
        self._refresh_shots()
        self._render()

    def _move(self, i: int, j: int) -> None:
        if not (0 <= i < len(self.shots) and 0 <= j < len(self.shots)) or i == j:
            return
        self.shots.insert(j, self.shots.pop(i))
        self.current = j
        self._refresh_shots()
        self._render()

    def _want_preview(self, wanted: bool) -> None:
        if wanted != self.preview_wanted:
            self.preview_wanted = wanted
            xl.save_settings({"excel_preview": wanted})
        self._refresh_shots()

    def _refresh_shots(self) -> None:
        n = len(self.shots)
        self.current = max(0, min(self.current, n - 1)) if n else -1
        self.strip.set_items([s.thumb for s in self.shots], self.current)
        self.count.setText(f"{n} of {xl.MAX_IMAGES}" if n else "")
        self._update_go()

        if n:
            shot = self.shots[self.current]
            if shot.uid != self._viewed:
                self._viewed = shot.uid
                self.view.set_image(shot.image)
            self.pv_title.setText(
                f"Screenshot {self.current + 1} of {n}  ·  {shot.label}  ·  "
                f"{shot.image.width()}×{shot.image.height()}")
        else:
            self._viewed = -1
            self.view.set_image(None)
            self.pv_title.setText("")

        wide = self.preview_wanted and n > 0
        if wide != self.wide:
            self.wide = wide
            self.preview.setVisible(wide)
            self.wide_changed.emit(wide)

    def _show_shot(self, i: int) -> None:
        self._pick(i)

    # ---- analyze --------------------------------------------------------
    def _update_go(self) -> None:
        n = len(self.shots)
        if self.busy:
            self.btn_go.text, self.btn_go.glyph, self.btn_go.primary = "Cancel", "stop", False
            self.btn_go.setEnabled(True)
        else:
            self.btn_go.text = "Analyze" if n <= 1 else f"Analyze {n} screenshots"
            self.btn_go.glyph, self.btn_go.primary = "send", True
            self.btn_go.setEnabled(n > 0)
        self.btn_go.update()

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        if busy:
            self._tick.start()
        else:
            self._tick.stop()
        self._update_go()
        self.busy_changed.emit(busy)
        self._render()

    def analyze(self) -> None:
        if self.busy:
            self.cancel()
            return
        if not self.shots:
            self._set_notice("Add a screenshot first — Ctrl+V pastes one.")
            return
        context = self.context.text().strip()[:xl.MAX_CONTEXT_CHARS]
        xl.save_settings({"excel_context": context})

        self._token += 1
        worker = ExcelWorker(
            self._token, [(s.image, s.label) for s in self.shots],
            context, self.model, self.client_factory)
        worker.signals.phase.connect(self._on_phase)
        worker.signals.done.connect(self._on_done)
        worker.signals.failed.connect(self._on_failed)
        self._cancel = worker.cancel
        self._sent_sig = self._signature()
        self._phase = "encoding"
        self._started = time.perf_counter()
        self.error_text = ""
        self._set_notice("")
        self._set_busy(True)
        self.pool.start(worker)

    def cancel(self) -> None:
        if not self.busy:
            return
        if self._cancel is not None:
            self._cancel.set()
        self._token += 1                # whatever is still in flight is now stale
        self._set_busy(False)
        self.meta.setText("cancelled")

    @Slot(int, str)
    def _on_phase(self, token: int, phase: str) -> None:
        if token == self._token and self.busy:
            self._phase = phase
            self._update_loading()

    @Slot(int, object)
    def _on_done(self, token: int, analysis) -> None:
        if token != self._token:
            return
        self.analysis = analysis
        self._answered_sig = self._sent_sig
        self.error_text = ""
        self._set_busy(False)
        bits = [f"{analysis.seconds:.1f}s",
                f"{analysis.input_tokens / 1000:.1f}k tokens in",
                f"{analysis.output_tokens:,} out"]
        if analysis.served_by and not analysis.served_by.startswith(analysis.model):
            bits.insert(0, f"answered by {xl.short_model(analysis.served_by)}")
        self.meta.setText(" · ".join(bits))
        self.outcome.emit("ok")

    @Slot(int, str, bool)
    def _on_failed(self, token: int, message: str, retryable: bool) -> None:
        if token != self._token:
            return
        self.error_text = message
        self.error_retryable = retryable
        self._set_busy(False)
        self.meta.setText("failed")
        self.outcome.emit("error")

    # ---- what the answers area shows -----------------------------------
    def _set_notice(self, text: str) -> None:
        self.notice_text = text
        if text:
            self.notice.set_html(
                f'<div style="color:{C_WARN};font-size:11px;line-height:150%;">'
                f'{_esc(text)}</div>')
        self.notice.setVisible(bool(text))

    def _clear_results(self) -> None:
        # If the keyboard is inside a block about to be thrown away (text was
        # being selected), hand it to the page so it doesn't leave with it.
        focus = QApplication.focusWidget()
        if focus is not None and self.results.isAncestorOf(focus):
            self.setFocus()
        while self.results_lay.count() > 1:         # keep the trailing stretch
            item = self.results_lay.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.setParent(None)
                widget.deleteLater()

    def _add(self, widget: QWidget) -> None:
        self.results_lay.insertWidget(
            self.results_lay.count() - 1, widget, 0, Qt.AlignLeft | Qt.AlignTop)

    def _size_results(self) -> None:
        """The list's height is the sum of its fixed-size parts — stated, not
        left for the scroll area to work out."""
        heights = [self.results_lay.itemAt(i).widget().height()
                   for i in range(self.results_lay.count() - 1)]
        gaps = self.results_lay.spacing() * max(0, len(heights) - 1)
        self.results.setFixedHeight(max(1, sum(heights) + gaps))

    def _block(self, markup: str) -> AutoText:
        block = AutoText(self.results, width=self.RESULT_W)
        block.set_html(markup)
        return block

    def _hint(self) -> str:
        cap = ("background:#2B2622;color:#CDC3B7;"
               "font-family:'Cascadia Mono','Consolas',monospace;font-size:10px;")
        n = len(self.shots)
        if n:
            return (
                f'<div style="margin-top:6px;color:{C_MUTED};font-size:11px;line-height:160%;">'
                f'{n} screenshot{"s" if n != 1 else ""} ready, numbered in the order '
                'they&rsquo;ll be read. Add your Excel version if it matters, then press '
                '<b>Analyze</b>.</div>'
                f'<div style="margin-top:9px;color:{C_FAINT};font-size:11px;line-height:160%;">'
                'If a question and its worksheet are in different screenshots, add both '
                '&mdash; they&rsquo;re read together.</div>')
        rows = [("Ctrl + V", "paste a screenshot"),
                ("Win + Shift + S", "snip part of the screen first"),
                ("Enter", "analyze")]
        table = "".join(
            f'<tr><td style="padding:3px 10px 3px 0;"><span style="{cap}">&nbsp;{k}&nbsp;</span></td>'
            f'<td style="padding:3px 0;color:{C_FAINT};font-size:11px;">{v}</td></tr>'
            for k, v in rows)
        return (
            f'<div style="margin-top:6px;color:{C_MUTED};font-size:11px;line-height:160%;'
            'margin-bottom:12px;">Screenshots of Excel questions in, one answer per '
            'question out: the formula ready to copy and the cell it goes in, the menu '
            'steps, or the multiple-choice letter.</div>'
            f'<table cellspacing="0" cellpadding="0">{table}</table>')

    def _update_loading(self) -> None:
        if not self.busy:
            return
        n = len(self._sent_sig)
        shots = f"{n} screenshot{'s' if n != 1 else ''}"
        secs = int(time.perf_counter() - self._started)
        line = {
            "encoding": f"Preparing {shots}…",
            "sent": f"Claude is reading {shots}…",
            "writing": "Writing the answers…",
        }.get(self._phase, "Working…")
        self.meta.setText(f"working · {secs}s")
        if self._loading is not None:
            before = self._loading.height()
            self._loading.set_html(
                f'<div style="margin-top:6px;color:{C_TEXT};font-size:12px;">{line}</div>'
                f'<div style="color:{C_FAINT};font-size:10px;margin-top:6px;line-height:150%;">'
                f'{_esc(xl.short_model(self.model))} · {secs}s · '
                f'{"all " + shots + " in " if n > 1 else ""}one request</div>')
            if self._loading.height() != before:
                self._size_results()

    def _error_block(self) -> QWidget:
        box = QWidget(self.results)
        box.setFixedWidth(self.RESULT_W)
        col = QVBoxLayout(box)
        col.setContentsMargins(0, 6, 0, 0)
        col.setSpacing(10)
        col.addWidget(self._block(
            f'<div style="color:{C_DANGER};font-size:11px;font-weight:600;'
            'margin-bottom:6px;">Couldn&rsquo;t analyze</div>'
            f'<div style="color:{C_MUTED};font-size:11px;line-height:158%;">'
            f'{_esc(self.error_text)}</div>'
            f'<div style="color:{C_FAINT};font-size:10px;margin-top:8px;">'
            'Your screenshots are still here.</div>'))
        if self.error_retryable:
            row = QHBoxLayout()
            retry = PillButton("Retry", primary=True, parent=box)
            retry.setFixedHeight(30)
            retry.setFixedWidth(96)
            retry.clicked.connect(self.analyze)
            row.addWidget(retry)
            row.addStretch(1)
            col.addLayout(row)
        lock_height(box)
        return box

    def _render(self) -> None:
        self._clear_results()
        self._loading = None
        try:
            self._fill_results()
        finally:
            self._size_results()

    def _fill_results(self) -> None:
        if self.busy:
            self._loading = self._block("")
            self._add(self._loading)
            self._update_loading()
            return
        if self.error_text:
            self._add(self._error_block())
            return
        if self.analysis is None:
            self._add(self._block(self._hint()))
            return

        a = self.analysis
        if self._signature() != self._answered_sig:
            self._add(self._block(
                f'<div style="color:{C_WARN};font-size:11px;line-height:150%;">'
                'The screenshots changed after these answers. Press Analyze to '
                'update them.</div>'))
        if a.notes:
            self._add(self._block(
                f'<div style="color:{C_MUTED};font-size:11px;line-height:155%;">'
                f'<span style="color:{C_TEXT};font-weight:600;">Note</span> &nbsp;'
                f'{_esc(a.notes)}</div>'))
        if not a.questions and not a.notes:
            self._add(self._block(
                f'<div style="color:{C_MUTED};font-size:11px;line-height:155%;">'
                'No Excel question was found in these screenshots.</div>'))
        for q in a.questions:
            card = ResultCard(q, self.RESULT_W, self.results)
            card.show_shot.connect(self._show_shot)
            self._add(card)
        self.scroll.verticalScrollBar().setValue(0)

    # ---- footer ---------------------------------------------------------
    def pick_model(self) -> None:
        menu = QMenu(self)
        menu.setStyleSheet(MENU_QSS)
        entries = list(xl.MODEL_CHOICES)
        if self.model not in [m for m, _, _ in entries]:
            entries.append((self.model, self.model, "custom"))
        for model, name, note in entries:
            mark = "●  " if model == self.model else "     "
            action = menu.addAction(f"{mark}{name}  ·  {note}")
            action.triggered.connect(lambda _=False, m=model: self.set_model(m))
        menu.exec(QCursor.pos())

    def set_model(self, model: str) -> None:
        self.model = model
        xl.save_settings({"excel_model": model})
        set_link_text(self.btn_model, xl.short_model(model))
        self.meta.setText(f"model: {xl.short_model(model)}")

    def copy_all(self) -> None:
        if self.analysis and (self.analysis.questions or self.analysis.notes):
            QApplication.clipboard().setText(xl.as_plain_text(self.analysis))
            self.meta.setText("copied every answer")

    def clear(self) -> None:
        if self.busy:
            self.cancel()
        self.shots.clear()
        self.analysis = None
        self.error_text = ""
        self._answered_sig = ()
        self._set_notice("")
        self.meta.setText("")
        self._refresh_shots()
        self._render()


# --------------------------------------------------------------------------
# API key prompt: on a first run with no key, and from the tray menu
# --------------------------------------------------------------------------

KEY_HELP = (
    "Paste your Anthropic API key.\n\n"
    "Get one at console.anthropic.com → API Keys (it starts with sk-ant-).\n"
    "It is saved on this PC only, encrypted for your Windows account."
)


def _say(win: "OverlayWindow", text: str) -> None:
    """A short status line in the footer of whichever tab is showing."""
    label = win.excel.meta if win.stack.currentIndex() == 1 else win.meta
    label.setText(text)


def ensure_api_key(win: "OverlayWindow", force: bool = False) -> bool:
    """Ask for a key when there is none (always, with force). What is typed
    is masked, and it goes straight to save_api_key, encrypted."""
    if api_key() and not force:
        return True
    from PySide6.QtWidgets import QInputDialog
    dlg = QInputDialog(win)
    dlg.setWindowTitle(f"{APP_NAME} - API key")
    dlg.setLabelText(KEY_HELP)
    dlg.setTextEchoMode(QLineEdit.Password)
    dlg.setWindowFlags(dlg.windowFlags() | Qt.WindowStaysOnTopHint)
    dlg.setStyleSheet(
        f"QDialog{{background:{C_CARD};}}"
        f"QLabel{{color:{C_TEXT};font-size:12px;}}"
        f"QLineEdit{{background:{C_CARD_HI};color:{C_TEXT};border:1px solid {C_LINE};"
        f"border-radius:{R_CTRL}px;padding:7px 9px;}}"
        f"QPushButton{{background:{C_CARD_HI};color:{C_TEXT};border:1px solid {C_LINE};"
        f"border-radius:8px;padding:6px 16px;}}"
        f"QPushButton:default{{background:{C_ACCENT};color:#1A120C;border:none;}}"
    )
    dlg.resize(440, dlg.sizeHint().height())
    accepted = dlg.exec()
    value = dlg.textValue().strip()
    dlg.setTextValue("")                # don't leave the key sitting in a widget
    dlg.deleteLater()
    if not accepted or not value:
        return bool(api_key())
    try:
        save_api_key(value)
    except OSError:
        _say(win, "could not save the API key")
        return False
    win._client = None                  # the next request uses the new key
    if os.environ.get("ANTHROPIC_API_KEY", "").strip():
        _say(win, "API key saved · ANTHROPIC_API_KEY in the environment is used first")
    else:
        _say(win, "API key saved")
    return True


def forget_api_key(win: "OverlayWindow") -> None:
    """Tray: Forget saved API key. Removes only this app's own saved key."""
    try:
        removed = forget_saved_key()
    except OSError:
        _say(win, "could not remove the saved API key")
        return
    win._client = None
    if not removed:
        _say(win, "no saved API key to forget")
    elif api_key():
        _say(win, "saved key removed · a key from the environment is still used")
    else:
        _say(win, "saved API key removed")


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------

def quit_app(app: QApplication) -> None:
    """Qt 6 turns quit() into a close request to every window first, and the
    overlay refuses close (it hides instead) — so a bare app.quit() was
    silently cancelled and Quit did nothing. Flag it, then leave the loop."""
    app.setProperty("quitting", True)
    app.exit(0)


def main() -> int:
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument(
        "--version", action="version", version=f"{APP_NAME} {__version__}",
    )
    parser.add_argument(
        "--excel-model", default="", metavar="MODEL_ID",
        help="model for the Excel tab, this run only (default: the one picked "
             f"in the tab's footer, else {xl.DEFAULT_MODEL})",
    )
    parser.add_argument(
        "--self-test", action="store_true",
        help="headless check: render the window offscreen, capture the screen, "
             "and print a report instead of showing a UI (no API call)",
    )
    # --- acceptance-test harness (drives the real UI, makes real API calls, exits)
    parser.add_argument("--demo", choices=("text", "screen", "excel"),
                        help=argparse.SUPPRESS)
    parser.add_argument("--demo-q", default="", help=argparse.SUPPRESS)
    parser.add_argument("--demo-out", default="", help=argparse.SUPPRESS)
    parser.add_argument("--demo-images", default="", help=argparse.SUPPRESS)  # a.png;b.png
    args = parser.parse_args()

    if args.self_test:
        return self_test()
    if args.demo == "excel":
        _use_scratch_settings()         # a test run must not rewrite the user's preferences

    QApplication.setAttribute(Qt.AA_DontCreateNativeWidgetSiblings, True)
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setQuitOnLastWindowClosed(False)

    base = QFont(FONT_STACK[0], 10)
    base.setFamilies(FONT_STACK)
    app.setFont(base)

    icon = app_icon()
    app.setWindowIcon(icon)

    win = OverlayWindow(excel_model=args.excel_model.strip())

    bridge = HotkeyBridge()
    bridge.fired.connect(win.toggle, Qt.QueuedConnection)
    hotkey_ok, hotkey_note = install_hotkey(bridge)

    tray = QSystemTrayIcon(icon, app)
    tray.setToolTip(
        f"{APP_NAME} — Ctrl+Alt+Space" if hotkey_ok
        else f"{APP_NAME} — hotkey unavailable, use this tray icon"
    )
    menu = QMenu()
    act_show = QAction("Show / hide", menu)
    act_shot = QAction("Ask with screen", menu)
    act_new = QAction("New conversation", menu)
    act_excel = QAction("Excel questions", menu)
    act_excel.triggered.connect(lambda: (win.show_animated(), win.set_page("excel")))
    act_key = QAction("Set API key…", menu)
    act_key.triggered.connect(lambda: (win.show_animated(), ensure_api_key(win, force=True)))
    act_forget = QAction("Forget saved API key", menu)
    act_forget.triggered.connect(lambda: (win.show_animated(), forget_api_key(win)))
    act_quit = QAction("Quit", menu)
    act_show.triggered.connect(win.toggle)
    act_shot.triggered.connect(lambda: (win.show_animated(), win.ask(True)))
    act_new.triggered.connect(lambda: (win.show_animated(), win.new_conversation()))
    act_quit.triggered.connect(lambda: quit_app(app))
    for a in (act_show, act_excel, act_shot, act_new):
        menu.addAction(a)
    menu.addSeparator()
    menu.addAction(act_key)
    menu.addAction(act_forget)
    menu.addSeparator()
    menu.addAction(act_quit)
    menu.setStyleSheet(MENU_QSS)
    tray.setContextMenu(menu)
    tray.activated.connect(
        lambda reason: win.toggle()
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick) else None
    )
    tray.show()

    win.set_page("excel")
    win.show_animated()
    if not args.demo:
        QTimer.singleShot(450, lambda: ensure_api_key(win))   # no key yet: ask for one
    if not hotkey_ok:
        _say(win, f"hotkey unavailable — use the tray icon ({hotkey_note[:40]})")

    print(f"hotkey: {'ctrl+alt+space registered' if hotkey_ok else 'FAILED -> tray fallback: ' + hotkey_note}")
    print(f"tray icon visible: {tray.isVisible()}")

    def cleanup() -> None:
        """`keyboard` installs a non-daemon hook thread that outlives
        app.exec(). Without this, Quit leaves a zombie process still holding
        Ctrl+Alt+Space, and the next launch's hotkey silently does nothing."""
        try:
            import keyboard
            keyboard.unhook_all()
        except Exception:
            pass
        try:
            tray.hide()
        except Exception:
            pass

    app.aboutToQuit.connect(cleanup)

    if args.demo:
        _run_demo(app, win, args)

    code = app.exec()
    cleanup()
    sys.stdout.flush()
    sys.stderr.flush()
    os._exit(code)  # hard stop: nothing left to unwind, and it guarantees exit


def _use_scratch_settings() -> None:
    """Point the Excel tab's preferences at a throwaway file for test runs,
    beside the real settings.json (which stays untouched)."""
    xl.SETTINGS_PATH = xl.DATA_DIR / "test-settings.json"
    try:
        xl.SETTINGS_PATH.unlink()
    except OSError:
        pass


def _run_excel_demo(app: QApplication, win: "OverlayWindow", args) -> None:
    """Drive the real Excel tab end to end: load --demo-images through the
    same path as 'Add files', press Analyze (a live API call), wait, save a
    picture of the window, print what came back. Prints answers, never pixels."""
    paths = [p.strip() for p in args.demo_images.split(";") if p.strip()]
    state = {"started": False, "ticks": 0}

    def kick() -> None:
        win.set_page("excel")
        win.excel.context.setText(args.demo_q)
        added = win.excel.add_files(paths)
        print(f"staged: {added} of {len(paths)} · window {win.width()}x{win.height()}")
        win.excel.analyze()
        state["started"] = True

    def poll() -> None:
        state["ticks"] += 1
        if not state["started"] or (win.excel.busy and state["ticks"] < 720):
            return
        timer.stop()
        QTimer.singleShot(900, finish)

    def finish() -> None:
        win.raise_()
        QApplication.processEvents()
        ex = win.excel
        if args.demo_out:
            win.grab().save(args.demo_out, "PNG")
            print(f"window shot: {args.demo_out}")
        print("----- META -----")
        print(ex.meta.text().encode("ascii", "replace").decode())
        print("----- NOTICE -----")
        print(ex.notice_text.encode("ascii", "replace").decode())
        print("----- RESULT -----")
        if ex.error_text:
            print("ERROR:", ex.error_text.encode("ascii", "replace").decode(),
                  "| retryable:", ex.error_retryable)
        elif ex.analysis is not None:
            print(json.dumps({"questions": ex.analysis.questions,
                              "notes": ex.analysis.notes}, indent=2))
        print("----- END -----")
        quit_app(app)

    QTimer.singleShot(1100, kick)
    timer = QTimer(win)
    timer.timeout.connect(poll)
    timer.start(250)


def _run_demo(app: QApplication, win: "OverlayWindow", args) -> None:
    """Drive the real UI for the acceptance tests, screenshot, print, quit."""
    if args.demo == "excel":
        _run_excel_demo(app, win, args)
        return
    state = {"asked": False, "elapsed": 0}

    def kick() -> None:
        win.set_page("ask")
        win.input.setPlainText(args.demo_q)
        win.ask(with_screen=(args.demo == "screen"))
        state["asked"] = True

    def poll() -> None:
        state["elapsed"] += 1
        if not state["asked"]:
            return
        if win.busy and state["elapsed"] < 400:
            return
        timer.stop()
        QTimer.singleShot(700, finish)

    def finish() -> None:
        win.raise_()
        QApplication.processEvents()
        time.sleep(0.25)
        if args.demo_out:
            shot = grab_primary()
            if shot is not None and not shot.isNull():
                shot.save(args.demo_out, "PNG")
                print(f"desktop shot: {args.demo_out}")
            widget = win.grab()
            widget.save(args.demo_out.replace(".png", ".card.png"), "PNG")
        print("----- META -----")
        print(win.meta.text())
        print("----- ANSWER -----")
        print(win.answer.toPlainText().strip())
        print("----- END -----")
        quit_app(app)

    QTimer.singleShot(1100, kick)
    timer = QTimer(win)
    timer.timeout.connect(poll)
    timer.start(250)


def self_test() -> int:
    """Headless smoke test (CI and the build run it). Prints, never shows a UI
    on screen, never calls the API. A missing API key is only a warning."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    _use_scratch_settings()             # the test must not rewrite real preferences
    app = QApplication(sys.argv)
    ok = True
    on_ci = os.environ.get("CI", "").strip().lower() == "true"

    print(f"[ok] {APP_NAME} {__version__}")
    win = OverlayWindow()
    win.show()
    app.processEvents()
    print(f"[ok] window built: {win.width()}x{win.height()}")

    img = grab_primary()
    if img is None or img.isNull():
        if on_ci:                       # a CI runner may have no desktop to capture
            print("[warn] screen capture returned nothing (CI, no interactive desktop)")
        else:
            print("[FAIL] screen capture returned nothing")
            ok = False
    else:
        b64, w, h = image_to_jpeg_b64(img)
        print(f"[ok] capture {img.width()}x{img.height()} -> {w}x{h}, "
              f"{len(b64)} b64 chars")
        if max(w, h) > MAX_IMAGE_EDGE:
            print("[FAIL] long edge exceeds the vision ceiling")
            ok = False

    if api_key():
        print("[ok] API key found")
    else:
        print("[warn] no API key yet (the app asks for one on first run)")

    # key storage: encrypt and decrypt a dummy value in memory (no file written)
    if sys.platform == "win32":
        dummy = "sk-ant-self-test-not-a-real-key"
        try:
            sealed = _dpapi(dummy.encode("utf-8"), protect=True)
            good = (dummy.encode("utf-8") not in sealed
                    and _dpapi(sealed, protect=False).decode("utf-8") == dummy)
        except OSError as exc:
            good = False
            print(f"[FAIL] key storage: DPAPI unavailable ({exc.strerror or type(exc).__name__})")
        else:
            print("[ok] key storage: DPAPI round trip" if good
                  else "[FAIL] key storage: DPAPI round trip")
        ok = ok and good
    else:
        print("[warn] key storage needs Windows (DPAPI); not checked here")

    sample = "# Head\n\nSome **bold** and `code`.\n\n- one\n- two\n\n```py\nx = 1\n```\n"
    out = md_to_html(sample)
    for needle in ("<b>", "<code", "<li", "Head"):
        if needle not in out:
            print(f"[FAIL] markdown renderer missing {needle}")
            ok = False
    print("[ok] markdown renderer")

    ok = _self_test_excel(app, win) and ok

    app.quit()
    return 0 if ok else 1


def _self_test_excel(app: QApplication, win: "OverlayWindow") -> bool:
    """Excel tab, offline: no API call is made here."""
    ok = True

    def check(cond: bool, label: str) -> None:
        nonlocal ok
        print(f"[ok] {label}" if cond else f"[FAIL] {label}")
        ok = ok and bool(cond)

    ex = win.excel
    win.set_page("excel")
    app.processEvents()
    check(win.stack.currentIndex() == 1 and win.height() == min(
        EXCEL_H, QGuiApplication.primaryScreen().availableGeometry().height() - 12),
        f"excel page builds and switches ({win.width()}x{win.height()})")

    # file-type sniffing goes by content, not by name
    check(xl.sniff_image_kind(b"\x89PNG\r\n\x1a\n" + b"\0" * 8) == "png"
          and xl.sniff_image_kind(b"\xff\xd8\xff\xe0" + b"\0" * 12) == "jpeg"
          and xl.sniff_image_kind(b"RIFF\0\0\0\0WEBPVP8 ") == "webp"
          and xl.sniff_image_kind(b"%PDF-1.7\n" + b"\0" * 7) is None
          and xl.sniff_image_kind(b"just some text!!") is None,
          "image type is read from the file's bytes")
    check(bool(xl.check_dimensions(20, 20)) and bool(xl.check_dimensions(0, 0))
          and bool(xl.check_dimensions(20000, 20000)) and not xl.check_dimensions(1200, 700),
          "too-small, empty and oversized images are refused")

    # staging: order, limit, removal
    def sheet(shade: int) -> QImage:
        img = QImage(900, 500, QImage.Format_RGB32)
        img.fill(QColor(shade, shade, shade))
        return img

    for i in range(xl.MAX_IMAGES + 2):
        ex.add_image(sheet(120 + i * 8), f"test {i + 1}")
    check(len(ex.shots) == xl.MAX_IMAGES and "limit" in ex.notice_text,
          f"stops at {xl.MAX_IMAGES} screenshots and says why")
    first = ex.shots[0].uid
    ex._move(0, 1)
    check(ex.shots[1].uid == first and ex.current == 1, "screenshots can be reordered")
    ex._remove(1)
    check(len(ex.shots) == xl.MAX_IMAGES - 1 and all(s.uid != first for s in ex.shots),
          "a screenshot can be removed")
    check(ex.add_image(QImage(), "blank") is False and "decoded" in ex.notice_text,
          "an undecodable image is refused")
    app.processEvents()
    check(ex.wide == ex.preview_wanted and (not ex.wide or win.width() > WIN_W),
          f"preview pane {'opens beside the answers' if ex.wide else 'stays closed'} "
          f"({win.width()}x{win.height()})")

    # encoding: lossless, inside the API's limits, never larger than the ceiling
    big = QImage(4000, 2400, QImage.Format_RGB32)
    big.fill(QColor("#FFFFFF"))
    enc = encode_screenshot(big, "big")
    check(enc.media_type == "image/png" and max(enc.width, enc.height) <= xl.MAX_EDGE
          and enc.nbytes <= xl.API_IMAGE_BYTES and "base64" not in repr(enc)
          and enc.data_b64[:12] not in repr(enc),
          f"screenshot encoding: {enc!r}")

    # answer parsing, formula cleaning, risky-formula warning
    sample = json.dumps({"questions": [{
        "number": "4", "question": "Total East units", "kind": "formula",
        "answer": "31", "option": "", "formula": '`=SUMIF(A2:A9,"East",C2:C9)`',
        "cell": "E11", "steps": [], "explanation": "Adds matching rows.",
        "read_from_sheet": "A2:A9, C2:C9", "screenshots": [1, 9],
        "needs_clearer_image": False, "missing_detail": ""}], "notes": ""})
    qs, _notes = xl.parse_result(sample, 2)
    check(len(qs) == 1 and qs[0]["formula"] == '=SUMIF(A2:A9,"East",C2:C9)'
          and qs[0]["screenshots"] == [1] and qs[0]["warning"] == "",
          "answers parse; the formula is stripped to exactly what gets pasted")
    check(bool(xl.formula_warning("=cmd|'/c calc.exe'!A1"))
          and bool(xl.formula_warning('=WEBSERVICE("http://x.test")'))
          and not xl.formula_warning('=IF(A1="a|b",1,0)')
          and not xl.formula_warning("=VLOOKUP(F2,A2:C8,3,FALSE)"),
          "formulas that would run a program or reach the web are flagged")
    try:
        xl.parse_result("not json", 1)
        check(False, "a garbled reply is reported, not shown")
    except xl.AnalysisError:
        check(True, "a garbled reply is reported, not shown")
    rules = " ".join(xl.SYSTEM_PROMPT.split())
    ask = " ".join(b["text"] for b in xl.build_content([], "") if b["type"] == "text")
    check("that is the whole job" in rules
          and "Where the sheet is being completed is not your concern" in rules
          and "Only Excel questions get an entry" in rules
          and "never say what else is on screen" in rules
          and "Leave everything that is not an Excel question" in ask,
          "the instructions keep Claude on the Excel question and its worksheet only")

    # results render one card per question, with a working Copy formula button
    ex.analysis = xl.Analysis(questions=qs, notes="", model=ex.model)
    ex._answered_sig = ex._signature()
    ex._render()
    app.processEvents()
    cards = ex.results.findChildren(ResultCard)
    check(len(cards) == 1 and cards[0].btn_copy is not None, "one card per question, with Copy formula")
    if cards and cards[0].btn_copy is not None:
        cards[0].copy_formula()
        check(QApplication.clipboard().text() == '=SUMIF(A2:A9,"East",C2:C9)',
              "Copy formula puts exactly the formula on the clipboard")

    ex.clear()
    win.set_page("ask")
    app.processEvents()
    check((win.width(), win.height()) == (WIN_W, WIN_H) and not ex.shots,
          "back on Ask the window returns to its normal size")
    return ok


if __name__ == "__main__":
    sys.exit(main())
