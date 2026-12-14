"""Drawing shared by the promo video and the README pictures.

A spreadsheet on a desktop, keycaps, captions and a cursor are drawn here with QPainter. The Excel
Overlay window itself is never drawn by hand: `capture_states()` builds the real window from
app/overlay.py, offscreen, puts it into each state the video needs, and grabs it. Nothing is
captured from a real screen and no API call is made: the answer card is filled from a fixed
result, the same answer the app returned for this kind of sheet in testing.
"""
from __future__ import annotations

import math
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
APP = os.path.join(ROOT, "app")

from PySide6.QtCore import QPointF, QRectF, Qt  # noqa: E402
from PySide6.QtGui import (  # noqa: E402
    QColor, QFont, QFontDatabase, QFontMetricsF, QImage, QLinearGradient, QPainter,
    QPainterPath, QPen, QRadialGradient,
)

W, H = 1920, 1080

# the app's own colours
SHELL = QColor("#191715")
TEXT = QColor("#EFEAE3")
MUTED = QColor("#948B80")
ACCENT = QColor("#C9694B")
ACCENT_HI = QColor("#DE8362")
XL_BAR = QColor("#1E6B41")
XL_SEL = QColor("#217346")
GRID = QColor("#E1DFDD")
HEAD_BG = QColor("#F3F2F1")
INK = QColor("#252423")

# ---------------------------------------------------------------- timing helpers


def clamp(t: float, a: float = 0.0, b: float = 1.0) -> float:
    return a if t < a else b if t > b else t


def seg(t: float, a: float, b: float) -> float:
    """0 before a, 1 after b, linear between."""
    return clamp((t - a) / (b - a)) if b > a else float(t >= b)


def ease_out(t: float) -> float:
    t = clamp(t)
    return 1 - (1 - t) ** 3


def ease_in_out(t: float) -> float:
    t = clamp(t)
    return 4 * t * t * t if t < 0.5 else 1 - (-2 * t + 2) ** 3 / 2


def spring(t: float) -> float:
    """0 -> 1 with one soft overshoot."""
    t = clamp(t)
    return 1 - math.exp(-6.5 * t) * math.cos(9.0 * t)


def window(t: float, a: float, b: float, fade: float = 0.25) -> float:
    """Opacity of something shown from a to b, fading in and out."""
    return ease_out(seg(t, a, a + fade)) * (1 - ease_in_out(seg(t, b - fade, b)))


# ---------------------------------------------------------------- fonts


def _family(*names: str) -> str:
    have = set(QFontDatabase.families())
    for n in names:
        if n in have:
            return n
    return names[-1]


def offscreen_setup() -> None:
    """Call before the QApplication is made. Qt's offscreen platform starts with an 800 x 600 screen
    (the window would be squeezed to fit) and without the system fonts: give it a 1920 x 1080
    screen at 2x, so every grab is sharp enough to zoom into, and point it at the Windows fonts.
    Its config path can't hold a drive letter (':' separates platform options), hence the chdir."""
    import json
    import tempfile
    d = tempfile.mkdtemp(prefix="excel-overlay-media-")
    with open(os.path.join(d, "screens.json"), "w", encoding="utf-8") as f:
        json.dump({"screens": [{"name": "media", "x": 0, "y": 0, "width": W * 2, "height": H * 2,
                                "logicalDpi": 96, "logicalBaseDpi": 96, "dpr": 2}]}, f)
    os.chdir(d)
    os.environ["QT_QPA_PLATFORM"] = "offscreen:configfile=screens.json"
    os.environ["QT_QPA_FONTDIR"] = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")


class Fonts:
    def __init__(self) -> None:
        # Qt's offscreen font database lists Windows 11's variable Segoe as one family
        for name in ("Segoe UI Variable Display", "Segoe UI Variable Text"):
            QFont.insertSubstitution(name, "Segoe UI Variable")
        self.display = _family("Segoe UI Variable Display", "Segoe UI Variable", "Segoe UI", "Arial")
        self.ui = _family("Segoe UI Variable Text", "Segoe UI Variable", "Segoe UI", "Arial")
        self.sheet = _family("Aptos", "Segoe UI", "Arial")
        self.mono = _family("Cascadia Mono", "Consolas", "Courier New")

    @staticmethod
    def make(family: str, px: float, weight: int = 400, italic: bool = False) -> QFont:
        f = QFont(family)
        f.setPixelSize(max(1, int(round(px))))
        f.setWeight(QFont.Weight(weight))
        f.setItalic(italic)
        f.setHintingPreference(QFont.PreferNoHinting)
        return f


# ---------------------------------------------------------------- the spreadsheet

COLS = [("A", 150), ("B", 160), ("C", 140), ("D", 150), ("E", 170), ("F", 170), ("G", 170)]
DATA = [
    ("Region", "Rep", "Sales"),
    ("East", "Alvarez", 4200), ("West", "Chen", 3150), ("East", "Okafor", 5600),
    ("North", "Patel", 2900), ("East", "Rossi", 3800), ("South", "Kim", 4450),
    ("West", "Novak", 2700), ("East", "Haddad", 6100),
]
EAST_TOTAL = sum(r[2] for r in DATA[1:] if r[0] == "East")          # 19,700
FORMULA = '=SUMIF(A2:A9,"East",C2:C9)'
QUESTION = "In cell E11, enter a formula that totals Sales for the East region."

TITLE_H, RIBBON_H, FBAR_H, COLHEAD_H, ROW_H, ROWNUM_W, TABS_H = 46, 54, 46, 32, 40, 54, 36
ROWS = 13
SHEET_W = ROWNUM_W + sum(w for _, w in COLS)
SHEET_H = TITLE_H + RIBBON_H + FBAR_H + COLHEAD_H + ROWS * ROW_H + TABS_H


class SheetState:
    def __init__(self) -> None:
        self.selected = ""          # e.g. "E11"
        self.formula_bar = ""       # text in the formula bar
        self.e11 = ""               # what cell E11 shows
        self.e11_flash = 0.0        # 0..1 green wash on E11
        self.editing = False        # E11 shows the formula while being typed


def col_x(i: int) -> float:
    return ROWNUM_W + sum(w for _, w in COLS[:i])


def cell_rect(col: int, row: int) -> QRectF:
    """col 0 = A, row 1 = first sheet row; in sheet-window coordinates."""
    top = TITLE_H + RIBBON_H + FBAR_H + COLHEAD_H + (row - 1) * ROW_H
    return QRectF(col_x(col), top, COLS[col][1], ROW_H)


def snip_rect() -> QRectF:
    """What gets snipped: the column letters, row numbers, data, question box (A1:G12)."""
    top = TITLE_H + RIBBON_H + FBAR_H
    return QRectF(0, top, col_x(7), COLHEAD_H + 12 * ROW_H)


def draw_sheet_window(p: QPainter, fonts: Fonts, st: SheetState) -> None:
    """The spreadsheet window at (0, 0), SHEET_W x SHEET_H."""
    p.save()
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.TextAntialiasing, True)
    outer = QPainterPath()
    outer.addRoundedRect(QRectF(0, 0, SHEET_W, SHEET_H), 12, 12)
    p.setClipPath(outer)
    p.fillRect(QRectF(0, 0, SHEET_W, SHEET_H), QColor("#FFFFFF"))

    # title bar
    p.fillRect(QRectF(0, 0, SHEET_W, TITLE_H), XL_BAR)
    p.setPen(QColor("#FFFFFF"))
    p.setFont(fonts.make(fonts.ui, 17, 600))
    p.drawText(QRectF(0, 0, SHEET_W, TITLE_H), Qt.AlignCenter, "Q3 Sales.xlsx")
    p.setFont(fonts.make(fonts.ui, 18, 400))
    for i, glyph in enumerate(("✕", "□", "–")):
        p.drawText(QRectF(SHEET_W - 52 * (i + 1), 0, 52, TITLE_H), Qt.AlignCenter, glyph)

    # ribbon tabs
    y = TITLE_H
    p.fillRect(QRectF(0, y, SHEET_W, RIBBON_H), QColor("#F7F6F5"))
    p.setFont(fonts.make(fonts.ui, 16, 400))
    x = 24.0
    for i, name in enumerate(("File", "Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View")):
        wtxt = QFontMetricsF(p.font()).horizontalAdvance(name)
        p.setPen(XL_SEL if i == 1 else QColor("#4A4847"))
        p.drawText(QRectF(x, y, wtxt + 4, RIBBON_H), Qt.AlignVCenter | Qt.AlignLeft, name)
        if i == 1:
            p.fillRect(QRectF(x, y + RIBBON_H - 10, wtxt, 3), XL_SEL)
        x += wtxt + 34
    p.fillRect(QRectF(0, y + RIBBON_H - 1, SHEET_W, 1), GRID)

    # formula bar
    y += RIBBON_H
    p.fillRect(QRectF(0, y, SHEET_W, FBAR_H), QColor("#FFFFFF"))
    box = QRectF(10, y + 8, 110, FBAR_H - 16)
    p.setPen(QPen(QColor("#C8C6C4"), 1))
    p.setBrush(Qt.NoBrush)
    p.drawRect(box)
    p.setPen(INK)
    p.setFont(fonts.make(fonts.sheet, 18))
    p.drawText(box.adjusted(10, 0, 0, 0), Qt.AlignVCenter | Qt.AlignLeft, st.selected or "A1")
    p.setPen(QColor("#8A8886"))
    p.setFont(fonts.make(fonts.ui, 19, 400, italic=True))
    p.drawText(QRectF(136, y, 40, FBAR_H), Qt.AlignCenter, "fx")
    p.fillRect(QRectF(180, y + 8, 1, FBAR_H - 16), QColor("#C8C6C4"))
    if st.formula_bar:
        p.setPen(INK)
        p.setFont(fonts.make(fonts.mono, 19))
        p.drawText(QRectF(196, y, SHEET_W - 210, FBAR_H), Qt.AlignVCenter | Qt.AlignLeft, st.formula_bar)
    p.fillRect(QRectF(0, y + FBAR_H - 1, SHEET_W, 1), GRID)

    # column letters
    y += FBAR_H
    p.fillRect(QRectF(0, y, SHEET_W, COLHEAD_H), HEAD_BG)
    sel_col = "ABCDEFGH".find(st.selected[:1]) if st.selected else -1
    sel_row = int(st.selected[1:]) if st.selected[1:].isdigit() else -1
    p.setFont(fonts.make(fonts.sheet, 16))
    for i, (letter, w) in enumerate(COLS):
        r = QRectF(col_x(i), y, w, COLHEAD_H)
        if i == sel_col:
            p.fillRect(r, QColor("#D3E9DB"))
            p.fillRect(QRectF(r.left(), r.bottom() - 2, r.width(), 2), XL_SEL)
        p.setPen(XL_SEL if i == sel_col else QColor("#605E5C"))
        p.drawText(r, Qt.AlignCenter, letter)
        p.fillRect(QRectF(r.right(), y, 1, COLHEAD_H), QColor("#D2D0CE"))
    p.fillRect(QRectF(0, y + COLHEAD_H - 1, SHEET_W, 1), QColor("#D2D0CE"))

    # rows
    y0 = y + COLHEAD_H
    for row in range(1, ROWS + 1):
        ry = y0 + (row - 1) * ROW_H
        nr = QRectF(0, ry, ROWNUM_W, ROW_H)
        p.fillRect(nr, QColor("#D3E9DB") if row == sel_row else HEAD_BG)
        p.setPen(XL_SEL if row == sel_row else QColor("#605E5C"))
        p.setFont(fonts.make(fonts.sheet, 16))
        p.drawText(nr, Qt.AlignCenter, str(row))
        p.fillRect(QRectF(0, ry + ROW_H - 1, SHEET_W, 1), GRID)
    for i in range(len(COLS) + 1):
        p.fillRect(QRectF(col_x(i) if i < len(COLS) else SHEET_W, y0, 1, ROWS * ROW_H), GRID)
    p.fillRect(QRectF(ROWNUM_W - 1, y, 1, COLHEAD_H + ROWS * ROW_H), QColor("#D2D0CE"))

    # data
    for r, values in enumerate(DATA, 1):
        for c, v in enumerate(values):
            rect = cell_rect(c, r).adjusted(12, 0, -12, 0)
            p.setPen(INK)
            bold = r == 1
            p.setFont(fonts.make(fonts.sheet, 19, 700 if bold else 400))
            if isinstance(v, int):
                p.drawText(rect, Qt.AlignVCenter | Qt.AlignRight, f"{v:,}")
            else:
                p.drawText(rect, Qt.AlignVCenter | Qt.AlignLeft, v)
    p.setFont(fonts.make(fonts.sheet, 19, 700))
    p.drawText(cell_rect(3, 11).adjusted(12, 0, -12, 0), Qt.AlignVCenter | Qt.AlignRight, "East total")

    # E11
    e11 = cell_rect(4, 11)
    if st.e11_flash > 0:
        c = QColor(XL_SEL)
        c.setAlphaF(0.22 * st.e11_flash)
        p.fillRect(e11, c)
    if st.e11:
        mono = st.editing
        p.setPen(INK)
        p.setFont(fonts.make(fonts.mono if mono else fonts.sheet, 16 if mono else 19, 400))
        flags = Qt.AlignVCenter | (Qt.AlignLeft if mono else Qt.AlignRight)
        p.save()
        if mono:
            p.setClipRect(QRectF(e11.left(), e11.top(), SHEET_W - e11.left(), e11.height()))
            p.fillRect(QRectF(e11.left() + 1, e11.top() + 1, 330, e11.height() - 2), QColor("#FFFFFF"))
            p.drawText(e11.adjusted(10, 0, 330, 0), flags, st.e11)
        else:
            p.drawText(e11.adjusted(12, 0, -12, 0), flags, st.e11)
        p.restore()
    if st.selected == "E11":
        sel = QRectF(e11)
        if st.editing and st.e11:          # while typing, the cell widens to its text, as in Excel
            fm = QFontMetricsF(fonts.make(fonts.mono, 16))
            sel.setRight(max(e11.right(), e11.left() + fm.horizontalAdvance(st.e11) + 22))
            p.fillRect(QRectF(e11.right(), e11.top() + 1, sel.right() - e11.right(), e11.height() - 2),
                       QColor("#FFFFFF"))
            p.setPen(INK)
            p.setFont(fonts.make(fonts.mono, 16))
            p.drawText(e11.adjusted(10, 0, sel.right() - e11.right(), 0), Qt.AlignVCenter | Qt.AlignLeft, st.e11)
        p.setPen(QPen(XL_SEL, 3))
        p.setBrush(Qt.NoBrush)
        p.drawRect(sel.adjusted(0, 0, 0, -1))
        p.fillRect(QRectF(sel.right() - 4, sel.bottom() - 5, 8, 8), XL_SEL)

    # the question, in a text box on the sheet
    qbox = QRectF(col_x(5) + 18, cell_rect(5, 2).top() + 6, COLS[5][1] + COLS[6][1] - 26, ROW_H * 5 - 12)
    p.setPen(QPen(QColor("#D9C78F"), 1.5))
    p.setBrush(QColor("#FFF9E3"))
    p.drawRoundedRect(qbox, 8, 8)
    p.setPen(INK)
    p.setFont(fonts.make(fonts.sheet, 21, 700))
    p.drawText(qbox.adjusted(18, 14, -16, 0), Qt.AlignLeft | Qt.AlignTop, "Question 4")
    p.setFont(fonts.make(fonts.sheet, 20, 400))
    p.drawText(qbox.adjusted(18, 50, -16, -10), Qt.AlignLeft | Qt.AlignTop | Qt.TextWordWrap, QUESTION)

    # sheet tabs
    ty = SHEET_H - TABS_H
    p.fillRect(QRectF(0, ty, SHEET_W, TABS_H), QColor("#F3F2F1"))
    p.fillRect(QRectF(0, ty, SHEET_W, 1), QColor("#D2D0CE"))
    tab = QRectF(70, ty, 110, TABS_H - 4)
    p.fillRect(tab, QColor("#FFFFFF"))
    p.fillRect(QRectF(tab.left(), tab.bottom() - 3, tab.width(), 3), XL_SEL)
    p.setPen(XL_SEL)
    p.setFont(fonts.make(fonts.sheet, 16, 700))
    p.drawText(tab, Qt.AlignCenter, "Sales")
    p.restore()


def sheet_image(fonts: Fonts, st: SheetState, scale: float = 1.0) -> QImage:
    img = QImage(int(SHEET_W * scale), int(SHEET_H * scale), QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    p = QPainter(img)
    p.scale(scale, scale)
    draw_sheet_window(p, fonts, st)
    p.end()
    return img


# ---------------------------------------------------------------- desktop, captions, keycaps, cursor


def draw_desktop(p: QPainter) -> None:
    g = QLinearGradient(0, 0, W, H)
    g.setColorAt(0.0, QColor("#2B211C"))
    g.setColorAt(0.55, QColor("#1A1714"))
    g.setColorAt(1.0, QColor("#121110"))
    p.fillRect(QRectF(0, 0, W, H), g)
    glow = QRadialGradient(QPointF(W * 0.78, H * 0.18), W * 0.55)
    c = QColor(ACCENT)
    c.setAlphaF(0.20)
    glow.setColorAt(0.0, c)
    glow.setColorAt(1.0, QColor(0, 0, 0, 0))
    p.fillRect(QRectF(0, 0, W, H), glow)


def draw_shadowed(p: QPainter, img: QImage, rect: QRectF, radius: float = 12, opacity: float = 1.0,
                  shadow: bool = True) -> None:
    p.save()
    p.setOpacity(opacity)
    if shadow:
        p.setPen(Qt.NoPen)
        for i in range(14, 0, -1):
            a = 0.022 * (15 - i) / 14
            p.setBrush(QColor(0, 0, 0, int(255 * a)))
            p.drawRoundedRect(rect.adjusted(-i, -i + 10, i, i + 14), radius + i, radius + i)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)
    p.drawImage(rect, img, QRectF(img.rect()))
    p.restore()


def draw_caption(p: QPainter, fonts: Fonts, text: str, t_in: float, alpha: float,
                 x: float = 100, y: float = 54, px: int = 58, accent_tail: str = "") -> None:
    """One large line; slides up as it fades in. `accent_tail` is drawn in the accent colour."""
    if alpha <= 0.001:
        return
    p.save()
    p.setOpacity(alpha)
    rise = (1 - ease_out(t_in)) * 18
    f = fonts.make(fonts.display, px, 650)
    p.setFont(f)
    fm = QFontMetricsF(f)
    base = y + fm.ascent() + rise
    p.setPen(TEXT)
    p.drawText(QPointF(x, base), text)
    if accent_tail:
        p.setPen(ACCENT_HI)
        p.drawText(QPointF(x + fm.horizontalAdvance(text + " "), base), accent_tail)
    p.restore()


def draw_keys(p: QPainter, fonts: Fonts, keys: list, t_in: float, alpha: float,
              press: float = 0.0, cx: float = W / 2, cy: float = 1000) -> None:
    """Keycaps like  [Ctrl] + [V], centred at (cx, cy). press 0..1 pushes them down."""
    if alpha <= 0.001:
        return
    f = fonts.make(fonts.ui, 30, 600)
    plus = fonts.make(fonts.ui, 30, 400)
    fm, pm = QFontMetricsF(f), QFontMetricsF(plus)
    kh, pad, gap = 68.0, 26.0, 18.0
    widths = [max(kh, fm.horizontalAdvance(k) + 2 * pad) for k in keys]
    pw = pm.horizontalAdvance("+")
    total = sum(widths) + (len(keys) - 1) * (pw + 2 * gap)
    p.save()
    p.setOpacity(alpha)
    s = 0.86 + 0.14 * spring(t_in)
    p.translate(cx, cy)
    p.scale(s, s)
    x = -total / 2
    dip = 5.0 * math.sin(math.pi * clamp(press))
    for i, (k, w) in enumerate(zip(keys, widths)):
        r = QRectF(x, -kh / 2 + dip, w, kh)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 110))
        p.drawRoundedRect(r.adjusted(0, 7 - dip, 0, 7 - dip), 14, 14)
        g = QLinearGradient(r.topLeft(), r.bottomLeft())
        g.setColorAt(0, QColor("#38322D"))
        g.setColorAt(1, QColor("#2A2521"))
        p.setBrush(g)
        p.setPen(QPen(QColor("#4A423B"), 1.5))
        p.drawRoundedRect(r, 14, 14)
        p.setPen(TEXT)
        p.setFont(f)
        p.drawText(r, Qt.AlignCenter, k)
        x += w
        if i < len(keys) - 1:
            p.setPen(MUTED)
            p.setFont(plus)
            p.drawText(QRectF(x + gap, -kh / 2, pw, kh), Qt.AlignCenter, "+")
            x += pw + 2 * gap
    p.restore()


def draw_cursor(p: QPainter, pos: QPointF, alpha: float, click: float = -1.0) -> None:
    """An arrow pointer; click in 0..1 draws an expanding ring."""
    if alpha <= 0.001:
        return
    p.save()
    p.setOpacity(alpha)
    if 0.0 <= click <= 1.0:
        c = QColor(ACCENT_HI)
        c.setAlphaF(0.55 * (1 - click))
        p.setPen(QPen(c, 4))
        p.setBrush(Qt.NoBrush)
        rr = 10 + 34 * ease_out(click)
        p.drawEllipse(pos, rr, rr)
    p.translate(pos)
    s = 1.0 - (0.12 * math.sin(math.pi * click) if 0.0 <= click <= 1.0 else 0.0)
    p.scale(1.35 * s, 1.35 * s)
    path = QPainterPath()
    pts = [(0, 0), (0, 22), (5.5, 17), (9.5, 26), (13, 24.5), (9, 16), (16, 16)]
    path.moveTo(*pts[0])
    for pt in pts[1:]:
        path.lineTo(*pt)
    path.closeSubpath()
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setPen(QPen(QColor("#111111"), 1.6))
    p.setBrush(QColor("#FFFFFF"))
    p.drawPath(path)
    p.restore()


# ---------------------------------------------------------------- the real window, in each state

ANSWER = {
    "number": "4",
    "question": "Total the Sales for the East region in E11.",
    "kind": "formula",
    "answer": f"Adds every East sale: {EAST_TOTAL:,}.",
    "option": "",
    "formula": FORMULA,
    "cell": "E11",
    "steps": [],
    "explanation": "SUMIF checks Region (A2:A9) for \"East\" and adds the matching Sales in C2:C9.",
    "read_from_sheet": "Region in A2:A9, Sales in C2:C9, E11 empty, label \"East total\" in D11.",
    "screenshots": [1],
    "needs_clearer_image": False,
    "missing_detail": "",
}


class States:
    """Grabs of the real Excel Overlay window. Images are 2x (device pixels)."""
    empty: QImage
    staged: QImage
    busy: list
    answered: QImage
    copied: QImage
    size: tuple          # logical (w, h) of the window
    go_btn: QRectF       # Analyze button, logical window coordinates
    copy_btn: QRectF     # Copy formula button
    formula_box: QRectF


def _grab(app, win) -> QImage:
    for _ in range(6):
        app.processEvents()
        time.sleep(0.01)
    img = win.grab().toImage()
    img.setDevicePixelRatio(1.0)
    return img


def _rect_in(win, widget) -> QRectF:
    tl = widget.mapTo(win, widget.rect().topLeft())
    return QRectF(tl.x(), tl.y(), widget.width(), widget.height())


def capture_states(app, snip: QImage) -> States:
    """Build the real window offscreen and grab it empty, with the snip pasted, working,
    answered, and with Copy formula pressed. Needs QT_QPA_PLATFORM=offscreen."""
    import tempfile
    from pathlib import Path

    if APP not in sys.path:
        sys.path.insert(0, APP)
    import excel_qa as xl
    import overlay

    xl.SETTINGS_PATH = Path(tempfile.gettempdir()) / "excel-overlay-media-settings.json"
    try:
        xl.SETTINGS_PATH.unlink()
    except OSError:
        pass
    os.environ.pop("ANTHROPIC_API_KEY", None)

    win = overlay.OverlayWindow(excel_model="")
    win.set_page("excel")
    win.show()
    page = win.excel
    if hasattr(page, "_want_preview"):
        page._want_preview(False)
    s = States()
    s.empty = _grab(app, win)

    page.add_image(snip, "snip")
    if hasattr(page, "_want_preview"):
        page._want_preview(False)
    s.staged = _grab(app, win)
    s.size = (win.width(), win.height())
    s.go_btn = _rect_in(win, page.btn_go)

    # working: the same state Analyze puts the page in, without a request
    page._token += 1
    page._sent_sig = page._signature()
    page._phase = "sent"
    page._started = time.perf_counter()
    page.error_text = ""
    page._set_busy(True)
    s.busy = []
    for _ in range(14):                 # the progress line animates in real time
        s.busy.append(_grab(app, win))
        time.sleep(0.06)
    page._tick.stop()

    q = xl.normalize_question(dict(ANSWER), 1, 1)
    analysis = xl.Analysis(questions=[q], notes="", model=xl.DEFAULT_MODEL, served_by=xl.DEFAULT_MODEL,
                           input_tokens=3480, output_tokens=236, seconds=4.0)
    page._on_done(page._token, analysis)
    s.answered = _grab(app, win)

    card = None
    lay = page.results_lay
    for i in range(lay.count()):
        w = lay.itemAt(i).widget()
        if w is not None and getattr(w, "btn_copy", None) is not None:
            card = w
            break
    if card is None:
        raise SystemExit("no answer card with a Copy formula button was built")
    s.copy_btn = _rect_in(win, card.btn_copy)
    s.formula_box = _rect_in(win, card.btn_copy.parentWidget())
    card.btn_copy.text = "Copied"      # what copy_formula() shows, without touching a clipboard
    card.btn_copy.update()
    s.copied = _grab(app, win)
    win.hide()
    return s
