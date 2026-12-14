"""Renders the README's 30-second promo: docs/media/promo.mp4 (1080p) and docs/media/promo.gif.

    python docs/media/make_promo.py                         the video and the GIF, into docs/media
    python docs/media/make_promo.py --stills 1,6.5,16 --out <folder>     a few frames as PNGs, for a look

Every frame is computed from its time stamp, so the result is the same on any PC, however slow.
The Excel Overlay window in it is the real one from app/overlay.py, built offscreen and grabbed in
each state (see promo_scene.py); nothing is captured from a real screen and no API call is made.
Needs ffmpeg on PATH. No sound, like most README videos (they autoplay muted).
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from PySide6.QtCore import QPointF, QRectF, Qt  # noqa: E402
from PySide6.QtGui import QColor, QFontMetricsF, QImage, QPainter, QPainterPath, QPen, QTransform  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

import promo_scene as sc  # noqa: E402

SECONDS = 30.0
FPS = 30

SHEET_POS = QPointF(90, 178)
OV_SCALE = 1.25
CENTER = QPointF(sc.W * 0.60, sc.H * 0.56)


class Ctx:
    def __init__(self, app: QApplication) -> None:
        self.fonts = sc.Fonts()
        self.sheets: dict = {}
        base = sc.sheet_image(self.fonts, sc.SheetState())
        self.snip = base.copy(sc.snip_rect().toRect())
        self.states = sc.capture_states(app, self.snip)
        w, h = self.states.size
        self.ov_rect = QRectF(sc.W - 84 - w * OV_SCALE, (sc.H - h * OV_SCALE) / 2 + 16, w * OV_SCALE, h * OV_SCALE)
        import overlay                                   # imported by capture_states
        self.icon = overlay.app_icon(512).pixmap(512, 512).toImage()
        self.icon.setDevicePixelRatio(1.0)

    def sheet(self, st: sc.SheetState) -> QImage:
        key = (st.selected, st.formula_bar, st.e11, round(st.e11_flash, 2), st.editing)
        img = self.sheets.get(key)
        if img is None:
            img = sc.sheet_image(self.fonts, st)
            if len(self.sheets) > 64:
                self.sheets.clear()
            self.sheets[key] = img
        return img

    def ov_point(self, r: QRectF) -> QPointF:
        """Centre of a rect given in the window's logical coordinates, in scene coordinates."""
        return QPointF(self.ov_rect.left() + r.center().x() * OV_SCALE,
                       self.ov_rect.top() + r.center().y() * OV_SCALE)


def camera(t: float, ctx: Ctx) -> QTransform:
    k = sc.ease_in_out(sc.seg(t, 16.1, 17.0)) * (1 - sc.ease_in_out(sc.seg(t, 19.2, 19.9)))
    z = 1 + 0.6 * k
    f = ctx.ov_point(ctx.states.formula_box)
    to = f + (CENTER - f) * k
    tr = QTransform()
    tr.translate(to.x(), to.y())
    tr.scale(z, z)
    tr.translate(-f.x(), -f.y())
    return tr


def sheet_state(t: float) -> sc.SheetState:
    st = sc.SheetState()
    if t >= 19.95:
        st.selected = "E11"
    if t >= 20.45:
        st.formula_bar = sc.FORMULA
        st.e11, st.editing = sc.FORMULA, True
    if t >= 21.95:
        st.e11, st.editing = f"{sc.EAST_TOTAL:,}", False
        st.e11_flash = sc.window(t, 21.95, 23.2, 0.15)
    return st


def overlay_image(t: float, ctx: Ctx) -> list:
    """[(image, opacity)] for the overlay window at time t (crossfades between states)."""
    s = ctx.states

    def busy(tt: float) -> QImage:
        return s.busy[int(max(0.0, tt - 12.9) * 12) % len(s.busy)]

    plan = [(10.55, 0.2, s.empty, s.staged), (12.9, 0.12, s.staged, None),
            (14.4, 0.25, None, s.answered), (18.05, 0.08, s.answered, s.copied),
            (19.35, 0.1, s.copied, s.answered)]
    if t < plan[0][0]:
        return [(s.empty, 1.0)]
    out = None
    for start, dur, a, b in plan:
        if t < start:
            break
        a = a if a is not None else busy(t)
        b = b if b is not None else busy(t)
        k = sc.ease_in_out(sc.seg(t, start, start + dur))
        out = [(a, 1.0), (b, k)] if k < 1 else [(b, 1.0)]
    return out


def draw_center_line(p: QPainter, ctx: Ctx, text: str, t_in: float, alpha: float, px: int = 66,
                     y: float = sc.H / 2) -> None:
    if alpha <= 0.001:
        return
    f = ctx.fonts.make(ctx.fonts.display, px, 650)
    fm = QFontMetricsF(f)
    p.save()
    p.setOpacity(alpha)
    p.setFont(f)
    p.setPen(sc.TEXT)
    rise = (1 - sc.ease_out(t_in)) * 22
    p.drawText(QPointF((sc.W - fm.horizontalAdvance(text)) / 2, y + fm.ascent() / 2 - fm.descent() / 2 + rise), text)
    p.restore()


def draw_card(p: QPainter, ctx: Ctx, t0: float, t: float, alpha: float, tagline: str, url: bool) -> None:
    """Title and end card: icon, name, a line, and the address on the end card."""
    if alpha <= 0.001:
        return
    p.save()
    p.setOpacity(alpha)
    sc.draw_desktop(p)
    s = 0.55 + 0.45 * sc.spring(sc.seg(t, t0, t0 + 0.9))
    size = 190 * s
    top = 262 if url else 300
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)
    p.drawImage(QRectF((sc.W - size) / 2, top + (190 - size) / 2, size, size), ctx.icon, QRectF(ctx.icon.rect()))
    k1 = sc.ease_out(sc.seg(t, t0 + 0.25, t0 + 0.8))
    k2 = sc.ease_out(sc.seg(t, t0 + 0.5, t0 + 1.05))
    k3 = sc.ease_out(sc.seg(t, t0 + 0.7, t0 + 1.25))
    for text, px, weight, color, y, k in (
        ("Excel Overlay", 96, 700, sc.TEXT, top + 250, k1),
        (tagline, 44, 500, sc.MUTED, top + 392, k2),
        ("github.com/lombarddaniel14-coder/excel-overlay" if url else "", 36, 600, sc.ACCENT_HI, top + 486, k3),
    ):
        if not text or k <= 0:
            continue
        f = ctx.fonts.make(ctx.fonts.display, px, weight)
        fm = QFontMetricsF(f)
        p.setOpacity(alpha * k)
        p.setFont(f)
        p.setPen(color)
        p.drawText(QPointF((sc.W - fm.horizontalAdvance(text)) / 2, y + fm.ascent() + (1 - k) * 20), text)
    p.restore()


def render(t: float, ctx: Ctx, clean: bool = False) -> QImage:
    """One frame. clean=True leaves out the captions, keys, cursor and cards (for still pictures)."""
    img = QImage(sc.W, sc.H, QImage.Format_RGB32)
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.TextAntialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)
    s = ctx.states
    cam = camera(t, ctx)

    # ---- the desktop scene: the wallpaper stays put, the windows move with the camera
    sc.draw_desktop(p)
    p.save()
    p.setTransform(cam)
    k =sc.ease_out(sc.seg(t, 2.45, 3.15))
    sheet = ctx.sheet(sheet_state(t))
    sheet_rect = QRectF(SHEET_POS.x(), SHEET_POS.y() + (1 - k) * 36, sc.SHEET_W, sc.SHEET_H)
    sc.draw_shadowed(p, sheet, sheet_rect, opacity=k)

    # snip: dim everything but the growing selection, then a flash
    dim = sc.window(t, 5.8, 7.45, 0.2)
    if dim > 0:
        snip = sc.snip_rect().translated(SHEET_POS)
        g = sc.ease_in_out(sc.seg(t, 6.05, 6.85))
        sel = QRectF(snip.left(), snip.top(), snip.width() * g, snip.height() * g)
        path = QPainterPath()
        path.setFillRule(Qt.OddEvenFill)
        path.addRect(QRectF(-200, -200, sc.W + 400, sc.H + 400))
        if g > 0:
            path.addRect(sel)
        p.fillPath(path, QColor(0, 0, 0, int(140 * dim)))
        if g > 0:
            p.setPen(QPen(QColor(255, 255, 255, int(235 * dim)), 3))
            p.setBrush(Qt.NoBrush)
            p.drawRect(sel)
    if 7.0 <= t < 7.4:
        p.fillRect(QRectF(SHEET_POS.x(), SHEET_POS.y(), sc.SHEET_W, sc.SHEET_H),
                   QColor(255, 255, 255, int(110 * (1 - sc.seg(t, 7.0, 7.4)))))

    # the overlay window
    ov_k = sc.ease_out(sc.seg(t, 8.45, 9.1))
    if ov_k > 0:
        r = ctx.ov_rect.translated((1 - ov_k) * 560, 0)
        for im, a in overlay_image(t, ctx):
            sc.draw_shadowed(p, im, r, opacity=ov_k * a, shadow=False)
    p.restore()

    if clean:
        p.end()
        return img.convertToFormat(QImage.Format_RGB888)

    # ---- the cursor, in screen space (it doesn't grow with the zoom)
    if 11.9 <= t < 13.8:
        a = cam.map(QPointF(1560, 1060))
        b = cam.map(ctx.ov_point(s.go_btn))
        m = sc.ease_in_out(sc.seg(t, 11.9, 12.7))
        pos = a + (b - a) * m
        click = sc.seg(t, 12.8, 13.25) if t >= 12.8 else -1.0
        sc.draw_cursor(p, pos, sc.ease_out(sc.seg(t, 11.9, 12.2)) * (1 - sc.seg(t, 13.4, 13.7)), click)
    if 17.2 <= t < 18.9:
        a = cam.map(QPointF(1420, 1000))
        b = cam.map(ctx.ov_point(s.copy_btn))
        m = sc.ease_in_out(sc.seg(t, 17.3, 17.9))
        pos = a + (b - a) * m
        click = sc.seg(t, 18.0, 18.45) if t >= 18.0 else -1.0
        sc.draw_cursor(p, pos, sc.ease_out(sc.seg(t, 17.2, 17.5)) * (1 - sc.seg(t, 18.6, 18.9)), click)

    # ---- captions and keys
    f = ctx.fonts
    for text, a, b, tail in (
        ("Stuck on an Excel question?", 3.0, 5.6, ""),
        ("Snip it.", 5.8, 7.8, ""),
        ("Open", 8.0, 10.0, "Excel Overlay."),
        ("Paste.", 10.1, 12.0, ""),
        ("Analyze.", 12.05, 14.4, ""),
        ("The formula, and the cell it goes in.", 14.55, 16.4, ""),
        ("Paste it in. Done.", 19.9, 23.2, ""),
    ):
        sc.draw_caption(p, f, text, sc.seg(t, a, a + 0.45), sc.window(t, a, b, 0.3), accent_tail=tail)
    for keys, a, b, pa in (
        (["Win", "Shift", "S"], 5.3, 7.6, 5.7),
        (["Ctrl", "Alt", "Space"], 7.9, 9.9, 8.2),
        (["Ctrl", "V"], 10.0, 11.9, 10.3),
        (["Ctrl", "V"], 20.0, 21.3, 20.2),
        (["Ctrl", "Enter"], 21.4, 23.0, 21.7),
    ):
        sc.draw_keys(p, f, keys, sc.seg(t, a, a + 0.6), sc.window(t, a, b, 0.25), sc.seg(t, pa, pa + 0.3))

    # ---- what else it does
    shade = sc.ease_in_out(sc.seg(t, 23.2, 23.65))
    if shade > 0:
        p.fillRect(QRectF(0, 0, sc.W, sc.H), QColor(25, 23, 21, int(246 * shade)))
    for text, a, b in (
        ("Formulas, menu steps, multiple choice.", 23.5, 24.95),
        ("It won't guess from a blurry shot.", 24.95, 26.3),
        ("Your own API key. Nothing saved.", 26.3, 27.6),
    ):
        draw_center_line(p, ctx, text, sc.seg(t, a, a + 0.4), sc.window(t, a, b, 0.22))

    # ---- title and end cards
    draw_card(p, ctx, 0.05, t, 1 - sc.ease_in_out(sc.seg(t, 2.25, 2.75)), "Snip an Excel question. Get the answer.", False)
    draw_card(p, ctx, 27.45, t, sc.ease_in_out(sc.seg(t, 27.3, 27.65)), "Free and open source, for Windows", True)
    p.end()
    return img.convertToFormat(QImage.Format_RGB888)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--stills", default="")
    ap.add_argument("--out", default="")
    ap.add_argument("--gif-width", type=int, default=880)
    a = ap.parse_args()
    a.out = os.path.abspath(a.out) if a.out else ""
    sc.offscreen_setup()                  # a 2x screen and the Windows fonts, nothing on the real screen
    app = QApplication(sys.argv)
    t0 = time.time()
    ctx = Ctx(app)
    print(f"window states grabbed in {time.time() - t0:.1f} s", flush=True)

    if a.stills:
        out = a.out or os.path.join(HERE, "_frames")
        os.makedirs(out, exist_ok=True)
        for s in (float(x) for x in a.stills.split(",") if x.strip()):
            path = os.path.join(out, f"promo-{s:05.2f}s.png")
            render(s, ctx).save(path)
            print(path)
        return

    mp4 = a.out if a.out.lower().endswith(".mp4") else os.path.join(HERE, "promo.mp4")
    ffmpeg = shutil.which("ffmpeg") or "ffmpeg"
    ff = subprocess.Popen([ffmpeg, "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24",
                           "-s", f"{sc.W}x{sc.H}", "-r", str(FPS), "-i", "-", "-c:v", "libx264", "-preset", "slow",
                           "-crf", "18", "-pix_fmt", "yuv420p", "-movflags", "+faststart", mp4], stdin=subprocess.PIPE)
    frames = int(SECONDS * FPS)
    for k in range(frames):
        img = render(k / FPS, ctx)
        bpl, row = img.bytesPerLine(), img.width() * 3
        raw = bytes(img.constBits())
        ff.stdin.write(raw if bpl == row else b"".join(raw[y * bpl:y * bpl + row] for y in range(img.height())))
        if k % 90 == 0:
            print(f"  {k / FPS:4.1f} s of {SECONDS:.0f} ({time.time() - t0:.0f} s so far)", flush=True)
    ff.stdin.close()
    ff.wait()
    print(f"{mp4}: {os.path.getsize(mp4) // 1024} KB in {time.time() - t0:.0f} s")
    if not a.out:
        gif = os.path.join(HERE, "promo.gif")
        subprocess.run([ffmpeg, "-y", "-loglevel", "error", "-i", mp4, "-vf",
                        f"fps=15,scale={a.gif_width}:-1:flags=lanczos,split[a][b];[a]palettegen=max_colors=160:stats_mode=diff[p];"
                        "[b][p]paletteuse=dither=bayer:bayer_scale=5:diff_mode=rectangle", gif], check=True)
        print(f"{gif}: {os.path.getsize(gif) // 1024} KB")


if __name__ == "__main__":
    main()
