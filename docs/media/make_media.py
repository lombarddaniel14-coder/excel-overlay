"""Renders the README's still pictures from the real window (offscreen, no API call):

    docs/media/logo.png             the app icon, 256 px
    docs/media/screenshot.png       the spreadsheet and the window with its answer (from the promo's scene)
    docs/media/social-preview.png   1280 x 640, for the repository's social preview (Settings > General)

    python docs/media/make_media.py
"""
from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from PySide6.QtCore import QPointF, QRectF, Qt  # noqa: E402
from PySide6.QtGui import QFontMetricsF, QImage, QPainter  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

import make_promo as mp  # noqa: E402
import promo_scene as sc  # noqa: E402


def social(ctx: mp.Ctx) -> QImage:
    w, h = 1280, 640
    img = QImage(w, h, QImage.Format_RGB32)
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.TextAntialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)
    p.scale(w / sc.W, h / sc.H)
    sc.draw_desktop(p)
    p.resetTransform()

    p.drawImage(QRectF(84, 150, 112, 112), ctx.icon, QRectF(ctx.icon.rect()))
    f = ctx.fonts
    for text, px, weight, color, y in (("Excel Overlay", 76, 700, sc.TEXT, 290),
                                       ("Snip an Excel question.", 40, 500, sc.MUTED, 398),
                                       ("Get the formula.", 40, 500, sc.MUTED, 452)):
        font = f.make(f.display, px, weight)
        p.setFont(font)
        p.setPen(color)
        p.drawText(QPointF(80, y + QFontMetricsF(font).ascent()), text)

    win = ctx.states.answered
    lw, lh = ctx.states.size
    scale = 560 / lh
    r = QRectF(w - 70 - lw * scale, (h - lh * scale) / 2, lw * scale, lh * scale)
    sc.draw_shadowed(p, win, r, shadow=False)
    p.end()
    return img


def main() -> None:
    sc.offscreen_setup()
    app = QApplication(sys.argv)
    ctx = mp.Ctx(app)

    logo = ctx.icon.scaled(256, 256, Qt.KeepAspectRatio, Qt.SmoothTransformation)
    logo.save(os.path.join(HERE, "logo.png"))
    mp.render(22.8, ctx, clean=True).save(os.path.join(HERE, "screenshot.png"))
    social(ctx).save(os.path.join(HERE, "social-preview.png"))
    for name in ("logo.png", "screenshot.png", "social-preview.png"):
        path = os.path.join(HERE, name)
        print(f"{path}: {os.path.getsize(path) // 1024} KB")
    del app


if __name__ == "__main__":
    main()
