r"""Build the Windows download: a portable folder, zipped, with its SHA-256.

    python build\build.py              build, self-test the exe, zip
    python build\build.py --no-zip     build and self-test only

Run it with the Python that has requirements-build.txt installed. Everything it makes
goes to %USERPROFILE%\.excel-overlay-build (outside the repo, and outside any synced
folder): dist\Excel Overlay\ and release\ExcelOverlay-<version>-win64.zip (+ .sha256).

Nothing here reads, embeds or needs an API key: each person who runs the app
pastes their own on first run.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
APP = ROOT / "app"
NAME = "Excel Overlay"
OUT = Path(os.environ["USERPROFILE"]) / ".excel-overlay-build"
DIST, WORK, RELEASE = OUT / "dist", OUT / "work", OUT / "release"


def version() -> str:
    m = re.search(r'^__version__ = "([0-9][0-9.]*)"', (APP / "overlay.py").read_text(encoding="utf-8"), re.M)
    if not m:
        raise SystemExit("no __version__ in app/overlay.py")
    return m.group(1)


def run(cmd: list[str], **kw) -> int:
    print(">", " ".join(f'"{c}"' if " " in c else c for c in cmd), flush=True)
    return subprocess.run(cmd, **kw).returncode


def main() -> int:
    ver = version()
    py = sys.executable
    env = dict(os.environ, QT_QPA_PLATFORM="offscreen")
    env.pop("ANTHROPIC_API_KEY", None)     # prove the exe needs no key to start
    OUT.mkdir(parents=True, exist_ok=True)

    # the app icon is drawn in code; render it once to .ico for the exe
    ico = OUT / "icon.ico"
    rc = run([py, "-c",
              "import sys; sys.path.insert(0, sys.argv[1]);"
              "from PySide6.QtWidgets import QApplication; app = QApplication([]);"
              "import overlay; ok = overlay.app_icon(256).pixmap(256, 256).save(sys.argv[2], 'ICO');"
              "sys.exit(0 if ok else 1)", str(APP), str(ico)], env=env)
    icon_args = ["--icon", str(ico)] if rc == 0 and ico.exists() else []
    print("icon:", "ok" if icon_args else "default (render failed)")

    for d in (DIST, WORK):
        if d.exists():
            shutil.rmtree(d)
    rc = run([py, "-m", "PyInstaller", "--noconfirm", "--clean", "--windowed", "--log-level", "WARN",
              "--name", NAME, *icon_args,
              "--distpath", str(DIST), "--workpath", str(WORK), "--specpath", str(WORK),
              "--paths", str(APP),
              "--exclude-module", "tkinter", "--exclude-module", "numpy",
              str(APP / "overlay.py")], cwd=str(ROOT))
    if rc != 0:
        print("PyInstaller failed")
        return 1

    app_dir = DIST / NAME
    exe = app_dir / f"{NAME}.exe"
    rc = run([str(exe), "--self-test"], env=env, timeout=180)
    print(f"frozen self-test exit code: {rc}")
    if rc != 0:
        return 1
    shutil.copy2(ROOT / "build" / "READ ME FIRST.txt", app_dir / "READ ME FIRST.txt")
    shutil.copy2(ROOT / "LICENSE", app_dir / "LICENSE.txt")
    if "--no-zip" in sys.argv:
        print(f"built: {app_dir}")
        return 0

    RELEASE.mkdir(parents=True, exist_ok=True)
    stem = RELEASE / f"ExcelOverlay-{ver}-win64"
    archive = Path(shutil.make_archive(str(stem), "zip", root_dir=str(DIST), base_dir=NAME))
    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    (RELEASE / (archive.name + ".sha256")).write_text(f"{digest}  {archive.name}\n", encoding="ascii")
    print(f"zip: {archive} ({archive.stat().st_size / 1e6:.1f} MB)")
    print(f"SHA-256: {digest}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
