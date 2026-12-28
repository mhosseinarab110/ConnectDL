# -*- mode: python ; coding: utf-8 -*-
# ConnectDL 0.1.0 — single-file Windows exe (PyInstaller onefile).
# vendor/ is prepared by the GitHub workflow: ffmpeg.exe, ffprobe.exe
# and libreoffice/ (stripped subset). Everything is embedded; the
# target Windows needs nothing installed.
import os

datas = [("ac-recorder.py", "."), ("icon.png", ".")]
for name in ("ffmpeg.exe", "ffprobe.exe"):
    p = os.path.join("vendor", name)
    if os.path.isfile(p):
        datas.append((p, "tools"))
lo = os.path.join("vendor", "libreoffice")
if os.path.isdir(lo):
    datas.append((lo, "libreoffice"))

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=["fitz"],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name="ConnectDL",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # UPX on a huge onefile slows startup / trips AV
    console=False,
    icon="icon.ico" if os.path.isfile("icon.ico") else None,
)
