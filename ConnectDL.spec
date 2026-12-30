# -*- mode: python ; coding: utf-8 -*-
# ConnectDL 0.1.0 — single-file Windows exe (PyInstaller onefile).
# vendor/ is prepared by the GitHub workflow: ffmpeg.exe, ffprobe.exe.
# LibreOffice is NOT bundled (size/startup): CI publishes the stripped
# subset as ConnectDL-LibreOffice.zip in the release and embeds
# lo-bundle.json (pinned version+SHA256+size); the app downloads it
# once on first PPTX need into %LOCALAPPDATA%\ConnectDL.
import os

datas = [("ac-recorder.py", "."), ("icon.png", ".")]
try:
    import certifi as _certifi
    datas.append((_certifi.where(), "certifi"))
except Exception:
    pass
for name in ("ffmpeg.exe", "ffprobe.exe"):
    p = os.path.join("vendor", name)
    if os.path.isfile(p):
        datas.append((p, "tools"))
if os.path.isfile("lo-bundle.json"):
    datas.append(("lo-bundle.json", "."))
# Win7: clean Win7 SP1 has no UCRT (api-ms-win-crt-*.dll) that
# Python 3.8/PyQt5/ffmpeg link against -> _socket DLL load failed.
# CI drops redistributable UCRT+vcruntime DLLs in vendor/ucrt;
# bundle app-local at extraction root (python/Qt) and tools/
# (ffmpeg/ffprobe). Empty/absent on Win10/11 build.
_ucrt_dir=os.path.join("vendor","ucrt")
if os.path.isdir(_ucrt_dir):
    for _n in sorted(os.listdir(_ucrt_dir)):
        if _n.lower().endswith(".dll"):
            datas.append((os.path.join(_ucrt_dir,_n),"."))
            datas.append((os.path.join(_ucrt_dir,_n),"tools"))

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    # ac-recorder.py is bundled as data and run via runpy, so PyInstaller
    # does not analyze its imports: list every module app.py +
    # ac-recorder.py import (missing 'wave' broke v0.1.0 startup).
    hiddenimports=['certifi', 'fitz', 'wave', 'chunk', 'audioop', 'argparse', 'base64', 'concurrent.futures', 'datetime', 'glob', 'hashlib', 'html', 'http.client', 'http.cookiejar', 'json', 'os', 'queue', 're', 'select', 'shutil', 'signal', 'socket', 'ssl', 'struct', 'subprocess', 'sys', 'tempfile', 'threading', 'time', 'urllib.error', 'urllib.parse', 'urllib.request', 'xml.etree.ElementTree', 'zipfile', 'inspect', 'runpy', 'importlib.util', 'zlib', 'encodings.idna', 'http.cookies', 'email.message', 'mimetypes', '_ssl', '_socket', 'selectors', 'concurrent', 'xml.etree'],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name=os.environ.get("CONNECTDL_EXE_NAME", "ConnectDL"),
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,  # UPX on a huge onefile slows startup / trips AV
    console=False,
    icon="icon.ico" if os.path.isfile("icon.ico") else None,
)
