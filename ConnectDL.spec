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
_ucrt_dlls=[]
if os.path.isdir(_ucrt_dir):
    _ucrt_dlls=[_n for _n in sorted(os.listdir(_ucrt_dir))
                if _n.lower().endswith(".dll")]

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
    # Win7 build (CONNECTDL_QT=pyqt5) must contain no PyQt6/Qt6
    # at all: importing Qt6 on Win7 dies 0xc0000139. Main build
    # conversely excludes PyQt5.
    excludes=(["tkinter", "PyQt6", "PyQt6.QtCore",
               "PyQt6.QtGui", "PyQt6.QtWidgets"]
              if os.environ.get("CONNECTDL_QT", "").lower()
              in ("pyqt5", "qt5", "windows7", "win7")
              else ["tkinter", "PyQt5", "PyQt5.QtCore",
                    "PyQt5.QtGui", "PyQt5.QtWidgets"]),
    noarchive=False,
)
# PyInstaller Analysis filters UCRT/api-ms DLLs out of datas/binaries
# (assumes OS provides them; clean Win7 does not). Append raw DATA
# entries after Analysis so they really land in the onefile.
for _n in _ucrt_dlls:
    _p=os.path.abspath(os.path.join(_ucrt_dir,_n))
    a.datas.append((_n,_p,"DATA"))
    a.datas.append((os.path.join("tools",_n),_p,"DATA"))
# Explicit Qt platform plugins (qwindows.dll): offscreen CI hid a
# silent Win7 startup death; never rely on hook collection alone.
try:
    import glob as _glob
    assert os.environ.get('CONNECTDL_QT','').lower() in ('pyqt5','qt5','windows7','win7')
    import PyQt5 as _pyqt5
    _qt_root=os.path.dirname(_pyqt5.__file__)
    for _pat in ("Qt5/plugins/platforms/*.dll",
                 "Qt/plugins/platforms/*.dll",
                 "Qt5/plugins/imageformats/*.dll",
                 "Qt/plugins/imageformats/*.dll"):
        for _f in _glob.glob(os.path.join(_qt_root,_pat)):
            _rel=os.path.relpath(_f,_qt_root)
            a.datas.append((os.path.join("PyQt5",_rel),
                            os.path.abspath(_f),"DATA"))
except Exception:
    pass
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
