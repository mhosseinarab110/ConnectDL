#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ConnectDL — دانلودکنندهٔ کلاس ادوبی کانکت؛ رابط گرافیکی + رابط ترمینالی.

استفاده معمول (گرافیکی):
    python3 app.py

پنجره به‌صورت ویزارد چهارمرحله‌ای باز می‌شود: ۱) لینک کلاس،
۲) مسیر ذخیره، ۳) بخش‌های موازی، ۴) بررسی و دانلود. در مرحلهٔ
آخر خلاصهٔ اطلاعات، دکمهٔ شروع، دو نوار جدا («دانلود» و
«ساختن فایل»)، زمان گذشته، حجم دانلودشده، سرعت دانلود و لاگ
دیده می‌شوند. دکمهٔ «بعدی» هر مرحله فقط وقتی فعال است که مقدار
لازم آن مرحله درست پر شده باشد. برای استفاده ترمینالی
(بدون گرافیک):
    python3 app.py --cli

نکته: Qt (و نه Tk) برای رابط فارسی انتخاب شده، چون Tk حروف
فارسی/عربی را به‌هم‌چسبیده شکل نمی‌دهد و متن فارسی در آن خراب
دیده می‌شود؛ PyQt6 شکل‌دهی درست فارسی و راست‌به‌چپ را دارد.

پیش‌نیازها را خود برنامه هنگام شروع (گرافیکی و ترمینالی) چک
می‌کند و اگر چیزی نبود، همان اول می‌گوید چه چیزی نیست، نبودنش
چه اثری دارد و دستور نصبش چیست: ffmpeg و ffprobe (ساختن و بررسی
MP4)، pdftoppm از poppler (رندر صفحه‌های PDF)، soffice از
LibreOffice (تبدیل PPTX) و PyQt6 (فقط رابط گرافیکی). نصب همه
روی Arch:
    sudo pacman -S python-pyqt6 ffmpeg poppler libreoffice
"""

import base64
import datetime
import hashlib
import inspect
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
import zipfile
import zlib

# --- early startup log (before Qt import) ---
# Windowed frozen exe has no console: a silent startup death
# (Qt platform plugin / DLL load) left no trace on Win7.
# Log every stage beside the exe and in %TEMP%, capture stderr
# + faulthandler there, so any failure is visible in a file.
_STARTUP_LOG_PATHS = []
def _startup_log(msg):
    try:
        _line = "[%s] %s\n" % (
            datetime.datetime.now().strftime("%Y/%m/%d %H:%M:%S"), msg)
    except Exception:
        _line = str(msg) + "\n"
    for _path in list(_STARTUP_LOG_PATHS):
        try:
            with open(_path, "a", encoding="utf-8",
                      errors="replace") as _f:
                _f.write(_line)
        except Exception:
            pass
try:
    _exe_dir = os.path.dirname(os.path.abspath(sys.executable))
    for _d in (_exe_dir, tempfile.gettempdir(), os.getcwd()):
        _cand = os.path.join(_d, "connectdl-startup.log")
        if _cand not in _STARTUP_LOG_PATHS:
            _STARTUP_LOG_PATHS.append(_cand)
    if getattr(sys, "frozen", False):
        os.environ.setdefault("QT_DEBUG_PLUGINS", "1")
        try:
            _logf = open(_STARTUP_LOG_PATHS[0], "a",
                         encoding="utf-8", errors="replace",
                         buffering=1)
            sys.stderr = _logf
            if getattr(sys, "stdout", None) is None:
                sys.stdout = _logf
            import faulthandler as _fh
            _fh.enable(file=_logf)
        except Exception:
            pass
    _startup_log("start exe=%s python=%s frozen=%s meipass=%s argv=%r"
                 % (sys.executable, sys.version.split()[0],
                    bool(getattr(sys, "frozen", False)),
                    getattr(sys, "_MEIPASS", None), sys.argv[1:]))
except Exception:
    pass


# Qt binding selection. The Windows 7 build must NEVER attempt
# PyQt6/Qt6: Qt6 dropped Win7, and merely importing a bundled
# Qt6 DLL there dies with STATUS_ENTRYPOINT_NOT_FOUND
# (0xc0000139) before the ImportError fallback can run.
# Force PyQt5 when the build flag says so, when the frozen exe
# is the Windows7 one, or on Python < 3.9 (Win7 build: 3.7.9).
_FORCE_PYQT5 = (
    os.environ.get("CONNECTDL_QT", "").strip().lower()
    in ("pyqt5", "qt5", "windows7", "win7")
    or "windows7" in os.path.basename(sys.executable).lower()
    or sys.version_info < (3, 9))

def _import_qt(binding):
    if binding == 6:
        from PyQt6.QtCore import (QByteArray, QEasingCurve,
                                  QPropertyAnimation, Qt,
                                  QThread, QTimer, pyqtSignal)
        from PyQt6.QtGui import (QFont, QFontDatabase, QIcon,
                                 QPixmap, QTextBlockFormat,
                                 QTextCursor, QTextOption)
        from PyQt6.QtWidgets import (
            QApplication, QDialog, QFileDialog, QFrame,
            QGraphicsBlurEffect, QGraphicsOpacityEffect,
            QGridLayout, QHBoxLayout, QLabel, QLineEdit,
            QMessageBox, QPlainTextEdit, QProgressBar,
            QPushButton, QSizePolicy, QSlider, QStackedLayout,
            QStackedWidget, QStyle, QSystemTrayIcon,
            QVBoxLayout, QWidget)
    else:
        from PyQt5.QtCore import (QByteArray, QEasingCurve,
                                  QPropertyAnimation, Qt,
                                  QThread, QTimer, pyqtSignal)
        from PyQt5.QtGui import (QFont, QFontDatabase, QIcon,
                                 QPixmap, QTextBlockFormat,
                                 QTextCursor, QTextOption)
        from PyQt5.QtWidgets import (
            QApplication, QDialog, QFileDialog, QFrame,
            QGraphicsBlurEffect, QGraphicsOpacityEffect,
            QGridLayout, QHBoxLayout, QLabel, QLineEdit,
            QMessageBox, QPlainTextEdit, QProgressBar,
            QPushButton, QSizePolicy, QSlider, QStackedLayout,
            QStackedWidget, QStyle, QSystemTrayIcon,
            QVBoxLayout, QWidget)
        # Alias scoped Qt6 enum names onto flat Qt5 enums.
        for _cls, _names in (
                (Qt, ("AlignmentFlag", "LayoutDirection",
                      "Orientation", "TextInteractionFlag")),
                (QEasingCurve, ("Type",)),
                (QSizePolicy, ("Policy",)),
                (QStackedLayout, ("StackingMode",)),
                (QStyle, ("StandardPixmap",)),
                (QTextOption, ("WrapMode",))):
            for _n in _names:
                if not hasattr(_cls, _n):
                    try:
                        setattr(_cls, _n, _cls)
                    except Exception:
                        pass
    return locals()

PYQT6_AVAILABLE = False
PYQT_VERSION = 0
_qt_order = (5,) if _FORCE_PYQT5 else (6, 5)
for _binding in _qt_order:
    try:
        _startup_log("Qt import trying: PyQt%d%s" % (
            _binding, " (forced, PyQt6 skipped)"
            if _FORCE_PYQT5 else ""))
        globals().update(_import_qt(_binding))
        PYQT6_AVAILABLE = True
        PYQT_VERSION = _binding
        _startup_log("Qt import ok: PyQt%d%s" % (
            _binding, " (Win7 build)" if _binding == 5 else ""))
        break
    except ImportError as _qt_err:
        _startup_log("Qt import PyQt%d FAILED: %r"
                     % (_binding, _qt_err))


def _force_utf8_stdio():
    """Windows cp1252 console/pipe must never crash Persian logs:
    force stdout/stderr to UTF-8 (replace on error); windowed exe
    may have None streams -> devnull."""
    for _name in ("stdout", "stderr"):
        _s = getattr(sys, _name, None)
        if _s is None:
            try:
                setattr(sys, _name, open(os.devnull, "w",
                                         encoding="utf-8",
                                         errors="replace"))
            except Exception:
                pass
            continue
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

_force_utf8_stdio()

APP_DIR = os.path.dirname(os.path.abspath(__file__))
_MEIPASS = getattr(sys, "_MEIPASS", None)
RECORDER_PATH = os.path.join(_MEIPASS or APP_DIR, "ac-recorder.py")

def bundled_tool_path(name):
    exe = name + ".exe" if os.name == "nt" and not name.endswith(".exe") else name
    roots = [r for r in (_MEIPASS,
             os.path.dirname(os.path.abspath(sys.executable)), APP_DIR) if r]
    subs = ("", "tools", "bin", os.path.join("tools", "bin"),
            os.path.join("libreoffice", "program"))
    for root in roots:
        for sub in subs:
            cand = os.path.join(root, sub, exe) if sub else os.path.join(root, exe)
            if os.path.isfile(cand):
                return cand
    return None


def _lo_ssl_context():
    import ssl as _ssl
    try:
        import certifi as _certifi
        _ca = _certifi.where()
        if _ca and os.path.isfile(_ca):
            return _ssl.create_default_context(cafile=_ca)
    except Exception:
        pass
    return _ssl.create_default_context()

# --- LibreOffice on-demand (Windows) ---
# LO is NOT inside the exe anymore (it dominated size/startup).
# CI builds the stripped subset as ConnectDL-LibreOffice-v0.1.0.zip in the
# same release and embeds lo-bundle.json (pinned version + SHA256 +
# size) into the exe. First PPTX class downloads it once into
# %LOCALAPPDATA%\ConnectDL\libreoffice (hidden AppData), verifies
# the hash, extracts there; later versions reuse it when the
# version/hash still match. Linux keeps using system soffice.
LO_ASSET_NAME = "ConnectDL-LibreOffice-v0.1.0.zip"
LO_DEFAULT_URL = ("https://github.com/mhosseinarab110/ConnectDL/"
                  "releases/download/v0.1.0/" + LO_ASSET_NAME)

def _no_window_kwargs(runner=None):
    """CREATE_NO_WINDOW on Windows so ffmpeg/soffice/ffprobe child
    processes never pop a cmd window during render. Empty elsewhere
    and for injected test runners."""
    if os.name == "nt" and (runner is None or runner is subprocess.run
                            or runner is subprocess.Popen):
        return {"creationflags": getattr(subprocess,
                                         "CREATE_NO_WINDOW", 0x08000000)}
    return {}

def lo_manifest():
    """Pinned LO bundle manifest embedded by CI (lo-bundle.json);
    env overrides exist for CI/local mechanism tests."""
    _raw = os.environ.get("CONNECTDL_LO_MANIFEST")
    if _raw:
        try:
            _d = json.loads(_raw) if _raw.strip().startswith("{") else \
                json.load(open(_raw, encoding="utf-8"))
            if isinstance(_d, dict) and _d.get("sha256"):
                return _d
        except Exception:
            pass
    for _root in [r for r in (globals().get("_MEIPASS"), APP_DIR) if r]:
        try:
            with open(os.path.join(_root, "lo-bundle.json"),
                      encoding="utf-8") as _f:
                _d = json.load(_f)
            if isinstance(_d, dict) and _d.get("sha256"):
                return _d
        except Exception:
            continue
    return None

def lo_cache_root():
    _env = os.environ.get("CONNECTDL_LO_HOME")
    if _env:
        return _env
    if os.name == "nt":
        _local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(_local, "ConnectDL", "libreoffice")
    return os.path.join(os.path.expanduser("~"), ".cache",
                        "connectdl", "libreoffice")

def _lo_install_dir(manifest):
    _ver = re.sub(r"[^A-Za-z0-9._-]", "_",
                  str((manifest or {}).get("version") or "unknown"))
    _sha = str((manifest or {}).get("sha256") or "")[:12]
    return os.path.join(lo_cache_root(), "%s-%s" % (_ver, _sha))

def _lo_soffice_in(root):
    for _rel in (os.path.join("program", "soffice.com"),
                 os.path.join("program", "soffice.exe"),
                 os.path.join("libreoffice", "program", "soffice.com"),
                 os.path.join("libreoffice", "program", "soffice.exe"),
                 os.path.join("program", "soffice")):
        _p = os.path.join(root, _rel)
        if os.path.isfile(_p):
            return _p
    return None

def lo_cached_soffice(manifest=None):
    """Cached LO only when marker version+hash match the pinned
    manifest (reuse across app versions; re-download if changed)."""
    _m = manifest or lo_manifest()
    if not _m:
        return None
    _dir = _lo_install_dir(_m)
    try:
        with open(os.path.join(_dir, ".connectdl-lo.json"),
                  encoding="utf-8") as _f:
            _mark = json.load(_f)
    except Exception:
        return None
    if (_mark.get("sha256") != _m.get("sha256")
            or str(_mark.get("version")) != str(_m.get("version"))):
        return None
    return _lo_soffice_in(_dir)

class LibreOfficeDownloadCancelled(Exception):
    pass

def _copy_bundled_ucrt(soffice_path):
    """Win7: soffice needs UCRT beside it; copy bundled app-local
    UCRT DLLs (if any) into LO program dir. No-op elsewhere."""
    try:
        if os.name != "nt" or not soffice_path:
            return soffice_path
        _src = globals().get("_MEIPASS") or globals().get("APP_DIR") or os.path.dirname(os.path.abspath(__file__))
        _dst = os.path.dirname(os.path.abspath(soffice_path))
        for _n in os.listdir(_src):
            if _n.lower().startswith(("api-ms-win-crt-", "ucrtbase",
                                      "vcruntime140", "msvcp140")) \
                    and _n.lower().endswith(".dll"):
                _t = os.path.join(_dst, _n)
                if not os.path.isfile(_t):
                    shutil.copy2(os.path.join(_src, _n), _t)
    except Exception:
        pass
    return soffice_path


def download_libreoffice(progress_cb=None, cancel_cb=None,
                         manifest=None):
    """Download+verify+extract pinned LO zip into AppData cache.
    progress_cb(done,total,speed_bps). Returns soffice path.
    Raises Persian-message Exception on failure/cancel."""
    _m = manifest or lo_manifest()
    _cached = lo_cached_soffice(_m)
    if _cached:
        return _copy_bundled_ucrt(_cached)
    if not _m or not _m.get("sha256"):
        raise RuntimeError("مشخصات بخش پاورپوینت در برنامه نیست")
    _url = os.environ.get("CONNECTDL_LO_URL") or _m.get("url") \
        or LO_DEFAULT_URL
    _total = int(_m.get("size") or 0)
    _root = lo_cache_root()
    os.makedirs(_root, exist_ok=True)
    _part = os.path.join(_root, LO_ASSET_NAME + ".part")
    _hash = hashlib.sha256()
    _done = 0
    _t0 = time.time()
    try:
        _req = urllib.request.Request(
            _url, headers={"User-Agent": "ConnectDL/0.1.0"})
        _opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=_lo_ssl_context()))
        with _opener.open(_req, timeout=60) as _resp, \
                open(_part, "wb") as _out:
            if not _total:
                try:
                    _total = int(_resp.headers.get("Content-Length") or 0)
                except Exception:
                    _total = 0
            while True:
                if cancel_cb is not None and cancel_cb():
                    raise LibreOfficeDownloadCancelled("دانلود لغو شد")
                _chunk = _resp.read(256 * 1024)
                if not _chunk:
                    break
                _out.write(_chunk)
                _hash.update(_chunk)
                _done += len(_chunk)
                if progress_cb is not None:
                    _dt = max(0.001, time.time() - _t0)
                    progress_cb(_done, _total, _done / _dt)
    except LibreOfficeDownloadCancelled:
        try: os.unlink(_part)
        except Exception: pass
        raise
    except Exception as _e:
        try: os.unlink(_part)
        except Exception: pass
        raise RuntimeError("دانلود بخش پاورپوینت نشد: %s" % _e)
    if _hash.hexdigest().lower() != str(_m["sha256"]).lower():
        try: os.unlink(_part)
        except Exception: pass
        raise RuntimeError("فایل دانلودشده سالم نیست (بررسی سلامت رد شد)")
    _dest = _lo_install_dir(_m)
    _tmp = _dest + ".tmp-%d" % os.getpid()
    shutil.rmtree(_tmp, ignore_errors=True)
    os.makedirs(_tmp, exist_ok=True)
    try:
        with zipfile.ZipFile(_part) as _z:
            for _info in _z.infolist():
                _name = _info.filename.replace("\\", "/")
                if _name.startswith("/") or ".." in _name.split("/"):
                    raise RuntimeError("فایل دانلودشده سالم نیست")
            _z.extractall(_tmp)
        if not _lo_soffice_in(_tmp):
            raise RuntimeError("در فایل دانلودشده LibreOffice پیدا نشد")
        with open(os.path.join(_tmp, ".connectdl-lo.json"), "w",
                  encoding="utf-8") as _f:
            json.dump({"version": _m.get("version"),
                       "sha256": _m.get("sha256"),
                       "size": _m.get("size")}, _f)
        shutil.rmtree(_dest, ignore_errors=True)
        os.replace(_tmp, _dest)
    except Exception:
        shutil.rmtree(_tmp, ignore_errors=True)
        raise
    finally:
        try: os.unlink(_part)
        except Exception: pass
    _so = _lo_soffice_in(_dest)
    if not _so:
        raise RuntimeError("LibreOffice بعد از بازشدن پیدا نشد")
    return _copy_bundled_ucrt(_so)


def tool_path(name):
    if name == "soffice":
        return (lo_cached_soffice() or bundled_tool_path("soffice.com")
                or bundled_tool_path(name) or shutil.which("soffice.com")
                or shutil.which(name))
    return bundled_tool_path(name) or shutil.which(name)

def recorder_command(link, stem, segments):
    """فرمان اجرای recorder؛ در exe فریز‌شده، خود exe با پرچم
    --recorder نقش recorder را بازی می‌کند (پایتون جدا لازم نیست)."""
    args = [link, "-o", stem, "--full", "--capture-seconds", "120",
            "--segments", str(segments), "--keep-intermediates"]
    if getattr(sys, "frozen", False):
        return [sys.executable, "--recorder"] + args
    return [sys.executable, "-u", RECORDER_PATH] + args
def _recorder_env(stop_file=None):
    """Recorder child always speaks UTF-8, whatever the Windows
    locale/codepage (cp1252 crashed Persian log lines)."""
    env = {**os.environ, "PYTHONUNBUFFERED": "1",
           "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1",
           "CONNECTDL_GUI": "1"}
    if stop_file:
        env["CONNECTDL_STOP_FILE"] = stop_file
    return env

def make_stop_file():
    """Unique stop-file path for one recorder run (not created yet:
    its creation IS the stop request). Cross-platform graceful
    stop: Windows Python cannot send SIGINT to a child
    (send_signal(SIGINT) is unsupported/swallowed there), so the
    GUI touches this file and the recorder polls it, then builds
    the partial MP4 exactly as on SIGINT. SIGINT stays as a
    Linux fallback."""
    fd, path = tempfile.mkstemp(prefix="connectdl-stop-",
                                suffix=".flag")
    os.close(fd)
    os.unlink(path)
    return path

def request_stop_file(path):
    if not path:
        return False
    try:
        with open(path, "w", encoding="utf-8") as f:
            f.write("stop\n")
        return True
    except Exception:
        return False

def _remove_stop_file(path):
    try:
        if path:
            os.unlink(path)
    except Exception:
        pass

DEFAULT_STEM = "lecture1"
DEFAULT_SEGMENTS = 10
# بعد از توقف، recorder از دانلودشده‌ها MP4 می‌سازد و
# ساخت فایل یک کلاس طولانی چند دقیقه طول می‌کشد؛ خاتمه اجباری
# فقط بعد از این مهلت (10 دقیقه) یا با فشردن دوم دکمه توقف است.
# قبلاً 15 ثانیه بود و وسط ساخت، فرایند کشته و فایل از دست
# می‌رفت (اجرای piwwwm3lmxbq حسین).
STOP_FORCE_TIMEOUT_SECONDS = 600


def recorder_version():
    """نسخه ac-recorder.py را از روی فایل می‌خواند تا بنر همیشه
    با recorder هماهنگ باشد؛ اگر خوانده نشد، "0.1.0" برمی‌گردد."""
    try:
        with open(RECORDER_PATH, encoding="utf-8") as f:
            for line in f:
                m = re.match(r'\s*VERSION\s*=\s*["\']([^"\']+)["\']', line)
                if m:
                    return m.group(1)
    except Exception:
        pass
    return "0.1.0"


VERSION = recorder_version()

# نام برنامه ConnectDL است: عنوان پنجره فقط همین نام و سرخط
# پنجره «ConnectDL - v0.1.0» وسط‌چین و چپ‌به‌راست است؛ بقیهٔ
# رابط فارسی و راست‌به‌چپ می‌ماند. شمارهٔ نسخه طبق گفتهٔ حسین
# روی 0.1.0 ثابت می‌ماند تا خودش صریحاً بگوید بالا برود.
APP_NAME = "ConnectDL"
APP_HEADING = f"{APP_NAME} - v{VERSION}"
WIZARD_STEP_TITLES_FA = ("لینک کلاس", "مسیر ذخیره",
                         "بخش‌های موازی", "بررسی و دانلود")
_FA_DIGITS = "۰۱۲۳۴۵۶۷۸۹"
# هر خط لاگ زمان کامل دارد (تاریخ، ساعت:دقیقه:ثانیه
# به وقت محلی) با رقم انگلیسی؛ خط‌های recorder که از قبل
# برچسب دارند دوباره برچسب نمی‌خورند و خط‌های ماشینی
# __PROGRESS__ دست نمی‌خورند. تشخیص برچسب موجود، قالب تازهٔ
# انگلیسی و قالب‌های قدیمی (رقم فارسی، با یا بدون نام روز
# هفته، با یا بدون نشانه‌های جهت‌دهی) را می‌پذیرد.
_LOG_TS_RE = re.compile(
    r"^(\u200e?\u2066?\["
    r"(?:(?:دوشنبه|سه‌شنبه|چهارشنبه|پنجشنبه|جمعه|شنبه|یکشنبه) )?"
    r"[0-9۰-۹]{4}/[0-9۰-۹]{2}/[0-9۰-۹]{2} "
    r"[0-9۰-۹]{2}:[0-9۰-۹]{2}:[0-9۰-۹]{2}\]\u2069?) ")


def log_timestamp(now=None):
    """برچسب زمان کامل لاگ: [2026/12/28 17:43:48]."""
    _dt = now or datetime.datetime.now()
    return _dt.strftime("[%Y/%m/%d %H:%M:%S]")


def log_line_for_display(msg, now=None):
    """خط لاگ برای نمایش در پنل گرافیکی: براکت زمان با رقم
    انگلیسی در سمت چپ خط می‌نشیند تا ستون زمان‌ها مرتب باشد.
    نشانهٔ LRM جهت پایهٔ پاراگراف را چپ‌به‌راست می‌کند و
    ایزولهٔ LRI…PDI ترتیب داخلی براکت را نگه می‌دارد؛ متن
    فارسی بعد از آن با جهت خودش رندر می‌شود. برچسب قدیمی
    رقم‌فارسی هم به رقم انگلیسی تبدیل می‌شود. خروجی ترمینال
    از این تابع نمی‌گذرد و نشانه‌ای ندارد."""
    _out = []
    for _line in with_log_timestamp(msg, now).split("\n"):
        if not _line.strip():
            _out.append(_line)
            continue
        # فاصله‌های اول خط (مثلاً خط پیشرفت recorder) نباید
        # براکت زمان را از لبهٔ چپ دور کنند.
        _stripped = _line.lstrip(" \t\r")
        _m = _LOG_TS_RE.match(_stripped)
        if _m:
            _ts = _m.group(1).strip("\u200e\u2066\u2069")
            _rest = _stripped[_m.end():]
        else:
            # تضمین نهایی: هیچ خط غیرخالی بدون براکت زمانِ
            # سمت چپ به پنل نمی‌رسد (خط ماشینیِ راه‌یافته،
            # traceback، یا هر قالب پیش‌بینی‌نشده).
            _ts = log_timestamp(now)
            _rest = _stripped
        _ts = "".join(
            str(_FA_DIGITS.index(_ch)) if _ch in _FA_DIGITS else _ch
            for _ch in _ts)
        _out.append("\u200e\u2066%s\u2069 %s" % (_ts, _rest))
    return "\n".join(_out)


def with_log_timestamp(msg, now=None):
    """به هر خط غیرخالی پیام، برچسب زمان کامل اضافه می‌کند؛
    خط برچسب‌دار و خط ماشینی __PROGRESS__/__NEED_LINK__
    همان‌طور می‌مانند."""
    _prefix = log_timestamp(now) + " "
    _out = []
    for _line in str(msg).split("\n"):
        if (not _line.strip()
                or _LOG_TS_RE.match(_line.lstrip(" \t\r"))
                or _line.startswith(("__PROGRESS__", "__NEED_LINK__"))):
            _out.append(_line)
        else:
            _out.append(_prefix + _line)
    return "\n".join(_out)
# اندازهٔ جمع‌وجور پنجره برای هر مرحله: سه مرحلهٔ اول فقط یک کارت
# کوچک‌اند و پنجره نباید بزرگ و خالی باشد؛ مرحلهٔ آخر (پیشرفت و
# لاگ) بزرگ‌تر است.
WIZARD_STEP_SIZES = ((700, 500), (700, 500), (700, 500),
                     (880, 780))
WIZARD_STEP_MIN_SIZES = ((620, 440), (620, 440), (620, 440),
                         (780, 680))


# ------------------------------------------------------------------
# فونت وزیرمتن (Vazirmatn) نسخهٔ 33.003 — داخل خود برنامه جاسازی شده
# تا ظاهر نوشته‌ها روی همهٔ سیستم‌عامل‌ها دقیقاً یک شکل باشد و فایل
# فونت جدا لازم نباشد که هنگام کپی‌کردن برنامه گم شود. دو وزن
# Regular و Bold با zlib فشرده و base85 کد شده‌اند و هنگام شروع
# رابط گرافیکی با QFontDatabase ثبت می‌شوند؛ اگر ثبت نشدند، برنامه
# مثل قبل با فونت سیستم ادامه می‌دهد و خراب نمی‌شود.
# مجوز: SIL Open Font License 1.1 — متن کامل مجوز در
# VAZIRMATN_OFL_LICENSE پایین آمده است.
# ------------------------------------------------------------------

VAZIRMATN_OFL_LICENSE = """Copyright 2015 The Vazirmatn Project Authors (https://github.com/rastikerdar/vazirmatn)

This Font Software is licensed under the SIL Open Font License, Version 1.1.
This license is copied below, and is also available with a FAQ at:
http://scripts.sil.org/OFL


-----------------------------------------------------------
SIL OPEN FONT LICENSE Version 1.1 - 26 February 2007
-----------------------------------------------------------

PREAMBLE
The goals of the Open Font License (OFL) are to stimulate worldwide
development of collaborative font projects, to support the font creation
efforts of academic and linguistic communities, and to provide a free and
open framework in which fonts may be shared and improved in partnership
with others.

The OFL allows the licensed fonts to be used, studied, modified and
redistributed freely as long as they are not sold by themselves. The
fonts, including any derivative works, can be bundled, embedded, 
redistributed and/or sold with any software provided that any reserved
names are not used by derivative works. The fonts and derivatives,
however, cannot be released under any other type of license. The
requirement for fonts to remain under this license does not apply
to any document created using the fonts or their derivatives.

DEFINITIONS
"Font Software" refers to the set of files released by the Copyright
Holder(s) under this license and clearly marked as such. This may
include source files, build scripts and documentation.

"Reserved Font Name" refers to any names specified as such after the
copyright statement(s).

"Original Version" refers to the collection of Font Software components as
distributed by the Copyright Holder(s).

"Modified Version" refers to any derivative made by adding to, deleting,
or substituting -- in part or in whole -- any of the components of the
Original Version, by changing formats or by porting the Font Software to a
new environment.

"Author" refers to any designer, engineer, programmer, technical
writer or other person who contributed to the Font Software.

PERMISSION & CONDITIONS
Permission is hereby granted, free of charge, to any person obtaining
a copy of the Font Software, to use, study, copy, merge, embed, modify,
redistribute, and sell modified and unmodified copies of the Font
Software, subject to the following conditions:

1) Neither the Font Software nor any of its individual components,
in Original or Modified Versions, may be sold by itself.

2) Original or Modified Versions of the Font Software may be bundled,
redistributed and/or sold with any software, provided that each copy
contains the above copyright notice and this license. These can be
included either as stand-alone text files, human-readable headers or
in the appropriate machine-readable metadata fields within text or
binary files as long as those fields can be easily viewed by the user.

3) No Modified Version of the Font Software may use the Reserved Font
Name(s) unless explicit written permission is granted by the corresponding
Copyright Holder. This restriction only applies to the primary font name as
presented to the users.

4) The name(s) of the Copyright Holder(s) or the Author(s) of the Font
Software shall not be used to promote, endorse or advertise any
Modified Version, except to acknowledge the contribution(s) of the
Copyright Holder(s) and the Author(s) or with their explicit written
permission.

5) The Font Software, modified or unmodified, in part or in whole,
must be distributed entirely under this license, and must not be
distributed under any other license. The requirement for fonts to
remain under this license does not apply to any document created
using the Font Software.

TERMINATION
This license becomes null and void if any of the above conditions are
not met.

DISCLAIMER
THE FONT SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT
OF COPYRIGHT, PATENT, TRADEMARK, OR OTHER RIGHT. IN NO EVENT SHALL THE
COPYRIGHT HOLDER BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY,
INCLUDING ANY GENERAL, SPECIAL, INDIRECT, INCIDENTAL, OR CONSEQUENTIAL
DAMAGES, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
FROM, OUT OF THE USE OR INABILITY TO USE THE FONT SOFTWARE OR FROM
OTHER DEALINGS IN THE FONT SOFTWARE.
"""

_VAZIRMATN_REGULAR_B85 = (
    "c-q9h2UrzH*8n^-yZ2s-(u)nH2v`u1u1FQJp`sw5^rF(cARWbm0(KO^-dhyAV8y7hmqcT4(HL7Si7_ho?)}f~EnJOx-|v0?=YM|8"
    "FuSv7&YU@O>dY=d7$KyM$`OMy2m1~3-`r(=6T)d~2;r@R14jk@6k@my;q<)-1s4tu8tYrP==;qGe{YXamyx4_>>Ls`!hQhQDS#y="
    "J}owL<E1oBgp9T$B>FHZHYXF>bpRh!NNrMT!Nm6$&-o+Nvjf8F0f`f06O4^)Q{b5xic2CiXdhE&0G|`wcTY^qo#OmDXAs=qM9AP;"
    "YDRo);K=y{5$X!~HB!@Jr(_C3(Vy@<4B$=EW78(A_BnhNVTS~Sgz1?XIk~$mH-13a?HWQ(y)v^WWF`u$XF&h;053vx?q=xJ+mj7v"
    "qqPV8g%~wTC%Rf9c~9&6H=j0(ty|}4#;WDOtq>6;`+<IHPOZQb&C_CQagb&#k4fc6;7nWK_hMv(BBAG(&joPLva|4fxIzL)!7@PE"
    "RaP@M&_trA3S5p%nR3}BPo63KpyLQhB{CY+>I4SR>|+W~+5W<b6a=wMHA>)zaziHUOk^O)M!BLw={sS6q^_t{pZ&kRR^0zD{a7*D"
    "!j48&z^5r}F^a`vo@e~^zt-N+ryTky>L_H%mP?Na)+19k5yr1ZTbQTNz5wO_e|;^eLTlN_sEW2J+Lh1bbg^Y9nt6f-vZ?U=0zAt>"
    "h3s~eKx@@&)tcwYKEU||>IT#m#;{l1lRoGGevaydOVI(rK~x9#yWoB<=_7rGpG(g|{Q~MApuP_EZg{>Gp3j2&2XKEF>Wffsg?3|T"
    "7r^~~xL?F3BWLC^vQg9m0oo$yj&`$Sfd;syH9HFCu#d0TLS4aDOJA@*LTPLNy0(BC3t^pw1XZc+1e|mpk7e^yy(S&dGI9k)u|J|z"
    "d_(#pzJr$i8|)X?Q(;XGqZrW|lq6h_VifoPwJt*w|Is!EWwU>xynpS}4#tgyai^kmxF65HhWlY?&cD{j(P-8b`Tbihm<97yw9#@J"
    "Ik48K=Ray%n$afa6O3(-s@W1WnV<WAyZ*Q5^HKHxgy-w)4xq!JYod<GLuiQl{#z|zQGYfVS+kdrHrpF%{nz?D3S}+OkbkYmqcqh*"
    "rlBH)B<b{8cmj>0Mb&Z&d!uSvEBky#6WO0pqVj$knm`27D?~?nkrs4HdYRFe9#uSN!jQKh3so@LsEf!>-mer@Gec2N{2n!ueaIV%"
    "0qKU8Ls4f^&@}uCEhc+F_U%z5EzDdrS8+`X*tlFa79}w!(N<!E7T`t5gs{-gp;f}6D1upv<^hkB*a{R4y6Df&N1=j_aD4_v6A92V"
    "4ov`CQw??{oyrXU1I+~<xZzf`ob`k;{!=MKS>z2G#co0~SREA0UqhQ<JgTM7h29_+K7e~RTBz)kfa+kq>)2hWl+p`hE`YgLku%5x"
    "bj3q>O;*?{C>dabF;81P;ErHZfL0wemA@`SIl{{*fiz1W!?iQCxv-a!Cp_=VUzZ_sW*r&;c2W;`9Lx4c-S}FyoIus20QG}#VH0bI"
    "W<i<GEI|{Y<daD#70P&!%Np=6nAX6TNFoONdkFeDp=w-)#_%=p4EVJKw@R-<xeTQl%1P!fZI|v=>yP3|d+AR6hx9YtH{ci2qlA_2"
    "Wwih|ExD)xa4d(i2-YH%RPxs$<PxlbF371a@M04RXPr=AHXW70ny&$y;K8aP8`29|h*<Cw+t55p7oG@mH5)asEbuJ_a6=J>z}!=$"
    "hlmx(uDlKSlK^}g26kW?@GOMCE(7}k>%+u?-=HwRgPocWy#A_){9vtngDs)=i&UPKp>51{v>Na&1AIkr|6XW?f`!f~P;eKGrESb&"
    "w1`;`&t?PsY<WMb122#tIgDmNv4*x}fKQ_GL5$I2(N^RqT!1!#4XkDdgU_DF`^RYJ3>waygMRbTY;pp1C)c3QT{HmKgYU0LqoCO1"
    "I@F!=gzQH(w6Ld;7t{$*f`r3RIN5;;K<8Ge<pEAJ&<oY#hT>^W@w3lRINk+zvkZ-ddAPH-z%L!-%U_qFJYh1(N*U1q2894mma*C>"
    "o4+nYrAz?Qqr4Y308Yg^?nM4%B~m9VrSHjUq|Pn}odMs@hJo$UL8G9r7u>rGZ=eanekhaPGpDJ260d_YM}T3S>3U5AzbS+FrF8Ih"
    "643jt@@LyMvm9c&ji^1<b0U=PB`%<=@|cL)6=m!IdIB>0N#Q$qnn8AXp9wO;$6w>YF2j0&e)k0buZdf^x4e&=j~qcxL&$!q%s(Wd"
    "-n@UJyajv;Ty&kN{F3pg4CZDH>pq(qjNHJ~7R$?6C}n(mB8q1`z`os)MuSf`2YVO~br-<~zFsDj!t-VnPitDh7KJMca}AzBAxD7c"
    "P}Fl#JYQO6Mes^ifKPm(I0bzHzEoOFPD)RZSJD?u59upriS!luO<K(Kk)B{eplu<vNukYI`bzi)`piM`qIOVs1w1F9PL|O`Y2|T3"
    "f%)`@(ut4W5pt&yHxwFq>&u@RL+J={`3+f(IzZ_K_mH0;ODMhNFgj4Yp@hn6oKFkGpxuH&_$M+7#X<cE))Z>=I}}>SLmZU^?LF85"
    "v_`L)mk^H(!glO_G#c)gDQe~p$ig7(#Jomx!7dCThG?X~9Bre#6=eW#hQPdcOJC7B!<xr4n}HXt(pQugSfdNX79}dyf`{J-&vk%L"
    "inW;vB?9{ALixtMV$E2ewsm8Szg_cd`74Yy3h=i`U-9dB35pF|FP5zhr9nX>e~+QuLh))g&@TwuHb`IbZL<Nc2KpJnJ*=f@@K^U("
    "w!VT0plc-XpbF?sR^bO+3r@-JkIUMaUTy6{b&&aHxm?h4L<Y-<p~&y4y!@lgYm+14DC8{o6<PhSa;m^X`w<<K&G*fP=SccHxes-+"
    "^mmB4;%OlX5L*B}tQD16=>YZ3C`0rR;+}0NlZipIK{ks2O~%-TD2{!J_QQ2El<(MsysR}cze0>K2<uT91Dl=$Z7;tibN^U}ukQJL"
    "4}1royFq-z+a&PQe14(TR@3|e{OL@ZH&9=xsFgMhY!x4i11=hCgKwz#+D=jXMdMWFAu?0cd|b+aO@nxn`H05JZDE?C=JPlj^L$nF"
    "ITy9Neb9PJ7hKPj+sg=L4fzE1t^c)_+11&~8e(y3=l@$xV`SzmGWtgi7D%lp#0m16G(ph-ixL5CV4aCQT(3p44T!7qxY!H)_eoTX"
    "zV%Z9eP}$k2G-{`#32^IuUz2a5Ln|;aK8=p5Ilpp;1WuNIBBh#Im9wI(0S@J+52cBZ$mmrUnuQIsWcyC{0PYSuPQR04>EoPWc*i!"
    "j4R<Iq%X-H>C3Nm|7%;LYGYLG%72qVg+5dLP}O0o-|Q6RAebk+r@AD}1h|(ny%MH^Y`uio!WH`ULP=lS7*$>WPqotC{I5131LZ^M"
    "tD%SDHBUpoKomrxq_4?uXaM9JN&I~v#B8)J5bVCJ4wBaf^16W53V#gi^qBf&$i2-K^ikgo_i;-4z|K$`Lwz;P(Z5)y=|EQ}utBHc"
    "`ZZinm;SD>JxaJ-$gRMK0FH|aKO%3xAaB3GXn)(6{HJ@x`v038eC=EQaS!o>MlZPE1^18sc~9dCVHe<m3tUh9=l$2d>c9D}ul?=U"
    "^7FNC;^PolYt|30Q=x!duzSDqQ@drphw@t?w`>5cuZq8*Yxuv)8e0uH+K*7Gr7xj=Npl>!FQcgWtw<*nuI3E6fJ(edZ7j8~szvY;"
    "bpu=5i`pvH0x`8Vvj%DL_h5@v3(Xb5291V5YYN25@$?$nTwqwb1IzGn7sH!01H_7cfto|*NQg?|sy!;jWq2N5h}Ymo{1!_|XW~l6"
    "k;CK%a+cg9e=?Y17<ERQu@JTw>In^norT?m{e>RF;leOsxG+nYD=ZKe3rmGlg)@b-g$sm>giC~V!g}Ev;d<eB!kxl>!e-%7;rGIG"
    "!Yjh-!u!JK!cU@jQ*~2A)2^oGrq-r*ruL?eru|I^nEILKnwFWaH{EW!%e2|_h?&4l-^|F&+|0_%)-1}Lm<!Fd&GpO;%{!TQHScXc"
    "#5~4)g5^2O3$1MH=+<$qX{{x#wXLgKH?;0--PL-$^=|8f*2k^STcr{&$sZCim&+~SmUEA}_nerMN+nV$Z@=3kQ?#0&|7yGw=Kq;="
    "kk9`#%>O3LA1UYGPN*ZFzZuNmTNof5FN{%{{|sRzKmS^O{;OgBTjcXUEIckeEj%y$QFs^T|5g-dicB?3jZIBWElqpD{2fgDDd)e="
    "bR*2a$@K6S^AG3euVt?L#rzZa`Qz5W){xeTt%a?Xtt(;vn_3%NkG1~PdcXCT)@Q9^i6=k*OfHXG$gSX>aDT!4#V~&ibB7=4cs?#i"
    "Xc3e`6fJ!sy#uY6p=^W_!yS}Xabe<l;u>+4c&4~QJWX6Ko(-AId?@weCE~@j!1WUGeDOTm&i`HjrB-$gS4*L66>ktX(7VT<74Gx#"
    "gGX-=dQ|af{G+7D4UdZXwwTA`9)~^Fdn|a&Jo0_8>EQ%~9(KG><r)1Vdf4H?t_K?);0N^x-R*pTH0ahPD5uq$)f&|{tF2R83uUR="
    "47KTM)6_u1MJ~eW!XlxXPz0V_8%if(2SFG43BzZ+pH@sJlMTPK6;v^~@=}cc<%gO0<x|M}W%Ydi_gq<#wa{lwo&0V&vjcwbU`{eW"
    "GC%VzKdWH5#9aBtSm*fP7a)dEZ9U2VJ^|(Qzf!qZ<+@P@E&CyXxRzLB37$f_;6cQWbR?Z{5HZ8a_<LePMhWbQI+;Mm;Z1lI8A^Qd"
    "4E!D^5g&XXH02<%#KB-&dP0uof;>?Inusz{9;!z3Axc_@Hlk*99o;~;&?EFa`hbmbM{I^Ia336wLvaKiO>*&m?2JQj49>(QxDGV$"
    "DE<Negs<b9_&5AJ=7=%rPV7lPGM1zWOaxs87J}}A-gq1i!{hN7{0=Y0lgJpHA?Sglh&Rr|X+#e<<6p=W;*6i+$;6x_lNj6&zXW~m"
    "iYF3XqK^*|9imO5i4`(L>PQ<|AwAFl0dhb=kev=gBhYk^|5C7xG3Wp~jgF!d=qGd%ze1NWi#{PK#@G_Q$NTU=?1J6!SnQ5R;Q=@S"
    "PsgQrDxQWf;4}CfK93h;F%f_*#l(mZoKFl$CP^jfBtu|H!UWc+1NKAhuq*0}2P0b?i=6NTQb3B3J&s3iI0yB|xhMozBR^b*0&xWj"
    "$Mex(T#iyO#4dO@DJG>T4ev#{_&CbO$Iu-7BgEO4P%%D>D)Ch`4Hu&+_#&E%uc1ZwXM6)K#kbH3d>1u9WU>n1Lu>F;$QoXwz4%YG"
    "3;%)NqH%a0I#1Nlac~-Ei3lAg47x-5q6fqY-6M|ZG3k$95Kr_Q8GwEz?xdVdL+?l^dP736fuIZ4BsoY-(y*?eGgc$nSWD0en+Qy?"
    "wZIDZ#C8H3>?p9seFc5+V|0cHv4~_L3mk|<*aKZ9hBy(&;YeIaTnI~I@d<nY_a{G-8(@QPlRM-tc|?98kI7T=8+k^alUL+5c}xBv"
    "@5u-9k$fg%!hxm63;}D+GHOgarajY<F=4thR!kqJFXO_vGVY8QGmr^j#xTLmSSExCWx|<wCV`p2Ok#4F$;=F97BicvVrrNL%p#_i"
    "S;jOlE0{H`fE8k2?2Wy!Cq9W!<CS<Wu3<%FGU-kF5L;qHdXiqG2hPITIGR<%RrnNsLA>w|{1Cq(ro>HPj(xy0#}O?Og*T8PY-eIY"
    "g7I_w05{<kcsZ`e4Xi0^#+tL%Y$BV)CbJoA1G|!4#ja-8uxr`%>_&DIyP4g}zGpwMf3qLiPwZ#5l@+rRRw_UOEFc0#zzPHc$Yl;<"
    ">5N9UMxp9mkQ*vPo6u!+2mOZr1S!@8jkLgaAie&eOHrWnc_6!Ufr^cI7d`^oB_Vx@2k8A+5=+uRGG~wlWChtw_L7&3De!I@{F}?v"
    "GaH%R%u(hX^E2~^RcCG4{_G$&kDbOYWgFQu>_b5pK@WkGz*`U?2o=N&G6aQ!nSzCa6@o2-eS+hH3xb=1CxW*EF<55<p{cO9&{Y@("
    "QN%&vN#O?(5ow9MM8iduq7$N<qStCY)gslB)F!J<RjW~}Q(F(#{-rvrZldn5o~B-)K0|$x`Wp4`)SJ{#sb5jQtNu*=y#~@~r_n*9"
    "yM~>HyN18U7>y{6B#m5+a*b+@Z5rn^e%AO!L#o+X(@oP)Gf*=|GgGrzbC%{J%~hJ)G!JNguX$PXj^=Oen0DRTdAEygSKn@TyL0V+"
    "Z}+LapuKK;>-I72Q`;|XzoGrE_D9;EZGXM}qxQeI|D+|*($yNORiM?R^|v;ot*zZz+gjUE+e>@6cBpo|c7}GN_F?Ta+Sjxn>U7W<"
    "uCqkvuFf-^_qs^8ovxE^nC?>DOS+%+y6f5N4bU5+7o-=hm!h{_?}gq6eWI_W-%;OEzps9({uKQR{dxLp_4nyt)xWF%O#e@PsX=dp"
    "5eDf7^9*(y95py+@Uy`$2Cof18ww3|4NVMt8af;L7>+O;XE@z(zTtAi&4zmoj~Sjf5*m3K4L1rkiZ{wIDl(dBw9sgi(J`ZE#yZAb"
    "jC&Y68G9QC7>5~8F|IRiG(KZ|&G@15E91XAFdeiybn0N$!J|WPhnNnj9j0`s=rFHCLx+1Eo_F}GBkHK#v1`X(9jiOm$^V^#e^)!+"
    "?c~y_y3?~x?>i6bJic>Y=S7`Yciz#tx%27Hce<!`>D^^xmt9?+cll@{G;uXaG$}HvG1+L+Z1Q7QL08?bR$cpc_2@dJYkb$`U3Yc8"
    "(e+g~+|9UKLARORem2!IwK5%QI@WZF=?T+k5G#e6)tfb%oi@8>u4!&;Zeea~-p_oH`DpV<^R4E4%nw-zEdnfpEfOp;EJ`e@EDm>X"
    "*S$k`o9+|3@9BP}``zxXmR&4+SSDGnvpjA2&QfaSXf?np&uXjH9jnJy@2#z^2U(A_PPMMG-fZ1yecbv&52GH_d(7|A&|_nd-90|_"
    "RO@Nn)28R(o_Ret^la{Vx#zoHU3&HCHK<oaujF3Yy()Xn@AX};gS}4ny3*@zuitw8*-P4cQtt)5m-pV>`&#dZy(Kp4HkLMyHeNQv"
    "Z9;A0Z8B`8+pMyA*r!_`yFSDF%<i+X&(S{bZLzJot*))JZHVm@+v&DvY_Gw;2evQm`q;VH<=gGCduI36-oW0)-p9Vcey9B*`ycFo"
    "w7=iivu{k_)V|yM9_;&l-=F(F?<;oDaxikRc5rhT>JaX*#NoK3rlYZ=x#M`pY{v%2lTKPrSx&Q@RydnGPjW7EUg^Bc`MFCEmq{+A"
    "E^A!Ab7^w9<nq|%qicIt6W0N*LtLX>lU?&%pSWqbxw;K>t8km=R`0ga?Y`S{w|D(w`la?O>sQ&Yq2G>vE&a~+yWQWUzg2(R{we)e"
    "_TSilPyapc*6va6i`;j*-xweopg&;vfXV>}2E6y^<KgV#?-A-T-(#Q01CM8(+Me#7iJl8Rn>|l>zVK@A)zQn+%ie2%*ATCKuL`fZ"
    "UiDtzdF}H$;&saFs@FZQ=U#t#WAFCf9lX1H+j|f29^xJB9pjzqJ;i&v_k8c=-kZJmdLQ?`;C<8kiT7J?v5%UMfsd)r03Sb}0G}+M"
    "Sw8E0cKbZ`?dF^9yWIE8KxUxp!1RHI17{9gIB?~_?E?=EJUQ^nz`FyV`StX3_8aRL>sR78+wZyGUxNY$g$<fLsCLl(K`#b<@F)IS"
    "{+;}-{2lx~{fGI7_{aID`xpAp@?Ye?%3m_L``}4~a|W*&d}BzrA-#uq4+$8uWXQH52Zx**A{nYN)OYB}q2q^69GX3}Zs>`j=ZD@L"
    "`s>iwL;oITJ8bB%$YGhoN{7uFwqn@EVRwi9I^1r!>+r1Mg~N9YKQR2);jaTa2ABl|1Ox{x2&fM@7jP@!%?OPV9wYKbEF7_KBpT^I"
    "a^%R6k?|wbM=l$=VdTD%r$*_FiXN3RDt}bPsClCrMr|6kXVkG#=L5|HZ3FuU`Uj2)j0#K+%nO_rxFB$K;P$}7ffoYr2EGdXIGP=;"
    "GrG&@)Y0e1sEr946Fp|-nBRg11Qi9H3c4C}FX(yDU%@!IeQ?KM%izAj9>GI{#|Fm+rv<MH-W0qu_*n4e;0I&7k98VbJhpP|;;}Es"
    "{ykP2q8VZwVi95&;vO<MBq$_0Bqbz2q#|TqNJGfFkT;<Yp`M|`LPJ91LeoPFLuZCA3|$$zHFSUIiO@@-w?m(XwuXtq9Kxc)=7qJ4"
    "6OPjx*KM5jIJ<Gv$A^!97;Y9mB0MBKDtuCSM);KQ^6<*=a}lBl?Fi$D@ey$m4H4@jwnv<g_$lH}#N&vU5r0OABh?}eB26Q0BHbeW"
    "A_F5MA`>HXBg-SJBkLm9M>a+tjyw~2E%IUHtH_U0Y?Mw^m#7|5PEp=b0a0O52~n9*#Zi?}i=$RYZI3z_^?lUks5?==Mg18ijn<4d"
    "j<$%li*}D5932!L9i0-LA3ZI4ZghS0#^~MAN2AY0{~Y~G^y}!)F~S(Vn65FsVq9W;V@AY`i<uCU6;l#3JEk^fP0V*OO);lpuEyMp"
    "c^>mV7R9!U?GW2N);@MX?2y=?|L`w7cG4IBGGohQ&&7U@vyBUltByMwZxSCIzcl`K{BQAZ5^@vD66Pc<Nm!e3eS-P~j|o{5HcYrb"
    "(RkwMiB%I%O}sks-Xyb0DU<RiRZN;UsbSK(MD;|&M6<*`iTx4>C5}#vOiW75N<5VKed77V8;Oq--z2ssF-e|D!;<ooHYeRkdXU^b"
    "*(TX3c|dY%^77=($y|y?ihW9CN>a+?l&L8-Da%qer0hyLl5#fXddj1e-%~!N3R2sr8m5}0TBi0%9hW*Ibyw=W)L+w#(uSlJrfp9b"
    "rN^bWX6R>h&T!4}$_UB`&q&B9$e5aOJmXBp-Hcx|Ei-L1!!zSEQ!?{2D>CP0He_zf+>?1M^L*xwtd3c+SxH%CSyfp}vzoK+XEWJ-"
    "vO}|{WzWs7&)%55JNtf)W{yWrMov-AteobY*SXfYvAJov1-UbF7vwI>eLlI{<e15+lc!9cK6(D+y2+;}|2X;n<fnO>dB%AbdA;-I"
    "=iSclk?)l6oga`NmLHRUYKmye*eS77(xwzlnK7ki%K0g+1^o&J6^t&3EJ!NID!5!AE*x4owlKCZt+1eQM&W|O6@^<0_Z7AjUM##-"
    "_^4=T(d44-MSF{$7Kw{Zi+dF37k^j$xWuw#Qb|rpSxHsN(vnprKbP8;W|tl;Jzn}(sie%kY;ajnS!vnKvbkkT%2t+LF1u0opzOD@"
    "H)XBmqH_K6ZsonpUCUF;x0Y|6I%DdEX=>99rgfX<G%aXa^t6;|`O|Jq`&eOGVN>B+;aibjv9w}cMRUdJimMg(rt41cG(BK?-t?8z"
    "H$paOf)M0sjYxzb1~p^M7z^x(u^GdLRY_LOIYoMJA$`P^`1RkogsTuVehws^$tLJ$fDoGn;p*4@n0;xIj~PesgAMqWL=(^d0ULAA"
    "*_zfI$QH%WFIW1C{UkVvERY@av$C=l3N6g7tel;?o0&N~Sy`A14K18pTpS&Yj0|-RjEoH}9b8;obuCPVh6YBggQgba|Gc64dOjY4"
    "M`N{}jVn(cuK0WVino>e`jYgNodum=a35YT?-<y_Cn5Pz(aWog7wwu^J@s@(>h1LsBi9leo%t?f`rwHri*uGDB7KLDC=6z=4LK#U"
    "G?dN5%+O4q7MP7FOkAxkxp46@lf@jAj4&W0B?pZq>G({yx;h-otr9fWalPs!uOT77NB8a2ft!B-SN;v3;17wFCO2{24`eCRQ}U!8"
    "zQQ@Tmwd(p4VEmyw%m_w%@S^JEmw|hA%&AlW%P-BA@`-{u_D}$oWs6Sscak}f_9<2eH8+D*=mYhp`FOu@iFWQ?fhy9yFxo7Z%;s7"
    "p`Bk1Q3$lN^7gwpM2SaBi6;{M*@j2(ml97Ts#C$!M~NpA>!{#qqbCua{RTZkoS6PCY7)`YHY`Gk5=$QXq(aRTB{g|yr3y7&lz8&6"
    "(Ko5t582eWxU(N!`zCkx;{X+Uo+$A=LqA|IB|YbrvwD_lrNqK0u{=Xha1_-%ZX~aHohUv>&>jmRm2pQ07gu9mDV&{LTtR^J%@`A2"
    "4XwOWEP9(cX=`;H;XXPea9kxQ=t<B_s+IO>K4v}i)e5yuVxxSg_QSbc1+S=-TG==XY6**r`8{R>ZX~b4|A+Ancy+e^V*KF9NucQ4"
    "K*OnatByZ#MnA01J?9mkaz!?dg1az&S6)_gp&cxNf-i(+x~RzTA|<^pIFOfl*(wz(@wlMBP){X)cPsI@;4~bo#Isn5#}$vm=1M$8"
    "N<6NJL+VOAdz5%wL2i7Mcr287V$n(LuEe9ESZxxUWUj>GtHctE9^vr-u?3(jVYRi8G2Op4Gt)J5Ffud{ionhpunfI*0sE&9CXl}-"
    "n>d2+J#5WMD5~H-wQ^6edCAhMJu?<@&DdjhouIMl{Dc*~&5sscxGB)%9E#JYq>ASk)=1vh(6fUo`1Kan_M4*#84F#<uSOfn`Qjy~"
    "o=1fxr~Ufk-iwry(v_)GxIeHUr;x3wUmsX%)~O+K<7VbPw=HDM_#jDmSSmLo4q-F}=6e(Dxfw#(QHy}s5NBs6z3$Y28(Ua`K_`YF"
    "RaC58*bc|F%U|r=CY?JMi}r4KQl@>}sBTNknZQj`ixv*Ym*?Cr+l1{eEVzK}Hy7WTU$={U@@&z(m(?Q|(xcs2>07ohyMnF<c9eS!"
    "XPK*z4J0&_i7%7itpDnlB@YUV9yi>6q2H`iI&a1LrK@YpalzIHvp#H`xaq^J`;EENt~O6<yju!u#?L_%3TxI|ZUuk9q0r8c$lC=Q"
    "d3!Q%7i91uO87XiQ*H1jO87W5TL#Y!q&!l>PsBe-KTvpXD4mfKej=XC@9=+3Pa?Yd4SK+8=5_^{q>}XmNR}otl&>_a2b=(XqRXrY"
    "JR-!A%fri$VY9Vsxtj;?oPGZ4m7sAGck!ptpSVk#1bVGi*!0b~R;)+u0>}<)3bNCN4}=D!Mj<vJH~2ShJx<*Cxu!<CX6L#SM~|{K"
    "m49#c-t=)6^Ip9E=Yzh-E>cbADHHhsy)JTotl~A9AA#qSD?g7o2RaW+X#JJ<#U}i?7S4_;b1^hiOvb`OmyG7})~;2~sDOJ)r*z{E"
    "Syo5Nl=EWx)^V(SVq7=yrblEmlaDLH=~7#19*hhcBFKf28R|``CA2idrexw);@7&H3E(DC1G|E?mPb9oz#E2sr9dIEwFsLT;IljM"
    "S;^;4ow!eAAT@_fa%7amj!G@%fj_@GG#=13lNZ)s9M3G0*pfWSoE0ksjVn2u6%sMPQ_bDUbN>r?W~cZr(^b+y3?#4W>e!lP-0r2^"
    "Y@jG#`a)nT_#SmY<}eHM?lSE&W|6L;Syv)A=8U;eD5Bw&6?u7qdp3VHHvA5oVJopQj%ryv^Nd$o(1-8K_avw@)}yu??ZqCKBCp^9"
    "yD;XqawjTl-_OtRObx3NxRl<kv?~1}N3pj4yq)uu>&6_#+A=$N8TFF4yYV`}(<zFDc5it*$6IL`o{ma9k?3d}9zN3W;$<W<wGE4#"
    "5=$g@P{HD(#1e<Ls8C~~#1a?Uh9yRcB@UaYU}>9EB3k^7If35!erraFSWN|sni5MM_=~m~JyBxG%WlJBt;CXt-Bhr!N-TvqQw7UI"
    "C4URSo3`PxP~s`XPrf;){pj;I*J(f6{LOXRkJH=m2;V62JVOidFeN?bm9u*0ZKcGbrNr_K3vm)i_gZc^`wq0h2qAq(tm~+2K<&7-"
    "EAJniow2UP+7@!LWyi8^E?u>BeYJgtNE}-Pjjc=Bq)*~)`$Zb{LQ!IPFq_o6l<Ep#8wa`q*zi9w>B0c)xUF^FoJ_Q|2WbJS^-WDA"
    "0@Sn9mOUbk6+&TD#5g8ZyqK*KFJ@Ayu0ljYb+sGSy>CTBs`@+Ri)d)r7)f}WKC4DUUL~$d^`?B}!sr+ZK0-9q4>Bk^myx{Q{~yL?"
    "c6xk0_SrVu@YUE#Q$g2?3!!5u)|{~DH>5^a3nE0YA&S)^ED`b%;{RV38KY?MfF=-CSOYg4<V>)#hVh-D=ppLzMZC)w0Ym6NBO}Hx"
    "JJG<c&~y2_Dt7no-Fwt=&u3nfJq-G0_OEXi;W9|7%DHm(NTvB|EuE6jhl(ppupZXe)mo#YfBZ~IW$|VDi60s$eaozZD8rJDtl+<5"
    "WLdC5M>b{T1M87y_i(4qu9=>fKN&PEUD{yy;j&kXhoNJFJI8gy%eZ*Ff}7NBmbO-{w$9I23epNL-_q4utfR@jg=_Ae!bjKvpCPNm"
    "z*P&`DqoPSY++_f+!?c#k`gLH+DPsn8bD6Igbk2<Y+`gITS#>s*N!fE9fd6fF5Uw!cBlG5V>9X<bdVVzn%NRrXr|}LC)j4r?7hx;"
    "m)Gs$eqWC5ai>j>%Jf>=kC>Zz?&y<4lgfwab34g($;%$`L)T-M+gaEjr{$cRI%?V|?w7xE#N4kIeT}gHayn`PL@6%7K{LguG)~h&"
    "{|M7uoncIuj!FBf>tD~pn(yvEGCH6;b<T!WhgTG5ci?^_ft<hTNVn;q8iTP2TV7rhQGESK$cbytMz7~nY366gM@bWvxo)Vk-B#I7"
    "b648V)5Uv~N%Hmv-r{|YhvukCc-}%zl3D#M9$NAz<*5=n1>fdsDYWDxowX8s3LeGP)Af?RWIh8otU#XR#tDLM3uk?v6+%N;!M=L1"
    "BF2~x&4F8Zo^!Wg*M#)SS;4Qn273iXSsf&}rsDW0?(N#c_jkBucCFJlEs2c_o`bE8tw)pwNOZ|Nygem=JE*<7YVWBIGKmtX$)XOd"
    "3wlcB1PV?j_m3Z!n1e}`%q7{M1IZdmG=RzEinpa-_wXYTO-*1q*%}E)NNW!MgVUm?lmtN*CzuVL_38WGvObQ67V>`7ROp*Io8bg<"
    "zh&mk7K!=snKO@*`x0|OBliHCaS!H+5gnaH^RSs@?g@&~9%$GD$YmG}&72(#zrg6sW26*~A5Uot4+ncLS<lvN+_<q$yo-{?jH=rx"
    ";ZDjU6oDG=`7-6}`c4^rj^o!gOWr;o=7P}y`h_na1tRJ_@RSxB_sO_J)oC;z_sO1(ZlX~hGyuK>(pQ2{0A_{q`0s72NgqCst&_eL"
    "xB!S1%IDi_@N>R>7ff{wPgkByZjlR5*Ia0~<LS!h<*lDS$QylUo%r(ckqkOgnoOakXQ90tFU|S#_Q6z|r7xg;unP7>sW%S~#*K7W"
    "VyEpUJp6TNkLIHl8GN3Uk29pZp?v@!t>nwwNATLR6*w@1k4t3mg{TWp{VZsY<Kq$;^@X1(_6N{fu0qXz=|&#=VQ7z3nd|-v3VjjA"
    "Oyy$?8T2!$Cyg<rFeVww#~AtY_Rfe#8OB^FT`@Vlkg&hfJYK+!#1na+k}qrhiSDHB2ONdGRmhX&<x+R-5ABPfJ(SPl^X2U{lE%nc"
    "`ii*#tEx*^oW?1#gws)$VYWM-cX{T_D|s!odD+YG7FN{yY5wU+5r^l^Dd%%l8}K3{VC}!zn=ERcuro97P-=7Wr16<Ji0Lmrov~`{"
    "@cO*Oh*T;eFg80~<P0=b%OlGY><sOImDS?8RwHj0@sdj=T>!MU122t5H1g4PrMU^)O(NOd(y|gie<nFe63NCUP9HSiVFxjll!$+V"
    "p1b9{zkE*%z9*m6unv-UjV&!pu=tJS8VMouBw5h0j7*hyOLXMcA{6HL^@vO!7q_^nX&SD6!kH07)aG%sz;gUN4>w3YOA7e-Cxp@p"
    "bC@r;lZ&~Jd~8A}MrdCsZ#Ur9%Y9=Ppim&oha7d;F5;RNnlgR<UEvR_fD+|%rb>dEXo@7(q`X{9`->a^Z>?P0tg!>MSI~YuFPF%)"
    "O--&n%zNP@h&y&dMpZ+E0z;~^w4HtWMY|DFWI<g7yOh{d@XzcCc~o4*&XZ%O?WN3We)d8-8x{CeZZki7md-*2UYpyf#NP&Ah!0Cn"
    "D)G0$7vhN$`Zd0VoLlW>+z>gt0!J(j1w7Zl0AmsNX~hb%sCP+kvRbkts3b^ok#Z5sx%iKMl$&$rG+_<yLtPzVY)WiMd(JkvB$yj7"
    "k6eUf_+2d;&tvK}^sxm*RTf)5;(Pe+$K(2(*+R}-|2PEkk?cC~IBq1ibrRbkSs^(iUq8VVey8ed3{`LNEIjjFlRlR{i_6hJ2rHV!"
    "%mWX!km!jcn6;9(T)LbFHFbHE0|6lwMq^o^#{brZ2L4<@WMs%+lG{^H_HH?#Hu&C*Ij8Lhzpee@*On!-D^B&q$Cn698**FU2pXHB"
    ")6+{*%YNbBi+eFQ8|zl)b?PF!l8-1*m&a?m7V=a>pngJP(b7U5Qm?_rw}OPW*0U2;ed`zS?6@XnLXxABhA6%FN&3yzmot*hg&_-W"
    "*|r=|4|uoe#>eAZ1*Tid#Ng~NCKkNpUWx}Wr<>L&{GU3%+r3d9AN|GecDMPzP4f16yk(d9OS-GISqUEk)GPxFX~RCCk%2y#G9yRu"
    "$&ivP+me{nvE#8r>;v)Xnz;Sv?oi63xNwq%Zpz|z8Y$Cok9Kj82RHHrO%?>1)9pLbUfZ>^UN6f*LAsry`t@&Va0$2SZQ|F*GjD{s"
    "?(ho#%$q{Z@$JUib=2$Mr);*q&banE7QS}6niWHm`UBOeR5L}RkTrRMgOI&UGZB&g$i5>YVKCC6U$ZeVs*Hn_3LwK(7KQ<HZS~ss"
    ")*D?hDsW=;_KxFof1NtPv6pL@x4=0_(_Az=KVf)6pqaCUtF_aZc%By+`vNZ%ae(g@_Cc#Td%um}E=qpKVFML@n<)7mhjys&d#sY*"
    "6h1^|BdByK@uc7@avQ-*krGb|PT|(d;nnzvbn_SRGI}f&ct|W{{_aY8G!%HCeK9isB3|08gdflEFuf9JfHdmT+!WK)&qA@y<Os<i"
    "<E%q730*@S$RzXx8Vk73yS8(GFR8_9+jn8L1;?%&+H>R9p2HUzVZ?3j)RryS{dUA{?7n3ScZxd~g;_B4uQ+iO_nCW%4Pm?(@N(f0"
    "F)POVa;w)!BtIpTB@t|R>67{;zfGI^bV>cMWe2u5EZ((eal=+J$+uBbSt)7sZR9E|xj+0)UAuP5@AUQSfImt4Qlu_8g*s9x#UQ0-"
    "ZToEeSj1V^Nza9mB`LbHl!YuFv1A}KNS5G}yW(8~7mwKZxu*Klg>zfoQXL%A+_s((oNBKoOY~QWw3cG6Mr^+ew_hqQy8T#9#8!*c"
    "9^FQ=`3citezNgZ1~>m=qWFvPnLo&6S%yziB(n>z50TAz@GVKhp2g-feFs*WE#9Tb_3L!xGuM&SoxUz$n2C(&+9|~E%fMQS`oS7E"
    "%XR!0+z;A$p7S>0ki5M_z8gg0b(HXt*r*Mjk3J8{bE#b_@NM`L(W`IbPlR|;2``i?;q!1875q<>@OcoOe+&P9Jm#DD_oLqt-BYID"
    "w5$-i$$9;i?1Dvrh>V_zh`x|v_S1as^KOL<zpGCS-c(Ux?*M|l`{wQ4{}kkUwVHx8=emx)e&=gxR#NPyr1%8rXB)*PN{UZlp$bQy"
    "D&e1@7yK!dj3eij@Xyc;$Sg3*25r6o+G&Z9qqC#z@P&#Gzeyu<ge1y^?$O9pMn})sFz-Q9VfE(?8^tw+iFY`Y8Ea2&-gsiu%oP)`"
    "{rc=9xZCR0+@mAe>$xivR;=rcJ4$n(zkmNcSBkjbI<158AbMs?L3%A@<LN5Y5|GPAb8&7{P-DZw9lNJIUBBV!lwEr{&&twO+qSNn"
    "TUxggJ9MvoTV4IOwmWxmMcoS1`xmX&U%9g0>cRul74-ZnU%F0UB6tPsW<k$7<SS<_vT#)%FB!W!!paF?5KIr5bOp{%*4RjCg0@bN"
    "ows0o0$sryizZdC95_U5<7i8q6E^R;!5F$p?u;)~u4K^iXW>|X7r&Ur>$&kC-WRv{F_jtoN=6+j70>ks%f!GMoCeEu0H`vjCo^)}"
    "#8ahETLo1-Q9?rnQ8GKVZ1V6W<$eL6x9g`2sx9^!BtGJS&yLJlyo*#jaRY`YDh!u@=CPqa&Y&7RGO>Bcr4y?Y$yRqTV17&ECE-rj"
    "Wtt2e5|x8IT$XF>3tZ02$!WPJT=|A3TPoxVtov`+Ln((E3b}&zX)rt4sZxvLR0;DNO%7ikRa%h~+~yY2al?~5?$bwZGY;Fj*r%Gf"
    "OHK(Iv(HZb=_$D(IlZ!Y`1H|=Q>D%j18MM4jT|36i&UT^QQXre{L_u6Pj7Hfai`fuMR-3qjIFu6dh>DO$%W^PA6o%<(xn;#A;`NS"
    "l|U*NB7w+K_@6uyo;d|G)3}R60u?H~8;cekyL?!w%|CJ%LoQBvulHYE6O2Ay>cWPB^eaXeij4Wu|J^@@WKFnP!nL~l%AM5HvV+?j"
    "Y8!Xg@@u{Ez5kl@AKHJ*QOVcfoczof@+=wCSUM^;#0tJKV(uijwFUq37gk?14TnftxChv}VZ~B1QnFjn`0#q=c?Zdob^<-gtyNj2"
    "G?+tk0I!w&bXbYkNRC%=Hq1nGV(xh}-g@nMNjf&=wBG(zR#uE#I4`#5;I_%DdU7Tj%zJJ^PDoU)JX1NxN1M0gayONae)zF?dAu!e"
    "w^l?y0PmuNk3*|f;7#Q4LLBGcRh~DU<71**@)#$ck8$R3ES-rGdkSvPZ3HVd8Zzh{kP>P;KvJ!(x-0FJg_AreHRd<mVDZ2zILc0_"
    "nO*&t%(*E=MGtD%|2pOP%60XN*X;fH6jXP@_p73hPgozhbREw0iy7I&>-3haJ&7e}vkO<xnh;*(;D2RnUSo_~=7zNR(g7tvfuHm("
    "a~~w7mx2PTf1^OLGr$vIVLLgk<!S24Y1Ka@H<!;SDV(|b#MM84$h$kYIdEoR$u!)n@6i68>^3Zjnm;CXP3*Xw*uj3|diLEmf8o}^"
    "wM8SMdxry8_}TMb@{ye9HN4N^Y2w%77kRrUzZNohHzj-=+O7g`B8P{yh~%NU0Loh>^hCT0GGu_}M$j26u}_3}oJw01SROrC3u?=e"
    "z!d2^^Cyus__n4Tk)J16(`{%o`l<kF;%;!4nD@~aH%x1Ex9fiXyKC68ZVmTlQ$b^bhWPTRy#{y^wl5Yf`LNKf%e)RF_Hf@{in`35"
    "+P$jm)-3blbNS!kK_XiE4IT(_;t)C~KZ*DY+EZ{3ZY8Xu14!di{_Qx$Zo4zPl(RX?^$|3#{QO#=w~}T(J;7y3_;=xyP>h7jI>_Zf"
    "L?&*>yr+NqPKk?d<MX?k{Bepizkk2&+0h#}xIXLz&W5>ECqBox)M3AsE4jl!n;bjP_L`?S-Twi!^4R!2qTl6fwidf6p!qeELB|Es"
    "`Sp}YRdCSx>2qsfZ6E_+BY6wck<adAHXf7$W+AgMyrtjNgpF3-%FMjAl6%pFFLN)jQR)m2j~RkS?oRsgqQc|p+-c^$<ld-aKmXD|"
    "nYCvQ@cTnxHtD{wBK0!VSJ;=Trv22`?}s0-^=!?#%d58>d&TsUTY8MDVFkDH`^yNoZK3J%DJWoIUL0Teu4eI@s$)${>JADT#n$U@"
    "r={Iq&)gDQZ(Fx+8(^3WzD<+gPyRNB(aj}SODir<IZ#(rQVZ$#`{{eekKZ$$X(xU^wV+@s&BQ@=={~vv*h%ZJ`qM2Ec8qAmA2oBY"
    "<+d~~pK;&r_>S;N6Mt!9z8AYUubH38ntl$XzM7v2ZyP_z^{$z>bv%8%EdDKTkCxd+Ix3%uf0Vbs<1<4U9xWxFNc6f54<C*HEpK0>"
    "f~SuXPb9Wf!P7=hB0BjEdO$alx+<Xgx9>j4WAXPYqdrlNng`i&+o)ZXqvqk>-yC&6?)6PB?1zZvTU^+WWBL6Ez#}vf64aTls-ZlF"
    "|E7GDgst3q_6s4ordd1l%pFZh#h0?8q|QZ2-3dHUNu2?&PcrIGpl2%7ja5>20vEQ;l7BbwgFH?@!M__Q<JNg4Z=X%FQet70Se~Iz"
    "IEv1ZE97P0S}wVwZyX4l|6{(3^E_fz&V{XdYHEI|AFj5Ep31{v+wr|s)rIN{7%ZwUmj7wguQaH9qGz1Sn7!>PF6S%tX~rHKyQH=e"
    "?PL3>su%CqM^pV$%%8B#FvKWVW08W3#03xMPZ?ygQm9xB;)34t?*Pj9xLb+G1yAGOT9DzfP~wS2$M`)E86FMAYLM6jb0rpEC6-w9"
    "0gng1n1Gd(z-kD=Mq>J+Bz}!o;5AnzziyK}6*RU6va*9Btb9L+{$*Jn&=DJxk=Xk*=emP)J%c?vVGAaio*apn(slNL!GDLIdNO!p"
    "SAE*aT10#58<QT`Yz^+%v)iK<ZuL&?nz1o=b|<&$_)`;nkohQ9+jW|G{5g=d%*bfH0}I@x1u*snANvj{pcwT5$CnuK*^e9EYqdLd"
    "ko);NPK+`4{yXmHgFk3uBPL%w(<6vUXw6}k2n6C}ps;=<@Pwz3YAx<4f7AF7uNV9{RBLf3d3#@8FTRFP#HYRqpNQSR3BRB8{wDl>"
    "yoNvP=noveBs<wuCyp4VMgPNAI0{ES;+*h}$J{b**<*Zza}qR4ek8UMJBb<TC;5RqAXlM3XcX%pJLgpGuZc}?w|m@VyzCzLGk5bY"
    "UP7HWHv;dG9F^?DhqysxIPr!4;Jw+yFus~x7U(YEE71L-JDf%frvYPHk~`u|$wOkw%m;Wax+5=>2qpY|?228laAOW~VQh`$81a#)"
    "bIEuuc?t98@l!j5E#$U;Ht*MYJUl<T%iEoJ{(TLfh!%YV9&EX%5?Ux$Lg%6H+n}i}mqX{Je+&11uuk8iWj|WauT3bl7s~d<Ee*|_"
    "F%51oTiAM!=_-E1d=Niev0^?uZDn<90kt+mAVzp3+ZAtvW*&(rkvd5hlP^iCt1D&->ZXV*sHNa>^K#NhKL1&~obXt9T5P}IiwxdH"
    "2_J_xs=%Ab;UPW>QbG$qDWMB-S{pPy)s$l|1ZkxEN@>zp%nNoTWXgTM`ijBP@yo9mlpis;I?IB7rl)#))@gY{`i5|<_TWHHR?^g_"
    "<d%xYU-b34b_t8RE?c!d(ZIvZbyUcL@jLc~#N<r!8@VWY?|x3rrO-xaZi2^y_z5FYfHs~6`V9bfmd|_we<sDZ3vMXeBk2zQKj1+k"
    "GUzH4vA0PVA^-PA^ubgVop`{#XK!OG4iYLXNoQ|MwPjDin!tVAW93Mvl_TY$Rs3Hr86|xwEMZ3>JLHB2(zg=j`~m-=WRJCz;*7@F"
    "0TKYkyNX(bF_*uph}(F^zL|N(+wuCQ?FXLRy`P?#IsIU2OIdDXU(a2MHy%rRu!HAi<}Y;cF^a8US}<RSbacoR?+aLAd$(fd1jCrI"
    "1G9H6Ub!PUr6_BJUev<iprBD<nEU)NZ{nu7q2`sk?sm-iT{F4`l#UQz7}fW6-pIl6FgJb<LJV^oAh&OYz%4>gWCg3({-`~TKlEwZ"
    "EIVI<fZ2>5KhmU}Kk=<5cB>CHXC!eanwf)=ADggeaz@i3w*TIT+yOkiDnlGa?n|08s>o)^_=kJHv7Y<Ub(Qt}PPuN+($s**{9osR"
    "tjZj?++QU+1sBc#c9cc(A`zBHNX8fh(bYwM?!oVFyJ83?S;Ls&=MonDl)a*4__#A0QW}EO!_u&yY4?o-ysn7X`8X$f4T=a38=qgj"
    "U~vJrqSp{#{hWb*$<0%y?Fk#dGGyz4u~k9I3w=g&#U2ZSim!)!Vv}6+eTVf94RDX0EWVOlpMke@bB+POjuOG^F67?~>O<f6638No"
    "f6yx<*8*n5@Fagpu@E@0`%-+!kRh=<=f+eA1PvIA+YQ?6>+!=+kwcF@9n{w+c!;mJPe^L|!X)nQSa&m>t;G{(csUI#A2)fy(0u=Z"
    "5*rWhan6eLQ=_lNxeQ?H`-V8!dW>-LA0a6i5;+_@diJ6jOd2<m*KlY4uNNxApZ~7vZSU@>2r%<N_RU6^T07?3x^F6frH`|e+W?La"
    "nS7?X8Mt-*7h@oQ)eqOpjRG$%GP)H~L|Al^&%!6*4s1K-FUa#8L2hZ{?Lzk-+JZZ4D=QIj`Cp$*!ge!!0>i!B#}4x;w!?PCKEuYk"
    "dqo8LOt=5nC*;f#M|aZOv}+H)0Y@DBTX!|>P5d|uxTKBNegls3jW)y&5$P4_E#ipYft)}dZD}mBwuXW?RaaNFKzUbHQ&R;6?2GiG"
    "^bqNbPxFxUR1)9>a(L;iS+lSM{JKmpPQ$OfS+XC#AAx@D75%Wh5ABP$D*DjQxV^j+?F@j@%hKyW+27O-x&m~}f&~lyh5}EHg74Wc"
    "I!>Q3&e+hGd=z#~$4=>O7B@n<7A_ElYAV|!mF=zo{1U8-H@U?a%HmAS@E_EXq@%~S<KE@C7rBKWb0*}5q$jo76?hT*hOyvtAXfv$"
    "Dp6Sz$?Yn?fNW@8(8B1@86zD-90Eetj9C~RHhZXRP~Q>Jj5?mQb)vtYol|NQN!l1Q%*UZ`9>v^+#4#a)UHo~xzNM>xabzrw1^Oa}"
    "nR=G{(GJ_H*J<Ehw%o;2#ZCLjNo+8FNd^w%)@CdV=iWtPQ|>n^ZHb(_@S0#L8i0laQZ2?p;R0M;_|pkvMkqT6cGW{><}48j^;o6A"
    "btn2RdV1X*O<6rG<mJ#s@w(g@);?xgYE(f-m+E1Qs`Yfrn<u3fyE&>^`I?T-@D%8BXSwx1a_4tyw3~;!Uk}^oVdZ}{Qo=RtX{TOx"
    "A3Gd@NH1!8>$~=&!yI#aVB3xZEYjBCzayIJBgY2@hx~D>5mGO&-jbhV6D-mWW<u(^=?XXZ{U>h8_r1Dj_p$i}uf^Ri;c!gmKIWpi"
    "c{TMB$*cf>Xs`3I%~HQoSZWfR%u<g5mfDP_4vIZvezipOotd^BV}3hKSN@rdS^VLd$t#>Swl+I2n^<`yuGytHX+o(*_ws~<;(o-+"
    "aOKB&!~IKyNOH<|@SIQ0hN*i~V+V6Rhr}iCp}SGi3Z|dzJvIRqq1lqvjU=W-*yj^{<EN4P0}oPp%WY7tpz)Kh@F-n-Z*C!3CG_CG"
    "hY;Bk{vgMh|Kh`iUm8RC7ervt$SUi~2A}w>tazV>O6&abfuW&+;jKB=a}Fe3N}IZ%JneGQfhwzP%VR~C6V}<;u1~mBbcE(dFhY)O"
    "1Zsnv<?adwvUcste<<W=$nTvCh3<egG&(wTe7^PU2JeK-%mnWSZefnqk)lgUYkT)zmw378m}RzA)q$kTY2^#1rd>)pFb76h&YdBe"
    "!g78u4p>Z2R*B}ZW84CqA$ay_N}cE+ovAu^1{cVn^Z~-zQP)BpXL9pfT7=~vhtvrx0cIL|f!q|_pzp+BM}C`D@&1<YlGSsn)-3TG"
    "6X++nkyl%r=RSTsmHNfN+Yvl(MKbQv%`QBm34S0i&>$Z^`7-qF%qr4>STN@)W__9KGnDNESEWTor>8|nrIWioLozc%dXCM=0Qg9d"
    "tKY#FnaSQsc2vAnE8kF-zgEj1IT#Vo_*zk;ApdyIy6Z_vKd&u2nkHxz&CbZ4>g+UidVYA!h6%MF7W7*1p?1=)%!KOP-BG=wck^F#"
    "@T2hYM~pI(ro5WVJ|-UpQa-0Oc6BslEWpt9TDo*Km;G5F-MUqSdyVxplo$k3IR+YA^R3)KO1%>AMC{Ff{q*H{G((}I<wDN2mH)rB"
    "AV){p=V}(#{Dz@*-Hdkqqw8x$gJMSnJ8J}lM&+c~Iy+d>|HDa=RFnBEu;Smcm2pU9XyMF@Fo>?Rqv6+F8qRYmsy@28d~;CH=JMu-"
    "W|1nJ#x73Od-kG3{llrfrar9i@aTTW>x<jC1tV@{e`Q2M{{L2j^$jgRpPluI_Q(1qwRL|95%)%8%N9+nL!|<|1a4r$z~dOhdONu&"
    "--Xdtxn3~R)pew5AwRl~8U=NL<ahZ69o2-p2e##|EN3#{H_)A(v2#RFlAY7t+VJy!Lw&18^Y17{N~3Tndh-=z=-^>VmX>cujoR-q"
    "wBHo}(G+qOI}a}r4xrz0>$hq8DjT0}DdwHoc~jjd$8-rAkmxxD<T^t7Qt%u9W|B3H?Dd`WT<DRTk)ELe5z@1DE8=QELwQf)>_p!%"
    "*CGntkqf$o>giZS`bmrzEyDQw^z`pJ>7qrP^kjNY#QK{>MK{((M6A0}RCIHF1d%S>vuxF&L#vkUT^Jn^KWS2YL=?HT3hSKD$~w=z"
    "UA2mPdoervBGy?o<LUO8nC(wz%zUyfI(pj^?(Y>VZfwuleq;HH_>cuzx!DWo{^2}Q#k2$8$;jR@X4*+A7>l|({>_kI1>x*Fu+xtG"
    "O1WCQ%HJddr!Nan!THPWw>20pR|DnSOuTGWyE`wcSU7BNe8RqAwbPe6^>?<PJH0aCaN?vx!)I1h^>y8zeSGrd<5^kscQ%PhIy_=Y"
    "Wv!c+cfY#X^#RR^@q35QpIznYKggr9vS#?c38j~diY}LyUMeiSL?tO2H0GVcljtkHeWdSd%Y#x^`InaRw?>4~DaWVA)jBtCRd=qR"
    "Sav+6c|d7GY@ucMqUZ@_1BkBShEH>RJ&D6-l<PBi-p4(LDSMK`2H`&jhNkYNlHm_oad-J!<nnV3{te9TTxt`SffqEf{g;WOnKjFB"
    "9!G6&C>O&z$#(25mGH7Y{5LaBTyhhajpx$RgqLv1b#+_}UR}qi^B9(i|EBf=W+|`{5@dyC?`@|r*9H2r*|Xol>^sx5_qN#se#Lv@"
    "|CtNiCoF0{eE2`|0yA|>m)5n~eTyFiRWQd%iQp92rp~;4D3TW0s0NCc`^|+F{<(t&W&8PM4;qx~Up&IaW#~{Bml15s;Jm@~zsZ9J"
    "O&;tzY?!NCKmZ?`v+u|o!Rdcm2uqdg32x3VZf-8lZg?leL;d<WySNI%`*?cx>FwdsQ(l8iSEC^;V$K3Co=U8O0n-f@)%)v%?Cl59"
    "!X038CCWP{$ll){YCmqp(xn_Hzk&5lm)f&>!sT?&13Sr&G-by1>oZNc^;Mi|hLtWqdb?%AlFf$>mQN|oFWk`b<JDcY6ZdB|kDcl>"
    "a}mxTH_g%g^zMz94es1E`u*a}@5&Qn3*0=9@7{4%|JYH@=p%JmB@Si$sj5D6Uyy@rRZms_PbA0=R?lp%-F{SguKL5q+T`ZkuMSqr"
    "cWB?bWB9|gwxiYQ>vbMI(hR9jr^l-@kN5^B2~P02hYCOED%T~<#?#Zr2G#>h+_<%zzH~B$6{x^U+!Vkc6l({u3m_lM_E*McV?n`M"
    "PeTL92=$hKLJZJR_MNAS`#1dZLr;+zOq+~c`k-jmt%8PAk&^Dr$eQ@LO2<s66HV!L`ox5FOgEVMdtI+xpDL=})CI+_iwPV!E^sPy"
    "ZuJtaA(deYPyQ$Gn@i-eKrm9a^LtAr^1Y=>m3FDT9Xx-|Ke2#^k7|QGt;CT>zkE=(pHQ|J;{NDcwCv|IS_Wl-J<tYU)ERsc*lTR?"
    ")eeYqOToy9QHTbxNnhof)h@bPQSoD8MP_VP#);yR6B)U&Su^icrlrlCnVvSwtiGhIwsz{&#dyw)rkI$f8HI=J?Y5_s?T(7tU6#7d"
    "&i*j5ORJfclT}$MxmZ|VUszgQO(`BlYRD?VK_bGlVd?6iWd_h{0kjJ73<FAgtn@9jgI$3-LB!(l4ch-Z>CBF-V|n?<GqYoZWAAOv"
    "+C3>gI4<YL<cP@3tf+__lj+H+<x|s=r(uuO+JJz?X>p6Jt!9QaY#Kg)QphYT>qU6~$oS|nqhn(^zp#{)u<!{J_<g&-$STGZtPua#"
    "Su73Oc0HUGvil!MBCEEPmTnvF<?7W?Fl7Z)!*+SQx_bM#x_TLo^z<4&+}m@+&CHyfOy9W9oyPS~$;wLUKfY7vSZr$R=3;N_=EmK0"
    "a(8!v0vwaCE&-15Qcw%N=ufPPtU!JdvL+_DiO-!)AhK$cp6`^h_AEk;o}=MIg1ux6uTkJA1baW<6!gG{mLl0Rc3;~wc3<lawx|5r"
    "LT)(o4z#Ts=-L+_mdalxZ+j)%ka@SQuA6gLEggR?pP@xrk!6-m8{0dtN!)U3oboeM1}&L9#8Z3?{N?C~QxAB3<`Q{*wn5IS`%ChW"
    "^=rLuJBd?hIOD_bDA_qIx}E>EqIV1T_D<$^lOzg-=N8l5B!>yMOy!FuUuwQxXjl7Gej|z9tYQJUk(54#))5xVz6q^EpP1W>t~|$)"
    "J9y@{_$cE`3n^SGdA5YY!TK$N`E{bPilwpqJsT%aBA=Qp*X3VtHv>P-8j#?_acM{Aj~=(=P~7ZCGbG5hdSv7w?%D8~ex!@joYRR;"
    "o?-PDa&phtht<4aZpR&Tba!WxeBHR0xT})~j93aI+6wzXmINB5?<x!0^b8H#bc+udtmLs9qln#{on%`l(td9m4-eg(H@)De%IX^h"
    "x#y<_FLdr0>wA0XasSm_{H8~Rlnf+YrYA03EvQ-TQdJ(GUBd0S9Jju;y5e4C{jX)7j)@z6Y7?gQ9VCt%(-5D$KPRE9iR0)NWey;q"
    "I;KtEvw##z#TV>9)oFp3BJLMV5Rc}r$U}Zu2k6OcgPvAc_60~S(c#yjid%{&vLkpuPwj_%d)>i^(Rb9x6BXX&tkxzi=84=LeV)Y{"
    "w!TENb4PMsXvqJC2id1}w6FYqeHu*RHBH;L9ogtHP@`A>aq&-|GTY~7?`+mts-6^=Jr~K&?byEogB7mh>8c|(JYDoW&k@>t@+Twz"
    "#BC;{QvUg_q2dESOX}~w7!%L`>EO^gLrwb>4$e=ycdv=dWEVE6k`dK((xTIHJ+qY5sJY@`c*46%tU|$m8Xv}k2Icr)kKMA%_m|YB"
    "l7JtcK82B0hlLAkqt87A@doF!`Elj^WM06S#$Sy2#VGs;DrjXm+fd2=4h3_O$I|&LJSyDcIW-+{T{}2r&d_eQ1w$x%$WY1~RhG!u"
    "A+vML<Tg9UOqLjv=W;t&Pjv<&b{H93(?3$hP$kh*=!~_aQCm=p;};JlFD1KedK3koeLmsB^1M@J?HhIH=T*#KS{)fp_F0kZ+qhig"
    "9^Bs#s_vAA?Wrs-+g&&N5dGRJ0zBeou+Ad9j(S8Gc>=eZ6|&X*o|s}}R~KbCt@51+AH!qQ`iYEzq|DW(Jgo9`>XcVIlFvr;AGjkS"
    "xqj@BSy3VJ&NyC|>9CEP+{p@)f_t?K-_*Fe&vCMk-TeQs_8xFi9bMz_ow@h!VyCaDl%*|7?^Sv)(u?#aB283mfL*YoA_|IFW7our"
    "LNt*)iRs0d#Fk>3i6!MpSJ~PB%-p-nf+laC@AsK3u;-pTb7tnu%xQC`GG|Ms6*1y7%kZxI8n<CcYmJ}XTHm&Ccv$(nt-L0>`$l%p"
    "#)|Xvho2s`thjD&bA4I{G_!%R`_LD<@~h{nPR@vJt(uy(y0UB~wa(_^ee^JEM0O7YT94FgV73pg=Ep^@;0v^0W)SDJWYeZ?u`AQK"
    "PCni*CTL2Gw+|?_0Gn4F(=lFCU%Ah-EZW^AWpdz@3AjJ!;NBy*fJ(sL(F{GS{JSKEe~wY${?&mS@$VC01)Y~`SYk~9s;^NTyo7nn"
    "Qiwhqys2q38s#%s__kK!gk#6f?y`=uHlF00mC5<FJb6Mkwl;~hJeT7M6OSC$I=rHIHs)ZwmvPCMpN13ru@L1Z_XJq|lj}*j<hOg2"
    "<#7FL%4Oh+4BYQP&x4d|_P_mp@NE*q;RQS3Mam<`D33rU5Os5VXw2|vniXMCX?tGlQBHu@uP7(O;S<_B(0LG3!&&qXhy7k;9dgBU"
    ">09-?A|(p(UH03PJ<9VChQ6YF1vHHVyE@QgAen>tOAkD8CU27>F5(eXzm0VX;ca(4DZE(Kh1O#EbPrnjg)VSde)MP=<dF=RkH@XB"
    "#5AwO^-92zZwN00Ff-XoUa&R*1z;<czUA<B?#m}Fq1<eYuP>bahqm-4Tap1`1zLnDC_?G%FVyDes-^9EYr@zxnJ%8K^A?rAymI<>"
    "&tZq_-e2X@zS*@Xd~3{#ou2I_%U>?<@n2k8(qL`XSTt>kzo7X>hc9^Y*~YhKSfxhRqy%qiDF_S`_22AB@I%;CqW`jtIf~`<Fip-("
    "5V?a=q)H~2Ss9DltU{u7+-pFj6=X;?jp`Eu!U-GkC>VY-uext>ax|!h+x)98FG-3rGLQ8<{>sh8KONilenn-pZ_K2Wyq?K5u`$&F"
    "SUPVGT(xmlS8~y^4<_2UhQkky%lG9Pwx(4X7w<1J(sQ?Uwr=T&-&K*YIJR(wjZ<7gvAOH^T4RrbfPexI<J5+R{+O`BfUJq(aT23^"
    "nu`hdH`Ov;5H+4SDpyiC)p%YI^3W_{p2EhOP5J<Ii>8b!V9#WVk&G1*eJbe_Z?Ui#jD|*rW~_QqQ0E44Vu_F>u0i1!ZoRPoV}+X{"
    "vV2D5&BI;`O2$pHYKoj&M!rw-npB-Ky^hOza+u4y{l#-9k}8v@xO-<NWzSAHcF;(!-)Zbs9^;#toINi&AUAocZ)w>E!jZn*EpSWi"
    ")3*Y^q;EGu5(eD@whZV$#N9$s15cIBeY*ypGOL)^*w46lF%rrX7=cxAo3et<=syZp0x5tmqvlrBg!y+RF5)vT8)Fi?qKyr~<?-&j"
    "3brd}5PUYc{}Q<N(}NS}NE15T($T@t^EzL#=IjB%yKW;D*hfa0iXZe1yj0M*Xi;N9K|vvSxu6mMBY#fL+44<g<u|RlOU|aGoLidH"
    "`fX+9x0{7;^d#F?tc#{}%6X*UiB>cC8@N%BpI=b0sIhSo3KsrsXl$Ik^ju2H*(JHHq>e2);<wGDj#k_^Rm^rMXU~zo83wIz=Ri3^"
    "0Jfl;K*63vv(aqOWB^uT%xsJ~M!@tYF+oNk8$g6wfCAmz4q8A9YA`^JWUPq0^A5H6Va^eq%vJ+B2#ECCS3;u<rmj}>NEl^LWa8P6"
    "mHzPcB~^t9{ZAz7v%QGg&8QXc=~Bq*?`{Maqr2Lr9X;B^&*(tk4=$0r+R@%lc%4#4GA@Ca#JD3f5W)au9_F7dk~%7tS}BCt?Ja1I"
    "%D<XGd_-}$bnA{nKkilsZ?2eRRZ*56AE867o7@Mi1FsS_3j=o`$AU7LfA@X#8wxsl<ren=a7I_jM=jMjYe_ZE$~?HANHrwtPkbf;"
    "|Dhg?6bOMM{A8%TCPi&ggO$Vvg9YTL-i5?A0cK#$oyytTZxh*0WAS;Tm!B%yaekw67cOZVe%+f#xQ7~r6XxTQN~OZYLk0h_2qk$N"
    "5>*8LJ~?Hp!6x|`Y$&`J!^26my$GMDN~iEwF<sNNO7C8WNDc|Cx5i^?ZNcjl`x^L#o?j=~9FqBCno_=3Sz+#DnG)3l={t0n@nm8K"
    "_8DWDT2E8&HiFAZT)_jOx2F?Jwi#ZK&xpIlj3tYC$--Nk7oDlMwXHw9X!Fhb`dh7y<lDkCjjgvA_C%~Inz}sGO)7QES~0b#DT4nq"
    "vZ*k8MV70Mj%(KPsYT6^aLoADN84);rKB9H-TtU`{N~5%FOQFpuR2>*uxg3LB=g0q3#!jHkFPviU9ftw`6P=as|u*aTJ-{!a$2yI"
    "Gfvdo2h?_LF&dN|YoF|6FxpKwCb_!{OExk+N7Jc!l}Gj(v~t5Ta(R;%E{q)3!b_@)ao;^gQwRq@p-&}{dxP|7C&`<^-&gl2EK*ru"
    "Zh@+oP#nmn{4#zBzYIxswM5N*2E7|vOu}Tqz(s#@h!z_~Y~4Lvx|QQ2Qb>Jgam)P3J_NUk{Nb*;F02sTC_KBL%EaJ~*39kgEdfbi"
    "p=@v+{IL+NkTCs)^FS$@tXxB8FbX4Y;ud@?o(a%H-{KN+%eY|7!b5XHuo<YLs;4IxtiOW-!1v%i<i`0SFYuP~H|2+-^)f@;Imp_S"
    "(JNsdlQj<4MY3#oNZWB;H^eLqV?n!kdb@1U>1~>Cfs_SLP#?ezk+uxp0K+qogw&xar&9HZo&zHI`*2lics=k{o})2_ud?-AERCqZ"
    "+Yerp*?Q$BSlj;|>&7-CmGV{4uo=`-y%n%axkzEZ0zAbvAnqXzzNG&W+jj5nX^^!NWcH_a5G^JL(_b#0GcuCPjA=e9Pj|e5lax{P"
    "BgO_<35tvnIc+RsjnOFx%+2AaPyS4>ny3elAL91!lGMGq<kg#(!>R&H)?h&c9p+%_qVUM2&Rt!@QmY&y7Oh#-z4kxl*Pl--bK1PB"
    "d(j$3i1%fG;=1U0L|V3?5k1E&5Q23oOoN9&jjfgg4m3ls71gj{BdV4d>%%SmD~8)Bbao$L_w9nxt1rBAxo3V#&J6f{P<@_`&O*0r"
    "n~shVWx)$|bn@zh-oN|FiKXQvx^)Ryz`n%FN%jpOoO^kxM_JFxQ6`Y?!_W8Paan=q;~1*X4xWVBJ?FY?B5lUvxtEpC9Vco8o^msb"
    "sXmP*rcV6cBvD(@ibk@f>WX+QT5piD&24)t#!2Qr3K&PZM$8Joa>Z<xV^%&^mCtoe{VW%2F3Q4Gr(tZnbd=YUD!97^nClwOEPj$E"
    "sN!Buh?r~1ShAndj3dK{ltW^K*<sKDY}x?YQ0<0KfGLonui<rgQ>jo+gx8h7z|oNA=EAxx9D!Ml`pd{%6!K`m5xaXfZR%n7)lXI$"
    "!RNf|z2R5NX+mBI$wC@M`pnD~gEnaoTNqffz^wNq@4aV6`F?w^6LX)x)VrvncIoh*#q8;{i2m<5zj+}ssX0>$d*4<1!Z%kJH5Dk`"
    ";2TRS32hsB8SBI!(0Dzaltui3mX?7X57HeEe=p}O87wbA33R5rXD2FTf5hv7k(mEMefC9gw<+|jIxhs2POfe+?Kz}lzhY`z@&(RM"
    "*}A61EhUOIdvaw?aC9uPCp$LN#4cc$(%u1B?vVj3Fk+Rc9sM~2i~u8Mpg+Ng3cT6>RsmTsrUv~CbZgLm(a$w_Vfv{?Ee+xRdMYo5"
    "nAl?qky~Dn_&qm`NHOebDzNyiib+vRFlxDlt{^{%a(*to?HKFo5^p@};~6tN9=61KM72hs&OJq#4$CA$mMbG*<j%?!R=m5X9C%tu"
    "yzlg(K2+Ry6aVW2$zbD4ckc8T&z}$ci*7-qx6wzyp&Tyjz)Iph^66;nfUHtUJ{@h~t8VmBTU#6QB<JW}r1bF``YKiVys?^Y>S6go"
    "@US#cDGW(Sj|^Y~cXSx@aH$Hhf8lk>j9B4p=#H&z1*M@jqgg8}(Fp1-npuFWLHjE+ojJdK1)DBpmA%!r=;TZf)8rk0o->g7&7E4%"
    "X+33W?6M7=No$`kh{)LV#r$>OtS&wL;mojE_dYsQ#NN#4Dw&-Y({#Ro<iLrAo8eaK1^G+V=a-`+cxTzmOd#``$JJ^ZW{r)6L*8_Q"
    ")S`=!b?4C6vbh&FU7gi<bxGTu#hvK)!=Y`#wr*9Wk;}5{w@ldEI&bgg@9&l``?~ee-31L#UjF4Fdil8t<}C*1Y;Nw};)?LCuU@%;"
    "DacSgVmt9_Ii9hj{ess=$xtG&sADB2e-NwJ*WdNhRH^-%+@*(83VWM2znJa6;rCtxZq}T%WfNKoYU;OS?<{o=u0B&<dtv61>np>T"
    "-#a^<)h%jI3kYr5vK7}Gt9k^tvKEXnStGnj(Q1poCi=(9K)cSXqgOW%H_!A~vNCE#_WI6`z8qr|8SWOPo8%uHy`Xrysm+$T2}=@="
    "cDP^t5{?c?u{ZTkP0A)5k&pX$0`6l8_~TO{bJ<Sz7WXloGe&Z$0`CWMZ!9ny$jEVhDSJ!#V@pBh^I%jPDgdhO1@m7)ciN!K-e3JM"
    ">_vNl#Q*KRh~^T6>)<24_wVK&c*!r`@aQsA>)M$48;&ONll)zk@3IyRAu*fxAr5?6ouT33hiV>%MMWe&Za&^auhE%@=b+pG(?`<0"
    "VcDO2@LZ!GD+7{<+&~UwNk4-T;YbP0k~bv-o#c(lZ{Ll$^CW3w68bBt66i#rzrc>QplBV~Lt+b1;X1T?Eh+;$P#LraMYz6PytjDb"
    "RYXraief<29b~1Twv^ljpSExRY{7z0J32mF&=bC9dfDpmh}GmL)RT4nwR!VjU9z2zHf?%zMpk*Qy82wDtm53vndiu8(7NbqgT&P)"
    "pV7dnRRM{9)K=zcd<iHoAHcq%!JbF*(NQnr11ZBLGB%78iBi^BiAYTSVE>UO{?Zm`!t0-EXHngaZL8m!9P--Ct*;g;-MPr7qMEI4"
    "F|NH^n%@hW{6=&8%{uPxjLn8{wAZXB4Z$m>m#qvAZkj%AWsuMhb*0nlK*OyK^<{^OgB%yTWXvupp0oK83^}%ZT+E^bG+S2LU0vO+"
    "?jFFnVaa+6<4fa3WKW+p10J!1@|@QD`f4XPP3n494|g-~QN4}8d%07L$)IQvb;ghXW3($z1ZBEx&6^!F|L?{;CS=6Y;?<`oG(G>U"
    "q1TL=N<-Hx%y(KNe?l|D-<J_TC9!zk<S$S;70)N$(+1w`LF=F%f8lX7cXjn4nk#D$#(I<376-82>_MC0aGFBu(7Ho!F=D=^UEC&Z"
    "tX;k69C*NOdQ!{2P`v8^J@<is{KOimv80|h;HRB8Krw67{{T+)T}ICI|Av{&l+*`@rxDuIRKN3Q_)aXXk5t`+&BV&g+!d|NhO~7_"
    "cwK*!KS7^7WOOLz$9V0R!g5x~`k#(5S_uYzatl8pmg=z>Qwom3PpG`n06W1?VidGCW&BBzGCaCl;8|9ee~mGvCnN_SFA-0dr~~o`"
    "j^4n^5fY2C=mpD;9IbAQNZfm5{jyynN2C1?Q^!~3WWZOfY%Dz*rq?X=Z1(gRHErd(HRy_KmP5nD@f#wX^9WBhz%#4@*D9R-7!<kb"
    "EikWW*=*?P+I_xz*Y2MEQ*)<Iotl%A#Tg`bUb)hlyyME12gy10^*PB?8yXlIQMZuu;Ce8hS`(kUfp!`ZBkcquqy{0Yh=ljB6|#zW"
    "c@l1&nHSSAEpHm;)#+KW4bzINdR$yVW<V@q)-neNbizAS!?zRL-i>{*k?^c_`#Ui|9h2qk_J-XSGtX6|claoiOfU-zT#Bh8+zSoW"
    "S-j~Pe}Q`+s<{^ymCy)hRLGfAxlB94d0>lpI>On!_+oSE4)5Nh!@PHvt+`m-J9*i({CaDfg@vU{CkqkIApy!i`CIeDqQwa3^kC)V"
    ";M8ieZiM5G3lXyxV&P1^eaqR9-pt*f&YJb<ZlDKs7Jjs<`J;NmQBBAlZk1Hhy~|KvpJ*TudV1*Vlf?!?;FHuj+ji#JWs#A~&d#)*"
    "-I)XvFQRsIE3-b}6JP=&j~xS%z~qyF`b=~SQNNi2m*_2)=m8-SS@cN^BqV{B`ubpH;!f=ncP8Qz!3<zaN<`nG-ebp5FZzy@2yDR&"
    "!dn%p2b??q5buGmLRKmgJt<~L5R&-}q#2Q^!&rrd%L&5Cxd;75SMMuGTotA3vthx7-|FjbZtu7;XXe!d)A1s`qO80rSQ@mLMG0YB"
    "KB+Swzs<zqU9{ne{{?jO_`09kjW>M0tfOE@j`6hP<qaP$3$rXqATsd`)dPM7=68~b%Zl-&5ueZ8F9$f^hWI%C51bj%&AIta(NRr#"
    "d8?w=C8i`zNlZ>kWLv3c<mZ8h%`y04@)V4a$i*e3u1-l=otltLe(g$#sHu)jh^nc9)Q|Gyw<#$Eo+A9(GbOU7CUQztbu}5Q&G<(r"
    "7(w(7?`K8aHfhDzw!tc}kc}B?DQxre@$vWf@$rK<okK#Loq~e!>J*N5-%L&KgfNLr-v8D=vcZ^&XW{dMzJ-&{X^tAwIqX5D?+p0*"
    "$N1rtI&15?1fl<?%(b?vOVCCHZzbW5{@48(>g5$G_NnmaK)*(5^)O@(sUAvLJRj+4NNO@7360&wgup|UclAXQLJlE$Uk|9ib4zby"
    "&szh^d-&||je584^!3%vpEPMc^i;mhpZxGSlDu+=3V+~3__gv}T61jNs&r}<W}?}b*yBPLV=GPUDV)`T&VYmtkN_^C^`Nc;WTC@E"
    "BPn74`#blm7)7BK<4Sep-_h1XXfarR2!!-sVlz8XG1%1scA`>cNP9cY4q?yT6|;kgS&F&4y-M$1{^X+u{)fi~65<Id!20vg>eW%("
    "lV_#(H}R^|`&Jcqc<CJN^=d0@>YLs>d1+}bF{x%xTQ*tn*M$XEKemOOUm*3;ovTg>f(C&}H6+O`6Q}x(osV@tQ>w#SVbxFVPm)?u"
    "vo7H`DINta28ZUoKpr3Dl;BcRp0yVA!0O&PFJFzB9qeuUiYD%KM`1%*h;wRDc=`N-@>%;b-Z`1wzB0glDOyNvmVtq!_HeYAB{q!_"
    "w07;d6cUtAd|tGv!Wjk{Ztmp;)75png2{*poD}a;SCzE}^nmJ~y8m2{sSWV5X1^7KSWtW6{L(PTw9<&`Ii=;Z4rIM?Hm9@6&!dsl"
    "zJ@b^)>v@hg#73%Nso?y0AsV6pwn!ogjtO`!4LEY#<oTu!cyiBjBB7BB`+U{mk-EEt#Eb$U(#QH94h=cIwq<u<EZ8jvRBUFT;Yon"
    "L&g@`>kvz@JqV+cP5@^NR}q^ebR0?Gjv$E2H$|K)Sb*_|3EUur+ZW}e&Tw+$To;Nl{M7rC$Qgs_#GOPeFJ${CF0jN4uFf-3b0y4*"
    "<aMDj;cwH3R2PgHEntEH>Z1wSt`cUcSSZP=VvW890ZjLha{)p-yQgEs=+O1a6{Jkj4n%Bw2DlRqJdx2dAYp3ICQz_Mu*Sd+Jkq)t"
    "Svn*t4t9Wvt_AgGJ!iRzOQsrnaKXoQ(xa3N=hqlIWtiwcg4c-L4qZfx@Oj!hK`IruT|8fpwLp?Yfeixw=fTmJlwWQ59nRg3MssbC"
    "6X84>_kc@zkIE@7f>q=b0!>9yLYb!QO4T3e2<C|#yr10_PcM+0!~fO!1>Q=X9!os>Br~!Sjx4cOM(%VK%lUW57)qYo0F2sBERFEe"
    "8Mb*i8&<WtE2t>xU!7$506otpEm_(SGNC%k%O*^wJFd{!BPIeYQNhW6u>qKu7joyILX!M+47qk(`ohMXoJR5~32}E1As>EOMtyxo"
    "R$X0|LsW#5b5s<ONq2L>aHeE7jaH*44Be&DzbO$|v|jr3w`q|PB_$D&)6zVwtXy5KtUUM^&!4{$o0k_Gos$zyK(=mfjF4eNM~~)8"
    "r+K`fFPBb7ot$jAh<VBWAF^c)N|!}7Tb8w|tUPzM<lMsL7m9o4*32ojt1Nrt(zlm3UMcJ4lInbCEdb_r5xz#Y8=5jUX6A0s3!7i+"
    "Z|CPEb821Da;9uwcKlSEEb+_%dy#UZuPE;(Ga5MMFJFPbYAF<j5o$HqWgt)W2OfhGniU{Ph|vb>tzALIHn~QgGjLPqxnj0`x?uT-"
    "^;p}6?{ZNqi>kM|#klpnP~K{&{KacFm$d%3E{9#et_6)Zu}*!kgzD7&9><rNL@%E5G}RJNo<pGG8VDs&K{eqVq{l79a*7WVPrPCr"
    "4a5{ru8=KQLE<un7+*3Mv^(4k3K746rqA^hMn;J7Fy`XXAD<QWwomPu-kG>*SJ3uVtygOcGr}Ul@GrgvlAf-uU0ZxR)^Gi=rYI{s"
    "8o4^8SSO@~bgpqsvq_Bi+p+BV%MPUn7s84LkNWJuv?x2fvfYh&8|+-ymK=QJ^Q(3H7iET}hbbnO?Oar_&dy~G2pnZH+GtvMP)5we"
    "k>kb~Opgf5j3Ak<&}U#Fx0pl(t3GGv;9jU0NjPc>$s;Ffkw(A@$UQk*<$?de?EZ)R$@0e+_^~7|+aGqogCyn%Mv8H1v8bE<Mbxo{"
    "_t;;QdtZc^%JJNW8IN1}Ac7T&r^)5PSeKReUWGDcB*uF3DM|SS7=K*mK~cvRu;4+o?;yxW{;W~9G6J?O!!*o8-JBWKvcnz7_+?`)"
    "TS;QMFiqxSESH6-W#`ioZKAiMoMtA_`9jh$;|*Q=G>Vgu2Gkl1j51+9Hb__Z)QuS<0`}&%UdWpMX4|}zb$)@{fiAk1v@B-n2H$zv"
    "MZ3)T(_O1?HiieS|8&9HJ55FVu9Ri&0CqpO^p`9<lY4P<=8l3odaf@6Zh*)6^SJL4#3=Xem@ZdLmjuQb5;|wAer8|f+5~Isv*@Jj"
    "Xdnby3yKu}V5r;qN}<$gQ}(h0NrmT|HoROE-1-~(b#qZo{hYewCR47htKdMnTV(aA>9uDo8sBe7YkqL1OljG+V@>(AmgLFQ&igw&"
    "&YClZ!o74xRu<YJctnX}2i0j{JOceR)*>%p>Ef<c8xDLEl^PTj7ZvW7pwF7G_)PAwede5<M>czZa1Sx*=_vt$aSkMF2#Gj07TWuW"
    "@SMJC1*<EZt(92;_fxxJ;jTpzM`3-Fq)YTko{>T8n@r0h?`kwuS{4KI)YI|bErq2i1}52iE9SSST2P7FgGkhF)3;o_m{*yV>+0J3"
    "f3A~eZUrvMD-xpTHU(z2C>P}i>u^}!Zaof{w`7zp%Zf}~(^>J%g>=9lO6&knxkK3jS14(QfgC<TS9G-8pgITl4ikK!oAOH53<E)M"
    "=4TrB=jUC3rQXj)m77-~rMB<WQtkU3s8I0?k0%GVpjyD<RgHK%ZS6)w@Z26w+u2#a&}!;|fR2t4m23U17S<2=IU~`p+;PF;KvHj#"
    "bT#BOm7J|qzQ{H|*#QfcdpMK+D=^zc8PnbZ--XvU5)EOP>LJYJLzuCD>&JB0gDD!t$1Qwz*p(|i&+t@Y)rZ74{D#Y$h0C+}yYd7#"
    "6?IX;S@*Qdy?q;({MK9WmkxA#plqxZ_0rN?ddZw7^gfi-W0^Hw^e1iQ*WvlJ6%}%JPn}`c`-d~^cA|x+*Sn+S?+rZCJ<7L(!=ASA"
    "ke%%@<|DGcd6IdmtDR>9?@4rL(!NxKOcStb<>nSNueGQ4?dI2htzJ-6?YQuRm5V=I+_QD*(k+KKz|M}AO2Dj|J+r&&>f6Z|+|6e;"
    "hpv99wBX#bIcu9&uO=D)#-RP|=Xf<Ha*vRbNK=(Mazj^c1!jVI$~o*Dw50ZYbt~Fm@kWJb{0lj~S5b2SECH<@b5Yfpxi2k!{@2Cs"
    "9(enDe-B8a5<OlK_lVwlPtE$H-7u}CQLABv4T~05%`92mJELbo_no|w1$ni73upDs?O9$`yJS;6ly04#m|B>fkhdx2@V@8`c2--b"
    "R&7s;*;12OT9Q3Im&(<@!%o(MuEc|DR#&W*id0?g@U)ni;0WKiu7e9!?28C#dtpV~nvAZb(8!qdSdcYmvWr82n|;~**)`rdCX+VS"
    "EOaeTcAOmO8stfM$sg_KhSPm5o9=7VRKH77`LlRm%f<ZFM)$P?;=Xp4N?Wy9KKYS<kv?fB)?;vtb)#}(F5?P2Nh{zc*oiUze`^K%"
    ">p!(Z$dAMZ@!!)s=46I+Zyhi&(^F5cELxP~9_rycX_D`v#vI?IDV~%3`0q#5G@06%20Ke?);PO_;N7r)KX(beBWc6CgNYzh%VYwr"
    "gUeISSaGboBQ-C^E5y&i(j_e~#xXo}lH83y{nb~dV`D08ZQX5+qGsCKxT{qCYq?vhDVRDbEb1RaWrK3Io%5k9l_9Z8uvRRYr3MDX"
    "q#-07Wj|l%u|B(Y)5com>9(9LY&%$o=7P0o9yB2bbCusglVs!r-bg0*IpFo&9nZsYVva7gC1HSLp%ifL{ZZhvtRltA`qoW7RUdV}"
    "cW-Yks_*D%f(FHFs(mXv4y<T+XW=I=EJIJ~(Nvnhgx>qMhsI$(t6U)ple6ew1@6a%>ekMgx4mcHdn=nS<X0A>jU62;!G(~VSlifn"
    "YZuPyt<CPpFFKut&d?c#_k_1;c735_uV>6Lz`otT3ml)FQd_ceVej-;*Y{l8Qh_dXbgTefGnxXDDi;=)9VzYETJxWo=$;_$!DD#t"
    "jD1F#Vv$mKOnDSognI=0$3^Yhy`j0IJnMy}ORK<`z%02-V7zbTjwRJe%ad9OpOYNw2DtSSSoSNSITUunW0<SQ3b7ggx_oy0vnl}0"
    "8oYXb#`$SwEfrEWsv|d82hMG0&F)uwd~@Aqt(Nyz283O_0eh9<MU@jXqFBQxSEwFAN}<|CrKl5SFd8_GM5`2imus1)@v$~iIDmac"
    "gFTPj`}2&_yO}Fg6U1;{m)k7d@=FqXT0Nr$MuCu9-m>KEsln|?iokE~Imq`v)uQFBbG}$BH-hSOm7-Vf3#~St(9r&UKJm(Ns&aNa"
    "^|Uf%%V)RuSJFHIqfiCAm%^pO6B5|W?(MH)+xn|IIuJ$@V$#TIUML|Ef<gozD8r*7ArX8-BTY58{+eiR{jJBVpyt+Jdb5^;2v4FJ"
    "?u2X`uW0gWklb_w_u`poZm6pV2ej_LyQ8_Gt{w<CdI=HkuV|vy>wzn!_Yukh*_eJY!W43^4<~ttQ3A<gtjRlE1~$`LC!(Z58HUS1"
    "AkE}C3?;xFd<axa6lKiM>fV6C{3n`t#$r{p>iRQot?35SXePd)aXa12J6gAeTWD_Q-oaJV`<?t~E}nau97{Vm1Jx6vGt>J}?KSsr"
    "?%;fA9{h>){OCQ+dB+_bB={;~Nxo0<g?qzxz;6gX!mR-B^WSOWKX<@4RgW}z_ANDe_IGfbfCq-VQ_tBwwLcicM^bt+XdZM6b!Kx6"
    "cP8|!))SqI;0rb^xPzTW@r8`07MhHvJGgS%UVF;H_tcz?;T*+JRz4Y&t-BJ`p)S%7%3lWAFe-r?Y9r&T>>o6~m7ommBIBs+Cz7mY"
    "94ndENQP_;SC0{*!?fk36FpjIh&aC|)tX~NxIEEf2_@ofd18DTo-N<geQXJ;0H3JN3id47-&miPOpl5vEscnpp6PCF>FR1}?fz>_"
    "ett|$c6N-VtBaM5n;YJD72G!}3IC%QS8hcuitY#;LGOPF(6&F`=e{AgTY=$p^}#<*V|{iEJ(FvsQ5ZeEyus<n<S6gJz{H59)1gW5"
    ";+(+1$x&IctFI;D_k2_~@K63V8eJy?3Rt;b`R;oDHP=U*U2$6)xixH<WDjFRxYYpDuJD!_%k)W;By#Hck$PLu7D?BcIcAs{Sv>!I"
    "S`9#(#s%k@0h>o)thZy`dhUW}YC*nPUI+&iRf#urM;C<MSun|m<Y~k;EQOCH-_y*!5@KZ%>u?uOZp);$3UzJ-Z*L=xq&$`B$CJto"
    "<%P!9_2skTY{ElA(kFPcBl-I(<{CfJCQ|O~nVO$(UJ%TghPf83iA(kZi9TZz#sUubmn4x<N@ss&Pe{WVg>Z^_AW5E}3`iB;>TF~("
    "YWtUyw0OeqE}RWeKua6@BiBB7Yq-A5C&thsz;H~Oj#WjFRhnz&Y!{ujpVtGs(Gy028Dqz9+H1FJu8EBOm2GKnzUIhDhs(y<j5C}x"
    "+Bd>XHpvd=kIY(?_8tImxX)bQ`gd(o<gIzG<z9rB_z^58U4ch+Ea`u`2YLy;FZZ;u5RCvo4Ko;)F?~+v42ZU(?}0He_IB`F8qSxE"
    "F&hoOLLEyhl0L}+^CtStoIyMdgi|<Pw2%(r6>ZmwHs5@q_BpawwHc^?soDhznGy!DJU^A0KxAAo$A~&)mK+x{vLa`Mv<<u^l_yH#"
    "wudD+S9_#4`lYA)9SWG59q>q96$i_Aq<i^ow6V%aa85`n-7rm|C|ZybTimbCFhsKjor1UExAev(LlXV(Z6x8y5DlbK5QzXz5piL;"
    "iB65^=H+qjp&>C|X&W;l>H^%o(<eqv1IO)3CK^vL&^a=`y!_C3OVg0~A?X`4tR0%i8|N@kRlopPD2c?aBN{A8=;$qz(in%K9AiMQ"
    "*&ID)LbQ91k7uHtt;e#_V@DYKIQ!=Kh2%^e?`<*r2>-b>#3{wo%~|Fz(Xn>+O$i9|)*pkesBh%5#46kgsf1CmqgB1k8&JZWq-#xy"
    "@_W{v_aJa)HTnauL02h!g7OGB#1~Qgvyam8o_7RLd?e*Vxq6C!5d~oU4;e;%8yLnPxDAXidc21(6yAxD?1b-Q9VUSdMzv7Fazfn<"
    "$7b?YcpVk)XNhI{I5!GsBs<xUp)J89aM%pLQNy_<8h9LB4SO&=N14E>*lD;NVb@N8S5?u(0wchM`;Isc8tKZZiGVsc$PFppf+1S$"
    "Xfw!tiM~LQk03Mahv|+p(68$*qiZJ)fn=1jd;ZwTg-+wQkBL4rFYw$)w_(X~*+CVv2kmuqIppeI{q5-k!2G(8Ww3papJm+Gx&`s2"
    "iE7GtE7EfC73Y9^>jm0dB@AR|v9Az+5uI}iZ%*IHkds>~JdHslSbF*ML;xNkCHk(pYQ@>t^FLg;YX$mj*Tu_Y&y5#)4!_SYq2=mw"
    "t8uxf=*iaKly_kkl+$c#3NL-(7#H#9IQ#$hhK>AS^xWT-cXxY&Vdv6cEb@8xr9<fJ*NFr|-@`MQlsB0jjmtYD(5X}o(}S;(h&nl0"
    "o5ee$G)K?WhZe~KD{e)D{uDHLDRt=cZ-o_FfW_$12RD#%j)U!PQ@e!j-G|P{1Wz~?FrhZDBA(|D>GJXEsez^=j_Df*teICh&&Fqs"
    "eC#2lY~2N<T@_zc1n0hzQ+2wc`qZ@f-^WH=%FLQwIW9WL=xXw;#?-hDXQ#0CxT=@tf~1(_Xo0&i{j~q%_`Pf%Zr3@wqY`)rYb$1)"
    "_=hIZ`?c}n$O(HB<bWk`x3DI6^qhJ|GmHXl&Va1rvrm=+)QUEEuIiplTFiC)jK1FsOo7R4rSjP=37rC5fV|{r<?U;hGSXmf4vL)J"
    "m{ljXqJtkrMn}4ZGsdkrFSLT*I$Xr)QJqv+%k|atV%^CS$SA2G&R~+k(d*yLJ5>zOX4Im*$R7GHx+f6SZ4qS7IrjGfw(v;J?Q7kj"
    "7exV5vA}0S4P@rF(VBZizDVFUvG-|wj?~uD%92xe9qvUTyM?}Hxzt>JDELD;`w^CMy(j3+mWDUx)O?!Z^x;nnKYyWYYfq?W?fDtI"
    "x<hwX<!#8cE88~3${y@F0ZV$8F54FDWOb;(ukqEjtzcAM?CQj6Cn_4-a_5x9PqQ68nx%b&DdLY3N?{~-22=VXGq7HbW)$#&s!C}r"
    "tXD#x@)7JQ3ct|b10_79vUnqkf#bPvp)Jo-+3|sjQT~A8uVDCm0_Q44cqxV7$MD@0UM0fUQ}{y+zfIxQBK!?CoQ<LI8UfCDQ8=mh"
    "3AYW`J6yy!Q|=P#WkU&^tJT!IOQ@Hvpzv8Dd^v@a@()t@Y!UvF8jkgB0-qz+>!2huE4foShUq5jwgRhfhA>aLzq?x;d&zqK9_dkT"
    "5BCdRwOz#?jpP+v4~ECW4i@hutd5!+C37&ZOkhI9ID4w6k`Qvjg~I$YHs%Zlo$hs~0bGV=P^L+Dz-I1xp)Xbch)pB9aR9AGE6q(h"
    "b&bGs039b}I{M}Mq@;L9&zxf~oisbcCnecreDvHfMWSuD-ITfUY+e7x#@@!jcb-J7ob2aN>Nt0i6F4pzCbKXw&^PmS4b1YLFwe~0"
    "R8LP&Zf@Zc8e@w0M9j}fmutqf8)M3K$x^3vyq2DsbLX1TFG$&YzlP5E1AS-C9jQaFq8m*=sweZlv#;LbRKn`Af-8XUVhMtrh0+*t"
    "M0=Uwv><+S+<Y4<ZxK@`$pBO8bFQo6VA0l{{tIX3n)~<~uu|?gFB#=p4o}o%1ZMadS8uis3j_B5`J(Dl!>ZG^uC_7H?+C9f56#`1"
    "Qv25aO5N$}5*9_dc*lt2BxRH7jEI2Qc${Lyal*SUyNMZ1r8Sys)KC*;tafP<YSI-IE8m>`!O`d6X$0?uP4mbtFRrdBf!|oIslIfs"
    "sN?Lhm342T@12T@9JAKN`(-52mSbrG-ewGmOk<<VE4-{pbiaijO?G1jc{gt{^Q56MYp-15e;4SR*p}L&EsmLslL|KEI-#RknZwHq"
    "@W7NFQ(kD;?eK2rNPXZHyLC}~{+>5V#vMMBGSe|8kd7Ii*-%N>pl7b&Rs*LBhTgu)4PL!l?ku-;+t)U~>WwuXbNqZ0r!LuO>vwqV"
    "v<`F|Ne8djQL}<9d^Rpw`Ps?|iVnNeOP%ev&YAgI1L^Pn8I&G8FTgwfn?%V7GJYHbzTs~PI+uZ`jS;{fKX4RffTP^I1<x0tCj5iU"
    "ta0or7*1|hhMzJl*otMYkDONF5_onw%;uM4jmC9Ar@;!60ymAQ4_?|?siagoRcP#HhQ@G&>sw87GdC0GVO|cE5*?p5`^b6uQBnEh"
    "N1N#wnT3qdb+%NvrgP>I>1=e`M32#_2CK*VS?MSo_>_#WqMTTtFvx}jHr>Q`tgVxmg}WW5$zQnwe5=YE+$w*eRVYc*Dm+dh++6Sg"
    "Q_l)`A-L6Z@gv+`L-sZdlr)m|s+7P5uSz!<Csi3P-GFTeAMso9d?fxX!juC7xVn|vO$6^4nHiR;MwRZc)-<hA-7ZJK!j{nq!(45("
    "+G8}(7;=*al7eqkhH4tg=tv3qfRVAEzz{y3YLnEvsFtY)!W2C{Fyn~}g#u(jseGd4*pZSPgXkoaV52cponyjBCl5DOgct*U+{8>j"
    "4;y*-1pVN!sns$|fBW({SFcf%Y;3&p@=S4`n6MwgFsTJ&3qOSj_sB<Bo+Wp)UuRFi1gRbFt4~xPf`gbhJ{@_T;(rLkBzTtNzSCje"
    "Cve!0;bYn7V5rm>!*4MbU>Sjf_i)cnVsC@hyx%{^#!Q+X9X*|VlDzHgyu9q}yt%c}<>eGezx((QY4cYu7;fQR>3vyb5mN{!rRh;3"
    "nQ%(_YlF~Wz1Rt9*_N{83^RQ%FTI%YaZ@a0>6zS%&VKr#<_W$Ij#kckq2ohc933#-Hf$F-$**FhSns%`BI}qvdkp+na+GQ!NR>&r"
    "M0Fq7kvs3%5b%vOjz0M>`T;+=#c-e-KhafQ2c4=uTFT)^D=;J&Eo8Q<zJXG9B*Q$m!ab46{s_nN4+S1GAW<DOyO^;?clEYa4D0|N"
    "wgpD!218kFxE^IOKI89L%*L6r7+``~1l{<NG=s9R%?YV*yrJ9hhPt}?5oN=JV`74a^CN3_?W&E*FNh{ixB2|btbx>A$b#-I^Omtt"
    "Z%0bwqU7!T%fQDDAv^SjfY-qqNdBUDQiW7u;LaK(FKSHLF@wKMumBk^<}?@wli>xbqhawDEdSuWt6<y*@4c^5footKI~zZf!iPXk"
    "Wju2D^c?R?qT}RNp1LHkTVD^HJ04NIt0L}ekO;ZAd><&kKxgpVj~IrH$GB4XBWPE@&A!X~(3pdPOhzPnTP#aV%TDJLdxhnKJJ%?x"
    "1B|4&{4SZo*kR$!#59ZH65ifA(sIdLb4TcJLw_v3Bh>2?m={=|9#IwGkYt6&_6LUHvT$8e_%k_2D%8$>g&{6vZxE-cf}Hfzs$Ayg"
    "6$G`2pp#m{z7|$*W!dO#>1jJ+1V@N5pJX~NJSI8}fIS=^80P9}JWO(2;@$|q^bQX4;YZCm-Z@oGSK_Rw;6jkKcBypk#%W;{eh!(I"
    "V?sj~e6U22r?{^%O%nJEAT-XvJygJ(kvz>{sAYjLolFxTN<?ZbL4o%2C3D|iZt6BcN9Jt2XxFYiMh8xX?q3|&6lC1qa#h8^m-JT7"
    "t=gUpxffWNmY6pApwIld-m$@kdfjGQ_h1bg;KhzJ!*xpGZ_LYdcOq0=<5GnaU~<Ctfh^vsNiG)Fax|;vekT^1egCd$aM|Xf!p&vD"
    "X77C$lrz~{mn8hwwF%7rxi9$n?yjPuuI}f9`+jB*CM{Z5Z&laQQfF1aZV|or?ME_3xE?9|gK45;RETSi;!TL|LdM8btv=vZ>tpeV"
    "st^(hI99MbA?a97(XsULqxDS2zi2RKxK3Ci=W1$vRyM&@X3&n_*?t<GKhy#A+m-@u^{A1!ozA#6V_dcr{zdPE1xzxAOvAlT{6NFS"
    "Lkco4^|1#Q@^<aVW4at?lxLWX%_y&M?210IZ6eSGUxS9Z>B(QBKhbxqR|69;?91fzxu^-5qMu2W4=(it9n;6rv=-G3T#GLCH@c65"
    "!s!aEHi~B<Ab)(~wiD4^juqt@V@)#3XE=7n9B=1!(a*TNCQ=U=22573M&F@7Nj;zed`)ACZs1yUaV`DPG+!d_IX~W0yvdo48CiJs"
    "WoE3*%8AA7u5k16)(D&6lirsdGM1#S-4o40mY1-{A;&^sR_5qdG?uf=j17*H=fmku$0Ig1#&1FQUXM8Y>czN(i@n=yhK)WkW?25N"
    "!t_~_V*GKxdf@iz;hLp*Z@NysJ}s*Mvc<fcCO%RI6xzFrc8*>6X|wWl^YA2ZpD9y(d=kOML~ozOL?53iyxZi*{gb&k^36Lbp}#@="
    "gWimU!r@)`s>Yf;eTnj$<?vPiCocw&$ToBV<S}oPJOw24ts#|-yk6YrH`OuGWwOPwty8uvun7$%iA$JcU>3IkYtbYw*uX%}8`$9g"
    "p=sS*FdKb58-0jAoP$1QkAot#`!?Eh^Cl>~O)WJHwOv_|RdA3V<1R$TidK%%kPE(tR-q=1veI`yeCzTQ<1x?c8{{6it*wygSf?lW"
    "bjCYOITX11xwHvFEz%WOV;~VF)b2n6#PGVsSv^%JQRw*xhx8;xMPtX#+U%T)ly?seuK3VTK+3~J!}|rL-Rb#-soHgyuAG?92znp*"
    "7Pm{6Vce}e2it2l?%!J)HFos#dWNCfy6dKfw8c3j?TB1(u~O6*ufP&|6Edb$O{m05T?lYKq&xCuBiYQRiC!lQ3k#Q2Q&RrZofMN8"
    "+dX@pO9s&shz^N&VoPC#9xA<i3Oa)r45rJl+Uz`7bXQ&TC<sJH61G*&Xw9C8UUhTMcha#>i<}&9S&SkF%kHnA8KV!z7WOTjapu!H"
    "bOXHyd-O&{Z7G>j?HKMXScUklSbLFEz3pkL)HLZE;8tT{(Osj<45sP+H%C!ZVteJzPq?~y=-jYVBc~Sy$Cwrjwf!9558R7iU5@Ud"
    "U%G!qKf|8BlUTWloJ{NxxS!bw&H`&~?u_`I8^ea;@4`(4!CVHjo$sR(D^|0Er*avf5^cqp?=S!Y$pL6fEWB7Ec;Rs}jbKj$ze)nB"
    "tfqE^$b`Md*w`EQueXd>d}8S`KR(nOn0v|WW58q|$g?X)qZOmMFUN)ZXVh4f=<0a5nfvQN;8N0FthUJVI*fwLgsjqYz_N?J*RtR$"
    "1Pd-B<uc$*=5yh>bOrk{evd*Z#s>HeexF!fIMqY+J1pi7Q0;=;>ZG}!#=ygS2)AkkHjMy_l?4g-M7%4f)9@9Q$jkxZaz#~qe04Sv"
    "YTayQW4*Wo;!QeF+UykroIdBgr%8fCe06m^5q538F<IjTs+6oXH-%DV$9N2;YJjYPS@AS&#A~1?ZKp1H=_NcpIL(9^XEV`FLm?Hr"
    "r>F`1RbfRZkG(LJ6s9I=ZfXkcyuGPKYrbe@kB58FT+LVrHt5%glnjQcRtYv}0nTsLhI6OXoW^r}7lpg33NZY%2EKX_{ESxl4~UHw"
    "L~=Gm%KuV?j~`P01qz?R{xYO|Z8)((b6Qq>d&~*$|JIhzYTan`@9p~gwXZ(<H%5MBuXR0=+A=TMO=bi$0lgzw<|)TNq!xe7@ytHv"
    "D{VNJ&R!pYb3KgOB7dA8Ps&j}R7MLHc?yrA7Jh<1RTZQSXYIA&+$90tA0ptx`{<oNmJi_fhY0v;xCZ|t0UsoQkbV_o3lc)Rwch$j"
    "cx&)e^}Cqn^W1A>1es>2Qokiw;ki8WmSjDuq`wo`GQk=zK7aJA=Ukt_87P>4C_HCNgy*a^eg2C2x#Z(#KL3wcegd~ivW#-pYut+i"
    "wqXqaioZ+Yi^y8b-BfcT`=(?xg}ZXN@3~u=HTW>Oi5A0a*!viMTVwfL&zY+|zgqS#nn6Q8u!S4qEu35=JxD&|AG%KSL&qJ`8<UGS"
    "<T$v`zPJXRL(9-Qx}!G(?jp#Xw{G%(oU@(D&K4LaF9FSCbivrDEe&y{M?Rjl^?ZR`dygMC^*-L$T1%!>IfXk3^x@SulyN0~92<8x"
    "H^GvkCXren>54^jn+=vYfZAXwoOxg~vxeo@O$-S4D_$HHxwOPDa<WgBWl@3c%3TQwuN<A2F-Q`Dk8M+Zy;AMtEB!ONSs1x?O5ozE"
    "kdVryL5ZuPSkOJnV*CX2QG;x?w|z4loeGnTEjC6?${^YP)jOde?b;A!ZIE<8d)N~U5_rpJtqY-jip2ubrJi-Y&1e(&(<#SE-GklZ"
    "rsm^5loeiHCU&7^H^^6aTZE%nGud;oR3_x5AJR``!Pn|Yn;|{5IC8Qt?wWktrrik%`_@iezkX6q$Uw)Tu7SP**R}hj8*l?X)iAg}"
    ")OLBval(bHin}Y=<wZ&LHNKws%Ab~0i3$hBD<XgqkM%o=giBKnvaa{_zj8Ql%i&lHOGg*@zH(j0#r<VKr9C<k(?b_G%=a4?X+1I8"
    "09c<=O<uMAL~-wPq69miYp0p6u^MTOcW1)t;@L5|5DVaCZB3l%oK)_{QAv~In$bqZ$LP!Uu~$J_C8)1@?@-CSbA7RB+^iaRw>V%3"
    "vQIaoTj*gmRD2JjUzqy=`bjcgzH7qh;pTxJj;=;rdXPij#K4v{9w+Q)ubJY!q<;F!s0m_!=mcSky#E)9q*}5!q0RLgy7vs)s@+|m"
    "rcHmiZMKJtOI?fG4D{yzLFD)VW7E;y{&wCDf=tc-j436SfWPf2%;aj~*^#7sJT%>N6FsPgcIxiw?Eit)uX_Jb$^3JD;El8(hy16y"
    "r<>5_;A+H+nt-GS*X|<vc(rT#=Wdd$7TS7Ft47>Av#UH@pC(Ojxb0LASJGll?N8Ar^oq#igqQJd#@*y&F^_wR5d)00OB>DwX;$oH"
    "0S?M2{Jv(zo-_#lKwXYx4*xyfDJ;1E;vL}~P5C+6aPHnf`I5y1&OG5)4K9BWT&sM^erQX|rI8Bl+-K@`Nytt$h0{S@1MQ;zr&(k-"
    "W`?5_OwYS&IA5y`=YCMv3mt@9fhrS{E0Ft91K&Le{*$ma5ML0iq>-d<TIpS%^5?@-f+ySAbrJgOs+LlN9*dspWxv)OL66%8YcgWp"
    "M5DxQl4xkbnj-!#6?a>E!5@Xk;*d%{*e^x>C*SfnvHVY;quYWf7mmhlh!S`C-@&)sPV!v!Df0m977`)agE_)tO@ZnRdH6ZYm<bsG"
    "r3xT_rl#PD#dUs=wy<pT=FO-dn24H!f0*S&B8MA(2^2&W_f!}f`EWZiQvWfHmN5IAm&p`IB7@s2QivF?@CH0<LMc_kD_n?3>93el"
    "sYvNp^iFr8M+D;MtZ=sorSu<^he6~L1)`Tw`=1+wREP1lcCLhE-H(B}Mtcash)Ri;+F)lkHkGOk3aeNx&4F+ScZkY0o$$+n5yATK"
    "O|D3UcM2ncsm3b>e~7(|``L-{6?1qEoZ?b=bBsEZGqDTU44kf{EwUkj076S#)`w0Dh?rcwuh8D!(mD}L2ZgsUMC@Gel6k+n9DeIi"
    "Zntnr?TfR#!{SgtN&eXxu^Cm}5~)v9RQa~#5xRP9FQ6Ybo;qtR*R^ncnID!@=sKq%z@afBzv)B&xz;gjGII*mQAUzASb8|Yxbvs*"
    "-1=Z3`iR{$_&fg*jcnSa+BN`JJ!G$PCn<a<nvHuQM&L)~Ht;R4OT7;d(T5lwE5g6$blEp3{zK(j43GQgXeU~}1JQw*KGt7dzTivc"
    "{-AStmh!qLGE0cqno2!87getgfsexVjs(G~_`z`QT^i|7r~G&byp`7bJiB)ge7`oFsN|aR=TYhYdG_Q0zTk(|M1pzZ?+>ApYHD<G"
    "@s@hq{Cm$Vn?qI|)8B0X|1X`h^H(&UTKUiJSwfdB=H^G>5M3L@Memt}DacVdxsjD%)nlg-a`<5?8z9|nsuzEL_qOYEQuEpj^>xOB"
    ";iI7a#4*DXcK;%nc5JiVm!4YbU%JB+lM-7t$tB!sLZQx>ZZj{_&<zV>2jWpi(NPWP|8Yn>%EuI*-QPVZ9wmZjHSs9-Rc^{}#CVi-"
    "1TMy-+*d82a1xJlhQg~v_#O%;@hA@{yjq0cP{Y|g3K!y0?lZ9zF2tj3*2JUSSLG;YYvNHhYvNJvtM*d35RbB16OVFVb&bM>c$CeW"
    "c$E9h7&V+T;5O5pZH|)6sySL*d75gN3G9nQxbifnhY{9N@|3`zv<qH$b{_bk-&^B#pRFnc8^K;N(iyL?GP24t8#lJJ;1Aflar5R@"
    "{GlbR<s-l$Tr!QC$K|}$KMAkW_my!_k6K6#Nvy15u#MEpN+uR+{JzFmy7=ltv4TNn(>k#-a$oZgxYRDKQssk7mGfe$1|VyoSacA~"
    "{l|g@YJZ`2Srf9$E1up@v`KCmw0C%&ENsybuC-ev#txyJU944u{24W9kuMus1-duTh-X(qWOg9wW;YP~tBr*<G4IGNtpyd!oBE}w"
    "OGP1OPcdWJ7+?b~tdTB4e&|Lcdi>cM@01Ml@jjCy>>Otl#f_QoROx3v$<fv(Js`Dt$EM?MhG%shjRWT9`%F!Uv9l`34oI9`IblXX"
    "yMt3$sFP#3&v<J$GhGQ?tuZD19ct~$Q0>EeVk0AZ?Z6WuUdmf;B%c9VQH?rYYUqB#aDMFDn6sbI*vtS{#jeD%qMzC$N-lb!mpzD)"
    "(%Q~u!AGh6H~vChr87p3iOx+^cw~53N!M@M(==X|t8bJvt0r-rtV~BwI(CY)EeA^>53z<CIC_L+v0bul*7A@Lqjj6MwfW5UwQ<dN"
    "C@rq4b}n+ZGI29WaB&^sZ9dXGz}&{Ue0+?8+~PVDjT+`FxsF$GKPHk%Vd|Kr%zBcyntF3&G);(19fv{Eg-F%SA>yP$?L8NQ0Bvlo"
    "tt>gIwg5BeZ@F++2KD;U4M9%D2ok&sX;B7$_a;{7+^oHUMQx&=(^?RJz8fU0b@WNBolsI;T{59I(Z_KuI@5g~omuPPpIB>FR8w7S"
    "#@}Cv?sRpbFBfuW!=0VO!knGMACDtH$v1xclkIG6f}K@*K|#8eU3@LaP3LFEPqfJ>D9Esxm{1%0^gF=59$4<#1FY)#(!^P2CAgLe"
    "vl6{=-KV>|(OHqAnwnBmLgyL~cdi@6uW{a(oRgEBDHNtIG~6q`YD@#VwRbQ2v|&s|TwH}-1F+q@7bqHZs~*=5L0*=cpP$N%WXjNG"
    "X#@W;GltQ}b8{?XfoG31<HiIsAxt=fB{p8J2Y{X&0P!~~R{&2d-rGt~56A)j47z4hDg%1ngTzfEce%SKkjvl?s0sZBMuIvZ#s4*c"
    "k?1$H9{sfkcy>b1JN=7p-2(C80}zGIAXoqC(L%%sa^1a~Q||6x;Z3AX{6S84;E`LX3cc0oO9}xaaDh7LFI@QVw7^G_Q9F>&m$z@D"
    "9yAf12GQU;NKn2`BT~xCf7rbn_@Y;K15tiO&0pR|H+B$9ajmMF^XILZ;kX~nXjBIPQazcG+|yf6A=8uMKNNc2fW_auW%vOr^H$V?"
    "yWrce-t8}Zx3=$Hh~Di(8}e;hUVpvC=5$(G8XE}iqH$lL{PyndcChcOK4jP)5YP@D_JKK1R!xApEpNQhqI_-wD@jXBrzauK!|N>n"
    "f8UC_Cb2msr8!afxjoh2Kb3sI=NcIPDZog63DC%#XWzo*O4%mnSGu~0(HVHPp_<>&2n+#(L||YHddh5Ql!Smmq9icJFPargJ3@gx"
    "Pr%<N(LA?<B7C(&Ib?WM9*ACGJ!8s!B5MO9o9tz)SI@f}XEdCIj3ilD%0_1$oLe-@#>YCHTN*Pr+}hFDM0Ua@A$|{fP@|5Z_&6=W"
    "L^|#K9N%$W#uG6O-I#{eyf?9p2y9C1Ys6<SwGvJr({ntO77s|y+H}vzS@6;-8-sY4uDBA51D;JQ+^tPV3>#x+a6)&S?g(A3xOmRu"
    "59%9#%}Osv==`R)D$Q&RJZ*#igFgS@&exZL?&V0&WYQbGxaRe^W(nKEk?$w)_YTrK?1nfoa)L|b!|*;n5${&wDz5L1S8GOJbbbq$"
    "`gpsGfnzihAlIZWVa2w0cL!8_3c$=wO<~K>_COCyA7_I`J=e*WzMiM|9_iYh8GYzzH)y}<zxf^1h2C6$_((L+iOn`Go<6<UG%Nlf"
    "$UpK0I*F+|iK*CzsgSUnqsW-eQr%~_@Xlh~+~BAZ+F5SicrTSn7!r^GK0AM|`26CSxp=is@d>L5+4>^Sx<o{|I(~#MRqjl_3=_-`"
    "&#Sy#Kgn*F%r2_hck)zSXf{b<vTqJ*{AF?v7=t-aUv;1Jz%@$QEhNW1IcF!tT426<O!rJI*|A^qt|a!!#z^j^ug}n+3yGBdx_=Xx"
    "^EzNQtZez}xiW+9?lmACRD$f5Ma}3-^x&s-T-pO%S`L0&!fso@42`)UwFxm7xVC;;`=DqEayC?mmcY*uohd_N7&KNHYQ^Cyi4{lN"
    "+N2HFwl@8b)}Ys<jYM<ehVk8l%h!f$moLDX9Tcur{vfze{t<K>&k=G?aUzwC8@OJEoKIbkIygB!Cz>I`kI~!a3I6L8-)j(l0oq6I"
    ")Q0NYrW?4I)aCO!6kmk%<`jPeIxe0=eM!XMOX1|)Dlc`#_?yJj(v84XIJe4;qW9!{EW*P<2ra*#=V|$y#B%O2*|hw7gKp($;L4aN"
    "k^Tu3f2#=ZqxCkU<Df|EMvMk_ikcot3Oz@=U#J&ur{`$todXpAI}!f8y1kMVTK;~qy&uwY)?xTUnqmGs5&nr#KJK4k6#t+Iw;AXk"
    "t&H>y+-eFJ&c%MOITu^Zj|6D~om`(Z6vNg1vj~LJaV+G_`9Gj7l!@>*%{abA>%A$Ke}R_20-YF?^R0o6V@8mfg7ywN|JuO4Ni*3N"
    "ppHT3UmLhpw0t+TZ_xSI22Svs4MY0|oquiMgwxi-dEC32^SH&_Hy}kgm&_@pPPiXr!u>GJ84}Y<VguP1`LD3%Wh!LQHGNF5ajTT1"
    "RskEA{ta!F9QWpn<P0{&Ch!CbpNvQ42a0bZ_Wn;4ZjVRh8pSsg;i(j!iOa92_>P0Pe=08j48^w>;UyGqiuUnlv=^XQ4oh2Gjc3b!"
    "I=Y@Bew@}R>=!loecX?LaBVd?g)LdB!SCbR7+rA`BWd}8VmX&-y?MBNty^a?e1pK9^wjnh4SpZjLwi}c8+xS%zmHoXluz-UG^f0a"
    "n2ogeg<FCjs&5H~MN>HpJ&zaczi8?6gi_dPv~+TU|1-&Q&8<m&Y%DVx!=FRPz!FORJdxL`m|@~v9JncHU@p=*syRtN0H2S0c{t_G"
    "Ua^<Q3OT|t&wA2cKw>X+QJxj%&?OCiAFl^uG&#^$YViATuaRCT!}wivO?pF|L!Z+%iRMP9xfdiNd>XBHD1JAX@=W}0GFLVD=QQ|z"
    "{3yD%3HU2D`07y?@J-eDcvQXyo@#tDDij}&N(C8}GTb{|5+6<J4g4^%cREOBcTMRHTqm8m>+#GzN=M}n5&n~q+X3^`XQcPVoDU6L"
    "iq_11QG?&d-J?7!WTsfD!SCamDD@a$VoFvjAQgM<W4cn&j1~L?j6X|+m#7{*1HT(YJQKg0xu%7GMT6hRbCe4yzGS8bzmIEGX9B?Z"
    "PHKGIo3|*B3*}!I@o{gK|3rIdyTlX=AnMX_Z>s(jdWYoO(3DQrYtlPo(0=YBT`{ag_(iPGs~BU%u_x(@VJ((psv=QQWAKc-DDBnY"
    "_i+~}HO458JxO{~#P8!`X>SVnmTG)VeGBkY;}c$>_?UVNPRNx(@9~y^4eHy#*)+{<;8Ni>aC(PmCnQu0cZhb<b^dMc1icxmmPTdO"
    "fW0shzfs5RR+V7=iQMpw-(V(S>2V_UOlV#B;z{!u8(9&hAODhIy-<#&O5j0`jd=l@$PprRxbF)72Te{r^m@<-Vc$3I|5g41V{8|s"
    "f<R7L1KS{aCA-m9c^vvHUt?W5@;ZK9IkRJ|iLr6V{KfEky21(F8E2Abi29u;k}PU?EoL84nix4CRxNM2H>nr@lv-heq*kM$6)=KR"
    "l|O;snzkD$FF8R2<8ABEU(Rfo(+|P=Z#s31oc`{9@DNrs)@JR>uG+OLY2L0G`*M`8j>P55RX=d!arx#nH=cOw3c0MvQ@F6m+em7J"
    "KYCvJdTj2?o6)1w&Ur4s;eVH(;D49iV%e-)=(QswbYO1nsoEX2r)xo`ikWkI&W<^!<|sc0K%X!fAW|szfb%0ZKRHoVNWw4)4M_LU"
    "_ad>Y#*7~KplA1%-u3%?8$NCA{R#}b_$?S=q4a=n%hB&&U+ldC?9Ld!`Gy>AL7(8g#hk`bon&M*#@<N#ZXP++Iyo!35gtLoPG<}I"
    "(do<Y<9~46fv@JGCx4=YAe(%i>j+v0PVYhwf#I$-UGT=N*Oy(pw}vfLUg=yOwLA^iM54y0<8{<n$h9WNL~GSVbRBg?q$YR(DSP_x"
    "Kk(jrUw!o+dH{^bC$q}E4#c;gJJ&w7114SDyZ72ucmzcUmwKhI!MxWX=2thxt#KzO2ua2pO_q19RC$7l?BC>8hi2<qmuD`H2w$AB"
    "ylq{0RAf|iR8%OOPIIgO^z7W~X64&bRwt8$;O#R!Q){9UB5E>!`M>h2L#AByfUT4mFyk0&qT`UXiV`bNlAlL&F@i)&&b;ZVZ+wOC"
    "yz@qBm0!8j&ed~wWFD^1&o9Y!wyjvR>(6)fCY;pQgYwgF9@#Q+-jh3VC2P94F(@tnuL}E=cw*<+ho|`!{xa65WQ+~XEj{S|1y;|B"
    "9Km-7dSFn0kbFw~IQ4Z5d*4yM(EAQd1^w!K8Nm0-4vsJBymYCvWXGjTFye6%SM#KmKlx-MHw#@T$(c1PrzCs!Y~_rW7EA?}o~0+a"
    "uK!O|05uhddz8=h^uS!mX{dNxc?~{EZM}4<HMRBPMQHtG4qMgV#%<_tW2;bKYFce=T54)-t@0?Q0x)mm^<gBNN$jzh8};6XA#7&<"
    "5wiY?87Q&dm&g#SW|`_Xw}AZ<(`&$tXB3#r{FyM4BMWHm79e`EH~FdH71YWg0fy=fBF4tNp-gk{s)2A#t&I4O$jiKF7a>46)5ODM"
    "oJFvOMTohHiO2oQ;4sfr<qM%^Ij(ZMC^lCri5WgTMk4L^8xbSX(UHWAxZs{44;>d}2b02Vl07Z#1JRjr9wsIsK|vwoOgz|Q!=$k~"
    "!-wm{N{4~TS(9R%7fhOzI3Y^rk3O*sHXrBY>*F-eJjl}1ZJc?qrDc%$I5(tY7UML@CP21eqD!<{)L5UbI?`A@y;!LZ^Xv#=;=v&?"
    "1(E}dE%U<IWGqh{7yT~Jjw;1)8nHeA7b17(E9b-U8vn+GXZTHct-ws<n*&ac+n_=__;Qe=W3g6{C8^~SuBB*DEzk0!sB19<rdqy~"
    "FTwNwx}I-wJ!}4TJw_l>tDXzs`oFH{A+G1O|Diq0wCY&|_5YW8Soi;-o}aYp83UL8>v{+mJkj`y<bUUn8pI0iLmfu#Ll|O^)94u-"
    "!G`{CH5z_8w8l?|u*N^uh<Ssp7*ylmdc+18gn!B__GAc~{9~PD{0{zabsB=;r|P^sgk}D(Iyr;?wayby)tNekeg3}Ae>zt{B3bzn"
    "6h2z%Bd$8E>H%K6qWH6zugB3luEe}X1Bs0^>5bW;hh4IDMoA0ob3Kx#19TES2K=JglWbh7e9SI%YnY#XZ{*nF-~xKb(W^B6%~Ig*"
    "WM!Y9((g9-aEwUDEk29V;quRPJd-_h|Av?wbBFflTz2-eXi|m`>es)G7uEFTTh#ivf#WdTO=EqGkQ|4$<m3s7U1NH<yXq4t0zQ~P"
    "@jV9O|JiByyQw-}pWn((V>}oi=Ks<5B>+_w-@~)r$6EkFb`=Fta7FgT{XKY3F%>u5%McM!HUZa6sm!dj#k8y}EzPpk%BalD)U34B"
    "OiQy>O;ORzEiHKOJ2Q9Q<31L(e*cfl%sF%J+&O2?oH=*yeRF4e@)^fLjm*vu3eb7@yQb47>X^=LLO<3R(<IkK{k*7_PdBrCC?@Jp"
    "nmH-sk;y{`Kf5pQd;1^vxKHgTKhK#nck|r2bFd#oZ#ie}_ls+LTky1d22RSPuj~D%X1A#9v;OJsZ|$Gvn&6Mu%!Ml<Oodp?<(Z{0"
    "+Lhns@U#3b=loUy=!@Oxa;AGzv;RRcS-Q^!eW3la+bsV^X3PWq6z!~~Yi8It{#5|v*V5Je&UuvT8)rF7m(QP!xxpM^=M-V_Z7e)r"
    "wdKFJv*8Z=V*3N?T;Y2#-ey<l3R|MZRN?6dUWrYdIjtpbS^R9T4rL#zlZHF<NyFXbq~V0jju~Rk@X+Tf=iD>1a^xL7hIG`--K;-n"
    ")BWvvV{<0O+j$M$?d`mvqve9GeLJtEpLMNg;z6d#^)awI>y5PKBYCV{3P|?SCZ|je@E<oUD#Di0V2vaD+j8pUnZB0F7Ht}?X5^YJ"
    "pnF-&QroTUbIux2XNSQPdQ0^;IFBek4MJ>3;GBvc8Hq1<nKG*Ra<3s}_w-61nHmzDFsMgZo8rZTTLpH&>kD^1(C*$}*596<-#sy>"
    "Pi6K)ed063>~=nXO^gM?8u<n=sNOPe+HV4<C-h3}*sWWS#Oy(C9`H!a?P=YjqmwKtlUMiPGmH65I9woRor)b>NTTyYK~;G{KH*{|"
    "eDW(H^VWQkJUP*le&71clGp)n;FrQ97Cm6!78n~mXFP6sphZw+Ugo?mW#(P?<3B5x@l_MmS%}bXBgBlKIN-K~_Cjq@G@qLxKZ+IK"
    "2Y|jLCw1o-5)~nS&<s%9Hx4UNBOaW%;IRP}>&E)e9If&OkzPF*evG8_%!(fI(6Bz0&8PkJQRzF6-o9!1=n-$G;)|8b-sIAa#338V"
    "(%D}x@E^NkbiV=eOQx<|GFGFR5!egTwbF9MEEm_Dk{r9gZXv2vXXmza`at!=g7ARwwqmXep&8e4v+nH+>_2@cX1e6Oa-fKQR}(qt"
    "@fqo5?`*ekOZ45)GCH7F`5is)FVCp#+^2_cWMWt|wR~mce=460t$pn#<u^H3hVS;|udARPVBC=G{57(%uMTe@6R|b%MItV|p)&BE"
    "#y(iA4QoP0;@z0P@;b=M>rhg22I<(a8u4w9-G~o5?z-`M899Xm2Nt+}xM$y?5?mkXiC>JB2gx>%Z^h`~Mq`6-n-~Qs=Nh}^-(<eI"
    "$2i?uejg#vvY*`Nv;T`<7;iM^bgh=Ioh#bJ+|{*Oy4&2+#^<iCRlJ<D{?xNKnu{v(tMrYW?j}#;b70qM>1zI)&t=!nd3Da-#4o$A"
    "BF3**)bS~wt(kq3S$|QDJgL4RKNWRzv#aGdp?uaKl>6W<lw1GF^t+ps%V&#zc1!ZQKZ*L@yj;!m=Z(sBfAU;#qjH_IReAe}*{W2X"
    "rFyg3kS=D8JO{cI?>3xv*SzNG?<UVgjX(E&cQYPh?(D7dX#6?P_ZE0)p6+hSqp|0@1vlow&@6i*?X4>mdqZ~PI|1RO=3)wux-Ts>"
    "MPPIFuFTgq2Ok^c8}3Wnx)yuVsq6L1^##VKoO&*@<mrwJy9EVDFYNeqN#t{<QdUO?2S<nDC%#O`$Vf=&-#;O!ZQG!r@Nl~SIL^(Q"
    "n`Qsyjo|3oN1}t@u>U%8?ns<_EI68!b_<$ZyO+e-r@}S-x{UY2g96)z!-XJqtUZxjbCcR7E{GllRd9+MA1M~c@eB72k7`0{;wL0r"
    "oqX!~$dYF|EaZuW9iAzPeEw9Wy%0aKo6F2)0GWe8cDg^P8yEMO{aG$<*c)72kRFHg$~<d-zjp5`jnF~iZ397Qq;QXKnB&3Uhjv6="
    "(d~$DUkA6Dpj%nHO5qE))}2XeAC=4(>l1V1<&yL2Vt7IcYDSz8<ytW=N%6?SH(LIR6>a#Z-xF(tyFW1E(d{+Z+hffr&vBz-2bsM$"
    "_@-ran`++h#P-hFQ#!QIpJE@yLbks>c2JLLX}Z=p)&BXA8?Ky{!`GVqd-X$ey7zu&@iV^-j|r=NX7s3@Ge?odwX;Xf?75(rrqz71"
    "`^O#`89ne{ZCbr-TRhZ~9z9z4?pI9Ne2q);uEF5g&cA!m-EZeB-0D2|mz7a$h43oQZ?cBd?{F>OO^X~1`3`!}dAK)}h@Fl+#9pa#"
    "Ei}F}&M0*~wAypz-rD(Wt#ehhnmGQATTkjm9*29Lj(nH=usXAte1`X{dm+XLhyiO@{#HC};K<s)@fQCed##vfJiK-_u64|T>%I?e"
    "#dndWr?CU>seJV`e@8it?1e-?sau;3WEl-|RC77#X)Zz=QC5FClo*suDC>vB&91s+iZ!t!Z*Ao@D4LL_S6{O~EqI=~@fvJ3Q!B+@"
    "g~d>_c_7WvkSV+#_MxOi%(eDVSEuB4Y0k^b$FEja+K0+@^ZaQV=?zcR9()}+N1;mtAIje)ZfV^%C?1c$k@4D3h*o^yhIUw!D)c&s"
    "j=|qEzM9r=DAO_Dsac@#ab(M;N0Jo8sA#bI+A+adUvCMvnni+_T(26&B5TFiL#`_g>2)G~95~;n>k9UL%y9wLxZdnHwIXy|@ok}&"
    "{`w79idM&58oC^FHMN5D#M%v{i=_X3JqyN|D^QawOFPF_ELhOD*8ZT5v7n9l?-jm^H{7>6-Dph{TL1TlpPP83Sfu@qgTCG914NA5"
    "3qMtci|iSYq1!FV;5PoSHzCOShF@pUUX6;g&h3sX=0=KDxIuRt<f`0A=-Q<2NFcc<KD}W|en`kCA1T>2=}RY8?m2qHRl4m~`Ad(J"
    "t_b~~wOjFZIhJeq{=fr<3u`s6P^Ucp_~UM)x2J)?-$K}}B-~j_qu<#0|5Vp5zg%gw7%1l)l=Hr;oW{nLez;UKrd)y_YC<BY7xX7}"
    "M0A7iXaX9(lHJQobZZi)bWlr5ZeFJUs`_QFy3%BsP-D8%Rc4dpHa{HOV9d5pt$c%GZ@eZu>#h`v)lIEzp89_3#%r~!EBv^v>_Z)J"
    "4<#||N#WCjH7n@UZ+W~<jw;)HUDs;+*pqTpsre3<_e3h5&?Yu4w|?&rca6IJ92#qIG*z&a_#*2rN)ByAVz*YT6MIR0tuJBSC68JU"
    "_m}iSdfKibkH-B*T@|+0=draZ9yeG$U$hjf5bp>cCYxQq<bK6lN|_<YHLbvd$QSaBwwK-c!w&z2CrsOB$_)9#4*#q9%uT&aZ8t3!"
    "tl`qI^<uPan!7dOjrs7}TvQ??pYSGX<L;l`s?@MOl?V;P+93BfWonyhIW}4|_m*|9Uc=_SA<L$ALU69d#Me*)%2-FMy0w_>R{8tJ"
    "Akv-tcIWRKKws=ef7kuD9=VS}-ETer<yW5n@XOA>_$^1SZ6WFxA-ryHk{nI70#XoA=fT%<@qcy3&X2xc&~N2~lLLC)E~I&DX6(c3"
    "Hf|i!_w&^iM~^Rkxw6xM-0m%UB}GWqakmXhq;Gg+j!2&n>*U3C#=kEP(7CN7BHnp7<gT#J<z}+#(c~Uq?eX7bU;5q4O-eyJzriBf"
    "4DVK1u%uu~W0IhzcAIdm#HFEYSK{Jt<ADATb-1s@<wn>1x<$7;cbiau)uP{v-zNB{iOGI-ze=b}t|kV?hmo~GK5wr&9&JtQ+^JJ$"
    "PXG3{BQM%Y;>srDJY3LXcsu-fM(vq`^3Ii!1G|qN?&W!d9WI=|q$x`T{b{zs?U%ICFp`ivSE#>;k#N3FVYv7O%fq=JhWc9$^|9XG"
    "qFLF=kJXJak^=9{h-@El-<8Vt&pWrr_-2HyvZ=i>T))w2=+58V)IBrgUK8pb8rR7flwR-mB<*e)4O~H8+~n^~JzJHGckP+6oI}se"
    "ty|?UY0;^0qS!cNh~>_ve~Z#?o$*t<!F~OI+g>?n(10O)=Zwa7+;CcWHTjIMh7|6;=;N*I|3O|VySsh2We<$MqhcnPRyS@;Q(Jyy"
    "4j7PGIbnW_etiSJ8BuhDEk4xMYYu^SlUy?0OtSjAW^b$7YFavX<#NVN2&h$LQ@f8i*E`eFo$H)&{i<{_PtdnJ>AFL1^c}8pR?^72"
    "{XlAKjlF3kO6I@1<Hoizad%3MnwMsS6V=Xo1@?4pYBI3ZgmIy*7OYPhX21Nlb9WQ1ed#=0JDt>-nrm;9dnS2!RwhJ8C#YMTxLX+g"
    "MBVU2uDqqogqpM#Ykt++gasNmS<|9*0ylq$i}|+Pd*$HI(cK@P-4S<KlI=lWZl*+&^MBf_UIf{Kryp`{wlbuDW=7?#=`q8)`JYM4"
    "#?QLTaE0=3s<^#3#<@|o`Z>j+g$+fBc^8io5)KT#eO&9%1ut<$zT*<Bo-p;4MoMnHBaBKn_SVwbmo5v+ROzgbpzn6kuej0oAkDrn"
    "a=#aKg}WGdjtmuVg&LYtcw)Ts=d2)S{h4n1TRBkCJ9tG^i>cjG#do49I6B{DB{Wi7MdxNT_ugA68$w-$?Vxj)o8-oJxl#E&2}N(<"
    "o8086o80_Or(BSVZETYpZ96M-|7G3ikm+wt!h@hUI2-Zp+P`1r0;qLUxr(|~<Th2eruNs7WAzwGSKIL$*Y9%&RXRB)=m%V$W3C(h"
    "+q#tx`AUU+#Y5pC2C-vwf}CM3cVLmL=xJ8BbH313x6^JXewFoW%XgZNjS(*c@h_dHO)`&Mx^D2GbxTL5O_|<p#ID6Xd*)WYKV{7)"
    "hmVZ<U~E*@zUlAUFRr+4#(m#*eR+U+;h3?D`VM#n2S!exn;+WI5*-o}ZRr?VxS%{TA*?baqyN~=`AgP^wtl%y#MJNBj9)(U4!pft"
    "$k6)+4Z3e=NHcl&p<mL8{28HrgRO=5_G#?{#7GOb>Ds5HGJkbt+Nx>eA4wbN)!Y}qeBC}~e_>_H+F{e)oIG#E_|gdjO8Y3el>;*>"
    "rG>phz2*9i_0{28>n|x;RalT#6Qqc1px1;coo(~uS3R5mO|IpQw`|X^Zd-O&bmu7(dUG9V>QB8zwI|OkjBKv2jO!j56Ie-2o{@z!"
    "Ckv&#?j17h-a&)z9Twt^ZnUeBSh=#ZpnJ0f_mwM^crhl~&w9GAT*<^<KEx!}Ry~StxW|u}8^*s88KlH8gZtbt<rh)@2v+63I<cA`"
    "ZxZ<vn%*l&zSCR59)M?2gM4f741Lm7{#Rn{p-t?ld-?35c>55<a9#Q8o<r*TZE~f{anKLip$zRFM1k6etpBzdQQ+_~k?rnY96I{i"
    "m;Yr?qRC78R}LML-S^+^OXOPDj=wP$Yc__<agAm%#~(*+S(}R;_S2UyY1eP0yXE4Hm9AAABh(pKYPn)vymq`?64b!d-5HdABW8EC"
    "YNbx@dZIp~A<w<<n$cC+V2w!U>UP=cs&?vbOG*i}QX8>)eS@u*T<<BPd=Q!8w&l|BIjvib9@yD_(e6`!<E5IElCsK(j`m~rW6t%>"
    "-&5awMrnSu@*gpK#D-1VhgUA1Oh2wk-+xHvC9BolpRks_tK(zO4Wr7!T9+)03Qx-$Gjha;QQ^3fzE(4==+Vl-17g!7D$~@vve@?t"
    ">bX~X+xwJAsB;J5SF}dh$WBn|UXOtu+6|%DXwO_r%a*-nMYWwjvB92D<5J#xZu~QOD_lE6S<>->k!6($z57}k><s0*<CjrSz31E>"
    "O5FDxr|EAXT_ArtR_aF0y_sCJf(ki;)FCrjKWW1_^X$SdQEB7*_Zxlp_~Mtwy|gQCn59L}zQg)1&kGtgIwP}k(A)>-4w|;9c<s9+"
    "K5c4hpALyDrrfXc0<R!>MQM1r-h60z`Dbc)JgM>>LEfojrs2ccl2-M3y$ZZq^Hqf6T{Q{{tp9kW@^mr{cGc{;H(UE>_ifR#@7%~v"
    "^Kt}x{3mA~ZfP^5r<409k4&6Wnb^HohD(CBNq(_h1S!LTe=kGd5t;u-GBmaSmvdD=sx(|*k<WQytK8RBbk2QYX7^PL>#ujD`d+@?"
    "5%TBny22az89Bi1w_+C5;D_Kg_B_{*zV&{|t<?T#i_|x!e2$%S4MJRR(ZNLbH3|KiUW1SXxvx8zGg7lA;p2@hK}fr37ar6sNLahB"
    "@kI#L*_L7spgKE|e?51@>51CeiT?YVoScY9_8i&uU(8M9zl?$$cRJ;Wy2&ibaIGB8acGl**bk9={@pZ5*Ds3XsQOEy+&ykBIg0$C"
    "Rbd<^wpq~ey?5LBsS7^))$O=|H?8`P&3Q2JKD+%;5BypG=lPBc4?A~SAV<Zf3T5BF)N%DF{)8}b=e@N@<@O4VtXU}MZ}Bf3o8C*#"
    "ePKX#%ZGr-n=T5N{!ZzQR|ITq-#9_PUArzFoZVBi5G-HLEo*XJI_E29_iwB6Z!&{Q&QJqyFim&^IkODX1@eusm=Ol)LT8%K<brgO"
    "_+3ZNz`C^=SB-t^lYhfmM9!55`5Z64@}P6YL6M&Bl4!k1mpapYW|MPeLH;{9z0Bu-^WVX77ot-FoOE{5jUFiIXL){)j^cOf`_Nfe"
    "e!d>fNjJL4j|ysEp_kR)wNb+L5zhRa&Q7|~1BJ~M@bZBkrg}@c|4|IzFeo{&dGo+nIe3L0fP*@Y?9zK==Z?MnTifQ0dv@$y8DY20"
    "Oy5wj(|(z;*O@}-dpHp<+}r<<y~zH_#{r{WeuVs4>-q7e2a;4yssu15c8-Yao^KoDO>DgQ@ulse7Cja|!v4|WhWz)bOlp4kWLM=q"
    "W%FhWIWTjR1Mc_Z?4=&(l{b-s49E+f;rZ-`HmDowg>FM*P&Ud%`Di+tf##qE=zjDdT8bX$JJTnI`$n`6PYhRNz!ARC^Kby1fPmG}"
    "9Nb;v#mz*C@Rf5@cpt!W*19@l#UoMs-7t;_5O-R|SrYHsKyszSed7b-fn$7PJl62{SnxScDz<O4pTU9l67fxQ3IAfc_KoQ{ai>Sy"
    ";_HK^>w1o#He__+?I|%GlWMpBv}I!Hh`5A&`@#j2^X{pboL4b^fVuC0+su74@VMJ=pV^~k%yf?@ifhgB3G?UY)p+v6-@f)e(|79b"
    "u<!o7*gmvAFQt3A{rHA*{%1dqL(A<y{0)D#EAU+VqRjC_hevl!zL&Jm7&JWGt6!IanYe#R_T0JIJo=_2Ju@@C#5#B|?)}t|j;&*B"
    ";LmQ4>b9Z%b@;0tf_v<qK7F_Sv+4W~+G>35A&>9%Wpe+ONU;J~Vtjys(s;faxO1X%e3G2S;^9sF5+efmyd~C})pVy@=qEMiS-V3z"
    "rcZo%#e%oV9@0B1B{i`_w_c%N?q0z3#f<&!PxsZt*2I#Z<9oMkf6uUrr|w>w9Md-;VNi?k?t|?gz4~fxf5v!EdC)$XR<Z74w=36b"
    "iE?-$AMfJC8=45$iwjy6GN{MU;=!X>+^VA0J3mYvA2)q*_-13@X%U^n6PnrQHVe(Z!(5S)+cRy;VY0b4J$qWmk^QLuKf7WI&EXyV"
    "^vJdP#dzoH7bFRt66@#)x>%!Qnz}B-IL22J;H%kylsd8QTs)4zzhFP?`LX@3rS{pZd(95o>z`e4UaV=rSEfOp2(={f*pKIh{}YF5"
    "R$%na2lic0+OIp%Q+CK*bC`Ch`JATyvx~;pe9ic(5aMdS0*PGLCY7kG@6@MH!R;EQSK@~_6zd0kC00IY2lu@$C<dNVx`XU~@#;ar"
    "L-3Uzs5}zmqaaZ15g!$W<C7y4NGkwwP%<QVR6Fj%$W0^9jQ%ut(fUsNFXVlYb#n9vdDUNaTzg+Gc>z=sY+qXv@d57mR@;2sZd$u{"
    "YOe%`k`ywqWgw1MHrm_aAJy>Gj;HLQ_&5)M0ws!iyj6Q)2miCL{&t^9|HW>;)giY_x`*-IEcu>Z@t{RYL6_Kg?!poK^SJQ4zyJOo"
    "7uZ*`?)I7Zq1rRGKjJ6tQ%O6*ANADrHQ;K0-ePdI*s?MzN;Ris{3~wu&o295|Jy1i2Bv#seT2t^{I(tJ^PyF~qn-X~lel24Cwmgp"
    "L6eGDG;*!)fn4i*q~eySAzg>3w0BXJT`ua(EG`pY3#6S`)j_W50M3UWpgs5x4+!@NpdZ;k+GgL5dqdFKA3p;0ghTcxFtcyLc<Vg-"
    "R&1HK{%*3bHlI9I8+$jO28NM0XlfZ-D$C{GP8{(#p6e}Ml-t98{sa3t>}Nmsqy6BnTKf+Bp@a5|43C`s^Ut#f%q3;DpAd8H(zyn6"
    "W3{c6doPXwPVa(N4Pv#oMD9fcFnzaXJsDBEi6+*rU%7HI4SD*$n%{USBDW}|v(#Bz<f1DMN!Q_t<~r(jSMIr3-Fv#sQO!)sPPo7D"
    "cM5#Nd%oXXB41mBZ;VHM)q8-ia1P8=vUlmj`%9<qdwA)->6@24uyE<43l~2~2mXBCesb<y+~WMt=du6Hnf7XXAZ~f}tFNxwf4_YA"
    "uvlx3EG5q?9}o{E9@wq~&a)k7*@NtbrZ~Ibeb|HdpIN!$+~NnSSFAj{=)(`6TE2P9@|Bfji2ru`UyBxD!*>52SifkI{o3*914oV="
    "h(2)iC?6L)F3{J+N(&*JhYx4ro9M$C&_o|s@$|Lh+qRziee0(uHlHn-b63e}vieQ?-~arBb#G$bwQKgc6L`S7^(WT9$~89BafLij"
    "!<=Pm@0ipjb9@|m{)L72uYKYE`(J#%pT*Me;Ro>khhJZ}?)8UXd+8<n$LlBEe*2{LJH%=;poe~-2b~hj7lVUxUxd2{X8ir$n_|^?"
    "j$_muQYucsCbvnPg6G*QafaGLtE#wyTH#I-*8$xoaXsKuByP~)MsfhWn~Hnkwrsq_y-|`fU&S#(!OA9-hKf-Mj5<nT{E>&IpmG?8"
    "#eolu1uqzeMgS!j;7Ayu%!M4Ks1UGnR0OmkkSaz~;e3v`$_%5Ia>!o{^fE|y5T%tv>19x>ZgAv52|ULPG!dS<av*0RP)ni2GN9+9"
    "X;4-vngr=mpwDc;vtuK241;U(pu_@kRXiNgAbpHj)gnwDJsP>LYrQKQt6}{dxuRzIAU8j&<#qG&heJG3l)%evtj11VPZs5r37yWY"
    "$FmsDHr^T?;7qZg@GA<SMZ<ueEz*<RuIUJ=Swey^kcdMyhsq%xQd5CC5+vuA5Dm3U6y-awQQNIhv}L)xwj5|-qHTE%N<<46K#m+p"
    "O%nODAyp)Jt9d61?c@udlK?Lh_E#h*c|gksI7y!4S||{9>O9Li<qK(w;M^=hnFHr@K?~WyH5cR#LxV+~x`Jhv3hk@%bU*`z)|~R>"
    "32l`?iDhnlc^>{$qRLqAY8~F91&y=~Z^K-XzYt2}ZQ<0;WYJR!Mavh19K})xBgHlOLbd`~IxnkSNLj!9nJ#-v5OU8DlByQvl+FyC"
    "dHvPYKvCmd$j95bi{R*9W}GOI>+06}D%XnI8eHZiplEB<6}(A-u#z&td4#K#Y_56@7dBijtjVb_o}<7`)=5p&Z#c?;T7{uZ(bh$7"
    "CEvWZu~3s(QQJDn-1$1C$rj!xU)ED?n^{sLVZthGpzEOmF9(e^)L$8t%G<UCsAa&jOq3Qa>>>}&XF>@B|Kn9Qp*wz#_t$*cR%K!Y"
    "ApUA2L354#DT!ia(hd_$(PNll1?$k4*aPda0UNOieU3e`7n+E@aWnJ=_QAfmIgH)?aR3g)K{yzPpd8!+x5TY*C~l43#BFdGYLCNF"
    "ByNi%P%VtK9k@N3gd=ej?tr3jN8AZ_#$9k%^a_qf9dI`sgK}{!j^krBctTFX$v6dl0i&JnXgBVGd*WWWH|~S>;J(<5EjSIQV=K1d"
    "ez-r*zyt7Y=rkUP2jRh}BhEyf@DMx{UBkoha6AHM;gNV0>WoL@F?cK<hsUEX_;!2;o`Al>cj9b35q*tw&|W+V{f%?cKFsG`O~Lti"
    "DxQW5P*+@ti*PZD#wB<<F2!Z28!pE)@Ju`l&&G3Lgmo95hwsMo(J{OL#o!8j4~oV2;`{JId_P`<AHa+8gZLr*FkXU};z#hK_%ZxA"
    "nv9p>Cr}(-jyB>IXg_`uKZRGKZ}8J74?lyx#n0kZ_&NMMUX9nF)%XSUIDQeY#p}>p_$3sN*P{gdGD^g+;0^dy{2G28zk%OGN%$?i"
    "5x<R2;CIkJ_+7jSzX#7U@1tb=0satg#vkD=_+xYqZ$&Bi6TA%_#Gm5rcn98zKSPJ`E;I#yj=w<P;V<!Sya#`Uzs7s<KD-})gAd?u"
    "@j-kDe}})vhw%~o14_k5QFr_!{t5pKPjSEE-|#Wi10P2{@d<Pm|Bg@MQ|KdHg-_!%s24tqtMNH>5}(I^;0xR`@t<&qTZ%7&4X?qM"
    "@MU}jU&VjnYiKIIjtuy3{12`{FXLKl#}0xBMn!}`zsiPDQv~=ME9!$LpgYi=s5k11j-o2`0NB1A{RU%~VnWf+Xdya`LQylqh=Lv_"
    "I`lE>hweq&i3i5$KJ*CUU!LgEkHmn!NBvO=F%lE+Im8o9heu8?;!T<nAL5H%BhAsf=pEum{7C=`gU6yXh>;+)7G;oN5<*&#mS`Jk"
    "g@Q>aX-(RYFcMDMqV*_<M8HE-dw2qlLR-*ZXaMOzI-={O6X}c|L}{c8JPofv8_=t0EBXZ8M!J${(hdEBd`Jw5C2`P~%Sk-=nptQD"
    "Ng#=68Cpe>NHQ8kQqW+MO1h&=(u4FQy-07;2S(P*Nnc_{>xhM<p%2k<7=!(Q{vhe-DRcqG<W^!M{YZb3K?a~!<Tf&p3?hR`CVG?%"
    "L9=1pI1J4pL(yGm9(o)7isq7GWH=dt{7DuWNk);;WDL5DuAo2BbLe^W0vU_$27kL4o+&-iN*HPSq8(@#83$v?C(twCLEFN}RzaVk"
    "P3S#TNyel1(N1JUS>$%~61js+Ko6mx$ejd65@aI!9o3K=GKu7(MW{7uK_-(tGKJ)msbm@oAqAw66p><50;6I|rlb2wDS8@>B4wl;"
    "okxLW2AN4_k=bMpx{5BLBV;bQ3oStbWFEPj%qI)bMKl`CCl#my-Gdg8d&s@yK4c*a$^B#zd4Mb?50Zz-!(<6Ovphl`C6AHE$ujZ;"
    "Sx#1vC&^P}C3%`WL!Kq8$aCa*vYM<RFOV0>TC$G3MAnm+$tz?7d6m3IUMFvmH_2OMBYB&=L*6Bu$a|!cyiYzLACk@FBeI2jOtz9w"
    "$TspR*-mzlo#ZpJi+oPLAYYQ*WDog@d`<R}ePloRh8!T@l7r+B`Hp-~4wEC~2Xd7BNPZ$elV8ZM<TrAR949Bp@8l#oMXJbYa)z8G"
    ")#MyGPyQem$e-jQxkN6LE95Hqi(Dhu$=~E3QbTHqoj53>m=a1UqYBkg52~jIYNRIWNxi5yZAN{lFKtf!s6P#$fi#E)(-7K%wxq3S"
    "C~ZyK&@dWK+tLWyj<%<fG>Ueh9cd@pnRcOFX*BIdV`wamqwzF>CekFDOjBqo?M{2pp0pS3P5aQk)J!cjjiys8wb6dGKh2;6=xuZ$"
    "9YhDyOge-PrNiiOI)Y}=k#rOtO~=r&bQ~Q|Z>M+A3G_~yO()VEI*I1e$uy5nq4{(wokk02AuXcCw1iHlrL>He(;0LookeHUIdm?)"
    "i_W8W)A@7(t)TbNd+B|2A-$h2q7Tr;^g;R%eV8txOX(x@QTiBtoGznJ(B*UmeUd&!SJJ2HGxS-yiatl5r>p52`T~8CuBGefOLRSb"
    "nZ80d&{yee^mY0MeUrXLH`2H1JM>+;iM~fG>HG8p`XSv+KcZXc$8;<Ggl?ms((QBy-AO;AyXfci3;HG9P502R=+|^F-ADJ+Z|DK~"
    "Ej>sN(eLQ@^e{a_f1pR{kMt+{GyR4BN`Irr=y7_2{!UNQQ?!bnrf29`T20T<^YjmTf&NJ^(o6I*y+W_jzvwl3o&HV#p*6IY+Npyf"
    "h8ba$F{Usb^I&>rU`A$Qp3IARvu4bP`LgEBkNL9z7RZ8FFbiQVSWDK5g|gPH4GUx8tSyUR?O1yj$)Z>X){%8$omm&wl|{2|EQZCh"
    "I2O+mSRzYe$t;DXvhJ)0>&bet-mDMn%goHe(pWmPG8;S#_h%Vw0K1J1WP{jXmdS>&p==l%&PK2-Hj<5EquCfXmW^ZM+3oBOHi6yA"
    "ve`tI!zQs@HkswIDJ-8&Wz$#zD`Z8in3b^Utdy0payEm_WV6_8Hiyk+cd>cwZZ@ASU={2hb}ze+EoAqzMeG5#m_5iIVh^(=Y$<z$"
    "J<1+qkF#a$3AUWAU{A8A*h=;^dxkyBR<Y;U^K3O+!(L!7vbAg-dx@=QFSA$J2KFj@jlIs^U~jUw*hcm?dxyQtHnI0uC3~NJz&>P~"
    "*+*;(`<QKIpRjH0Q?{M$U_04oY!~~SeZjtDyV)N075kd)W&7BE_6<A0zGVm5A@&{no*iaK*bnR|`;q;`erCV0U)gW$7(32Ru;1B9"
    "c8XQ8)9eg8%c|KqcAovgF0en@MRti@W>?r%_7}UxuCu?{Kdgq;GCOl9NWltGsKOLQ(J3B^UNI;}#iV#DUW&KUOz}~CmF9|{;;#fK"
    "fl81Ptb`~nl$J^>B~)pxv{Ay8aHXvhp|n%lE0Ic+(n0B{bW%E_F=(vPMd_+UE8WmIG#*teF=#V-Qi)aK(Ctb*I;A8aKP6E~Qj(Pv"
    "B~@pRE-TC_0WhN|KgYvt6-j{EIWx+0JtY)Gler<zFVdMOmgdgPHK{<JR&jpX$DEU2nlqztazXBFang;zb9kF4<>!{>mgSd;^O__-"
    "Ycl7RX1mH&aaGpB?3~i#B2NiL23JDOQJhy?lsnBNVf0}0NKYrON}@@)o#mGs&87K8dE%Tz>!_mk&FWB*OPf|DFV8QS<dj^+g~BYV"
    "&eH@SX~Rru8qKEVWIJo)m6nq`DZii~+j+*NH=ne6O4X%HAg(s0*A)V!(&FrLlM2-8q~{ittA*;UP9P-KHn&yN#8$P5t(qpb)-|!t"
    "s&ci~adqOt0<85dz*^q|tnL<Ib+Z7Yby9J8c1})iQF*gER8_eqtyVx|ELM%NSf#O8wZ>xA7z?!)<>{@my*;eba;zH5v1%>HTHkW4"
    "8q3jJ%cqDl%sQjA*uW!I%QhAClRzlg)K8<-ewrrkS5Ir6{c?&63$xYQ`f3xZD*EM?7G@VsnpmJJQP*D;q5s6}QUi}v4*fM8`qww2"
    "4Amkt26$u)P_t*$8H6rFHG+&fd3`eKmEfJ>){xCI+?&gkQP(^k8L~+-G)>}>p{mg{L!)0^hUhz{jJocmlj04~)Mh|ES(MwNvkS^~"
    "x2ejzO{=`y>MKt-Py)3{2G-Tub6|F%xgdA)sO++WY+r36dUAeIwr-$m`UC4s-*cdr)xi3!*g(*Ufk$c;20~F~s=4R}If3X^gVoev"
    "nNmd?tm&bH>w2i?;OxTOLAlXMiHS)G+C-uzk*qzF5?_}{j)~U|Rx2`C(}xGw^<mG!+DZ+sUnzHr=!t_h&Tp{B`DLmNovAt=Q>Mni"
    "GF1c1)EHQ1eFMvMGcZ$Tok1y?Q;JKAyfUZE04H2Jqp%=*MtO6$l;kY!E>mN7#>~RpJn3dL>l#GjLPQ@8E>CLgafk|rs$iG|YLgAq"
    "RB@Q9<zX6g8K%|jum+YnTmrSM;TrzKHFt{P+B=0ZJZH+RY&c)nIfmEMqwnwrj7F&DIfDC(5l(-h8=(q3qK=pEi29crM{v!n`Lmor"
    "7(tds+$_!gBuj1SERE~S(hM20>bH89`~4xyeT0yuar#+xPG89q29f1v5Lpcjq8>@yF0!PJWNB{~S=zBhmUL8E8b{?ysNDHzz?fAx"
    "h{$pcB6L}*N6XUmkt|Ig8L299lmu$ikJ9LJl%{D%)%W6~gbGZf>a?O8t%5P?)nhazjnR}eroP(8xT#$?MlE=Zrr@y>s3MNl6g;-h"
    "VvJ+!Zs23x?+ChV(d-6sA=uSKkL+B5dt^_}&ySCZF>sieoS2&A!crub6tB{fVv~{*JhIi+@y;$R$t^8|8=>0Uv*n#UTXQGRF3p~p"
    "pEDs2L@9G7;(5Ybo0yPolu1ZA&*WuKo&bFV&Nzp9rkpyhnY3M5gO@^`%X9T0Us)Mkt(&BFs!7GrW7U492Obl13yNpya)m;4xgv`("
    "*QG9FZhqdB^61H>**Ov|DVk9zQC@^WqBBY)u^i5O<f>|+xkY&%xl$Lob-FO*mX+rhf^d@zxwCT$vI}ASKqpU_tU#EMFJhi9Fiy_T"
    "n^BrO2|S=-az3;^mqW#hfsKlZim2F(5|zYdFmX(XG^NZixp+pYyqII^#T-*F78t*nBm80|Pu#_&uJh`2?U|=hutAt4w;whI6l|JO"
    "myb;;E}o{JGN)upZqbAZ1{DFVdZ}1ZG3Yycnl4|co#apT$X7Myk*{h=m#_BKsT$VPG^{<R<(1~<78QWSLC-A^a{7THM`lkfo|!u#"
    "8-@$f`DMigx&qOno&}m~Spf*b3i3;{4LnkvcR_JcUYSnB<+{TBA}CK+B#KpvvLTnLD7&P%3~UO-_b8fJR+60q8Pvjyv^puuFOuyf"
    "FrjLJ3012Ys9GT9;v^(<OY@6Mb;Uv(O0jUD#ajR9QLL&*Uo49hi0Ep?YJq|v$^%4gc2jZPy;E0`Tb5g%?KOQyad|H1Qd*WfNmr_#"
    "D^;ses;!2rrzxc%Uaqc8O_YgyTv=VK=*qwViY6J$pv)q*pQtF8Qlg@tNEG^sig8&z1uBhHUzR^x6d(}Z%>*JUDG;b6hx|fPR_;{>"
    "6)AAKc~;JQc)8kr%cp>Cr~;^{5I~|JfQktL1S$pa7AEKNi3XA6n7({gv8r{B2!R9w0&&O-(#=rYZiZ;P8E$PiLv1^+8AX#o?K#EJ"
    "p(hr2!YwBzCMh*KC#SGPCd?w?Arj_v0b^s#o)W5z)r3WbaWS3}YEH(*N}{c<xY(pPPYE?Slj2oqi;*xz!c+m{VqzqWl`uiVL<v(Q"
    "bmmW!P?bF{R$d<~uaA}2$I9zt<@K@h`dG7sYW3pclT~Pu<)+DeHdXHU7@L4el5djan<V)rNxn(3aS|p<XpvA}A1Cw0$$W9~5++C}"
    "uZv5PFj>MB2~#CBODM~alXAsLx#Fx6O1|+@&Unc`Uh<EZ{NpA6c*#Fr@|Su^ikJN3CI5KIKR(@4Lh-cZO5_*imp9iYqPf3|ZAgl1"
    "NQ!SrN^lii2*cp!+C;sAU8J~%r1*v;S?vU=o&>3$1gV|`sh$L9KB=Arsh$L>o&>3$1gV|`sh$LjNy3<<L}%HusS;#UC0J!1t0s?Z"
    "wnQmcVysERx-tcxropWm+<CpMN207pVuH+*pvj-0$uH}dDC?If>z63&mniF%D9tWO^$Gyh!HAlOmBd&rF-{WWw8VHxjMoxnV<#nO"
    "iHVY!s3j&zVv?4aEQ!flVu~cDXo;zkn5rep8YVewC|fH@wpNl=US!o6JS4cOx)R*HWOkb*+O*ki+Uzz>_GH=K$<hvzrQIb<yGl;;"
    "lu%O~B<hNTgr+#@1yW>-q{M12gGAkBkf^&XMJhWbQJXzcn>|sRT^dV@G?Eml*OXLoxk^lxHA<CDo*J(`DH*0FYKgLSQ<Jnr$s^S)"
    "PntC%LZVJYNYsgFmUe26(PW22U3N%lvP*rLwfZt^^<~!T%Pd>TEL+Jeg)?h~Gi!x2y9sBJM2j}NMVsBC%`R=gthE8N)&|U48<2PR"
    "B(v<|7O88Cws9@m#<gf0*COj;(TZ=;if@tfShVt3RC#>03E^;Er+ERs+JrbQi<Ea2OS-1%Ez+3NWFJYB7L_JFOIn<UKP2kJg+!gW"
    "Y0?1Gv<8?aO*l>ZyEJKLau|@5Cbf`e)?OrCM4EIFX;SJmt<-7KU!-aMMVeJ}gOmyFeN0P=Ye<T3NJ?-OTz7+%iFyUszd>qA@eN7R"
    "w9}*?OS5U}mM(i$dQ7x<(sm~5Dw-anF$0;<m_d4s#tdXaV+QH+?v*a@Ug=VpbZNrrT6d8yTOnQAd%83it87A>6xOD_RoP@mw`p%x"
    "Hfc~c?XAit&Bms^RoSH4Z3!TCPJypBp$__;6wNhKc$@Z4W|O|oroEHd<ekixtSvpcLFw8XolV~8Y}y;0O*&+o=0=w+Z^!`a+KVS#"
    "-G(Pz-6mPyssU=V$7{34yRyex)$u#PL<!R*Ojlu?JRc{|tK(CEu@c5f7%yRxgvk<GCA6t9LFP}8`4eRR1erfU@=ug}6D41DKm*XC"
    "!X#Nvk}M}lUY8{0PEL_f(vzKZDNnMLCq?E<NmXI0EH_n_YnJsj%lew-d9yrkk=I+~^%g0oMapTB{4J7yn#`Xj^QX!DY2x0(q3a0^"
    "67u3S=fzU^G%0+#yf|GlOPBf6W&U)TKV9ax%F0+}WvsF?R#_RVRJv6v-6|W$DjUZtg||xKt&+c0^0!L<R>|Kg`CBD_o8)hk{B4q-"
    "P4crzem2R^Ci$rkpYZG%BVnwBaT3N$m>^-Igh>)6OPC^Is!2lrazWC}5?WLkE6a#;LU}$;o>w2_0H#Z5mC&ZbWGRbT=C??hEwU~a"
    "S)N6fquxq6bUls3!?MaeHa1>D;eI%*%M=%*a+Z(Kafzzc*evQZ3BXthlO#-*FvUwk_0Hp#igQcFyQLE3^{JAY>UMpq+x4k#*QaW)"
    "Pm=N^NqLe|ButgiETKh0SueGV+bqfQe6l>BEYBy)^C_~t6j@%1%%39jr^x&%&iqyhZ7NKa`b(AiQ(XhVcnM`aQWGVV*QbhGu+3tw"
    "yX!$hR?;kmGE1S%QYf<&$}EL4OQFoNP_wO>gwZ+0g(cZJ<tp7Gg|x&rld#@-S(!AMFI@_sE`?8*!l%o|NSAV^OF7e}oas`|bSY=L"
    "lrvq*moE8OrIM_Yk5!gqmF3vvbv9W)o7GD~tr5vooLeg1EhXi**(BBGcD>E*dYjwzHqG_v>ir3zDu22yPC`{qtNNe^Fjm4i3F9S9"
    "kT6NYWC>FwOqI|qp+!Px`RNi`B~<0Grbxail5dLSn<Dw9NWLkF5=#CllD{;5d0zu4`Ag%sO5?Xm<F`uVw@Tx;O5?Ytsu~5T(XTTl"
    "WlD{c)Ht_1ac+5}+_KYHWv8*GO1V?T7>YyJxDpa6l9-|;${MB08l_rfCW|&xnk1%aiL$P;qgqpCUCpwtW~pnll-Vq0HcOe!Qf9N1"
    "S@vnG?9*1+r>(M2TV<cN%06wCecCGfwAC#6%RX$iNd6Yd-y->2B!7$KZ;|{hlD|drw@CgL$=@RRTO@yr<ZqGurEjoG-(XFX{L>`="
    "G|4|r@=ufe(<J{i$v;i<Pm}!9B>yzYU*3@9Fvcc_F*Z4jv02k4|8&VeUGkT{$|`-8Rr)Hc^i@{rtE|#jS*5R%!y=m;7TM&m$R>wH"
    "HaRS^$zhRA4vTDZSY(sKB7pIp5^9Xdnjnb@TB4N9DkZZ@$)xv_116gsFxljQ37|AntJX}dQcSB9(<;TZNil6wOzEnuHr25K)OJ6a"
    "igQc3=ag!-B}i(5+w}=<*C)7LpWt@Ath`ND-X<$=la;s0%G+e+ZL;!C7i&}NXOn3gzcr}8_$f2^PfofS;#U{lEcKViS(+c3W{F=L"
    ">8#=+)0{f8evbTsNjFEF*Uc4I8t1xx!ZpmzEiG1mkrSBsMNVMi7daK1QKFLgqnP*(2s<2z?~BL3Kox&@5#YUnvQq4s@C>A$MXv$="
    "CL9F4jZ+cE-EntBaSxmUcqX0-aUm{*xERlc_%3`GoSlcE1pG994iWr3UIX}x_!Wp>#g!1hkKczpAK-0(e~Lc^d^<h@_z(C8$bS?c"
    "2mAy+0r>Cu3gCYc1H!~ak|0hYX%Jh<5QvA8p@@)SWDMZrNH)YdBnMIPodG6!<Y|bXA<qEiS+WZ7=g1nsUm$A%Uq@bnYd4T@0Y6Bp"
    "fPR{s2K)>;3wSj(Axu4~C!*AgjsQH1W+6gH(iwoyq7@L|L+^pJ_p*Knv;M3<A}oW!SvHf+1bh~o1^8?>7x25-U4YMHpk4NW;*GG<"
    "ObJ9p2~uJJk5dwOTkxIRkq?AG5ir*!#0u#9ef%lZ>>1H!2pQ2G=ps_mZ39Q3Fg|$z#pTQ?EkKsM(%fmtQjlF<ge-`!ZO^|)X5yP;"
    "9WuBm6k1Y2dbb=HVh?1@DJd&Ky{F}t7NK+z4-oN?!tBy%Xtap$5b@N)X@%3!Y!O$8c(IgD*p-Nl;(Ig|V)11fL!QVBY^@pp6b&eK"
    "DFRY40ez6K$jQ?jZ;m4I<nXI)b!~&&c4|Ag?Yy?Hw%y!zcSKl3_lN-zV<V<U%#C<Ra?}fM3TlV?1GYlc(*tVm2|Svk02GW`qE;vj"
    "MIgSKZD;ZAV;o9ANhk$%M?Jyv%_tr9Lj%wtGz1MtBheT!)A>#`5ls@`<xUgdcJePfXQJ6?E}DntqY88{T8I{b1|C97&?D$E^aSvJ"
    "3VP0SXf=8Ptwrn62J|-Cgx*J+(H687ZA079PP7YsiT0qc(LVGI`W78R-=ibwDEbNgf__8C(eLOKI)l!kKhU4(GP;VcqZ;JE7&ENL"
    "ChU!Uu|E#NA-E+D#cgmnj==3P|K6@M?uxtNSR9Y7cs9Ntuf{LqU-4yPAQqCr`wGb=bI3eWL6(u_EP#b59h7dMDLn+EsU29|>!KyT"
    "F)pEZ-fA$Ma302ubeM6Y@{kDp?2C;YaE?wkTr*rV>XeEG!FlzKLM!DlU7)U~ZoYA&F+sP^6-FATsE6)V;}+L3Up;i2bXSd)4G)hL"
    "5&vzhG+b=#eBGg6Y`Ew=^t&N<q<R>70%e(DrQuD`Kmz1k!fOdI(wG3b08?u#%h_mb#m^W=n*2qW0@5uJ*HpT~Mj0xNTOfxF5dY0%"
    "^#B|HM)Vv5SUvAc&7j9LM}A=Gfne()VC|t`?creW?ZD!r+$=sBY(5pNz6aQSuSP6?99VreSiNe^Pl7$K1dCoJz71QA)_^5{B))0e"
    "hCT&r-U0Uf8Cdk^VAH$7s=oq@J}7MZFj(~u=rmaJd9dXRV9ghAVz*=PIR2d_UckSxlwVjb!H?mUcq`t958+ez3_gd?;|usAzJzO>"
    "-wqN&6yibjB#?xVDAJLCgGaiMuB4mz)-IkTkY1z@$s|Ka7W9A$@paf@@m1KPWI1_?zAV1-d4s-1-=Ul2mpvcRt(vcSKBr&OJ#Js|"
    "IKSOFuKgNEd`IE@dZH8D-GUwGaSO*4+}gqKX2Fin!CMf=NJJgmkO80(peH~tfXx8<0BjD>4`2YmK!CvjLjbk}7z!{9U^u`Cfb9TA"
    "0*nIK6JRfZOYGOsBM{CZf6%!<PIUZ?lOQBRNP*A;LK=j02>l>rLKp%e3&Nd_vp5?<4unY%av@B01mY5aWf1O$FdxDK2o(_Sfp9N`"
    "`yecY@G#_E0`M^iZ$Wqm!n+VQL9jz`IL;CT0Ye}VC<Fz94uS^+J%m6Ap^iY(4qyj>(GX%BC&@I&8BzeD5JC}zVhAM=rb8%&PzK>H"
    "xCZ1S7090~a*QMoIDRG%LV78L$Km{P<WFC5oTXa<Zg*7Coe;isjHJ6AKhr$`zXG@y&hLkC0KyRnM<M(K;TH(MK{yWKcL=8(XXt4N"
    "XCa(}@CSrHAzXrR1<L&k!gWU#(>nr{7LGGYO9-tXggUB}b`aV_h=dRYp_8Ku`txDO1+bC#g{Axny_dp0(g=ayD}5mNK?p>Azb|j-"
    "-`<eJ8~Qh2wb>hbvNt;CIE4Om9Ku146F9_Cjaxzph0q2<gySdN9zqm^ju1LKej*i)Lu9$*5ZwylQ^yIq1HxyHYI@o66TJ%In&T(%"
    "Fy|eo(M88;km)Sg@}FSKf8utI-*F^_4iGvyeh2B!IW_|CjllaH@Y)Z&_5-i|z-vG7+7G-o0<Vq0Ya{SF2fWS!pZ&mRKk(Tv_*?`&"
    "7kS;CeFpfP2R`S4&w1c;o@)lQK~NWv=`aKzw8T-39)WNb!gUBW5FAin41qz=Loh+`hTsdqAL_Ra!bu2Kke8Qm9!fY5C7g#6&O-_3"
    "p@j2L!g(m+Jd|)AN;nTCoQD$5LkZ`hg!53sc_`sLios)%A0CgIL+`1A-ctp=rwV#c74)7e=s8u;bE=@{R6)<Ff}T?aJ*NtKP8IZ="
    "D(E>?&~vJw*Hl5Tse)cp1-+&UdQBDdnksw-`9LqJf*w*uT7Xr9<&Y?#b%f9fLT3nFAasS$4MHCXcR?QD1(sh$o<crg@l{~eRbbUs"
    "VAWM%%~fE{Rbb6kV98Y|0wk{n$*V!~YLL7dB(Da^t3mQ=kh~fsuLjAhLGo&lyc#602Fa^I@@kO08YHg<$*V!~YLL7dB(Dakt3m2&"
    "khmHoss@Rw312tt6$pDF?1ylGuOkNG7YM&W_?@>14g#+g0{UzTArwLz2oWd{w}%h~p(BLOD3E>%y?6(N&roxE8PZoFT!S9c3U5VW"
    "_z;A{5bTZ$@H-XYcPhZ|RDj>90H0F<{-y%_O$GRy3X<x0jC6<4142&-y&(*RuoTWc;dqR`io)pY5Z;9FF{F<;D!?yPfG?;}S|bw*"
    "z-Js6Nfd;R5IRBV4515zt`NFG=mX&?$3^fum%!^>0uONsJj5mN5SPFsTmp}92|U6j@CcW{BU}QHa0#ACG96(sl0D}*41Mb`^r6Gh"
    "hYmv@I*h!aUe!>qYN%H=)T<imRSos3hI&;)y{e&J)gXU0$XX4uR)eh7a7P;J_ydo3TqZ3XC*cW%%TA#;RiQk`Nu{;pQ{dJGIOl=?"
    "ISl<U*f9dA>-c!uv6^IokD>5<*9@>YxYifOj*4Rt?&)|0Z?=DcKXP;+{*D*GTfaw!I1a;=pCcxFhp({S7{@We;WSXaf$9m=W<WhF"
    "q&NqB&%#x|!?TYE^t52d*QC8;2g!2$0n}f_{qzD}={OImGyDk&Xc#oS5yn4?V-1w>HOTTQwmOdC;f{T-emTMMEnIa5Z+5&1GJXv*"
    "Zj;g+hO*Bf9o*v<!o6!D+;<kjJ!c`@a~6W%UI_kXCHFV_A$(+PoZoCE_}nnJg*BQx5yx@I2@TyB-O?XlOH*RMI}U*cRQxpGS5cGe"
    "8ON1+lq(P}^O)m~y^cQ|3mh+sQ=T%%pAZ&1b~-+SR^aIklKxX8Qv9jGFVxBAn2r9YKgY@@=;zef@rO*Ggvh_qoEI9uwrTm@=pWyr"
    "oL3qv%kd{)8TFQ~ztjZ%;*IjFoSKqd{56yLS2W4_Oykyc6M0WMeghl(9qyn!bqf5+tz5Oug?$3nei-5-ju##8JN7uLq4&WPyW=&-"
    "F2^y^W?tNi)t=zE<md`5-JI`0=UBt*?s(2|!tn&eFF4+IJnHz+@qu^);^TPBu>>quwz=b7RR_=xk<jWsj$p?YhtCc5)u?{>&a-^A"
    ">?ZRx+Dhsbj!(4p7L>zIt88eSw=C6JZt)PG6MCu!kEi~5-E#Y#64#%V?f2U)T;%OIaKkc>{|ou6>*D`Z|8tsB4r{$=y+0qB|Nj5T"
    "=gJNHAGgGrB9F75?W*e^+Wht{t}9cVJwU_<VN4G8<G9PQ+kVdB%TunLKZv-GW4fb<z=lft;}AX*t-eEe=)G=|ZFEaD(eG91pbx`{"
    "-|-8#1>U|u+0#URp+Cn?SNfo+`vK^M??HUTsVB##Ca!NI;-fdahy73Yir*by-tc_Ye<*Y0|18!m^hoDjtkFIK8g+c+Mn43jihzIh"
    "_NL>1cz;tO-c&aAo^ly_0xfU!?T-69%UgNV<MxK<KfSM%tAXJjV%4vHI1>*MYkKjuyK?X(oQtP6crWy@cr(P`3*G#!P!I_vQG9(S"
    "*PEee&AXvKWHgyW?jjYMb%P$#yd6^4g4y7DN7Qf)82+wko7>x>rdEDAq<L?2l2&Qo9WlKUs#$xZlhRpTa|0~p2m~T5hJvl|^*#w$"
    "juCKAI0#q}w;_J;x9C3Nop*D<{orT@R>iF?5RPVGUBQ5dz|jn>tR>)~d=)LRRwe<93kN&`4g!|f4)91g2v}eg;2q%z1xxG<rAEWy"
    "Csri%1FMXKH~|hnuui_(dNLf|V5KR5r^4Y4*2-6X?g584SZz-zvlkrAz<PVb^MDx+1*|w7;(l-_V9f&{9t4L1Ry_pb;czHm-6J6$"
    "2ZsVyekYWf4Tm>a^%Bs>BXAhOx*vn5nq_db0xN$4@a1r{0&8CZwSN+hFtGZk0AC457+C+afUklh40^$HfIkmM81#nKfUkig40^(5"
    ";Pnw4-q0hq0{#gceD&6CfPV^yH}sJ0fbW3A8+yu4z(0e-8+yzxz(0q>8+y){fbWLG8+y<lz`ugS8+y{WfFFdz8+z0s6a>BMG*HeV"
    "K0-JTM;qv2e*k^~jyBNK{sjCY9BrV-U4>d-hr<XxuLfcV97gDY7-EJQ#CoiU*n~|Gdt+~ieX%dZ{@5SlAb8?#2|Y9f@fH4BLL3Uu"
    "-7TQEwt+Ythx6xecmnr?p4%ScD0m9@gdW@x;?D3S?g>4)EAoZj+zsMb91C$gj)yoAr@+%y58MM{=-UwY!~GzJ9u9F9&VqO(9*I17"
    "Ux%mq9GnaBR6G^6h918V>7k!L4EPef1n|f3V-RnJr+WtdejCK6@F|GT;4>(M`vAZ%;0q9gCxEyH*FbD1&~v~SC=l~C;V5{7K!}4#"
    "5b^-e5Q<uZcZfnE;2}By-jQ?#JeouU-i>qv96SXI;JyOlKBNy&Mw8KS?Hn=(`GM!S3k8Drs6bxeKki2ie8?h1z>hqDbl^)CBL%$4"
    "5_nQwN|plON6Dj5&T_IG@;^nMLLuN`UP7VZW!57P@H8(Y48G=7#K7OYhD_jd-hlWm`W6ZX&+`t@H_=THSJFy|->2_G{txH}C<r{!"
    "hfu;t^dl4i9%(D`0<W|U8NoAsiduqq+Kvq1p>_bilkNokGx`~70p99!<O?3_3*-Y{>q|tybL~bt@LqcW|B8ME_}BDnq<|;ei}c{l"
    "_5r@1?g#uE`VHU*=mEeF)59Ri5qbns@Nho>ev}>s{5U-h@kx3TB&niR5MQR3ktcY*D<H#FdKK`$=wE<eqt^hxPOl>a(=$D44IVKR"
    "8Ne$>Ab;?TQGj<+IzikS{Gtzdk!!*)>V#+X5}r{fJfoNJj5^^NRo|!+p3zHqMxF4CUcxi#glF^;o>3<}qnGfEI^h|;glE(V&*&vQ"
    "qfU56FX0(=!ZUgapGZ&_IP}6Z60xGEUie3XV&TvWFG<A8!Fu5<2}*=RFT9~nctbBV84iN-;LxLdI0%{whaOFXgNU_f^<w>9f{NhK"
    "3$NE&c)ixbLlNPj^k@qlMEEHp{FGk!DI)xoUic{@{FGk!DI)xoUic{@{FEMj0e*@IKcyFbiU>cYNBiI)=o|6t6Zcs}_$)p89u9&I"
    "!=XpN!Qq3B!4Zm%!{LKYz!8dmNBlkUNjO5$DL8yk6&#`H3>-e_EF7W2-<gEJ3l=`kBz#=3^l^W|;U_)a-*EUze^(2KpY(eC2Vp<y"
    "`(O|Nxat8FtN^b1K?61bu6jdH><PH)6Pw{?fUBOdIffCL^p62BUh~s<$spVUw?J)#uM85tG6=WEt%1TlW{~ulZE;)ho~qw$huiV@"
    "m%@8S;z<4;Q~1yhxC4KmDLiQ>+=;)}ys1C+5dPFd_)`zzPd$V`^$`A4^`uyMQY<`a2rj`TfS2Jih`CqA!mEY|uZsDarKpwgtr)+B"
    "--7rZyb0nRcn8qAho!>91_%#Jg@>iW!&2d4sqnCjP(s1SaX-t5j_3gA-j)e(%Y?V3!rO+BcBCDg<vuq+_}mcTa|49W4G}&!fTWV1"
    "$eZ*gy&>j4H$cq!@Fvqp8TixLWHxFg{4XJM$y}rtUKo>kWFAoNCU*m6KA8^`?w3u%FH_-{b;2)ukO#?waF+XJBK$HVkCVrt<Yi<T"
    "@*z)<Cx93C(I(-e1L!OC74T@>|5D+9sqnv4_+LV|&@JFSKc*ieZ{c}Ox8Qk$G@iGa@Vq+Vc|C;Z)d|n*A$%?t-WCf#i-n&h!p}0{"
    "XNmB$jQ&V}1pFuZ6Xf}s{tWmp^cTQ?rN09H8~qLNWAqr{+#@r3f}Q~UcltZfRquR?o&s;K`sma2G~j3HS%}Zka}fVQ|A6>U`X|Jf"
    "=p~46#gBV157bI{bH3JGE2P}er}NRRb3O;(_+%BNeOxn1bnu{l)kPsH#m7@zL&4ws!zfQU0G|>GpO<ix$iu|%XRX0=tJK{p^bM47"
    "w1jIK%kBH3gjZGAypx2b;=ZHG%+n9mOD_{?y(}vlM##O94Gk7KQ1itSR;kc$lM4NpNw`hIY83`B30u3K1DdOR0xS}a5Zqll47gL1"
    "RuF1^!2NvKGWYXcsx@iQZ`a4%)7`jao}g)h?|}9J8t#toa?MoY_ceYmL{QTna9`{V<MUKB3GP?7!!zkDGzFeX9|LR|jJ+QabIcxr"
    "r_C)e*4~OPLFx*4xZl9T^#X6np9VXK6`(tbXTmPxsW4hR7shZ8hvT?!1Fu+y%i$Sv9y}MOaIc2V_)+{gw&0a;Sn-?S*KGK0ya`I;"
    "PmBZc=lClqaW5QM_#1o#N<E5y!V~auI41J7jiGe@Oqt8Q9nKR^mQ%R51CMGa6i)*`r^nNYKMBG!xIe>l_$U$2<)cJA54=}zJfCEd"
    "QFtNuSoi_HjxBx+Jl2zV8I1R?<BiOR`49#AL^#nwZ-^q^&<~=CAJ;Kz0ea=XGekn*x{QMWPgAwK6(hv2@!n8-Uf}Przac)wz<%uU"
    "N;48{`qgw&U#_34uh1{jPee#RMPKBE+H?Oa?n?ig>n56h&@a(1GcGhfWPHr{<W1oj$iGovSs$9JO&9em_0Q|q>0kZ-jt?*mG4wUq"
    "IL$?u=iKDkqTg<O#rURilX0_vT3ib+7_aIN>VMFGq2J4)GwsPdjrw2pC;zXYzFL1#e@$<9LX+O)ZD0nY3x=5@4Xq4qZw3uMhCq>y"
    "Go=_h7@`dchVD+C7zUb#{9D|!t!D>AiD9N;m|?UNzbWkQ*|$CoA;TRICK;we%*&I|d7j&vVW(lYVV>b$!(ziDrgGC<!*atjO~NIn"
    "Wro)c?=%GsYYgjMIH#{Oy=wf*c%VMy!SI1$tLHG!(SrYe!*@5sn>>Gq=cIpAPJP_8#kAe<qv4q83)5ahmEn9-&~VxCH#|1!JWD)h"
    "8a<88Zw5^VO+VZSdfGe()(^&Dgm`G|oGZ`I#uLU>#uw`c&v~Br@?i1@80gu`bj@VHX&7l5@5GI*jqP|JHEuKRY7lBn#2Gw&JX`Vd"
    "8x8WDv6C^zco-p*zo`We#w24;Qx}k_UNBmW{f&c-BTT(b=|Yx9f@id6Lj7PIYrIq7TqjQ2WY8T1j+>^Kii`!uQd5O#ky}`4dR`lh"
    "vyJlwzR^_a44#WUA89m9)!@92P(POs=565gU7#<af2YkunL-!PzeSzE*K@gruLQkwUnFz~eNxB{eT~b?ZItuk{Yl6O<+;j&ek<$%"
    "d@FBr?jL#EaK9yV?u6i<gs#Ca2^~A3l!f!;WpRBu`PS#h<=}n9bGhd;E(m?XbB*VEZp)rKJ$Jk6RIhIJp{uSOI_*f-+XcBF<L!Dg"
    "DD~rl+z(8>1ql7q^8?SV4IuA7+V+Ne@;bVO*FE16dFuzzfi}R?!fU#L5LfW=2d&^^5n@$3Ks-d?AM5Uf_*H@X3VJY%QZWe;cnBXy"
    "l3#SwAU?(E_%f&C%OX#xz)uVOAm>633Or9-o5yh^@}tWzcExmrt`E?W1IFa!XL0S90@sQB{xFupSf}d=_*8N2X+du$WT+K*EvK`w"
    "TxNEM;8h~%(|GyhJ5Hw`>e6^DYV@+mbGL~1=pKUj4v~MBIJ-sH7vjxAhEak(O5l2ddkMZPcxmJVk-v?gcM!O@kbk=<xv!x27W4x`"
    "pWg^PR?uU49@?Daw7JN?ROsq{fk%owk%Cu%zyn17af%7bzpDEI;sHV%zi?^MR(m4k8O&Rg3>Gc&I?scy2|QT$f|zy3OL$wfIN#5n"
    "x28eFoU+`W4|q3TKItXod_~8<$#_N7{Wc-P07s3GhjR%K^fe;S501Ye?l1CWiacFJo=$c%#G;NcCZ-^Rk--xznX9`E;*p|+Y*Fhk"
    "M7&!_dqtcbDD-f<t_Q@+(O8Jv3%W1r2YK|u9twm8uJhW_xjNuQMVrz`MUCzeC49%}WWT_B38~@*euv;VL*dV)r$pT+ikvw@hLt=g"
    "x{A0qibPwN3ysBz65@p9lZ2g2=DNZu%9jv-CiM2GDEUz#$toe$GlJt3QGTw#*9iPgk$;-VKTXgRMfoYB%pgw3LE_2nAJNJ+3V(jP"
    "E^_V=Qtc2W^buF}7ZQFVG`305ZJds;3jA5YQGA6$Dh0<)qSeyb72dN%UGn%dBIuc)%@;Y7rN+2C*SW5+uqg76pxcG6Y6RUOaZdlj"
    "F%e=aaBtB@{7o+3HLtbn%NWG_wfYpqdui=!_UB#sT8JlW?YA?E{IaGMgtibmh-Xvhvs9x`QE-hXa0~{X?RZXIKF=xQcXS`}oVwmT"
    "r_e0_p5{S-0qAM`19_Qj;QM{hG-{>&=vp?KEoKj~N7!;!#m+0u6ko+p36NKP4A4N6Xb;+prqdT#UzX0svNQ1f91LgmI1_y#e(xE9"
    "`oNLFui|@?P%qY+En_dTSJ+9lB*#>~w-b3y>`&s{m*h*bm+Ys_#7-Tlk_X>+V*!1RuBI=5Y`uY_1$gded)Wc@9Xlg-7pReCZUopy"
    ")QRth!goU9`=IchPj-{9s6TB@yFo4cfh2sNgzan>`+@z;j<J)PdJ@zLYU1ly<v1peo#NowVaH-PR>_0^TINgElJ#PDl|AHZvX6X2"
    "!)XV;w+BmNZ?bn-CA%gi+sofNuxPn|!;5UKr1RecJGgdi;kwZ7)8f>JkCdHjMd-s-KCgpQ7rZW7ZIlBH)@Xz4ppU43v}lX9LJOky"
    ">{^5RuY?-^28Xu(JGll>YsX%GG+BSE(7;r+u2L5MrpH^_jTu_CetVt~-}Uh?srav#{EZUD<46d}6klF3h$o>T{L3s(<-S$CLkgDP"
    "aVerFuY)+!RbQu7dr7Y99xwd_*Ve*rM}y_6mc9&ZUDzgA{27fcIQg`ee003`@;b5}te4m|m2-3MzO%ut9qaG8(_mj6Xjk5<Tw~od"
    "7SHAECt8{B5mRUR(JoyrtFt1}f{j}OZ&#>`u!w7{ra_$|Wt}`k9|dWh`{=Nb*(X4|<A1E1PouT#1Fi3DiN@-f^nYB-F0z(zXG12a"
    "%LcZh{;ne2*7%M{w5#i?wwkMSyv8h_eaJpi`1@NAs7<=YZk^Y(&|E|Cc+x`JWPMxJyKL2I;m#b<G6#Q0%D9dZ;`&2`bq8xRvMr4N"
    "e(&r9YQH+&h(vrw1%qR@V=X_p%|gx98uEKiFvOG4BZB@tIm-8K;=K&o`dfs=m!+|kQ4@-TzT<_uLtD;3J?JbLZM?{LEJ7Qgz1E@E"
    "SSZUv??NvsL)H8{QmkjQ6>qG5yUAzA@f!1<1NS3T>wx<g_OV|E{Dgzg94K_0z-y?5_E&7W|JUBP$N5-%kI&3GGtaZzx-G436H7>v"
    "kccGLO+u0+Np2x++vb)eN|9U0Ew;@qB*`r#$t6M(a#@ljx(G==LTlgq{+@I8{eFA9)Te&0*YCg2&g(hv*?HzUb7tnunRA|*InNwu"
    "1}&itw8v#WLKm;O*T8EIsa`j)7xeIEhQdm3lefz|4t-&Oza00$D=-|7`&lpsCPF66fH^+;v3@zfD$Iu^u)@!9D_{+5fGvJG?1<gy"
    "-fTGqb-<UE1UO3JB$d^iR|2Ab+d>ZH*m-Es$NUtEU=c43lQ0>}QmEja^3Guuyq&Pt#s+q%U5t&fIkv)9KH8d&{;+M{ug{AJRVmb="
    "5X&@R8ur3|_#zI$k;36qaHiki?@xU@7Z(zLuXJ(YK=jAC6~ytIh~IZ{jqxCHJJlFZ`G@=?#P7L&hD94o{G1?HF?-sUvgK?=Tb0YV"
    "HT_cZTZh^>(>Ad!Y-`)jcDCJZdQ_~B?QaKB7)oK39nURcGwd|4t)1<qd1-c@mqs;P9IlaFZkPM9)E~yKvg_?;yWM8l{q~SOVzccD"
    "q9EHT&d2#(yo9_O<;CJ%qATuJcr*Rw{wjaHzuDjJXZicNM*ay`+Ld>eTs2qA)pLzpGuP6Qo#VQ=RM*4xbpzZhZnzucCb~>F!_9H?"
    "-4el+?$)>sZj0OD_PV3)fct^qNq5HOc*gU+{9X~SikIY7@zG26%2K=nT~tf&b_%tL*BVpc|65UL>vbf)>qa&2C83}9qBq1F>5cU!"
    "c~dCN^b2}(DJ-P0jKU`3%TFn6qOg_1E^nWA(EG_d&V1tK3J)as#fbX~%5N#+(25kQ`Za|wQv4=<Yrh3u?flMucR$_lLmV;4AL@_t"
    "$NL!+runn|dH&)nwHJ-4ZNb;rN(_=kq)r6hVNEyCfZ|7kY;8^tOeQ!kNcx*z9b|2^N#Iq<(~#ie!0nWh99T}U3qy52@G-@&5%{3M"
    "bpk5{S*~r%q48^$2A<&b++2$9JpVJriv^prjU6mV@wD6k+e-|IhFd9pR4%XLcFgTh@wan!v+W%uDX2H+4kkD-XDaK+IqL|PIL{}^"
    "rstHQJRb)N5&VE5tPPBz_`;kStmOyU(ij^oBxPkwS=oH%olA#L1m4W}VMwqr(Xd^pDjsBwe{;?>fe&#_b9?X#GgGCV#0TUKp}Ri>"
    "h+6Y`fTW~J2$E)@zYpdkm=GXK%sdw$xvszF*3j#MY|TC$xP#v*1WHS*iZvpwYNS=m3+yOxmq07+xkuoa0V>_>InPgR$>tW@oAWEB"
    "cV-B0FwOdNF2yVhmZy|$Tq77La1le(CCEMzP6cTehZ#A%n`L?q@6mcYXAh?{)JXzc30%(*-VzLx8S08$7s!<M>=k4SIWAa|t<aop"
    "1gGR|r}SCOOZtI8Z=s6YGez3u^I#cinfuw&3-Ei5@!VqOqrgr44n^YK0!8Vm{Ve~XL7<D2&haJ8MUW!AlrGqo2A&kyn=NOdt$C2G"
    "zEVsN(V0T<R+&d82m5f&U@3w%0^E1k1*;OgF_<K@al73REJ3hkE?If{;av9rP&W9Wq*oMv;5QfLIS<+PC)g?u7Uw+(+yW|F%IYe;"
    "yez;NG6THQ`deTg#VZG9$tWP5R@awt@td?>g&@t}Ff~9{2)q+m#4{b|)cqK$l>!e3-ldf11b)Y5>43EV=wPzI>nP6w!TD_{oq70("
    "r2HiGBr!CT0}BZ5&Y48;vz!Ssrnt4gkd$kAjOfp#*QUy--yC!@_In5%BJ}h4S|EHL<hu~VkkSha4>N}p<8eeOiDKm{N$2<}DQlwO"
    "&t_<*OI>~t{+T5-bYZHfcAWDO!SlAHzr>Kz*;?)_V|ko#^3p(O8SjK&KhFHDPf8066J8x7{E#AedIuWu8w!ThYuqwBbAA%(bd)W8"
    "DY25k)&iFV#<KKa%<50ce_mShYoUL?)H*Rpx}9kmsKUBgpa}0Pk+Hc*xO$P)dfRz^o3rEmFVdSlmg59g6__sYfJo8RGP(;0tS+#p"
    "!0#E72F5!}Tj{o>b$R0FLz!JBi?p%5W*?>OH$SRabHp4|MZ~K|qImDPMxJCpC-e2b%XC=QKD*PEPFEkg`qMRtF7|XWimvf=@!Jq8"
    "OU<Th9$ky+;&*zh=;D3$o9Wt4R~B9S={iIg?_fVc*J--4MLpH}4`lx*=kRxaKghd0^h#v8eKYcy>I%%;?}11^WZC`@1UU|05^M_8"
    "Q~GW=%X|o*@d$#GlEU`%UigaQ)sSSJM%cn58W;oFzC6poT7nH>zr1~$DQ|*C&{N&8CCh4DLhX}8fp@j>PF~)f%R6y9Qs5nTaq=FR"
    "C3;z}n55L>w^iOkiWisnu7%tu6pt4>Z;96@^3-&GO6{^MBPkh<ZGo-!qey?gDE?^vO@A7)NJQrrZM(8)+ciYnt|{8~bkVlwh_*df"
    "wC%;BZ66bD+Y@cu|6k8@&+DmB2U7ebXaX&uHME1yb_#Tdbm&7C<{%gfqi{t`&6pGz4;e5GX2U#K9J3jg!zx%0n_)X-!G1UdN8kjU"
    "hHNsP9LB{a#+Jr-OvK_?IyN&l6U$>ItY&LtEwZy3VKZ!rZLmFd!Bp&leQ^N3g2QnPPQ*;IS!eji$!eXCOI#MNA)9p#uHav{8Mjc_"
    "L18ahuRoCOdJ@l&-D<4w4%z$^ir6A<zdICLJhr$^vPrI{t7((n5nGl*1qxN{?Y6dUU>n=!wv}ybJKAnG&GxeW?2C4Y9cjnfNp^~z"
    ">Gklsczx|$yU;H52E=CCWp<_g)NZm{?Jm2|9<)E%<Mxz2XLB98SQpD{W?q~t=o0)Pu9z$3%DIZJDg`Rv)p2#aHeMT-;+nV?uC;3y"
    "y}IT)yY4PM_JHf-`ny4Hs2k<Ry9_tY&35zLVhYRMD!1NkcH3Q6xMuDMg%cD`yKGN+&WrQny+p6LSK2G@Rr0ENwY+*>Bd?j)k^+_N"
    "wWr#oQl0uz7(n3_Z@4$cn;4tvWk%B?tJ!;F4|p@YIo^D4iMPUA<8AP^cssnk-U06i@2GduJLBc}#`pdFei1*(Pxj0D75pmx?S5^)"
    "f#29~?zi&W`W<BtN_bDoNPld2{{-)y;C&O}y%7FE*|`wjyKv6W<(&!?LVFOx`w#N=5>RLn(>kUdh0ZbEW71_80I&ATdOxq}^O}9k"
    "JXx_{9<wUED$Xn7(W~CPVom&6oL7k{@cM4G*jnNBTV9Wi?ZPXryrO#1s^}#vqv7^qpI1OSr~2LTNc-3hVXea@us<u@#=3{4kqpnn"
    "d7g{$P1de$GoELWb&skzR^Fbo4nGh-Aoz@{p|pF;Zcy6$6*CDQvlA)(gyVIQ(~jrdX~?$2G91Kj(vd6$eTQws8jHY<3=If;MpD}I"
    "`xiZ1;ChBe2~3leaxh+L47fqOx?`JCdN#_N79?$7&q3Zd`U#R=N@M>Vubsd#O1TSiSo>u;0-qx57;EhSkttMb9pfkuY_a2|*3;OQ"
    "!413?WglkwW%IG-&oa)`bgUiKb;Vh$vDpHttxOH~lE6*`ACnc1!`=-92jenc?ZXum9|g~HJ1{gB`cb>RYYXri4@0wt<|?u~WJT>}"
    "$F^Ilqgq&JA0gNoPYTUlg=UhQ7CqK!>mjc!97fi?UvO*#PVh*>G)*nb)(+kh*0tb%X@MiGy}%So8H2pO^$tI)6}O@8Y40Og8&C5Z"
    "8?Str40|g>ByKV1EcfOK?=kKdY2nqvGaF=$q@-=jD}`8=;>#_!=W-+qMZa&!-qB0!&8%4gYgwz=%b6aDYzr*LyVxGI9i?6je_?1!"
    "3LGaXb8I}9%g`hXY%6e$q|daxqJz@EeWYF;ko$D3D<?d_t63}XQ{t8lUIn&{7+U9@qV$2dOZuJXt?S$$)NZfgjRXfX)SDTbJ|#FS"
    "GKBSZB=2%%4$)0{l}<OY-xB7N+zWP`BfioLJ+>U<9qYHLJUR%{Olh9N8Nv^op6GEqziPQhUbc@CEMr+?ENh8FaJOwGkg(wz8A0_O"
    "^Y&bxam_^FwXOwTHP$fsEQW3_bw3Zh&X>)7WJVyr85k(>8q&*MkvJ1xH^i|}*pS^}-f&lQ?*sGFEapR)$~>bpeYW`a*<99{na`;Q"
    "OAF-szH3)=Zwgf(*xKBKmhG>b;0Ly+fM@HPhFfg8jHyJ+Hc>IlyS9I}?4z$MmJmK<pL-Q8>)w?GrdYP}?iN^<z1Znnf%;CDLe?j4"
    "6j&MqT$aG4Se<zOKOS>_j(e8vIPVdDE8?{ki7|}%lc755Vnn|2TZrEU&sk(EudZcI?#R5YPKnNUoFx@$V>Dh!n>fT&$#_YFUxdd9"
    ">Qv#1@vN_y@}jk@act4t>xzop;9c0`8B*OFi}YYv2>;}MWC(+Jtih|yx5S8S0aa(Hg0jw9nW3r48kMPxT}0|m6{(vkDV<~`b(cus"
    "FGWM*79NE2m_lA@(vLAE`mAGXeI@s-o+L77JoBNR#Lz7O;xzX$>uNBZcVWA+b`8NvEW@FPNb&$ndy?lQ?Mc%i=$*1}iEJkcgX8Uc"
    "+^3FhtDh|QNEP9hTZD6d5zYH3x2LWalK-qnK88bCa!QS!VE=?>maD|}qy2*5^_C@7N1IOgvt3UbQ-kgMY@Koc8qZD;Y5x$nv$X0W"
    "m&V=~E!7%kG8e&oB>hsi=CNZMVlmcAg@#r_!x?1j^`y)coiQKpuSd4^I!Szl#7AOff-}&FROI&zRgt|u&c`fDpDioO1MwKIB_nft"
    "Z)7go#82sUSdmg<;W6Idz@tDvBm6U2IA^WEfbi0j5}zczv>Cn;IWtw{48u%@p?CLHRlAGc-T$3k_>bSkhioUdnaYL&pa0?i+2$d+"
    "3L}CTwvKfDpo-W+FNqyJB(NZo^1QrrxKrK%=B;tp)OG%)b@V^GhArA8RZZ0*JGGH&rdp~ts=ex>QdJMtR}E0FsNrginy50>3^hm1"
    "S4-3iwMK1FTX<KJJIByV;5{VXIM(Sr_F$Udp5hV7Gn;;k$2ZM0te2H>86uVWq<1Bo%Cg7fcQDnwZv2#M!0-7y(!$hk%U)E=+ZR}l"
    "T3!YI)-B>Z9-r8$YR`!ry`IXg@9{h4h91A6>}F}cHAUUh2uCEc^&Q2<|D01%#j1krGl^*puzahN%l-wA1(@Hu<@OEx9@R6!zsUD!"
    "bMZYoQhbk&6yKxsBA!JHhxTSz;$ctuDn?zU@=<CLIpbbbPPr$kYk7aigDn~)^BN&N6(hb-J;_~|@(JGtWp_v<Jw9?LT-H_MJ(NrG"
    "sSGZmsQCM=sJyyu8YZjl^;@(gn9`zdvTEM+z9z{ky;<E>$!biC`<f=Jg)Lj$o6LMonDR$qii^UPM=R&ZcS(-?QRQ9feu4jTzu<ql"
    "U+9wiaZ&eUFRE>^PE~q#Qgb_XNbRK-@^?4XGJ&fEuJ4@sL|3)7bK28Ssa@>KU+rU;!RjD?OGO=}n;q0ifoBBfrl$3NN<04Si;fc*"
    "FECMHae<}z(<{0>W$d9VvD;x?tp`1<YxN`=bUk)ItQ+<0S*fya#(sx&YyJ$eZWrY(wwTlgWrt4QnlH$Id8@y10*eStkbCSEHjlIN"
    ")_?PQo;@WfISF%>q!thu6FxDNcV329b_M3GMi&)$wZQxWuMwCp<i(cXSzR9@RMY6m^J7~^H8G2EJ6X^Dz3lwODcqjFRsQbzN9A9h"
    "|8#-a0!<2xDlnr!R)KST6|7QdT70p>v4vX}Nhs1cp-;l>ge^t$7fnrUo7gXLf5dOC(UsH$@za~vqXk3!eI1S4l2q~ys=TV8Zc&xh"
    "t?D*aUDZ%`s5{kNG~OGM9J`k!+5IHT9wKS>D9vOYR44Vg>PoUcRi&wCR8Q4gJ*%Em&#M>IK=qP(Sq)aNs$pt`dQFX1V@d8$RFg>N"
    "O(DrYL(Nq0sJSHfmy+E7Sbd^atF>yK`b=#k*}p|?rBSj&?IQWVSM8%2;D9<vbHESkCz=J0(JXLMol<|OvosF`SOL&h$LKg+K*#H="
    "b)rtv#dL9<tV`+Ax~wjz%j*idqOPQ?=&CwJKc|Q48G5e%UY|8rnTDo`dB8kkx|)9G1@n?RuKt4wm}GCXRsQGQ_g{JUy})I0)b|kK"
    "Fem5HuF)xf%V*F24WC`$vZo__7Ur_S#Bu+W%fdYNNr=n-A9(Bnm;4iMqxN_?%Hv2aeW#o=YbfW;F84f=E@#X7U%@Z!Xgx;1uE*<1"
    "dVyZ7KhR6`QoTyA)@$@ey-9zrH|sC-7X78(s=v}Z^iI7?@77s*ul`zpqxb7?<&+tpF}u`j355KX6fswe?~>9HPbD?T_PfK>GPTWv"
    "rj>cfv^GzgRP&TcGf$gz)5G*M&zk{ekQrwt*d%+cEhheGOW0&v@`|2CE^tR9;%6lJnO|m{q9lP!kfbc5%Bec4zDiN|s3z(@)j~a}"
    "TC2y@EYgtPQy-{h>LYbdomaUUw9~OVpDw5i>x3vwJWivrT|PQ5$Nw;u(EbYJGCV3@p%MC5qcWPZ6_F9SGBhUt$%vHt(1;AxC_JX}"
    "YWDXdliG4R$)=0tQl3=0l9!%n`5|)P5-D&wkKX;4{CQ>WjONXM!<qlz`10RzCCMW+eat}fEbNKQ<m}0&6t!qQ(Hc630_mDmx3Bb0"
    "$P$0^M*e5-lV9nt6i^*^Dg#+`m*;USUoy!18bRK72=cxkkoV01op&x)e)BxqL+F2>Eav$n9n(pQ%_AOLLlP^8_@tn&r(5bSB$qRE"
    "7PVF^wNXV=$22xW%tG_2*$)m9p)s_CcF+xaKqhR3y>JMQLoOD?QrH0d;53|zOK>Y5#G}+gDYmukVKb@LtYIb*7nP;fh@p<C$sRiN"
    "^X$_{f5;v>i2Ab15dG|PBqQX{-*EjD!Ys+lX%!=B??~FknClAWFXheyf_WQbCVPu94~<~%7QyoF6|nRZEW72-D}rUG&^KJL3>Pe7"
    ")xvv{^L@#gXXm~lDGM&7z#>WcKvFJPDep?^Qcg8e28|xVPIWFA+OJ)n<V!X9P=V=0w62o;dj-n|p=qDcv{PsrDKtgx_U1G6l%Kyq"
    "@jRcQr~C({B@Rg`+y-Ao+F-fFfcS!2;Tw5!g-|x?LS0G1aQez{PrxdPT}tno5WRm&?w>f1Mk)UYm#>Qmy<;w;_o(DQCG;Mb{3nFo"
    "lR|G^ORkf<Yb7N_t-e;C`%KCyA?+B2RhN;wr{(TVg7u7GJ$C`CzD4qEyqphoHMz4{o~|!XZ;?7YD0O%>%uV{vNK4KRw~p=*Nt+{S"
    "(Nt~XdwPpt+$9)y2*weD@nRYV2n}0>hCE)}E;Yz|VpxQRMUnF6MtUeKiVNonp7|G2^w*NIFe=YtNm+6+r|J`ux=i?CFjJs&r1dVQ"
    "Gbp*fmRwfoWIkGJ5`@mzF6-}aCI64oqu)vX@1<Uc!~AKkj@0O*X#O;n<;jnwq|q1n)6|soPa?HneR+?XRLS$RJew}1{=%i&VnXHX"
    "mr;34^8ZJu{8jS*CRF|&#g*&j?x)dQX-mj+JWijtB`@Vlo5z)Z$ldaS^{in1^8!{|LGo-0)#f&_6<F(FuM1sBa`z#PVS>!PE7T^^"
    "2zHY$@IB4`XS64?`}H)N-$pYo&#~#E_bs5gb0f`=du3kCHI7gH)7)2sX1gcNGa;Y<H$}}`u|&^UGfw83pG~c(Z<M%@b;%z79#N0d"
    "j6UYFyBeeB8&xNSllntvu=i!6g}<${F)B~7s61~<p1nGg^6ZrpGn1lnmKQ%63Dm31`;#fpB#Du{GY<;)+#iZDmcypTWz-ophJD0D"
    ">ROye#Bj1lX6kwRPm|BwZJLoi@~C-2zHJjncU~1+C2XnO%a%&CWg-|}4OujKx$dQW;arSicog<~2!9xRgtA~e*#~}KL`w+o0#6UU"
    "ZQ%G-dYFD&zo*~V=S-YQF-=Wd(~Z~PB9zopv7tPFl_QCA4AIl{9Q}tWWa`rl-`;fRZ~0LA;EU=Rravb1<P!A|4#N@n8ji--aRR=9"
    "Q*k=JgYV-aT*~|5`J@1@#n13_{1U&y-S{<rYgXa+_#^&;zvAzB7SCH{jYY5!gC+20D1;>;0g~`GtO3b*CtMF@;0C+{%0oq{f|c<u"
    "xE*Ri9efz;LkivvP2mA-ijD9dXbo-gF?<v|;N#E{JK+=1g*201@GRbsE#XC&0_^SNq0o7Scg&oqGYj+00@7-(baLTiv(kKW>FEWt"
    "!|VhEAM%CHF<cGTz;#d@N<c{{1*M@Zl!F`LW~dCe$=QZG<XjD(YPd&sptO{;4G+O1@F?j|k3oCr0G*&SJPuu<C-jb-dYB&7+9y?Y"
    "9EWe>Owy_r;0O32uEUM^1#ZKgxCg(%@638Uj6dTs{0&dzpBTWdHWoa%3U7hJcmru`#jrY5fJ#smZ^gP$6KX>}d;}XpBe)lu;|+Kp"
    "-V1H;X-I>9FpbycB4ziYvUxZ94B4}Cg>x2Wb<|0VbC`o&tR)RG7ArzLmV%;iEmnh@;1;+Qt6&|d!KZw%4f08r#?XxP#b($T9>(tQ"
    "1oVZez-JPwQxDCJ>Ye}AE8#wg?vcOm1MY#&)Z)FRr7_~+rkeQ4NhF=Tf=Ck5u6SLGQs;+bd=4rUO9;oPE{&-Ezw!CK5T@DkP9m9P"
    "R8_JFTdR(0yhtRP@yvdS9f-tsODu2x`i|p<CD`Fm%0Wr_QBpYf*OL3<8I7^-5{y}bZI9sDE6?teC%y?``$5tf+detnvx}bC!|N^P"
    "8!F{+RL@tWS$3V-1oy%H@D%C!&%yIp7H`5d?1>rp7QT(M@Lhb*#_*TGDDP^s9-2XO>c=$d$$r$cH(+;snt10;;+~nrKXa|MvGNTs"
    "k7%!?x~t<fFU{8n<(pw5<Ma@bPrTO^h@VblAn%@u3(3H|d+}73$OlMaIRI%?)*W~!-c9AP<oOlPQb}RC*)JqF`N=BgbK=38SPiRV"
    "9jr^%N<-qnu{6FyG!mCDAU^+qIQ>K7^>xJU8;Re)AdcTgJik-8{u?}i-x1#*CeHtvc>fspzR-J)#vh-uGc0>9)Jx8LDw-*&2g4;%"
    "{6;mOWLj;g1NEpTjYL*WgBdUrZ;|@kMHJR23LBBsV|hE8WbIUu1FK1r{!Fs;7}fPRD)YQ8Xya`W;>inT){K-HFTE2Fh5xFDq-U5P"
    "R*CF<7N5Y^SvrTXjf%8>aXGEm5qgoFew3tcCwx34^-02Gz^c#_8IdPSNS&!Qi25HR{1u*o3kYRIkx;|Am?G)<5KR~I%U9Sg%1?PO"
    "$|dtJ*{B;K6`sK|SRS9k9yl2@t<O7h=-wqyN9uk-1~e0$r$UsKMw$hdumuPXvxNwbu!RYZj>?fCISNXSc*#*jaxfoUEElqb_gks{"
    "BvF>DPsI;me6;PPYGGd<&HTkZlZEU7ZV$e|qZSA9sKu9fG~>%G1&}mx^S#g^vH<%~OEV{)H#6zZAv24mh9Mi-{B*Izz~`il0fP5M"
    "!8=Isz9M*s2ws+K4@Tt9>_}`*IL2QKl$d9l)13Ob%#b_re3XvCUmhG~&cQ?;(eN6Kg9%Z0Nyflrc%9PUgjZn#-5mkLU@*mpQS3Fk"
    "L-{Gkn=qJV%;j2%Ic`pvljf8;ZO)i;Cfnqg+>7+FDk{PJYJM}noBx<U%vtlNId1|c2t!~f42O|021dhJ7!Q-+4aflY0G4nioKZB5"
    "3Q;wY=~C+d0LRCx6a"
)

_VAZIRMATN_BOLD_B85 = (
    "c-q9h2Y3`W6EG}kckf&P<4&`2!QJ5A!3Bdm*x-&kE*K2P4P$JIE4}yLTY%6pp#&0Y5=elA8Uolr2%!@Q3HWaB8}03#4RPN0f1m&P"
    "p6@QQc4uctqtVQ0M$!?45kfks8ZoFSbilxn?L9UhLAbC3LU>1LOmyt!rGsq|9{UACaSKCZ<NGgPbb33&XQB}5F*rKb$#tY>(mBAb"
    "04kZ;W3r02{xC)xA){RgN#BjgDlGzdXQ0PItubQsguIMU#{h)vx*)8TpP!qRV?4Ew2RxHO@uYyxeKc1BJ$Jb8l|QDeV$&CTW^jKK"
    "A%m-<$7W|motS+MAyc5QHF``|MG=>X-oW!Dz&9(*8k4)a?&uhV-Kr6iBovJ;E!$_c^&P@K@V>i!QAuu5zGQX-yuTUnrHJ<39G#6B"
    ";J7VAr|+ML(LnTbWs>|Yt?%A^w5sJrOKAs9jZ(msAcB-1cu&K<<sd>G(pp}~VmoLGl-hha4+??5i;)pZgEv2Z&cQv)ZY9Uz3UO}S"
    "3Lt5!teG1qkLa~Uu101|wenJ6&kR0jJwgh(k_V0DoB@D?%-|{OE6JlMh-GG@9HFU9BxQFhc&-4&OKXut5~H}Ps@p#M|9h>v|DWFL"
    "j%wL4D2MBd64*Kvh~>bqc>S-n8@y8n@3^6AsCBs^NSiHFEaYw@BX%mZUyW*+pW*pJH1z-WHMbGfu-8xyg{k1`XChzhGL*~`6vF1f"
    "^Rw`*3}vvJPz0^pUbn3UnQR4`*P%Xz%%HE{s(X@%mXgkByyOyE$~{BlRre%OahY^h?1p+b)U%=93H1!|c^TXvgZt%BUxWGpz`Fw6"
    "2JZL6{d~3p*)w;Lg{tO^P%Y<x>eyW10j_Dy#z7yBw5g9N{$d|N`4q0I%aI9l8EHr{s+CAlj>dMNxdmulQ}(azHE~0;$X6(eeT35R"
    "4aEhpf!Y6t`_Xkh=*3ACApH_$N#>#e)%}01*TWcn3d=<K>}42-T9hW-t7_GATWEJYv|Eqj;J!a+2KQAc``>EzIU2}DBENsDxdmvD"
    "8b-^X$c~Lg=KrW^X+jOGKC~Tz#<2@PcWB@L+x5RaKY+&lPjo)L_5~ZBrr@OrS#mt;`END&B||nF5%w*VXt2%yR^LY9tPAq~*E$UK"
    "Z(GP_l#7r&iC#-ip<r6tdQQm)MCTu*!sq&<P~bgLO=B&}C7j|A=)X|VS;YZHUvWzHoT)**IVUuV*@(JJ9Z{G7uSP{ohC)GDw3}=~"
    "&QL6fCz=nX12YeeA_P^FCN!OO09+`{*PtunH7&#%WwC2eF7pOWAlax6|BbBikH`ajU%ez8B{5e(?`NVRYz+!#2O}SLBj}Sc3g)y>"
    "Fk_0UnbYw8HdFzAC6($7F-7Gd11WJrQ`w;?^gotmD4n!GKTe_&))oyGt^vk9N3-d3Ng%4?f>0Is+0p8Erl1*IXSA4If#OL#ngqHy"
    "i3CF*@1P!>59%Q;QWo|%D9zx5F}%MFjRe{uYylbx?L-UL%TR{oGD;>76hFhY55PRx9mo-$dkELdkOwm#nX);GH|#>N2|tBQsM{2-"
    "6Pf{I?hWBWEo+X(Ln#NJngAu4OhKbb0m!Wi+FYS{N^6jd2{Q=!GS^WBV~r|^KFSwrQ#6Lki#RF1gt7|CawywbHwssr*2qJdWT;{T"
    ";IVMOo)`j7pkgr_f{KK46#SJbnnDYE45g8S!gVV70QUya7h1kXdF)~o#O9;PL>HBDjvya>WJb!6spJJ33v&95@`WQ%0Q(x`-y0RP"
    "6VWJIBsIvIov4@(I)+p*kWT{0X#l$ge3C5+6Rww`cqr4EB=AoZ=S%P*^`K{;6sa$YCHdgn>HSs|sD8E#ZD+@#xj=6z(3=7Gw<H5l"
    "wnPslaK}(Sg)wu`Oy)Dtw>rSD6W^mY@H-krE~7dq*6b3L%sl~_fj*N_XpVFr8YcM_=;p$EQ7DO<iZ;W$!AuM4&B#zFnT`Az4>W-B"
    "MPr#D6prtre7pmN;p?a`mZ1SuCgcSwqJ^zQ-caj88A9!YfbNse&;pG;;A49ruaAl!_*1AUeNGCx-W}wz4E2S6xU+pwU+AZ^aJ>vg"
    "0e|UG=fHg^yA$|S>Z#I3{!;uwWiR;wXnqZT9LAB8fX*I59mpZYL(u&W>@?tQ8H`;b(t&sTz`HJR?+J9nC6y?H-ZR%w8R#m+v$Ek_"
    "M^p~aL)lvJKemGY`@sDWp{{~?r@eB!^%{H&2K!(Iy$w=qXKYY~Dkh?SMIAeUoq*2DRC9;GbD(0XFlT~}2=P~#;&&Ls0CuS20ZHUv"
    "5GVe&Fvry+2Ij7=<b{IH9of(>66Pl=Tc9V>+D^xb>Mxmw79!O00>*tJQ-p?st1S^rJd`N{d?E^GN>L=yQ>4S3?!p{KL!oxy&Z9&+"
    "$4hNdJo5lzQ(I->>QFybVdU@(3VEdXkrvH0D3KPeUdkddMA5WxJ>WfBfF?H(=q^-bk(-Kb3{qTT`YN6=I~32zZ;C9YH^34Awh&+n"
    "fO#mMNxQ&%`%$8_FVus<o}Qw?5Wgi-o+z&ZO(@VGnx{adt>B@i`H3%-PEb0C_qtH@;rV4{jc62a3HQH3-IeAuLM{X%h2jGxR$1dw"
    "v@lv|8dr#qkP6V<Li`JxOlx!%3a!JLyJ#4|&A_Ho;Jyib%uu-R#@<7Ya9^gXL0-`S@5Q>JN@gaqC(g);>xYd6`PP9fQ=#Ac70+m&"
    "xh2rgFF_V9if5D;7^7RH4@y;yg@FIH;vv&n@vC}lmO?3l_sgKPbFUgRHlcOg7{~T&VLac%IA$xJNxp{nVGLQ2I~%BY#x7Ql4dp?_"
    "qi}DJ;x!10(Fg>8PzdjB0XV><YXENpyk`XWFqYDkPwwrN<I5ETUn4;Vv!Fc~XSF=wn)_M2zp8{WF0F8hH?k9SLRD^p9s@2TgCgEj"
    "efdXOqpYb8NhTv32|_0StDdUp2sYCh^nkuQPw|8?P&_Ahp&q4pF6|F}ghJ*h`D25q4Jte|x1(I?3-Ap`&`4$m#C?T0|KD^B=CXdA"
    "4O$7;v@C%6JRa)RY$x#Hh3Es-F^EfY;re=eI`@xp_~c&5_h9Z2ayW=@gq#NEX(7LWc~w=@`~l|E(L&w;bET?Q`!MiTLM%>cL97jP"
    "L)NE$ipHx#oZ1m}RMkRU+JsDmcv27Ie8Crj?-XkxkE1cqC$*46QNNoA@dxk)*P}&$*<W2lK0)W!|60>H8vMDshFF~X`Ttf6F|rh~"
    "|ER$uY1n~N5o>Y;iWYd3RDex^YiGFLh?ENuSH!ru3&d!>(QMS-rw-ns@z^>TABas^512=eBWrFv8UXV5;9QU`$S|9Ei)=J{plS^-"
    "$a!y|jdadr@6xpk@F8xBztsL?p&|oxd<*FK_ic1M19W@~==k?49arOzR6HSHDV~06`=9!nwmzn<U-_>(DB3f%kG3{U?VDYRT)EB4"
    "dumIP253W}v?~eC`4lLQc%f9r9u5E0$F#Ne|5U5}&Hw5H$|2?|N1j@fQGACq=ywdn@9Byc<Tr?)kAjZIpeQvg1_g=rAhGTw)+MxN"
    "^2GVrO>vFR$&h=ysQH7r8Sc~6{7r}P03So=YMP^~$Eis1lq?6n`hX8Q2iGs)x?b^I<$Kh4(-r&4QHYuDD)uuv%6UYD9|ZU#fFA_-"
    "qyH~+OMB!0Z+h_Q-16zY5JLpO{W-XA{^z|ATR4MXi-h*_{(1lDT=n1Pu21LNPxa^1xk-patkGaL39hT5EQRv<C-c;P<=jK%t<qaI"
    "3dXn1d_l+Xf7LbinBp4y2+A?VBd8zI9EYyUsA^#;(h((Uct8%?HeRK^7W`}5BAEg{L=W;p>Z{t82*{VWgWsjs;EO*h%Y^tjjJ=E^"
    "#kid2sjkp0U4dnUIE)congL>^_o3!dHIksoaMck_##8V-yby1|d+{r*Al-=<NhZh1dGal}L*6i$VHizDhq07&l;}weCEX=GCBBk="
    "l1NFCBt=pzDU(c)Oq5KP)JUdEW=IxD7D<*$mP=MjHb^#0K9}r~9FiQBoRFNBd?&dqxhA<Q`Cal}nr)_OW@u(=W?^Py=49q<=4R$="
    "*4J!+S((`sv(09^%=VcbHT%+>GuJmaGPf|dHt%DeZb2+07CIJs7KRqxEKDsNEW#`@Epn~Cv%1*AwhU=WZW+@usbxvax|S_1ds_Cj"
    "eAV(x%e|HdEx)%Y<N@+O<TAdDU%;>CAMkH^8Lv>t6$-(BcSL4rz0m*lcn|dd1L-36{~YxHCiEYv``<y*S?s?#^gmD%B^f5kY}5Y+"
    "$#kLrON9QfhyH&i_W!u#E6F*@1<8++U!ec5q{GdSnU<NcnVFfDnLYI1)yzlT|4n9Fq5ntBj(^nu6rul}EObBWe~!?9+!E80(300u"
    "*)qLlE%bj|%iflgEkCu~ZMom_xJ4%S7y4hsm-7qxHT*;VPw2l4`j4US@KFq-aXNe!L4jOM@lbIapqHR*g_6mCp_s)d$>z!C$Y#l="
    "%IajbvTE53$kOK1Y)!UQwwM;UUMia}n@8co-vv;XD6ipa8I&EeEwWYg?!gDu^!eak^Gk%9>zao(k9@GId7=Qze31Mg>4Dw@?g7)>"
    "|K7HyT!fms-u0x<?n|4x+}n3=%RPJ#^2A@d-yH(B^#hc18b>wuYHZioq_GjoGK~g}dW~8Q&~T}zq+U`b(U3qmBhi7<P0|Itk8+3M"
    "18$@hQ^Y_PMvL;pl!;{``j-#P2_HRW7K`<K;qP2!Q9|f5X1RE`n%ND1cQa?0ADQa{<a!$_KQNcuY3n=T??vW^kDzCSzo(#_`&TXx"
    "wz=M`#8!St3|>NPupC#A9vCuU(v@_>vBVsY!l#J|iRPS$CdnnqcpF|v!byMJfZyVgBnaOHOZkFW;W+RucE|yFB7c;F@=y^fhX`pt"
    "T7ovAt>`GahHju+s2M#+@31lMip{Yl?u}D$B2L9aNEvR#9ykGK;vzf=F9*vzfzRWg@HKoB|AwDqo*0u}#F_Yzcv8TbaHgCk*Nbz&"
    "$v6oQ!$a|FybO;ZL-AP77N?UyT#m;OJ$w}3Cl$m4KgQ#T1sO#$u@8O<_H2sth%V8`$4F<QLo$dpGDMn42U$bTX@)rPl(8rXMW8{b"
    "9`t`Q_{L0h7@b2W&?)p2I)k5~OPEFPkpg3Eh2G*rI2e0kZyb;Pa5V0Vb8tPLjB9W$zKFlU-{A{*F_sYyd?_YIgy8YSfE1C@q>zl|"
    "tVj~%3|;U5)B$^;?l=_n!CA;1=aLDe3OVC!<c&*_FD^p~cs3e<r=S>Ihf?r-6pE`+0X~36;{9YInT*EZgQyIDg-Y;AG!y@brs5ya"
    "MEot9j<29vJP}pk@6lX*6)nQo@eQ;L-$HBfFK89Mjn?5iXajzPKEp52LHq{o!++pcC>hT~7l;P>3MP$ji4+|t47yER&^_Xg?m#T_"
    "fcT;(#2@`e`l4TnAE_p_=rzRnFG&J6;Cf(fQi^0`4A$kkV+~S*J8|8x31^0FIBRT&oj6DA#`VE2TyOjUeM2NzN{W#sjzLn~4_zUK"
    "I3EwkX}FSj5|(7)Q}{6UCD+Lf@WDTm+vFG0Ozx8h<PrIeJSM-BXXFKWMgAaf$vg5l`9NfZ2TzR|0^XWsG?)%dN2V)d!t`RSncj>G"
    "<H>k2eoO!p%tSFmnK&k%NnjG06egR=VRD%fOer&tX<()?GniS-9A*Kth*`p{U{*0}m<=q)N^pN1hy$=cK7-HUwRkR`!%E3G;y`+n"
    "KE#pO5qn~bi*X6gU^Vb8d=@_;0eClV!Y_##@#ZXW5Zf6IClFWSEhLQXPAo|r{vF@LNAMcF8n48wSToj~wP0=7e0C%|iXF?YV%M_k"
    "*!AoNb|br)-O6rbx3fFgx9mIiFZOTtJ^O)eVP&kGRd9&I9N`#_<v0#<nJ=)SVJ|yJW$Gr#2XuNXx`=L~hv*fOVGV46&9EbAa4_g^"
    "3eE$*C*zrTDc*=b2acZO_s}PAGJwR8RFY51V6118<zy4tLmo25OgJ+hzIDtzkk3|TKXZclj=9FjfcrkI4{$$@odp~pXRmU)V7qpl"
    "2N%ReaY<YbH<qj7rg00owcHNw5cf6rJ$H-ym3z&}C7Lj^nn@fbLnRfG9g;@LZ<03>h15yvC#{qol3tKDYjo8ZtT9X@PoqR*vc?RJ"
    "B^nzve$jZR*;&&^bGT-q<^;`YnoBe{XnwAFMDvX1WzAnSA8WqVLRuZPx@cKyIcfQ6g=)oWrE87U8mCpGwL$B+);C&Lwccp!YCCK9"
    ")eh56($3c|)1IO|OM992Cha}i$F$FD|D=6S`$GrA4&EJxby(ct^A6`aJn8VRBk9<wW3P^x9Y=Ru)^SV6eI38-_-)5)9h*Bo@A$qG"
    "*GaciNT&&%j&}N6ht=t<(?iEr$6Y5tCsHRtXShzG&TgHfI_GqL)Vb5yuyaJ`MV)`{{HXIEoq1hNU1!~R-TAuT>b})8)w9?0)a$P|"
    "NH1A0S8t2neZ3cYAM_>qy80&icKX@+WA!Wbr|PfJ-=+Vp{#E@Z{iphW8T2#=Hpn$-FxX+xXmHBl2ZNstel>V)AUD)7G%)OG=wRq&"
    "7;G4AIN5Nf;ZnnmhPw@q7@jqf7zG$b8YLQK8;v!pGMZ|%&}h5SDWm(w#JH1jH)CsKS7U$U2;<SlvyHbHpD_N;_`30Z<LAcjyRcn4"
    "cj?~6wM%%H_%2yp#&oIZQr~5Mmmj;_?ecq<w_Ta8`dv-CPV72e{2qbtnXZ?**>s!O?Pj-!-QBx~chBu!+kJlbwcU4gZ|r`d`@0@p"
    "d(7>zqQ_4?9`tx^Vqp?%l4nw3vcP1U$w`wpCJIwSQ!`UXQ!mq4(>bP_Ousd~Yx<_AM$b__$M-xBQB+s6erDljGtC;!elgcFA8bC)"
    "e2e)p^KZ@N7Md0Y7CkNOEj%oOETSw{SZuV|Ve!t=$1=!rh-IqfD9Z}VZI<tPkzPi<qI<3Ab-35*UiYmSD;=vCtNB)kt(vV~TKBT<"
    "Z9Uw2sr9$kSFG>b7}|K)_}iq}RM{-IS#Pt~=D00uTWDKp+h9B2cD3yT+du5Eospf3U8dbUyUliA*xk05+Uwgp+lSi6+o#!=+E>}H"
    "u-|OI*Z#QuH}+TUo9v%C3~{J*XmD8IaKz!P!$XHxj-4EPINCb8I|e#NIVL%dah&dWwl~vTzqeEG(Y>el-q8DY@5jAg_5Qn$X`g^T"
    "Iem)y?CEn1zUTV<=%nM+#VOHgzSB9UADmu0>pPn|$2re*Uh2HTd6)BH7Xud$mmrr~m$@!0Tz0vfbotTcq02KDxoaoao~|ygqg|J}"
    "HoHD|{oBpiEzE7K+j6%%?jG)u?pf}?c{q9u@W}QU@3GtCiKm@spl6<EiRWa`MV_B|e&u<?^RbtPmw}gqm#0^Muf1N^y;<+h-Z9>("
    "-XpwAy|;Pq_de=l@8jtc;S=jK!l%k-uFq1RZ9Wftp834>b@I*jE%2>?@9%yleuMo+`7Q7}>35+o)3<-$lD_-;KJWWyKS@91ezE;3"
    "`fcpDv)_;X<o>q)vHn&5b^bg3zxTi8|Iq)X|AzocfO|k-Kx9B-z^H(dfXaZ{fVlxH1GWb24>%F<UBI<~=78q`?*q9&-9VE-yFib?"
    "puj<a$$`0n#etIoX9O+@+z|MA;E}+yfmZ_W1pXa_f;5792Mq|y3@QrR9Q0d%-~KuM7xcf_UlHsX+&_45@UY;#;IiQA;Mu{;gEt57"
    "4SqWS4X_>HJ|Jd5>VPi?d^^x`pwqzIfyDz)4E%23^?~;Xz8Lr+L=vJGVj5x};u+FEWN^r^ko=Ickm``8P-$p*XnbgW=*cjxFrzSs"
    "Ft4!suoYoj!w!VK2x|%V2oDM$6rLQO8$K)iQ22@P3*k4zo5P<(^oj_Gh>ggLD2tdBu_$77#N~)vkrt8mks~8ZA~#0vjQlzBL6mls"
    "ew1HSa8ymy%&4PL-$vbwY8m7>XvCoUK|2P$9qd0iWboj@DTDI{&mX*c@UFqfqq*pW=;6_Y(Us9tqZdZ6jouO67=0?HM~rQZdrV+V"
    "R7_G#PE1kE#F$wzD`U3CG{&5ZxgPT<=8qVDh}ICJAz4F?4S6%vd+30n4MTs5?HxNd_RH9BW3R<F$3BmJAIHV%#+k&~#d*X9#SMx}"
    "j?0Z(8n-rXYg}X8xwz}`UE*!yOX4TT&y2qt|0Mp8cs@ZZ!6?BZp-+NuLP)~Ug!F__3FQg333C&cCj6RcmFSY#FEKnZJ~1nCOyY#Z"
    "hQtMlYZ5<8Je2r#;`fQS5}zl&PqIvkPO436OlnD%CL1Q3BwHm<8WuO~R!X;&kd)|@#FWgG{FLI92`M!xU#G}ZxzvuS(W!~4i&9so"
    "ZchC=_1n}dskc&_Q-4qWBb86nN;68cNb8g4n--EbG%Y=CR9bmjZQ9(lm1$ek_NSdl`!4Nz+WoW_X&=%h>3Zp=>GtWK>HX6Orw>cd"
    "OD{>EoIW#sY5K<W-RVct&!%5VzmxuZ`kxs%qhm(b466*6jD8v68Sxoe8DlakGU_wtXROZHo^deatBi{oH!~h)yvmSeYGfK@nq@j>"
    "dS?b_MrWpEj>s&{oRT>!b6Mu5%srXMGS6rJlzA`nN#?sOlGQ1zTb6Z}YnFdj_<#5g$x8d^o0nCdbu#PaaEsxChF1^YpRJMYpIx8*"
    "ZT9u-yE)l8g*g*)8gdrooX+_x*C96}cTw)8Jng)&yoS6}c|YX+Ji>Ius1fBOYDdf+v2w)5e64(=e2e@(`M&uf`9t&5^GD^E<e$tx"
    "pMNR;cK&bqZ}Jr*r6Yqz4jNfCa@WY_k-v{}8|61DcvR%5Nu&0RI#!@tU{VlVFt(toU|PYVf^`Ku3l0~YF1S>1yWqEiHwB8(+M|s}"
    "_Z)3A+G(`c=z!4$qnD39JNl2&AI9_<lRaknnC}a13Twuij`bYtKQ?7-_Snj?wPR<ET|ajF*r#LP6loOc7R45&7R@MHP_&|GOVPff"
    "FN?k{x>nR&^t|YOF;^T?Jg<0J@#n=yiq97RUed9|tt7K#PRX&7^Cdr(+$(un+NE@0X=Ul2(qpCPOIymE%SM-NFFRQFRoTU|n`KSo"
    "T*l>&+dOXXxZ~r#8FzKuFXh_h#^sjf4&_72)5=Gd7nk1}-)nsN_}cMv$FCf}b^PuM<BIf({S_xFzN@%ialhipgx(W|PuMbH--ItG"
    "d^_RVggce}DvK*mR$i#QQTd?qWo1j1v`W9KXO%;hS5<ITbX8*2sj8O~?IyZR%$Zm@arMN_6JJfTpOiCc*Q7U-6qB_l8&9^J>@YcJ"
    "^5H3HO2m|*Q)W$BH09Ei+f#n4)~oJTZBcDs?OL5zU07XSJ-K>n^}_14)jO&it4~$`P{Y=Q)`Zqt)Q+s(T)VgSSnZYCSGBS_jXHz6"
    "?7F(T9d(U$U)No%dslB(?@-^resFzqeQy1V`i=G18gPSSgF9q{kY95t++L_51~q5k3rQa~XV~t!@;`I=uZamZCT6lVxcCTm<G<(j"
    "euyEakY5nGL&)xgfK~aXjk#2OlbI36`w!*sKw71TFUj?A@8u64vU6HW@jko`T8vjb<Mg?+$O83&_pEIs5=#qfYY+Ec=58MD)|M6$"
    "Lvwe}UT&^NMuxfuM#hF#uAZJ=9u#h1#5^+8@;kG<;pSxQfW!W*nKyL~e|<KVezBotfw6%+dB}_`qvwZLRJ+9VO&)o6`cKW{CM_%-"
    "KkaH|aq|v&#)ujx-J7069DdKs%^C}wNDz_^gud(0T}&%OvG<1N`m{h#qyuGjo%oQ?_&rP~=B<3U4*r8T)|Ico-d!F(#6$Q!+}?-$"
    "!Uz0FoJs;fB3BWT=z~O5^pr9&G&iR7tlSuhzU+b~zqx=vN5YwJ<!?0cc|J&6{`9%-y?c)zvvck>HSw<>L8_-vD0!38lQbMX#fg2$"
    "QQTjlP_`jK0GEjH5s2ao<0$n6I8nkO=kWx5VU#4M0B1z_NMs85!YD}N0nUo>i#T3Q$6ie*4ZUbXM^8;B4J~X#CtOV@4gJ}MPAfn8"
    "=*xEak>LES_PEK1{JoWmmYPaA`mvP?_lKHFd3h@pJ2jPZbgNxn8nITpvS~zn+LcWsD6*Q4<bj&bW5~lj)ZAQ9bMrXKL`?;&sXRu<"
    "a4fYrewbi!-5|$9Zgh!7LRH(%)ziyZumulyPcKkKeNaH9^~Fa;oAxrX>e#bubl>y_--zL0nft*YsWCdldiAjCBwe9nGBUSssT;QA"
    "zo+&|x#cryJ1TAoi|gs>UIot&6YN%K-|}DD2i1l4iPDAxBBM>LdRWu;`=!_S9TW}ry&BA#8g<+D`;BwI{*YQZm5H(ym29DPD?v}="
    "q4!|@Dya~b>Doqr=c&2%#2I*=dW_1|bUZPG%GJ{STusLl^5M_bbiPy5@xlqXqngfsH61V1qWDuy=dqfO7f#0xYC0}zI$7u(c30Es"
    "sv2vOHL8c2N{pIH7Wy8>nnAUI{UwZbCuD?rg10l*HFsqV4J1-<ZU!v2)OB+OpQjIQk3R7vd*nZ18IR3!3u{aGSNxUBm;V^IEW4Ed"
    "1LJXp+}=|ca<<u<eNph!P4+B5{b+8o?Dx!KzF;i0lmjhU!l<^}l7wl~620^!LwJ4s)kBPjW{ypJ-g5ZB-h`5<<e$IKh-K%j-4s2`"
    "qT7n-T^pHQe9M&30QsSS2>#t5gi(Ux8QTKB+Y}*e-icUR^dcS}?s|f^Ha54mwlvdKsuJ@9cF>%!*nf<FvtS9<Io#MXs}p}st9l84"
    "b>{lnGw_2&4{CN`pX<5TvG30M-<H(R<vm8+f6@SL1S(#!L)o>cJ8eV4T3R4oXu?z7goUyR#u=My^DiI0=bzL*UAysKl{VkRj+pqg"
    "Xv$4I=ja3Mj5U4tVKlSwWMynAzs+yY4j3nae`yemlY{8>PT?Sc3vCLXz)^(f3ZCFo{Ndn#{)sQa!^a8OybG0%8aof45q2yBc~9CS"
    "HT6842X^>R>iOUy+M}MIZVFmRb?Fz-C2eG=8ecs_Lj$lNVMJjZtVs|bgioEuj-P$TUp>8a(Y~WcxxKsjZ!QnK%zwL^Ju9<%`Ag`%"
    "Cv=C2>We$*OB-rNKuywy8h*zY;<-C8yLb^V-&I($vaXJuGf%eJd9!RTvrF#2eXHx{?bLRwDQ8k&;MY@>k|Xv7xGrr&=!ch5N?+1`"
    "Xan?vFzcEKEn9lHwdsqYx_MAklEDWpS)%SynvC{n_fpcZpG;79i}Bje=L-GeOMn~2LS@gyR;9R5AyEv6c8$QIFGITwojIxBwKB&>"
    "Bp7B;|CU>1G5-a1r%#wdB*r!~KspTlH3IdK*hb2j6TA)k;m_o!wY1OR_0;<@@h<N2dGz1`9i3QVbm+{lYc3WxR_4T9mZy?H`BzV#"
    "aC@KfD<AS>0UzYgd@0CZg-^e_%yHRvCRu(S-{(!6n%Ftb&CUEfI$lE+PdPWRysq@L6{oU0V;1Qenwt{Ad3Pd=g+wAX2iaMZ7dQCp"
    "tG41E`>+e{CyQi<Y-^ab$$N9kn(a$-XAjaKGXm!t?#3?X7o5k=yD;XL@Ta#G9vGGAbSxy<p8aL`wtVMd3*+hN3Oy4>*I%@axx(lQ"
    "JrG7WK!o=dY)0TzngsAb5q=LRsp<4l(@8^z+tASy=}2%|ZYz~2HI+21(S}MZH^b4IcDMmui)@dV;SkNVM<pLkZI?>EdwW#!(Tz4#"
    "I;p9YqgAa`gy=*`r98ZqildrJIeONvTq<!f4p;M{ua<8m?uq)S=?qfSsRSRE-%g(z(baaxsSz;S>s2GRYUM}rNKNN4nvA{Gy}F?8"
    ")ni8!H5E=x<uUpJCxU+0@R6Ja*n<H=`sP^IT-Shx7B*hsxjj7Kz6LvzaP0U)qfLlSCp+IN`C<Mlw^!!KT>apD=89D7SM42U%ng|x"
    "wXGaJk}UyS0b2M|I=VodExB;OdVqDO-kuYAH@*p*;qSpXqrU!Ls&%i!4jb}F-i@6j??xU`JB7G}+G$T}ckM+!ZEbf|Yv9v2qu#y0"
    "{A{Z&w+(!J3SHEuO(n?Z&^A;OgxDtnawOW1VS>&7=e9*ZQ1?;L<=&sSZuJYFv@N;`I!63(+Jb7V3EltFprZs)mzyv%1uEf0M>uEj"
    "|Hc<%l&pBp4&+WF7+x!t1bSK9K=U3@JcabnSV|{*@MlVq7#T6St{D!!{Az=@@cc6Fv(G-;sl5hEKJy#r+sii7Y38O5IEvqo2lM+S"
    "+pl%*{G?OoikAl#Pg%V8d4+DLr=9fYtb?0fQ=#<`#Vh6*yB=A$ZC%}Xdu@~3ekpE7-uVI7_`gh6E?l_M6icrL=Jhr7O!Z64*TvcV"
    "B0Pp)-Rnwc?K?W1FCEzwz4^q|&boIxcT7px9KC6qYKHIzS!==#)i6QFm_Ovl`KwH$yqxL(M82JB(Ijzp*aDi;7T1s|=Joj|CP;pd"
    "e14zzfKgXax)~6AvM@7PQtN0hCWFjb)HGdl5015%+qCXD|8VVctbh2#+v?8z9o<PYmTlVeSwUeJ{snn2KWUpeU<>xWm(qlNw^rSn"
    "J$BlwhiSjQbnAl2b!aaFqLWmJ&n#5!LGljD>-kZ8ogtcqq}_u}HLE#0eapKU(_gRJd1Gt`{z=E&(Iqo+mqCg8_elxg!#u*RUVbR("
    "ki22Uq4I>3ZJ!78J9>87eV*Ep&@&-E%2Vg4L29^%8cuUg3KuvNW|9#ie68T=KBYsm%T|0-5g)vLp@1!aPvxn`F2Jw&`4n5u(|)U|"
    "7vKf_5;|6jr>q;hTF@phBPwUXU_88(qJY73(K82?VuVPXnmYb6RzKJ_D6)9e&^_G;ItIt^zY)B9-mTP!%eIf)TQI2H>avb`d}vJY"
    "-sWzW#iQh1$?y0;RU!Yf`^LJeZSm%!HgT59cth}l;ur5G5!ivhCU2zfRKAA{`4B_K$!7tkpjB+CGUoW`oqBu;oAFJ&3q;U!_@21A"
    "r4(PF3I-m+4BFWRZ|fstK^HyD4c)*mDBq+eg8_uUq^(v~D%&kC2HzebZ{+sAc=2LK%VXL;+hxZK`5t;~lm4=WZ2{W<nc@N9spqg^"
    "d^2!$Z`d#h!7f2`J!i&@8T)0sDR<1!{WJKUTg3>4vlM2&B5{20sAfL4R2bi4<@k;<1t~0rR=*bFKtT%lYyKLI`~(S&2iS5U?o&Qn"
    "&flY99y<r9Emb^|3;`@_`dcK(4`-7^A#)wCc*V_xcdY5#0G~rT3vg(MtP{8@S86ZnCvXK=WTL>;c!4XQZlHDaJUy8zL;*_dG({f8"
    "R_q3Nj-b=yMfd=!(*k@~8|wKA4*`ERz-OwdQ@Fl>zZ2k}39*V2zg!U^;LiZ~G$B?QFT!mFn-QechM!7gCPXD=0ADRcB}(oqd5B3A"
    "#{}$FZW<MJ0`=uoo^7~kRAdU=T!U8Ygcw7K|5)KjV+_RsfM*FY#&{8~g=mz~l~1E%CgMv7`xgUH8-5txEzB<Cl~9h(Is1XeM!`Fj"
    "D|2y$zd(CFz^jGKeY^<of#``Md&M(`&VjnhF*gv`Bh3YuNiJcBnqOwly)zm2&Phth!zY>7GMxoK7G<7aQIS4@TA~HaCY3_w-R6CG"
    "-OZIGWAl;|WoKSt^F?)dDkGJ>uWrmdc77x94z04cg*B<!%5lOubWMs<WAg-w%@K9^B{CK5y%%uV0p@8e6>P<e<|WM6{EXH7RqWV+"
    "OL39Bh3J#0?R+ZOer_ZFRX$O6mGW2zZ+olWR@$1I@b*=H+AjL`Y&;x~<^%Cdk}Tf_FCQdP@}V*wiC$wI^zR=n_vC-ArqNao?utjk"
    "0PV(yC-djQgXm4g`SQQzRmxbXALSeRGhg(YoA|3jq{33F0ADD=_4!reENKs%a$;Vj%i7D5up`Z#T71Qsky@zwIkQ}L5u4FmNfs+c"
    "ulB;|FA=TInXb_(-xK7zRB3g(R1g0GY-g!1vO#+w*KQ;d&XC%!0B`vSZiH01kUh6gO}&74vzt`Z*##nXp_fdZ(0d8(O)EYw=GQ2D"
    "PkYe@-+*7Grr(NRiEqn)R?~0Auf#R-D3At3ZEO@stD{mHQV%aWI)+kRHcFN>Z5npCb?eC!GSz0i4Vfvw=)c~d?*wmY(6ekH!+*TR"
    "?3R6BT8hoyzi(<H9nCkG<9mEr=!Q_fS~)V3Ny1tdjp#9zy*{?Y`nu+|cp5H;?{xmEDPMk(FE^zwwdE(a_lFp~mTYc0!S<J@^20@K"
    ";x;L*MWo^(P%$*m!4t6sTu$cin)0Vl@@Gt`^OZedOj=51WSDFR6D$8rCeD2tHryHdTO$lX8dXVSA^uSQ)dhgCksviN6fVi_qV*=A"
    "<=r}j|1hQYgnRUpx!*kEuT_jGUT4Bz8_!;uGgjun?Oh#{IdXL7xZn8aGEZjb=GuA146D3qGv8_oRxTzUoF#viCN6ZoqjLyzS>_B$"
    "j1zN3w3`w!hEu=6mhku5<S3;d=O#iMXXx*$KJJ&YN2F!q{+_fO9S7Z=`Qsb@T0MJZahc4E+q*43?|1%*%#Yc!twB8>Qs1&wjGG<{"
    "zD3|juz_tNT$u?f@#%W^b`kyo#{)mJz+;B8Z|MGxzMC%iLpNPZGu>G&1GBq=LuTK|9v7$aZ}53KCQ<w_G8Q!}BYIW*Ov6rKUkrO}"
    "l+h7{N0!Qb$CF^)!0tx+uDSscS_Y|ogVNUz_sg(zHw|`n9~)&I9vl%?)~uynB+-nt)7J`gO|9@X)+^M}Gx6=M6A>IS+7Eb76D&0i"
    "*^noA9CB7#Dk6#t>=V*Sl7c#;ZlLYZvQm=33T@m=8Ki-bJq&g1^oP_9jUBaUSJ%|>PwG<p*t*8`<J^-wbl03(kv}*;)}p_;tCdqk"
    "8uW5D!gwnCS{WZ$>f)&%*w-zc*;l9?sSihgw=4DG;?BvZQXh^rg<XbPxq@n%noa?J&M&2O<R7R$sp%Bp8T<k@{uwo$0;~}5mGoUy"
    "bVwF@LRYXwe!8mY0K6XcP~*p_=m5M$*sn-{=(!JQr7q1|F-;8Hq!_Fo7B}sbDF)YP4gcheM*g?8YjBswFR<}i{>s+n%Qw?PJ`B9W"
    "f3<5D4!kq)E)Lwai~owh6Z+`Qn@6F)zIz8P1;E@lnO)P`64e@^B|3C^+(#|3lV`qNzy95<nSZWd|K}|J-n5FU+WM;TQ%Sn>KAxX7"
    "3zL1$`!Sw9n^)X--PYK+&2{S$A^yx#Jd-9tf4YKqM;LU~ymh@!$OMUpF7%BNQzoS%lP{wd2Q%X#`45txBwJ+DgBL~}<X^5>jyq4^"
    "wa`7+$vM|!;STOh2My&iz!Pc5Ww_&B?7R<mSSFkJ#WAUbX^~2ge1VkxloUfhl^m#2ekc|nbr^rd0dt2eR_6c2TV7av&0E=bpIh?R"
    "^;HHV{rZj4uc{SS0-8FjyWd&9Ve1hILw;c-joXxK&Rid<7mV^z(bj*$UH}(lFKFp85niZT0S9~sHGUeBwZYd@<ENozZSY&^=c5bl"
    "(1%z&uN7Ncja`nKTCs(wREb?))gJ9e2t3;3y%8Nmrox)(Gwy`M3_O7CKQ)&+1P?c1gXCky;_O%RzaIt_Ubhxhc>05(QJ!Cq9dBz7"
    "io9(3mTk+IZ~9b`vr=>yj@x>}Ci?WDR&`eM>#64V6i#TvuZf!9Q|NW8?1cTrqvBfHX(4t|O5=iB8jsUWz!&9%9Y5wyBP)d5Jlw2X"
    "Es`$YNZlZ@@>H(fD0^mXIKFAb^aYsNu?w>cr;WJ7YsQSKEh(xV9rr918*fQEgbmlM;h!E#+QR>y`s}skhj+t{o;-PU*kA80UsDes"
    "0qr$_){5=5CjE5VpuP4oPiB<Y{PEe&H#Orj&hd7+8RgR(%5!obhTNQCUVneqtowBqGj4`Fd~A1MwNu^BopnyD57<4XzkEqkY~(z-"
    "=U^WebZ0~yIUA{^m%5k6UT#wG2nNPjXb(ov1`C7dxdsMrbA9}=xvBZ!f)4MU8FsWjAw!nvgwI5b0Vh;x%?F2Msl8Fi{MV`2aGx-a"
    "Ln`mVeD-o@F_8zrD26UCkau!>M>z^md;^~8WLu6TB1hJuxe6Q^{gWfXPi>hpblbdvgTY?6R}a}TcR-ZvK{q_nKc%V`%ewN@`X;OW"
    "R%Ge<h#%_&(;ZxNHuCbm{3z1N1H6}Oc7*(`>k+C~f_$XapbwWsTfK{`1wHvjw1dm-*s!ZgufVfkYt<`ZCOD?t%Pi_4?lavMRu<@b"
    "tB{tvDz__zJxaRGbcFwtze>Dzy{(04M#2AywQEXCiB$fc+dJ{*%%A=yCwRxnSy_w4eI_?y&4E(0R8y0P`%FMB_7cQHFPGjZRWx6^"
    "l%1ZA8~7@APX58N&n^)g{%Cw)=qTzn<9Hd@8~nDRu+l|!+*oQQ`A>6E@2TV8e92$%^f}BwUPqPTFz)j4d~|`ol>F7^_nQAcC-qm@"
    "u~R_nRjo?IR{woono^W~?jZlCt^N8xXU_O@{W_SOnx|JxgvqI58VvHf*WpW+UF80KexmY!EyUTz>TFH9m5U9rN@&bp{@Du{gPtF-"
    "*_;aOC*S+#&+_te(p~;5x3}rWnlm2qot@aTd|*{}ekG-v4O9mSaW|#P{0mj1UmE#)__rGvO~}R?a{0M$h7C)@OZidkoc+6Iu5jQT"
    "IxxHV3q!-hhlttAYr((W67?-#h<Jpy1U>v&gzKmxo{#W{qw($FOYm@0Q!#gXEyO{$#JFaXkUM2V<~T@*gMJp_HbUk&5Hjk`pdZve"
    "-L0){`Vh5)GItlFQDZ@oEiK@gGQVdk9IM7R+-;ckX3d6I4gB@-mE~oN=RW_7zxQ(VPdoB(?+rC&MR=0OpaE76WjiNLXv{17t~R48"
    "FCsk0G3@q%6W4sk9jKaCMAx+az?ukXik;BDjkWc^G%sn>Jb95`^ULM3?`r1WtmK=rQ&Zxy#^1gryOeftVInpkSDG1ty?w)by02N2"
    "yD}khW3hi)jH7!{Pv_4!tl#UHx+pIrE*c~v^jw%1n?-rA7Umg&BSEhBMfhN096rS#j&`<#595$7VDs)&u4?Q&`b%qy4RGkMntC3N"
    "5%v@YDV}o9+*z1))jO5ueF%-UZTyL9eqwDPvM~pd7?H2O=YOBa9ARVjE}C}M&)InD$%6aXb<Gz3(Y^(nbmZd#7Z`5CZkN{=HI8;P"
    "deOnA=WhOoa|_S&S9ZxSE;UPDl+aF(^3mdUdz2qad*mmVeZ+YI9?CC*5v0E`|6Vu?r&@LQV87=B`D=VAxA$p_AA9yGV3`A!i*W9("
    "70ZQh;P3KtApDZWF}s@E(9)q;mb&8Biifb~f95cM?e=Xxl-<k+GF$e`JCZm1vDwq7d=r(cNFTU+A@E#iL01L@dV=jd7sqU=U^@b~"
    "&_gBm@PV|4=3qOmG-wa|@@rsh8UTBp%D3p7>$<s$i_*ZM+6y#b^QPUes;XY?ZsP9|+|<-iTFUL^-;{k<SNmNVf0sGM2hNC3nyK{e"
    "%p+kX0kSUWpP@+5($Y|0MJ@-M)e6qN7CzwK**V*Cb{FlrahKuvqiG>Q)ON<f_+1fJndyw9T7sjiX~KFsvlTncYuU6(J`X$2oKQI("
    "a%}(Yzm6OC>vrap%zxq3sSAaDkXNiL@S>}vL1Vo(6m+pU|K^vU`B&I%RA$x)$hoz?|M}<d$ve5$$n^A)H2a2Gl4khyJcP|B9MG*3"
    "T~@QhpkEs1Tq?#63&w;@%Qwc3D~F`z|8{~oEX&{15Lgn)T>20L(ieIojMY2Q?)D2~C2%N=)n6h!LFpH1%R(mjw+MeCWP(aM_G&t5"
    "=yn@AdLkVOPMgw7C0tD<4ePg|(#lOf+R+X-U>nh<YHTevb~!rPiY-LsO6>CN);8_bZI+|I+HJE@%!NOdKqFe+t^^vfv#<gIbR@A7"
    "VVw)|B!5B!c8Roo1xb$Waw25=;*a&@zBH;KW$t%H68W)D6h_UZhnmY%*h9@_q7a||CC2Bs+He`C=JFIC-P&6rZht4n?Hh#nN-47o"
    "YMDI_F;P>&YATP>Ey%N>uly>(1{_2ikh(}E(snk9E&kc{vRtgG5gcOLOWdnYZ_w3en2*e5>5Tx)akkNJJ*<U|<59Wh{d=~R2elx6"
    "kzhf+R2;O^`bSNJQO%m*?9yhR+OW%o_pKJT@N{qU0S;n|BXh07Ei`YPQJb7F$ES#E9e<0b0qqc0kIX!kM2RPkqNf2x{V7+C4Dp1_"
    "sa!47&((B1alLRFP)Wx{O(zQ-5Y|AHbh@fWhGZr6P*aIfQ^`V4g^{6W0o`F_BnW8|;goYM4#yFAFwgPlcnxlE%Puxfxr3xWIivwH"
    "#OA`+m_*@D*ojZ%&+^IG32SL%Zzi7ZD#>=cQ@O)DDY>UyoyYq6Zu<J>^cXcX6LtQT{PkIE$DiP@Jb%Vt;lG5T)MWmm<wFc}TsA=1"
    "wdx7{-Bzy9fBe43l7oEXVr<C2;hXmFhFJX%X!A9rBYVSiY$+u-<aWZ&me4-6R@_xQQ@ld31A#8JR@_a5O9VUk6h9v?Y!^Qt@$KR_"
    ";(P7lH{vK^uLC?Vt5EK3Qh8(Le|Q4cgKr|pa6iA5e+1vn_#mGMQxl72@;-74B9VU}cgc@brUYoDihG^<`pSdplt|*mOL!2!64&uN"
    "?%m+`<6?dVJBP2sljJAlhiK+OB1wPoeHw*pD0!fpfiU9E@D1h7`OCZ+w^yD|mdl3AUl2WJtvK>A;>hdki?4XSdX2sL91wj0G^2&z"
    "$+h`>yp{Y$wV$ZsVQi^BS*1Fc93#l3mk948$njHrdTQyP_~6N{Td}p&*z|Og8k>4@5xd;4J=*m2P<yl+%jgJ&i*baeu!A7%*cxJX"
    "UCRz~6Lcy>?)c=%F1G8_Z7t1oEa;A}M7a{)23sO?C$aLK%vt%trluu~aq|M%Ln;-4w!lemvG>yjZ4sylob(al9)eUp#UGBAwSy0l"
    "(STNL2Q_vj#6}@%Y<)HLO56qY5%RxhEXNLpyubHHzgF;cYx8Rb&yRksp!%@_xv#J7Fm?EdZCSGSHG|^9WBI1yOS31PEjBWgKaI#Y"
    "nov42%EsR{G;U$~jw8W?Qp5ezR;9;npUk@?m)Pl^9$<fRc!W3Ia}{`?Xa2E=*mG|o0vF)iTM-U%Ko<H3HfVzj9fMr<A{j0b{#_BO"
    "oVjPP5C5FKh~4>%2+Nb$i;8&VQw&e#No^miTe_;ISsp@hgJE`_%SIzd<WA2UaTcO@+DgYtkdCpZr?D#p{^mxi>4dRRo>auG@?!5!"
    "J{9D7dfw?v^0%9Y4vJ6Xo64@vy;|CDQ|`6b@*K@6_4)O_QSMjQXXkXplZVQlc@|l1$S;UB7#!j|?2DCaKlhCpHpo+d`0~Ut?!K6R"
    "e}C=hxh_4wupPqG)Q;$pQX(JZVty{o&nJ}jNZ?%pvoP)}`nF=h>WiRzvshn<XiaE@>}sUkLb5d1wIjO91rR#_bs|ON#ntV6Q(hcD"
    "pKoGr$*+TtDvHa)=GohRV13VB<u72*^8T`I<T9_@znpB4XO3Ex<I>LfG)``n@aJmiV_OACI23XzJIJNXK^MJ+xKz|WFQpDDqiv}a"
    "i))$27<ACfQ{3DTmax4rOykV`sLfXvUMpQ(78r5!VDZ+J!uWKId-QzUFXU(08W+1k{`MgO147aZhZSV;w+y^2lE#cWT2ZqjE@5Tt"
    "uFGl5Q}WjM2lLmwYQpM&OXJx=z0=)Y?V_BVh9t{7B$oN(_)hL=R3j1<&)H_kfz7~LyabJ)yn3l~VS!m=kyq$VJM7v3yTtH^S4COo"
    "1EOQs6>mG28`bx^`@2xT@A&imR`9o-Z0!Ad_4V-b@=S<IkGyZ@XrjMwdTxWi;lP@tsG8`_Q-?G-+g^(=DL**iTmK<Ug++hs?!CNB"
    "Exr264|@f5e`sjxOYNE;CfKzHJrRdn!<+wV;H~HO+Ndt`v};V?^m?y>dRqTt@y_CLKE9V|`TSHG68RRpTKoQ+3lNX_;mx8e5cGr}"
    "N%>a!0>YwgkYf^*i~eFQ7&+>S+(2(_fMZX(+(7v>RPMf6TT4O49{=_v4?9f_iYW;2%Z>;d=j1ddC?dx%pdcn_wzJdZpqNnsez_4r"
    "6P=vK1w~{F@Tp|SBUc~dU}kC)><3pire+Q#m^c6JpFp}FcS!LSiN;!>BQ$R|mfF}r!Jlp2x_K8AthE{bLO~2*ZYAOPj(`cXw?5!;"
    "BEDkv>eV=6_3Bk$(~CRsCwsN>L*L_{!F!gf_f&1rck$<{cOvK?OYx<gRq!Ir+y@j#a7U~!_(s6a{QUFJu|E8v&rU&<_^b3Kea3iT"
    "Lx09n(sdpVo!{zdlhkA3iGD&!YWQL`+zWlDxB=d!H@U^cE8|GaFqYU2lajsr9%6@|usyj&4>-|~jC$))xQac^_|UyeY;2$!C8}#S"
    "g4HX>k9m1Deo5Al$zk@9c79>kzgQU45bPLk>lev%#S@Q?2pnMVIASn4emgkG!G07_?M{N2rQ#00zLgipxG`47oW7J{Cg0{y^~K)$"
    "rwp;HAOGdmHD4Si2eIz3y%TX7zq;zcF#gX%+>8H}uJ45Lev&3`2J%Cpz+ESX@<ti-qN_Vb#*9R{%j@MydRbbqL`smkm_eBJBKn?s"
    "dcEAtSUoHeG*F**N^*^LAGxU{ev(<v<^}8Z_3O@;m)7-lm702*1ZDX!+7tO_x4-AFeWs<0L$G_|A%E+TD{1^+{Jf*unstwGzcZM_"
    "xqD@d)_^GMEK7SE`?4BhoOgCZ=Ae-I@4nk9o6+Av{?)+n?)m!*@8Yn7KkzGl<rnkSHl|B@J6^>rvCR)S1(UgV_%eQO!|c!z_;$y0"
    "tv<O$<&#O4FHdI(fcBHnfBjTk5f(;AN>_rEeuAzC3wz7DN=dN&Qjg6^o9WVtmt!;M+W5K0U}m#S9vYF_wQE}B&?F0DYq;V4oUp($"
    "36kIP@}Ki}qhZpbWPeXS+_PW&BC3T7MIAFud1j4+d4{CRH(*<mIZ4v{{ZCY1cJqJWVX8B2mb!S@E^hDp{*n{)nKQqX)JXaXC;6m("
    "h_FTDAsp-V6o$o6{FM-mSZcgytO<(E$cPPEGs8Qje?nSXLjUjA*vvXS@?u8Gw<VbuM;@MKz1n=+n2R}^oSZgiUmUZIo`8ZDN|h~8"
    "&*LG^PtcH!mnjj}#SMk^afxJ@cWPjAR#tLgs`t#*L2>EnaY3v3rE4g~+)aJ@Y{~_S=Buq~gPG7^25k^pn9uJaHj>qX@37Q$qswl@"
    "X6{^mBwogyegE|h>2uoC4*VXxS&5}jm*w1aEj!@leEz(7lGT6f-;e}Q%VK|E%(%Do><e}i&XU7qBrL_oT|BmK{qc)I(Sw4xx3!x$"
    "*SZfKO7*=OWLqo9Rw|wfq$fFQc^(s5AP>+Y@80)kx&ig+_%D*pG*jyO%K6z)Sn#!;UQ<vsWlG_g8gkP*XUdcu>+H#s0UtDs`4eU#"
    "bLB~7^Y)L^3R??C#3?2ZV;x-a-K1@I3k&aTZTPMP^RID6Qe2XmS<?3@Q6>9w7yiB6WX0bL^S-PZQj)SL&Ln=}Fj144KZTehQ;Z<("
    "h5y4x9DA3^mk9sQ4Q%Y?W{54Z2aZ_0_#OY_Vg8B)Em)w%KgL}(|49SlX&>c$<U)I(rksa^h2K1Vik(l73!^OF9sde))ImttE~CP+"
    "5mpIps&8p~XYBu6>Jl^{O6sQ-l{l(qy-goGb54j}720eU&RTV18{{N4wDb^^nf^G~&G1uM4OPl2Wlipxsr!?Y_fI{u<|`_!^kkK="
    "vey;pJ^9^m`NJ6|Gk#rebg!xVt?jKcgEl9CY{rYS!G@MLQcDjE6HK39*Q{#Bb`r!t>9BC24on-MBXxjs53)dQVO`Z-b<)JbTDQ%0"
    "-H5QT+`Q0;Tvbipg=S@ihGu2TTS7B4L&GvNXuH<@3S5KU2-%VpOjEEZT!RY}mRb#X^L0^E_@DvvM_mF;55-746n9dd5?5mm9olcM"
    "r7i9hmj1Q>V9)V!34mG8#^9}zE)<jMrC|2b`e^?pT^%qRGd=%vhbX6-=t-dCNs4FOL*WdP4gLQN=)3FD1M#ep9^LY!YpT}7%Ygpi"
    "$e(z)(`EfmL}f>!!dtf84NEFKgYlw87@r<H_B5|pw1`)nDXd7{c)han+Q!t>jn^tGuWw8xf37&Va{ck+>sKCHk(Qj5larO4N^Y&g"
    "oi7v@U*KP@TgSh;SW<EkcV5@<a7RYQj)x5m4|b%d?|8ufwPwwYUE_A$SiL4IZr<4PqIq<^W;U6{gfaaDZwUD&6DA+P^xMB5#%YM+"
    "S1y=+4W8Rg7$+|qFY)A<m$6bEr4Rs!9^D3<n3sX-%#u>O%6#1y%$Og(e|YwRhy}BjxcRs{&7Rc|d2~eHk;u9kGn_pSjXhpkdTi|2"
    "W2L3X$CAwaqk|UDS>)Z%-+Rg2<xyXZ7`{Jp?%e791_bw;I%ihoft-ool$U=qapL)L<IYn(f~<tqRn0B>q8l)#d50L6S{W)C5>JIl"
    "g0sJz7F*+jE%=sBt}};CJ)VutY==dKq<8C<HZUs1j&wHM@_v@TH?jSI$^ygY{k`8Xd0~RTCvNoYm$(>Y<pX)Ik$8?=+|3Y9T^jN0"
    "_$GccPQ_-d?_=3+X6R#F&d-E5viVFlP`Orb)%u2q>K6@cAitKs$8W{MXo1OUIKQ^Jna{-Qn@L48rO_;(E@oidWC`dyR-W1}U>(^v"
    "q6~I{47$^mP_+!`Pcu{}#s9M`6bfvyYSn*{$MgL&X6$eAYeyv1<1?GdDzE_^`WsYzRrD_|I(r$Yj`&+hsv{;wL`(<^n-BpP^P}9|"
    "Lqgo$quBkClOiG}MMhSJhgU{=hJ|{0hldL%kJ#Hx26y$JUc#!)byl=*-@$|X`bOiYgZ=!Xqy78_bBP{dVIJ;bVQxYl8VZ_Sfh4RG"
    "s|~aSE^!+Qm@cohy+4)Y@1L0H@1MjsGKb}hRCmlc|D+`Ue#wdah}*Y$-ak3nzh4sd7O4t5)?2a+IVpECg^g6DlWnt=2@^Y5i_#05"
    "D+hw<l2KB7w($1B)w{pvn{#7RVv{D+o+<qK;OepGCt|apJg<xlJUKqc!KLK0+8x*RuHEeV>imR>`GcZ{ySSEZuibM=|J*t4+;7%r"
    "jp>~$?5OIqge#@Lf>rOR{(}#t)vEbWZ>s*hbM>wtTlZ9d*u8q}naYp%RA+yobMqI&V~bmNRp;;O+}x~{xUn)LE}Ht{a`tDumitx6"
    "L)u8Rd`R$sn3w^<L%0mzs3>3G$Vi0cQhqKUsaQ>Mxi+|RX>xc(Qc^^C@>AbIgM57k4+gqZf%rDoSN%JKZTvmfx8)p5Gt*Gee^ZDF"
    "jD_{l)^MPm<r8abGJN|VHB}GRJbEV|)M;k%;At+i-G2HyJx2#G!5Ic~UM#TPESt;Ud0A07qo4osh)SlWdZbZuCAB}H9bpAzk{A=X"
    "3Ty8IocmLROK@5W{s%V9{{7p7<~y`fxTc1d2mF&RU12jso!g<&Sb;$<=>YZN&Vp{+P+yG=Bp)w*sMkJ>jIc@<KsNequ34YzdvoSA"
    ")lM!*8$JF?!?Y{oN2eD|=D$vj9g>m~8#~OTC^e<HC_QZqo;TxIM#ixj6ArmLZy8m8C_Vj9{irQ2E{90hq=NjE<S}F9Kj)N{<>V9>"
    "1HWNp4mrRbAyQ0#JFy%fCBW+-;8lVf4CpGzV8tuuXLc=QZ`SnR^KF;+|I9k`bNR)(njb0(Qle7|zp6U^A~`x`6n{EoKu~CC@PGj("
    "X%XQmsSyz=IH+i8WaQGKthu(f)p4U2MQ-01S7T#47jN(h3iR~}4dsXQA2_goASfvC6{h%;9AL~rv&`vgrj<dPO&#}ErWkiii+{32"
    "4(yrQurIW)d%rD{syF+2^b5J0oY=>~(ZRsqsgGY@C#SwYmzI>2_Rr|iEzzg2q@>U%v3vInY&>X?W$)hn9S3`R2U{m6kd`>I1f(Ub"
    "V$KFFpO2%FH8Fwk#D<t)VGo~}F#C{NPlc5+rG7lNp#KJL6<z~0iUbRS$%i}pp^=NgYlLhFp0VdzpRwm!4zZEqv(bDcYYf(90<E_B"
    "DXDm1y!FVnA!~f$fb~G@PQAS*CJYYFHshOc$Byo6b5?z2BmS_I9Is4sb&$PgeOC-g{q808@S%LAV7m^2&Z<|H#6a~E8<rZkE+vWP"
    "%oGW`cP19gZj^p()!h^QNMy7L{bxY<7ovUhTj>&#L!3>=1rKI?Waze$J+QcX#P(^mczzh=PGy0F#hh?rV+Oj+V#ZU<aK!1H#j@#4"
    "1ubOwRr$)F0B<pj#60MoaI(Wn*b}64gOK+_qGPVicg3UY*4Aui5_f#~m=p7dBriQSd`5GF9C^(ioOX<V9685_^l+bfF5lfhY30Sz"
    "vI{Gd=Dc0)#DC%D=f{lf@6A8OrtbZe|5gwiD{+L(66PX(FJ+h}93T-bN{_|{)?%=xubi4a+&zSV;91J^{X3&(S5BYyWa-ielb>G?"
    "ne5gr-s`KVRsE*-FU=oY(qr_H;u0?QmTTRZqU0+6;DyM&{M)5<ccwREU0bWzsUDR@*)~41#RaR+EX>!`v~XKNr8Nm+{af4wkd_Y3"
    "GZ{;!jkn*3jSXJ<<b{RhjR+0T<tE7T`0rG)J&XXn%QEn;HCFz<V+pZG${ce(J_C}~7S4;P?2?`V)_2p#XXxxfXA%Ca#Y+q3NI-mi"
    "KtMvmhvm#0Sx3<69zf!*#8CW~9B81VTqKf$6bxy|gzxcpH*C1xXd7Y4Sh;Vyd6Ox;n0e%sw#F^Z<(U_OFQCBr0R?NkT;OXtNfY=2"
    "xa2j!ZRs4`4sCPwovJBnK~{81`?yJ*|Gp_<UA&#wl;jIHZa`$YoYUj)wq?WR(rxo@k2;$kcDX292oHqW5UV-(kL?Q~viQqWk%xb@"
    "|KzIQz9XUhU56ny=_794qAav+KKA6dTAejMbmVL~E<Pq!-~lPyXGcK$T|aJL-C`U0KBX;$@c)Ok?|_TycpiWI${nIe=M+Ua4mi5N"
    "0Y?|4_udg{B3O`WZ`j4&6?=(2u^W4dDJHQc)<k28CARoAu`9Rt-`)4_xHEps@ALWN2avgWv$ONI%*@Wr-bO8aLqx1g^Rvt|d<_b="
    "6j8Inp1qIyqajA5cMaZJyY~I<>^0f0%CT5v^mKR&k<^irMnY({W2UsPcFdHvS4>A?wW~(+r#I5o@$I5=T-J)=S0Q0Xl1r`Hm08g6"
    "Ad~S?9d@u88h`QefL}L{xjl;kJq&8{YKj|%rRCB~l=Sb9;89aKgnvx9Ikn>0l;Y~uL!0LN;E^4JcEw$2l@^2bcvr-2!_{m6J5#@H"
    "f3trigOIkzJdbCBRXd&JLy|5(81ec@?X{v@#q!dD6GCc-h3A7BQ^x2K{8rKxz_tf7{#q0od{!QuH9d92YA@7MD%x*<VQ00sB-U)P"
    "pXg=U{Z#rE>}YFM8-DU^>FL&n^Ai{#WeVc^M)fI9N}?$xopb9~L%VPHR2^!_XdM`?9F&kzPQ0=)X#d>BSn__ZPqd@ZY3JQqfA9u="
    "Vc9v!b<&L9)2mZw6@W8zpjR)~kWhsJ<T``JD`#?6lSamjOAV}!bCyPX`h|BVS<gsro=9#Yu$DxT=c`|ds=4iy97)!kUV?sq4wjHv"
    "I-S9F(1H3_m`FcFqspF-HM7u>uirn17`^@CscrHoCu8Fvvk2dH>n<K~Np<dO+0$-58+4|v`0%%4!yBwYMhdeI&yG$Vu5sMb5;S(P"
    "rC5T-k|D`-<Y$>2`@*EAVz%Tncw4o-Gu;=+R4YJ~6>axB{0fBaU{1Bw(pHYRAO7@G`Xm`4+sFu^DR+2*Z9qLG6dgaJ*suXnY%!w8"
    "BZ{Lzh2;0U@F&o7C-Yld4&76Zp7uj3%}eywHT>XAV)C@YRLs0=K~H}$p)G-(>W<nHT>Aa*zxUJkRk5It9eUOuac~m7N$s;T{Hy{!"
    ">nEm9=Klyk>jWy#z`389fT;Cr*G>d~!Jap};$HY6o=20nvjw|ds2)@eQ_H!M*$3o+sZ|Bepub~pf0&)X)~nU(7kt(~?L=;>#T5|x"
    "!wkehG|XY`iRZ7Uj+Lv_2ES?EpI^JJ+ivPc5BO$k$u!SSfSdSudF0aRp5uHbr8SQCnvgT)>jA)SP+d%Mw{Cr+>uPv&H$1rihsO)g"
    "4RS~d+8Puwt})a<6kEMh4*T~67rp$BAwjC!U;=A{_~}W7Qb}5lBvOftxG-_FyXd2QE?#xy^+$m}Kb@02J`El}rf9k}voIA@)1yKg"
    "FV0Sk?r0qEe{lbg6W;Dxd#iqEif4>xc`dLl&CMw(%gHW{9nv^!TuA0uUamHB`Uk7Q8~Ru*$*!@g+*D@V$=1TtX8HV#O|{8m<BP`F"
    "dnZN~*?MglVHMi9Z>Uv7etz3Hzmx(`*DwRqP!hR{WK4XJI|K_SlxUO$PR`AD@D@%b^$%=h%lNfJ_h@Mh0=^WEHlB`F)*nO?qTk~a"
    "V!<BijI81wjHTWb^z~%0k|eA@o8cYx^~U4%b}n`y1^FQluO_c`@waP?P0bC>F9?;oO7o+V^4UbBvZnt2AY<Lg#Dd=O!LErZMU9EO"
    "zmj(S&D1d^+$T9cb4W^LPE1NrTsDqf3}DaD{+jc9831+PJcZ9h6g-2t1#J`9GqAb+Q`Hgl>7SZUsbSO{<|cac*zM%#XbLRBFgjLs"
    "km=vH46L|(0T|&Dhx4&EFq8raGZ$eR5?nuo%b{sEjE++s!1zo_+iKc$->%#6%u#rz_~J#1<d5BF1~J&<-VJ*+`C-GWzMS4);L+6S"
    "6DLlenw^ymu1=kfzR-WO%EvB$GqmY#>-cf|vNHFN*ZT`m&qvgUXsMI^1j`*;GWvgk8;DpoX+iax|8Gmn^z!lhGqd)M8{hi2Y3Q5f"
    "WA*;R)&e!24rNyHCwAu8IZlT@e|``?1YMX_unyLNDdyOW0aQ9Qj+QYiF{aX-Q6R~rKYxA*bb$}?JuP$KD04WH?8s<6;5~e3-0<6n"
    "HeD5O{L}pw=CAz*-Ym?FDzJvPMU?8R-U-L<sj}!V24yIFw!O!!sGlGzJ&BKuc<ug4hxeAzo1t2t-ij5#j%(VZru2!jU+tMO1C4gV"
    "op=Nq?Z<=&BMBHm0hJB=7hEfvM6^?xoZq#TyuAnwe=$kuoe?HJa<Xp#`_~lK*3QLdQdL28qyc{WLF~`WSWYe27C17^T)}`9zXJ-s"
    "Qhj$+^#}Vi@PHTbH<He9u#73D8@0MjG0uzy%Sc5`&1WKTikw|kfjeM3!+h+Usme>h?v{i+y1rLNMlbaJk7sFWFe0#v_;rl+pXQM4"
    "25Tq)1-!*&2~@5Vbqmp&f(Xpy{z5Vu&1aIk{)N{0qX^o--4~#^PD7>|!<QrYGA%Z)$6!z3NYADh<0>Npe5hJU;G3~$NC$tvx)#H!"
    "!7!2e5pnE<(`^y_BHe>zs-ynUb=)c~{zJ93`Z<zciTbGlL-rS6d`@ewJyOzGYnpwAKXT&N?=V{F=gDASs&Iyh&slmfXb~$J^I&D;"
    "uJP{f<99W#d@y$GAFCR6;=gt_tomaN=rVp};*bP6!^q=nlhcL-a`k~j(voWvoDd{oNaBcQ+RU=`-NL+?si`yb7QSn>T=srJ;oS7}"
    "xrGbfe_=W0Kt_F)rHw^-O=|Ak!IpV*b5m=|Eo>~S>N5_YvAz~*H%CQQSOX^(yH>N&)oQ@bANM508e2Gb?;U;VuuF=w#LC@nq2lC8"
    "v+JxuQZ{@30McZxa-wDU4YIHRzkQmQrHE#K$C6xwBsrIRs*xmJs&-fZi=x%bVIugPjFm3>V@1Ljwc;HJ)fz9K1W3Q$nHURtdQ8(9"
    "JCpYvH~p={9Nf-A)Svmdb$YQdBD$&Xqw!pe=3b!){Ikx2F?>{oGscymD=2`&z*exg8txN;wyiNB9)_!?;6BwtXZ$qc{<0A9pA3%+"
    "^%NGMf%}ij5BBiwa7?ujbOD3m6fgrUf&<wg*bgjMeNg>~XV^IOV~wzH;I(NDyd|REqa_Zthi~1RD4vemyC&3Gkb>z#KK5e0d~8xt"
    "0pl~Bh`0Zmz~3SE1%ekr5pF|EXCNgfSw0xw1+}e#j|4MR_^jC<?N*EV-3oA=DO!=4#i~<uXxkd5gbBZR9{vSt?t&Vk;{j$Ro67H2"
    "2-gzfn&aajExx#IHB+;D=N;gC6e!xJT)KqlSK|0xzA_bBStV$JlS-txB$Xd75JkTEAs~35arUr;iHCm!8yP(leE6-Tr-WX=nq9t_"
    "efPulC-82+sK^`<u!9dcx^}rNwA}ge<Bs*gisg077o5L;?@+(A%6<!$<JhwZ)N(kxl5)jov6!kAP75YAsBrsA)U+>Q!p}*E0iZ&="
    "JzPQqPzf8mxX`QGVhpXNh6~rzYgdTxfAh;_crz(1Dwe)svY}^ZqxIe{ckYP2Wa~xZ&<!S+pI+P9C$RywJr)dOPB0F*ss@f9Kteik"
    "O4ZCbz)ZkxMxQsLx4j-&7{<hE)tPuAORx~$#xu^Pi<O66Y%<%5ZH6lxmzIF7XZ2H#LC;}n`mhpHY@F*wl#`80TPTUQRp_KS0F)j)"
    "s0{4pY62W{eCKRgvBIJ_AT9|T#g{~ukxp>-8P&BIPma0Nsq?(;bo80uI+~>=e5m9tdWx@G#JnMOMDUp>Pyirf%*`1)Fyt+$h4bEI"
    "ocr+%eU<)2C0Du7S79313HI{(JVj@s!9~u)@GRu3W6+ti;mygDfjx70ZBLaYJ;QyiJAFwt6Fo5mEg|F3i2OIzDB8DW;lFfbcwRSn"
    "3m6;vt*k6t?CiU~X5~?MD>pH+unT~<bD2TGJ}STljfzZ4%}XvgbVrp;@2QQC3@|oPdD6RUaNUnBTt_CC`$BudnXAg+zF5D$eW#<z"
    "PKR?mncKh&%`Xw%lkA!^VF{a#)&oltBcVA!(;P6$O{Ft|oo9xBT7@-Em=U?v#rBVbx7i@og6bN1kb;IEzKwS4=?P;ItvV{3Il}N~"
    "hd>E{1OPEMf=0tPOF>7_aT$CAI<~@>@Z~a^0miG)+{8cN^HsnU{%aME#=!aplAXoJveU?_cSKP)v`Te03|L)O*_s1y7HGuN9G9HB"
    "Z>cJU-ZL--^>YBPSD|&}PeIquB)1Sdp|?|n#z8mAmXhJWh~)}2wWdf`7WqqoEl4!MIRrHKlZlGX!YlA6cpqN+9(@6K&>eUJ*RyBa"
    "W*#Xk05@tbTri=Rtb$_j4u7v&zY_cc<@kH$dh`W9v!?i(Lx?M&<!Ye1kgR(8+=@V18Gcs-pa@H&9UJ73tgRgN->fI8{V7K}E`DKJ"
    "`->!?l7u>$jCX%3c{@V{yv%?7&D6IgW!kaw5x*^5cysg?xbKA|rm8xwvg^=-@cf?FPww;$pK!Bf*5jFr;LBYVPvNp3n2U8All+FR"
    "UY$M>a}-6-q`x3%9d8Ajy$?Lf_F>l`c{-#07_%a?r*$&Hai%uWxfxw<z~2)$bRD+k?8C7)=Pdhc#&Y;}V{&VP(yPB>@PM>N*|>fc"
    "L(8`AD*)zq7eARY5gy*9hC4Ue+5BYIjs7rlqmR@6Rju1d?3wyG^Ao!Y?Zl3{lF)BoUl72~eBCJvkH+x5=NryW9(Q*5R(SDiNkVRJ"
    "P_lV`Vsh^J%6X3NKOC+<-cWUMed<H_U>qY(FLmoasDGbE)MAwSCH(~>MJ+nun3Yeoh_mO+E!rErW>h_~bB|<~5wp`~6lBlL8h)<X"
    "SlQs<-6_DwJ8(g8S(omUCZtSAjhs`j{Oo8N-Kn;#Nm4{m5~+=Sl+8x66@k}p@m!roRk9t}&xx&IDHY4n79dq3wOA>^>Goo_gX&7t"
    "u&m=CXfVvD?Hh+?o`%P2Xoq{hhOWGK=H4%1%kQ1RHJj<#496YPR+W*NDl{vT3{5ex%Qw>O=Z$u<`ou9ae~RJ^Je*X&Fm|JQ#m!rX"
    "M)u)>S(@=mBH{kzBjK`eBwR3pE)nJyr7%a_k#7Z~z~7cK^ets%=4jzXA6|{S2Y})c5XJ9{KZU+;e(=4krsDR+eHGX5E8kO~bu)0>"
    "f>ewW{JjNU-wZ23E3Bk@<HF&59DXEPDNJ=EBihwiO)LQMK#=j@d-%QepWPom{N9EQ_lE;J_wtPNGI#zb(neRkn>+X2D$AAl*KW&#"
    "1$lW33M}&$78EQL;{GDZ?1aKvlA(>ak0gEr$omaOQUAaefvSXd+)G;M(7srY%2YoUJwrN)jB=wwb^Jd62#=R(V(FcLCQ$w#J<J?-"
    "cm41~5n;QA-29hnh|!pafs=YA2Vb1kbTl&j@bC@yhOy^z`g8{MSsz}xm1UqY?N*wJe)7FfiHS)C@bzzNs^)vz@9mkA788>;_Z@gU"
    "vD`Yp0Upv538`|1bmlGSjiXVdl>9R<Oto0ATxoG|ux^dg#Mz&a>V9e|vBmIRvisPzXmxYblL%j&<3GIN@ZtB@k2u=fOS(O)PbhlZ"
    "8y?{IT!DJ(?vDCf=E3(gJ<euicJm&WF>5~cx;5`AlT&Ls`--}(^S(dVzQczR_~a2;XpEHGLo`sdZ*YE&j1=C18|gxB&--Myf6ZMS"
    ">x=J_6k$JMJC+FEhMVbpcIJmhCSnM|!ZiXPurqY9=m!Yv0`1Gr_|U{e$NsVx`<f7z31iM<$&g0kNSpk41T-?{ZGX~kZp()wUVlOD"
    "rQ`N!!$iz`x%w4%hg*j9@J{Mq=_$l(Y$<q+JxT9!(E5$*AfivGSCj$4JWH=cmQNL9L@=rl#z1Zx`Q#Q_{V@$&geeBw=&eMXm`*RJ"
    "O^_b)F=yNt0%z#`w$OW+PTbd&4XJjcpCZy8(M*Et+mmPLz8yuj{bGkVZ`ocotasv;turUC?$jBsb<OV9KQEI$DRs2>8PmUJgkplP"
    "w^6@IGp56Dz4P41J6X3xxfkG3HJskfxT02xUr0X|Q>o{x9DZok+JgsIuQ{|WCqFkQCqFNnwMbe1-FM6Jk4Gs5!-p57<PRT?XK!zH"
    "J=>c-fkvu>j@Oni{GoA@l9C{Jtnzh0M4Yb^UkAkB53fl5vSU_PmQ@bBx1l5>Zgo}V0JJ?>fewzIXjuX$OwHkYdl&5rWi#jJ_^0#n"
    "sI^{rDgIwuEJFvm(Y7W93-bc{yQ&^_LW7u$Qp6S4hU`fTVYPB6_r&s}_k(8i(xsUsdKu||p=cd7=T8fS!x$aKOQ>ei9=u$7cv{Xx"
    "FQkNZ?C3o;zvV~?yxq4h4#zIXCl<KSE|#m_&kgm5fcteoNbl)y4p~k=6zB`Xd_(eab<|`exPC(AL7AymYmqYju4b>kUSEHGHE^d5"
    "MqHXY<r49aO@ztxHc<w?K?PWtnIS8KM(Tx`8D48>8Z<=Ds0vtmYeaPOf%<@|8PRmwF1Q6gNm&{Te8KAb+d(9-JnOeK1wMsaNGxSC"
    "os6jAz0a4Xv0h?^BN=HNENNy2`b4!<E9(z5M`L=*>Xs-(599)il%;-W;Ggi=_U-T}{PPSV2rNM^Mf{CV*jzN+yOXFS9|<4njq@$+"
    "D0A((H14BB2u9`CEGH-0f5R}FofA|0Mtb_ss{@9>2MoKvVZ*(lLoOf5D08bAky+*@8OU}Tw)bjRoA0~%z#KRv_y|0|yXE;(t9kb("
    "{hmHK)pEqP(zT^EJ&TcDQ-W-(c}OcXBK5L7@NTR>&ao=a>5X;pALc>H+GQ)(tXbZ=jtx--&ZNIn8He@i6%raA8V262Z(Xrw_44H#"
    "PDBUA`yg-_o0vR$*RIjYBX{ir#^k7DezIRymS3_mE2}L&dDO05qwtT@$^KcHO7tU(uR#fJfmCcQC_fbyyICg&b`~17mza!?eS5R="
    "6BF|D6B6_3!x1?-5#ia{XyqwTKNZ)I`ee99O9YjQeGs3}5I!l5b~{arDeSxY($RmiAbv`pirI;Yv&xI7#<S5xUTtqf!+V8bnbESO"
    "*=5NM4vq~;6|)i(XO<^7Iy%%RmCsH-5fv1tKq#T$bQCYiP&P3sb6Q5mw9KS*{ObV`=7J<F%p@$#gyf8A8G+v3f#_HJe^+Y->)$S7"
    "G&*M^{h|rYHYpjMLXj7Vf;Vpj%iB_8d28-^Ai=G)LnXWb7C#0C-HL(Tp+f<I)@~+_*?zOPl-t7(cPcA$%H7<`X#>?;Zs$**fsXK%"
    "z6HMeJ9<A1i5w6V*sm9UgTpB&=1=AvUu#%K;zMzL2zt$RxCbO(2gyjen+Y0kfIPVQ2I4%A0?bp66CxlirP^nReftz1P{CawRRuiS"
    "Rx_I)!8xGr5$FTgt3vPHL#=I4v+QG`a)(e!n0*Xys?_i|Zs)r!?!tR7(RLhLidH{U&Fa^F>V^gM$(Yi}vZK?ATD;9w@TS*<?5Rh}"
    "NHl3&k+pSUY;6fzr9XSy5*yy|9<8zdAy~D@Uziu90H+lJM^I}X>X*!JG%~G;-6_L4G5%!F6HAE~77sWvvea}&I9;d)5!o@hE5gfZ"
    "c#|1%cI?kjBZu@3lEXV12O~H-bz@3cZQ_p1qL$scKOV`Q+7zm&g=5id2oKB2AyG)<m~$+iY0e)-lPLHW1?`PbHy|PO{{HkyjoTYu"
    "S6hb#MipnpMwin-N{=`*?&7o9hKN8r=8zD20%sL8_xB5L$j(g9E}XtM_xodcEh9pFtMC{MWA4yNB7kgf5|@rk4dEX^EMG@=mah|m"
    "7C3;mBR{Zx1&`C0fC%AYAAmOAT`I<$@&WDR>9T~`j_!0X;GN+;+fe~Trz(GqN(o<BcIs5ryk<}GKdi3|VY|~%WKTKKZer}gbpwS&"
    "kBMjA(7$0{BJE*>;U1upKS5x-gY^hsH!9w;YGA??2Vb`PqOx-lDIqh87Gcad<_(yLD3D5+cyq^zG;w!*9j16^_=u=wMKgj^+(xxT"
    "VB8RdJB-IA`>W84VTk#uj=mylX++B?x0K)+MawXD6ubz=Q+F}8qh6oA(|x8my5C(Bj<AyvA8RnS;LRa^IwVwcKVW9FA4zW>tOMf-"
    "MlE^;SI`JI!6#OD4C^>m=qsFMaF@?~(OzzB=sYrAqF^K7D~4-QDcPV&vFT#$M@IX#3D(kSFTt<-1*OU1F6Z;%&5?}<6hOuVfblay"
    "=<l%N&0*U79&~4Cy-%afDgNdc#!*WJ-~581=}?4u)6yPDb%!g_IKepwcZHk-e53dOly$(#@DhRNjgY(~v6S&iM~uvpKYeabKB%eD"
    "CLatdT6blXCi!3#PCn?fW&w~a+EEwkWzb=XA=7){r0G#rDgRUc!3FpQlQDUGeVA=+Y=C2=#KgM9%0D(5jCmIvln_MpP<8;VApXRU"
    "V!n0b$cK+9DH%Jqq-0Eekhf1zkdJo|r^p&HA}gz@Da$Rqm%DrK-dO*f$L7(OMMp{G89w<_N;&S|Py}Yj0So_zKMc*zY;4TT9$Jeu"
    "5HBwzAnsr1&fQ6^u1-zu-#^vK$H&Rp$A_<dVNgM;o0Do=bRfHcymzJgDf1JFXl#!K|G26Z2?ZCbW|P&EKA1bb=8KB{Urn9)V-38W"
    "mJ^>*P}g*DVC|V1OD_xrrfgGcW)5)c8QHx{#`r!3ON$CtR`kk__3;jqNKz&a=({+3(5Ae+#7M*!X`hUwKta2;BXe3Gjz(Bd0)?)a"
    "TP=1aa8SP{HL0Gm0Ii55rW$BAd$~QXO{LY~%!QIvG`0G{=%(vSZ$6{vA**`Oq_C9WOP}QwcZRdF*wmTN7dx+dKM#P8H#D|$+c;u1"
    "e}b#3E|@D}MWjWvoLIcYFo0cw#(N-+wBUq#WR4b^=pjwSy~e@Ewu@R5c5h_`a79~!?Bv8pW>~Qk;Qhz_zFJWP?2?+oh747Vt6y}r"
    "AtyC5Zv5kwe*;T+yQzM}V9zm4%dXYsq(sF)JI5%yEWhS@$7nleC(p5&dr!KQtQ`)Lv+UA(dxQttIrm>Rys*VhF{7ekYw?Zq*-iPq"
    "d?Nhp<W(z26isvWnF$gMEjsor^^Oje8CrF;O6uts6UbKvTL#Xu({L=W`WX|5<S@XJtc++4i4gK%EpcfSKQ=;j7FoLrl^eHn`THmA"
    "`8)V|UwSFM8%GM!F+wa^2)w}h3D&gmq@U^xyhS^rrEBK$_qW*Vq|yXhSD0VfSvq*kuh0xBHvdvhW@oKvGseZa5S}lhyPL5T@MH*&"
    "-VOI&0m(3zv8+`U(v52oA4#ayXkt@GnNTEh`IX3*TaWq`L%Gtki9MVk*woGB%~qgsmd4>ak$A^PIu{yQdg&v4twKg;riz(FSJNL}"
    "Tl+08o_?Tc#EnI*56ABVDR)Pd_pPh%mpr5^cl^PH-TvWIZ%>)^`{ady+g$quRG({0Sh;$6)39Y}MB=gZEcz686iF;uh)ExgIH^FK"
    "i0F6=%o&c6`-@$t%b7?&eC?l{(eFJ?2JLDz^_-Nw?|8$R$t~AL9|Xz^#kt8PebOWPSh4HwdygFCro6tjVgG=tpI0US4x}w@ZPop%"
    "lhU&kQj*K?iay0SQdY#;)RBj!Hf7A8vCwI;t9{4nRpzz@fg_tgpEl#j#LKgXdG`wSa|`LrIIfQwV&k}=Y3PdO8+})w%2z!fAJx-O"
    "VP_%4lqc}LeUIZK{#H+<f8+CEB{HD+?lNt8WsJy!U(ZCFMOIXn{(2^9ucu)7302uoQwzZ2e_i-;lPtSlI<xiLY<!NztI~5ex3*SA"
    "WyiR>{4YzQxo5uT$n8URmFJ&P-HG!fiuPwmX}dG|B{_YAQpe3K|I~_!^Rt8#OngnqKMycJI=o~m;LoD=lS^*HN-=+ISrHYPYY3Ed"
    "^a9P1<@&pSXbvp@pmfeFZH4nn;iNK*Chh2-QL>;0wt`A>Iw^B9qSvox^bRKr)-UOQ=T3+88vpeLm!IA}Se1oOB?IB#>=mIdk|nN_"
    "><4gelayHlrHti=a$2eSo*k{~O!t?nX5Cpx|3rVY5ZB)8q<%`z;iCEbMLu!hh|lvTAPYz5coAp0eRQOVZ5%w7?jdSx5H(vqQc#bY"
    "pY{xioFCC^uIW(y`fE)0&>{NF?n_$2f9+mJD4$t}=PlxtNfk9C%`{s$@lkONf|n+YL<xQDr7``qmnN+A@U-lSUhpQc_iE0bex#H*"
    "X$re`Es9SnaBg?fh}Woo^AF~|Gyw`2=o3u5G`-OL@#nrFyS$%vItrC9+OLt+y%__efEled155j*4u!Xxf0^_fFda5<^w?>S7mm6&"
    "A4o^_scLE-LXW&&*C%UmpS0n7$}gTN-sbJTd+4+i6$OXpWDl+_9#(}%k}+J*c0#LmcTzJ8XRnco#p=e;Imu+e8+fVSFhk+qL3;+S"
    "g%9@iKT#PFyD?|Y-i=@6({Z5U&KlTa(s*p#)@P#>zL%W6c1)f!0n_(HYu^oa6|sr`(K{>M-f45lNbee(3vv?*B8%Xyk*Ax^sRtJi"
    "7&h+u^o(^=(t&-y?4qpdBJko^N-v*erO$u`$y+z%G|Oxz*9=;g?wmcn#6K+~Bs~hX?v2*KeT<Zx>+7^G`>1syT19)~rujhuULmd_"
    "KW0r!owYNuS8V#RS@HAwp6MMB>K`2p(kA=3*eL9K#8>z>)`a9r%=40KMtTj-w^#T%`ni#KTO?Inc~?Xi$cYt%cCRtqKD2ukQC;YT"
    "WcS)8>|Q?*ovJTVS&X?O<daj_BMi1NDMTAAqC9CF59dwKrS~C>|F3;vp8V&&;P?af4pYIYaQr;3hk@w}u46JA@XC8^<M^`h%tSw#"
    "_okrA2>;wHADMzvbsXI4=I+z8L)`FqcQ*w^x3#iI;9b#pv@>+Y8ni+z(WfVnQ&l#f+fy~7D9$&&w_A7l@WMFv!~~aa&fMW|zLD6+"
    "50csYIM~J3NbSAV>b5fWjyeNzC#Fk3JR^F*P-X!;nyg&p&N@cM;A1y)bL`H*c8ko9`A`!-Wc;e8v5Qsno99ep7Jv%40`!B+X&X2T"
    "G^p;<Hq|f{?84EVv1p}@Bj>+-{Ve}~j9^;KuyJkO!PV;Q@}i0wcx%+%<qux$TA;df=LC2+Y(?*~#yNu~UTeN_Vjg_I2;Rdo%|%p0"
    "NS4~aqlz>HF&omR08ip$W2<uq!doMLoqPXL-1PEOw{PzRt>M+7ilTm5Lk|o%ygX<6<kWq9J~4CazfxsxwKalGIf=;$+1c>c;O|?m"
    "JdK%IweR-rqhMmnSm&_B{;`Ai4L-Itt7U5DDxNC6mz=_WL{+BETNBfJRZBpR03UBJrSix1vlgryR5N7Fnkj(s$?4+UGt#qe?S!Vh"
    "@!5TdC5rm)kGK@kl~`Y(0_o-SUNo+|@bMJ?GkqrbQw;#B3azImY!LQ43)#xrs);z*f&pU1!tynzfn8p7T3J_MSJx}%$W{8VDzYRc"
    "*ayd0;L{gOgV+)S1<NOuKb667d<se6BG6|z^$%=hdBnBjUeZE`_MtvOc|W;rhH%aKvCD{Ui4WgQKf${t+H6|3jsFb(^-&knUD##o"
    "4_UNb`=~F|%<465rr|R-q0O(TpLKfkxt7C+z3>?uP&+dC{v)Kn;ccIp)z*0ZI+|B3ENA8rxS0Qhcn9aSH8C^VnwBhq@0Tp$BQ$Y#"
    "EiJ;4d^n~OCW0@~+YsT1yN{zmwfFG)Y47132{wW>?LEBa+IxFPf_QQRC#h{gGFeLmxDm-@{rFzGkzfa*!{0M!uDv;KB*-Up_&D@e"
    "+Su}u$hJjv)NQbW@GnG|((JE>xB@T?#ubIN6@V+jOiD~@{f6n)`mF>(6vpoaed%pnG_BDsDyeUYG^W5rx>YCsuuScvzW<5)OZEd#"
    "Qb+IO$eR7sGMyW{W!f9ETiL1PHuOiNYR*$_^`lnigBs#UByvBgllE53RyLj7%XOFJcmAo(N^E6bsd3>!)EhdB;13nx6vl_w5j=vs"
    "sg2WYrT<hv*H*cgX{+3~vWrO-R)(B|J=L7<BDf{trz@#=DAUvzM{qa7e_!lD!}z?H3bk8D@XJXpQJJ=uXe--9=u>0_Kh=zE1UDo2"
    "(W*ARy4m>Vs|DCcp!!?SM==mM!Rh4vGJ5ZKAeaqX@q1LYVQp6X9tTpVakXmgsP4>1a%po}{r#2zyB~MUqn(UB{DXV5K_6D*gw-3J"
    "@^K`G;GLvJv<G>MLL?cQD-X%eH6PZ|oce3tUnTiB-lh42Q<Db_NKPGG=VsT#*|~?E+aC#~r3vwU`^MY4x!T#gxl#0oXY4(77WYhu"
    "{3aL8Gg1|NhICYGI_dE%V8z}8hVV7Oj#3J}OYnl;K=N@!_}pKcoD5!srgR*gomyPjQcH&`hoza%Ov>$Fu>5%*el9~Dz=%bxHvdMf"
    "Ixv`y<$iycV=vl@`cu!2XA(r4c+ZcykP#rUlHkNqOOcf1r-+qyq+j9*#-?2*6^<s79XoUD0i15#)C)+=UISBw>ySz8{%%q3US&P)"
    ">)k~_UYl{t+B-%1yv|v12J=zR4r74mUqmw!ytsTzRuYBAw!|Tma-nL0k{Fl3fVMWvGd8uh>StqU-8tRDcI?2=61l5=q^wt(wV$Er"
    "?+K4<IL;|n>PH&)l$CdLpu2~Amd<vS_vvN}68$>IOE@~T&e;{ey=>+=^SL;RlH=?s(4OAS7Y`GQ<w}2{e3(RxQ&n(fF2LtU2prS)"
    "j&55nUiiV#OcD@pVHaXyoMj*z&`Xx(om=l^u<-dz;M}>p5vcCcZSGp<sZCua%nN4rk|`HGSh1nR+R@s=wR2!}4~eTYUEC>eYSuXb"
    "Xv2V}z>#MiGo<tTcvtx&F2|uU$BHLX#w4N|7uQyp`t$EY>gQ-Dm^T0FVBR68e?x9H4Hv<OzzSF?-GjzQah1kBI)mTg((wb*t`vfy"
    "E&)TT5zW!)^}k@J2%b?<yCRAOpqrsfhEuOlemuR<96qu#<*@V)8IgEowLZ^lvyUq&iHj}iizvrafa%2zMb?S4wi<}`eybjgrKJpK"
    "_~^QJ;~S3F<m^dpP&O#yD}(d$g5L$_<_7<*$qHs(HGEzgm2}0&J=V`HGPY<+nRVB+;@&ZXRK}VkP(UTBS2H~r1&&9>MH0hkG+tQz"
    "l9Za*Gl2&%Fw8TyvTyKQxc->4OSWfuUTay&*ob8B5?}9paNRMxyQI5?;or6sDxO<8T2{>}SzY4W^Hdl6Ubre>F$L&}q9LenICqk4"
    "@k)u91Tx6=M~pcxD>lH$P~y}rs5aau!_&pTxvQnMLLOch(W~66Taaw!dr=3@rmJ6NsF!b-;7)Sq@cxkzy-iKv=b9U`ywN*4EAB?g"
    "na=9V)D>Dp?IdeZhUyMe#tp!5YK7VntxZ1>xSMJt_>OBL_~+kcqn&UI!0=pXz>Q?L68s~uAHx5ck8Q=bb0Pfp+qt-=_cOUhip18r"
    "h%Pa%$fikV(qJtuVp!5fHpMb?xY=lR<?l>Mpf0nM2%HjKVtr^QjECW9A8^*f|D}Z|(kmD<1P@gubHU63M2FwYlj)~wT;WTAlXU^D"
    "Q+Uz|4g_+nfqiaDy~){w;ktoo@G<<Z;lt^vs(y*h@b;{e@asbdK){KLMK%Eic3wX@#eF@&fBx3Jd+0qcI);=?*;2V=g|EwdKcD(H"
    "-yH_F-zr=Kd%J}8@6|NlH#wQ)u@OGFskr~(HQR_}wu8tlo1&RbtUIx+gri_mw9SH*VvmEB6(}fLU0(n7sD_2A74Qsvojf%>Vh-rg"
    "Jvyw{teGLt;}1TZ_u%_ZMxc|CDKAe%k9$elk+64AJG)4Z>d&g%^a6Sksf;FXPs}o*yozuB<tKgT<N^<>Zol?A_g%sDvW!80)xn?f"
    "t-JhlYy+W}!IU6+dkEjTD%c^GvBlLpF{3p4=|H#Vl4){_$qLNxTXLm&yN6w=^=F{<pS$IgYA1mw;cwUApA&sO@5;QQH_ltQH8#rm"
    "ZKR|)GcVYHdt%82M2CBscM<(%VI96~QsGD!--$gepc<ZC54wEO_-<5Q|I_(p8_N2wuc*0SUi@QxNmij`SfCA5MWj|l2Q-y+>7D#}"
    "&WMW>6N7?DgdphwHx~6Qk=w_tMLpX`c3=!Y&kUnHu+;<pL$CbJG@fM^-)V<r0I*Y6z@fj<?aZPrxHG*?-MW=reK~W?@xiCz`rE#>"
    "8=_FR+34iei^8ksKW-^g!B2MP2jBEHK)h<efuVbTF0ir0oo4Gw*Ou63ro`uK`f{G@kKdAbHJgR{@+IjDvRJqiXhxb7@0qaD`ztkE"
    "OHFk-2JyzWCLj8qsvmn|(D!h|ZPh~Nyp}Uy)WuW6c2xP63<lK)h9N$H5h&B;LDLqV;adm~2l)}MN@mZp38W&2*vVdI&uT=e)ReF="
    "adi4<RmFQW`I{{>b_udM1%KICf1rBU<%-xk_2}j&`v(A}o8QQ9>r1{WDUBYVm^!Xkk3Nf&ToS=cNT+@_p?XS$m-9PM|6Y?XEdqsy"
    "{94i)P7O_py6)mvlpdPXwWAS3<_hLa<b*k<t2uMT@nNcceT$&v^b_?+RWE*h<E6}1F!u=jOxy3Yh@*){UkbhGP_7H@#BoFeeWIqI"
    "6@qU<@W~j?4iw-O1b!aDKPT`(0(>TcKSl6I1U^`RpVq*Uj)>tkJe=|;aNO<(_IuQ>p@82*^&Q_X(;LItT1~qIj@o4g5O|#cpFrT4"
    "{zd|?7vRS<aMql_8-#Y<Ro|ht<S80j@yO=FHCd&mQVY6|YCSN5FDPMs{#q1|Wy<d5{Lwn^Eyy&M>%&<gcmlnZ?S$Y4WQ1b;U1-$U"
    "P`$C$iw~I580DvwgKl=J6{DNXtB}}}rCg{#MHUif;L`bD<aYni0<S*%><f77QiI&)wuyA^8&N`TNS-nyBOtDBe4v4Kdb)o~wUeY<"
    "dUJw2-4PA!fZ`aYv2D(!Tj_3tjxWsF5R>gW+`qD)6s$Kkv+QJSZXf0o(I?b)L1$~3g|S(8J2M|yOsbt&L`F9>VNW6cEh);;gp%4("
    "rdp0klAMA)1>eA%@Hcqd&;71cv0=yOlisg{U&9^1ADGs^s>>@lpTFd@le^f*NE#`siR>b#2huvQ+f7In6g;ECtdNniEB=mrmVuZr"
    "`BEmUUspYRf4`)~b;^-Vr8d4&BNmDbWJBqb`SCsDyiF1(x%hd2p$#V+2c4Qw^+kUtZ>QsHM_*M|pDNl0L>oFsSNAIMvRA~CHx<K$"
    "GAqff$fH}(n~E3S6xyko=adQY6QfOv5d@Fk5xMY5=rr(@uPEFxJ8Qt95vMPY0vCdFTtX@fGj=eX>~#FxB^!!{ZY}y|(dbj~o-8BH"
    "R@v<D9f<D=#5xG$f%ZWMTp5YRx|V~ICy(XOgT~1YL<*$fbJ-^N{nf&sfQ5Z8zr&Zkif0s7xAyaf&8~^vL{71RzCn`wOTWW&`(0kU"
    "EU!2I>|pAKmaNL{S3)|9!$xOB707~QWEaCToyj9>(<fJYnNFU^KQ2{e_1E~tX9rkVuS=L!)O2Nj%#6@%MUhMG7@6IY&ql3<KSBfj"
    "l|81^#Z2NcZCcA;i(TBFbhBDmV{5)*#PkO(_zkqh6Ryx)0oU863;GpJ`7y7-Q|=yb(V6=>S_1U#2fl>y$Phg>cyA3HkAC3UX2Fc1"
    "6GRWuN_B%`z#^o%UGkiY^i9Z&qD#4HLQOAXC-DJMa$b8D`|B2?5?k>mlhzw&VMTZLJv+srhntbRrD2Fiu(Ffi1ed6~@`Qv^iGf8Y"
    "Lo3@jLt{5vM~^htGA@-#&2;tXATG5`jPmSdVCQ6znH$}&I5{{J&>#~qRb9NSWv<>m+;KGtU)6B%R9&gxH(zi7#-Z=%!Fvb8ap(tr"
    "XF=>h@HaP;REtJ9LEr#8ux3vU>UC%4Cpt<r5%*fH0$ymvx<+{-nl#mknG1g9R`6LQfQ(gMm)Gm7Zb!j+^Bz`y2ge!rUF?K97@ttq"
    "rK5?_)Q+89?Ht`xS$jaUv5DdW12=oztIEE~fnlguT_wI&GFKlP4@Yv!tx^HBCTlqL1z)OEh*R{5DRUkf$(iIV7>Cse`j}9+K$ulJ"
    "%ZMEGr44LlJuHnx{VikDy7%g0p6`(yW89ZDu$Bc|0Z!_i6VlUO7HeY>8COtm*27;uB*|ZCZ0=@hugETTz+=LkIZMZjT`4E}1`UyH"
    "E+H*B2CecJn2mI%*b_<Ziuz};5sj4_ovsr6AL)2eA%b6{45;%MPUE;{GiD_nC$>TGUnx7#jN#xMlCg}r1m<uN|2fh|HZU=9ApR~^"
    "I68UzI65lWmc&7W2++~T$I(fFZ)8#5N1FdSt{3(Znd4PX&M$?euC;{En7(Tk7124rYeAW#O=`NWNnn6cewU0~`|jBp>@MHX&Z*rq"
    "Biucly*sCNi3{*>$Nna!73||?Q(|Pz9983c9UPd=;I(Kkv2UO{7mpY9V}Pv;6DABi5@(Q4{(^s^PkyCXupj3xt1f{x>eGbE=6Cpx"
    "@jzHltx-Rr#Y`uPdM`tg$Yg$}rQDzVXfr2QACr1x?ItmH3ADdmU#DUV8#366m!QE`mJnaw#n7blR5F#^Q@KJwGqDL|u!*yBV*2$>"
    "R)*66bnW76DRWcUxI1AFI`f7O;><~1Wqv#4tKlf=ppK(QjvCpq!7wB?HrS9eZ`!oEF|nvP9y@FXAk9}Q_TcL)C?!e>LmRFsA3nTd"
    "Ew>NEdcS(*4G;2oGY}q4@WgVl++4v(D~1m*Uo(_D?Dg`c7r>>+sj1X8dIDOj(0F%5Dl(W1+tk-!n+lCSaFDvj>_wl6>8HSl=!IeE"
    "$4f3BNB>D>ekM3L+{_fbRHs+|S(|?zl+g6gId4_p!*%HC8%Wcbk8s8GGq6hYG|O<gyxpu-0dV+$K+CG#@L=Au;`pr#dK9=CcYx`Y"
    "&$_#GcPyyROYUUAMSApgpLK1N$Z+zThBJJlSuum7ixMgm{7SHo_!4So8HdNlb8`1PX_@PaAh<fGX0m>w;a;>v$6g>DGQad5Cv&Lx"
    "F>^QTY=9Y&xjR@W1HxPY_({Yml+MnbjYNNU44z4E^YU=>q1l!@BQ;EAP0a2YnO8c$W6PM-fLu@Sa(hX6pV8MQ2{*QI4u~TW{WlKx"
    "r3#R=rg1(b>-VG0iw|OwXw6`AO(G-6-Pe45np2oVCtE*hP(xy$S#gr4y_J(oqFZx&Y+2Rv+xQmxK*GUs8#7qZ-yCfd;^FII2p(AX"
    "8Q^K}WGaErox&E5AF>C%EA&R#6x6zyeu+KaXg(AoNC$Q_WsI#5Y5R_jZy~kUu!7?XX`g40{Ok6N8NH|8|IxFMY^8Peh>_J@{Bz)q"
    "K~K(%8+Yc(pc{}GlRtH~U-qzJ*@{`yNp<bpi2iIuUrfKoH|$}rB$B`k&V$tN=gnx|+(2!aNu*9>qZf(5^yFE6ioWbuwj(bL>2<d7"
    "FDvs71}T}$ZJ7fQ**MsCbzcpy&ff};@7WI6nf>mLFgL_w*&2J&5p^;BmO4$^b4QRpTp`YykQ$PaY$owHGb1?@3_vQ#{<J>=n}@r~"
    "M@$O*BW?e3^v1z8FsXS=fA}XnxoriA1h$o9n&BAe46*OJ5#Oqg=!xj}afH752SneIWMwF<X_A#8N3{7Yiq|jr1}2S=yAE$A4RDUg"
    "NR-2|6UOuhJwW7&t?&eVRyAe<m<X<6`iR~KL{CJw#R+yI)5N8s70Zc8On60BW|AHZ(l}9DB1TvJ0(WZ<4Dv3SQLt)f5=S#E$Ea8l"
    "?G)`|lhcj0iwahRT8Gg+l}qL%teTp&1714jzvbIgDf5BPNU;H63=ASir9>6Vyj`#~(HhAnpti+mSGr8jmPV?dFo(EgZJeb9$aVJ<"
    "y?E`%7gY0pqO0QL`&Y%qSAkpo<Krv)$Hn*OlKZ|_6|;76)z#>)er;dk|HM^QVrja<&Wt<#f%vHqZMyb|>evbTL&=8*?D^{n$ADRA"
    "Od*>J7rPZ=f;T;gsrDP$Gv4gnfs%D&+)E-C<8@I2LYNoqZzR&1G3UhQK+FKTyY(@^%{dAmF0h7=m=nMTuB;ybR{?1?=nm|8uMb7M"
    "VR%09Zm4#}Q+LhiOtYB}AHx-=c}wQ)^2bek`}Z(=<yyY;VaBDek*Sj9Ib7MlpIz64gz(Rj!j7z8u)nXS1@RKp0#-zb<3(XgR14m&"
    "`b2x&jmH*TQno}=zr?!$ez?3zx7ke#e;Oj9S9XU_Q{&-_?BtvzzV&R+VYqecv~-_FO0W#Yj0=u_R%q^@)cAU4u33{F+{5&hxmC<Y"
    "U{sbAwK}O+;hyw~=Z9;a{FXjQ{9wBL;;S)vI-nzBFg43kQaQ^bcuU`slDa%j%Thu}cnmPgs0tW>Jvi9bWQx)5>-8zUUXwvAEJ7v}"
    "<D=A=SM-lp;iD-;qmSD%@8|D~<k>xUfA3Y?Qc%09yeB-GpOs`Fk5WX&q{CQ!g?{$*4jngaPgp)Fqwe^Vk?;WgmN7Q>txc{E4zT6D"
    "O57I4>)-OE<p>{Gn969DQD|qIK2s;I8BP4|sz=ex;*mSbJ7i>Zh8sIg$2N~oaF>FQ9Y`a`ZQP%*es=z%w~OHm_~spB9MhcHyU-!f"
    "4%_!=vQ@El$ih<)KL+}nHD(r|zkSK77RaVjYq--ye?>-lV1G6hjDS-S<}VZ)<)Ra`6ZRk@tzbuITrawaO$Tp9(d1M?d*&h`3bmD$"
    "(nqP3aPn{Lokpd)1oi-dLC(>@*N+y>Hi1p1?1SzR%KUmW(*_%_p548~v~S&t!5V+UB`$!Hv$?c|s<_>64DaaphvmF~m=d!&^hD|="
    "|G9Vx>w})lp<Ae%1Y-;1jGo6n8diM|KBLES9f-YQPkFZAS7Yw0{AlEA^)|f#?`y)<IXlb`L1A1+W!O5@rl!_aX>?nzgK(|Rhj=%+"
    "&X}KYF4#KBEw!#LmFT=a3e3@c_?mHGcN31BafIwAIntRLpXTcq4PVAz9z!#PYo9cd?#|wN?6JEw>}{6I_}SyDoljk@x@IeMSS0?k"
    "Qo)CxMDKu2+IK;G+oBFwTLw1juX*3L0N<($XLo7F87Jo+61cZ|J%aDn!l&uM_vp}%#hzMF#t!(1ev|<3uTNiOP2kmRs6Kr?_#RTD"
    "qWz4(lk&l}3IErV0!HVKqyNjP!KuZI7av-@cnJtwvSji9bc6uAE#|*U(6`plFZv753(89^;r;w%+}|hX3259?`>Ee`;p_l5svXWA"
    "Br?JN{qMNGgbt;e%=`BVyf-;7!1$xoy>#JBxBwrF;p|Z!-lpX7>BsQd>j~}nZAu<r1J~jo;PF8+$Zk_pP9Qn{Po1X@@K2#n<M>a5"
    "|7?F2@qCw)<M&9lG6|Zec#l5&C4Ne@3JxT{`!XAN&p!XTq0y&4XHW9u13HL=&zW-mbH;&u{+0Ig%b)z5k7MEe$v4RO`h`_%{mI#?"
    "6!wisLE!VydL&|h(TqptDYmc?+?ySX;J<3u;mw?iz-w4L1i!BJm440E302MYHZg4fNI%-xr9S>TI~#W;Id8{lMd`Hc!OP2f4*uf+"
    "-17vk_>S!G^WQE5eOsD8%OsmyRCETIWx8x_>dNMnL0|qp^xQA0db_<G_-i*do-3qjEI@N7lz4E-38{uHv6YXoTp_FdBh3S7%n|<B"
    "iy4?<H^?(1eDL)6#F;e_nKoYLCF4`R@6+pxEy{s9$_RbAM`X{QQMSG%-e}7QV92DTISrAK4Rezx)B^az)7DC6p~o+n<QXNECx@C^"
    "*MvwTJ@C1!u=7z8a)%UOMMbcbG{Q6m?Xm+^Q(Hh%{*KcH8|$$2YX0~V&IJ#XGc@8d@+dT$zjnZnQv`V-zWV6MNVBt2J#gK3pd%HH"
    "exuax{*E6>Wi1kf1ro#$MSag_ezCyX+aW!C(De9zyNAG0w!N_+{Q7#w(A1<F(s`+SyG$Anxa#*@>z{vt#};eNS@HgPK_h+1&Bf=W"
    "(vLmw3c)-RZh!!$94{ocO0@&tyjZW%65BSdEnTo8*x40r>+e(-CtPiAQM(U1zM%b8_$0~u_N#EW>ErEJYzdU`&F^Vz4mK^>7L7Pa"
    "L*r;4XGwYE8dvt7*otDwASP|2(apE+@9*HCG!?NTvDAm<HA|Llg>!;-pZhV(VJe`1jRPZFU(O!9X-_OnNSl$>%Ol|$pn%c12Kc(I"
    "FIcw{SYIDA>mmHZ(89*-jcHdSOD|`+n>j1bjg6>q3~3zH*BO3rEE?QP5<hR$h(#&gNOeidAPeyp{GWLXqd#IztfP3dE8v`vJ!gNw"
    "Ofo!^vj%TOOvb0RWQV&aT!p~6xe>npP$KXsX1fK+yuAl5QZ~V_F|*IiEDZh=vqrrPjl}RpfV0wt*QiBZIZKj*`fnK|hk%-XFr6?j"
    "SYU{k&dpd}8eV2Tf)8i4{mGc|k_C4W1L6HXB`u(lr=Zn~4k8|W_)}uN*8ZE+MAHT?4yc3YK5uU}_9OmYY2T-a?HVfcR=W7R0-g8y"
    "PY#X3I${xNW&$4ZXeZ;0ISVus{Dp`FO1w)K&i2x-)`NIBm`>o2wX3zO9{h=hj%b%Ci0l%+oE+^2XSDQ(=)&1Y?es;PF`W9qEz+m2"
    "2iK+lmUhB)NhHKJuA8P`A{=Ru!m@B_d%ws@)hxUdQ#~L)$v>-sbCY%9?4O!;=^(z6pt>urB*;F~!dL6T|HVfH;BzDTds55ZM>oRY"
    "qsRdI8~!j{=><>1?{p4Oc9pEFsCiIUJpaQucnfaDhD_62Y{=x5Zz$8WjI2x4BaxO9WHX|_#lrsXz@J>9H*rNR)jz=^=PEb3XG}Wz"
    "{Cjwve4bB-p&rBv`};FmjLZY{x%vk61lblMK9+=9$NY)o7}4kBIP9V5!B+_s%NeYjOaHsIF!J-yKksJ#3+N)43Xy5HPWq+-g)lx8"
    ">X`}6XM?Si-Su>E#KUX)TXwU+;|s*2Sm5zGvxxBcnh8UnGlHe5;qiaAANC+Vij2=*)3+VE*vP%~ZHLX6-^2g38?3FYvwZaJ1~M|("
    "mqef0!ARQQ2eOHuv0w0T`X~N9AkJOT2)f7iAT`eXamKfgCK*$S*IgmOf$W`pY?i>f*5Qj$T)vP;Iy$-KZW`YA4anN@uWw_P&QKKm"
    "QPTkCRD|2d`Q%4Lm4R)Zg_78+{;gL2z=&qtCWqv&tzr&09r<qRx97V!nArK#R6x0vp=YF1L~$nkS!@uQ<1{GOFEG7X8@nWWLdmJm"
    "saTOAno$?pW15)f`hSaTNxaks^{-lZhWak^6w3v{kHH<N|MC1dR4qp1FpHc%JXISbc!B``gEe8z3I0>nIRsDqk1<p{{pr~DrEW0e"
    "H1vgdF9n&wlc7i(@5RGcl9Qba6!-`piQ4T1vectKf*X-|h-t8+KAioXw0nxVrU&1p3&*Comd;V4&!1v$Yw?BCS#5lo92$tcnLH9("
    "N!Apl*xd2|a$d`f#><V_yC7ivKOfnaR<{7tCI9Wz7I9~zf+Aa5O!iwH?ml8pjx+P5rZPSPhZ%nz{yDw_M8ofHub549R(?|yo4nl7"
    "$`B21J350lKuW`972E{6ZtER22be6${BnNz+LEZ8ZcaU%?dMu`hcB(Vn>L;qr;S>PB5yTUCDD&sVLK6cY1=KmsFf5hNE@~CSnUCg"
    "gs7E;7%oJuJXSXlIF4F5Lg0f0_;LcrQ7dl<e6Rq&qJcA&1kOjTJf@-voR3;Lt&LiFtS(e7*G8?J)<&&7R&OS7K5FH(HfrUu`XYhz"
    "Q7fmlQ7exrV-1`&XHS#;tU<LLjrs<iQN|LRvXuEte^hcT;)mi_Qv4~F+lTS|DLgY2+(g!`W)v2v<H06yP`F1Kt*=Tspf=5(y=mjD"
    "S>WKNd9$}}ojs2{-@sMSVnmn3=MyTf$QF34@}(8TN805RUQ)3@^1!)sT5oBchPs~Dv`A<Q+ZTT#n#VOX8NK}onKGO}(;Vb#Y0iOL"
    "K+}Jvi+TN<cx8Jax}VrX&=M>Ws9Vj}-!g)?^qu`w+k*Zk5gzjq_sm#rE7DK3qSFV-KbnD$bh`3y8^SgY5WQkvk~~B^2c@})MY=o*"
    "CsKwn*zzOM4(J{5w+JxBAPDSSZ@3VK!IS0J&a5x>&&ZY91Vp6!`#05Ons4x|_H*>{kfjHvkDE6UFuq;jOY@$l9_ix>qsmhfTpi2$"
    "gcdZ9k*y1z?i-Ne=Mv!5*-CC})rqXwh!c?;@pKJPKR`R;XpI#{2LLhgxFStC8{CC9Kn&k~dRL*?Y_<m)-ycYXryui{nIW2jv;2Xu"
    "v&;EwBZMey-2-R+15*9d(wa`DNqsY1eY1PocbGS4^(>n%)n=09!GjXIOBxN#3_7~HdPrHi4sa~f-QKo~aYxY<=Ny;3=^-Je)8;H`"
    "4IUQc>RskuQCKy=tD>i~wbEMV=;2`)ZewJaDYNbA@766vj&F7C2bm6$qC1p=3Zi1D462bDPtBwj2zMz;NC6UwCO88ZA`xpkh5d1I"
    "%|SY@PNsBnbi$Wii#Z)lM(_Vp{ss+l{zvu(DaktbH}mtQ2`Te`_oNl8@NrNAt6>>I9y37Fm-|8T4EKP{q1I)C29;S4%?xm#0r%|x"
    "67HGd7MwAxd+DG-rQNxo8sOja=fM|^?D8--_mB{Gx3Krtp>FP>q3&*>+>{U7M2)F(yNsfu3_E#plbFpmXiRpo&nzs;w0BNzEcoX$"
    "AgU3VELsFi8@Y<iVcp9H4=l4DmZ?N-@7}*3?nNAB46`m9Jh;3Y=CcJP?%NNNT6!*xOG}F@bqm#yA-_YD2O5olcUG;0zmG7gPD-lo"
    "JObFRTm|e#bRPJA)JMqE5;8Lrs7_R0xLZ7zyGt2UW|SpbW$e%_>WS>SFe-wI!WojB)D!?yDFDK6Mk)t>G7hPpra%hNx88-DVhJ!+"
    ">dF~dDx?ZOAeGS1;W+pln1GSEgfVCaCh$3&0$)x8>;&5FSlf^<zXUPhG>Cu)VW7w0q@<dfq@=;nd+JoqbZXmjZwHx=kIcavdLE^J"
    "JplW_4-+FX5nzl6c7iVv@xKVcS0cv=u=x1FgYY=?h6g}za2~{}eo7ilNd7W)D(C?Jo(deiyc`_7y<z?FgYW?^=1x_s%h@!}hcZNR"
    "=t1gO0U$P&SW5krrgDj?82v|Xsss%BODRDgFcPJ_8oUHA9-M7UI-7U&EdBWGQMi0e(EQ7n=Ldcj6BEOPftRq;1K5AbH{UD)%N`ts"
    "9hZ1`ECH{Mf_@)nxY3#OuUwh0`rM5%iHV7&XsU^t%~&v=|NVZ{rh=t?ikB7?EG_P{wBTHVQkj^jR3?C%eU=pzEbG%}X<^~gKFa85"
    "CHlrEu~pP;R*dM1naR`(vc?E88feWSw%^Bb7(51!!$26%$=@HvOYj&tUIJnKO?@g_Arw6^4bdcelYU`Sov;dX&D9Bbjb;+E`;5#E"
    "n-V0;Tp2vzrx+74%&7dUpo@(;SGaa?|4F{-Uioa+#57wM>+bIzy99Ype&6?-)1Z_#_&Eo*MfNtU-a91J<-83!DQ!jVU*rn#$+x+1"
    "w-_H~B$na37)Z8|nJLaPp>ZBh>%@VL`zE?b;@zGE=7x89&^@iF*u6_9vBXPlZewC-#-`NGZrWWm@Ji~q)b$q@C$FB8X>F#kErE;S"
    "x8Ht$92lR7@yW$<(6lRJW)r!ft&qKe<RD^ZWeI*&b|zO$5f6@|w(7AGt=5#8a1zc7OLOlP2??mTYm8g7wsLJ=$g)3xWX#I7kt5(C"
    "Kl>0*lh2I3!X0{UA2s^35rN@nz8L=QZDYuf-@|3_$8p=w^#)4s(9t=0BLn@WgB}xB!iSir6@<rP#M3+y;ghHSnYqZt2~l*P3N7)$"
    "9y<K`aBPA<SUr1h&399ZT0$~hDgu1V!U`t@(Vap3xU{I|-_8&EJ#q`}Aloo&{Lf<pJ#KV$_sLW^N4Rie;F;_ECiyIUdZ=_V+56tB"
    "e`cFdyJBVmwT?(jh`2zb>OI*x`=P((XjGAUcT!(7Gh8N@60`EQut_(7;gpll;rduKrQhrY^`IY!p8Dk-==A_ox`LiuipL|fxQ_Zb"
    "_5!!W$6lb8+DOZKu@ijUJC2<|pF`>s@eEpz4DsNw<FE%u*VCj6*Y!00A3Z@Y#hZyw*Nyv8pS~_!mp%`t77(}&eLXl&e*#>}9wnKP"
    "E<{5f#ePmQTx;PZHk4$h<_Pd7>emAP4TA44z{?1JB%Cc|vepXlbsGAdjNl7!&Yj>_BRV|(F#&%if#XbB2QiwC)LbDmyFc*dYp1b="
    ";vnrE9D!gR2qN^)qZMbT7Jn3bhl(KlAJV(CV-!1sau@h_CHRX3_zu$UAh;Cl)VV8T6w^<`k7x|Z++EMNOV1{myX0m9g8zpAU!m!*"
    "XbhphUg+;-LT3nqk0bTx{}AB6@$}(5K|UJ=xEsZgdi6{7>eY{87ZQ9v6Zf(<6Ss_g1+sZQ+3Vuo2(FP&73fXmP{M|CuW2V*BEYw5"
    "-{W7T-CqRyhY9^sxKyu>+$g4iz@yRo)y=rYa^|aoP14J_9mQ4<`Yv#hUdHVx_6*6W?gVG+W!#QpiNB9(A{oG!wHd%=>?P7KoC)nK"
    "4n=a1@HfX$J3%;t8=-No!gu*_HhcwMo0k|HjW%E0Dvyn*zaZQj!KI7}XMGcF3@;{d8G0+X2!2;V`o9pk4We_L;P(*Vu>>BEq_&#i"
    "duV%w;R%TTS%UATkph8>;X<yENP!mU7*isg<qlV}9C^Eb0=^Grtj+sAsKr0YS&%$vTyK~YP1NF_WT)XgZt@m03H>mE4nNvr(c99w"
    "jTXV@@}raFi67PCpJZ=>K<z!zleG9J*$F!Me%ie9Qfe;F6Bq6cZqwWwOqcp%Zg9nI4?=w?PlcIDsN-9mtVNC5dz4NxBS=>HbT|+2"
    "V`Qi>)+Ug#kLP0h9YXDMk<3wT?tVKw2hQd^$=Ez3NZE$3F%GBVy7t=I<D=N6>UY{XbV!STl9Q1+%~w&MsKr0Yt|d~=K={YRfe8P!"
    "Fo!Oaev#_xq}GF|{a%bu;O__BK8df%_UG}BXz@>Sjzr2l{zNVQNp`&sKfW4#^j59{r3N2Yr6&03tz_eP!we*yV<I~(^-;W!hzdt5"
    "{62QAmO7RWp1DnE?EFOD%4-4sny)5-;3io5LY0Y8tcT9bJ*dS$$pJEE`AQfQwfHC5)r5P5FUrI#6%Y$jyGd3mQXzwTg7E7!Hv_1j"
    "d;)(zaQGzterl->{x@3ulbi>L(BO+|wD>34b?V1j{7?-(lIAV4!tnGT2>AG3hDSs?lSG+hUl9w^loF{S>EQYvTI!>4jYkBh;TQZm"
    "3uFTPJY`4j$+AH!0A4X11Uf_2b1*)soN!Q!f0F%;NRx$${0bo8pJWFTY4Z5q8hph49I{^$d^{EiK3*U3SkT<;EdsMN_k%MhwD*IH"
    "`TN1ieWJ_hlZb2nKGEf5e_zIKCwE5Gl9;R-P(cTwCmN{*>PG%98183oC)FKUO)eznO79vNTq)U7hRuESOT+?8TpCj1E0<bI{lz{?"
    "sU^d~SMbti^hGOA0Fm;-HUPGrSHkzu7i_ml^L<G}20-w#C>R#gV%0mwVpY^iV6&omrJ0$D$*OU)>0>^UZm%rNqB@_Kk^CQ|&#*@1"
    "1`SFI<fJCA61R$eie*+3g;*vMiGd~U410hl#q}1@(iiNO3@V0g!OUjgE8fPZ6^pD6?gzW+;B7h4UxmaxIT>I6)x7;u)hk>`fpS9Q"
    "yB5*M*_Tqy<t+G0BR_Jjk)_g7jK59&{r#BUz;iWx_+|e5;Qi<exSc>>%hn+!^9DSzy^{f5A9g-$RM>?u;BY+RLd2+u^AV7xpZ|et"
    "*dn<q*dYFnWbDEr<&??o%x3;dKdGgam6;`{fVT(qfwzhVz+0oQ&jr%CH%4v${H~X3Aw9_J?&sUL9s{z2wpXv(9e}?bqxkz>xje+X"
    "gv8iOEy=(3f@{R&WErV&`o$>VThI%hgqMCmU$pP`SCin?5AY2DGa5$F;*3XU&OFL^OdlV4rRCRG^fBl@uA+1<Y6aOg>{E7@(2DHe"
    "w4(8nGN$)|4Cm6_LtivE|8gT#|9by^QAr6{67_vc%lA<~(C($%YPVjXE#bcM=%~KfVlNjewRh9hX~)%dgz|^jB_ZRJet6Rp*C}WI"
    "L!EZ;^7w-J^IDh9oxkX~0^fD+@9RUik`m;P|5>M9UbTAH$mG$xRu6EB$WkWzWkp^m6~;e2`&5y3BoDdz3G+F36TM4($GfQ=Vp1gY"
    "^HG{=ITDF+{+p@4z!3cqzEu^LR^<J#ec_4XFDDljrNq1SNcjuCe{<Hv_<$K$f9cNyYh3$YJQ)+xFp<fD-^cIBaQ6v8av6`N^B(R5"
    ")tSV7lbT}xkGA)KkD_=Vho|l3N(v#3P(nh05K2gLmqt&y3!x+kB!JRF2qBP05_&Nxc0dFXzKUYOh6QYhf{Ka_v5NvKs1ySPR02pz"
    "?%ro+=Pr9`puhin`<Z#3nVp&EnVDyvow=QTMjDAyD^7jGgf(yMi`|<5dPu=zADQ*U&Yhbd-?hm8fqjDg2p)u=CF$cP<mBXxAD@E{"
    ")W5|1(hHuP^!X#{4}bnSNw_+Seq7g2*<P1KKe2C3pRi=fg!J)Cm)0+T-~r%eI`HxxdmQF$L8zPfa>1<+T4g2d?aeAD+w4c}W`3w1"
    "{(>xaaq?yTF6xuA_MLaurmWq)o3y!BK~C1UXRG+xmiE0Vql=10r;I8tuKyMofzbqO5*kOh^8aADUBM^GI=Zzkhp&&MRZCdu!I}^0"
    "(G15=YytfTc=iL?;@{NuN2z>0h~<$4>e@Jg`w>cnx-Q24>Q{ICPgli1$aMm%pZZmN5PzY?Gb`d>5cRl4QW|UtZXY@%G&H$$aIod{"
    ">>;UfW9ql1gxnGn)+3!x^w4D(jTt(Rx_+h%onEiYFzqzwgr&4k??FbTcDpGqwAUc}Ywaz;!O4RMC$|r_&=(9I!}La@ewc>=4;<e!"
    "qwj*AJ+nHd2lcoA&}B&H_EAZRQSCbq?h+T<zVnbST?Th<A8Xf#WJLAsHXvw0Wc1LG^md8s^&Z1~eTRAIQS<wOA@&~-=ycs4kgaXK"
    "^I-<@qTCJF{4P?67dzH@{3{|}-KjgJK9>v>?>78FPCGX9&Ll{)4fBJ82VL(tbelFk^8ThxoA5C1xxM6=xk>#^e`M1ppz$=&xLr#l"
    "EX@6_z8ej!w;#tH|1}w)^99g(K})B(cQr0L0obZ}U$YAzzTx`R0G&T>n2tZL($J|Q0sn>$&Hfj3&S~hhCAZ%&9WDdc#2cda>VK{+"
    "yo=IO3*6A;MbQRa>`t=r%c92p1#&@C{v}=ipPSJA8Nc%H=z^TkS#ES&d@H7r7NzN%v1^Tm=6aNQk3RD+Df{CgO)2kbEJim#nfd)|"
    "$}csgJf^W=wMx0QZw&a(R;9m)?*bC2Y9#774SFq0IR#SRUYwaF&1wh>O2A-Tw+7qNjaAh+A7gRkgxImO@T*VTYq96j+1<PJnh_WM"
    "#v87Y!Dx^l-fjOevhU2SSu@IUOk`+8&WLOEjlY?p{1j?(SXnRlh-saV=EZh=^W2=A+oVzF(rwLgRX@3L+qSsJ)Y+c8b|U^M)*s?y"
    "UH?bU)LkXr`FALMCmVW8>E!$#MNN-8i1e0*?*Zse2zPSr-``4iA`41H1Gq(+pl0^!bF)gW?U+z~<i5QhYosd2xoLl5Nc1<|Z6B+f"
    "_HV+L+k3Nz?!GDW;a?UTFWL{eZ}caZmM>ra1UTFlyxZj#{<MgJ1%u1i^DX?Omig!>^|#j!e&T@)2ioG=?vLMHuKvb=Q}_AgDiQP!"
    "{v^bY@F$`3`vr)<+b#Yz)athY&^WU^n24Y1=;^lSznT5>Jf05G#%uQ5H~)<QPp^qr(>r%os{cdFZ_)UUN^|pHyEWcg927!ad&b#J"
    "`)T{5&aK}M*NYv-1A0W7<HZi+*A_%}?mup5hYs_e>KC(co7nc9&aHP8%y8{Bo)VidK2Y6jyyAiB!*7WMLCx-G>#W(+*?2Ff`#<Z="
    "?WGj|+-u_9{<#<NXo-l|{&TO5KO=WIi9M6j#s*e*#F6EE?yqP~4ap(fbStH5Bx#iIFl&#l(J7tU+xOak)oiJ}A`J+gPZ(~mZ4+2$"
    "|K9!cFxNf;-8Hd`?S!tqb3cK)dyIS{tbOo<$Rqe332_2~a}0IwPCPrM4T;hp^Bh*WVZzvg!R^{c4l##zp0|Etm`^Z%I`g*2N5?NX"
    "zi-i)c?msp`q^vq9vazYAm0zqcesgpL+9q^bM6KRwI2?y?$cjCaY%ogZRS{aeYm6N`2IdKlhVheR=$zUcOLV-a`>pQ!mged6Ct<S"
    "J6n&xPUIEQQA)|v6JK27H)3>3+Qdb<anHxxGAhbAW!HmY;kVAV|J5O}!y~Z|9o`U%y$0mQ?d~;e$mqu+tA1Q=uU*F5PwrNPJ{&8)"
    "(uf7hFVoeqiizdBIOM*5{w=3RU;|Nkh)qN|Z`*(Xv4=4h>mqM?sCd=p^hJ+k`((ui-LZRiSorM)z+V0vw+DYi21F!w^GzvEF=MZQ"
    "X$N=D`*_`?Hy$Yow9JWE^26=++PhZ;$8~rl=J{`n$$e=h%aQ_>%q2sk6XlmrSz@n9UBga7x*EduQl7=mn1+2Qc7NUfuoqvGD=wQ0"
    "(((?>jKxRWA%y0?b#zt##O$|EKRW%;7tc(q*!@c({i?2a(vsq|vgfv4Y~Q`@g}{h*-Vwv*kIUM)1fCG#F?~IQx^?i8G?e=PM1u^g"
    "f8_>fw7AcPps`TD4YUa6tVzx{nazBwh+AfhWHkRBBVN%=lYCj%N3u)2n)%GJzI)4+fI0xLN*(aZ>#(9e0_oUj2d~3KJH<aaZfo7%"
    "#>6>US!He;ckLgl5t?rg37V$dMn3U4EM^j|%_F{Qe!`$!Xl`=Q`W|(UQr%_#q#-XV9o+Z8|BE-1t?gKSMH}z7)3o`Wudit1-O@L|"
    "^Ys-a)wyR-z1zx8RyDmEzn90mmEZgh+E=vkYWnN%fY<Jrb?*Hn9`2UPcz#8l$@0CP4eQ>PSG|o^yi9&$>aK$ClwXrVxqPo^!#cO+"
    "Rbk^5?!ndz7W><yH7nbeOK!ZT^}CUhHEY?{N_JnxE^obL=Z;t2OJc_>Rd>3&Ryx;PQ#QMv+~y+McmnR;3z}8r_104@tRD~F2qm!>"
    "_l7C8uwL}LK}woc;`J#tyFOfgeM$_K*)!>2-57CheP8jfaeP~0#z#FZ7kWsT$AU*Vx6lsyH;7x7@8Ys3rHkm&u-_67Pdc$VVd{!*"
    "C2^fQ$CY$jF*RZHiGFulLPISUykM6lBg0}II@BE0rAtsyXed2?2#*-Hap*rAL*nYI;zBlD8M<*89(ky<g+S=;`qL!Pz97TGb6GOp"
    "2n!1A5*8E`20X_D&pJ1rUCgQ*auS@(n#JFZZTT+Kh!%Jzz3$@7-UXZ|=C0^gYU$kBQrhi~sfn9UthC>a7rbK`I#low6b9tGbfL#N"
    "x0cR_?5_duS2l#iac(#M1H9W`w{NaLy;{R^P*|5hU>Pa=SzxI3xD!$F{q<zTjeNoL$K!_VVkz9tEWg#TJIc>#(}LR(lq(EjQZQVW"
    "!OtCvaDLt$uLS3lR&8ssAFf{OxB8WC6|0^+c>kIEJbs^S%o-k@6m7cd8I#a=T<@#T{m^S%Wn^T@M0<il{YI}Em)<XC$`IX1oMitb"
    "t983vw{r8iSMQs%XzKRom+YwO868!Bd-9lmg*K93|HzP8gXfN?VRc{paDHH1`~c$T9p+crF)gc4RD9=w>OZDWdK$RJP4b#yp5p`l"
    "U4`xq`yzN+={!pL8#uOJ=_lUosb6|!(*1;=M6V;?2mb(LiCcItgD|%^U}~_s#^1_~R;|j_pCGr@FJu36+Lo(Zt$sTfM|EVQ;s+)D"
    "kZ_-RLI&AS!qrm3#1|L7;h|mAahu2P8<AtbY(Iog3`$-&)&38E`#PfjLBe3>q9Z@H>nQj-DxPrMUYoz864nPQXGmiW4tTl=?^OAr"
    "M@wESsatHXg}lkIPW4f8psd4jZ@cQ0BW!Q=xKUegP&iRqv-bu|Hct2F>sfuP+o`tCNP9li@J`_Br{I~qKK67{CM;%ps5Ucso!as;"
    "^YEM8bf!I>8-^1$>;{lDwg=kcXGguG*x43rk9<ROW7gvMo07a%rP_X4^z7=^<+JV{wLax^G(N)K1Fn8US&n7Sc7_-}`|Qy2{FB#p"
    "VH2Bgrvz<%Bg1cXzlt7pTHe-?r^K8^+Q^1E%@z?p0F>A2`h(Q}?)VGUx!x<ZWZgQ3zlCs%f3a1o*XrC$6EEj#Em^~!RR0V~SK|@B"
    "k_~gy^{7QF*{<(#CW`ov>_O_>jDKqZo>>_Vk{j8I{S?2(i{&qxUx<v=d_O{Knpt(!4QTX-qRPQ}b_6)++X@FQOjph}&&R{fd=)}("
    "ZEh8`qw%v?>^%?`#i8w<7wgjdcwa(Wb3MbgyGlRqzH8RJ;NV01l(}^?=1j8J9y`&R#c_M2e9ttJju!EXX#X?zNYX*h|C;?SC*pC<"
    "zqIpSdg&$i23!g;;#+?xC$-gbKK=RU8z|>2lyk^gPP4O7KRib>6TKhb+hSR~ZinTpsg>_|A_AKE=l4rdYU9q))RvMPDA|8glae=G"
    "Y_(*lKi%jmx#fADAC74{$NNe)MstO?ZgrkzD+h(;)d}oN^}n#zt<kGihTN<RQOB!Lff4K<q3_!@Sn|P*r2#+VoQdl8?{8RM{o}OD"
    ")2KV4<l|8CvKuMcHE-A1?Kf2Nt77y&CQ1&`SRZP>PhFh%TiK-bSF*<>nR>q_?+1X=3Glk!I3=e=Bae5RP<ppDO0Aq0p!VBe;{S(d"
    "sh{gz^Xt$CLzN%pjHn}M8Tm?}**3PzS4`@=CicY_u69;_gqS?}n(5l!Ms3X;CxOl)Egjq%9USdWNYkOM6OuJLuPl?4y13V<g%)?K"
    "SHh|$t-eZGrlDHjvuPiT8q%&>y7>BZ-Rr4qrn|30xTSL-oVKFqPVvouiDOKIttfk>eAhCP^y5zh=erh&zuPVTHTQQ<^8AK|cTfN2"
    "t<!&c)AVoNEvYs*L=D4K{T$zf#Q<;O!L9T7Z@ugHzy7!3yRHcnLZZKouzq-3{JO1gympiI)-_YAem}eRS?m>8Ff1`UEn>ioA#+r^"
    "mkd!u&1t!2Nr$%>pLGZ5+)ST1|9EeF&_+c3{AiztrX}>>^;5T9_SN4$3mp9Ua1#zl)di(TVD~_KZQh;J?`X<Ji|1=N`&}FFW`k^!"
    "h`+{$HL^jbjn}+mW4)c{X{hhkSemd;$v>KO7iD2{lvkNN5ajj#kqfaI={<XvuZSD|?Z&YS2i?AK%-UP<Q|)i+h_}tI-&X;PsvO&h"
    "EKeWo8PX}W#Zx?-Z}fCn#J|MOxxLX_M^-pb=TP6wkrjOAAndLnCBp4(673puQ-`kh@9qCg<fngJ?&mu+H6qaWsQq)Z^9YcmX=BCQ"
    "zxfkDoNxcM@$&7TJQ+lur-4<gTjW(_ZS+p7@u46QO`1^kNlS0NQiCRq8Q<SSIpfdzr46!hM9Itw={R{+_Z|zzi337%VwxT-a;4#f"
    "kjz^Gm#HU&j2qo`>7Y*bGnpy&+SL9D>HLt8j)6^27m+q?yl7{aO`8S_mAnSmJL`lzJ@c-f@eeJSIC;)A59M@#VKuM9=>Vug<I_#j"
    "2Mn}fuYpBDOF55g8klW*oQcZS0chm}7gsmHn|qV9?P{B~$lzczN0cny#;d#cn8!)C$YkRdZRx}nr(HH}ywe^VZ)r82ED`Y^xZ)4E"
    "#ee9Myszkd*Xbv`+%a@MN)$U}HL@4faCD2inrcqm+z)k8MNb^$^20@bkV{Z-yYz&RP79wJG~Iq~lcntG)W!m*TydSEa>aF^OBRtQ"
    "y2O-sXNtXcVDG;DniDuW({;v*YDY{r2Wk{5zF}{C01fYM?W5I=b6?Kyl0C(r+PC}~x9x0N(uRsi++*=*9Xs8Ybs~p>$K=Abr|-$d"
    "u?=U<3{K}}RmT)07Q$opTvRenY|PC?;HH<5y5=}&p`raWjM3tz+;o(@1_cM(c-ub7+xBA@hmE;Xnl>dVbu!x0={QpE#%SZ&XD<1g"
    "qsFtrB7UDM{-Rs_=SXw%jXd#2SX0)e!75d?64Z>Gh54GDXYpv8g0)-no~zDVq0SdK)jxPuJ(OpWONQut_o}*1=E*I#Uv_nmYIE+A"
    "^XwnL>zw^l<*hyX=V<*^Iy3Vzr$DrR^pBvVEcy@irI||_#?SL=eXl;Ka<a%p{)Xz?()mMbyyy)c|D5QxZ(Q#bFRAh5cM<=sYX-2$"
    "E&jU(>yCUzz^yv+?{m3TN4gnie*EMb`G#1S4-{|uol`!Isdb&Y`DGB{`-4MBOthF1;T=8lCib8DzinBW+a8{pG+{=c5!-J`9gw$u"
    "N6EOg<G$RI|8>^j;-kge?bT1E&R&eYqUR5anl*A{QPjYNI3cop!OYP3%-Eoy*v$B_{K|@`4nFqUz*KAOtU3J`-_f<by{>cktdl#Z"
    "JWw_PZ!-B<W?HQ?Ej}joi9u`V+d?{;|CTo}p_{Lmy#3fYV(v%tXYa_(O<O)JcIu$s{rnYg{8OF1|DhS!D|XGmxgX9Oneuaw_{iaw"
    "n4JD5%*ySxBgbGbr|rY%=wx{&V&eu9b|KZ-q1uE&+O{DjS<ohNqsNCw<#gTjNX1u^hCI71^RdmrIg`3{89zE6T5VJew8!ibyge4s"
    "$?bSEOr1Tgi<iz`8y^!E)ed_Ry)kTB(Nx|{?Jk<U)h6&ZwRQrO=vzgd{r6_&?iM?hhsB)dYj#&7i=E=sBVuCls>RM$PD4_6779(G"
    "By$;a+X-hA<&Ra&?v|O=^!Rm=-qP}^O7cI(=h<;s_ZsB?6))1muJR*=1*X@P&W*~?690PyF{`V5c{-D7yH48rEQPVr9Szr>*3{U%"
    "_`f~2Y2C}?I$Ud$JhWT*k`+A)?Eh@t{2z{Q8eNiLuT2>_Ip$v;;)Gq6{W^&M*9Bj4+N9Z-h6f9KmfJ7Xy7r*Ok*oA+X}}VOL1WvN"
    "YRSSjU^h{+c4J%f6!?C&e&aGac2xJX-PVMd+YYt{np0yECJ34?JAZRk`+n*PRmvSgJ0slmcq-SQs4(#%8#TvNy?Dpf!P7f;8aO=M"
    "$9~n`2FKyH^0carTRzy%PS?$wzQ|tNp@Y5N{)<{ud_?_cmTKO(`Hw6bbnTO)Bd}NDboxl$=-*CCTko48t-oql+`qB0_hZ+Rr-p{i"
    "z9ZUl*MgJ*g`@G0^s&0!+?n>;wB*6?<j?2tjMS5|pq5_>$%L@dkA{F`n$@=?4GW3JM`tC74Ot%A1GLyGkBEU09XbqI)V=5Yi3yA6"
    "PHi|sYcW4t>(K-IwFhbK?>!zC+x?;j3}|$aR$#^Zm2X~go~FgMpW_r`uv!S@GN3e6auAdAA}W}0Er`h0f>*~U&7addBJQS)%)Ax1"
    "EPi9!%Rl$BTKp0%-3PTxGLH$GVC$EOy+$s$d%?)Ld&;-{O5&5oM#O~#`i_WC&qtDGZzoNvq2>Cc#hs>qmWI}gD*dr!hnA?89;Z(_"
    "H$!tP(Cp0L9hmtfP^B8wWKE|MZ=l|;H|{R!mu;Eh>pMESeTN}Sy2Zc@m~(>v=6rPS*FL;|Py-{AHcy*A%3hn)XUISoJ0ZQi{n}{x"
    "`L=-{-y7#=$k?p^x9qfZrkc|NBDYA{*b*h*=c6EZ3zW|NKI}PntB;LsLrL2q*(?M`Sh!pdHhMqq>;4j)nH#_04uL02!^`YOFR1Oc"
    "jb27m=MF=s&BksGhK-vTZlo>RY{d4P|0v1JX==Ff<K|2@=7ctDwGqGFlF3Hm-1n&N%>@3gvpG|<H`D*+*0yHi+5c&0CV#sN98Gm{"
    "M6btCn1-Xab**t^|C=oOkGn;kXYr|TMCI9huh2-)CtcL}JwKsB{HN5_d2WSY!)X=xvqjtT^kZkl+26Gvx@9l!(0$e?-$YGZd8_M?"
    "3L5#q#fR**hhV^5>i$siGdqSoao@Q5<F;j4gU5AE3~R>nquj@)o=)RjowsUPk$m*C{ajVI$m^L^ob*juYc>^|JBd%k57gTBgS$uT"
    "mcl5I`|F&0$XfhTP5YG^yYBumxl0eU!)&1)<nB5M7s>ys#hy3_7dyjzCmV!I#M>yj|Lg|$n>G90)a>i-m~vWh<on#X1xKglMiHLl"
    ";_Dd^E_a6cUM{DFM*e1>MeA-=-|XWdM5hF};;*^I2a5QUJUu^coq9X&MGjYb9)Ha(UZh8p>YrxO@=g8FD`TDMMf^3l_&_0blX&?M"
    "AFAq5{*P{KLUeb2_7XqgDKIcb?lOWJ;9lnZxZ9=#b@L969Xh4oiGH~wEFCB1URm*ry~cxKV!}(m!#dpVw&{1<57}#u+}>^H7V>_5"
    "+>iF!HSv-b=OI#@)7xZL?L5TFojzGOdFqv*q3PXvEPX6;s{O-HfQLcz`UG|L(J+C{UEkuQjJeOl3~JugSw);5=FylT1oAP?UhZ*P"
    "c^N6lfV_~e*xSLMpaWsPKLO>Ud{l_$pt)!vx)t4l?m?@#)hZkw2g9ygSX`JQ9S-*m3kb&na047x=YpUp%;IUI@KK>|!{ItVK>IDW"
    "N1XOsY#bh7j^$?)IZNUr9im*}Fkf?k87P|L%veL;WAP_AzSO?Qei{eb%j{=x0Qfc7zy75;IBu^;m(nXE=jaAZoIPrM@ubA)$oTpX"
    "e%U>(d~B?x(7xi<83oI$W)xIS9F{y}*zn{b8Tgh-ljilWn=r>?U1@!?*|Ka|L7gWLT=lhoK4-6PvVGqtrS_W|(^C3X+K)Y7$$$1^"
    "xKpM5@KyNLug8n*cV<nzX-rg~gxg5BjFDr)ywZD*$ihR*au+Si<=!`CX<1omW!B70JZQtH$dH&i_}T3deV^}k1%CCTaQ}UC=Ipb7"
    "G>8A7uO`+X@c2<*A<wdrUvirR43wIM!F;)S+Z-?V=y-S&zqs%KKS;wuSY1E5o4!|<JbzzsWZJZ6*WdaI`J4=jNKA_B(RW~{&-UHQ"
    "^rehl^`~Fe#ni=+Bj!OJx-B1FwPES1gy<m_%gFX&{W9&lwr;H-%DByUG}C@Fw*ew_wafOT+@<6j=Bxf0!tFjdS0M>Z7o0U<@`}Wv"
    "I`e~hkAI3o$6H5D3&x?Hhi7%_*0H;n{Z5}wh57v}Vhab`cK=9r)u&F)>>o?)*FNqwCZS_DZx5Fxk?~GTA|xK2M&q6F!rsYj)yBn5"
    "cHmK11_B=Wd4_&|VK@xq{-5u|eeCP(r|s)lzxpt8^xDUefZO$jnaz8EdWy7Wo;;k=aE#5XKK}aSl{m<L?)(>DoVTBYY(vPN`egFn"
    "wU5c$^)|+BPl?>zo{O{+ltk3sM2+KTqRY+3@4z<1cS%BP>Lv(F65%KUdYGRh0nCJPN6i7@+-3$1qr%0RBfwE?P6$`P;h==DpalGQ"
    "pFL5S^xe}N_Z+b9)%N?(+-d)+G`Ph6)t$#bYX8E@0eJar|Fy(2%WtjS6cU0@hICT4+dqRvrErhl`)K`e@&<Q+;)MDq@4fe4`=PJC"
    "+P@##2=pam&_*WNo;ZwB@bUQ9c4D*rOFYEB|HBXM`vHE*`q|&a8TEhG|A;5rw~$EU3;Bg563Fi_^NS-sBjRF(cqCw)wEuG)XCLX8"
    "ac@PWrK>5}n3EL{YF_~@KAt>xEj+$zqS5djP8u?n4RqN-K`uKeNw}kETlaV!p6Tz3Rlaw{&f_YW_cj{@?aj|43*cr-K&`+9YKHS?"
    "4hRdN2kl4g2cS|G`~EBTT{z*`Z_rS?kJyjm51zB1#O<G3_&nKPzn2WCw>-a)m&y13J<e8%eH+5e1-~MoP|6Dxy%<1??H8cjTI{8_"
    "UwiKi?)%tdIO@z!yEne|sh@v-D#mXM>28n5`|1yG>C&Z{I_;RoDGdWkUqE{rU?vW9xNZ!<^ozQsM6sJ_Uj0A6{q_QR`L}24NAeaB"
    "sYMyRWP7Q$k=)~Tcv^2)ta8zndJ#r2-yvuUjI=~$FFZB4wUYpNDDw09;`oZ2pCpKVRn4v{0G7D;mvw88E?shD?YbjN>_=x!%bit}"
    "n_Ec7*ZpL#S-u?m|5W!AZhPyk_H%ZMGd|k9`6K(ApFH^_&>u=xkyn+Sus-6Su51L#!yRYXQucUDlohvU3R`-A?fUf>A6Ro?{rU@Q"
    "?7u#kKmEb=`T1+fNS{ybmv6rv>p%7R6zgxl-G2F0+*@0=ycM_W>8HiN`i{ToLG~!<jt+u~=BedgH+t~er=Qhd`|Pti`>*3NN9K$l"
    "IWmX5RekBqnM>6d|NPS)h}muB<+s`E?kFvVa)&xDl2>VHbLCPu&dIAU+;h)MFW!C6OZ)o8#v~@i#w6jNwmkjlqfc+y^28JNS6<6b"
    "PtSfWCoPTlQY^H|bZ8Tu62pzjLFrGz^8qvdf8fi)%09<2Y6~G1CrFR>NSq=I`c&c!bwqU%S5QaXPU1SiEfUwGE_js04I11?zQyGd"
    "_rhIRn#8?PyfQ<@L3-LLn@}n$MP)FrD2EwF0h);_Vb&FkqEQTr18gkB<O9rsImjYNQI3iMt3)LbHwr?fXcpYh6S<OMeo_hPOCi1j"
    "!aYQ3l~8&G>IZX~zEFOlNHG^pLs5{c6iVw0sdFJkCES}0WtF4p5H5%Kc}-|WHp52>lu`tF%y2~k-_gPvNT|H}H<P1}D^GK^YPgp#"
    ">QM+`9<MFGwKB&*%rucV6pe1SX3jR9AxfwaZ8xtGwNkj-e5?0>JEbCq=O}`n3x)Vx5uWarClW&Q1qY$P5r=9Dl|mYXW<hKYnk#xd"
    "3hEUn%6H~b`=?m+S*6Td32~vK4|xsBL{An$iaZES7wK~$R3d1rX?a@|h&Y}iU(~SxLOiAb;&K5_m-l!p6bX5B-sO}E1ve#dZ@!3G"
    "2>0`$6>@=UKJXoiGDV&GfCQF{)>rxIfkuc{bMjLlTB{67tZ<{t)8qoC@>uEWow<;{sF}XueV8xO7ei^hFPyD2LyU-G(etIiN2zRs"
    "9FeC`@Kz*C=Vet2E*qCW&n0OV!S`IjsVY%U?vjBrufG}^A!?it>3ARa78Kpfj1?vFwz{z~$y-J34bF2s#As{O2ed|!kdg{Pd916K"
    "Y_58Z5i(pUq{-P{JVlWkuhUzo-x!nuwF*U9qOVKbO1^$=W1uE6qP7j3xzlxWlPk1Lp{%FcH}hqSgbJy!L0jJ>@JeX0rtMb&rSiTl"
    "gV+k7Ss_Y`5^_-h_p_jc5&tolO|%`q$H!}-?5hg#-;ns#cjxw-n*NkHv5xMF38rWbW>~>G^cnWRdThW(Y(k%4Pwa)JVQ=h%Uczm#"
    "FK&zdus;sKfj9`a!@(#Ix5piDN8AaApqFuH9E!T(Fw`A)!QrSLcSR1|4Nb@0aRlyxB5)+`iF@JRxDR>`N1-0LFOEj}I0naJGq&J3"
    "9FG%lBKj0&IQ`H*+#e6X1Mwg{7=4b1;AEVFQ*j!$VjE7!LvaQkhKHk5cmy7aGf^bYLOt;)d=t8iN8>SgEY8L`cpU15$Kwh3W_$~t"
    "h<f8mcru=X_T#BI7f(Z9;5_sto{p~KeDoEbfeY|VT!?4k*|-Sx!Ns@)m!c?KhUegNT!H%HN<0_O!}IY1ybxwpi}4b?6fZ-+<6BWQ"
    "uENVv4Cd!IufTWUJMmrkZhQ~E7vG0h;#GJxz8|l_51<)%EnbIW@q=hPUXQ-U58(}XBl-sa4;A2t(RcU}ya_*wAH$pR<7hK}0zH7A"
    "#82TZXd8YSnej8of}cfk_&NMM-ilwqFXET*%P1ai!`tyI=s12AUBj>8*YO*$DtQwn;GOs_{5IZ&cjI@^S^O?a#P8uf=zIJ={s4c7"
    "_u`Mx0sJwVi9f-gq95>Qcpv^8@5f)@FY#CSYy1uV7JrAo#|Q8a_(yyYAHs(bOlVL){4@RqAHhfQulP6oJL->*p#k_fI)hK(llTv`"
    "3s>V)_%s@b&)^z-7M;ZB@SpfEE}8gmc*3p1=Rt-a$F=wZzKAd3fAD2A3tvG7d=+2Ab?8}KkL}n&5W%Q~5ExgvFgpqdePcy~(G)Zp"
    "O+|yy5cCtOMt6bi+tF_@M=2!~9YHJ5L0F;r5JnVqAJL(AP&&E|eLy@gMz^EYXeX>Z_2_3}KtH0PsEiniiH{uOiRPdV#EW<nAJPU^"
    "JTH*8=r!~z@gx2u0ELo3SgkS=gq}hfq#X$+?MVl;hjc{kNGB3PI+IWmM!KM9P!I_xT}d}s%|@Wz=pQtU^dOPw3h7CDp?gp&>5anB"
    "dh|Tnirz)<q2Z(ti6VW`QPhS+lNb^UW4V%;LD$SjbBTq-p|xlei6;qYBuPY>B#HDxS)@N1Kn9XQWH8L8A0$IaGTK5?NGf^@9fP^n"
    "Ve}_SLmSXv=q6$%Hj++;k_<8obtJ>d2r`mnk}PyT8HE<W{BSf{NNz%l(Gv6u`V}oAqsbUD7WtEGl0(Lk@nizJfG(oH(WB@w^aQyX"
    "Ed_mhH>@E&(MFh2`l1if$K)26E3QKig9hyaGgt+EgkDE)pdDl)dK2wMMwCq^p{L1YG6mg>ej!r{%p}M(bOP0pJTjf+qdQRuYENd6"
    "0y2{nl38Rn3MNIQn3RxGQU<eMO6H(DNICi+8b>NfB|3)!$y_pz%qI)TLUak$qC;d6S&UYq0J4NECCkXI=sX&amXRt{g_fgR$#QZV"
    "xgDjD732<bC%KE<P3|H0lKaR?Sf{Ke_mef`0kW2?BM*}G<RP+wY$X3950gj8Ch{nGjBF;4lPAcN<SDX+JWZY<&ywfJ^JFV|fxJjw"
    "A}^C|WIK6<yh>gpuah^(4)P}1N!}uFlU-ytd5649-XnX+`{V=iA=yhlA|I1a$fx8pvX6XD_LDEjm*gw*HTi~oOTHuDlLO=j@*_D&"
    "4w1v;C-O7-g&ZMA$*<%$@;f<3j*}DQB>96>lT+k0IYVm5S#pm2N&X^#lk=pOTp$<8CGrosOs<ft<Ql0X^~6pb6j4kGrIb;H>Zk|R"
    "Qv)?p6ZNEC)SLRyHq@84rGC_(2GBqnMBC9|+Mafx9cd>TLOat?8b-U&aN3o2qupr)?Li}HPuh$2rhRA>?MtI+42`8`YN2s7o+i*l"
    "nne52{&WBxNC(lubO=qRDKwR)Q7g64bUKt~&|!2q9YIIZOqxYU(VOUKI);v=*))faqvPoWdNaL+PNb9QWIBaTrMYw(&7;$4KAk}e"
    "=uBEjXVKZTh!)clT1w0499m8*XeFIX=h69e0bNKJ(ZzHLT}qeHTWJ+tPH&^P(-rg%dMCY$-c9eJ_tN|5O1g@!ruWk|^Z~k-uA>jq"
    "_4FaSfo`P#qYu+Z=qCCoeT;6VkJBgUlk_RNg+5K6q0iFi=<{?deSyA6U!pJ5ZFD<*g}zE(qp#C9=nncO-AUh~Z_{0LH+_e`OW&h="
    "==<~o`XSv*KcXMgPw1!gGrEs{PWRI<=$G^>`ZfKAeoMcj-_ry12l^vDNDtA&^e6f={e>Q(N9nKhH~Kq0Mvv1I^d$X*R?}1TG(AIW"
    "=vjJ>{z?C$f7A1{mR_J2=_UFPy-csrtMnSJqxIBI9Skwd2&0TKh3S|F(=!7zG86M;Ud)^Mur|z>wPk+Hp9Qc$7R1`IVAh^>U>#W}"
    "7Q#BSP!`6zuyEFubz|LG1na>fSx?rB^=5ro6zj{PSqzJ1W@ce=ES@E>M3%(*vHolT8^{K+!E6XiW+^O{r7<hBv2-?+Ww2pvI2*x6"
    "vP_o6MzNdNXf}q8W!Wr;jbr241a>pKg-v9W*km?^O=Y=k8q0&#az2~E3fN3m$Y!zGtcVq}5?0E}*c?{QDp)0(%jU89Yyn%y7O}-_"
    "30umRv0GUcTh4A{x3d-O4t6KIi`~ucVfV88*h;pFt!DSLHS7VlmaStCvi0mCwt;PA|6>ocN7yFzD0_@;W{<Nc*puujwuL>-o?*|j"
    "=h*XXD|>;x$X;SEvu$iUdxgEqUSqGbH`osLCfmv0VsEouY&Uy{z02NXd)WKz1NI@?%RXWsvrpKk>@&8Hea`l?FW8stEA}<}hJDMv"
    "W8bp_><9KEJID^P!|W&aGy8=dVMp1o>^Js1JI0Q)6YM1WgH^Lr>@+*WYS>wJj{V90Vt=#qtd?D17uhBD54+5+u&eAEt7G-d&KwF-"
    "utF57Fhx;xiie_C42n@PDV~a#;;r~7Z4_Unt>UNnD*;NN5~Q?Kf|d442c@IZNeNLpE1^o5(nSeZx+>k2?n;ExLy1&+D!tGIbhFZ1"
    ">7zs`ebFswBC1iM(c9=DB}R!wlN2-hL$M$~B~FP~5|l(GNtYZ|QJhx>U~Wlao=37(1Oeve&8^J$lu$&PlAGc@lP-B$dH%e7lM3W*"
    "73a6xB<B^D=glpiQIx+x+;ofJDZG=X7v`7eR}@x=`<fuXYf3IC&vlin;wrDjxq0QKC7u$B1g?OZqO_p2B!9L^!l=yT98V{%a-s>i"
    "-R0Sh$>oJ51>&AW8)8N6eHu`aN*h)=uPiK@?&Ms>MT4cNZJsIsNgZuU)wFDCUaqq?Ua5Kc(+i7=a-DZv?bar>QKRb8BoMhxX$^%y"
    "RC#G`rAY;9b<*;SD%C=DRwob~YrEU3>0+ze#a2xhTN}DqXH}_M8>l*QApzFL5@2mC0akYju)0Zr(K@}fGB+<TzogQq0acq^6ILsr"
    "5f-aPSgcZ5tXg5QYJ`PaOA7Q>+20;kDLGb+<XE+mV{I%sR*mH7t(7yy9cG<dUTWZ;+R8Q+q)Q+g*p#km)O1Z3r#EUf&-A>~;^JJj"
    "w!Yec+7#*e<;A%r)29`wji?){vM_X7Zn=SbDutmM3PT$UQHCm!8N)m>hN;Oj8U#X@p$b7p1HWxD8kOLk;ntBp8SdR>%4p~wj||x*"
    "8JaHf$WWWnGegt9x(qRPOc@QsNhjGGrm4-aM!YD)qjHNXb;H%h8?J4<;f)(lH$nonOGY%*+H*v1adJ`qjB&XYMY+D(K-7%Fl3d*g"
    "RrE(Rh`#3tEvXTWNwE>oCI;@QRTu$9RjA^k8|egMRAs86Oc_#H%hZg}%!U!_nVDOhKQccmJ}xfaq7B4p0twnXiROktLbO?zsa7OY"
    "Glnx8#;|9mwo;jmE9D*|Mq;K$`DJR9UzXa@S*qeOWoZN~OBJvzjeun}7O*Tg0W)Pa2$YgFv$VX#D{JOlP{QSNi;HsSR<?BuNy<|0"
    "vNUpM%qq?=kZLxop+h7tSZt%g<xPz|j#9x*Di|$++GV3PRUECh@@S2?jMld7=q8dmMgq00F&g?~G*5~#+9!oFCU55aT)5vbIL0(;"
    "N8d3`2#r<6b1c^vW1ad!H&$hMYy&Odv5m7D$MTj}(`P$@5Q1zCyV;uONw(V4*&5ZCt(h`pH}3Up_vb^l`wSslqx7>Il)jQJ1R~o_"
    "AhMeXM58G2xX6|=lC6DQWNYUZ*-}wuYZR3$pi<|v0b_Q<BqG~2iO^-M8ZBEhMzS?yBu8z;aT2IqKTgw@<1}46uCW#$Cz`-CuAx<Q"
    "<5e(0%{@U=(gaOO6B;-B1h;0_O;8J-peguf2~-wu))ahmgTxqbZg_y-?EXa1<%(`Mh>Rdt(>!wX1@4hMqp;8%9c|z+E+H-{-i0Mf"
    "EZ(ff#mB_QTRd{r-to>YF3T^kfCr&E+H>WTJXiB1&n?fLR+u*>7Felp2FyI*tqn}cHOe4_oOcRxXH0>y0e75JJyTvotC_SzS%a5D"
    "oh$S8z+XiL<kn4B2i5da7_sU&(*uoZ`9-Dkb@`$}bonBQG2hi(#{9y9nUzs9%5(E1T2?Z*SfacLgGA?+$;e8$?~$)I3(YSn@W_{K"
    "k>Ai3hWv`k!eU@<x*>l-UQuo_%pd5CDKivsQwoL8!$rm!g#~lV^QVIbG|VW3-sgO%SSgTEF;Ni}n_H$vaUM(@6D-ZFFw7{OTP`zm"
    "OwG(OHM78YW{&X8N`ZKa%eF3PXlu^`O#>T*NOJjMGogV^GaJ&enWd$(^)nZi&CD;EGR2@G(5hZ4R#FP>ojY4sD4LxV&hjW!Tg;<S"
    "Z6#fyI#y?CNYB=g_MBZ%o}XV*1QG`$w@C2m2Mw8%JFRqH{*+vpE<_bplosiVM2~tFY4WlnV1yMFmggF{rz-EF(vpG-o$xDl#f2qM"
    "o~}d`tCZwIDpN^rS!o5x6tM46GOeO4HxCl1g_mgCq@=J!_LIOwQwvNqwTeMg3#3xqgkXMoVQIOpRJ4XtDimm`RzG@_s?DP>l|>3f"
    "47F0VKoKFz14Qk1Q)$DqQ&*N>kzbkXHD_*VWj?1;UXedtSFYYGSF2I3t%hr)DdoUkzOF(IRETF>MMJOXDnI~ArW-4u%o25+s3_-B"
    "qGFs#6vl~)ab7(IDuq;EQMf=9AP_#x1R^Ra5U3=FJR_;7^s0c06gkyAtK=iRQXRgPGeI^~22@lqAW>jI#RLNal?-?bk#p%pg9vg="
    "Upc>2ZFP<ah6Dl(amWkO%~ktuuIRhDZhbdb?K`izCDWnV^GabrPb>0-M^1Efd{R_iUU8WWB#VHD2qdQo7!#fBDWOVO4Wy_rHri7{"
    "&CS>t8EI=ME+#(KQ$kJ3c(V#^(Gn&~m?U6qbhLyq5?UmTlQ2<2XZlnLRo-J`Wd0bLKSt({k@;g}{ur4*CRswYda>pN6{g5?Q)N1v"
    "%C|Y%CSbgz8!zd`OS<urZhTCvgmDt4NGS8i%5<?ZU94F`i-a;?Y`laC5++KRBw@0Iviw-dSFGeK)+(W-YnFVPC4IA`Z<h4UlD=8e"
    "H%t1mUE<A>zFE>YOZw(CPYK0p$rUIpDXeU(4McH$7t=H<wrP~PX_UoPa4}4S+iC-i3U)=sHjOejjgr;2$mX%g=CR1;vB>7JIMd1I"
    "vB>7J$mX%g=CR1;vB>7Jq?ja(j*oMeExXDhyUJpfX{?$wvfJV$UvV)e2^-23c&Y}sYH(+MS&ukbk2s4=W6`9yXwu92#mV}`$@;~~"
    "`o+n5#YwS?SG58_buyv`Vq|2DHZoR5#%d$YGSaM#l${-K(MHC}$T)3eyo`+3MkdI}1Z`xZj7-!<CdtSoZKSMWyt9U~x8h}Q#am@2"
    "t481<z(v&+;Nm5d+hn9oo7|>NZqp=Bko}z?<sd=IU4oRWgj7!nHN`=op*RR=ij!I(QT9k;j3yfd8nQv4AzPws?8G>2@;GhsIBjw%"
    "EQwM`5@ow4CW-87WRk2=lI-#%v-YMWm=vdtl)al2uZ@&6l9J`kWDScDXkZZn4J;;0IZck%B!@slatLUW%l1mvwpX&Yy^^)<l`MNH"
    "S@u%0WG-3DT(XwAWH;tgWMqmqd5Si9iZ;2Ffn===Bx_|LSt|qb=^mdfhj@x?>lAJ0rf54iMccV4vMwoF_EWU%r$~NMwEU!~{P=1E"
    "LgBh@^8$Re0dZRvDW57SX_~H2k;0rR$4IJ_s8p$0Qe!prA<)1s1RB^)l>(Tm6~I&}!l_c<rAjfA(}4I?*$S!2+DuYKq)HW$D!ES8"
    "a-AymMXFX`q*^r(NEy&R$FxzgO{2_Bqb#n18y=7{(5T?X4@hm4xoMOX?Nq79Qf->LrO8p179Ay4+Ri{jMbn}+Vju$=F-VKnh=B}f"
    "#2`&Rz0%~<D@`(!CPg?+t1i-HFQiF%Pm|(em0f6)%-Xb%Dw`bWHtnOzCI!l-eN@?`*x0m>Dw}L}n+3SeEArI_)JeZHMw3S}Z__@>"
    "Y*N?Rv`;dde3ID`w52CBDP8-Zv&jdYP5Yp;Nri0FJm?bS0~ugLfAN58*zkaB*d)kDH9&20vo^Wel|06(&ffvXNth~OnhIm({aATl"
    "ou2}XkuX+5vxM;yCP-+N(56C*OmC6tEi%1DrngA?aguJFq^nM70H&xgUX~Lt%ZZoy;w9e+i4w~A1ZTYDCqeR)DAOe-sW3^Fn<UFk"
    "mi0}R^-Y%dljZ#snLkD5Pmz44NIp{}{S-+*Ri;ms=~HF;RPk)#(6vH?fXtlg%q*EtmCUEf%xRKXnoOT2)2GSwX)?W4R>mqTW0jS$"
    "%F0+}qg!R8TV>~1W#?EW^H#~cRnoUg`c_HbD(PD#eXFEzlk{zpzD?4zNqRO(&nD^FBt3QU32V=231cLTmC!7qMZ!1<<0VXxFj2xJ"
    "lZ5=w1sRttVTuZ4WErteDDTJ0`|3gtV48$h32iD&kh~<z^eK|(6j_%PSzd}PM}3rX=vs}#Vp$~~6JwT8s2>g+62(TVl;sjSHcpiq"
    "TZ+0S0T?4;yo3o7CVEMzK6%_iv2G!=TgW2wC&}0(xBN+N`IFr8Cu#G?OMc=dKk<nYCP|nqVTy#ZUg{9Hr6kDv3G#k|yq_TNC(7~?"
    "WqFA*eWFaCDAOl8(_1C9sW3^lUy^J;RW$%KODOA+6epp~pClf^wv^<Cryc}kC6gsn$&#sL$yBmrDp@j>ESXA{g(lm4B#g={EiTK="
    "t5oAtB$FvIJ`y&%FDsKO)1^t~(<Jk0lKC{*8EKNwG|6Y0<TFk3nI`#6lYFL0{?a5Jt865zq+^xkSY<gjna?KcXR~@qs1+g^iggQ_"
    "-9nOon@z^r-16Jp^4r|<+cf#p)aMgGmH#wbtb{6`R&}8VFh;^y3C$8(B#f6ZLBd1{lO#-*FhxRV`DqebB~<yaCQ7=Al5V1;n<(if"
    "O1g=05=#1slD-sv`CJ1i=}Y0aO5wLk;kQcRw@Tr+O5wLAsVxdn)4tA-<S8ju#>Tp(iFHdO`IdvmDhG`<N%EZ}=1?5E=9Lggl#z+r"
    "NLiyKS)-&BnJ7h@C{;$LY9nP`<v_J2$+{-Xx+crEPL@0;OP-S@&&iVKWXZD}(^fgAt#V9T<(Rh0F>RG&+A7DiRgP(EvZOD^ur)=}"
    "Pm%OfB>fagKSk0{k@Qm}{S-+*Mbb}^^iw4L6iGit(od1}rEaiF-C#|X^iw7MR7pQo(odE2QziXWNk3K6PnGmjCH+)MUp|oJG{z>U"
    "F*Z4kv02k3{WM8GP12XT$|`l0Rq86M)KylgtE^I2S*5O$(;}Ok7TM&q$R?*nHaRV_$!U>IPK#`ET4a;cB7kO32{l4wwa7?|Hd1nC"
    "m7G~6XHxsg36o7um~3*w1W<~pRV$`e$);7ZX_ai+B%3zLrc_l{o2u9VYKNZ;#kz&uQ_5zwS!ArmEx*Mrzr`)T#Vx<AyiHc#CM$1~"
    "mAA>t+hpZ!vhq$9Yg6lIlVKZwG^lU<l)3zslWwkf>!O>lzImLldC@dqyltfOOG``(8>00K<qIa=LUCWWNaQpwa=pSeEXpr0Ro}=7"
    "OuUg3n0O<nVsp#XD83XE-vMEV1Ni_X$XoqB2;T|#Ac)xr?tkcE2t9&c0Q_aR2zmu4A&mRseu(1!I0Nu3JPZ6{Tnv6GUIhMPycq5-"
    "!B7JJAAS@O{1|>5@F($e;BUn{z<(3J32AoXJ%GQD-v|5yd<gKv_%NjZ2_FOeI6e;e349Uoe~1BLVj}V2Cz4d~tz;DVH<6nVA*0Cz"
    "z;7YB;OCJ%M8$Uom=uuzf&Vah7-AkFn*e{5JP!C1<SD?nkmn%p^W;0gzbDlYe~O#}{4_ZOcnvinOg*V5qST9y1w5N_8_+p)F5vTN"
    "75K~Pa=3dNOGlUuWkV5R84T{Sd2Alw^VxjB7qCTuFJ_AYU&5eu*<Fe^!itX)h=>xTL<1hHSa@IX^X*X^#I1gChk09quRwdhiQk8s"
    "JuLbRAtRcM&LbtwHexIa<(mgkY~I51B9u~4o<AF<6y;X(uV1-+eepHD__kPw46YaoJ*gnQTM7)m2QucBRg|GYv-8VKP@3?E34c^^"
    "Zux99Uig!RKdX3l@ocm}_*KHcTXHAlO87?cJ(>!!_%e+lPvix%<|8a95KV{xS4_Y*$XBG~VUD*&-SLdDOI>tb+I8vKC9}(tE?c|2"
    "-DO{RXn4QyVc|E2&kA1@ey^mc7t|Eg6%7S!y{M-L)Z7zjv_%1^9qNEOqEHl$x}!+cOMLqni!3M}C8B<407!l^N<-;r7#fL2p)n{2"
    "O%OYsr=n?Sy7(@4w)nP_f7v+?EkKLV60{6eq1(_3bSJdHy=Wy`jn<%bKzjp>oJY}S^aOeeJ%gS{ub|h_o9Jz{8@-G6pbyYq^fCGj"
    "eU83BU!iZ%cjy565gkH5p<mEZ^cy;cPM|-~X>=C-iT*|x&?R&Q)gcGQm|;COVQ=h<{c#Wu#vO1c+!=@AaNG^^@9lcwKDaNA!Dej5"
    "3-BFyGkzBTiZ2iYNg)}0tdM-NkSrlpWG#7+1+ZYHhtgMkYfg~S)D@)eMbQ)A7+2D%H|h+>otJSt9c|pM+$$Wv`(!g0+@muLmkpPV"
    "I;E<KbLMW%byU{q0(Ap)%Z%HN7Tp$?%Q4PWFWpw-Zr8O;y>zeZE*W<;y*v_yf7Q6daK5?w4VV6I!+GbW-v_C?tCwK_#H=-JG`tKg"
    "V1bk?c`X5UH(DSSU}|k;IopjL`5j}9$zQmcz}-rbXNSvemu`n~H>8jb{HxqoFOczX#K<v#)bp|A10$v_@&ic^1X&LTY3~Hm9tQH>"
    "6(l~wP2v+k=956``-9vMY)0~L0jbXgsaK`>A&}>dAkmw|w_%&n;~>eq#5Zkw(EA|GAA&r81QPuT$n-vt>ir<m-wT;O2vU6*odQWd"
    "2eSMZNb~vY$n6At3;)g%-^#zSlwVk`#B1<I{4U;u58yxWX?zx+!++uPxE9wrza1omD8z&4NgxR(5hRj-gGYLkKBTYs*3L{UWFQ$#"
    "vdAcs4I`jRd>wYT_$usv@*vqjpA}#EyhOLrSLy5W%bs2IUCq}#pU}_f=Wbu|IKSOFru`a6d`IE@dZH&h-P$?M;r5P;IK;u9X6+oG"
    "fVLox97G*^kO80(peH~tfIa}*0Bj4;4`2YmK!EK41_SH>uoJ*gfMEc`0d@u09bg2&0RRUATxq|IR)af>{GrYLah&4_jt7?jE)iUR"
    "aH-(Zz@>xB0yhd=Hn^#dGdLGq9=Pe?^1;n=1mZG)72uYFTL$h{a8=-zgS!pf?ci2`yART?1h@v=HgK<kdkx&{;OyWWjxz*-!{7)w"
    "3Qhs11Lpxw4=xZ~Cr2RZ3a|&jC~(n^lVrBzG${gC46X!RDY!ClbHJ5@s{pqc@&JFN3i*>e9XaGK#}RT5gja!k0Pa7C{ONO!GxS}6"
    "A2_P%UT~i|a_BzC5&Aj6{Q$p&`(K0m7Th6lKY{xN+);49fjb871h_vOr|BthXTY5W_b0f&!PSDh2<83*?uw(D=^cSed&g;|1GtXh"
    "IytJ9uHd?X>kcjgTu(<ejOT-nzd%Ob6q52cj9v=QNFzA@tZW0$4_qL)U~rwlg@Nk|E&|*@aAzF{(BF;&ILL7v2RmwT2XLLhbp{vi"
    "_yu<Z7XdC3TrbBjq{?xCJm@$;-v#%+<2d~g+((WYdcpAvy#(&E;}_5{=NzZddB-W>=?uv7-yq9><F1YqxI4HW;Cebv0C#5{+ky6W"
    "pnVo-eGRm}23lVOt*?RB*FbAK(Ao~PwgauRK<g~f`5Nea4RpR1bj|~v^StiPF#~kY0iAO|=N!;E$6E$kgP`8P(?M`;&`L)QS`F?J"
    "xGUi5z&W747#stq2WJB34bB&wKh$pzxRc<jAuTWA9F%YlN;n54oP!e1K?&!egmX~BIVj;AlyDA8I0q%1gA&d`3Fn}Mb5O!L6pe32"
    "et05k3!|qRMo%@2o@y99)i8RhVdPZ9$f<^rQw<}h8b(evjGSs1In^+7s$t|*!^o+IQBw`0rW!^~HH?~S7&X-}YO3*R)CNXLHH?sI"
    "(jKH5B!@&mTqL-j;Cg}U4XzKkzTgIfTMTJ{7D#?I*?`)B#8-n<SA$engH%_8G*^Q(SA#THgCtj@aNxWKIIjWDYk>0_;JgMnuK~_$"
    "fb$yQyaqV00nTfH^BUm11~{()&TD}48sNMJIIjWDYk>0_;JgO7t^uxVfa4nAs0KKy0gh^bn;PJz2DqsKZfby=8sMe|xTyhdphs{J"
    "Xsuvq&ko=^f$Iz|90lTT;3B|9g6o9>>H9E>KLqy?YD+Ib_!79wFhV-wcTp%l0PY|-yQ2#9P8H~#D$qMspm(Z3=Tw2dsRDgd1^T9n"
    "BstcQe&G6p8vt$)xSPPOf_v*6Yv@)KN?!!`GPrjje8^D+dZ7w*L6s7MOeg@KcAO^>;3C2G1lJ2(Z*YCU^#wN=+y=*a&^ooCb!tIF"
    ")Pjbn1r1RP8le_6LM>>7TF?l!pb=_8Bh<p0B+C&BGug9_gD|!Z!WcRTW9T4^p@YZ^>Qw{vs)2gdK)q_9UNum!8mLzd)T;*SRRjFj"
    "0IxN`YYp&P15c!z9e?79jtiu{<0Py=IPVljQ#C4ZoK!*_?*p~oK)C?)&p{Z6?Hpqvb_<_RJ2sPS&@mL&cRql{LSA2(J1UNmcz|Oy"
    "e%rni?{f4Y{*EU=Tfad@ISxY3PY{!%!&gXewBvU{;S|JrL#!vn`atX%!Npmidj@iyfVGbYjI?%+FGx4Xha}taC&V5V&(pu~M#nh_"
    "o#rbfh{Mpr+hP8rI39-*z5rg{$5zMhc#PvK*SMVG_zrTN#&0`b1|Giv9`{IY4no<dkq(}5E8y9+0-if7;F+@mo;fQ(Z?6D-vytl?"
    "{U|;&HZJqo2s$^^&9FvWC*nB9PlR**e9;a4pyp2OgyR6TfQp~uCqQaaJ?yyHDCQ!#3*6_p<4eb%j$0j1id&vC#oyrWcI<WRf?nX^"
    "=Vkma&2aIz2LG#pH^&0>fBHE#wh(_-^&Nl8@JaCen@#yw^Lbn5-!1-~8|3q1b7eXHb{xCG{IxB_pKmR_N~tB@#m`5kU*96-)6GlM"
    "b@)B$_zh(21Ux}`=nv2*H<D|Q3wsZw{UG><98WslbbRipad4Y&Z5=N-K6d;r`pk<<u{shQwT?c}(`_C5A?|TrcgLfS<BoOUKjC=A"
    "alhj&$4>DNNE^pC$4Zb`+2@Ye)HZ;A=nlQ!#?j8P+tH@g_G-3$_zAh(Dt3!$n(ZYuhvPkMy+zDHr&KnT%^T+G43~KD&x&@c;pZ?S"
    ")i&IX_TL{O{~6hTzuiD4Z^yT-mU--7@L$v5|EKz&)s%8jt3@0A+Q{^G{6{($TOEH~66c9D&T;l}!}!pqx9@i4OmvO_;eQWva*!X#"
    "V#hxFS%)tVxl$e${$R%(M}L9cB;y|d_mSxJ4~2&Q(v7q2ZlM;&y~-VoVVLndjynEO`xjz9Zy~*CKgV8I_<K?JZ($U^0sbLpJMl9r"
    "o6X-@_&;6m8TNmAR-ABr*6RK0|4?Sm|Cy~D7?IAWShHgUTGX-2E&c$^Dgyr1zc-Qp;s2X5@lRz-|5L6->(GPE{=4J;pXH7G)8qCJ"
    "&wu*AQd$GU{e{)9bex4p37cNrc2^#rj`Q)XCjSfFC;l1Y{|jCJU!fq<i9~SwOs;>1qBQ>v4JPBsLb8}tY3v5wtNC|GwFUFM>p!BV"
    "HemRFMSI--Eo#Z~%K^>*Mki^t_P-;hS2}5IZ}e1psWvx2QVxM5LSiV$3b*S?Kyr+Ld%{IPg18Lvi~oz>M*Qd97H~hfd_bzWv<1TD"
    "1JczF@L;%nK*~A*-ice$5|%LuNL(1;;cyX<ysm(Ehl_v&MgSfOS0|9fUQlWjTz<kLp&v+PEch0<{6IRn1@#2Dyg^D60Z)R<8>F=#"
    ";Qit92B{qYWe$YP2c&lptOt_eQb3B+z)y!u0cjov{z$kKkm^z3kAX`8>COTF7Pu6U@~Kc}E?nLq)hnSrR>Nfk>0Se?nze9s1Sww!"
    "_=9kD1ZiInwSNe%P>}i!fNz8=6r}$Vz&F7a3Zvjrz#oGv6h^~lz#oSz6h^|^Kx-FV-Y_EG1^hj@ykTVQ0sMWqykUfV0QiS+dBaHA"
    "3;0KHdBceL81PTv@`jP~8Q}Zi@`e%gIpF)@@`jQ09pK-?<qae101ARpbqZq6B0fVn2UlkpVSfVt7hIiTr2P%}dAK^mh`R)}z5<sK"
    "MqVBG4!Ddk0x|duGw}6T555VT!1u=9;QL}<@cpqr_(8DZ?f@e+7;y`K9l-Ad>+be2T04UuhQs*!8&=?+Fmk(r9|5ayPZ+_G;P--+"
    "xF?L{KFAkFb6@ada18inYz99LC&KEgKkg4cjBW7KaXR=g!oknR+2H5k9OS{rI;`sRa6b66@GKMpBYp+a!#KYW@RfKa;A`+2@ZW{i"
    "J%e$-2mC+qAK;(Hr%^E10f7I7{{kO00r+*e4tzU-kpsFw0iWB1qo5H2!4D!q$OAM(ClmtOAp!-1hUfu!B<TZq6o~@7FX;<7XbKd-"
    "bp`l?$zX^XPsT&ug=8V}1I@7*1%mddLSCRh?m!H5$eoCQ9=QwYK$qN&6woFsVWql?tOC0Cll!5Z2g!qwegoNnf<ePPjXHsrc?Nla"
    "rg;`&&^22T1AX%XGJ(!{3H)tz8)^rd=T(S*oxTqK4!Q&UH|d*@eka|Df<P0!1tsjFyHEgVq<4`QXr(>K2%71A)B&{92gm>#>O;Wy"
    "(!GFxL_b39L0f%-d_iM<irRqI`V0}!T>Fp?wAbf=@2C3#|AKyj6wqW}B0XrcuK@p=ehv6H^c%pxrQZU6kRAk14$(u1f`&T`_)qjF"
    "z>m>m;Gd)?fs<-l4gLjs0eOPvy9hj7qL%>whyDZjWqKL#EA$F7Fg??w5YUL7kO8z}IPwS07y)=sr6>5kKreDj*O!G})CtY#B{ZW>"
    "Xhtug8FfN4s=84pG^3Z$j5?tiy@Y1e3C-vwG^0*vMlYcmbwV?G3C*Yzn$b&WMxD@%UP3eKgl6;-I+38>aOs6+B*LPnUg$@HV&KvX"
    "ElGsUV7<_l1jWIn7urxKw4oQ80T)39aOqJYTm;R6OOIy5MTG5Hy|BMaPzhXmq4h$9)(a6DiU<v*N4w!7LQfH)r}RQk5uvB_LQfH)"
    "r}RQk5uvB_LQfH)r}XGk&{IU{DZS8BMCd6!`U)<Bz7cPqxXvO%XX(+8a1nG6E<O4Ut~Tg*xH_R@aJ50l;p&7=ApSq`Nw_+pKj3PE"
    "s^RK{PQ%p(oq?;9(03-G@7f6+XA(NDoz!vvz~v`3-Bq~!q`s?%%TH=O{zBMK>OPnR0Iq641uKB7deDFkfUDZj6MF)#>O>#x1GuUg"
    "+hUlJN&OfA^EE$>mJGt}aeLHR=*l3WD}!(d4uKf1F@vPW?1H<1_Ehy|SKO8Ve<`$Qcif%-k12F$58Q+QpD8qHPu!FLuX$a4>LK*0"
    "htQ`ULZ5mFed;0fsj5k_(4<&s(qLSM%K)#y72tENiiK7U7Frc^o296u(5)D6!`r}r6~7MthxkK?=Ngs@4I3adEEO7-3JptzhNVKo"
    "GC~Oj9mn-7BRZl3oNHSqv@H|bmI`efOuCY;aF^@c0HJe(h0YBSIyYG8+yIh91|V-ThztUs>)Zgb=fj)KCKaGh7mx+0qtL&EEFz1L"
    "UT9%VmXIY7vy?1_m}O)c#BjZA5_*{my{r>@*@N6e?t!~pFB74c8F_#_041*_Yf&4rj;sS(Tt}OPjt-#D(dR&;as5k${-r|yQlWnd"
    "-A#9c_I!uFgS>_2HQj*b4bo^{AE9}5Li2hE&8rid*F)%BEVL~adKL>kON5?fLeCPRXBqvO{tWmp^cP5TgdPF>C_M`Juk=^If1|$v"
    "{yY60aITRVJx-4UeuAEWcvU<9LH_`4uIlJh^c3J{=o#?O(zD?IN&f`@Z~8a*wX_!e8`0w)%mZ~4+ML^(>xh(AbvmEjI`?z%BTP0y"
    "xQ%Nki4GR(ms~MKjcMa4@=(zC{xHiE3ZPAygpW!1x=6#s`!jwrp&GkSg}#9jj+gN9=2H7UDd8m*w(Tilxp?lVJoE6qjlye1STD<p"
    "f*JB4WJ8%E1!{Y@gw-nadtHV8YbD$xVT}p{n1ms&bwFE{PC$x;V+D0r8wO0(gcXEB_PE~<z0>`E?+-L#Xx~21xrh616=!mEgeBHw"
    "=pTr~{qSPfP9^?a<Ih3_HSG`2#X&GXPeRk-c{K^vr1Q~CSd*>+Y%R>a?-F~=R>Nv@H_Wx)MYRyR2paA;&~O7mTk_Rl4`Bhir&tsA"
    "7OTQ2u`Z0}8V<*D-3D5*0$0KsatW*p6S-Ey$@qT!08YUh;j-eFL9f~HEBJLNiLV$(;7{;=DDg|Uvhg?g5S028{sm9L$KaaAZ5u=B"
    "d`+3pwH+=HE6bT&+kr;46N+bpp3~zw#GeG=xm=&&g?yHX7x7slUIN-{5MD;I$vC`%Yb<;hw_}UffW~?VuZ8*E6}+9bVQq*4V<L>`"
    "U^GM!Zx{zr#E-WzY7gzo-!pUv$J;U%9IU45_bEp3U*Mym{+z&HWmm!fgMs|m&593cXZqE2QeUZGq_5K7sh@_Bex|;}3AOkBuedAx"
    "Z}Lqu9oDbZuQjeP-fLWAeCWFHG^F3I-_aPFYE0+#8}*Orx9GS2|BeqcjWP@|*m#^PUfy%#XSe<X<8#KBjjtQu7Ep_8;a|o}`tS9J"
    "^`Gj$<j@)RWS&O-ulke!ub{q0e_nrCZ+AkI-sEjy2BQmxnz|c08oFE$8rm2FML5=!Xy{>xGFS}#oNZzlVH)*sanCNEJq%@rd4|!3"
    "@lO1@u%G9U#&HN4CWD)9m<2vBPeSK?E^CIphJA)5hT9Bx8&;btO^XZ<8Xj&Dt~9MRyl8l}C1`lu@Qe%R@mow=jr)z?Hiq08b{gLG"
    "9PK$?(Er--!}ahM?@#ue{%^`@jGK0wJ}~@j_}%oW=}SYk;ap45aKUgDmQ6a(GS7KNPh;EbLDTo9!>vJ2o9Bqe&e#qi?wY&jN^`_`"
    "+_=g3WMk*K#Pc@pO#T1^Jv*8%o9x$hIi`tD+!$i)%Ezd2kMZLsuFgc9&a;hYM_zujPTn*2G)5Z_B4qM6wdc+lZyaFi4Lmh+#uVdF"
    "W2SMeX^<&R@Y0O)jPkTJcE+2HQw7f3#2GgO+72AYO*2g;#v)_6smgSxo7-r5OzVsbjLQVR-L%8$Jn!~g-K?9X!Fe5_el8u%`@pHY"
    "puI%<J7pfq6m0?HThs}3J?C5KN@#bki$vSOm=wIjSmV5M8RfM2coIB9d9Jcx+zL4W-OBr%>qp)<TyKdscS6ulqOCzMi8gjZ$qT2+"
    "%i`_jq}!Mt=Yx+C&j&ppc0m{uo{xJz!)4iXujf8jof_4xF?7|HL#G_cdb=RkW4vFl2W9)XAlC!4ZUDmg^xWzBZWGAIkG8*|p1h83"
    "?nTd6McT#=+Cb}IweW&&1o%~a{z0qwT!dJa9^j7>_&d6(;BOVUuZV94vs6ri1s=@jk>sduHu!(=czl7!;|n59CxM?5`1hO&`Ci}!"
    "B5wi5kw}j&z}ywnvAV$!j~p;3Cr3oy&jhX$>HT3Yg|SXI0PtBN?<o=QBY3D6cs-A2H*=oZWI?M;#LwpClOK3IeM^_heNm%lMVh6;"
    "|6F%3_>)EY`Qq+w-4O8K7Cej-@#6%p7r2+8yPlUuc8c_!MSKr|dkg+Q5G4;0@q<MCx1v425qOM<kKt)(TaMGVBK<1SR(A-zyGYYr"
    "&<YTEfJlFfVuJE7=?;TGOti*P&MkV^9tUYMd2f<T(IYSNH0ZLx+v%PVyYBwK_P#vM=c;@BF6Z9&d&U@yF{Vjl$kwE>q{(h<L-ssE"
    "l57c0laM5B9wZggkR)kHwg*X)>|{^YF(HpFd649>3_hRve9t+b#m7=l{eIu?e~<h6oVo7%zRx}P+;h)8=Y2QA@Hw~m=RO~|W&}e@"
    "$;$78@k)eW)nPhkS=y5^i|gK;X=vv2Fg;XCF;1VxdG`A*BW%ifT63O?oF_TIK0>Y|+Qb@Zhy?Ut)ezepVSC2VjcdJ$;TER$B0p`x"
    "e0bc}LYO5wAuP-3MMM+K<FY(tFbA$s?eq|fWod3xJ(g?qI%CM8bhU%yb(pIAIo^d!eBO{x`ZL$PJLl}dG)$tL;*ub4WO7>%WR6v3"
    "3{{!(o-8N5h*z?@*^Ka8=G$1tJeDb$!c<M>5_>cLCpkWi<MTQH)13clPJe*$S7)5XDP0z4&+Qtwvd57Bc7=1UW2)9MhI;%~Q>Jhg"
    "b8IoEr&GGT#PJWgMBas>mT-xSxz!rMMe12xm#4@_L_X8gKAiKx0LO@)E5s|w5~Z$jdOq{Y!|A?2oYFV>x+ByakLEU_FS&F(USeox"
    "jG%t)_kyUGdgta(4dqK<&pLeXj0x<lDS^Mz_^ZIaY0#IttrvywL}7{XSY{c@Y5P!4hKuail+)IwoXlC;PxB`JEhavY`_*S^Hr@B3"
    "8|ucoiJlG}VHAvpF^~l(;jAfSikPCNSm3P{_%}kQ>RP&vZlphfG-w2!;1v4L@%Yr0t;Hsu?`bFMVR(q%qPt0SK}dx0kPWlogddZy"
    "FWv2==JNd{!Fx$ItL<usF2px=)CiP8_intZKhhuTPms2{SYiV#a|>*TU62E(_;vwL0OvydTaxQU_o2{DD0B}B-F&h|ZPT$jQCGrR"
    "HbF}0o`kiq0rtZoI0`4i>ZwFB)})AUiti|g^&BXc>l=k(N+8f|SrIi|&E(rvwyN*c_iCpur7O_g9*_$2VG%5WyZ~j}>8k^z1nzIh"
    "hUtNHnh&fHy0L|L5q?igkROEuv=djDA0hlyhafMgF5%o5h=1e5xIsLq$MsL)wwTUb;MzmpE%l#-H9mqNy#DKn10vD4ox<<dzcF*5"
    "ufMJVTIfqpbU<$EW2@fWo~L+UAMK=~*-QGOq~&Ak4%M1>UID_Mq7CiLqEynY{0%8Su#d}dPo9CWT&TW5sV*2O)qlrJ6D~E8<+dYA"
    "u3yr}qpY)RqQsvHlZ9Y8iGgw~^<JtY)Pgz~f0RoL-o7*YhIYL9&YfHC)xmb9Rwa&A3X^!EvkA8{-4SzL@>4>*8h>4ixCL)73DmAw"
    "7nX=T@Z3_Ta)CNI+((hx;5|C90#;#Km;cYY6~1ll>S5~#TjF+gO#NT3WyL@(abyz(ur9M<!p*mekgU;-Ncz6eTcyL^vQ%T}17E{8"
    "hQ8lASer&+avOXnA?zI`JFA3%Ox`T3Zb(*x5+2Nv639W{NP&1P1o2NOsEN`R3Cn@z?}L57->?348;WQ}1z;HLn@)jb7HjUWA&oil"
    "2z!b#oW4&TpnIFBmtkA)7J_${R?(mfh^p9k3W}Q8md}e?`USK$vgyVmF&o=!hL{U?!6V`e>_r2_8QMoGT^MYlrGM`xt&XD_Q_sQi"
    "NO*lXe#yf57chR@M=J-O@g0}bbOYVgq}goUO1IOUbXQpDoY%dax=vN6uFi1UJKc4EXM7;cah5o1o&9>Se#M;$d-QNU8cw+D^*B9I"
    "Ptn<WmUG_8bK~67dcIz)m${?tV!c{#(A(TN=nUQQSr+etI)r5$$8ZY6IV`I#%>;z~ZKgfiV`hQ^7osu5Lafsn65NiEgrS^s*f{|e"
    "p(<jn4t32iGY`4m4B9{&=e((AQAt31|6io%yjvPWiksr(5e?8AGGQPLf!AOpyv;H`)$Qx{MaiB4b6_DXv7vuRzqO08)z`u%*iJP@"
    "i9bv=hBNLCHwR@t&m9H%223PMH2vbtSyRH4HWf??m2axKh52ty<nct4Zd#bOrlaX%dYZmrv3_Qd8H!;ThEZk=al&Mo$xbsf&FSoP"
    "HZu{PH}iruGK<V2C(jvgJ!Yv{Y1W%9W{1f!2hCA)!JI@2E|{y7kMi3n4*q}sSd@*i@piE@-ks^ra~HWw-IeZocMH|XJ!lhc8Jlb?"
    "+f-ZIHn2@?E8EVZr(=8B4BOuhwy)UXcC;O5C)z1C+s?A{8B-U#%&xW@>^8g09=Eyn5W-XToV{c{j&fWl+DYQyc_-FMaFVb!lBkwW"
    "ISdt1)~aKm|2M+W%xQyi*B<NKokMRY(;4Utab9yqI&Whb@8mm^FigcT1H%%O%Y_)0U|5b}t+UD5?(A{)lbkqbSO&n2M2_XtU$-zy"
    "XbB9Z-3lZZZZ)^2o9?FJuZ7#z?dW!Kd!j`2a|gLY-C^!13}f6Zcd|R}cKpIV^@}eHq2oi3NEY>eM*fMn5%~;0@-`QFKR}r6L;Fqc"
    "^^rB2=^a9TtQW08wcc9=Q_6dnBJ9ObdA~uJ#IQ5NEey;0NU#0m!TziEd1-F;hx~kuAHB8-<0X7JHtRLM!h}EHOa2l;8SN`dzIQ&&"
    ";&#s;it#TzTgmtKp%#=!@<$*X<M|lj2+wSU4_u?2WD7lIG0$pm5yI&mhw%-bY_jit<YRo|E5fB*<x&vp3@TUeW_TZA)>EilvDp{J"
    "ng?~I@_2|dCp;a<yU2f$=9Y;bY4cx4_)7jre0toAbgIo>)Q_s6&ye-+D~K@8i$0io(VIZK`-u<oq>udA5nl8?^haKr8D8ft%dixc"
    "$eb+8uq(sw35rY1$u$hW^A4qN3fIs>P{*!fEkv&87fkO-P|x?Jamy0sCB9@#`JOpBf#Dp2s+X@2`Aa^B{9DfkhGdh@@$5r*o}f%%"
    "*q-5ff_fffm_<;gP+jy4=I5g<A-@q$mF4*!;Z)BK^6g2AWFIe`BruiR_i^UQ313;}4Apv|w={hnAdaa+-h1im3CDYTi{o2YN%QL-"
    "-d+e7b9|>4y%OD(pd88AHhNz`xQj}WkxW|~ANhMte5IJqbcFZw2=ak%5W?j?EK%0*_D6V^uNuO8eAGJW%(wEsk_g-7KSlM*r;{Jb"
    "`5xhP!jMR9CzCnPZ@&2m3owShz6jpMNM&VmD}U>yvQ~2`#l4>*tmmCc(&(*-@rIlynkjt9CrGxvv+0|Q_d^=vIR6lWVmZTO^i;mc"
    "@GO<3iZcH{^(8SRJLIQ83Q6xt#-Bh?ec)X{^68m`@PKCq_aNf%Nlv+w`i0!aEwz>Vc#e<0KJ;M9pCjHP%|%$Y3Hp3!$7)3oH9&Ee"
    "TWYCd)OXZYmj6vuBTT2hbDqnZ$M~-jR9`W#j&m*6c|M}AOP&ds;^my}81q`{*Xn(u5Yzcf4fo${mfizi`kJ<d%92l#49jy|_em_D"
    "AF~XkGd&-9YcL0D(3cC=LMJ@uSQq_9{ydjhieX2FTe%mnCCuUq=fB3Byd0q4vV1C{lQGZm#&TOze_X-R`wes8&^7E$>c}--A<4Zs"
    "ieWW|{TLqNe!YQvbRmWhG91A02tl;BXdP*L*%@sthfnnoYLCi6+bdV?$CQKWClRSms?#Et&+v%nvpVkJH|bQ9`Evg)7Ax7Beeu^1"
    "e}nKh6o13;N9S6M!Cw~s=-UUDC1&Dp9{v{LkG|lo#2>Ay--5p#_{+iHLHr%XAFWqEi@yu_yUNC>lox?cJIMp$c0pRxA(sPb>HC2C"
    "(Nmh_d9EgIBm-&k4%$a?{T;%V8ohnlL|;bOLVruWMxWyp(p0&6C&p6&^_v8}je4;r4Cv|7n4;GpY^)FRx3(Gl-RCWQt2ea6cpNN7"
    "{v=?aHEgsdm)76XTHD?jXnkE2jUJY?OKqoVDCH}Mz7d=@Ut>xle`_so4`4ioeY-Wzxa&DBomp_)Yz(D*X{lcxH5)>$`Wl}>^H*9`"
    "p%=n-He1+L*ut*C7Isaxus>l7dlp;RbJ)UO#1{5xwy+(xu-*T*KefO7Sf}Z9SLqhIt?sD1=$>Y(?yLLhLFiQu)1&klSQb$tqJqxS"
    "ll3$`Q_s_jBIfC(dZk{kx9A-@M<3Kj^+|nJU(i?4VX_bvaW&FH48%hsl%Z2NAQ>t{s;LXL(YI;}t)Lxrg09dDGN3;UhF4%XjD~SA"
    "5vHJ@n(b~!Pjx;lwp(B|`l+j78U3{@VH<{B7;@2LJ&ykBIk<$rsxq$KVWKg_npnHT?x1C$Ccz}wnzp7%vN@(4hKd-fn(C&mX=Iw2"
    "Hm1GlY`UA?CesWwL(FStq<PznH<Qd%GsEfXv~zlyIcA|*=ww8`VwRZYX06#|wwpa>zd3A9m^0?Q$us#DY^06E8V<KtZDAYdX4(?A"
    "w5?!MY&8s6zD=`fPE)6;O}8y<Tielg37=cDJ^gcQwy*7H2ic)^m>p%u*epBQPO~#H%(IK^QoGWww_AcWvpE<JVmN9~+Ozh8z3K?Z"
    "I#EuH6YnHCWt?QEvXko6b{b&7lATsqn@(7#UKlbk^v5vR!B%l@JJ08gcE&jqoheSXGs~IpEOwSTtDOzbHfNWU>l|{9JExp;&Lzj="
    "D%W+R-B>rlO>)b*72T?Cb+@kD$Zh7faof9{-R`{pB)A^sZFhWd?F6lxpfwZjb_|<>t06G>*DeHBEznAZ;0gp@eZcDvBGUY;2_o9k"
    "DuReE5j|-g0IvcF%=Tl*ikM7u_B>y|G-73NPMqe$!{)q2BsE@CWK3i{%@XtMZfa!h;Os5U#zyv{`Bs`wjU3Lu+wco}*DCJAh3sL3"
    "I}D}7u*N*e-?+7nMy)p;%F~DpwB~MxL3>F(1UqPs1a{FFYH0+YNMF_EV2k||eKJgO0X7Ti<e8J02W$+@Z!uhN>S4|mKzItk6Bw^$"
    "(Ds%eGu%i}X@<{nN>@WR+f0V*2`a%blT%8Ojxa^-ZnA03KM+c|k4A7nO5{p7gK#%=#PqdLhAb;cq}dA~&u9gp#?c#r)|{>}b6KZ&"
    "c(fo7BG;^;S{r(67F?nECmb`RY-FA!8wSWuXlXmsypDYg;WIX!W@v0<I^B!Dx2rDpbA(UWd1Q4suOiH19hwY3v&Ni3wCU*x4{Nly"
    "?U$x4&Fc_UInI+jvoe|XirY1e8B<I_gVu-{XYOK}X?=biQE2XT&{9>80)5**2Hg<Pd(4v=4$Vw-HU}_&H)k>NUvFg&khR~B;%Y98"
    "A?psvzPe&)MeVcZU9x1%gEX&Z(0*16%`*&163Ws!V9IfN@<>1&&b4%|+9}f-;oW8$&8Yy{-g_<Pmj?~m>gx>I(%+cgWcBIy5l>@9"
    "UP(5P-8dJ}8kB>~7{bZ$I6+mC;TTStW$MysL{KF$?96aAr!Qlf0YE!ezNbm*1_OGgD%(EKILSj<W6-;SgHA2-i3plx7rg-WD(oTK"
    "-XYnj<B%1a1?|aOAt<*Hm-HsH3gN$a-m9hU#}MB&an8#Kr`r$cq&SDx^A@*ctEWRQ$p*tFun3`azC@Vn5N|&+>kz(cwvdNnsPFvE"
    "pzOhE(*t3SMe9$trGBK==p2M!=uDbdcHY4Bd`;9o$~C>Fk$bu%x5z@Og?g3aHGpJh1obk#Ks85Lm1eutC&Uf)wI)ees=pym(`ku#"
    "Cb-m6XKZ!yO>7-*uf7barmM_(;)6{kJK2z@R*9qq$9@`{-%xuI{z$SR;|+N|B@C^|{@GBTOrTl4dbAQ*rWmrct1wJwd1%709Gy@n"
    "@7I?QmIksL?qOI4=o`Yl43_}bLK;io4?UJ>DB=)>MIDlyJ!U2OkA|%72wR!Hhgh;Ieu8T>lLy$lWtyQjdcxFVjTg%~u@~rRWPj*+"
    "K;CpZ_lrz|C`%O2;Qo@uJtdjr-`iF^kNYgXH51Mg4_QCNo0+U72o^C9v#xlU@Doq;r)DB~5Huer>oT;KJl5(2RSL}qp<bmHYz)ND"
    "Dr8Hcc8z059#d;eUnJfGnv1=Yw6PpuhmlQY=_|@s+Jht4vsRhQdh9cU5@J`7#<RPqc6v0R6^kP?*2{iI(xv;eu8tyIjT#&6TC`;l"
    "I+x6^ti4ZTN*2p!K2z(p#HFeXD-lGk9!uJQaLQDIY6WYI;egs$)d%vS`aoam^_EhG+q;RA_D-6CHixk96rq`W^O4D?wfuG;VWSd}"
    "Z#g{TWMlg0b~}w1)JODA^9Fs_qLT?_2kI}X1(1*5foW*ZZ7P7q2p^9HJ)t$Nng`OWJvjar$G?V`>FWwSz<O^Od3J`rp=~vq$Eka`"
    "H#KB!Mjr0-Jf{2zkCJAChiPt}&R0~!=~PDf7*wUN6D%`p7<yTXp62)@(nzRDNDrT9SxR9zg<#-|d^OSKhA;Ae<p2HYFYEyyshp_J"
    "{!z1le>8;7^g^#DmA|J!$itb$Uk^IvdxI&;>ti1vKcDwklE2i+Cqhp>{GH*VPlhnO&tCQv?*dLC8GASE>1f8^j=l{B=Dusnw7=*<"
    "{nz&)-!}o<uC{0(nu=DUo#-UGie4f^^cRE0D`L19Eyjt7Vv5KXv&4L{SS%B(#RjpBRx8;&f)44GBF=j>COc&JMYE2tWH0jQL@8xi"
    "W0fTv1T{MC0IzH^kOrSaUu#mG-t?BGFU@gICrsbVBSx~pUL{T$njQX;EFc-}^y9vT<;wbodVfQQtfa;co#xt`EE*g$zYIx4yl8Mk"
    "Klt;q4rm$|rn8iYRxeprY5C;CpZ1cx_0At0Jd;$;(C!UqlD6S9N#Eu(N#Eu(N#})594#7HvtelZL%1SB6c7b5HJ10j7w6sY3F1y#"
    "_wh*EMoBbxh;K#k8L1BEE{geBZhgFJB$OT#dJ-(F0G}#KCAnAzl~A0|0ZkE3{Z5UO#Eyn-+aXMETR%y(Y1z6(lIYi}e)}Xbu5Ig<"
    "Nn&BUw#}1Bt`Spo7^bK&Tz*<9N5PwNM2D4kyXS@e!}G%b;dzmpo=1f}kG!F_C3;jH&_m4W(Jf=3SV;GAh$ReHGF;y?qt8=fd(X^g"
    "pAmcLh<~x4juIA!>5dg~3Lkb8=NMjMn4gjP{4>(hbucoDVGP4~hKUTz(3LDQ88h~mmFYNQnc5#;mbC{U4YC0pODvlX7*M&2Y(?i0"
    "%Z_wCvFs9difjq44e-hx|6H)<|M_QyqZr0AjN@l?TC88P{PV*8mZuXG1n-b3z^R28Mg(^f`S;P#j4wm~EOl{)#TZ62yn|uE!0ER1"
    "UF+@up%QzK|9soBqJ>%nJJ7Qp>RgRZ#85rDeRSXGG0{t-FBFO_)S}RsLfM6K3gywSaMdEyVoDT^EZQzME_QI-ptzZF+logQ&xr3F"
    "KP3KO=sa5`D~kzyey_hp3kT%;F6_6Zu;lV0SyU92L=|zrctAWTYKU5*j;M$Iy)o*s=BUXYMqSncwb|o17IqUo#FOGF)b$x6Q#>aI"
    "i08!%;zjY2cv-wEUKf8CBg7lxP4Sj^M~oHYQSVO_lThbPMa`crW{A(k9Mt<?qTc^TtPrcj8nI4%D>kC;-zK(WFWDvbp#IMl`*8#~"
    "Bo5;ka9o_gQQ$O=0_VheaZy~xallKH_0q@)86^wJ7+Fll%LG|MCdwpPT9%RJWCfWlE6NmESyq+RWV(D&j*{7OjyxhSs{*RAYN7t7"
    "9#c=LA?juIx;P{L4RMfQ?lD#Wd+P6BI`#Lultp3N>yU(5-luklO#eeUd*Kh{?7Eaa8<Ml2l#M`%`?FFOl(7{7Df@qrvFlRuXQU1J"
    "@%ONkNNUSEy#K5*??1csM3R2I=WOV0&Z`|O$H{kPmYgIP$VKuCxmbQFSISj#wcIE-$<1<$+$y)p@8ov5Q|^+x<sP|L=Ez+6gFGM)"
    "${%_68SOp0`7{$9IL{<j72`8a%7jiZsiA7BTB^3Hs~%D9RR`5kJ*_g-Gb&R(tNN+_YJhr4y`qMx_tXTFVD2;}_?+63Cdrh#?TI7T"
    "rK2gzGob#A<`JhjYT%NnDa(oqB26?D>Ea>LLbMib#UrAlctU)N7Sdetg;*lK7J1^D$d_7L87T|O!m_B03&TYHG#uNlz4KQ5k75a3"
    "Z__V>y>dAA(BJEo;gl^4^~mLcKKW;QB-aOfWS~aDKIO03ANNe;<tM0{Zq!SDt#rH7d&2bx>w%lJz^yXc<ag!s_R<+Hn}0<z|Ig&|"
    "uSq59BT$3XtLg>4FEo<V2{)yYqYc<<=otuTYhvAY%H2AL&!JcRe>#<Nr`#zt)^WE`I)}as(dfZ99Qbc3@ZV41zgNJ2mw@!|m*v0y"
    "lkRok|1SF6^HDqYLoGHBWo$KSEDy>_Vc9^olf6(cPnJ2ztw`iiib_+>)JU~ZtyKrL)$zKSZl}BG-nze@qPOc@eN>;(`A`^2Ln9aj"
    "(_juPhV5_|P9cZVO-Iw;Ou<@{g_(d-R1UcjfelfUPVSH|(OEz8D>}IYsV^rK(obiROb(p$uc&?k^rxJc(o#ZcpK;oanCmm<@A%2z"
    "81wgp8T~E7JSv2_cL>Yu+h7^OSoZRh;f!TB(>I#2jAktC)#|yN^B<hk@8`bHDGRQr=+8Oj3r@N2rOf8kFDX@V8Q6OeJJz{yU>$cd"
    ">X%ggmC&jO(z=rK=Q5TJOw)d*X*bjKHq#Wg3Y_-VV}81s;w9Q!kNFQXCysI{#Dkq79xUaUM!6s^9N;&XF=b<}*A+Dkr7sV*gkH(9"
    "o9SI0p!W*rK0$dTaQP>xd>PC1j=P24Q=I=i(|d;VpJjT_F};3HuH&a`I3+->yp!Mimdh#0d<?@X%kt9;{PbSNdWo^-UB@abah{F0"
    "%7IMfCtLXKhWz$6uEQf-hc|-KB<qAYIWx!|*)5bdi_^lX+C<OfHpaMzG45iFZ!yLjX?TTc*v>TgWpM}B!2iaZAsRjpl{Y8ULOEel"
    "IFIqnzn&t0;FN`7c@}ZX;u|GZp5@dfEDs}y0_kDy-AJd8bN#@%4AV(+v_{1-o$uVz-am5wpSVT;$@!0Py^aOtQxyx<=<9I#R8{!R"
    "Z@8qf*X2{y<n$Gx+ON8`MO6mp`I+DC$EE&@N;M^z%6D&}@-*lFH&giw=l_+d{4Go>*Ynf0;ZkWz@_W=zUoxd`mP+H7%8UFonXz7G"
    "tXHmMH5EC}ra)~TU|)f(4mypY7i#W7XfaISv3Hr+gciYGv;~gf=zmE%Ji6bFqxl0k;?fw~kL|t%ICgHt5i*y@#e8MyGyoj?YT#)1"
    "w0bUZ7r?z?<5ncnGhV&NW6jU1cG%q|HsD>-$$yWD$8kg-cgs@=VdITR3*f}|kdx_DW~7Dg+}RkGr$ktu4>?b+oPv3Bc_+=Ju$;+!"
    "enuR&D#`u_m}e5lP~WLXSb81~#0bkVRpS=wlo&^6$As#dh&^I7`Xe*sJb6VGR83SX^hX|7efZ9sD17n;`zk?Cr8#*j;hqU&cq8D^"
    "_;WSKe8F6VVRRVwhY)`ddx$b$7hWIUI%FjTSBLitd~Kk30r{q!F6YXB$UGIL(p5{<S@kyehfz{nL<aKwUXBFJF;Y&Gv*blpL^Z?_"
    "zN_j>vqzXd;)Z$#>5mA!xma|7H{mUK2gbs?Fah3&kKq&e4E_P1!<V#9o^}wx8u%7A!*{R~_QDVFqgn|^;3xPO`~tthWw>U9Q3kZp"
    "5l|BD(?y_^j?)S70MyV)P)Fab%j)t_ODF3TT@|W8JzZVb)@kr4G}P(PM7Pv`gO<<~9?~6kXLtf0hi>qs?hZYmkM4z*$w2)AJPhsh"
    "YkI1tQ&2ht_Az{>W`*r#n6DO~Rdc%?4d1BcYQ@dF8q_YeTZ49W!NC58V)_n!mrm3rbtzq1m(k^P1$~dcPgl_o@ScZSyx)d)J3Pdz"
    "RNC>LhYtEN{W#iBPw1|?o9>}|>L>M6dVqdDv>W1+Fm9g{55jx!A+HZ#0AIjYunsoDR`?!v!#+3w|5WSY82k*U;a9i-SHKHTnMm#E"
    "0#Hd8h4N^vm4F9zMO|4}gZrVruBq$l2Jjd()=hPD-3H1-YiO=J!LvG357E<T1}RkbKrEZqsAu!KmfP&VP^-drVB~=ZdKrTjVkD&K"
    "7$~ia>pLM;->WO>`=KhN=^C{A2RZ@maA~Gnp}p7&n(0TOukND<>yK$RTs(*^G$*We{!^<2+a$b2{<saO1$rXKpJz@(=;WJJK0hZO"
    "ZSsn&Nzl5Y*=bCjAB@rds6Z?(7{j_W#rpqB`}zWyX7V?QB-ByW&?D?9x{EB<NI2rDgB&{)itXi?fBgC<#T99=V}X>zobnT=Q0^Z%"
    "_l+YOVco+Ra~Rt`#*@qM?&miS1h5_Fbi%fucm3?aH}=tdi#mX%91Cmt6dYyOsZF}Iepo+)cK(a{B`62?LM9A=$?y?OhfiTP%ry}-"
    "4~KbIsr9;*ZiDTZi7hz<Tedv(g=bNAK1Au6f$}rQ7!%2NdpSsZWzkoh!EtH6Jj{2Av5u1?SwG!HIveHb0(kw;R8&9*`k%#MS*#y)"
    "I_UwOiDlJ-I?x2mBhB**T*i`udUHrXZ_=Ap)n=5znve<)LK@UZZ>2Fx;CSp`0UA-t7oePffs+0e%KAE#_Khg-TT$Y_N15NvQhxvr"
    "!9P*%kD=uMjIw{4TA%67!~RFR?-c2t>-FM&paMrqY{6hj7{5o%N1awzr|AY*lcubzrs-@w11fQS>LG;<k;0~^^+?~2MP2(b>w#6M"
    "Nq<INdK&BcE0%f96gDv?7G?5!nKeUY#&GMz=%T;ZLfkSW4=Y)Bz5spTUDD10Y-2*)Pvl*E-St4!(~qOp?Ey~)v_5Kh@EQ?#V{+(?"
    "l3Zux22%f1NWOw2a3Q7)DPn3U7g5A5AE4=ae!iXUhWwcKhFm=UqK~>!XXxjkEF{A-&>ud4DaJJgY5cwU?NHsX>ws2l^HdD;($KPi"
    "lBN*CH%$?QZ<(S9$A;yY%sC2kju_4n%Q;96Zqy4oEc@-nP}C?(#acd}Feco0618D4^=7(>Pvroe47U$nrd|uLQm=*AsW-#lNecj4"
    ";_3*~!MXqjA*V?auc;aM<f!_Tw1z?-S)I61W5A1C#w(2XHO4!P@eXIaBN;DgwnsvGXJ#liD;T3&1UcrYHaMnk<`Hr?t+)u;7<41y"
    "7?r0dQjgZ}==W&7O6V!-82y2M7t=q~Z|Dj5^ez3S9)a;UG4>8V!TgxxLp_3Y%&k_5I-}02bLzahpf0IAbyay({tfn6RS~CtQNOC+"
    ")W6k5by;0e*OXWJ^hiBQkJfMNaeAyCue0<d{l1>8>143D+u;nOX-t5siA0wW{{vp?mec"
)

# خطی که در لاگ پنجره می‌آید تا معلوم باشد کدام فونت استفاده شد.
FONT_LOG_LINE = ""


def decode_bundled_fonts():
    """بایت‌های دو فونت جاسازی‌شده را برمی‌گرداند: [(نام, بایت‌ها)].
    تابع خالص و بدون Qt است تا بدون رابط گرافیکی هم تست شود."""
    fonts = []
    for _name, _b85 in (("Vazirmatn-Regular", _VAZIRMATN_REGULAR_B85),
                        ("Vazirmatn-Bold", _VAZIRMATN_BOLD_B85)):
        fonts.append((_name, zlib.decompress(base64.b85decode(_b85))))
    return fonts


def register_bundled_fonts():
    """فونت‌های جاسازی‌شدهٔ وزیرمتن را در Qt ثبت می‌کند و
    (نام خانواده یا None, خط لاگ فارسی) برمی‌گرداند. هر خطایی
    گرفته می‌شود؛ برنامه با فونت سیستم ادامه می‌دهد."""
    global FONT_LOG_LINE
    try:
        families = []
        for _name, _data in decode_bundled_fonts():
            _fid = QFontDatabase.addApplicationFontFromData(
                QByteArray(_data))
            if _fid < 0:
                continue
            for _fam in QFontDatabase.applicationFontFamilies(_fid):
                if _fam not in families:
                    families.append(_fam)
        if families:
            FONT_LOG_LINE = (
                "فونت برنامه: وزیرمتن (داخل خود برنامه) — "
                "ظاهر نوشته‌ها روی همهٔ سیستم‌ها یک شکل است.")
            return families[0], FONT_LOG_LINE
        raise RuntimeError("no family registered")
    except Exception as _e:
        FONT_LOG_LINE = (
            "فونت وزیرمتن داخلی ثبت نشد "
            f"({type(_e).__name__}) — با فونت سیستم ادامه می‌دهم.")
        return None, FONT_LOG_LINE


# ------------------------------------------------------------------
# لوگوی برنامه — داخل خود برنامه جاسازی شده (مثل فونت وزیرمتن:
# PNG ‏۵۱۲×۵۱۲ با zlib فشرده و base85 کد شده) تا تک‌فایل app.py
# آیکن خودش را داشته باشد و در تسک‌بار/داک با همان لوگو دیده شود؛
# فایل icon.png کنار برنامه فقط برای استفادهٔ جدا (مثلاً فایل
# .desktop) است و برنامه به آن وابسته نیست. اگر رمزگشایی نشد،
# برنامه بدون آیکن ادامه می‌دهد و خراب نمی‌شود.
# ------------------------------------------------------------------

_APP_ICON_PNG_B85 = (
    "c-rkac{r5+x95Fl%nZgZTVkv!#YD2Cj4hO;(xSp7MYM>J$h_8QGo?h9=KH0hjc+RvLko&1g+ff$P_{7Dn7Oa-U7q{<=id9==l*k_"
    "=Xaj>eLn9wpY!>g&sjca&Y2W<Hzz3xH3<Naa&dOp1c1WaOCjLHv+KIG00eM%^>9?vGE(+?ue~Px<?A=|<}Ye`-y#$W%U`@vw+k&O"
    "Yf^JLr)TCSy{k!e)xrG2J9>uZm#;l2epq6-Y*ke3DecvJ7cAerEx92zt1#~5x%r;=)_ZszJ&~fc)GhNti`mgPp{K4#oxg3mIVvo-"
    "Mcw@h`%+fs?W*6uetYcL<GeRTQeMMyN1TJpX21PM4j+xOwqGB?Y4r@fxMTN$cWpdd@3`sd8Fglbmj7$Al<LsP2(PDad}2cVV9)0-"
    "J>S2NYOhP`9~`DyC(w31fPcb2;eQ21@moFuAaHb(+h)<<fQtTW(EA6>6@PEf91)4miJC;B|KGOwWbAVbK&jrv!Pev0r*Aoud$KH)"
    "62&R;J-#Cr-ceub^)szx%u^3qb!I-AZ0i(>ZYYhdL&xP&ov+#ZO=9G;et#YG)=DrlXt5Uz-&&cw>YSb362o80DeP~eJDsaeZ|RTi"
    "QAn8CHQr*8<y^OT+YjwuQuzVTwmQmH|8&^8`Jjy^E3|Gl&gPydTsJz#b7hw_vV?7BkhU`Bgk;^m$L-D^{R{5Bwzyi>uVEG4takOf"
    "#afitUYWaH{)^ke@XGbPr`gdDq)LzZl<XZhM!Ks!SMSVvHefMwSbJ*z&V1XT{n#G8h`@E%ShuPMEVnnmJf3SQV+YSiLoOfA`L0kP"
    "^`^G{U7-|1QK;E-tKi!nnISF~W+vR&j8rUf3ixfcEch?MCIZZuIq<{mY0+VkW(XN(UfBHz^W&b9Ga%8>UK_)p_?&BtP~ON+Es%*n"
    "8J0X2bi3h2eiM@IuPfYPsGDWDkc^$IYSr6hqwub(kI;o=4|M$%b!L#9>!krf%UPjAv0)N8$KwcHmVPGpwNKfy*c?KM&hxI@e!;yO"
    "3%YmHrFM(1%gMT>N*6O`4*QxFw-JgR_ze!sQnBuN<K|}bqR%47^t8egONrZ!14Q~WsKrE(71AaqOSJvJd+HR7&iWl1beS;J`@AQy"
    "`kaSHYo7Du)4}$s<)?(tK6@0;rV1Zj6EEBB2nYTnz&M3Qf2~9y{}YY7OB+<E0PH|w{adkro4)y<VsS4GFv9;ZZUeLc$p4OD>I`kj"
    "??-jC-xXVi7q@OIyZdlIPxpXVdJL8Qwr5LzP0rl}k6#rvx26$V-XF?AD*J!0EInU)<bwb7hEdI~)%B+$HGiKmmztV{dxGYJJ}ftv"
    "->}5Xe`X*%UivE6MdS0T$7Q8YxBXmaaW_u~Oamhx>PK`~LGPXT(Lb~x>pK##P+T`ic}_o7%U~>qP~0AouLtQy;I2&$Aj3q<i`HPH"
    "qqor?z(l~6gjq+(v!JO)m#&eWC&dsNyxjd77$is+Bx<V?N<@0MShK^*-}4@rG>#k+hKyd}!S}JN_xehguEcUw3Bff3n!3Z9FJX-5"
    "ntS1(R2hO9AsscM+`3D)kX^TR7<TQG!m<hQ3^=ARbA$j?l=c;^?G1p<lG05P;I|FAjmSzu1_}1U9-Oogo){47<^=(8b>UB4_8C>&"
    "6G;er1wd02^!CF6aUj!|ir1?E(5cu11RxJGnn`1Bfb9oj&m18QD7hvifHNW3?w7b%Y=L;SSr6xbjU<iGXh4^QyEt3CI<^8(GF=KP"
    "aBR;xG5#)G)~t=1#bq1P7zGlLj71Xgm<X^K=z+`dx$D3+MgT*%V2YqZC_&*R(mkMxZ|tj1GoL%B1;b4opdL6}T&$cIV{T)DI<4|w"
    "_qe<t6z1e%b~rDo7aZ|3J|JVuFn?g?5~w*SPJTj=y?t*0FPPHQF%vB6&6a0?eFi#dOc9_*9eV@QhKVSa>qa>*0|((vT9+B<K=4p3"
    "?GvD7?dn`d<=~+`xJ>~jrAco|-R;0F)}?2>)x!?!h%dh*;jD_CJ%XFe`7&<d<z(hM0Hz8Q+A@H%7(zYgl#zfI{PdC1Y%_dL7Cy>z"
    "Us_-rrP+&c)&F!N3{2p6CnMA%BMlc43Y=8borLK&WyI1_=e)*#R#mk=oXUxUT}%Cmg*?zORT%S=25{?v2Z;Nefa{XobJAtuo<b~}"
    "c;ynIcaDl;9r(s7U!WropHu{iISjB3smKyReP0iP_0O5X5a`m_%1;pYH|cl}gyKPk`+*&*A`1oxV^VUB;w1padKl`3n7{BNb|MBw"
    "_{oJ^7#qd^w)YAcO=GFS8!FnJnu`Q)^Mz=LIjuKrD45Q&l<q!ZCCV6V{<&4t=B15h+D_GP-f~@^W>;=lB^)o;g7b*Fc**1~gz43|"
    "$E#IoHvQ+J`QxdpmigH^zpq{5E4Q{j$JbM7QaUJ#^@#$N@1X>?*Iix9O6j>@(-?7VeEMyVWPx&Oy7Z-!LwLHs?*3i*00q3zF%wK3"
    "3XEGvh8=i5&Airf$u@87<PQ>b8JS@wa3zUVm*lenwz915$Td+gP6zBDV#+bAkm432d#v7@<EiYvT!yn3_`FsVa&kpb6mdC%Eka_x"
    "DT1BRzVfj$?*c7&+v-Ipy7rxTtq<z!z}T1&K*kINhHiYXR?ndTxFg>L*kV<NA&fm6)#bIC3Xf>e_a|a&dZ15_F&}h!5e*WoKQEG<"
    "UxmLwn5k&n0)$b0Y4XMMF{d4mc?j;iEhbP3?6D7_Qc|oR-`Z;l*Z(w)8<gk1Zh(B0ar<&%DerI!93dCbNwj$&-=Dxb=*({~6mvid"
    "wxYEJ+T*D#1)-n0a}iEqz66Oc#$@n)sw3#|<{Vi{qcFZY&@!PnvCFGcRY`cj%%YsebGg7hrHT=O5~;2ua3p2}c2kcL3L(!bkF78j"
    "WV#k>A)C)%^PLTh#~P5@!?V|uY(5&kPiD6-myty|A>vI`u)C`-ct6_EJ?5V(Z9V~i7<JzbA#qo&Dj#Z%&h7m%J3sB2aVE$?pdVBN"
    "?jX)+k+rt28%BXkHF%z&^&V`H67??5{CwazUr(L}jJmJf1|+$<@$hVq;e(iu8niDEW`g~4VfqP!5-NomobH0)6L3=oJq7F_A%#_!"
    "%;u0O7L2K7*e7^C5J?l{$h*(Sm}@RUM1?Da>^ttnV>$5KwK)|8k4%XrC{%YHvt}e<Pn-yu@|-xtLkxH}a!43ba%(?)fVQMANB;b6"
    "@ehMyuK>TE#=KV7bE(><=aFzxwa>kQE2-r7uMxoxC*&r6bJDjd3L_+WMVx*2pARAKqXrB;sD1IOCrKp68;!$`dojLIIlAQJ2AhQf"
    "t!kfA%>X;bou4pb4P}c!cXh+b%fGY)W~Nmn;`?EAND55{*+k8Lyn-?_sj>p%)H*C0F5EA-;AvKDpP%qxzp;A`rUuCu!5W-xhiAO)"
    "Jz}&!aOj8`$Sy+ol8zIN;~hzwJVig|k~NGl5Uh-)Vq~s<bYJek5sD3s?I9^!2=BAWY%+-ZBt`b8(!+hEwvrk3unEQ*#~r%5)*91V"
    "k+_{&1SZt3dJ&P-(nUhHOb2d(=;N|ukDegz(3|_EO#P3ktGAU4tQ6H%v4y_)&v-~{1cSf9N`L!2sG>4ua2vPE{c*|*+n|bVt^s-Y"
    "vx1d87U95X_=(J0(4AI*w5|9hJhx?ZWIPa()8TwSMU*m$`J#)FZb^TLomJ(HW@A>9M8iIC6%XFl330C*2Y;6}qJeVmV&KEnb{DJ="
    "ef|8vEGKF=Jfsw$493B`_Yi)#V$98>4E}EyMxr|R#yad&Ja%Mw;Lg_(ZNZH?LWpUV1iaTI{)oSk5`U@lVlDAC!d#0jCUui5L!OP&"
    "1UJ;>UTJZx$pxP1$d1aBV>1UF3{GO3$ORE9^vbEcQ5#F7!<wTA`(%rsgP^;)+P<sELw`GoahA%J`L1L=*>z`xgt~Di@}3FQncg;p"
    "<Z9ON?%g(h6PP^s62=y*Fgkvj@@Bpy&VH5?riBysK4qwaWb5QwDW<Y;q_}IWE?0;0RGan<c>(+lHT@%>iKT^I2lWNZR-`R#SN1Vf"
    "xo}Zj$>-o*BJ>+D&Q{onSB{!{E>Roub1jwyk;2rP3WOM8t})8)8oRH#eCJa2p?oC+BIgIadxapoLUez@axWu|3;l>AQ4!&uLHwj>"
    "fnWM~WH|8yZYmj|oMTj)xxjEG`$!d~Ktaa9Lgo1xBwva-KgO-g=03r48#UIdjvxVe2J;A-HGgD0d|{b;mInQ^Ov8YtBu5{O{C>7E"
    "fwiJOp{wU%3^eVOQ5m(SX<`LL3;Ey!ZAXU8dowE|_K;1C)x^Rskb6<KDMh92mR6%+vRVd?=aPE~bW1gEv4OyQH^0wowMJkfkRXJ}"
    "Wrd`YiX{feqCU2;lpmb<dCYmOIlF;S0&GiDibcozA3jGmS5}V^u!>gH66mJL9s*^g(f*CrRb9b1?^Wu7X;^T*CYiGi+uiZYX3|vD"
    "eqoMTj{RMXPq1zMu@U?DXezY6(pmr<7O~jrq}NGF*aMdRtf+<GE-Y)RqXd^g`Ns3!enmX5hf@R)yJ>3#@0Vyd@)Ei{qa|({DPXgm"
    "ldgD$6dAtx{_p3{WXSG`pawAuwd7-fLq(imJ0U;`|8&)NM%a76h0nU9{PzrgeW)~PQE%ZPK7wiM*ewTZ0-lD77R)hg6qE5PC*`MP"
    "q9z#Fa}iAJ@CmZqBpKGq6%(*5B>54}C5woIZV+f^+JO6-wD(n<2S~}?lAn7Fwu@csC&*6UH2t0*`|}xcQJcG<X1p@wYu~ExS4Wa?"
    "zrT_#7Q<FxDG6f)*h@(UN?o4eB3!-2A5d{5g)q`dbDKrmNkEd5-5~c_4R5oYJb6y@I7DQ;qq{^R**|#=kEP%GuKI6vBg!LF=)pDH"
    "61M9AQv;DS3G3W{@2<|nO$IP%uh}VvJge(rB^kfflw7**I)O%J%jOs<8r2y0&UEGsGp_XK@BFGFDrI@x+dPYk=@r#R4vmKXo((hG"
    "+2DI;-{X`+hYrm=NpbA_ygE2Kw?*n&d)AhG&o#H6?z?b}mpEAWQ`7(3aO&0SuUGH>deS6^-8cHNIWU(Qy&8M`f%kG_on(2Z@j_3x"
    "`kq%`w`zbai8gb4*)>HJcEbZ2Kym~U>3?>f%H7tL&?L6J78z3L26zg^OFrP$j}%_7BIjG9YObCLAKf@JNd(2U=p7wIqwGxWANAo9"
    "r-KI^Uf2Me!mxwp@P#`&ySg?6EEv6U)kPyk^At<zG=G4@pYHW9eWHm%3XF(bpv>Rl$3w=xS2S8z%-_1tyLP2gaLhDs#QyeRqkiSY"
    "!>BF7v=kw4j(dCW@sRQz**&H9rA~xvEG?kT$1I<23cg6}XgAp)6*Lc%12%ALAMHo2BeY%NuwAVaG)0h$?-QMgAl(!Sk4)pfSE?JS"
    "4W}qHnL#b08-_%ok91a_CwJUBkC%aw(55g0SnyJSi{H>kk=(!36?Fg#s956}aS6F#7r?54fBL!xfCq^=jGSGQ0N5#T_a})-IVG?O"
    "1>c}-2O}GA7Oi2r_q5Jx{WdemP+Y7DzjL*^HKdtpF#UAc@?;>#dnuL|E0Ick7YRAy!j7Jw_?mg3CW{#{$RMbv%2{BZ(p-7>JSB!S"
    "hYTC1jMsn+)KfOyk!X_-9+fyl<|0QCS|RCcv!ni>mT)~`N&%CoDpzhGdd}ir5u-VBiJ(Hl8f9tLn-$@QJXFdfCi_l576($?4l&vX"
    "Ny?jfBzV;iA;%Hm+#@&-iUIZt@+q=~Bm}GW!l)?VwS<G(3T=QNa+r*n_TUXl2Ecs?*e(gsht!@Sy8<=@*&j|<cE8<?r#TQFY+Z=G"
    "BH$GVUhvB*jNPvl;EG8?;SSCkV_f6oK-(pS!h#TN6@os+TQV`I8pk=Lz&8@dbjh-Kn>9$6Z=)#?!3trYA-|u5GlT#!Mxa9hiU7kH"
    "Hho}PB7^910?nRVO@`x*l*Ra(3^B%awOw<EE9k@7>|v9sW1edh8Awzy<ta3hxXbsv!BQkyJou(8w(ezs1mhGeTqwgeIr0f*TN)L2"
    "8{vK8^7S|)KU*&zunK4sF0kibc4T{*QXzoKIE5J~P)&kfB9MdBdc;4rJzi%4O&g#;e4R%3jdUszW{Fs>E@r;?0D^fFm=7Ho7sc<b"
    "OTv3Cw8;qBsthF-N=-y4CDMBk9Z4|2d!HAKLgH<4a7Q6hgE=6N^?iw=V!Kdvyxrh5!qIMgXvL%cNzRUL2E5|N5Sn(Fl`O=)p^iP8"
    "#LX1}y7FTy_EEOW0|$k7loH+D={T7Mx^ls)2MzGn%pG76@xXw{j}kCdeI6L{AWv!YGQE({tca+P-4U$gwNuL(o0GT;NZ_ZdC-g*<"
    "c1GG;P9(j@bbw7}<auMI`+}`x3^vs@TaF@l%h>dsuxY;UDvqO;_(gFnSc6@<@0dT4i}a$jHp$=>@8xjw8-Xt|*!<{Qas1l^v?CdB"
    "lB~1<YDt{cNa_5cH~`uL><LjZI!&5_XQ)ciAc~3RMJJrU$gd$%JJYY}z~m%pLg7;7h_!)$vgwOvR^8&aON8d_ftNN4Mr_-E*Pr%Z"
    "^tMQPion(GEEqFAlmEOje$?0Y8^hv)Jj?koTAX#Xg)&Y?l5LJ7&%2mtKmHM0&d&qWC(7Kr%i0OWKK0YUulz`4-pJ^bWTs}Uhv}0z"
    "b~q!4ylc;4mGxY+307VdzIa!I@%;f2Lw^b#_cd;l`iH-g^2;3>A3f)D&}B<4GavDzcM5w(l4NH1?T!Ytf}M3wNDimfJd2ZB%59?b"
    "47z648O>C&Y$pOfXPwA>XKYbUf0|>7eozAm6^0)|2Y^f}pnF%~ndylu9_{}KTnjt~npXk@Y#4vhA!9%0xGlOUrkFEk5m#Fld~^5d"
    "Cl$BV$~H?A<Dj{0@kreC^nq)c7MUMrTt0_JrbVr78LfFI3^XrVyv@J6DlJCsEk>in{kM;scJ@c#WBelL<WA-xfm2Irge*RGRqTu}"
    "8XXjKJu8}g9BZaR^^U2jpl{5o(TpczRT9LEHldFuX(f<?vilG1;@4S;&njV6%ZbRo7dF|_0YK_1Vqh+vqWde4F+s(8$y=$6J)&Dh"
    "WqeIUg_@LiHu1cz!WGerA1YxISd~u^9l^2T$0sH?Aas>uhbsw4Lyu^MpWPc6qw}9go42{Bm9a{MYt2Mw2o4)gu+F{%^#x6)g5Ig$"
    "G(E#G8$0d^Tm1rmzE20zF0cgM5Fh*ec(uJJ#*5CrkYq`N9C}OkD`yS$fKmDp{{8Vr0_~MpOI`zs8o-0z$O+}5DP=_V>964*eduW|"
    "!>;MNfIjNPrC|`Kv)21KSsMCgty|OV_@zC_qfjc%;#X0#W_+wHtUM8xo~rydodN|2<8AYwpjeqoH+Ej#{i5g7Ppj^T*}Y&*Km2>O"
    "S4Ao?D*wtyXf5rpKmAN6iek^P(i265k)#f@8z;qc=e+OY=;m<Ojv4nafRyK$"
)

_APP_ICON_CACHE = None
_APP_ICON_TEMP_PATH = None


def decode_bundled_icon():
    """بایت‌های PNG لوگوی جاسازی‌شده را برمی‌گرداند. تابع خالص و
    بدون Qt است تا بدون رابط گرافیکی هم تست شود."""
    return zlib.decompress(base64.b85decode(_APP_ICON_PNG_B85))


def bundled_app_icon():
    """QIcon لوگوی برنامه یا None اگر ساخته نشد. نتیجه کش
    می‌شود تا هر بار از نو رمزگشایی نشود."""
    global _APP_ICON_CACHE
    if _APP_ICON_CACHE is not None:
        return _APP_ICON_CACHE or None
    try:
        _pixmap = QPixmap()
        if not _pixmap.loadFromData(QByteArray(decode_bundled_icon()),
                                    "PNG") or _pixmap.isNull():
            raise RuntimeError("icon pixmap is null")
        _APP_ICON_CACHE = QIcon(_pixmap)
    except Exception:
        _APP_ICON_CACHE = False
    return _APP_ICON_CACHE or None


def bundled_icon_temp_path():
    """مسیر یک فایل PNG موقت از لوگو برای اعلان notify-send
    (گزینهٔ -i) یا None اگر نوشته نشد. یک بار نوشته و کش
    می‌شود؛ فایل در پوشهٔ موقت سیستم است و پاک‌کردنش با
    سیستم‌عامل است."""
    global _APP_ICON_TEMP_PATH
    if _APP_ICON_TEMP_PATH is not None:
        return _APP_ICON_TEMP_PATH or None
    try:
        _fd, _path = tempfile.mkstemp(
            prefix="adobe-connect-downloader-icon-", suffix=".png")
        with os.fdopen(_fd, "wb") as _f:
            _f.write(decode_bundled_icon())
        _APP_ICON_TEMP_PATH = _path
    except Exception:
        _APP_ICON_TEMP_PATH = False
    return _APP_ICON_TEMP_PATH or None


def gui_palette(dark=True):
    """رنگ‌های ظاهر مدرن پنجره برای تم تیره و روشن."""
    if dark:
        return {"bg": "#15181d", "card": "#1e232b", "border": "#313a47",
                "text": "#eef2f7", "muted": "#a7b0bd",
                "input": "#11151b", "accent": "#2f81f7",
                "accent_hover": "#4a93ff", "build": "#14b8a6",
                "go": "#16a34a", "go_hover": "#22c55e",
                "danger": "#f87171", "track": "#2a313c",
                # حالت قفل/غیرفعال باید از ظاهرش معلوم باشد:
                # پس‌زمینه تخت و تیره‌تر، متن کم‌رنگ‌تر از muted و
                # حاشیه محوتر؛ اسلایدر قفل هم به همان تیرگی فیلد
                # لینک قفل‌شده می‌شود.
                "disabled_bg": "#171b21", "disabled_text": "#6b7684",
                "disabled_border": "#232a34",
                "handle": "#ffffff", "handle_border": "#2f81f7",
                "warn_bg": "#3a2f14", "warn_text": "#f5c86b",
                "warn_border": "#6b5518"}
    return {"bg": "#f3f6f9", "card": "#ffffff", "border": "#d7e0ea",
            "text": "#17202a", "muted": "#5b6b7c",
            "input": "#ffffff", "accent": "#1769d2",
            "accent_hover": "#2b7de0", "build": "#0f9b8e",
            "go": "#15803d", "go_hover": "#16a34a",
            "danger": "#dc2626", "track": "#e2e8f0",
            "disabled_bg": "#e8edf2", "disabled_text": "#93a1b0",
            "disabled_border": "#ccd6e0",
            "handle": "#ffffff", "handle_border": "#1769d2",
            "warn_bg": "#fdf3d7", "warn_text": "#7a5b00",
            "warn_border": "#e3c878"}


def gui_stylesheet(dark=True):
    """ظاهر مدرن پنجره (QSS) برای تم تیره و روشن.

    کارت‌های جدا، نشانگر مراحل ویزارد، دکمهٔ شروع با رنگ تأکیدی و
    دو نوار پیشرفت با رنگ جدا. رنگ‌ها بر اساس روشنایی تم سیستم
    انتخاب می‌شوند تا روی تم تیره و روشن هر دو خوانا بمانند."""
    c = gui_palette(dark)
    return """
    QWidget { background: %(bg)s; color: %(text)s;
              font-size: 14px; }
    QFrame#card { background: %(card)s; border: 1px solid %(border)s;
                  border-radius: 14px; }
    /* کارت ویزارد وسط پنجره، روی پس‌زمینهٔ بلورشده و کم‌نور. */
    QWidget#wizardOverlay { background: rgba(8, 10, 14, 96); }
    QFrame#wizardCard { background: %(card)s;
                        border: 1px solid %(border)s;
                        border-radius: 18px; }
    /* کادر تیرهٔ داخل کارت: از محتوا فاصله دارد و گوشه‌هایش
       گرد است؛ پشتش (QStackedWidget) شفاف می‌ماند تا گوشه‌های
       گرد روی مربع دیده نشوند. */
    QStackedWidget { background: transparent; }
    QWidget#wizardPage { background: %(bg)s;
                         border: 1px solid %(border)s;
                         border-radius: 14px; }
    QLabel { background: transparent; padding-top: 3px;
             padding-bottom: 3px; }
    QLabel#titleLabel { font-size: 22px; font-weight: 700;
                        padding-top: 8px; padding-bottom: 8px; }
    QLabel#subtitleLabel { color: %(muted)s; font-size: 13px; }
    QLabel#sectionTitle { font-size: 15px; font-weight: 700; }
    QLabel#fieldLabel { color: %(muted)s; font-weight: 600; }
    QLabel#infoLabel { color: %(muted)s; }
    QLabel#statusLabel { font-weight: 600; }
    QLabel#hintLabel { color: %(muted)s; font-size: 13px; }
    QLabel#hintLabel[warn="true"] { color: %(warn_text)s; }
    QLabel#summaryLabel { font-size: 14px; }
    /* ردیف‌های خلاصهٔ دانلود: برچسب فارسی سمت راست، مقدار
       چسبیده به چپ کادر؛ هر ردیف پس‌زمینهٔ نرم و گوشهٔ گرد. */
    QFrame#summaryRow {
        background: rgba(127, 150, 180, 0.10);
        border: 1px solid %(border)s; border-radius: 10px; }
    QLabel#summaryRowLabel { color: %(muted)s; font-size: 13px;
                             font-weight: 600; }
    QLabel#summaryValue { font-size: 14px; font-weight: 600; }
    QLabel#warningBanner {
        background: %(warn_bg)s; color: %(warn_text)s;
        border: 1px solid %(warn_border)s; border-radius: 10px;
        padding: 12px 12px; }
    /* نشانگر مراحل ویزارد: قرص‌های قابل کلیک؛ مرحلهٔ فعلی تأکیدی،
       مرحله‌های تمام‌شده روشن‌تر و مرحله‌های جلو کم‌رنگ‌اند. */
    QPushButton#stepPill {
        background: transparent; color: %(muted)s; border: none;
        border-radius: 16px; padding: 10px 14px; font-weight: 600; }
    QPushButton#stepPill[state="current"] {
        background: %(accent)s; color: white; border: none; }
    QPushButton#stepPill[state="done"] {
        background: %(track)s; color: %(text)s; border: none; }
    QPushButton#stepPill:disabled {
        background: transparent; color: %(disabled_text)s;
        border: none; }
    QPushButton#stepPill[state="current"]:disabled {
        background: %(disabled_border)s; color: %(disabled_text)s;
        border: none; }
    QLineEdit, QSpinBox {
        background: %(input)s; color: %(text)s;
        border: 1px solid %(border)s; border-radius: 9px;
        padding: 12px 11px; selection-background-color: %(accent)s; }
    QLineEdit:focus, QSpinBox:focus { border-color: %(accent)s; }
    QLineEdit:disabled, QSpinBox:disabled {
        background: %(disabled_bg)s; color: %(disabled_text)s;
        border: 1px dashed %(disabled_border)s; }
    /* اسلایدر مدرن و بدون کادر دورش: شیار گرد، بخش پرشده با رنگ
       تأکیدی و دستهٔ گرد سفید با حاشیهٔ تأکیدی. جهت اسلایدر
       راست‌به‌چپ است: کمینه (۱) سمت راست و بیشینه (۱۰) سمت چپ.
       Qt در این جهت، sub-page را فیزیکی سمت چپ دسته و add-page
       را سمت راست دسته می‌کشد؛ پس رنگ تأکیدی روی add-page است
       تا روی ۱۰ (دسته چپ) اسلایدر پر و روی ۱ (دسته راست)
       خالی دیده شود. */
    QSlider { background: transparent; border: none;
              min-height: 28px; }
    QSlider::groove:horizontal {
        background: %(track)s; height: 10px; border: none;
        border-radius: 5px; }
    QSlider::sub-page:horizontal {
        background: %(track)s; border: none; border-radius: 5px; }
    QSlider::add-page:horizontal {
        background: %(accent)s; border: none; border-radius: 5px; }
    QSlider::handle:horizontal {
        background: %(handle)s; width: 22px; height: 22px;
        margin: -6px 0; border-radius: 11px;
        border: 3px solid %(handle_border)s; }
    QSlider::handle:horizontal:hover {
        background: %(accent_hover)s;
        border-color: %(accent_hover)s; }
    QSlider::handle:horizontal:pressed {
        background: %(accent)s; border-color: %(accent)s; }
    /* اسلایدر قفل‌شده به همان تیرگی فیلد لینک قفل‌شده می‌شود تا
       معلوم باشد دست نمی‌خورد. (ترتیب سلکتور Qt: اول زیرکنترل،
       بعد حالت — QSlider::sub-page:disabled.) */
    QSlider::groove:horizontal:disabled {
        background: %(disabled_bg)s; }
    QSlider::sub-page:horizontal:disabled {
        background: %(disabled_bg)s; }
    QSlider::add-page:horizontal:disabled {
        background: %(disabled_bg)s; }
    QSlider::handle:horizontal:disabled {
        background: %(disabled_bg)s;
        border: 3px solid %(disabled_border)s; }
    QLabel#segmentsValue { font-size: 18px; font-weight: 800;
                           min-width: 36px; }
    QPushButton {
        background: %(card)s; color: %(text)s;
        border: 1px solid %(border)s; border-radius: 10px;
        padding: 12px 16px; font-weight: 600; }
    QPushButton:hover { border-color: %(accent)s; }
    QPushButton:disabled {
        background: %(disabled_bg)s; color: %(disabled_text)s;
        border: 1px dashed %(disabled_border)s; }
    QPushButton#startButton {
        background: %(accent)s; color: white; border: none;
        padding: 14px 22px; }
    QPushButton#startButton:hover { background: %(accent_hover)s; }
    QPushButton#startButton:disabled {
        background: %(disabled_bg)s; color: %(disabled_text)s;
        border: 1px dashed %(disabled_border)s; }
    /* شروع دانلود: همان جای «بعدی» در ردیف ناوبری، ولی سبز تا
       معلوم باشد عمل نهایی است و با بعدی اشتباه گرفته نشود. */
    QPushButton#downloadButton {
        background: %(go)s; color: white; border: none;
        padding: 14px 22px; }
    QPushButton#downloadButton:hover { background: %(go_hover)s; }
    QPushButton#downloadButton:disabled {
        background: %(disabled_bg)s; color: %(disabled_text)s;
        border: 1px dashed %(disabled_border)s; }
    /* توقف هنگام اجرا فعال است و باید فعال دیده شود. */
    QPushButton#stopButton {
        color: %(danger)s; border: 1px solid %(danger)s;
        padding: 14px 22px; }
    QPushButton#stopButton:hover { border-color: %(danger)s; }
    QPushButton#stopButton:disabled {
        background: %(disabled_bg)s; color: %(disabled_text)s;
        border: 1px dashed %(disabled_border)s; }
    QProgressBar {
        background: %(track)s; border: none; border-radius: 8px;
        height: 22px; text-align: center; color: %(text)s;
        font-weight: 700; }
    QProgressBar::chunk { border-radius: 8px; }
    QProgressBar#downloadBar::chunk { background: %(accent)s; }
    QProgressBar#buildBar::chunk { background: %(build)s; }
    QPlainTextEdit#logView {
        background: %(input)s; color: %(muted)s;
        border: 1px solid %(border)s; border-radius: 10px;
        padding: 10px; font-family: monospace; font-size: 12px; }
    """ % c


def smooth_percent_step(current, target, max_step=1):
    """یک قدم حرکت نرم نوار پیشرفت به سوی هدف.

    نوار هرگز عقب نمی‌رود و در هر قدم حداکثر max_step درصد
    جلو می‌رود؛ پس اگر رویداد پیشرفت ناگهان درصد بزرگی آورد
    (مثلاً بعد از برقراری اتصال سگمنت‌ها)، نوار قدم‌به‌قدم به
    آن می‌رسد، نه با پرش. تابع خالص."""
    try:
        _cur = int(current or 0)
    except (TypeError, ValueError):
        _cur = 0
    try:
        _tgt = int(target or 0)
    except (TypeError, ValueError):
        _tgt = 0
    _cur = max(0, min(100, _cur))
    _tgt = max(0, min(100, _tgt))
    if _tgt <= _cur:
        return _cur
    return min(_tgt, _cur + max(1, int(max_step or 1)))


def merge_progress_stats(state, data):
    """حجم دانلودشده و زمان گذشته در فاز ساخت صفر نمی‌شوند.

    state دیکشنری ماندگار {"binary_bytes":…, "elapsed_seconds":…}
    است؛ از هر رویداد پیشرفت، بیشینهٔ حجم و زمان نگه داشته می‌شود
    تا رویداد فاز ساخت (یا پایان دانلود) با مقدار صفر، نمایش را
    پاک نکند. زمان گذشته از شروع اجرا ادامه پیدا می‌کند، چون
    recorder آن را از مبدأ اجرا می‌فرستد و این‌جا هم هرگز عقب
    نمی‌رود. برمی‌گرداند (binary_bytes, elapsed_seconds)."""
    if state is None:
        state = {}
    try:
        _bytes = int((data or {}).get("binary_bytes") or 0)
    except (TypeError, ValueError):
        _bytes = 0
    try:
        _elapsed = float((data or {}).get("elapsed_seconds") or 0.0)
    except (TypeError, ValueError):
        _elapsed = 0.0
    state["binary_bytes"] = max(int(state.get("binary_bytes") or 0),
                                _bytes)
    state["elapsed_seconds"] = max(
        float(state.get("elapsed_seconds") or 0.0), _elapsed)
    return state["binary_bytes"], state["elapsed_seconds"]


def format_progress_line(data):
    """خط پیشرفت ترمینال: فاز + درصد، بدون دقیقهٔ دانلودشده و
    بدون برآورد زمان باقی‌مانده (هر دو گمراه‌کننده بودند).
    در فاز ساخت هم حجم دانلودشده و زمان گذشته می‌آیند و
    صفر نمی‌شوند."""
    if not isinstance(data, dict):
        return None
    if data.get("phase") == "build":
        try:
            _pct = float(data.get("build_percent") or 0.0)
        except (TypeError, ValueError):
            _pct = 0.0
        _parts = ["ساختن فایل: %.0f%%"
                  % max(0.0, min(100.0, _pct))]
        try:
            _mb = float(data.get("binary_bytes") or 0) / (1024 * 1024)
            if _mb > 0:
                _parts.append("حجم: %.1f مگابایت" % _mb)
        except (TypeError, ValueError):
            pass
        try:
            _elapsed = float(data.get("elapsed_seconds") or 0.0)
            if _elapsed > 0:
                _parts.append("زمان گذشته: %s"
                              % fmt_duration(_elapsed))
        except (TypeError, ValueError):
            pass
        return " | ".join(_parts)
    try:
        _frac = float(data.get("download_fraction") or 0.0)
    except (TypeError, ValueError):
        _frac = 0.0
    _parts = ["دانلود: %.0f%%" % (max(0.0, min(1.0, _frac)) * 100.0)]
    _segs = data.get("segments")
    if isinstance(_segs, list) and _segs:
        _done = data.get("segments_done")
        if _done is None:
            _done = sum(1 for _x in _segs if _x.get("done"))
        _parts.append("سگمنت‌ها: %s/%s تمام" % (_done, len(_segs)))
    try:
        _mb = float(data.get("binary_bytes") or 0) / (1024 * 1024)
        _parts.append("حجم: %.1f مگابایت" % _mb)
    except (TypeError, ValueError):
        pass
    try:
        _elapsed = float(data.get("elapsed_seconds") or 0.0)
        _parts.append("زمان گذشته: %s" % fmt_duration(_elapsed))
    except (TypeError, ValueError):
        pass
    return " | ".join(_parts)


def slide_tool_warnings(which=None):
    """بررسی پیش از شروع ابزارهای رندر اسلاید.

    بدون pdftoppm (poppler) اسلایدهای PDF داخل ویدیو نمی‌آیند و
    بدون soffice (LibreOffice) اسلایدهای PPTX رندر نمی‌شوند؛ این را
    باید قبل از دانلود گفت، نه بعد از تمام شدنش. دانلود متوقف
    نمی‌شود (کلاسِ فقط شیر اسکرین به این‌ها نیاز ندارد).
    """
    _which = which or tool_path
    warnings = []
    try:
        import fitz  # noqa: F401
        _has_mupdf = True
    except Exception:
        _has_mupdf = False
    if _which("pdftoppm") is None and not _has_mupdf:
        warnings.append(
            "هشدار: pdftoppm (poppler) پیدا نشد — اسلایدهای PDF "
            "داخل ویدیو نمی‌آیند و جایشان سیاه می‌ماند. "
            "نصب روی Arch: sudo pacman -S poppler")
    if _which("soffice") is None and os.name != "nt":
        warnings.append(
            "هشدار: soffice (LibreOffice) پیدا نشد — اسلایدهای "
            "PPTX رندر نمی‌شوند (PDF و شیر اسکرین مشکلی ندارند). "
            "نصب روی Arch: sudo pacman -S libreoffice")
    return warnings


def prerequisite_warnings(which=None):
    """بررسی همهٔ پیش‌نیازها هنگام شروع برنامه (گرافیکی و ترمینالی).

    هر پیش‌نیازِ نبوده با اسم، اثری که نبودنش دارد و دستور نصبش
    گفته می‌شود تا کاربر قبل از دانلود بداند چه چیزی باید نصب شود:
    ffmpeg (ساختن MP4)، ffprobe (بررسی فایل نهایی)، pdftoppm از
    poppler (رندر صفحه‌های PDF) و soffice از LibreOffice (تبدیل
    PPTX). دانلود متوقف نمی‌شود؛ نبود هرکدام فقط همان بخش را
    خراب می‌کند. PyQt6 جدا بررسی می‌شود، چون بدون آن خود پنجره
    باز نمی‌شود و دستور نصبش در ترمینال چاپ می‌شود.
    """
    _which = which or tool_path
    warnings = []
    if _which("ffmpeg") is None:
        warnings.append(
            "هشدار: ffmpeg پیدا نشد — بدون آن MP4 ساخته نمی‌شود؛ "
            "اول ffmpeg را نصب کن (Arch: sudo pacman -S ffmpeg) "
            "و بعد دوباره اجرا کن. ادامه می‌دهم، ولی فایل MP4 "
            "ساخته نمی‌شود.")
    if _which("ffprobe") is None:
        warnings.append(
            "هشدار: ffprobe پیدا نشد — بدون آن فایل نهایی بررسی "
            "نمی‌شود؛ معمولاً با همان بستهٔ ffmpeg می‌آید "
            "(Arch: sudo pacman -S ffmpeg).")
    warnings.extend(slide_tool_warnings(_which))
    return warnings


# نگاشت مرحله recorder (انگلیسی) به فارسی برای نمایش در وضعیت.
STAGE_FA = {
    "connecting": "در حال اتصال به سرور",
    "discovery": "در حال گرفتن فهرست ضبط",
    "discovery_sent": "در حال گرفتن فهرست ضبط",
    "index_received": "فهرست رسید؛ در حال شروع پخش",
    "awaiting_stream_created": "در انتظار آماده شدن استریم",
    "media_playing": "در حال دانلود مدیا",
    "segments": "دانلود موازی سگمنت‌ها",
    "unpaused": "در حال پخش",
    "reconnecting": "اتصال دوباره",
    "idle": "آماده",
}


# پاک‌سازی فایل‌های موقت بعد از پایان ضبط (بعد از اینکه
# result_summary از روی probe.json خوانده شد): recorder با پرچم
# --keep-intermediates اجرا می‌شود تا probe.json برای خواندن خلاصه
# بماند؛ بعد از خواندن، همین تابع فایل‌های موقت را پاک می‌کند و فقط
# فایل نهایی MP4 می‌ماند (اگر MP4ای نباشد، فایل‌های خام می‌مانند).
# تابع cleanup_intermediates از ac-recorder.py خوانده می‌شود تا
# الگوها در یک جا بمانند؛ اگر لود ماژول نشد، همان الگوها به‌صورت
# محلی اجرا می‌شوند (best-effort، هرگز خطا نمی‌دهد).
_RECORDER_MODULE = None


def _load_recorder_module():
    global _RECORDER_MODULE
    if _RECORDER_MODULE is not None:
        return _RECORDER_MODULE
    try:
        import importlib.util
        _spec = importlib.util.spec_from_file_location(
            "ac_recorder_for_cleanup", RECORDER_PATH)
        _mod = importlib.util.module_from_spec(_spec)
        _spec.loader.exec_module(_mod)
        _RECORDER_MODULE = _mod
        return _mod
    except Exception:
        return None


def cleanup_after_run(stem, final_mp4_paths=None, keep=False):
    """پاک‌سازی بعد از پایان ضبط؛ برمی‌گرداند dict تابع
    cleanup_intermediates (یا None اگر چیزی برای پاک کردن نبود)."""
    if keep:
        return None
    _mod = _load_recorder_module()
    if _mod is not None and hasattr(_mod, "cleanup_intermediates"):
        try:
            return _mod.cleanup_intermediates(
                stem, final_mp4_paths=final_mp4_paths, keep=False)
        except Exception:
            pass
    # fallback محلی (همان الگوهای ac-recorder.py).
    import glob as _glob
    _keep = set()
    for _p in (final_mp4_paths or []):
        if _p:
            _keep.add(os.path.abspath(str(_p)))
    if not _keep:
        # فقط stem.mp4 به‌صورت خودکار فایل نهایی فرض
        # می‌شود (دلیلش در cleanup_intermediates در ac-recorder.py
        # است: media.mp4 روی دیسک بدون مسیر صریح، کهنه یا جزئی
        # است و نباید خام‌های این اجرا را پاک کند).
        _cand = stem + ".mp4"
        if os.path.exists(_cand) and os.path.getsize(_cand) > 0:
            _keep.add(os.path.abspath(_cand))
    _has_final = bool(_keep)
    _deleted = []
    _kept_diagnosis = []
    if _has_final:
        try:
            _slides_dir = stem + ".slides"
            os.makedirs(_slides_dir, exist_ok=True)
            for _suffix in (".probe.json", ".slides.json"):
                _src = stem + _suffix
                if os.path.isfile(_src):
                    _dst = os.path.join(
                        _slides_dir, os.path.basename(_src))
                    if os.path.abspath(_src) != os.path.abspath(_dst):
                        shutil.copyfile(_src, _dst)
                    _kept_diagnosis.append(_dst)
        except Exception:
            pass
    _base = os.path.dirname(os.path.abspath(stem)) or "."
    _prefix = os.path.basename(stem)
    for _pat in ("*.frames.bin", "*.flv", "*.text.jsonl",
                 "*.text-overflow-*.json", "*.frames.log",
                 "*.sent.jsonl", "*.filtergraph.txt", "*.probe.json",
                 "*.slides.json", "*.mp4"):
        for _path in _glob.glob(
                os.path.join(_base, _prefix + "*" + _pat[1:])):
            try:
                if os.path.abspath(_path) in _keep:
                    continue
                if not _has_final and (
                        _path.endswith((".frames.bin", ".flv",
                                        ".probe.json", ".slides.json",
                                        # text.jsonl هم
                                        # می‌ماند (خط زمانی اسلاید).
                                        ".text.jsonl"))):
                    continue
                os.remove(_path)
                _deleted.append(os.path.basename(_path))
            except Exception:
                continue
    if _has_final:
        _line = (f"فایل‌های موقت پاک شد: {len(_deleted)} فایل؛ "
                 f"فایل نهایی ماند: "
                 f"{os.path.basename(sorted(_keep)[0])}")
        if _kept_diagnosis:
            _line += (f"؛ گزارش‌های تشخیص در پوشه "
                      f"{os.path.basename(stem)}.slides ماندند "
                      f"(probe.json و slides.json).")
    else:
        _line = ("MP4 ساخته نشد — فایل‌های خام (.frames.bin و .flv و "
                 "probe.json و slides.json و text.jsonl) نگه داشته "
                 "شدند تا با --rebuild دوباره بازسازی شوند؛ "
                 f"{len(_deleted)} فایل موقت دیگر پاک شد.")
    return {"deleted": len(_deleted), "deleted_files": _deleted,
            "kept_final": (sorted(_keep)[0] if _keep else None),
            "kept_raw": not _has_final,
            "kept_diagnosis": _kept_diagnosis, "line": _line}


def fmt_duration(seconds):
    """ثانیه را به «X ساعت و Y دقیقه» / «X دقیقه و Y ثانیه» /
    «X ثانیه» تبدیل می‌کند."""
    try:
        seconds = max(0, int(round(float(seconds))))
    except Exception:
        return "—"
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h} ساعت و {m} دقیقه"
    if m:
        return f"{m} دقیقه و {s} ثانیه"
    return f"{s} ثانیه"


def validate_link(url):
    """لینک ضبط را بررسی می‌کند.
    برمی‌گرداند (ok, warnings): ok یعنی لینک قابل قبول است؛
    warnings لیستی از هشدارهای غیربحرانی است (مثلاً نبود ?session=).
    قانون: خالی یا بدون sbu.ac.ir رد می‌شود؛ بدون session فقط هشدار
    می‌دهد و قبول می‌شود (بعضی لینک‌ها session را در کوکی دارند)."""
    url = (url or "").strip()
    if not url:
        return False, ["لینک خالی است."]
    if "sbu.ac.ir" not in url:
        return False, ["لینک باید از دامنه دانشگاه (sbu.ac.ir) باشد؛ "
                       "لینک را دقیقاً از LMS کپی کن."]
    warnings = []
    if "session=" not in url:
        warnings.append("در لینک ?session= دیده نشد؛ اگر ضبط شروع "
                        "نشد، لینک تازه از LMS بگیر.")
    return True, warnings


def parse_recording_id(url):
    """شناسه ضبط را از مسیر لینک درمی‌آورد (مثلاً phodejzzmc7t)؛
    اگر نشد، None برمی‌گردد. فقط برای نمایش در تاییدیه است."""
    try:
        path = urllib.parse.urlsplit(url).path.strip("/")
        if path:
            return path.split("/")[0]
    except Exception:
        pass
    return None


def validate_new_link(new_link, current_link):
    """لینک تازهٔ پنجرهٔ بازیابی: باید معتبر و برای همان
    ضبط باشد؛ وگرنه (False, پیام فارسی) تا دوباره خواسته شود و دو
    کلاس قاطی نشوند."""
    _new = (new_link or "").strip()
    if not _new:
        return False, "لینک خالی است؛ لینک تازهٔ همین کلاس را بده."
    ok, warnings = validate_link(_new)
    if not ok:
        return False, "\n".join(warnings)
    _cur_id = parse_recording_id(current_link or "")
    _new_id = parse_recording_id(_new)
    if _cur_id and _new_id and _new_id != _cur_id:
        return False, ("این لینک برای ضبط دیگری است "
                       f"({_new_id} به‌جای {_cur_id}) و قبول نشد؛ "
                       "لینک تازهٔ همین کلاس را از LMS بگیر.")
    return True, ""


def fa_digits(text):
    """رقم‌های لاتین متن را فارسی می‌کند (برای نشانگر مراحل و
    سرعت دانلود)."""
    return "".join(_FA_DIGITS[int(_ch)] if _ch.isdigit() else _ch
                   for _ch in str(text))


def validate_wizard_link(url):
    """اعتبارسنجی مرحلهٔ اول ویزارد (لینک کلاس).

    برمی‌گرداند (ok, hint, warning): ok یعنی دکمهٔ «بعدی» فعال
    شود؛ hint راهنمای کوتاه فارسی زیر فیلد است (چرا هنوز نمی‌شود
    جلو رفت، یا تأیید درستی لینک)؛ warning هشدار غیرمسدودکننده
    است (مثلاً هاست دانشگاه نیست یا session در لینک دیده نمی‌شود)
    و جلوی ادامه را نمی‌گیرد. لینک درست یعنی https، هاست و
    شناسهٔ ضبط در مسیر."""
    _url = (url or "").strip()
    if not _url:
        return False, ("لینک ضبط کلاس را از سامانهٔ دانشگاه کپی "
                       "کن و این‌جا قرار بده."), ""
    try:
        _parts = urllib.parse.urlsplit(_url)
    except Exception:
        return False, "این متن شبیه لینک نیست؛ لینک کامل را قرار بده.", ""
    if _parts.scheme not in ("https", "http") or not _parts.hostname:
        return False, ("لینک باید با https شروع شود و نشانی سرور "
                       "داشته باشد."), ""
    if _parts.scheme != "https":
        return False, ("لینک باید https باشد؛ همان لینکی را بده که "
                       "در مرورگر باز می‌شود."), ""
    _rec_id = parse_recording_id(_url)
    if not _rec_id or len(_rec_id) < 4:
        return False, ("شناسهٔ ضبط در لینک دیده نمی‌شود؛ لینک کامل "
                       "ضبط را از سامانه کپی کن."), ""
    _warnings = []
    _host = _parts.hostname.lower()
    if not (_host == "sbu.ac.ir" or _host.endswith(".sbu.ac.ir")):
        _warnings.append(
            "هاست لینک دانشگاه نیست؛ اگر مطمئنی درست است، ادامه بده.")
    if "session=" not in _url:
        _warnings.append(
            "در لینک session دیده نمی‌شود؛ اگر دانلود شروع نشد، "
            "لینک تازه بگیر.")
    return True, "لینک درست است؛ «بعدی» را بزن.", " ".join(_warnings)


def validate_save_path(raw, isdir=None, access=None):
    """اعتبارسنجی مرحلهٔ دوم ویزارد (مسیر ذخیره).

    برمی‌گرداند (ok, hint, final_path): final_path مسیر کامل فایل
    نهایی است و اگر پسوند نداشت، «.mp4» به آن اضافه می‌شود؛ اگر
    ورودی یک پوشهٔ موجود باشد، فایل lecture1.mp4 داخل همان پوشه
    می‌نشیند. پوشهٔ والد باید وجود داشته باشد و قابل نوشتن باشد.
    isdir/access فقط برای تست تزریق می‌شوند."""
    _isdir = isdir or os.path.isdir
    _access = access or os.access
    _s = (raw or "").strip()
    if len(_s) >= 2 and _s[0] == _s[-1] and _s[0] in ("'", '"'):
        _s = _s[1:-1].strip()
    _s = os.path.expanduser(_s)
    if not _s:
        return False, "مسیر ذخیره را بنویس یا با دکمه انتخاب کن.", ""
    if _s.endswith("/") or _isdir(_s):
        _final = os.path.join(_s.rstrip("/") or "/",
                              DEFAULT_STEM + ".mp4")
    elif _s.lower().endswith(".mp4"):
        _final = _s
    else:
        _final = _s + ".mp4"
    _name = os.path.basename(_final)
    if not _name or _name.lower() == ".mp4":
        return False, "نام فایل خالی است؛ یک نام برای فایل بنویس.", ""
    _parent = os.path.dirname(os.path.abspath(_final))
    if not _isdir(_parent):
        return False, ("پوشهٔ «%s» وجود ندارد؛ یک پوشهٔ موجود "
                       "انتخاب کن." % _parent), _final
    if not _access(_parent, os.W_OK):
        return False, ("در پوشهٔ «%s» نمی‌شود نوشت؛ جای دیگری "
                       "انتخاب کن." % _parent), _final
    return True, "فایل این‌جا ذخیره می‌شود: %s" % _final, _final


def wizard_step_valid(step, link="", save_path="", segments=10):
    """درستی یک مرحلهٔ ویزارد (۰ تا ۳) برای فعال‌کردن «بعدی» و
    اجازهٔ پرش به مراحل جلو. مرحلهٔ بخش‌های موازی همیشه درست است
    (پیش‌فرض دارد) و مرحلهٔ بررسی هم مقدار تازه‌ای نمی‌خواهد."""
    if step == 0:
        return validate_wizard_link(link)[0]
    if step == 1:
        return validate_save_path(save_path)[0]
    if step == 2:
        try:
            return 1 <= int(segments) <= 10
        except (TypeError, ValueError):
            return False
    return True


def wizard_can_go(current, target, valid_steps, running=False):
    """قانون جابه‌جایی در ویزارد: برگشت به مراحل قبلی همیشه آزاد
    است؛ جلو رفتن فقط وقتی همهٔ مراحل قبل از مقصد درست پر شده
    باشند (از روی مرحلهٔ ناقص نمی‌شود پرید). هنگام دانلود هیچ
    جابه‌جایی‌ای نیست و روی مرحلهٔ آخر می‌مانیم."""
    if running:
        return target == current
    if target == current:
        return True
    if target < current:
        return 0 <= target
    if target > 3:
        return False
    return all(bool(valid_steps[_i]) for _i in range(target))


def wizard_summary_rows(link, save_path, segments):
    """ردیف‌های خلاصه: برچسب فارسی سمت راست کادر و مقدار چسبیده
    به چپ کادر. مقدارهای انگلیسی (هاست و شناسهٔ ضبط، مسیر ذخیره)
    چپ‌به‌راست‌اند تا طبیعی خوانده شوند؛ توکن session هرگز در
    خلاصه نمی‌آید تا در عکس صفحه هم لو نرود."""
    _host = ""
    try:
        _host = urllib.parse.urlsplit(link or "").hostname or ""
    except Exception:
        _host = ""
    _rec_id = parse_recording_id(link or "") or "—"
    _ok, _hint, _final = validate_save_path(save_path)
    _class_value = ("%s/%s" % (_host, _rec_id)) if _host else _rec_id
    return [
        {"label": "کلاس", "value": _class_value, "ltr": True},
        {"label": "ذخیره در",
         "value": _final or save_path or "—", "ltr": True},
        {"label": "بخش‌های موازی",
         "value": "%s%s" % (
             fa_digits(segments),
             " (تک‌اتصالی)" if int(segments) == 1 else ""),
         "ltr": False},
    ]


def wizard_summary_lines(link, save_path, segments):
    """همان خلاصه به شکل خط‌های متنی (برای جاهای غیرگرافیکی)."""
    return ["%s: %s" % (_row["label"], _row["value"])
            for _row in wizard_summary_rows(link, save_path, segments)]


class DownloadSpeedTracker:
    """سرعت دانلود لحظه‌ای از نمونه‌های (زمان، حجم کل دانلودشده).

    نرخ روی پنجرهٔ لغزان چند ثانیه‌ای حساب می‌شود تا عدد نپرد؛
    نمونهٔ کهنه‌تر از پنجره دور ریخته می‌شود ولی یک نمونهٔ مرزی
    برای حساب نرخ نگه داشته می‌شود. اگر حجم کم شد (شروع اجرای
    تازه)، نمونه‌ها از اول چیده می‌شوند."""

    def __init__(self, window_seconds=5.0):
        self.window_seconds = float(window_seconds)
        self._samples = []

    def reset(self):
        self._samples = []

    def add(self, when, total_bytes):
        """نمونهٔ تازه می‌گیرد و سرعت فعلی (بایت بر ثانیه) را
        برمی‌گرداند؛ تا وقتی دو نمونه با فاصلهٔ زمانی نباشد، ۰."""
        try:
            _t = float(when)
            _b = float(total_bytes)
        except (TypeError, ValueError):
            return 0.0
        if self._samples and _b < self._samples[-1][1]:
            self._samples = []
        if self._samples and _t <= self._samples[-1][0]:
            self._samples[-1] = (_t, max(_b, self._samples[-1][1]))
        else:
            self._samples.append((_t, _b))
        _cut = _t - self.window_seconds
        while len(self._samples) > 2 \
                and self._samples[1][0] <= _cut:
            self._samples.pop(0)
        if len(self._samples) < 2:
            return 0.0
        _t0, _b0 = self._samples[0]
        _dt = _t - _t0
        if _dt <= 0:
            return 0.0
        return max(0.0, (_b - _b0) / _dt)


def format_speed_fa(bytes_per_second):
    """سرعت را خوانا و فارسی می‌کند: کیلوبایت/مگابایت بر ثانیه با
    رقم فارسی. سرعت صفر یا نامعلوم «—» است."""
    try:
        _bps = float(bytes_per_second or 0.0)
    except (TypeError, ValueError):
        return "—"
    if _bps <= 0:
        return "—"
    if _bps >= 1024 * 1024:
        return fa_digits("%.1f" % (_bps / (1024 * 1024))) \
            + " مگابایت بر ثانیه"
    if _bps >= 1024:
        return fa_digits("%.0f" % (_bps / 1024)) \
            + " کیلوبایت بر ثانیه"
    return fa_digits("%.0f" % _bps) + " بایت بر ثانیه"


def need_link_dialog_text(payload):
    """متن پنجرهٔ لینک تازه از رویداد recorder (فارسی،
    بدون توکن): توضیح مشکل + بازهٔ گمشده اگر هست."""
    _pl = payload or {}
    _txt = str(_pl.get("message_fa") or
               "دانلود به مشکل خورد و لینک تازه ممکن است حلش کند.")
    _ranges = _pl.get("missing_ranges") or []
    if _ranges and "دقیقه" not in _txt:
        try:
            _txt += ("\nبازهٔ گمشده: دقیقهٔ %.1f تا %.1f کلاس."
                     % (float(_ranges[0][0]) / 60.0,
                        float(_ranges[-1][1]) / 60.0))
        except Exception:
            pass
    _txt += ("\nدانلودشده‌ها سر جایشان می‌مانند و فقط تکهٔ "
             "گمشده دوباره گرفته می‌شود.")
    return _txt


def final_card_text(summary, stopped_by_user=False):
    """متن سادهٔ کارت پایان کار داخل پنجرهٔ اصلی: فقط
    ساخته‌شدن فایل و مسیرش، یا ساخته‌نشدن و یک دلیل یک‌خطی.
    همهٔ جزئیات (کامل‌بودن، بازه‌های گمشده، رمزگدار، حجم و…)
    در لاگ می‌آید، نه این‌جا، تا کارت برای همه روشن باشد.
    پنجرهٔ جداگانه‌ای باز نمی‌شود."""
    _summ = summary or {}
    _mp4 = _summ.get("mp4_path")
    if _mp4:
        return ("فایل نهایی ساخته شد",
                "فایل نهایی ساخته شد:\n" + str(_mp4))
    if stopped_by_user:
        _reason = "دانلود متوقف شد؛ توضیح در لاگ است."
    else:
        _reason = "توضیح در لاگ است."
    return ("فایل نهایی ساخته نشد",
            "فایل نهایی ساخته نشد.\n" + _reason)


def finish_notification_text(summary, stopped_by_user=False):
    """متن کوتاه اعلان دسکتاپ پایان کل کار: فقط ساخته‌شدن فایل
    (با نامش) یا ساخته‌نشدن؛ توضیح در لاگ است."""
    _summ = summary or {}
    _mp4 = _summ.get("mp4_path")
    _name = os.path.basename(_mp4) if _mp4 else ""
    if _mp4:
        return (APP_NAME, f"فایل نهایی ساخته شد: {_name}")
    if stopped_by_user:
        return (APP_NAME,
                "دانلود متوقف شد؛ فایل نهایی ساخته نشد.")
    return (APP_NAME, "فایل نهایی ساخته نشد؛ لاگ را ببین.")


def send_desktop_notification(title, body, tray=None, which=None,
                              runner=None, icon_path=None):
    """اعلان دسکتاپ پایان کار؛ هرگز خطا نمی‌دهد و منتظر
    نمی‌ماند. اول tray (ویندوز و لینوکس)، بعد notify-send اگر
    باشد. برمی‌گرداند روش استفاده‌شده ("tray"/"notify-send") یا
    None اگر هیچ‌کدام در دسترس نبود."""
    if tray is not None:
        try:
            tray.showMessage(str(title), str(body))
            return "tray"
        except Exception:
            pass
    _which = which or tool_path
    try:
        _cmd = _which("notify-send")
    except Exception:
        _cmd = None
    if _cmd:
        _run = runner or subprocess.run
        try:
            _argv = [_cmd]
            if icon_path and os.path.isfile(icon_path):
                _argv += ["-i", str(icon_path)]
            _argv += [str(title), str(body)]
            _run(_argv, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=5, **_no_window_kwargs(_run))
            return "notify-send"
        except Exception:
            return None
    return None


def resolve_output_stem(raw, cwd=None):
    """متن مسیر ذخیره که کاربر داده را به stem خروجی تبدیل می‌کند:
    - ورودی خالی: "lecture1" در پوشه جاری.
    - اگر ورودی یک پوشه موجود باشد یا به "/" ختم شود: <پوشه>/lecture1.
    - در غیر این صورت: خود ورودی، به‌عنوان stem (پوشه‌های والد
      ساخته می‌شوند). کوتیشن و فاصله‌های دو سر حذف می‌شوند و "~"
      باز می‌شود. پسوند ".mp4" هرگز به stem اضافه نمی‌شود (recorder
      خودش پسوندها را می‌گذارد)."""
    cwd = cwd or os.getcwd()
    s = (raw or "").strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in ("'", '"'):
        s = s[1:-1].strip()
    s = os.path.expanduser(s)
    if not s:
        return os.path.join(cwd, DEFAULT_STEM)
    if s.endswith("/"):
        directory = s.rstrip("/") or "/"
        return os.path.join(directory, DEFAULT_STEM)
    if os.path.isdir(s):
        return os.path.join(s, DEFAULT_STEM)
    return s


def path_to_stem(path):
    """مسیر انتخاب‌شده در دیالوگ ذخیره (مثلاً .../riazi1.mp4) را به
    stem recorder تبدیل می‌کند: پسوند ".mp4" آخر (اگر بود) حذف
    می‌شود، چون recorder خودش پسوندها را می‌گذارد."""
    s = (path or "").strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in ("'", '"'):
        s = s[1:-1].strip()
    s = os.path.expanduser(s)
    if s.lower().endswith(".mp4"):
        s = s[:-4]
    return s


def ensure_parent_dir(stem):
    """پوشه والد stem را می‌سازد (اگر لازم بود)."""
    parent = os.path.dirname(os.path.abspath(stem))
    if parent:
        os.makedirs(parent, exist_ok=True)


def mp4_info(path):
    """برای یک فایل MP4 برمی‌گرداند (size_mb, duration_seconds):
    duration با ffprobe خوانده می‌شود و اگر ffprobe نبود، None است."""
    size_mb = None
    try:
        size_mb = os.path.getsize(path) / (1024 * 1024)
    except Exception:
        pass
    duration = None
    ffprobe = tool_path("ffprobe")
    if ffprobe:
        try:
            out = subprocess.run(
                [ffprobe, "-v", "error", "-show_entries",
                 "format=duration", "-of", "json", path],
                capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30, **_no_window_kwargs())
            duration = float(json.loads(out.stdout)
                             ["format"]["duration"])
        except Exception:
            duration = None
    return size_mb, duration


def result_summary(stem, stopped_by_user=False):
    """خلاصه نتیجه ضبط از روی <stem>.probe.json + فایل‌های
    موجود؛ برای CLI و GUI مشترک. برمی‌گرداند dict با:
      status: "muxed" (اسلاید+صدا کامل) / "muxed_no_slides"
        (ویدیو سراسر سیاه؛ اسلاید فقط PDF داده است) /
        "muxed_undecodable" (ویدیوی اسلاید قابل تبدیل نبود؛ ویدیو
        سیاه + صدا) / "muxed_no_frames" (اسکرین‌شیر هیچ فریمی
        نداد) / "audio_only" (فقط صدا) / "video_only" /
        "partial" (MP4 جزئی دیگر) / "no_mp4" (هیچ MP4ای نیست) /
        "unknown" (گزارش پیدا نشد ولی فایل هست)
      mp4_path / mp4_kind / partial / duration_seconds /
      end_reason / reconnect_attempts / reconnects_exhausted /
      mux_mode / ffmpeg_mode / timeline_error /
      lines: [خط‌های فارسی برای نمایش] /
      partial_files: [مسیر فایل‌های جزئی] / probe_path.
    وقتی فایل نهایی با ترکیب ساده ساخته شده باشد
    (mux_mode == "simple"، یعنی تایم‌لاین پیوسته نشد)، یک خط
    فارسی در lines می‌گوید و علت تایم‌لاین (timeline_error) هم
    در خروجی هست تا از روی گزارش کاربر قابل عیب‌یابی باشد.
    اگر probe.json نباشد، فقط بر اساس وجود فایل MP4 تصمیم می‌گیرد.
    هرگز traceback نشان نمی‌دهد."""
    probe_path = stem + ".probe.json"
    mp4_path = stem + ".mp4"
    media_mp4_path = stem + ".media.mp4"
    frames_path = stem + ".frames.bin"
    flv_path = stem + ".flv"
    partial_files = [p for p in (frames_path, flv_path, probe_path)
                     if os.path.exists(p)]
    # در حالت سگمنت، فایل ادغام‌شده هم جزئی است.
    _merged_path = stem + ".merged.frames.bin"
    if os.path.exists(_merged_path):
        partial_files.append(_merged_path)
    out = {"status": "unknown", "mp4_path": None, "mp4_kind": None,
           "partial": False, "duration_seconds": None,
           "end_reason": None, "reconnect_attempts": 0,
           "reconnects_exhausted": False,
           "mux_mode": None, "ffmpeg_mode": None,
           "timeline_error": None,
           "final_video_codec": None, "final_audio_codec": None,
           "final_video_width": None, "final_video_height": None,
           "final_video_profile": None, "final_video_level": None,
           "final_video_pix_fmt": None, "final_video_fps": None,
           "final_audio_rate": None, "final_audio_channels": None,
           "final_repaired": False, "vlc_warning": None,
           "segments_n": None, "segment_mode": False,
           "segment_speed_factor": None, "segment_covered": None,
           "segment_dupes_removed": None, "segment_gaps": None,
           "completeness": None, "missing_seconds": None,
           "missing_ranges": [], "complete": None,
           "encoder_used": None,
           "lines": [], "partial_files": partial_files,
           "probe_path": probe_path}
    report = {}
    try:
        with open(probe_path, encoding="utf-8") as f:
            report = json.load(f)
    except Exception:
        report = {}
    cap = report.get("capture") or {}
    out["end_reason"] = cap.get("end_reason")
    # توقف دستی و مقدار دانلودشده از روی گزارش: پیام نتیجه
    # باید صادقانه باشد («خودت متوقفش کردی») و حدس «لینک منقضی
    # شده» فقط وقتی زده شود که واقعاً هیچ دانلودی نشده و اتصال
    # برقرار نشده است (اجرای piwwwm3lmxbq: 60.2 دقیقه دانلود شده
    # بود ولی پیام می‌گفت لینک منقضی شده یا سرور وصل نشد).
    _stopped = bool(stopped_by_user
                    or cap.get("interrupted")
                    or cap.get("end_reason") == "interrupted")
    out["stopped_by_user"] = _stopped
    _seg_rep0 = cap.get("segment_report") or {}
    _downloaded_frames = int(cap.get("binary_frames") or 0) + int(
        _seg_rep0.get("total_binary_frames") or 0) \
        if isinstance(_seg_rep0, dict) else int(
            cap.get("binary_frames") or 0)
    out["downloaded_frames"] = _downloaded_frames
    _rebuild_cmd = (f"python3 {RECORDER_PATH} --rebuild {stem}")
    # حالت دانلود موازی سگمنت‌ها و سرعت تجمیعی اندازه‌گیری‌شده
    # (از probe.json بخش capture.segment_report).
    out["segments_n"] = cap.get("segments_n")
    out["segment_mode"] = bool(cap.get("segment_mode"))
    _seg_rep = cap.get("segment_report") or {}
    if isinstance(_seg_rep, dict):
        out["segment_speed_factor"] = _seg_rep.get(
            "aggregate_speed_factor")
        out["segment_covered"] = _seg_rep.get(
            "aggregate_covered_seconds")
        _merge = _seg_rep.get("merge") or {}
        if isinstance(_merge, dict):
            out["segment_dupes_removed"] = _merge.get("dupes_removed")
            out["segment_gaps"] = _merge.get("gaps_over_200ms")
        _comp0 = _seg_rep.get("completeness")
        if isinstance(_comp0, dict):
            out["completeness"] = _comp0
    recs = []
    for _r in (report.get("reconstruction"),
               report.get("reconstruction_media")):
        if isinstance(_r, dict):
            recs.append(_r)
    rec = next((r for r in recs if r.get("ok")), None)
    # اتصال دوباره‌ها: چند بار تلاش شد و آیا با connection_closed
    # تمام شد؟
    _recs = cap.get("reconnects") or []
    out["reconnect_attempts"] = len(_recs)
    out["reconnects_exhausted"] = bool(
        cap.get("end_reason") == "connection_closed" and _recs)
    if rec is not None:
        out["mp4_path"] = rec.get("mp4_path") or mp4_path
        out["mp4_kind"] = rec.get("mp4_kind")
        out["partial"] = bool(rec.get("partial"))
        out["duration_seconds"] = rec.get("duration_seconds")
        out["mux_mode"] = rec.get("mux_mode")
        out["ffmpeg_mode"] = rec.get("ffmpeg_mode")
        out["timeline_error"] = rec.get("timeline_error")
        out["final_video_codec"] = rec.get("final_video_codec")
        out["final_audio_codec"] = rec.get("final_audio_codec")
        out["final_video_width"] = rec.get("final_video_width")
        out["final_video_height"] = rec.get("final_video_height")
        out["final_video_profile"] = rec.get("final_video_profile")
        out["final_video_level"] = rec.get("final_video_level")
        out["final_video_pix_fmt"] = rec.get("final_video_pix_fmt")
        out["final_video_fps"] = rec.get("final_video_fps")
        out["final_audio_rate"] = rec.get("final_audio_rate")
        out["final_audio_channels"] = rec.get("final_audio_channels")
        out["final_repaired"] = bool(rec.get("final_repaired"))
        out["vlc_warning"] = rec.get("vlc_warning")
        out["encoder_used"] = rec.get("encoder_used")
        _comp = rec.get("completeness") or out.get("completeness")
        if isinstance(_comp, dict):
            out["completeness"] = _comp
            out["complete"] = _comp.get("complete")
            out["missing_seconds"] = _comp.get("missing_seconds")
            out["missing_ranges"] = _comp.get("missing_ranges") or []
            if (_comp.get("missing_seconds") or 0) > 10:
                out["partial"] = True
        kind = rec.get("mp4_kind")
        # وقتی screenshare نیست ولی اسلایدهای PDF در ویدیو
        # رندر شده‌اند، نتیجه کامل است (status "muxed").
        _slides_rendered = bool(
            (rec.get("slide_images") or {}).get("rendered"))
        if kind == "muxed" and (not rec.get("no_slides_video")
                                or _slides_rendered) \
                and not rec.get("video_undecodable") \
                and not rec.get("video_no_frames"):
            out["status"] = "muxed"
            out["lines"] = [
                "فایل نهایی (اسلاید + صدا) ساخته شد:",
                f"{out['mp4_path']}",
            ]
            if _slides_rendered:
                _si = rec.get("slide_images") or {}
                out["lines"].append(
                    "ویدیوی اسکرین‌شیر نبود، ولی اسلایدهای PDF در "
                    f"ویدیو رندر شدند ({_si.get('count', 0)} بازه).")
            _v = rec.get("video_ns_ids") or []
            _a = rec.get("audio_ns_ids") or []
            if _v or _a:
                out["lines"].append(
                    f"ویدیو از استریم {', '.join(_v)} + صدا از "
                    f"استریم {', '.join(_a)}")
            if out["duration_seconds"]:
                out["lines"].append(
                    f"مدت: {fmt_duration(out['duration_seconds'])}")
            if rec.get("video_black_fill"):
                _n = len(rec.get("black_fill_ranges") or [])
                out["lines"].append(
                    f"در {_n} بازه بدون اسلاید، ویدیو سیاه است "
                    f"(قبل/بین/بعد از سگمنت‌های اسلاید).")
            if rec.get("mux_mode") == "simple":
                _te = rec.get("timeline_error")
                out["lines"].append(
                    "ساخت تایم‌لاین پیوسته نشد"
                    + (f" (علت: {_te})" if _te else "")
                    + "؛ فایل نهایی با ترکیب ساده ساخته شد "
                    "(بدون تضمین سیاه پیوسته).")
        elif kind == "muxed":
            if rec.get("no_slides_video"):
                out["status"] = "muxed_no_slides"
                _sl0 = report.get("slides") or {}
                if _sl0.get("slide_render_failed"):
                    # اسلاید هست، رندرش نشد؛ سرخط نباید
                    # بگوید کلاس اسلاید نداشته است.
                    out["lines"] = [
                        "فایل نهایی ساخته شد، ولی اسلایدها در "
                        "ویدیو رندر نشدند؛ برای همین ویدیو سراسر "
                        "سیاه است و فقط صدا دارد. سند دیگری جای "
                        "آن‌ها گذاشته نشد تا محتوای اشتباه در جای "
                        "اشتباه نیاید.",
                        f"فایل: {out['mp4_path']}",
                    ]
                else:
                    out["lines"] = [
                        "فایل نهایی ساخته شد، ولی در این ضبط "
                        "ویدیوی اسکرین‌شیر نیست و سندی برای رندر "
                        "اسلاید پیدا نشد.",
                        f"فایل: {out['mp4_path']} — ویدیوی آن سراسر "
                        "سیاه است و فقط صدا دارد.",
                    ]
                # اگر PDFها دانلود شدند ولی رندر نشدند، علتش
                # را بگو (مثلاً PPTX بدون LibreOffice).
                _sl = report.get("slides") or {}
                if _sl.get("pdf_total"):
                    out["lines"].append(
                        f"از {_sl.get('pdf_total')} سند share pod، "
                        f"{_sl.get('pdf_downloaded', 0)} فایل دانلود "
                        "شد، ولی هیچ‌کدام در ویدیو رندر نشد.")
                    _seen_f = set()
                    for _f in (_sl.get("slide_render_failed") or []):
                        _k = (_f.get("document"), _f.get("reason"))
                        if _k in _seen_f:
                            continue
                        _seen_f.add(_k)
                        out["lines"].append(
                            f"«{_f.get('document')}»: "
                            f"{_f.get('reason')}")
                        if len(_seen_f) >= 3:
                            break
                _sds = rec.get("slide_data_streams") or []
                if _sds:
                    out["lines"].append(
                        "اسلایدها روی این استریم‌های داده بوده‌اند: "
                        + ", ".join(_sds))
                if out["duration_seconds"]:
                    out["lines"].append(
                        f"مدت صدا: "
                        f"{fmt_duration(out['duration_seconds'])}")
            elif rec.get("video_undecodable"):
                out["status"] = "muxed_undecodable"
                out["lines"] = [
                    "فایل نهایی ساخته شد، ولی ویدیوی اسلاید قابل "
                    "تبدیل به MP4 نبود؛ ویدیوی آن سراسر سیاه است و "
                    "فقط صدا دارد.",
                    f"فایل: {out['mp4_path']}",
                    "برای اینکه ویدیوی اسلاید درست شود، فایل "
                    f"{frames_path} را بفرست تا کدک ویدیو بررسی شود.",
                ]
                if out["duration_seconds"]:
                    out["lines"].append(
                        f"مدت صدا: "
                        f"{fmt_duration(out['duration_seconds'])}")
            else:
                out["status"] = "muxed_no_frames"
                out["lines"] = [
                    "فایل نهایی ساخته شد، ولی استریم اسکرین‌شیر "
                    "هیچ فریم باینری‌ای نداد؛ ویدیوی آن سراسر سیاه "
                    "است و فقط صدا دارد.",
                    f"فایل: {out['mp4_path']}",
                ]
        elif kind == "audio-only":
            out["status"] = "audio_only"
            out["lines"] = [
                "ویدیوی ضبط قابل تبدیل به MP4 نیست، ولی صدا ذخیره شد:",
                f"{out['mp4_path']}",
            ]
            if out["duration_seconds"]:
                out["lines"].append(
                    f"مدت صدا: {fmt_duration(out['duration_seconds'])}")
        elif kind == "video-only":
            out["status"] = "video_only"
            out["lines"] = [
                "فقط ویدیو ذخیره شد (صدایی نرسید):",
                f"{out['mp4_path']}",
            ]
        else:
            out["status"] = "partial"
            out["lines"] = [
                "فایل MP4 جزئی ساخته شد:",
                f"{out['mp4_path']}",
            ]
        if out["end_reason"] == "connection_closed":
            out["lines"].append(
                "اتصال وسط دانلود قطع شد و بعد از "
                f"{out['reconnect_attempts']} بار تلاش، دوباره وصل "
                "نشد؛ فایل بالا تا جایی است که دانلود شده بود.")
        if rec.get("vlc_warning"):
            out["lines"].append(rec["vlc_warning"])
        if rec.get("final_repaired"):
            out["lines"].append(
                "کدک ویدیوی فایل نهایی در ابتدا H.264 نبود و به‌صورت "
                "خودکار با re-encode تعمیر شد.")
        # خط حالت دانلود موازی + سرعت تجمیعی اندازه‌گیری‌شده.
        if out["segment_mode"] and out["segments_n"]:
            if out["segments_n"] == 1:
                out["lines"].append(
                    "حالت دانلود: تک‌اتصالی (بدون موازی‌سازی).")
            else:
                _sp = out["segment_speed_factor"]
                out["lines"].append(
                    "حالت دانلود: موازی "
                    f"{out['segments_n']} سگمنت"
                    + (f" — سرعت تجمیعی اندازه‌گیری‌شده: {_sp}x"
                       if _sp else ""))
                if out["segment_dupes_removed"] is not None:
                    out["lines"].append(
                        "در مرج سگمنت‌ها "
                        f"{out['segment_dupes_removed']} فریم تکراری "
                        "از هم‌پوشانی‌ها حذف شد.")
        _comp_line = (out.get("completeness") or {}).get("line")
        if _comp_line:
            out["lines"].append(_comp_line)
        if out.get("encoder_used"):
            out["lines"].append(
                "رمزگذار ویدیو: %s — خروجی H.264 High، yuv420p و "
                "صدا AAC-LC استریو است."
                % out["encoder_used"])
        out["lines"].append(
            "گزارش‌های تشخیص (probe.json و slides.json) در پوشهٔ "
            "%s.slides کنار فایل نهایی می‌مانند."
            % os.path.basename(stem))
        if _stopped:
            out["lines"].insert(
                0, "خودت متوقفش کردی — فایل از همان مقداری که تا "
                   "آن لحظه دانلود شده بود ساخته شد.")
        return out
    # هیچ MP4ای در گزارش نیست — ولی شاید فایل روی دیسک هست.
    if os.path.exists(mp4_path):
        out["status"] = "partial"
        out["mp4_path"] = mp4_path
        out["lines"] = [f"فایل MP4 ساخته شد: {mp4_path}",
                        "(گزارش بازسازی پیدا نشد؛ جزئیات نامشخص است.)"]
        return out
    if os.path.exists(media_mp4_path):
        out["status"] = "partial"
        out["mp4_path"] = media_mp4_path
        out["lines"] = ["فایل اصلی ساخته نشد، ولی اتصال مدیا "
                        "ساخته شد:",
                        f"{media_mp4_path}"]
        return out
    out["status"] = "no_mp4"
    out["lines"] = ["فایل MP4 ساخته نشد."]
    if _stopped:
        out["lines"].append(
            "خودت متوقفش کردی، ولی ساخت فایل از دانلودشده‌ها تمام "
            "نشد.")
    elif out["end_reason"] == "connection_closed":
        out["lines"].append(
            "اتصال وسط دانلود قطع شد و بعد از "
            f"{out['reconnect_attempts']} بار تلاش، دوباره وصل نشد.")
    elif _downloaded_frames > 0:
        out["lines"].append(
            "دانلود انجام شده بود ولی ساخت MP4 نشد؛ فایل‌های خام "
            "نگه داشته شدند.")
    else:
        # فقط وقتی هیچ فریمی دانلود نشده و توقف دستی هم نبوده،
        # حدس لینک/سرور معنا دارد.
        out["lines"].append(
            "احتمال‌ها: لینک منقضی شده (تازه از LMS بگیر و دوباره "
            "اجرا کن)، یا سرور وصل نشد.")
    if partial_files:
        out["lines"].append(
            "فایل‌های جزئی این‌جاست: " + "، ".join(partial_files))
        out["lines"].append(
            "بدون دانلود دوباره، از همین فایل‌ها فایل نهایی را "
            f"بساز: {_rebuild_cmd}")
    return out


# ---------------------------------------------------------------------------
# رابط ترمینالی اجرای قبلی (پشت --cli)
# ---------------------------------------------------------------------------

def run_recorder(link, stem, segments=DEFAULT_SEGMENTS):
    """ac-recorder.py را با حالت ضبط کامل اجرا می‌کند و خروجی‌اش را
    زنده به ترمینال می‌فرستد. برمی‌گرداند کد خروج recorder را.
    با Ctrl+C، فرایند فرزند هم خاتمه می‌یابد و کد 130 برمی‌گردد.
    -u یعنی خروجی پایتون بافر نمی‌شود تا پیشرفت زنده دیده شود.
    segments: تعداد بخش‌های موازی (۱ تا ۱۰؛ پیش‌فرض ۱۰؛
    ۱ = تک‌اتصالی، بدون موازی‌سازی).
    recorder همیشه با --keep-intermediates اجرا می‌شود تا
    probe.json برای خواندن خلاصه نتیجه بماند؛ پاک‌سازی فایل‌های
    موقت بعد از خواندن خلاصه، توسط cleanup_after_run انجام می‌شود
    (در --cli، فقط وقتی خود app.py پرچم --keep-intermediates را
    گرفت، پاک‌سازی نمی‌شود)."""
    try:
        _seg = int(segments)
    except (TypeError, ValueError):
        _seg = DEFAULT_SEGMENTS
    _seg = max(1, min(10, _seg))
    cmd = recorder_command(link, stem, _seg)
    _stop_file = make_stop_file()
    proc = subprocess.Popen(
        cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace", bufsize=1,
        env=_recorder_env(_stop_file), **_no_window_kwargs())
    _last_progress = [None]
    _stats_state = {}

    def _answer_need_link(payload):
        """پرسش لینک تازه در ترمینال: توضیح مشکل، گرفتن
        لینک تازهٔ همان کلاس، یا خالی/BUILD یعنی ساخت با
        دانلودشده‌ها. جواب روی stdin recorder نوشته می‌شود."""
        print("\n" + with_log_timestamp(
            need_link_dialog_text(payload)))
        while True:
            try:
                _ans = input(
                    "لینک تازهٔ همین کلاس را بده "
                    "(خالی = همین‌قدر کافی است، فایل را بساز): ")
            except (EOFError, KeyboardInterrupt):
                _ans = ""
            _ans = (_ans or "").strip()
            if not _ans:
                _send = "BUILD"
                break
            _ok, _msg = validate_new_link(_ans, link)
            if _ok:
                _send = _ans
                break
            print(with_log_timestamp(_msg))
        try:
            proc.stdin.write(_send + "\n")
            proc.stdin.flush()
        except Exception:
            pass

    def _answer_need_libreoffice(payload):
        _mb = (int((payload or {}).get("size") or 0)) / 1048576
        print(with_log_timestamp(
            "برای اسلایدهای پاورپوینت باید بخش LibreOffice "
            "(حدود %.0f مگابایت، فقط همین یک بار) دانلود شود." % _mb))
        try:
            _ans = input("دانلود کنم؟ [y/N] ")
        except (EOFError, KeyboardInterrupt):
            _ans = ""
        _send = "LO_SKIP"
        if (_ans or "").strip().lower() in ("y", "yes", "بله"):
            try:
                _last = [0]
                def _prog(done, total, speed):
                    if done - _last[0] >= 5 * 1048576 or done == total:
                        _last[0] = done
                        print(with_log_timestamp(
                            "دانلود بخش پاورپوینت: %.0f از %.0f "
                            "مگابایت (%.1f مگابایت بر ثانیه)" % (
                                done / 1048576,
                                (total or done) / 1048576,
                                speed / 1048576)), flush=True)
                download_libreoffice(progress_cb=_prog)
                _send = "LO_READY"
            except Exception as _e:
                print(with_log_timestamp(
                    "دانلود بخش پاورپوینت نشد: %s — بدون اسلاید "
                    "PPTX ادامه می‌دهم." % _e))
        try:
            proc.stdin.write(_send + "\n"); proc.stdin.flush()
        except Exception:
            pass

    def _print_recorder_line(line):
        if line.startswith("__NEED_LIBREOFFICE__"):
            try:
                _payload = json.loads(
                    line[len("__NEED_LIBREOFFICE__"):].strip())
            except Exception:
                _payload = {}
            _answer_need_libreoffice(_payload)
            return
        if line.startswith("__NEED_LINK__"):
            try:
                _payload = json.loads(
                    line[len("__NEED_LINK__"):].strip())
            except Exception:
                _payload = {}
            _answer_need_link(_payload)
            return
        if line.startswith("__PROGRESS__"):
            try:
                _data = json.loads(line[len("__PROGRESS__"):].strip())
            except Exception:
                return
            _bytes, _elapsed = merge_progress_stats(
                _stats_state, _data)
            _data = {**_data, "binary_bytes": _bytes,
                     "elapsed_seconds": _elapsed}
            _txt = format_progress_line(_data)
            if _txt and _txt != _last_progress[0]:
                _last_progress[0] = _txt
                print(with_log_timestamp(_txt), flush=True)
            return
        print(with_log_timestamp(line.rstrip("\n")),
              flush=True)

    try:
        for line in proc.stdout:
            _print_recorder_line(line)
        proc.wait()
    except KeyboardInterrupt:
        # توقف یعنی «از دانلودشده‌ها MP4 بساز»؛ ساخت فایل
        # یک کلاس طولانی چند دقیقه طول می‌کشد، پس صبر می‌کنیم
        # (قبلاً بعد از 10 ثانیه terminate می‌شد و فایل از دست
        # می‌رفت). Ctrl+C دوم خاتمه اجباری است.
        print("\nتوقف با Ctrl+C — recorder دارد از دانلودشده‌ها "
              "فایل نهایی می‌سازد؛ صبر کن (Ctrl+C دوم = خاتمه "
              "اجباری).")
        request_stop_file(_stop_file)
        try:
            proc.send_signal(signal.SIGINT)
        except Exception:
            pass
        try:
            for line in proc.stdout:
                _print_recorder_line(line)
            proc.wait(timeout=STOP_FORCE_TIMEOUT_SECONDS)
        except KeyboardInterrupt:
            print("\nخاتمه اجباری recorder.")
            try:
                proc.terminate()
            except Exception:
                pass
            try:
                proc.wait(timeout=3)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass
        _remove_stop_file(_stop_file)
        return 130
    _remove_stop_file(_stop_file)
    return proc.returncode


def _print_banner():
    print("=" * 60)
    print(APP_HEADING)
    print("لینک ضبط را بده؛ کل کلاس دانلود می‌شود و یک فایل "
          "ویدیویی تحویل می‌گیری.")
    print("=" * 60)


def cli_main(argv=None, input_fn=None, run_fn=None):
    """جریان تعاملی ترمینال (اجرای قبلی): بنر، بررسی ffmpeg، گرفتن
    لینک و مسیر ذخیره، تایید، اجرای recorder، گزارش نتیجه.
    input_fn و run_fn فقط برای تست تزریق می‌شوند؛ در اجرای عادی
    input() و run_recorder() استفاده می‌شوند."""
    _input = input_fn or input
    _run = run_fn or run_recorder
    _keep_intermediates = "--keep-intermediates" in (argv or [])
    _print_banner()

    for _w in prerequisite_warnings():
        print(_w)

    # قدم ۱ — لینک ضبط (با امکان تلاش دوباره؛ ورودی خالی = خروج).
    link = None
    while True:
        try:
            raw = _input("\nلینک ضبط را بده (از LMS کپی کن؛ خالی = خروج): ")
        except (EOFError, KeyboardInterrupt):
            print("\nخروج.")
            return 0
        raw = (raw or "").strip()
        if not raw:
            print("خروج.")
            return 0
        ok, warnings = validate_link(raw)
        if not ok:
            for w in warnings:
                print(f"خطا: {w}")
            print("دوباره تلاش کن.")
            continue
        for w in warnings:
            print(f"هشدار: {w}")
        link = raw
        break

    # قدم ۲ — مسیر ذخیره (متن آزاد؛ خالی = پیش‌فرض).
    try:
        raw_path = _input(
            "\nمسیر ذخیره را بنویس (مثلاً /home/hossein/Downloads/riazi1 "
            "یا فقط riazi1؛ خالی = lecture1 در همین پوشه): ")
    except (EOFError, KeyboardInterrupt):
        print("\nخروج.")
        return 0
    stem = resolve_output_stem(raw_path)
    try:
        ensure_parent_dir(stem)
    except Exception as e:
        print(f"خطا: نمی‌شود پوشه ذخیره را ساخت: {e}")
        return 1

    # قدم ۳ — تعداد بخش‌های موازی (۱ تا ۱۰؛ خالی = پیش‌فرض ۱۰).
    try:
        raw_seg = _input(
            "\nتعداد بخش‌های موازی (۱ تا ۱۰؛ خالی = ۱۰): ")
    except (EOFError, KeyboardInterrupt):
        print("\nخروج.")
        return 0
    try:
        segments = int((raw_seg or "").strip()
                       or str(DEFAULT_SEGMENTS))
    except ValueError:
        segments = DEFAULT_SEGMENTS
    if segments < 1 or segments > 10:
        print("عدد باید بین ۱ تا ۱۰ باشد؛ با ۱۰ ادامه می‌دهم.")
        segments = DEFAULT_SEGMENTS

    # تایید و اجرا.
    host = urllib.parse.urlsplit(link).hostname or ""
    rec_id = parse_recording_id(link)
    print("\n--- تایید ---")
    print(f"هاست: {host}")
    if rec_id:
        print(f"شناسه ضبط: {rec_id}")
    print(f"ذخیره در: {stem}.mp4")
    if segments == 1:
        print("حالت دانلود: تک‌اتصالی (بدون موازی‌سازی).")
    else:
        print(f"حالت دانلود: موازی {segments} سگمنت.")
    print("حالت: ضبط کامل کلاس (تقریباً به اندازه مدت کلاس طول "
          "می‌کشد).")
    print("شروع می‌کنم...\n")
    # run_fn تزریقی در تست‌ها ممکن است فقط (link, stem) بگیرد؛
    # run_recorder سه آرگومان دارد. بر اساس امضا تصمیم می‌گیریم.
    try:
        _nparams = len(inspect.signature(_run).parameters)
    except (TypeError, ValueError):
        _nparams = 2
    if _nparams >= 3:
        code = _run(link, stem, segments)
    else:
        code = _run(link, stem)

    # گزارش نتیجه (اجرای قبلی — از روی probe.json، با result_summary).
    summ = result_summary(stem, stopped_by_user=(code == 130))
    print()
    _ok = summ["status"] in ("muxed", "muxed_no_slides",
                             "muxed_undecodable", "muxed_no_frames",
                             "audio_only", "video_only", "partial")
    if _ok:
        _full = (summ["status"] == "muxed"
                 and not summ.get("partial")
                 and not ((summ.get("missing_seconds") or 0) > 10))
        print("✅ دانلود کامل شد!" if _full
              else "⚠️ دانلود با نتیجه جزئی تمام شد.")
        for _line in summ["lines"]:
            print(_line)
        _mp4 = summ.get("mp4_path")
        if _mp4:
            size_mb, duration = mp4_info(_mp4)
            if size_mb is not None:
                print(f"حجم: {size_mb:.1f} مگابایت")
            if duration is not None \
                    and summ.get("duration_seconds") is None:
                print(f"مدت: {fmt_duration(duration)}")
    else:
        print("❌ فایل MP4 ساخته نشد.")
        for _line in summ["lines"]:
            print(_line)
        if code not in (0, None):
            print(f"recorder با کد خروج {code} تمام شد.")
    # پاک‌سازی فایل‌های موقت (بعد از خواندن probe.json؛
    # فقط فایل نهایی MP4 می‌ماند — اگر MP4ای نباشد، فایل‌های خام
    # می‌مانند تا دوباره بازسازی شوند).
    _clean = cleanup_after_run(
        stem,
        final_mp4_paths=([summ["mp4_path"]] if summ.get("mp4_path")
                         else None),
        keep=_keep_intermediates)
    if _clean is not None:
        print(_clean["line"])
    # پایان کل کار در ترمینال: زنگ + یک خط خلاصه (اعلان
    # دسکتاپ مال GUI است؛ این‌جا همان نقش را دارد).
    _title, _body = finish_notification_text(
        summ, stopped_by_user=(code == 130))
    print("\a%s — %s" % (_title, _body), flush=True)
    return 0 if _ok else 1


# ---------------------------------------------------------------------------
# رابط گرافیکی اجرای قبلی (PyQt6)
# ---------------------------------------------------------------------------

if PYQT6_AVAILABLE:

    class RecorderThread(QThread):
        """اجرای ac-recorder.py در نخ جدا: خروجی را خط‌به‌خط
        می‌خواند؛ خط‌های `__PROGRESS__` را به‌صورت دیکشنری و بقیه
        خط‌ها را به‌صورت متن لاگ، با سیگنال به نخ اصلی می‌فرستد.
        UI هرگز مستقیم از این نخ دست نمی‌خورد — فقط سیگنال/اسلات.
        popen_factory فقط برای تست تزریق می‌شود."""

        line_received = pyqtSignal(str)
        progress_received = pyqtSignal(dict)
        need_link_received = pyqtSignal(dict)
        need_libreoffice_received = pyqtSignal(dict)
        finished_with_code = pyqtSignal(int)

        def __init__(self, link, stem, recorder_path,
                     popen_factory=None, segments=DEFAULT_SEGMENTS):
            super().__init__()
            self.link = link
            self.stem = stem
            self.recorder_path = recorder_path
            self.popen_factory = popen_factory or subprocess.Popen
            # تعداد بخش‌های موازی (۱ تا ۱۰؛ پیش‌فرض ۱۰؛
            # ۱ = تک‌اتصالی، بدون موازی‌سازی).
            try:
                _seg = int(segments)
            except (TypeError, ValueError):
                _seg = DEFAULT_SEGMENTS
            self.segments = max(1, min(10, _seg))
            self.proc = None
            self.stop_file = None

        def run(self):
            cmd = recorder_command(self.link, self.stem, self.segments)
            self.stop_file = make_stop_file()
            try:
                self.proc = self.popen_factory(
                    cmd, stdin=subprocess.PIPE, **_no_window_kwargs(subprocess.Popen),
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace", bufsize=1,
                    env=_recorder_env(self.stop_file))
            except Exception as e:
                self.line_received.emit(
                    f"خطا در اجرای recorder: {e}")
                self.finished_with_code.emit(1)
                return
            code = 1
            try:
                for line in self.proc.stdout:
                    line = line.rstrip("\n")
                    if line.startswith("__NEED_LIBREOFFICE__"):
                        try:
                            data = json.loads(
                                line[len("__NEED_LIBREOFFICE__"):].strip())
                            if isinstance(data, dict):
                                self.need_libreoffice_received.emit(data)
                        except Exception:
                            pass
                        continue
                    if line.startswith("__NEED_LINK__"):
                        try:
                            data = json.loads(
                                line[len("__NEED_LINK__"):].strip())
                            if isinstance(data, dict):
                                self.need_link_received.emit(data)
                        except Exception:
                            pass
                        continue
                    if line.startswith("__PROGRESS__"):
                        try:
                            data = json.loads(
                                line[len("__PROGRESS__"):].strip())
                            if isinstance(data, dict):
                                self.progress_received.emit(data)
                        except Exception:
                            pass
                        continue
                    self.line_received.emit(line)
                self.proc.wait()
                code = self.proc.returncode
            except Exception as e:
                self.line_received.emit(
                    f"خطا در خواندن خروجی recorder: {e}")
                code = 1
            _remove_stop_file(self.stop_file)
            self.finished_with_code.emit(
                code if code is not None else 1)

        def send_link_response(self, text):
            """جواب پنجرهٔ لینک تازه روی stdin recorder:
            لینک تازه، یا «BUILD» یعنی ساخت با دانلودشده‌ها."""
            if self.proc is not None and self.proc.stdin is not None:
                try:
                    self.proc.stdin.write(
                        (text or "BUILD").strip() + "\n")
                    self.proc.stdin.flush()
                except Exception:
                    pass

        def send_libreoffice_response(self, text):
            if self.proc is not None and self.proc.stdin is not None:
                try:
                    self.proc.stdin.write(
                        (text or "LO_SKIP").strip() + "\n")
                    self.proc.stdin.flush()
                except Exception:
                    pass

        def request_stop(self):
            """توقف ملایم: فایل توقف ساخته می‌شود تا recorder ضبط را
            با بازسازی MP4 جزئی تمام کند (کد 130). SIGINT در ویندوز
            به فرایند فرزند نمی‌رسد، پس روش اصلی فایل توقف است و
            SIGINT فقط پشتیبان لینوکس است."""
            request_stop_file(getattr(self, "stop_file", None))
            if self.proc is not None:
                try:
                    self.proc.send_signal(signal.SIGINT)
                except Exception:
                    pass

        def force_stop(self):
            """اگر بعد از SIGINT هنوز زنده بود: terminate، بعد kill."""
            if self.proc is None:
                return
            try:
                self.proc.terminate()
            except Exception:
                pass
            try:
                self.proc.wait(timeout=3)
            except Exception:
                try:
                    self.proc.kill()
                except Exception:
                    pass

    class LibreOfficeDownloadThread(QThread):
        progress = pyqtSignal(int, int, float)
        done = pyqtSignal(bool, str)

        def __init__(self):
            super().__init__()
            self.cancelled = False

        def run(self):
            try:
                download_libreoffice(
                    progress_cb=lambda d, t, sp: self.progress.emit(
                        int(d), int(t), float(sp)),
                    cancel_cb=lambda: self.cancelled)
                self.done.emit(True, "")
            except Exception as e:
                self.done.emit(False, str(e))

    class RecorderWindow(QWidget):
        """پنجرهٔ اصلی — یک پنجره با دو لایه.

        لایهٔ زیرین رابط اصلی برنامه است (خلاصه، دو نوار پیشرفت،
        آمار با سرعت دانلود، وضعیت، لاگ و دکمهٔ توقف) و کل پنجره
        را پر می‌کند. هنگام شروع، این پس‌زمینه بلور و کم‌نور است و
        کارت ویزارد وسط همان پنجره روی آن می‌نشیند: ۱) لینک کلاس،
        ۲) مسیر ذخیره، ۳) بخش‌های موازی، ۴) بررسی و دانلود. با
        زدن «شروع دانلود» کارت محو می‌شود، بلور برداشته می‌شود و
        رابط اصلی واضح دیده می‌شود. بعد از پایان کار، «دانلود کلاس
        دیگر» بلور و کارت ویزارد را برمی‌گرداند.

        رابط فارسی RTL است؛ فقط فیلد لینک و مسیر LTR می‌مانند.
        عنوان پنجره فقط ConnectDL و سرخط آن وسط‌چین و
        چپ‌به‌راست است."""

        def __init__(self, popen_factory=None):
            super().__init__()
            self.popen_factory = popen_factory
            self.thread = None
            self.current_stem = None
            self._stop_timer = None
            self._stop_requested = False
            self._running = False
            self._download_percent_max = 0
            self._build_percent_max = 0
            # حرکت نرم نوار دانلود: درصد هدف از رویدادها می‌آید و
            # درصد نمایشی با تایمر قدم‌به‌قدم (هر ۸۰ میلی‌ثانیه
            # حداکثر ۱٪) به آن می‌رسد تا پرش ناگهانی دیده نشود.
            self._download_percent_shown = 0
            self._download_percent_target = 0
            self._download_smooth_timer = QTimer(self)
            self._download_smooth_timer.setInterval(80)
            self._download_smooth_timer.timeout.connect(
                self._tick_download_bar)
            self._stats_state = {}
            self._speed_tracker = DownloadSpeedTracker()
            self._tray = None
            self._step = 0
            self._fade_anim = None
            self.setWindowTitle(APP_NAME)
            _icon = bundled_app_icon()
            if _icon is not None:
                self.setWindowIcon(_icon)
            self.setMinimumSize(*WIZARD_STEP_MIN_SIZES[3])
            self.resize(*WIZARD_STEP_SIZES[3])
            try:
                _dark = self.palette().window().color().lightness() < 128
            except Exception:
                _dark = True
            self._dark = _dark
            self.setStyleSheet(gui_stylesheet(dark=_dark))
            self._build_ui()
            if FONT_LOG_LINE:
                self._append_log(FONT_LOG_LINE)
            _prereq = prerequisite_warnings()
            for _w in _prereq:
                self._append_log(_w)
            if _prereq:
                _banner = "\n".join(_prereq)
                self.prereq_banner.setText(_banner)
                self.prereq_banner.setVisible(True)
                self.card_prereq_banner.setText(_banner)
                self.card_prereq_banner.setVisible(True)
                self.status_label.setText(_prereq[0])
            self._goto_step(0)
            QTimer.singleShot(0, self.link_edit.setFocus)

        # ---------- ساخت رابط ----------

        def _refresh_layout_deep(self):
            """Windows/RDP: layout computed before font/DPI settled
            clips Persian text top/bottom until maximize/minimize.
            Force the same recalculation automatically."""
            try:
                for _w in [self] + self.findChildren(QWidget):
                    try:
                        _fm = _w.fontMetrics()
                        _need = _fm.height() + 10
                        if isinstance(_w, (QLabel, QPushButton, QLineEdit)):
                            if _w.minimumHeight() < _need:
                                _w.setMinimumHeight(_need)
                        _w.style().unpolish(_w); _w.style().polish(_w)
                        _lay = _w.layout()
                        if _lay is not None:
                            _lay.invalidate(); _lay.activate()
                        _w.updateGeometry()
                    except Exception:
                        pass
                if self.layout() is not None:
                    self.layout().invalidate(); self.layout().activate()
                self.updateGeometry(); self.repaint()
            except Exception:
                pass

        def showEvent(self, event):
            super().showEvent(event)
            for _ms in (0, 120, 500):
                QTimer.singleShot(_ms, self._refresh_layout_deep)

        def _card(self, title):
            _frame = QFrame()
            _frame.setObjectName("card")
            _layout = QVBoxLayout(_frame)
            _layout.setContentsMargins(16, 14, 16, 16)
            _layout.setSpacing(10)
            _title = QLabel(title)
            _title.setObjectName("sectionTitle")
            _layout.addWidget(_title)
            return _frame, _layout

        def _field_label(self, text):
            _label = QLabel(text)
            _label.setObjectName("fieldLabel")
            _label.setMinimumWidth(130)
            _label.setWordWrap(True)
            _label.setSizePolicy(QSizePolicy.Policy.Fixed,
                                 QSizePolicy.Policy.Preferred)
            return _label

        def _hint_label(self):
            _label = QLabel("")
            _label.setObjectName("hintLabel")
            _label.setWordWrap(True)
            return _label

        def _summary_rows_widget(self):
            """خلاصهٔ ردیفی: برچسب فارسی سمت راست هر ردیف و مقدار
            چسبیده به چپ کادر؛ مقدار انگلیسی چپ‌به‌راست و چپ‌چین
            است تا طبیعی خوانده شود. برمی‌گرداند: (ویجت، برچسب‌های
            مقدار، برچسب جای‌خالی)."""
            _box = QWidget()
            _box.setStyleSheet("background: transparent;")
            _layout = QVBoxLayout(_box)
            _layout.setContentsMargins(0, 0, 0, 0)
            _layout.setSpacing(8)
            _placeholder = QLabel("هنوز کلاسی انتخاب نشده است.")
            _placeholder.setObjectName("summaryLabel")
            _layout.addWidget(_placeholder)
            _values = []
            for _spec in wizard_summary_rows("", "", DEFAULT_SEGMENTS):
                _row_frame = QFrame()
                _row_frame.setObjectName("summaryRow")
                _row = QHBoxLayout(_row_frame)
                _row.setContentsMargins(14, 9, 14, 9)
                _row.setSpacing(16)
                _label = QLabel(_spec["label"])
                _label.setObjectName("summaryRowLabel")
                # بدون عرض کمینهٔ ثابت و با AlignAbsolute: در چیدمان
                # راست‌به‌چپ، AlignRight تنها برعکس تفسیر می‌شود و
                # قبل از برچسب فاصلهٔ خالی بی‌خودی می‌ساخت.
                _label.setAlignment(
                    Qt.AlignmentFlag.AlignRight
                    | Qt.AlignmentFlag.AlignAbsolute
                    | Qt.AlignmentFlag.AlignVCenter)
                _value = QLabel("")
                _value.setObjectName("summaryValue")
                _value.setWordWrap(True)
                _value.setAlignment(
                    Qt.AlignmentFlag.AlignLeft
                    | Qt.AlignmentFlag.AlignAbsolute
                    | Qt.AlignmentFlag.AlignVCenter)
                if _spec["ltr"]:
                    _value.setLayoutDirection(
                        Qt.LayoutDirection.LeftToRight)
                _row.addWidget(_label)
                _row.addWidget(_value, 1)
                _layout.addWidget(_row_frame)
                _values.append((_row_frame, _value))
            return _box, _values, _placeholder

        @staticmethod
        def _set_summary_rows(values, placeholder, rows):
            """ردیف‌های خلاصه را پر می‌کند؛ rows=None یعنی هنوز
            کلاسی انتخاب نشده و فقط متن جای‌خالی دیده می‌شود."""
            if not rows:
                placeholder.setVisible(True)
                for _frame, _value in values:
                    _frame.setVisible(False)
                return
            placeholder.setVisible(False)
            for (_frame, _value), _row in zip(values, rows):
                _value.setText(_row["value"])
                _value.setToolTip(_row["value"])
                _frame.setVisible(True)

        def _build_ui(self):
            # دو لایه روی هم: پس‌زمینهٔ رابط اصلی + کارت ویزارد.
            _stack = QStackedLayout(self)
            _stack.setStackingMode(
                QStackedLayout.StackingMode.StackAll)
            _stack.setContentsMargins(0, 0, 0, 0)
            self.background = self._build_background()
            _stack.addWidget(self.background)
            self.overlay = self._build_overlay()
            _stack.addWidget(self.overlay)
            _stack.setCurrentWidget(self.overlay)
            # بلور پس‌زمینه هنگام نمایش کارت ویزارد؛ هنگام دانلود
            # خاموش می‌شود (هم واضح دیده شود، هم هزینهٔ رندر ندهد).
            self._blur = QGraphicsBlurEffect(self)
            self._blur.setBlurRadius(18)
            self.background.setGraphicsEffect(self._blur)
            self._blur.setEnabled(True)

        def _build_background(self):
            _bg = QWidget()
            layout = QVBoxLayout(_bg)
            layout.setContentsMargins(18, 16, 18, 18)
            layout.setSpacing(14)

            title = QLabel(APP_HEADING)
            title.setObjectName("titleLabel")
            title.setAlignment(Qt.AlignmentFlag.AlignCenter)
            title.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            layout.addWidget(title)
            subtitle = QLabel(
                "کلاس با اسلایدها دانلود می‌شود و یک فایل ویدیویی "
                "تحویل می‌گیری.")
            subtitle.setObjectName("subtitleLabel")
            subtitle.setWordWrap(True)
            layout.addWidget(subtitle)

            self.prereq_banner = QLabel("")
            self.prereq_banner.setObjectName("warningBanner")
            self.prereq_banner.setWordWrap(True)
            self.prereq_banner.setVisible(False)
            layout.addWidget(self.prereq_banner)

            # خلاصهٔ انتخاب‌ها (بدون توکن session): ردیفی، با
            # مقدارهای انگلیسی چسبیده به چپ کادر.
            summary_card, summary_layout = self._card("خلاصهٔ دانلود")
            (_summary_box, self.background_summary_values,
             self.background_summary_placeholder) = \
                self._summary_rows_widget()
            self._set_summary_rows(
                self.background_summary_values,
                self.background_summary_placeholder, None)
            summary_layout.addWidget(_summary_box)
            layout.addWidget(summary_card)

            # کارت پیشرفت: دو نوار جدا + آمار با سرعت دانلود.
            progress_card, progress_layout = self._card("پیشرفت")
            download_title = QLabel("دانلود")
            download_title.setObjectName("fieldLabel")
            progress_layout.addWidget(download_title)
            self.download_bar = QProgressBar()
            self.download_bar.setObjectName("downloadBar")
            self.download_bar.setRange(0, 100)
            self.download_bar.setValue(0)
            self.download_bar.setFormat("%p%")
            progress_layout.addWidget(self.download_bar)
            build_title = QLabel("ساختن فایل")
            build_title.setObjectName("fieldLabel")
            progress_layout.addWidget(build_title)
            self.build_bar = QProgressBar()
            self.build_bar.setObjectName("buildBar")
            self.build_bar.setRange(0, 100)
            self.build_bar.setValue(0)
            self.build_bar.setFormat("%p%")
            progress_layout.addWidget(self.build_bar)
            info_grid = QGridLayout()
            info_grid.setHorizontalSpacing(16)
            info_grid.setVerticalSpacing(6)
            for _col in range(4):
                info_grid.setColumnStretch(_col, 1)
            self.elapsed_label = QLabel("زمان گذشته: —")
            self.size_label = QLabel("حجم دانلودشده: —")
            self.speed_label = QLabel("سرعت دانلود: —")
            self.segments_label = QLabel("سگمنت‌ها: —")
            for _i, _label in enumerate(
                    (self.elapsed_label, self.size_label,
                     self.speed_label, self.segments_label)):
                _label.setObjectName("infoLabel")
                _label.setWordWrap(True)
                _label.setMinimumWidth(140)
                info_grid.addWidget(_label, 0, _i)
            progress_layout.addLayout(info_grid)
            self.status_label = QLabel(
                "آماده — لینک کلاس را در کارت وسط پنجره بده.")
            self.status_label.setObjectName("statusLabel")
            self.status_label.setWordWrap(True)
            progress_layout.addWidget(self.status_label)
            layout.addWidget(progress_card)

            # کارت لاگ؛ فضای باقی‌مانده را می‌گیرد.
            log_card, log_layout = self._card("لاگ")
            self.log_view = QPlainTextEdit()
            self.log_view.setObjectName("logView")
            # جهت خود ویجت راست‌به‌چپ است تا اسکرول‌بار عمودی
            # سمت چپ بماند (در Qt جای اسکرول‌بار از جهت ویجت
            # می‌آید)؛ جهت و تراز متن هر بلوک در _append_log و
            # گزینهٔ پیش‌فرض سند صریحاً چپ‌به‌راست و چپ است تا
            # براکت زمان سمت چپ هر خط در ستونی مرتب بنشیند.
            self.log_view.setLayoutDirection(
                Qt.LayoutDirection.RightToLeft)
            # تراز پاراگراف‌های لاگ صریحاً چپ است تا براکت
            # زمان همیشه سمت چپ بنشیند، هرچه متن خط باشد.
            _opt = QTextOption(Qt.AlignmentFlag.AlignLeft)
            _opt.setTextDirection(Qt.LayoutDirection.LeftToRight)
            _opt.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
            self.log_view.document().setDefaultTextOption(_opt)
            self.log_view.setReadOnly(True)
            self.log_view.setMaximumBlockCount(500)
            self.log_view.setMinimumHeight(140)
            self.log_view.setSizePolicy(
                QSizePolicy.Policy.Expanding,
                QSizePolicy.Policy.Expanding)
            log_layout.addWidget(self.log_view, 1)
            layout.addWidget(log_card, 1)

            btn_row = QHBoxLayout()
            btn_row.setSpacing(12)
            self.another_button = QPushButton("دانلود کلاس دیگر")
            self.another_button.setObjectName("startButton")
            self.another_button.setMinimumHeight(50)
            self.another_button.setMinimumWidth(190)
            self.another_button.setVisible(False)
            self.another_button.clicked.connect(self._on_another)
            self.stop_button = QPushButton("توقف")
            self.stop_button.setObjectName("stopButton")
            self.stop_button.setMinimumHeight(50)
            self.stop_button.setMinimumWidth(130)
            self.stop_button.setEnabled(False)
            self.stop_button.clicked.connect(self._on_stop)
            btn_row.addWidget(self.another_button, 1)
            btn_row.addWidget(self.stop_button)
            layout.addLayout(btn_row)
            return _bg

        def _build_overlay(self):
            """لایهٔ رویی: کم‌نورکنندهٔ تمام پنجره + کارت ویزارد
            جمع‌وجور در وسط، به اندازهٔ محتوای هر مرحله."""
            _overlay = QWidget()
            _overlay.setObjectName("wizardOverlay")
            _outer = QVBoxLayout(_overlay)
            _outer.setContentsMargins(24, 24, 24, 24)
            _outer.addStretch(1)
            _mid = QHBoxLayout()
            _mid.addStretch(1)
            _card = QFrame()
            _card.setObjectName("wizardCard")
            _card.setMinimumWidth(600)
            _card.setMaximumWidth(700)
            _card.setSizePolicy(QSizePolicy.Policy.Preferred,
                                QSizePolicy.Policy.Preferred)
            _layout = QVBoxLayout(_card)
            _layout.setContentsMargins(26, 24, 26, 24)
            _layout.setSpacing(16)

            _title = QLabel(APP_HEADING)
            _title.setObjectName("titleLabel")
            _title.setWordWrap(True)
            _title.setAlignment(Qt.AlignmentFlag.AlignCenter)
            _title.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            _layout.addWidget(_title)

            # نشانگر مراحل: قرص‌های قابل کلیک با رقم فارسی.
            _pills = QHBoxLayout()
            _pills.setSpacing(6)
            self.step_pills = []
            for _i, _name in enumerate(WIZARD_STEP_TITLES_FA):
                _pill = QPushButton(
                    "%s %s" % (fa_digits(_i + 1), _name))
                _pill.setObjectName("stepPill")
                _pill.setProperty("state", "todo")
                _pill.clicked.connect(
                    lambda _checked=False, _t=_i:
                    self._goto_step(_t))
                self.step_pills.append(_pill)
                _pills.addWidget(_pill)
            _layout.addLayout(_pills)

            self.pages = QStackedWidget()
            self.pages.addWidget(self._step_link_page())
            self.pages.addWidget(self._step_path_page())
            self.pages.addWidget(self._step_segments_page())
            self.pages.addWidget(self._step_review_page())
            _layout.addWidget(self.pages)

            # ناوبری چسبیده به محتوای کارت: «قبلی» راست، «بعدی» چپ
            # (جهت جلو در رابط راست‌به‌چپ).
            _nav = QHBoxLayout()
            _nav.setSpacing(12)
            self.prev_button = QPushButton("قبلی")
            self.prev_button.setMinimumHeight(48)
            self.prev_button.setMinimumWidth(110)
            self.prev_button.clicked.connect(
                lambda: self._goto_step(self._step - 1))
            self.next_button = QPushButton("بعدی")
            self.next_button.setObjectName("startButton")
            self.next_button.setMinimumHeight(48)
            self.next_button.setMinimumWidth(130)
            self.next_button.clicked.connect(self._on_next)
            # شروع دانلود دقیقاً همان جای «بعدی» و هم‌اندازهٔ آن
            # در ردیف ناوبری می‌نشیند (مرحلهٔ آخر)؛ سبز است تا
            # عمل نهایی معلوم باشد.
            self.start_button = QPushButton("شروع دانلود")
            self.start_button.setObjectName("downloadButton")
            self.start_button.setMinimumHeight(48)
            self.start_button.setMinimumWidth(130)
            self.start_button.clicked.connect(self._on_start)
            _nav.addWidget(self.prev_button)
            _nav.addStretch(1)
            _nav.addWidget(self.next_button)
            _nav.addWidget(self.start_button)
            _layout.addLayout(_nav)

            self.wizard_card = _card
            _mid.addWidget(_card)
            # کارت نتیجهٔ پایان کار: همان لایه و بلور کارت ویزارد،
            # بدون هیچ پنجرهٔ جداگانه‌ای. فقط نتیجه و مسیر فایل؛
            # جزئیات در لاگ است.
            _final = QFrame()
            _final.setObjectName("wizardCard")
            _final.setMinimumWidth(600)
            _final.setMaximumWidth(700)
            _final.setSizePolicy(QSizePolicy.Policy.Preferred,
                                 QSizePolicy.Policy.Preferred)
            _flayout = QVBoxLayout(_final)
            _flayout.setContentsMargins(26, 24, 26, 24)
            _flayout.setSpacing(16)
            self.final_title_label = QLabel("")
            self.final_title_label.setObjectName("titleLabel")
            self.final_title_label.setWordWrap(True)
            self.final_title_label.setAlignment(
                Qt.AlignmentFlag.AlignCenter)
            _flayout.addWidget(self.final_title_label)
            self.final_path_label = QLabel("")
            self.final_path_label.setObjectName("subtitleLabel")
            self.final_path_label.setWordWrap(True)
            self.final_path_label.setAlignment(
                Qt.AlignmentFlag.AlignCenter)
            self.final_path_label.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            self.final_path_label.setTextInteractionFlags(
                Qt.TextInteractionFlag.TextSelectableByMouse)
            _flayout.addWidget(self.final_path_label)
            _fnav = QHBoxLayout()
            _fnav.setSpacing(12)
            self.final_close_button = QPushButton("بستن")
            self.final_close_button.setMinimumHeight(48)
            self.final_close_button.setMinimumWidth(110)
            self.final_close_button.clicked.connect(
                self._on_final_close)
            self.final_another_button = QPushButton(
                "دانلود کلاس دیگر")
            self.final_another_button.setObjectName(
                "downloadButton")
            self.final_another_button.setMinimumHeight(48)
            self.final_another_button.setMinimumWidth(160)
            self.final_another_button.clicked.connect(
                self._on_another)
            _fnav.addWidget(self.final_close_button)
            _fnav.addStretch(1)
            _fnav.addWidget(self.final_another_button)
            _flayout.addLayout(_fnav)
            _final.setVisible(False)
            self.final_card = _final
            _mid.addWidget(_final)
            # کارت دانلود بخش پاورپوینت (LibreOffice هنگام نیاز):
            # همان لایهٔ بلور، بدون پنجرهٔ جدا.
            _lo = QFrame()
            _lo.setObjectName("wizardCard")
            _lo.setMinimumWidth(600)
            _lo.setMaximumWidth(700)
            _lolayout = QVBoxLayout(_lo)
            _lolayout.setContentsMargins(26, 24, 26, 24)
            _lolayout.setSpacing(14)
            self.lo_title_label = QLabel("اسلایدهای پاورپوینت")
            self.lo_title_label.setObjectName("titleLabel")
            self.lo_title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            _lolayout.addWidget(self.lo_title_label)
            self.lo_text_label = QLabel("")
            self.lo_text_label.setWordWrap(True)
            _lolayout.addWidget(self.lo_text_label)
            self.lo_bar = QProgressBar()
            self.lo_bar.setRange(0, 100)
            self.lo_bar.setValue(0)
            self.lo_bar.setVisible(False)
            _lolayout.addWidget(self.lo_bar)
            self.lo_status_label = QLabel("")
            self.lo_status_label.setWordWrap(True)
            _lolayout.addWidget(self.lo_status_label)
            _lorow = QHBoxLayout()
            _lorow.setSpacing(12)
            self.lo_skip_button = QPushButton("بدون اسلاید ادامه بده")
            self.lo_skip_button.setMinimumHeight(48)
            self.lo_skip_button.clicked.connect(self._on_lo_skip)
            self.lo_download_button = QPushButton("دانلود")
            self.lo_download_button.setObjectName("downloadButton")
            self.lo_download_button.setMinimumHeight(48)
            self.lo_download_button.setMinimumWidth(140)
            self.lo_download_button.clicked.connect(self._on_lo_download)
            self.lo_cancel_button = QPushButton("لغو دانلود")
            self.lo_cancel_button.setMinimumHeight(48)
            self.lo_cancel_button.setVisible(False)
            self.lo_cancel_button.clicked.connect(self._on_lo_cancel)
            _lorow.addWidget(self.lo_skip_button)
            _lorow.addStretch(1)
            _lorow.addWidget(self.lo_cancel_button)
            _lorow.addWidget(self.lo_download_button)
            _lolayout.addLayout(_lorow)
            _lo.setVisible(False)
            self.lo_card = _lo
            self._lo_thread = None
            _mid.addWidget(_lo)
            _mid.addStretch(1)
            _outer.addLayout(_mid)
            _outer.addStretch(1)
            return _overlay

        def _step_link_page(self):
            _page = QWidget()
            _page.setObjectName("wizardPage")
            _layout = QVBoxLayout(_page)
            _layout.setContentsMargins(20, 18, 20, 18)
            _layout.setSpacing(12)
            _layout.addWidget(self._field_label("لینک ضبط کلاس:"))
            self.link_edit = QLineEdit()
            self.link_edit.setPlaceholderText(
                "https://vc11.sbu.ac.ir/<id>/?session=...")
            self.link_edit.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            self.link_edit.setAlignment(Qt.AlignmentFlag.AlignLeft)
            self.link_edit.setMinimumHeight(48)
            self.link_edit.textChanged.connect(
                lambda _t: self._refresh_wizard())
            self.link_edit.returnPressed.connect(self._on_next)
            _layout.addWidget(self.link_edit)
            _paste = QPushButton("قرار دادن از کلیپبورد")
            _paste.clicked.connect(self._on_paste_link)
            _row = QHBoxLayout()
            _row.addWidget(_paste)
            _row.addStretch(1)
            _layout.addLayout(_row)
            self.link_hint = self._hint_label()
            _layout.addWidget(self.link_hint)
            return _page

        def _step_path_page(self):
            _page = QWidget()
            _page.setObjectName("wizardPage")
            _layout = QVBoxLayout(_page)
            _layout.setContentsMargins(20, 18, 20, 18)
            _layout.setSpacing(12)
            _layout.addWidget(self._field_label("مسیر ذخیره:"))
            _row = QHBoxLayout()
            _row.setSpacing(10)
            self.save_edit = QLineEdit()
            self.save_edit.setText(
                os.path.join(os.getcwd(), "lecture1.mp4"))
            self.save_edit.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            self.save_edit.setAlignment(Qt.AlignmentFlag.AlignLeft)
            self.save_edit.setMinimumHeight(48)
            self.save_edit.textChanged.connect(
                lambda _t: self._refresh_wizard())
            self.save_edit.returnPressed.connect(self._on_next)
            self.browse_button = QPushButton("انتخاب مسیر…")
            self.browse_button.setToolTip(
                "جایی که فایل نهایی ذخیره شود را انتخاب کن")
            self.browse_button.clicked.connect(self._on_browse)
            _row.addWidget(self.save_edit, 1)
            _row.addWidget(self.browse_button)
            _layout.addLayout(_row)
            self.path_hint = self._hint_label()
            _layout.addWidget(self.path_hint)
            return _page

        def _step_segments_page(self):
            _page = QWidget()
            _page.setObjectName("wizardPage")
            _layout = QVBoxLayout(_page)
            _layout.setContentsMargins(20, 18, 20, 18)
            _layout.setSpacing(12)
            _layout.addWidget(self._field_label("بخش‌های موازی:"))
            _row = QHBoxLayout()
            _row.setSpacing(12)
            # جهت اسلایدر راست‌به‌چپ است: کمینه سمت راست و
            # بیشینه سمت چپ؛ رنگ پرشده روی add-page است تا روی ۱۰
            # پس روی ۱۰ دسته چپ و اسلایدر پر است. کادر دورش هم
            # در استایل حذف شده است.
            self.segments_slider = QSlider(
                Qt.Orientation.Horizontal)
            self.segments_slider.setLayoutDirection(
                Qt.LayoutDirection.RightToLeft)
            self.segments_slider.setInvertedAppearance(False)
            self.segments_slider.setInvertedControls(False)
            self.segments_slider.setRange(1, 10)
            self.segments_slider.setValue(DEFAULT_SEGMENTS)
            self.segments_slider.setTickInterval(1)
            self.segments_slider.setSingleStep(1)
            self.segments_slider.setPageStep(1)
            self.segments_slider.setMinimumWidth(260)
            self.segments_slider.setToolTip(
                "کلاس به این تعداد بخش تقسیم می‌شود و همهٔ بخش‌ها "
                "هم‌زمان دانلود می‌شوند (سریع‌تر). ۱ یعنی "
                "تک‌اتصالی، بدون موازی‌سازی.")
            self.segments_value = QLabel(
                fa_digits(DEFAULT_SEGMENTS))
            self.segments_value.setObjectName("segmentsValue")
            self.segments_slider.valueChanged.connect(
                self._on_segments_changed)
            _row.addWidget(self.segments_slider, 1)
            _row.addWidget(self.segments_value)
            _layout.addLayout(_row)
            _ends = QHBoxLayout()
            _max_end = QLabel("۱۰ = سریع‌ترین حالت")
            _max_end.setObjectName("infoLabel")
            _min_end = QLabel("۱ = تک‌اتصالی")
            _min_end.setObjectName("infoLabel")
            _ends.addWidget(_min_end)
            _ends.addStretch(1)
            _ends.addWidget(_max_end)
            _layout.addLayout(_ends)
            _hint = QLabel(
                "کلاس به این تعداد بخش تقسیم و همهٔ بخش‌ها هم‌زمان "
                "دانلود می‌شوند؛ هرچه بیشتر، سریع‌تر. پیش‌فرض ۱۰ "
                "است و لازم نیست عوضش کنی.")
            _hint.setObjectName("hintLabel")
            _hint.setWordWrap(True)
            _layout.addWidget(_hint)
            return _page

        def _step_review_page(self):
            _page = QWidget()
            _page.setObjectName("wizardPage")
            _layout = QVBoxLayout(_page)
            _layout.setContentsMargins(20, 18, 20, 18)
            _layout.setSpacing(12)
            _layout.addWidget(self._field_label("بررسی و دانلود:"))
            (_summary_box, self.summary_values,
             self.summary_placeholder) = \
                self._summary_rows_widget()
            self.summary_placeholder.setVisible(False)
            _layout.addWidget(_summary_box)
            self.card_prereq_banner = QLabel("")
            self.card_prereq_banner.setObjectName("warningBanner")
            self.card_prereq_banner.setWordWrap(True)
            self.card_prereq_banner.setVisible(False)
            _layout.addWidget(self.card_prereq_banner)
            return _page

        # ---------- ناوبری ویزارد ----------

        def _valid_steps(self):
            return [wizard_step_valid(
                        _i, link=self.link_edit.text(),
                        save_path=self.save_edit.text(),
                        segments=self.segments_slider.value())
                    for _i in range(4)]

        def _goto_step(self, target):
            if self._running:
                return
            target = max(0, min(3, int(target)))
            if not wizard_can_go(self._step, target,
                                 self._valid_steps(),
                                 running=self._running):
                self._refresh_wizard()
                return
            self._step = target
            self.pages.setCurrentIndex(target)
            # اندازهٔ صفحهٔ فعلی مبنای اندازهٔ کارت است تا کارت
            # جمع‌وجور و به اندازهٔ محتوای همان مرحله باشد.
            for _i in range(self.pages.count()):
                _page = self.pages.widget(_i)
                if _i == target:
                    _page.setSizePolicy(
                        QSizePolicy.Policy.Preferred,
                        QSizePolicy.Policy.Preferred)
                else:
                    _page.setSizePolicy(
                        QSizePolicy.Policy.Ignored,
                        QSizePolicy.Policy.Ignored)
            self.pages.adjustSize()
            self._refresh_wizard()
            if target == 0:
                self.link_edit.setFocus()
            elif target == 1:
                self.save_edit.setFocus()

        def _on_next(self):
            if self._running or self._step >= 3:
                return
            if wizard_step_valid(
                    self._step, link=self.link_edit.text(),
                    save_path=self.save_edit.text(),
                    segments=self.segments_slider.value()):
                self._goto_step(self._step + 1)
            else:
                self._refresh_wizard()

        def _refresh_wizard(self):
            _link_ok, _link_hint, _link_warn = validate_wizard_link(
                self.link_edit.text())
            self.link_hint.setText(
                _link_hint + (("\n" + _link_warn) if _link_warn
                              else ""))
            self.link_hint.setProperty(
                "warn", "true" if (_link_warn or not _link_ok)
                else "false")
            self.link_hint.style().unpolish(self.link_hint)
            self.link_hint.style().polish(self.link_hint)
            _path_ok, _path_hint, _final = validate_save_path(
                self.save_edit.text())
            self.path_hint.setText(_path_hint)
            self.path_hint.setProperty(
                "warn", "false" if _path_ok else "true")
            self.path_hint.style().unpolish(self.path_hint)
            self.path_hint.style().polish(self.path_hint)
            self._set_summary_rows(
                self.summary_values, self.summary_placeholder,
                wizard_summary_rows(
                    self.link_edit.text(), self.save_edit.text(),
                    self.segments_slider.value()))
            _valid = self._valid_steps()
            for _i, _pill in enumerate(self.step_pills):
                if _i == self._step:
                    _state = "current"
                elif _i < self._step and _valid[_i]:
                    _state = "done"
                else:
                    _state = "todo"
                _pill.setProperty("state", _state)
                _pill.setEnabled(
                    not self._running
                    and wizard_can_go(self._step, _i, _valid,
                                      running=self._running))
                _pill.style().unpolish(_pill)
                _pill.style().polish(_pill)
            self.prev_button.setVisible(self._step > 0)
            self.prev_button.setEnabled(not self._running)
            self.next_button.setVisible(self._step < 3)
            self.next_button.setEnabled(
                not self._running and bool(_valid[self._step]))
            self.start_button.setVisible(self._step >= 3)
            self.start_button.setEnabled(
                not self._running and all(_valid[:3]))

        def _on_segments_changed(self, value):
            self.segments_value.setText(fa_digits(value))
            self._refresh_wizard()

        def _on_paste_link(self):
            try:
                _text = QApplication.clipboard().text()
            except Exception:
                _text = ""
            if _text:
                self.link_edit.setText(_text.strip())
                self.link_edit.setFocus()

        def _append_log(self, line):
            _text = log_line_for_display(line)
            self.log_view.appendPlainText(_text)
            # جهت هر بلوک تازه صریحاً چپ‌به‌راست و ترازش چپ
            # می‌شود؛ نشانه‌های LRM/LRI به‌تنهایی در Qt واقعی
            # کافی نبودند و بلوک فارسی راست‌به‌چپ می‌ماند و
            # براکت زمان می‌رفت سمت راست خط.
            _doc = self.log_view.document()
            _fmt = QTextBlockFormat()
            _fmt.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
            _fmt.setAlignment(Qt.AlignmentFlag.AlignLeft)
            _block = _doc.lastBlock()
            for _ in range(_text.count("\n") + 1):
                if not _block.isValid():
                    break
                _cursor = QTextCursor(_block)
                _cursor.setBlockFormat(_fmt)
                _block = _block.previous()
            _sb = self.log_view.verticalScrollBar()
            _sb.setValue(_sb.maximum())

        def _on_browse(self):
            path, _ = QFileDialog.getSaveFileName(
                self, "مسیر ذخیره",
                self.save_edit.text()
                or os.path.join(os.getcwd(), "lecture1.mp4"),
                "MP4 (*.mp4);;همهٔ فایل‌ها (*)")
            if path:
                self.save_edit.setText(path)

        # ---------- نمایش/پنهان‌کردن کارت ویزارد ----------

        def _fade_overlay(self, show, done=None):
            """محو/ظاهر شدن نرم کارت ویزارد؛ اگر انیمیشن نشد،
            همان لحظه انجام می‌شود و کار نمی‌خوابد."""
            try:
                _effect = QGraphicsOpacityEffect(self.overlay)
                self.overlay.setGraphicsEffect(_effect)
                _anim = QPropertyAnimation(
                    _effect, b"opacity", self)
                _anim.setDuration(260)
                _anim.setEasingCurve(QEasingCurve.Type.OutCubic)
                if show:
                    self.overlay.setVisible(True)
                    _anim.setStartValue(0.0)
                    _anim.setEndValue(1.0)
                else:
                    _anim.setStartValue(1.0)
                    _anim.setEndValue(0.0)

                def _finished():
                    if not show:
                        self.overlay.setVisible(False)
                    self.overlay.setGraphicsEffect(None)
                    if done is not None:
                        done()

                _anim.finished.connect(_finished)
                self._fade_anim = _anim
                _anim.start()
            except Exception:
                self.overlay.setVisible(show)
                if done is not None:
                    done()

        def _reveal_main_ui(self):
            """کارت ویزارد محو و بلور برداشته می‌شود تا رابط اصلی
            واضح دیده شود."""
            self._blur.setEnabled(False)
            self._fade_overlay(False)

        def _show_wizard(self):
            self.lo_card.setVisible(False)
            self.final_card.setVisible(False)
            self.wizard_card.setVisible(True)
            self._blur.setEnabled(True)
            self._fade_overlay(True)

        def _show_final_card(self, title, body):
            """نتیجهٔ پایان به‌صورت کارت وسط پنجرهٔ اصلی روی
            رابط بلورشده؛ پنجرهٔ جداگانه‌ای باز نمی‌شود."""
            self.final_title_label.setText(title)
            _lines = [ln for ln in str(body).splitlines() if ln]
            self.final_path_label.setText(
                _lines[-1] if len(_lines) > 1 else "")
            self.wizard_card.setVisible(False)
            self.lo_card.setVisible(False)
            self.final_card.setVisible(True)
            self._blur.setEnabled(True)
            self._fade_overlay(True)

        def _on_final_close(self):
            """بستن کارت نتیجه و برگشت به رابط اصلی واضح."""
            self.final_card.setVisible(False)
            self.wizard_card.setVisible(True)
            self._reveal_main_ui()

        # ---------- شروع/توقف/پایان ----------

        def _on_start(self):
            link = self.link_edit.text().strip()
            _ok, _hint, _warn = validate_wizard_link(link)
            if not _ok:
                self._goto_step(0)
                return
            if _warn:
                self._append_log(f"هشدار: {_warn}")
            _path_ok, _path_hint, _final = validate_save_path(
                self.save_edit.text())
            if not _path_ok:
                self._goto_step(1)
                return
            try:
                stem = path_to_stem(_final)
                ensure_parent_dir(stem)
            except Exception as e:
                QMessageBox.warning(
                    self, "مسیر ذخیره نامعتبر",
                    f"نمی‌شود پوشهٔ ذخیره را ساخت: {e}")
                return
            self.current_stem = stem
            self._stop_requested = False
            self._running = True
            self._reset_download_bar()
            self._build_percent_max = 0
            self._stats_state = {}
            self._speed_tracker.reset()
            self.stop_button.setText("توقف")
            segments = self.segments_slider.value()
            self._set_inputs_locked(True)
            self.start_button.setEnabled(False)
            self.another_button.setVisible(False)
            self.stop_button.setEnabled(True)
            self.build_bar.setValue(0)
            self.elapsed_label.setText("زمان گذشته: —")
            self.size_label.setText("حجم دانلودشده: —")
            self.speed_label.setText("سرعت دانلود: —")
            self.segments_label.setText("سگمنت‌ها: —")
            self._set_summary_rows(
                self.background_summary_values,
                self.background_summary_placeholder,
                wizard_summary_rows(link, _final, segments))
            self.status_label.setText("در حال اتصال به سرور…")
            self._refresh_wizard()
            self._reveal_main_ui()
            if segments == 1:
                self._append_log(
                    "شروع دانلود — حالت تک‌اتصالی (بدون موازی‌سازی)")
            else:
                self._append_log(
                    f"شروع دانلود — حالت موازی {segments} سگمنت")
            self._append_log(f"شروع دانلود — ذخیره در: {stem}.mp4")
            self.thread = RecorderThread(
                link, stem, RECORDER_PATH,
                popen_factory=self.popen_factory,
                segments=segments)
            self.thread.line_received.connect(self._append_log)
            self.thread.progress_received.connect(self._on_progress)
            self.thread.need_link_received.connect(
                self._on_need_link)
            self.thread.need_libreoffice_received.connect(
                self._on_need_libreoffice)
            self.thread.finished_with_code.connect(self._on_finished)
            self.thread.start()

        def _set_download_target(self, pct):
            """هدف نوار دانلود را جلو می‌برد (هرگز عقب نه) و
            تایمر حرکت نرم را روشن می‌کند."""
            _pct = max(0, min(100, int(pct or 0)))
            self._download_percent_target = max(
                self._download_percent_target, _pct)
            self._download_percent_max = max(
                self._download_percent_max, _pct)
            if (self._download_percent_shown
                    < self._download_percent_target
                    and not self._download_smooth_timer.isActive()):
                self._download_smooth_timer.start()

        def _tick_download_bar(self):
            self._download_percent_shown = smooth_percent_step(
                self._download_percent_shown,
                self._download_percent_target, max_step=1)
            self.download_bar.setValue(
                self._download_percent_shown)
            if (self._download_percent_shown
                    >= self._download_percent_target):
                self._download_smooth_timer.stop()

        def _reset_download_bar(self):
            self._download_smooth_timer.stop()
            self._download_percent_shown = 0
            self._download_percent_target = 0
            self._download_percent_max = 0
            self.download_bar.setValue(0)

        def _on_progress(self, data):
            # حجم دانلودشده و زمان گذشته در فاز ساخت صفر نمی‌شوند:
            # حجم روی مقدار نهایی می‌ماند و زمان از شروع اجرا ادامه
            # پیدا می‌کند. سرعت دانلود از پنجرهٔ لغزان حجم می‌آید.
            _nbytes, _elapsed = merge_progress_stats(
                self._stats_state, data)
            self.elapsed_label.setText(
                f"زمان گذشته: {fmt_duration(_elapsed)}")
            self.size_label.setText(
                f"حجم دانلودشده: {_nbytes / (1024 * 1024):.1f} "
                f"مگابایت")
            if data.get("phase") == "build":
                self.speed_label.setText("سرعت دانلود: —")
                # فاز دانلود تمام شده؛ نوار دانلود ۱۰۰٪.
                self._set_download_target(100)
                try:
                    _pct = int(float(data.get("build_percent") or 0))
                except (TypeError, ValueError):
                    _pct = 0
                _pct = max(self._build_percent_max,
                           max(0, min(100, _pct)))
                self._build_percent_max = _pct
                self.build_bar.setValue(_pct)
                self.status_label.setText(
                    "در حال ساختن فایل نهایی…" if _pct < 100
                    else "فایل نهایی ساخته و بررسی شد.")
                return
            _speed = self._speed_tracker.add(
                time.monotonic(), _nbytes)
            self.speed_label.setText(
                "سرعت دانلود: %s" % format_speed_fa(_speed))
            try:
                _frac = float(data.get("download_fraction") or 0.0)
            except (TypeError, ValueError):
                _frac = 0.0
            _pct = int(max(0.0, min(1.0, _frac)) * 100)
            self._set_download_target(_pct)
            frames = int(data.get("binary_frames") or 0)
            stage = str(data.get("stage") or "")
            _segs = data.get("segments")
            _seg_txt = ""
            if isinstance(_segs, list) and _segs:
                _done_n = data.get("segments_done")
                if _done_n is None:
                    _done_n = sum(1 for _s in _segs if _s.get("done"))
                self.segments_label.setText(
                    f"سگمنت‌ها: {_done_n}/{len(_segs)} تمام")
                _seg_txt = f" | سگمنت‌ها: {_done_n}/{len(_segs)} تمام"
            self.status_label.setText(
                f"در حال دانلود… {STAGE_FA.get(stage, stage)} "
                f"({frames} فریم باینری){_seg_txt}")

        def _on_stop(self):
            if self.thread is None:
                return
            if self._stop_requested:
                self._append_log(
                    "خاتمهٔ اجباری recorder (توقف دوم) — فایل نهایی "
                    "ساخته نمی‌شود؛ فایل‌های خام برای --rebuild "
                    "می‌مانند.")
                self.stop_button.setEnabled(False)
                self.thread.force_stop()
                return
            self._stop_requested = True
            self.thread.request_stop()
            self.stop_button.setText("خاتمهٔ اجباری")
            self.status_label.setText(
                "در حال ساختن فایل نهایی از دانلودشده‌ها…")
            self._append_log(
                "توقف درخواست شد — recorder دارد از دانلودشده‌ها "
                "فایل نهایی می‌سازد؛ این مرحله ممکن است چند دقیقه "
                "طول بکشد. برای خاتمهٔ اجباری، دکمهٔ توقف را دوباره "
                "بزن.")
            self._stop_timer = QTimer.singleShot(
                STOP_FORCE_TIMEOUT_SECONDS * 1000, self._force_stop)

        def _force_stop(self):
            if self.thread is not None and self.thread.isRunning():
                self._append_log(
                    f"recorder بعد از "
                    f"{STOP_FORCE_TIMEOUT_SECONDS // 60} دقیقه هنوز "
                    f"تمام نشده — خاتمهٔ اجباری.")
                self.thread.force_stop()

        def _set_inputs_locked(self, locked):
            """بعد از شروع، لینک/مسیر/اسلایدر و ناوبری ویزارد قفل
            می‌شوند تا وسط دانلود عوض نشوند؛ توقف همیشه فعال
            می‌ماند. قفل از ظاهر ورودی‌ها معلوم است (تیره و
            کم‌رنگ، اسلایدر هم به همان تیرگی فیلد لینک)."""
            for _w in (self.link_edit, self.save_edit,
                       self.browse_button, self.segments_slider,
                       self.prev_button, self.next_button):
                _w.setEnabled(not locked)
            for _pill in self.step_pills:
                _pill.setEnabled(not locked)

        def _on_need_libreoffice(self, payload):
            _mb = (int((payload or {}).get("size") or 0)) / 1048576
            self.status_label.setText(
                "برای اسلایدهای پاورپوینت دانلود لازم است.")
            self.lo_text_label.setText(
                "این کلاس اسلاید پاورپوینت دارد. برای نمایش آن‌ها "
                "باید بخش LibreOffice (حدود %.0f مگابایت) فقط همین "
                "یک بار دانلود شود و در پوشهٔ دادهٔ برنامه می‌ماند؛ "
                "دفعات بعد دوباره دانلود نمی‌شود." % _mb)
            self.lo_status_label.setText("")
            self.lo_bar.setValue(0)
            self.lo_bar.setVisible(False)
            self.lo_download_button.setText("دانلود")
            self.lo_download_button.setVisible(True)
            self.lo_download_button.setEnabled(True)
            self.lo_skip_button.setVisible(True)
            self.lo_skip_button.setEnabled(True)
            self.lo_cancel_button.setVisible(False)
            self.wizard_card.setVisible(False)
            self.final_card.setVisible(False)
            self.lo_card.setVisible(True)
            self._blur.setEnabled(True)
            self._fade_overlay(True)

        def _lo_finish(self, answer):
            self.lo_card.setVisible(False)
            self._reveal_main_ui()
            if self.thread is not None:
                self.thread.send_libreoffice_response(answer)
            self.status_label.setText(
                "ساخت فایل ادامه دارد…" if answer == "LO_READY"
                else "بدون اسلاید پاورپوینت ادامه می‌دهم…")

        def _on_lo_skip(self):
            self._append_log(
                "بدون بخش پاورپوینت ادامه داده شد؛ اسلایدهای PPTX "
                "در فایل نهایی نمی‌آیند.")
            self._lo_finish("LO_SKIP")

        def _on_lo_cancel(self):
            if self._lo_thread is not None:
                self._lo_thread.cancelled = True
            self.lo_status_label.setText("در حال لغو دانلود…")

        def _on_lo_download(self):
            self.lo_download_button.setEnabled(False)
            self.lo_skip_button.setEnabled(False)
            self.lo_cancel_button.setVisible(True)
            self.lo_bar.setVisible(True)
            self.lo_bar.setValue(0)
            self.lo_status_label.setText("در حال دانلود…")
            self._lo_thread = LibreOfficeDownloadThread()
            self._lo_thread.progress.connect(self._on_lo_progress)
            self._lo_thread.done.connect(self._on_lo_done)
            self._lo_thread.start()

        def _on_lo_progress(self, done, total, speed):
            if total:
                self.lo_bar.setValue(min(100, int(done * 100 / total)))
            self.lo_status_label.setText(
                "دانلودشده: %.0f از %.0f مگابایت — سرعت %.1f "
                "مگابایت بر ثانیه" % (done / 1048576,
                                       (total or done) / 1048576,
                                       speed / 1048576))

        def _on_lo_done(self, ok, error):
            self.lo_cancel_button.setVisible(False)
            if ok:
                self.lo_bar.setValue(100)
                self._append_log("بخش پاورپوینت دانلود و آماده شد.")
                self._lo_finish("LO_READY")
                return
            self.lo_status_label.setText(
                "دانلود نشد: %s\nمی‌توانی دوباره تلاش کنی یا بدون "
                "اسلاید ادامه بدهی." % error)
            self.lo_download_button.setText("تلاش دوباره")
            self.lo_download_button.setEnabled(True)
            self.lo_skip_button.setEnabled(True)
            self._append_log("دانلود بخش پاورپوینت نشد: %s" % error)

        def _on_need_link(self, payload):
            """پنجرهٔ لینک تازه: توضیح مشکل، ورودی لینک تازهٔ همان
            کلاس، یا ساخت با دانلودشده‌ها. بدون سقف تعداد."""
            self.status_label.setText(
                "دانلود به مشکل خورد — لینک تازه لازم است.")
            self._append_log(need_link_dialog_text(payload))
            _dlg = QDialog(self)
            _dlg.setWindowTitle("لینک تازه لازم است")
            _dlg.setMinimumWidth(560)
            _layout = QVBoxLayout(_dlg)
            _layout.setContentsMargins(18, 16, 18, 18)
            _layout.setSpacing(12)
            _text = QLabel(need_link_dialog_text(payload))
            _text.setWordWrap(True)
            _layout.addWidget(_text)
            _edit = QLineEdit()
            _edit.setPlaceholderText(
                "https://vc11.sbu.ac.ir/<id>/?session=...")
            _edit.setLayoutDirection(
                Qt.LayoutDirection.LeftToRight)
            _edit.setAlignment(Qt.AlignmentFlag.AlignLeft)
            _layout.addWidget(_edit)
            _warn = QLabel("")
            _warn.setWordWrap(True)
            _layout.addWidget(_warn)
            _row = QHBoxLayout()
            _row.setSpacing(12)
            _continue = QPushButton("ادامه با لینک جدید")
            _continue.setObjectName("startButton")
            _build = QPushButton(
                "همین‌قدر کافی است، فایل را بساز")
            _row.addWidget(_continue, 1)
            _row.addWidget(_build)
            _layout.addLayout(_row)
            _answer = {"text": "BUILD"}

            def _on_continue():
                _ok, _msg = validate_new_link(
                    _edit.text(), self.link_edit.text())
                if not _ok:
                    _warn.setText(_msg)
                    return
                _answer["text"] = _edit.text().strip()
                _dlg.accept()

            _continue.clicked.connect(_on_continue)
            _build.clicked.connect(_dlg.reject)
            _dlg.exec()
            if self.thread is not None:
                self.thread.send_link_response(_answer["text"])
            self.status_label.setText(
                "ادامه با لینک تازه…" if _answer["text"] != "BUILD"
                else "ساخت فایل با دانلودشده‌ها…")

        def _notify_finished(self, summary, stopped_by_user=False):
            """اعلان دسکتاپ پایان کل کار، در کنار پنجرهٔ خلاصهٔ
            نهایی (نه به‌جای آن): اگر پنجره پشت بقیه باشد، حسین از
            تمام‌شدن کار خبردار می‌شود. عنوان اعلان ConnectDL
            است. نبود tray/notify هیچ‌وقت خطا
            نمی‌دهد."""
            _title, _body = finish_notification_text(
                summary, stopped_by_user=stopped_by_user)
            _tray = None
            try:
                if QSystemTrayIcon.isSystemTrayAvailable():
                    if self._tray is None:
                        self._tray = QSystemTrayIcon(self)
                        try:
                            _icon = bundled_app_icon()
                            self._tray.setIcon(
                                _icon if _icon is not None else
                                self.style().standardIcon(
                                    QStyle.StandardPixmap
                                    .SP_ComputerIcon))
                        except Exception:
                            pass
                        self._tray.show()
                    _tray = self._tray
            except Exception:
                _tray = None
            send_desktop_notification(
                _title, _body, tray=_tray,
                icon_path=bundled_icon_temp_path())

        def _on_another(self):
            """«دانلود کلاس دیگر»: بلور و کارت ویزارد برمی‌گردند؛
            مسیر ذخیره و تعداد بخش‌ها می‌مانند، لینک خالی می‌شود."""
            self.link_edit.clear()
            self._reset_download_bar()
            self.build_bar.setValue(0)
            self._build_percent_max = 0
            self._stats_state = {}
            self._speed_tracker.reset()
            self.elapsed_label.setText("زمان گذشته: —")
            self.size_label.setText("حجم دانلودشده: —")
            self.speed_label.setText("سرعت دانلود: —")
            self.segments_label.setText("سگمنت‌ها: —")
            self._set_summary_rows(
                self.background_summary_values,
                self.background_summary_placeholder, None)
            self.status_label.setText(
                "آماده — لینک کلاس را در کارت وسط پنجره بده.")
            self.another_button.setVisible(False)
            self._step = 0
            self.pages.setCurrentIndex(0)
            self._refresh_wizard()
            self._show_wizard()
            QTimer.singleShot(0, self.link_edit.setFocus)

        def _on_finished(self, code):
            self._running = False
            self.stop_button.setEnabled(False)
            self.stop_button.setText("توقف")
            self.speed_label.setText("سرعت دانلود: —")
            self._set_inputs_locked(False)
            stem = self.current_stem or "lecture1"
            _was_stopped = bool(self._stop_requested or code == 130)
            self._stop_requested = False
            summ = result_summary(stem, stopped_by_user=_was_stopped)
            _msg = "\n".join(summ["lines"])
            _mp4 = summ.get("mp4_path")
            if _mp4:
                size_mb, duration = mp4_info(_mp4)
                if size_mb is not None:
                    _msg += f"\nحجم: {size_mb:.1f} مگابایت"
                if duration is not None \
                        and summ.get("duration_seconds") is None:
                    _msg += f"\nمدت: {fmt_duration(duration)}"
                # فایل ساخته و بررسی شده است.
                self._build_percent_max = 100
                self.build_bar.setValue(100)
            self._append_log(_msg)
            _clean = cleanup_after_run(
                stem,
                final_mp4_paths=([_mp4] if _mp4 else None))
            if _clean is not None:
                self._append_log(_clean["line"])
            _missing = (summ.get("missing_seconds") or 0) > 10
            _complete = (summ["status"] == "muxed"
                         and not summ.get("partial")
                         and not _missing)
            if _mp4 or _complete:
                self._set_download_target(100)
            self.another_button.setVisible(True)
            self._refresh_wizard()
            # اعلان دسکتاپ + کارت سادهٔ نتیجه داخل پنجرهٔ اصلی.
            # جزئیات کامل همین بالا در لاگ نوشته شد
            # (_append_log)؛ کارت فقط ساخته‌شدن فایل و مسیرش را
            # می‌گوید و هیچ پنجرهٔ جداگانه‌ای باز نمی‌شود.
            self._notify_finished(summ,
                                  stopped_by_user=_was_stopped)
            _card_title, _card_body = final_card_text(
                summ, stopped_by_user=_was_stopped)
            self.status_label.setText(
                "فایل نهایی ساخته شد." if _mp4
                else "فایل نهایی ساخته نشد — لاگ را ببین.")
            self._show_final_card(_card_title, _card_body)
def gui_main(argv=None):
    """رابط گرافیکی را باز می‌کند. اگر PyQt6 نصب نباشد، دستور نصب
    را به فارسی چاپ می‌کند و با کد 2 خارج می‌شود."""
    if not PYQT6_AVAILABLE:
        print("PyQt6 نصب نیست — برای رابط گرافیکی اول آن را نصب کن:")
        print("  Arch Linux:    sudo pacman -S python-pyqt6")
        print("  pip:           pip install PyQt6")
        print("  Debian/Ubuntu: sudo apt install python3-pyqt6")
        print("یا با --cli از نسخه ترمینالی استفاده کن:")
        print("  python3 app.py --cli")
        return 2
    # Frozen onefile: point Qt at the bundled platform plugins
    # explicitly (qwindows.dll). Offscreen CI never exercised
    # this; on clean Win7 a plugin load failure aborts silently.
    try:
        _roots = [r for r in (getattr(sys, "_MEIPASS", None),
                 os.path.dirname(os.path.abspath(sys.executable))) if r]
        for _root in _roots:
            _qt_rels = ((os.path.join("PyQt5", "Qt5", "plugins"),
                         os.path.join("PyQt5", "Qt", "plugins"))
                        if PYQT_VERSION == 5 else
                        (os.path.join("PyQt6", "Qt6", "plugins"),))
            for _rel in _qt_rels + ("plugins",):
                _plug = os.path.join(_root, _rel)
                _plat = os.path.join(_plug, "platforms")
                if os.path.isdir(_plat):
                    os.environ.setdefault(
                        "QT_QPA_PLATFORM_PLUGIN_PATH", _plat)
                    os.environ.setdefault("QT_PLUGIN_PATH", _plug)
                    _startup_log("Qt plugin path %s files=%r" % (
                        _plat, sorted(os.listdir(_plat))))
                    break
    except Exception as _e:
        _startup_log("Qt plugin path setup failed: %r" % (_e,))
    _startup_log("creating QApplication platform=%s" % (
        os.environ.get("QT_QPA_PLATFORM") or "(default windows)"))
    app = QApplication(argv if argv is not None else sys.argv)
    _startup_log("QApplication created")
    app.setApplicationName(APP_NAME)
    # لوگوی برنامه روی خود برنامه و پنجرهٔ اصلی تنظیم می‌شود تا
    # در تسک‌بار/داک همان لوگو دیده شود.
    _icon = bundled_app_icon()
    if _icon is not None:
        app.setWindowIcon(_icon)
    # فونت وزیرمتن داخل خود برنامه است؛ قبل از ساختن پنجره ثبت
    # می‌شود تا همهٔ نوشته‌ها روی هر سیستمی یک شکل دیده شوند.
    _font_family, _font_line = register_bundled_fonts()
    print(with_log_timestamp(_font_line))
    try:
        app.setFont(QFont(_font_family or "Vazirmatn", 10))
    except Exception:
        pass
    try:
        app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    except Exception:
        pass
    def _hook(_t, _v, _tb):
        try:
            import traceback as _tr
            with open(os.path.join(os.getcwd(), "connectdl-error.log"),
                      "a", encoding="utf-8", errors="replace") as _f:
                _tr.print_exception(_t, _v, _tb, file=_f)
        except Exception:
            pass
        try:
            print(with_log_timestamp(
                f"خطای پیش‌بینی‌نشده: {_v} — برنامه ادامه می‌دهد؛ "
                "جزئیات در connectdl-error.log است."))
        except Exception:
            pass
    sys.excepthook = _hook
    _startup_log('constructing main window')
    win = RecorderWindow()
    _startup_log('showing main window')
    win.show()
    _startup_log('main window shown')
    QTimer.singleShot(0, win._refresh_layout_deep)
    _rc = app.exec() if hasattr(app, 'exec') else app.exec_()
    _startup_log('event loop exited rc=%s' % (_rc,))
    return _rc


def main(argv=None):
    """پیش‌فرض: رابط گرافیکی؛ با --cli: رابط ترمینالی اجرای قبلی.
    با --keep-intermediates در --cli، فایل‌های موقت بعد از ضبط نگه
    داشته می‌شوند (برای عیب‌یابی)."""
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == "--selftest":
        # CI smoke test: import everything the recorder needs and
        # run its --help, writing result to selftest.txt. Never
        # raises, so a frozen windowed exe shows no error dialog
        # that would hang CI; exit code carries pass/fail.
        try:
            import wave  # noqa: F401  (the module missing in v0.1.0)
            # Persian log line must survive a cp1252 locale
            # (CI runs this with PYTHONIOENCODING=cp1252).
            print("ConnectDL \u0646\u0633\u062e\u0647 0.1.0 \u2014 \u0634\u0631\u0648\u0639", flush=True)
            import runpy
            _sink = open(os.path.join(os.getcwd(), "selftest-help.txt"),
                         "w", encoding="utf-8", errors="replace")
            sys.stdout = _sink
            sys.stderr = _sink
            sys.argv = [RECORDER_PATH, "--help"]
            try:
                runpy.run_path(RECORDER_PATH, run_name="__main__")
            except SystemExit as _e:
                if int(_e.code or 0) != 0:
                    raise RuntimeError("recorder --help exit %s" % _e.code)
            _checks = []
            # bundled CA must verify real TLS (frozen Windows had
            # CERTIFICATE_VERIFY_FAILED: no local issuer store)
            import ssl as _ssl, socket as _socket
            try:
                import certifi as _certifi
                _cafile = _certifi.where()
            except Exception as _ce:
                raise RuntimeError("certifi missing in bundle: %r" % (_ce,))
            if not _cafile or not os.path.isfile(_cafile):
                raise RuntimeError("certifi CA bundle not found: %r" % (_cafile,))
            _ctx = _ssl.create_default_context(cafile=_cafile)
            _tls_ok = False
            for _host in ("vc11.sbu.ac.ir", "example.com"):
                try:
                    with _socket.create_connection((_host, 443), timeout=20) as _raw:
                        with _ctx.wrap_socket(_raw, server_hostname=_host) as _tls:
                            if not _tls.getpeercert():
                                raise RuntimeError("TLS peer cert empty")
                    _tls_ok = True
                    break
                except _ssl.SSLCertVerificationError:
                    raise  # bundled CA broken: fail build
                except OSError:
                    continue  # host unreachable from CI: try next
            if not _tls_ok:
                raise RuntimeError("TLS handshake failed for all hosts")
            _checks.append("tls-ca-ok")
            # bundled tools must be discoverable inside frozen exe
            if getattr(sys, "frozen", False):
                for _tool in ("ffmpeg", "ffprobe"):
                    _tp = bundled_tool_path(_tool)
                    if not _tp:
                        raise RuntimeError("bundled %s not found" % _tool)
                    _checks.append("%s=%s" % (_tool, _tp))
                _ff = subprocess.run([bundled_tool_path("ffmpeg"), "-version"],
                    capture_output=True, text=True, encoding="utf-8",
                    errors="replace", timeout=60, **_no_window_kwargs())
                if _ff.returncode != 0 or "ffmpeg version" not in (_ff.stdout or ""):
                    raise RuntimeError("bundled ffmpeg -version failed")
                _checks.append("ffmpeg-version-ok")
                # LibreOffice must NOT be inside the exe anymore
                if os.path.isdir(os.path.join(_MEIPASS or "", "libreoffice")):
                    raise RuntimeError("LibreOffice still bundled in exe")
                _checks.append("lo-not-bundled-ok")
                _m = lo_manifest()
                if not _m or not _m.get("sha256"):
                    raise RuntimeError("lo-bundle.json manifest missing in exe")
                _checks.append("lo-manifest-ok version=%s size=%s" % (
                    _m.get("version"), _m.get("size")))
            # on-demand mechanism: CI passes the real LO zip as a
            # local file; download+hash+extract+convert must work
            _test_zip = os.environ.get("CONNECTDL_LO_TEST_ZIP")
            if _test_zip:
                import hashlib as _hl
                _data = open(_test_zip, "rb").read()
                _tm = dict(lo_manifest() or {})
                _tm.update({"sha256": _hl.sha256(_data).hexdigest(),
                            "size": len(_data),
                            "version": _tm.get("version") or "test"})
                os.environ["CONNECTDL_LO_URL"] = \
                    "file:///" + os.path.abspath(_test_zip).replace("\\", "/")
                _so = download_libreoffice(manifest=_tm)
                if not _so or not os.path.isfile(_so):
                    raise RuntimeError("on-demand LO download failed")
                if lo_cached_soffice(_tm) != _so:
                    raise RuntimeError("on-demand LO cache reuse failed")
                _checks.append("lo-ondemand-ok soffice=%s" % _so)
                _pptx = os.environ.get("CONNECTDL_LO_TEST_PPTX")
                if _pptx:
                    _outdir = os.path.join(os.getcwd(), "lo-convert-out")
                    os.makedirs(_outdir, exist_ok=True)
                    _profile = os.path.join(os.getcwd(), "lo-profile-test")
                    _r = subprocess.run(
                        [_so, "--headless", "--norestore",
                         "-env:UserInstallation=file:///" +
                         _profile.replace("\\", "/"),
                         "--convert-to", "pdf", "--outdir", _outdir,
                         os.path.abspath(_pptx)],
                        capture_output=True, text=True, encoding="utf-8",
                        errors="replace", timeout=240,
                        **_no_window_kwargs())
                    _pdf = os.path.join(
                        _outdir,
                        os.path.splitext(os.path.basename(_pptx))[0] + ".pdf")
                    if _r.returncode != 0 or not os.path.isfile(_pdf):
                        raise RuntimeError(
                            "downloaded LO PPTX convert failed rc=%s %s"
                            % (_r.returncode, (_r.stderr or "")[:300]))
                    _checks.append("lo-convert-ok")
            # invalid link: Persian error, exit 2, no traceback
            _cmd = ([sys.executable, "--recorder"] if getattr(sys, "frozen", False)
                    else [sys.executable, "-u", os.path.abspath(__file__), "--recorder"])
            _bad = subprocess.run(_cmd + ["not-a-link", "-o",
                    os.path.join(os.getcwd(), "selftest-bad")],
                capture_output=True, text=True, encoding="utf-8",
                errors="replace", timeout=120, env=_recorder_env(), **_no_window_kwargs())
            _out = (_bad.stdout or "") + (_bad.stderr or "")
            if _bad.returncode != 2 or "Traceback" in _out or "\u062e\u0637\u0627" not in _out:
                raise RuntimeError("invalid-link path bad rc=%s out=%r" % (_bad.returncode, _out[:400]))
            _checks.append("invalid-link-persian-ok")
            # graceful Stop: spawn stub child, trigger the same
            # stop-file mechanism the GUI Stop button uses, assert
            # it exits 130 with the graceful marker (Windows
            # SIGINT-to-child does not work; this proves the fix)
            _sf = make_stop_file()
            _marker = os.path.join(os.getcwd(), "selftest-stop.txt")
            _ready = os.path.join(os.getcwd(), "selftest-stop-ready.txt")
            for _p in (_marker, _ready):
                _remove_stop_file(_p)
            _env = _recorder_env(_sf)
            _env["CONNECTDL_STOP_MARKER"] = _marker
            _env["CONNECTDL_STOP_READY"] = _ready
            _stub_cmd = ([sys.executable, "--stop-stub"]
                         if getattr(sys, "frozen", False) else
                         [sys.executable, "-u",
                          os.path.abspath(__file__), "--stop-stub"])
            _stub = subprocess.Popen(_stub_cmd, env=_env,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **_no_window_kwargs())
            _deadline = time.time() + 90
            while time.time() < _deadline and not os.path.isfile(_ready):
                if _stub.poll() is not None:
                    break
                time.sleep(0.25)
            if not os.path.isfile(_ready):
                _stub.kill()
                raise RuntimeError("stop stub never became ready")
            if not request_stop_file(_sf):
                _stub.kill()
                raise RuntimeError("could not create stop file")
            try:
                _rc = _stub.wait(timeout=30)
            except Exception:
                _stub.kill()
                raise RuntimeError("stop stub ignored stop file")
            _m = ""
            try:
                with open(_marker, encoding="utf-8") as _f:
                    _m = _f.read()
            except Exception:
                pass
            _remove_stop_file(_sf)
            if _rc != 130 or "graceful-stop-ok" not in _m:
                raise RuntimeError(
                    "graceful stop failed rc=%s marker=%r" % (_rc, _m))
            _checks.append("stop-graceful-ok")
            # GUI construct + screenshot (offscreen in CI)
            if PYQT6_AVAILABLE:
                os.environ.pop("QT_QPA_PLATFORM", None) if os.environ.get("CONNECTDL_REAL_QT_PLATFORM") else os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
                _startup_log('creating QApplication (selftest) platform=%s' % (os.environ.get('QT_QPA_PLATFORM') or '(default windows)'))
                _app = QApplication.instance() or QApplication([])
                _startup_log('QApplication created')
                _fam, _line = register_bundled_fonts()
                _app.setFont(QFont(_fam or "Vazirmatn", 10))
                _win = RecorderWindow(); _win.show()
                _win._refresh_layout_deep(); _app.processEvents()
                _shot = os.path.join(os.getcwd(), "selftest-gui.png")
                if not _win.grab().save(_shot) or os.path.getsize(_shot) < 1000:
                    raise RuntimeError("GUI screenshot failed")
                _checks.append("gui-window-ok font=%s" % (_fam or "system"))
                _win.close()
            for _d in (os.getcwd(), os.path.dirname(os.path.abspath(sys.executable))):
                try:
                    with open(os.path.join(_d, "selftest.txt"), "w", encoding="utf-8") as _f:
                        _f.write("OK ConnectDL \u0646\u0633\u062e\u0647 0.1.0 \u2014 \u0634\u0631\u0648\u0639 " + " ".join(_checks) + "\n")
                except Exception:
                    pass
            return 0
        except BaseException as _e:  # noqa: BLE001
            try:
                for _d in (os.getcwd(), os.path.dirname(os.path.abspath(sys.executable))):
                    try:
                        with open(os.path.join(_d, "selftest.txt"), "w", encoding="utf-8", errors="replace") as _f:
                            _f.write("FAIL %r\n" % (_e,))
                    except Exception:
                        pass
            except Exception:
                pass
            return 1
    if argv and argv[0] == "--stop-stub":
        # CI stub: waits for the stop file exactly like the
        # recorder watcher, then exits 130 with a marker.
        _ready = os.environ.get("CONNECTDL_STOP_READY")
        if _ready:
            try:
                with open(_ready, "w", encoding="utf-8") as _f:
                    _f.write("ready\n")
            except Exception:
                pass
        _sf = os.environ.get("CONNECTDL_STOP_FILE") or ""
        _deadline = time.time() + 180
        while time.time() < _deadline:
            if _sf and os.path.isfile(_sf):
                _marker = os.environ.get("CONNECTDL_STOP_MARKER")
                if _marker:
                    with open(_marker, "w", encoding="utf-8") as _f:
                        _f.write("graceful-stop-ok\n")
                return 130
            time.sleep(0.2)
        return 1
    if argv and argv[0] == "--recorder":
        # Frozen windowed exe has no console: stdout/stderr may be
        # None and any print (e.g. argparse --help) would crash.
        for _name in ("stdout", "stderr"):
            if getattr(sys, _name, None) is None:
                try:
                    setattr(sys, _name, open(os.devnull, "w", encoding="utf-8", errors="replace"))
                except Exception:
                    pass
        import runpy
        sys.argv = [RECORDER_PATH] + argv[1:]
        try:
            runpy.run_path(RECORDER_PATH, run_name="__main__")
        except SystemExit as _e:
            return int(_e.code or 0)
        except KeyboardInterrupt:
            return 130
        except BaseException as _e:  # no PyInstaller dialog/traceback
            try:
                print(with_log_timestamp(
                    f"خطا: {_e} — دانلود انجام نشد؛ لینک تازه بگیر و دوباره تلاش کن."),
                    flush=True)
            except Exception:
                pass
            return 1
        return 0
    if "--cli" in argv:
        return cli_main(argv)
    return gui_main(argv)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except BaseException as _e:
        try:
            import traceback as _tb2
            _startup_log('FATAL ' + ''.join(_tb2.format_exception(type(_e), _e, _e.__traceback__)))
        except Exception:
            pass
        try:
            print(f"خطا: {_e} — برنامه بسته شد؛ دوباره اجرا کن.", flush=True)
        except Exception:
            pass
        sys.exit(1)
