#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
ConnectDL (ac-recorder.py) — نسخه 0.1.0
دانلودکنندهٔ کلاس ادوبی کانکت برای ضبط‌های Adobe Connect 12.11.0
در vc11.sbu.ac.ir؛ برای استفادهٔ شخصی دانشجو روی کامپیوتر خودش.

فقط با لینک کلاس کار می‌کند: ticket و پارامترهای اتصال خودکار از
صفحهٔ ضبط کشف می‌شوند و لازم نیست چیزی دستی کپی شود. صدای کلاس،
اسلایدهای PDF/PPTX اشتراک‌گذاشته‌شده (با صفحهٔ واقعی استاد) و
اسکرین‌شیر گرفته و در یک MP4 نهایی (H.264 و AAC) با هم ساخته
می‌شوند؛ جاهایی که واقعاً محتوایی نبوده سیاه می‌ماند. دانلود با
بخش‌های موازی انجام می‌شود و اگر لینک وسط کار منقضی شود، لینک
تازه خواسته می‌شود و فقط بخش‌های گمشده دوباره تلاش می‌شوند.

امنیت: توکن session و ticket فقط به همان هاست دانشگاه فرستاده
می‌شوند و هیچ‌وقت کامل در خروجی، لاگ یا فایل گزارش نوشته
نمی‌شوند (همه‌جا با *** پوشانده می‌شوند). ابزار چیزی آپلود
نمی‌کند و به سرور دیگری وصل نمی‌شود.

نیازمندی: Python 3.8+ (فقط کتابخانهٔ استاندارد) و ffmpeg/ffprobe
برای ساختن و بررسی MP4 نهایی؛ pdftoppm از poppler برای رندر
صفحه‌های PDF و soffice از LibreOffice برای تبدیل PPTX.

استفاده:
  python3 ac-recorder.py "https://vc11.sbu.ac.ir/<id>/?session=..." --probe-only
  python3 ac-recorder.py "https://vc11.sbu.ac.ir/<id>/?session=..." -o lecture
  python3 ac-recorder.py --rebuild <stem>
"""

import argparse
import base64
import concurrent.futures
import datetime
import glob
import hashlib
import html
import json
import os
import re
import select
import queue
import shutil
import signal
import socket
import ssl
import struct
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import wave
import xml.etree.ElementTree as ET
import zipfile
from http.cookiejar import Cookie, CookieJar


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


def _ssl_context():
    """TLS context with bundled CA (certifi) — frozen Windows Python
    has no local issuer store (CERTIFICATE_VERIFY_FAILED on
    vc11.sbu.ac.ir); fall back to system store if certifi absent."""
    try:
        import certifi
        cafile = certifi.where()
        if cafile and os.path.isfile(cafile):
            return ssl.create_default_context(cafile=cafile)
    except Exception:
        pass
    return ssl.create_default_context()

def _https_handler():
    return urllib.request.HTTPSHandler(context=_ssl_context())

VERSION = "0.1.0"

# --- ابزارهای همراه (بیلد ویندوز تک‌فایل) ---
def _bundled_roots():
    roots=[]
    mp=getattr(sys,"_MEIPASS",None)
    if mp: roots.append(mp)
    try: roots.append(os.path.dirname(os.path.abspath(sys.executable)))
    except Exception: pass
    roots.append(os.path.dirname(os.path.abspath(__file__)))
    return roots

def bundled_tool_path(name):
    """ابزار همراه exe (PyInstaller _MEIPASS یا کنار exe) را پیدا
    می‌کند؛ زیرپوشه‌های tools/bin و libreoffice/program هم دیده
    می‌شوند. اگر نبود None."""
    exe=name+".exe" if os.name=="nt" and not name.endswith(".exe") else name
    subs=("", "tools", "bin", os.path.join("tools","bin"),
          os.path.join("libreoffice","program"),
          os.path.join("poppler","bin"), os.path.join("poppler","Library","bin"))
    for root in _bundled_roots():
        for sub in subs:
            cand=os.path.join(root,sub,exe) if sub else os.path.join(root,exe)
            if os.path.isfile(cand): return cand
    return None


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
    for _root in [r for r in (globals().get("_MEIPASS"), os.path.dirname(os.path.abspath(__file__))) if r]:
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
        _opener = urllib.request.build_opener(_https_handler())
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
    """اول ابزار همراه، بعد PATH سیستم. در ویندوز soffice.com
    بر soffice.exe ترجیح دارد: نسخهٔ exe لانچر گرافیکی است و
    تبدیل headless ممکن است قبل از ساخته‌شدن خروجی برگردد."""
    if name == "soffice" and os.name == "nt":
        return (lo_cached_soffice() or bundled_tool_path("soffice.com")
                or shutil.which("soffice.com")
                or bundled_tool_path(name) or shutil.which(name))
    return bundled_tool_path(name) or shutil.which(name)

def _file_url(path):
    return "file://"+urllib.request.pathname2url(os.path.abspath(str(path)))

# نسخه 0.1.0 — طبق گفتهٔ حسین (2026-12-28) شمارهٔ نسخهٔ دانلودر و
# اپ روی 0.1.0 ثابت می‌ماند و تا وقتی خودش صریحاً نگوید، بالا
# نمی‌رود؛ هرچقدر هم اصلاح انجام شود. در این مرحله رابط گرافیکی
# به‌صورت ویزارد مرحله‌ای بازطراحی شد (لینک کلاس، مسیر ذخیره،
# بخش‌های موازی، بررسی و دانلود)، نام برنامه ConnectDL شد
# (عنوان پنجره فقط ConnectDL و سرخط وسط‌چین)، جهت اسلایدر سگمنت‌ها راست‌به‌چپ
# شد (بیشینه سمت چپ و پر)، کادر دور اسلایدر حذف و حالت قفلش
# تیره‌تر شد و سرعت دانلود لحظه‌ای در آمار پیشرفت آمد.
# درخواست‌های حسین بعد از اجرای زندهٔ اجرای قبلی (باتری لپ‌تاپ وسط
# ساخت تمام شد و اجرا با اجرای قبلی تکرار می‌شود؛ در آن اجرا پنجرهٔ لینک
# تازه دو بار آمد و بعد از هر بار دانلود جلو رفت و ۱۰ تصویر اسلاید
# رندر شد): جهت و ظاهر اسلایدر سگمنت‌ها در GUI درست شد (روی ۱۰ پر
# دیده می‌شود)، قفل ورودی‌ها از ظاهرشان معلوم است، پایان کل کار
# اعلان دسکتاپ دارد (در کنار پنجرهٔ خلاصهٔ نهایی، نه به‌جای آن)،
# رمزگذار AMF ‏(h264_amf، کارت‌های AMD به‌خصوص ویندوز) به تشخیص
# GPU اضافه شد (مک/VideoToolbox طبق گفتهٔ حسین فعلاً نه)، درخواست
# لینک تازه دیگر سقف تعداد ندارد (یک دانلود ممکن است ۱۰ بار لازم
# داشته باشد) ولی برای همان وضعیتِ بدون پیشرفت دوباره پرسیده
# نمی‌شود، و در فاز ساخت حجم دانلودشده صفر نمی‌شود و زمان گذشته
# از شروع اجرا ادامه پیدا می‌کند.
# دانلود سندهای share pod کامل و بررسی‌شده: اجرای قبلی حسین
# روی piwwwm3lmxbq ثابت کرد PDFهای بزرگ فعال (ct15 ‏9.7MB و ct16
# ‏13.0MB) ناقص/خراب دانلود شده بودند (pdftoppm: Invalid XRef /
# Couldn't find trailer dictionary) ولی recorder آن‌ها را ok حساب
# کرده بود، چون بدنهٔ ناقص IncompleteRead پذیرفته می‌شد و هیچ
# اعتبارسنجی‌ای نبود. حالا دانلود streaming است، بایت دریافتی با
# Content-Length سنجیده می‌شود، PDF باید %PDF و %%EOF داشته باشد و
# pdfinfo صفحه > 0 بدهد (PPTX باید ZIP سالم باشد)، و فایل ناقص تا
# ۳ تلاش دوباره دانلود می‌شود. سند بدون downloadUrl (Arzyaabi.pptx)
# در همهٔ رویدادهای همان ctID جست‌وجو می‌شود و اگر پیدا نشد، کلیدهای
# رویداد برای تشخیص بعدی ثبت می‌شوند. بازهٔ اسلاید باز (بدون پایان
# واقعی) تایم‌لاین را از انتهای صدا/رویداد صفحه/اسکرین‌شیر جلوتر
# نمی‌برد.
# اصلاح خط زمانی محتوای فعال (ممیزی آفلاین روی لاگ‌های ذخیره
# pd8v167vipjg و pv1odb76uiwp، قبل از اثبات زنده اجرای قبلی): دسته اول
# setContentSo در شروع ضبط (همه با یک timestamp، بدون oldValue) فقط
# فهرست محتواهای ازقبل‌بارگذاری‌شده share pod است، نه فعال‌شدن؛
# ترتیبش هم دلخواه است (در pd8 آخرین مورد pptx بود و اجرای قبلی همان را
# ۲۰ دقیقه اول نشان می‌داد). نشانه فعال‌شدن، change تکراری همان
# ctID با oldValue است (OR.pdf در 553ms، ‏0201-ECO-06.pdf در 539ms،
# OR1.1.pdf بعد از ready در 1219314/1219385ms؛ در ضبط محاسبات هم
# screenshare بعد از add در 2277/5295ms تکرار شد). پس از اجرای قبلی
# فعال‌سازی‌ها جدا ثبت می‌شوند (content_activations) و خط زمانی از
# روی آن‌ها ساخته می‌شود؛ قاعده قدیمی «آخرین محتوای باز» فقط وقتی
# هیچ فعال‌سازی‌ای در ضبط نیست fallback می‌ماند. این هنوز استنتاج
# از روی داده ذخیره است، نه اثبات زنده.
# دانلود موازی با سگمنت‌ها (ثابت تست زنده 2026-12-26 روی ضبط
# plq2qxuw09m1، مدت 4217.944 ثانیه، فقط صوتی): 3 اتصال موازی سرعت
# تجمیعی 3.17 برابر دادند (پیش‌بینی آفلاین 4.32 برابر برای N=4 بود؛
# برست واقعی ~12 ثانیه است، نه ~60 ثانیه). سگمنت‌بندی بر اساس
# محدوده واقعی هر استریم (startTime + مدت از onMetaData) است، نه
# فقط مدت کل کلاس — در تست C، سگمنت 4 صفر فریم گرفت چون استریم اصلی
# در ~2994.9 ثانیه تمام می‌شد و شروع سگمنت 3158 ثانیه بیرون از
# محدوده آن بود (نه محدودیت 3 اتصال سرور).
SEGMENT_OVERLAP_SECONDS = 5.0
SEGMENT_DEFAULT_N = 10
# حداکثر بخش‌های موازی 10 شد (قبلاً 5؛ به درخواست حسین).
SEGMENT_MAX_N = 10
# سقف اعتبار موقعیت مدیا یک سگمنت: سرور مدیا را ~1x می‌فرستد
# (+ انفجار اول هر play که در تست‌های زنده حداکثر ~60 ثانیه مدیا
# بود)؛ پس موقعیت یک سگمنت هرگز نمی‌تواند از «شروع سگمنت + زمان
# دیواری گذشته از شروع play + این مقدار» جلوتر باشد. اگر timestamp
# باینری بیشتر از این ادعا کرد (مثلاً timestamp ویدیو نسبت به ابتدای
# استریم باشد، نه نسبت به شروع play)، موقعیت به همین سقف بریده
# می‌شود تا سگمنت زودهنگام «تمام» نشود (درس اجرای واقعی قبلی حسین:
# سگمنت 1 در 29.9 دقیقه «تمام» شد و بعد پیشرفت قفل کرد).
SEGMENT_POSITION_BURST_ALLOWANCE_SECONDS = 90.0
# سگمنتی که باز نشد، مردهٔ دائمی نیست: هر 60 ثانیه با ticket
# تازه دوباره تلاش می‌شود تا وقتی ضبط تمام شود؛ فقط بعد از 6 تلاش
# ناموفقِ باز کردن، پنجره‌اش به اتصال control واگذار می‌شود (با
# jump-play از شروع همان پنجره، نه پوشش ترتیبی از ابتدای استریم).
SEGMENT_RETRY_INTERVAL_SECONDS = 60.0
SEGMENT_GIVE_UP_ATTEMPTS = 6
# مهلت سکوت کامل اتصال سگمنت (مرگ خاموش): سرور هر ~2 ثانیه
# heartbeat و هر ~5 ثانیه پاسخ @getStats می‌فرستد؛ پس اتصالی که
# 30 ثانیه هیچ فریمی (نه متنی، نه باینری) نفرستاده، مرده است —
# حتی اگر closeای نیامده باشد. اجرای زندهٔ اجرای قبلی (ضبط pd8v167vipjg،
# سگمنت 6): اتصال بعد از 80 ثانیه بسته شد ولی reconnect نشد چون
# ws خالی نشده بود؛ و اگر اصلاً close نیاید، needs_reconnect هم
# ست نمی‌شود و هیچ‌یک از سه راه «تمام» شدن هم کار نمی‌کند (مسیر
# (ب) Play.Stop می‌خواهد، مسیرهای (الف)/(ج) موقعیت می‌خواهند) —
# پس ضبط تا سقف مدت بی‌کار می‌ماند. فقط سکوت کامل می‌شمرد:
# heartbeat به‌تنهایی اتصال را زنده نگه می‌دارد (سگمنتی که
# استریم‌هایش هنوز شروع نشده‌اند و فقط heartbeat می‌گیرد، مرده
# نیست).
SEGMENT_STALL_TIMEOUT_SECONDS = 30.0
# سکوت مدیا (نه سکوت کامل): اجرای واقعی حسین (2026-12-28،
# ضبط piwwwm3lmxbq، ایندکس 77.0 دقیقه): مدیای واقعی حدود دقیقه 60
# تمام می‌شد و سگمنت 9 (آخرین پنجره) صفر فریم باینری گرفت، ولی
# فریم‌های متنی/heartbeat می‌آمدند — پس نه شرط «تمام» شدن فعال شد
# (Play.Stop نیامد، موقعیت جلو نرفت) و نه آشکارساز مرگ خاموش اجرای قبلی
# (سکوت کامل می‌خواهد)؛ ضبط 8+ دقیقه آویزان ماند. قاعده‌های تازه:
# - سگمنتی که play شده ولی هیچ فریم باینری‌ای نگرفته، بعد از
#   SEGMENT_EMPTY_GRACE_SECONDS سکوت باینری «پنجره خالی» حساب و
#   تمام می‌شود (شروع‌های ساکت سرور نرمال‌اند، ولی مدیای موجود بعد
#   از play تقریباً بلافاصله با انفجار اول می‌آید؛ 90 ثانیه سخاوتمندانه
#   است). اگر شروع پنجره‌اش از انتهای مدیای شناخته‌شده (مدت مؤثر یا
#   بیشینه موقعیت سگمنت‌های دیگر) جلوتر باشد، یا همه سگمنت‌های دیگر
#   تمام شده باشند، مهلت کوتاه‌تر SEGMENT_EMPTY_BEYOND_END_SECONDS
#   است تا ضبط خودش تمام شود.
# - سگمنتی که اصلاً play نشده (اتصال باز است ولی play شروع نشده)
#   بعد از SEGMENT_NO_PLAY_GRACE_SECONDS از باز شدن اتصال و صفر
#   باینری، خالی حساب می‌شود.
# - سگمنتی که مدیا گرفته و بعد SEGMENT_MEDIA_SILENCE_SECONDS سکوت
#   باینری داشته، اول مثل مرگ خاموش اتصال دوباره می‌گیرد (از سرگیری
#   از پوشش)؛ اگر بعد از SEGMENT_MEDIA_SILENCE_MAX_RECONNECTS بار
#   اتصال دوباره باز هم ساکت ماند، با همان پوشش جزئی «تمام» می‌شود
#   (واگذاری به control نه: پنجره دم خالی روی control هم چیزی
#   نمی‌گیرد و فقط ضبط را آویزان می‌کند).
SEGMENT_EMPTY_GRACE_SECONDS = 90.0
SEGMENT_EMPTY_BEYOND_END_SECONDS = 30.0
SEGMENT_NO_PLAY_GRACE_SECONDS = 180.0
SEGMENT_MEDIA_SILENCE_SECONDS = 60.0
SEGMENT_MEDIA_SILENCE_MAX_RECONNECTS = 2
# واگذاری پنجرهٔ ناقص میانی به control: اگر سگمنتی وسط کلاس
# (نه دم خالی) جزئی تمام شد، بازهٔ گمشده‌اش یک بار روی اتصال
# control با jump-play گرفته می‌شود. سقف زمانی دارد تا ضبط آویزان
# نماند: حداکثر ۱۱ دقیقه، و اگر پوشش واگذارشده ۹۰ ثانیه جلو نرفت،
# همان‌جا با گزارش صادقانهٔ بخش گمشده تمام می‌شود.
SEGMENT_HANDOVER_MAX_SECONDS = 660.0
SEGMENT_HANDOVER_NO_PROGRESS_SECONDS = 90.0
SEGMENT_HANDOVER_TOLERANCE_SECONDS = 10.0
# شرط دوم «تمام» شدن سگمنت: علاوه بر رسیدن موقعیت به انتهای
# پنجره، پوشش یکتای داخل پنجره هم باید دست‌کم به اندازه طول پنجره
# منهای این تلورانس باشد (یک timestamp پرت نمی‌تواند سگمنت را تمام
# کند).
SEGMENT_DONE_COVERAGE_TOLERANCE_SECONDS = 10.0
# پایدار شدن ایندکس: وقتی 10 ثانیه استریم تازه‌ای نیامد و
# مدت استریم‌های AV معلوم شد (یا 30 ثانیه گذشت)، سگمنت‌ها برنامه‌ریزی
# می‌شوند؛ استریم‌هایی که مدتشان هنوز معلوم نیست تا پایان کلاس فرض
# می‌شوند.
INDEX_STABILISE_SECONDS = 10.0
INDEX_STABILISE_TIMEOUT_SECONDS = 30.0
# مهلت فریم‌های دیررس بعد از رسیدن مدیای یک سگمنت به انتهایش.
SEGMENT_END_GRACE_SECONDS = 5.0
# تلورانس تشخیص رد شدن شروع دلخواه: اولین pacingTick باید
# در این فاصله از شروع درخواستی باشد؛ اگر ساعت مدیا خیلی عقب‌تر بود،
# سرور شروع را نادیده گرفته و از ابتدای استریم پخش کرده است.
START_REJECT_TOLERANCE_SECONDS = 15.0
# حداکثر اندازه فریم متنی که کامل در .text.jsonl نوشته می‌شود
# (اجرای واقعی فریم 5739 بایتی loginHandler در 2000 کاراکتر
# بریده شده بود و خط JSON نامعتبر بود).
TEXT_FRAME_LOG_MAX_BYTES = 65536
MAX_WS_ATTEMPTS = 8
RETRY_BACKOFF_SECONDS = [1.0, 2.0, 3.0, 5.0, 5.0, 5.0, 5.0]
# مهلت تکمیل یک فریم WebSocket بعد از شروع آن؛ مهلت انتظار
# اتصال مدیا برای gateway accepted بعد از Connect.Success؛ سقف
# اتصال دوباره وسط ضبط (control و مدیا).
FRAME_COMPLETION_TIMEOUT_SECONDS = 15.0
MEDIA_GATEWAY_WAIT_SECONDS = 10.0
MAX_MID_CAPTURE_RECONNECTS = 3
MID_CAPTURE_RECONNECT_BACKOFF_SECONDS = [1.0, 2.0, 3.0]
# فاصله بین قدم‌های چرخه pause (آزمایش اختیاری --pause-cycle):
# pause:false، بعد ~1 ثانیه pause:true، بعد ~1 ثانیه pause:false.
PAUSE_CYCLE_STEP_SECONDS = 1.0
# پایان ضبط کامل (--full): (الف) بعد از Play.Stop همه
# استریم‌های playشده، اگر 120 ثانیه هیچ فریم باینری‌ای (روی هیچ‌کدام
# از دو اتصال) نرسید، ضبط تمام می‌شود — فقط وقتی مدیا دست‌کم به 95٪
# مدت کلاس رسیده باشد (در اجرای قبلی اضافه شد: ساعت playhead با 12 تا 32
# برابر سرعت واقعی جلو می‌رود، پس Play.Stop همه استریم‌ها خیلی زودتر
# از رسیدن مدیا می‌آید و نمی‌شود به‌تنهایی دلیل پایان باشد)؛
# (ب) پایان اصلی : media_seconds (بیشینه موقعیت مدیا از روی
# timestamp باینری) به مدت ایندکس رسید + 60 ثانیه مهلت برای
# فریم‌های دیررس؛ (ج) سقف ایمنی: مدت ایندکس + 300 ثانیه از شروع
# playback. اگر ایندکس هرگز نیامد، همان مدت ثابت --capture-seconds
# اعمال می‌شود.
FULL_IDLE_SECONDS = 120.0
FULL_DURATION_GRACE_SECONDS = 300.0
# مهلت فریم‌های دیررس بعد از رسیدن media_seconds به مدت کلاس.
MEDIA_COMPLETE_GRACE_SECONDS = 60.0
# تلورانس پایان media_complete: در اجرای واقعی قبلی،
# media_seconds فقط ۲۹ میلی‌ثانیه از مدت ایندکس کم آورد
# (2346.773 از 2346.802) و ضبط تا سقف +300 ثانیه منتظر ماند
# (end_reason=duration_cap به‌جای media_complete). پس پایان اصلی
# وقتی است که مدیا به «مدت ایندکس منهای این تلورانس» رسیده باشد.
MEDIA_COMPLETE_TOLERANCE_SECONDS = 2.0
# پیش‌فرض ویدیوی سیاهِ پرکننده‌ی تایم‌لاین نهایی: وقتی هیچ
# استریم screenshareای نیست (یا ویدیوی اسلاید قابل رمزگشایی نیست)،
# کل ویدیو یک صفحه سیاه است با همین ابعاد/نرخ‌فریم؛ اگر screenshare
# قابل رمزگشایی باشد، ابعاد/نرخ‌فریم از همان ویدیو گرفته می‌شود.
# نرخ نمونه‌برداری پیش‌فرض صدا هم Nellymoser معمول (22050 هرتز).
DEFAULT_BLACK_WIDTH = 1280
DEFAULT_BLACK_HEIGHT = 720
DEFAULT_BLACK_FPS = 10.0
DEFAULT_AUDIO_RATE = 22050
# فاصله‌ای که زیر آن، دو سگمنت مدیا «پیوسته» فرض می‌شوند و
# فاصله‌شان با سیاه/سکوت پر نمی‌شود (ثانیه).
TIMELINE_SEGMENT_MERGE_GAP_SECONDS = 0.5
# فاصله چاپ خط‌های پیشرفت ماشین‌خوان __PROGRESS__ (ثانیه).
PROGRESS_INTERVAL_SECONDS = 5.0
WS_GUID = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11"
# تنها User-Agent برنامه (فایرفاکس روی لینوکس): هم fetchهای
# HTTP و هم handshake وب‌سوکت همین را می‌فرستند تا ترافیک در لاگ
# سرور مثل یک نشست معمولی فایرفاکس دیده شود؛ چیزی که دانلود
# می‌شود عوض نمی‌شود.
FIREFOX_USER_AGENT = (
    "Mozilla/5.0 (X11; Linux x86_64; rv:145.0) "
    "Gecko/20100101 Firefox/145.0"
)
FLV_HEADER = b"FLV\x01\x05\x00\x00\x00\x09\x00\x00\x00\x00"

# ---------------------------------------------------------------------------
# Redaction — توکن/تیکت هرگز کامل لاگ نمی‌شود
# ---------------------------------------------------------------------------
SECRET_KEYS = ("session", "ticket", "breezesession", "auth", "token", "password")
_SECRET_RE = re.compile(
    # مقدار باید دست‌کم ۸ کاراکتر ASCII شبیه توکن باشد؛ این‌طوری کلمات
    # فارسیِ لاگ (مثل «موجود») اشتباهاً پوشانده نمی‌شوند.
    r"((?:session|ticket|breezesession|auth|token|password)"
    r"(?:\"?\s*[:=]\s*\"?))([A-Za-z0-9\-_./+%=]{8,})",
    re.IGNORECASE,
)
_WSKEY_RE = re.compile(
    r"((?:Sec-WebSocket-Key)[\"'\\s:]*)([A-Za-z0-9+/=]{8,})", re.IGNORECASE
)


def redact_text(s):
    """مقادیر session/ticket و Sec-WebSocket-Key را در هر متن با *** می‌پوشاند."""
    if s is None:
        return ""
    s = str(s)
    s = _SECRET_RE.sub(r"\1***", s)
    s = _WSKEY_RE.sub(r"\1***", s)
    return s


def redact_url(url):
    """URL را با پوشاندن مقادیر پارامترهای حساس برمی‌گرداند."""
    try:
        parts = urllib.parse.urlsplit(url)
        q = urllib.parse.parse_qsl(parts.query, keep_blank_values=True)
        q = [(k, "***" if k.lower() in SECRET_KEYS else v) for k, v in q]
        return urllib.parse.urlunsplit(
            (parts.scheme, parts.netloc, parts.path,
             urllib.parse.urlencode(q, safe="*"), parts.fragment)
        )
    except Exception:
        return "<url>"


# هر خط لاگ زمان کامل دارد (تاریخ، ساعت:دقیقه:ثانیه
# به وقت محلی) تا معلوم باشد هر اتفاق دقیقاً کی افتاده است؛
# رقم‌ها انگلیسی‌اند تا براکت زمان مرتب و خوانا باشد و
# خط‌های ماشینی __PROGRESS__/__NEED_LINK__ دست نمی‌خورند.
# تشخیص برچسب موجود، قالب تازهٔ انگلیسی و قالب‌های قدیمی
# (رقم فارسی، با یا بدون نام روز هفته، با یا بدون نشانه‌های
# جهت‌دهی یونیکد) را می‌پذیرد تا خط دوباره برچسب نخورد.
_LOG_TS_RE = re.compile(
    r"^\u200e?\u2066?\[(?:(?:دوشنبه|سه‌شنبه|چهارشنبه|پنجشنبه|"
    r"جمعه|شنبه|یکشنبه) )?"
    r"[0-9۰-۹]{4}/[0-9۰-۹]{2}/[0-9۰-۹]{2} "
    r"[0-9۰-۹]{2}:[0-9۰-۹]{2}:[0-9۰-۹]{2}\]\u2069? ")


def log_timestamp(now=None):
    """برچسب زمان کامل لاگ: [2026/12/28 17:43:48]."""
    _dt = now or datetime.datetime.now()
    return _dt.strftime("[%Y/%m/%d %H:%M:%S]")


def with_log_timestamp(msg, now=None):
    """به هر خط غیرخالی پیام، برچسب زمان کامل اضافه می‌کند؛
    خطی که از قبل برچسب دارد دوباره برچسب نمی‌خورد و خط‌های
    ماشینی __PROGRESS__/__NEED_LINK__ همان‌طور می‌مانند."""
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


def log(msg=""):
    print(with_log_timestamp(redact_text(str(msg))), flush=True)


def warn(msg=""):
    print(with_log_timestamp(redact_text("هشدار: " + str(msg))),
          flush=True)


# ---------------------------------------------------------------------------
# Minimal RFC 6455 WebSocket client — فقط stdlib
# ---------------------------------------------------------------------------
class WSConnectionError(Exception):
    pass


class WSClosed(Exception):
    """بسته‌شدن WebSocket؛ raw_payload یعنی بایت‌های خام فریم close
    (اگر بود) و last_frame یعنی آخرین فریم کاملی که قبل از آن خوانده
    شد — هر دو برای تشخیص بستن واقعی سرور از گم‌شدن همگام‌سازی
    parser لازم‌اند (رجوع به describe_close)."""

    def __init__(self, code=None, reason="", raw_payload=None,
                 last_frame=None, reason_valid_utf8=True):
        self.code = code
        self.reason = reason
        self.raw_payload = raw_payload
        self.last_frame = last_frame
        self.reason_valid_utf8 = reason_valid_utf8
        super().__init__(f"websocket closed code={code} reason={reason!r}")


def _looks_like_json_fragment(s):
    """آیا این رشته شبیه تکه‌ای از JSON است (نه reason عادی بستن)؟"""
    if not s:
        return False
    t = str(s)
    return ('{"' in t or '":' in t or t.lstrip().startswith(',"')
            or 'perClientProperties' in t
            or 'registerMeetingValues' in t)


def describe_close(exc, seconds_until_close=None):
    """فریم close را برای forensics توصیف می‌کند و در probe.json
    می‌نویسد: کد، reason (پوشانده‌شده)، طول و ۱۶ بایت اول payload خام
    فریم close، و آخرین فریم کامل خوانده‌شده.
    درس اجرای واقعی قبلی (lecture1-vmtest3.*): سرور اتصال
    را با code=29285 (0x7265 = ASCII «re») و reasonای بست که تکه‌ای
    از JSON خود loginHandler بود — یعنی parser دو بایت از وسط payload
    یک فریم متنی را به‌عنوان کد close خوانده بود (گم‌شدن همگام‌سازی)،
    نه اینکه سرور واقعاً با آن کد بسته باشد. پس اگر کد بیرون بازه
    معتبر WebSocket (1000 تا 4999) باشد، یا reason معتبر UTF-8 نباشد،
    یا شبیه تکه JSON باشد، suspect_parser_misalignment=True می‌شود."""
    raw = getattr(exc, "raw_payload", None)
    reason = getattr(exc, "reason", "") or ""
    code = getattr(exc, "code", None)
    valid_utf8 = getattr(exc, "reason_valid_utf8", True)
    suspect = False
    if code is not None and not (1000 <= code <= 4999):
        suspect = True
    if not valid_utf8:
        suspect = True
    if _looks_like_json_fragment(reason):
        suspect = True
    info = {"code": code,
            "reason": redact_text(reason),
            "raw_close_payload_len": (len(raw) if raw is not None else None),
            "raw_close_payload_first_bytes_hex": (
                raw[:16].hex() if raw else None),
            "last_frame": getattr(exc, "last_frame", None),
            "reason_valid_utf8": bool(valid_utf8),
            "suspect_parser_misalignment": suspect}
    if seconds_until_close is not None:
        info["seconds_until_close"] = seconds_until_close
    return info


# ---------------------------------------------------------------------------
# WebSocket از طریق HTTP proxy (CONNECT)
# در VM موس، TCP مستقیم به پورت 1443 را runtime می‌بندد («Other TCP
# connections is turned off»، other_tcp = Deny) ولی egress proxy کار
# می‌کند. تله واقعی: هاست پروکسی اول IPv6 resolve می‌شود و اتصال خام
# به آن هنگ می‌کند؛ پس به IPv4 آن (از getaddrinfo) وصل می‌شویم.
# با دست اثبات شد: CONNECT vc11.sbu.ac.ir:1443 با Proxy-Authorization
# از env → «200 Connection Established» → TLS 1.3 → WS 101 با
# Server: Boost.Beast/266 (سرور واقعی SBU، از همین VM).
# اعتبار پروکسی فقط در حافظه نگه داشته می‌شود و هرگز لاگ نمی‌شود.
# ---------------------------------------------------------------------------
DEFAULT_WS_VIA_PROXY = "auto"


def _parse_proxy_url(url):
    """URL پروکسی (http://user:pass@host:port) را تجزیه می‌کند.
    برمی‌گرداند {"host","port","auth"} که auth مقدار کامل هدر
    Proxy-Authorization است (هرگز لاگ/برگردانده نمی‌شود جز برای ارسال)."""
    parts = urllib.parse.urlsplit(url)
    if not parts.hostname:
        raise ValueError(f"proxy URL has no host: {redact_url(url)}")
    auth = None
    if parts.username is not None:
        user = urllib.parse.unquote(parts.username)
        pw = urllib.parse.unquote(parts.password or "")
        auth = "Basic " + base64.b64encode(
            f"{user}:{pw}".encode("utf-8")).decode("ascii")
    return {"host": parts.hostname,
            "port": parts.port or 8080,
            "auth": auth}


def _proxy_config(override=None):
    """پیکربندی پروکسی: override صریح، وگرنه env (به ترتیب HTTPS_PROXY،
    https_proxy، HTTP_PROXY، http_proxy). اگر چیزی نیست، None.
    فقط host:port در خروجیِ قابل‌لاگ استفاده می‌شود؛ auth نه."""
    raw = override or os.environ.get("HTTPS_PROXY") \
        or os.environ.get("https_proxy") \
        or os.environ.get("HTTP_PROXY") \
        or os.environ.get("http_proxy")
    if not raw:
        return None
    try:
        return _parse_proxy_url(raw)
    except Exception:
        return None


def _proxy_label(cfg):
    """نمایش امن پروکسی برای لاگ/گزارش: فقط host:port، بدون اعتبار."""
    if not cfg:
        return None
    return f"{cfg['host']}:{cfg['port']}"


def _connect_ipv4_first(host, port, timeout):
    """اتصال TCP با اولویت IPv4: getaddrinfo اول AF_INET را امتحان
    می‌کند (هاست پروکسی با IPv6 اول هنگ می‌کند) و بعد IPv6."""
    try:
        infos = socket.getaddrinfo(host, port, 0, socket.SOCK_STREAM)
    except socket.gaierror:
        infos = []
    infos = sorted(infos, key=lambda i: 0 if i[0] == socket.AF_INET else 1)
    last_err = None
    for family, socktype, proto, _canon, sockaddr in infos:
        try:
            s = socket.socket(family, socktype, proto)
            s.settimeout(timeout)
            s.connect(sockaddr)
            return s
        except OSError as e:
            last_err = e
            try:
                s.close()
            except Exception:
                pass
    if last_err is not None:
        raise last_err
    # اگر getaddrinfo هیچ آدرسی نداد، رفتار قدیمی create_connection.
    return socket.create_connection((host, port), timeout=timeout)


def _connect_via_proxy(cfg, target_host, target_port, timeout):
    """تونل CONNECT از طریق پروکسی HTTP: وصل به پروکسی (IPv4 اول)،
    ارسال CONNECT target، انتظار «200»؛ سوکت تونل را برمی‌گرداند."""
    sock = _connect_ipv4_first(cfg["host"], cfg["port"], timeout)
    try:
        req = (f"CONNECT {target_host}:{target_port} HTTP/1.1\r\n"
               f"Host: {target_host}:{target_port}\r\n")
        if cfg.get("auth"):
            req += f"Proxy-Authorization: {cfg['auth']}\r\n"
        req += "\r\n"
        sock.sendall(req.encode("ascii"))
        buf = b""
        sock.settimeout(timeout)
        while b"\r\n\r\n" not in buf:
            chunk = sock.recv(4096)
            if not chunk:
                raise WSConnectionError(
                    "proxy closed connection during CONNECT")
            buf += chunk
            if len(buf) > 65536:
                raise WSConnectionError("proxy CONNECT response too large")
        status_line = buf.split(b"\r\n", 1)[0].decode("latin-1")
        if "200" not in status_line:
            raise WSConnectionError(
                f"proxy CONNECT failed: {status_line!r}")
        return sock
    except Exception:
        try:
            sock.close()
        except Exception:
            pass
        raise


class WSClient:
    """کلاینت WebSocket حداقلی: handshake، فریم، ping/pong، قطعه‌قطعه شدن."""

    def __init__(self, url, timeout=20, via_proxy=None, proxy_url=None):
        parts = urllib.parse.urlsplit(url)
        if parts.scheme not in ("ws", "wss"):
            raise ValueError(f"ws/wss URL expected, got scheme={parts.scheme!r}")
        self.scheme = parts.scheme
        self.host = parts.hostname
        self.port = parts.port or (443 if parts.scheme == "wss" else 80)
        self.path = parts.path or "/"
        if parts.query:
            self.path += "?" + parts.query
        self.timeout = timeout
        # via_proxy در {"auto","always","never"}؛ auto یعنی اول
        # مستقیم، در صورت شکست از پروکسی. proxy_url فقط override است.
        self.via_proxy = (via_proxy or DEFAULT_WS_VIA_PROXY).lower()
        if self.via_proxy not in ("auto", "always", "never"):
            raise ValueError(f"via_proxy must be auto/always/never, "
                             f"got {via_proxy!r}")
        self.proxy_url = proxy_url
        self.ws_via = None  # بعد از connect: "direct" یا "proxy"
        self.sock = None
        self.response_headers = {}
        self.status_line = ""
        self.key = None
        # آخرین فریم کامل خوانده‌شده (برای forensics فریم close).
        self.last_frame = None
        # فرگمنت‌های continuation یتیم که رد شدند (بدون کشتن
        # اتصال) — وقتی یک پیام فرگمنت‌شده وسط راه گم شد، فرگمنت‌های
        # بعدی آن پیام یتیم‌اند و رد می‌شوند تا همگام‌سازی parser
        # به فریم بعدی برگردد.
        self.orphan_continuations = 0

    def connect(self, extra_headers=None):
        """اتصال TCP/TLS + ارتقای HTTP به WebSocket. هدرهای پاسخ را برمی‌گرداند."""
        t0 = time.time()
        raw = None
        direct_err = None
        # «شکست مستقیم» فقط خطای TCP نیست — در این VM، اتصال
        # مستقیمِ TCP به 1443 ظاهراً برقرار می‌شود ولی runtime با
        # پیام متنیِ plain جواب می‌دهد، پس TLS wrap با
        # WRONG_VERSION_NUMBER می‌شکند. پس wrap هم داخل try مستقیم
        # است تا auto به پروکسی برگردد.
        if self.via_proxy in ("auto", "never"):
            try:
                raw = _connect_ipv4_first(self.host, self.port, self.timeout)
                if self.scheme == "wss":
                    ctx = _ssl_context()
                    raw = ctx.wrap_socket(raw, server_hostname=self.host)
                self.ws_via = "direct"
            except Exception as e:
                direct_err = e
                if raw is not None:
                    try:
                        raw.close()
                    except Exception:
                        pass
                    raw = None
                if self.via_proxy == "never":
                    raise WSConnectionError(
                        f"direct TCP/TLS failed: {redact_text(str(e))}")
        if raw is None:
            # مسیر پروکسی — در auto فقط وقتی مستقیم شکست خورد،
            # در always از اول.
            cfg = _proxy_config(self.proxy_url)
            if cfg is None:
                if direct_err is not None:
                    raise WSConnectionError(
                        f"direct TCP/TLS failed and no proxy configured: "
                        f"{redact_text(str(direct_err))}")
                raise WSConnectionError(
                    "proxy requested but no proxy configured "
                    "(--ws-proxy or HTTPS_PROXY env)")
            try:
                raw = _connect_via_proxy(cfg, self.host, self.port,
                                         self.timeout)
                if self.scheme == "wss":
                    ctx = _ssl_context()
                    raw = ctx.wrap_socket(raw, server_hostname=self.host)
                self.ws_via = "proxy"
            except Exception as e:
                if direct_err is not None:
                    raise WSConnectionError(
                        f"direct TCP/TLS failed ({redact_text(str(direct_err))}); "
                        f"proxy CONNECT/TLS also failed: {redact_text(str(e))}")
                raise
        self.sock = raw
        self.sock.settimeout(self.timeout)
        self.key = base64.b64encode(os.urandom(16)).decode()
        headers = {
            "Host": f"{self.host}:{self.port}",
            "Upgrade": "websocket",
            "Connection": "Upgrade",
            "Sec-WebSocket-Key": self.key,
            "Sec-WebSocket-Version": "13",
            "Origin": f"https://{self.host}",
            "User-Agent": FIREFOX_USER_AGENT,
            "Accept": "*/*",
            "Accept-Encoding": "gzip, deflate, br, zstd",
            "Accept-Language": "en-US,en;q=0.5",
        }
        if extra_headers:
            headers.update(extra_headers)
        req = f"GET {self.path} HTTP/1.1\r\n"
        req += "".join(f"{k}: {v}\r\n" for k, v in headers.items())
        req += "\r\n"
        self.sock.sendall(req.encode())
        buf = b""
        while b"\r\n\r\n" not in buf:
            chunk = self.sock.recv(4096)
            if not chunk:
                raise WSConnectionError("server closed connection during handshake")
            buf += chunk
            if len(buf) > 65536:
                raise WSConnectionError("handshake response too large")
        head, self._leftover = buf.split(b"\r\n\r\n", 1)
        lines = head.decode("latin-1").split("\r\n")
        self.status_line = lines[0]
        for line in lines[1:]:
            if ":" in line:
                k, v = line.split(":", 1)
                self.response_headers[k.strip().lower()] = v.strip()
        if "101" not in self.status_line:
            raise WSConnectionError(f"expected 101, got: {self.status_line!r}")
        accept = self.response_headers.get("sec-websocket-accept", "")
        expected = base64.b64encode(
            hashlib.sha1((self.key + WS_GUID).encode()).digest()
        ).decode()
        if accept != expected:
            raise WSConnectionError(
                "Sec-WebSocket-Accept mismatch (server did not prove the handshake)"
            )
        return {
            "status_line": self.status_line,
            "server": self.response_headers.get("server", ""),
            "accept_present": bool(accept),
            "upgrade": self.response_headers.get("upgrade", ""),
            "connection": self.response_headers.get("connection", ""),
            "connect_seconds": round(time.time() - t0, 3),
            "ws_via": self.ws_via,
        }

    def _read_exact(self, n, timeout, grace_timeout=None):
        """دقیقاً n بایت می‌خواند؛ leftover handshake را هم در نظر می‌گیرد.
        grace_timeout: به‌محض اینکه دست‌کم یک بایت رسید،
        مهلت خواندن بقیه به grace_timeout می‌رسد. درس اجرای واقعی قبلی
        (run 1): مهلت کوتاه polling (اجرای قبلی تا 0.5 ثانیه) وسط یک فریم
        بزرگ (loginHandler، ~5796 بایت) تمام شد، فریم نیمه‌خوانده رها
        شد و خواندن بعدی دو بایت از وسط payload JSON را به‌عنوان هدر
        فریم تازه خواند — opcode برابر 0x8 (close) با code=29285
        (0x7265 = «re») و reasonای که تکه‌ای از همان JSON بود. فریمی
        که شروع شده باید کامل خوانده شود؛ فقط انتظار برای شروع فریم
        بعدی کوتاه است."""
        buf = bytearray()
        if getattr(self, "_leftover", b""):
            take = self._leftover[:n]
            buf += take
            self._leftover = self._leftover[len(take):]
        self.sock.settimeout(timeout)
        while len(buf) < n:
            chunk = self.sock.recv(n - len(buf))
            if not chunk:
                raise WSClosed(None, "connection closed by peer",
                               last_frame=getattr(self, "last_frame", None))
            buf += chunk
            if grace_timeout is not None and len(buf) > 0:
                self.sock.settimeout(grace_timeout)
        return bytes(buf)

    def send_frame(self, opcode, payload=b"", fin=True):
        """فریم کلاینت (همیشه mask شده، طبق RFC 6455)."""
        if isinstance(payload, str):
            payload = payload.encode("utf-8")
        mask_key = os.urandom(4)
        masked = bytes(b ^ mask_key[i % 4] for i, b in enumerate(payload))
        b1 = (0x80 if fin else 0x00) | (opcode & 0x0F)
        ln = len(payload)
        header = bytearray([b1])
        if ln < 126:
            header.append(0x80 | ln)
        elif ln < 65536:
            header.append(0x80 | 126)
            header += struct.pack(">H", ln)
        else:
            header.append(0x80 | 127)
            header += struct.pack(">Q", ln)
        self.sock.sendall(bytes(header) + mask_key + masked)

    def send_text(self, text):
        self.send_frame(0x1, text if isinstance(text, str) else text.decode("utf-8"))

    def send_binary(self, data):
        self.send_frame(0x2, data)

    def send_ping(self, data=b""):
        self.send_frame(0x9, data)

    def send_close(self, code=1000, reason=""):
        payload = struct.pack(">H", code) + reason.encode("utf-8") if code else b""
        try:
            self.send_frame(0x8, payload)
        except Exception:
            pass

    def recv_frame(self, timeout=10):
        """یک فریم کامل می‌خواند؛ ping را با pong جواب می‌دهد.
        برمی‌گرداند: (opcode, payload) — opcode: 1=text, 2=binary, 8=close.
        مهلت کوتاه polling فقط برای انتظار شروع فریم بعدی
        است؛ به‌محض اینکه هدر فریم رسید، بقیه آن فریم با مهلت تکمیل
        (FRAME_COMPLETION_TIMEOUT_SECONDS) خوانده می‌شود تا فریم
        نیمه‌خوانده رها نشود و parser همگام‌سازی را گم نکند (درس run 1
        در code=29285 و reason تکه JSON). آخرین فریم کامل در
        self.last_frame نگه داشته می‌شود تا describe_close بداند قبل
        از close چه آمده بود.
        هدر فرگمنت‌های بعدی یک پیام فرگمنت‌شده هم با مهلت
        تکمیل خوانده می‌شود (نه مهلت کوتاه polling) و فرگمنت
        continuation یتیم رد می‌شود، نه اینکه اتصال را بکشد (درس
        تست سرعت B: سه بار «unexpected continuation frame» اتصال
        را بست). شمار آن‌ها در self.orphan_continuations است."""
        fragments = []
        first_opcode = None
        frame_timeout = max(timeout, FRAME_COMPLETION_TIMEOUT_SECONDS)
        while True:
            # مهلت تکمیل برای هدر فرگمنت‌های بعدی: به‌محض اینکه
            # یک پیام فرگمنت‌شده شروع شد، انتظار برای هدر فرگمنت بعدی
            # با مهلت تکمیل (FRAME_COMPLETION_TIMEOUT_SECONDS) است، نه
            # مهلت کوتاه polling. درس تست سرعت B (اجرای اول): با مهلت
            # 0.05 ثانیه، فاصله بین فرگمنت‌های یک پیام سرور تمام شد،
            # فرگمنت اول خوانده‌شده گم شد و خواندن بعدی با «unexpected
            # continuation frame» اتصال را بست (3 بار پشت سر هم).
            # انتظار برای شروع فریم تازه هنوز همان مهلت کوتاه است.
            _hdr_timeout = (frame_timeout if first_opcode is not None
                            else timeout)
            hdr = self._read_exact(2, _hdr_timeout,
                                   grace_timeout=frame_timeout)
            b1, b2 = hdr[0], hdr[1]
            fin = bool(b1 & 0x80)
            opcode = b1 & 0x0F
            masked = bool(b2 & 0x80)
            ln = b2 & 0x7F
            if ln == 126:
                ln = struct.unpack(
                    ">H", self._read_exact(2, frame_timeout))[0]
            elif ln == 127:
                ln = struct.unpack(
                    ">Q", self._read_exact(8, frame_timeout))[0]
            if ln > 128 * 1024 * 1024:
                raise WSConnectionError(f"frame too large: {ln} bytes")
            mask_key = (self._read_exact(4, frame_timeout)
                        if masked else None)
            payload = (self._read_exact(ln, frame_timeout)
                       if ln else b"")
            if mask_key:
                payload = bytes(b ^ mask_key[i % 4] for i, b in enumerate(payload))
            if opcode == 0x9:  # ping -> pong
                self.send_frame(0xA, payload)
                continue
            if opcode == 0xA:  # pong
                continue
            if opcode == 0x8:  # close
                code = None
                reason = ""
                reason_valid_utf8 = True
                if len(payload) >= 2:
                    code = struct.unpack(">H", payload[:2])[0]
                    try:
                        reason = payload[2:].decode("utf-8")
                    except UnicodeDecodeError:
                        reason = payload[2:].decode("utf-8",
                                                    errors="replace")
                        reason_valid_utf8 = False
                raise WSClosed(code, reason, raw_payload=payload,
                               last_frame=getattr(self, "last_frame", None),
                               reason_valid_utf8=reason_valid_utf8)
            if opcode == 0x0:  # continuation
                if first_opcode is None:
                    # فرگمنت continuation یتیم: پیام فرگمنت‌شده‌ای
                    # که به آن تعلق داشت گم شده (مثلاً خواندن قبلی وسط
                    # پیام timeout داد)؛ فرگمنت را رد می‌کنیم و اتصال
                    # را نمی‌کشیم — خواندن بعدی از مرز فریم بعدی شروع
                    # می‌شود و parser دوباره همگام می‌شود. در تست سرعت
                    # B، هارنس همین را با رد کردن فرگمنت یتیم دور زد.
                    self.orphan_continuations += 1
                    continue
                fragments.append(payload)
            else:
                first_opcode = opcode
                fragments = [payload]
            if fin:
                self.last_frame = {"opcode": first_opcode,
                                   "size_bytes": sum(len(f)
                                                     for f in fragments),
                                   "fin": True}
                return first_opcode, b"".join(fragments)

    def close(self):
        try:
            self.send_close()
        except Exception:
            pass
        try:
            self.sock.close()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Fetch و استخراج پارامتر از صفحه ضبط
# ---------------------------------------------------------------------------
def _fetch_once(opener, url, timeout=30):
    """یک GET با همان opener/cookie-jar. برمی‌گرداند
    (status, content_type, final_url, body_text).
    خواندن chunked از پشت egress proxy گاهی وسط راه قطع
    می‌شود (http.client.IncompleteRead، معمولاً در مرزهای 8192 بایتی)؛
    پس تا 5 بار تلاش می‌کند و در بدترین حالت بزرگ‌ترین بخش ناقص را
    برمی‌گرداند تا کشف ticket با صفحه ناقص هم شانس داشته باشد."""
    import http.client
    last_partial = b""
    last_exc = None
    for _attempt in range(5):
        req = urllib.request.Request(url, method="GET")
        try:
            with opener.open(req, timeout=timeout) as resp:
                body = resp.read().decode("utf-8", errors="ignore")
                return resp.status, resp.headers.get("Content-Type", ""), \
                    resp.geturl(), body
        except urllib.error.HTTPError as e:
            try:
                body = e.read().decode("utf-8", errors="ignore")
            except http.client.IncompleteRead as ie:
                body = (ie.partial or b"").decode("utf-8", errors="ignore")
            except Exception:
                body = ""
            return e.code, e.headers.get("Content-Type", ""), e.geturl(), body
        except http.client.IncompleteRead as e:
            last_exc = e
            partial = e.partial or b""
            if len(partial) > len(last_partial):
                last_partial = partial
            continue
    if last_partial:
        return 200, "", url, last_partial.decode("utf-8", errors="ignore")
    raise last_exc


def _preserve_query(target_url, original_query):
    """اگر مقصد ریدایرکت کوئری ندارد، کوئری اصلی (?session=...) را حفظ می‌کند.
    این دقیقاً باگ قبلی بود: دنبال کردن js-location به
    /output/webrtc/recording.mp4 بدون session باعث «Not Authorized» می‌شد."""
    if not original_query:
        return target_url
    parts = urllib.parse.urlsplit(target_url)
    if parts.query:
        return target_url
    return urllib.parse.urlunsplit(
        (parts.scheme, parts.netloc, parts.path, original_query,
         parts.fragment))


class _SessionPreservingRedirectHandler(urllib.request.HTTPRedirectHandler):
    """ریدایرکت HTTP هم مثل js-location: اگر Location کوئری ندارد،
    کوئری درخواست اصلی را حفظ می‌کند (در غیر این صورت urllib آن را
    دور می‌اندازد و session گم می‌شود)."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        new_req = super().redirect_request(req, fp, code, msg, headers,
                                           newurl)
        if new_req is None:
            return None
        new_parts = urllib.parse.urlsplit(new_req.full_url)
        if not new_parts.query:
            old_parts = urllib.parse.urlsplit(req.full_url)
            if old_parts.query:
                new_req.full_url = urllib.parse.urlunsplit(
                    (new_parts.scheme, new_parts.netloc, new_parts.path,
                     old_parts.query, new_parts.fragment))
        return new_req


def _make_opener(jar, referer=None):
    """opener با همان CookieJar + User-Agent فایرفاکس (+ Referer اختیاری).
    Accept/Accept-Language مثل فایرفاکس است؛ Accept-Encoding: gzip
    فرستاده نمی‌شود، چون مسیر fetch آن را decompress نمی‌کند."""
    opener = urllib.request.build_opener(
        _SessionPreservingRedirectHandler(),
        _https_handler(),
        urllib.request.HTTPCookieProcessor(jar))
    headers = [("User-Agent", FIREFOX_USER_AGENT),
               ("Accept", "text/html,application/xhtml+xml,"
                "application/xml;q=0.9,*/*;q=0.8"),
               ("Accept-Language", "en-US,en;q=0.5")]
    if referer:
        headers.append(("Referer", referer))
    opener.addheaders = headers
    return opener


def _find_launch_target(current_url, body):
    """در صفحه launch دنبال مقصد بعدی می‌گردد:
    meta-refresh، location.replace/assign، window.location، iframe،
    یا form action. فقط مقصدهای همان هاست قبول می‌شوند.
    برمی‌گرداند (target_url, kind) یا (None, None)."""
    text = html.unescape(body)
    host = urllib.parse.urlsplit(current_url).hostname or ""
    candidates = []
    m = re.search(
        r'<meta[^>]+http-equiv=["\']refresh["\'][^>]+content=["\'][^"\']*?'
        r'url=([^"\';]+)', text, flags=re.IGNORECASE)
    if m:
        candidates.append((m.group(1).strip(), "meta-refresh"))
    for pat, kind in (
            (r'location\.(?:replace|assign)\s*\(\s*["\']([^"\']+)["\']', "js-location"),
            (r'window\.location(?:\.href)?\s*=\s*["\']([^"\']+)["\']', "js-location"),
            (r'<iframe[^>]+src=["\']([^"\']+)["\']', "iframe"),
            (r'<form[^>]+action=["\']([^"\']+)["\']', "form-action")):
        for mm in re.finditer(pat, text, flags=re.IGNORECASE):
            candidates.append((mm.group(1).strip(), kind))
    for raw, kind in candidates:
        if not raw or raw.startswith(("javascript:", "#", "data:")):
            continue
        target = urllib.parse.urljoin(current_url, raw)
        if urllib.parse.urlsplit(target).hostname == host:
            return target, kind
    return None, None


def _is_launch_page(body):
    """آیا این صفحه هنوز صفحه launch است، نه پخش‌کننده؟
    نشانه‌ها: meetingLaunchIA.js، meeting_launch_pages، لینک‌های
    Flash-player / desktop-app، و نبود worker/player."""
    low = body.lower()
    return ("meetinglaunchia" in low or "meeting_launch" in low
            or "flash-player" in low or "connect-desktop-application" in low)


def fetch_page(url, timeout=30):
    """صفحه ضبط را با همان نشست مرورگر (cookie) می‌خواند.
    برمی‌گرداند: (status, content_type, final_url, body_text, cookie_names).
    جریان launch را دنبال می‌کند (به fetch_page_with_chain نگاه کن)."""
    status, ctype, final, body, cookies, _chain, _jar, _opener = \
        fetch_page_with_chain(url, timeout=timeout)
    return status, ctype, final, body, cookies


def fetch_page_with_chain(url, timeout=30, max_hops=4):
    """جریان launch را دنبال می‌کند:
    - همان CookieJar (BREEZESESSION) در همه قدم‌ها نگه داشته می‌شود
      (urllib ریدایرکت‌های HTTP را هم خودش دنبال می‌کند و کوکی را می‌فرستد)
    - بعد از هر صفحه، meta-refresh / JS redirect / iframe / form
      همان هاست را هم دنبال می‌کند
    - فقط مقصدها با توکن پوشانده‌شده در زنجیره گزارش می‌شوند
    برمی‌گرداند: (status, content_type, final_url, body, cookie_names,
    chain, jar, opener) — jar/opener برگردانده می‌شوند تا قدم دانلود
    مستقیم MP4 از همان کوکی‌ها (BREEZESESSION و...) استفاده کند.
    chain: لیستی از {step, kind, url, status, content_type, size_bytes}.
    هنگام دنبال کردن js-location/redirect، کوئری اصلی
    (?session=...) حفظ می‌شود."""
    jar = CookieJar()
    opener = _make_opener(jar)
    original_query = urllib.parse.urlsplit(url).query
    chain = []
    current = url
    status = ctype = final = ""
    body = ""
    for step in range(max_hops + 1):
        status, ctype, final, body = _fetch_once(opener, current, timeout)
        chain.append({"step": step + 1, "kind": "http",
                      "url": redact_url(final),
                      "status": status, "content_type": ctype,
                      "size_bytes": len(body)})
        if status >= 400:
            break
        target, kind = _find_launch_target(final, body)
        if not target:
            break
        # مقصد js-location معمولاً کوئری ندارد؛ session را حفظ کن.
        target = _preserve_query(target, original_query)
        chain.append({"step": step + 1, "kind": kind,
                      "url": redact_url(target),
                      "status": None, "content_type": "",
                      "size_bytes": 0})
        current = target
    cookie_names = sorted({c.name for c in jar})
    return status, ctype, final, body, cookie_names, chain, jar, opener


def redact_html(body):
    """HTML را برای ذخیره محلی پوشانده برمی‌گرداند:
    مقدار session/ticket و هر مقدار طولانیِ بعد از session= با *** جایگزین می‌شود."""
    out = redact_text(body)
    out = re.sub(r"(session=)[^\"'&\s]{4,}", r"\1***", out, flags=re.IGNORECASE)
    out = re.sub(r"(ticket=)[^\"'&\s]{4,}", r"\1***", out, flags=re.IGNORECASE)
    out = re.sub(r"(BREEZESESSION=)[^\"';\s]{4,}", r"\1***", out,
                 flags=re.IGNORECASE)
    return out


def dump_page(body, stem):
    """HTML پوشانده‌شده را در <stem>.page.html ذخیره می‌کند تا کاربر
    ببیند recorder دقیقاً چه چیزی دیده است. مسیر برگردانده می‌شود."""
    path = stem + ".page.html"
    with open(path, "w", encoding="utf-8") as f:
        f.write(redact_html(body))
    return path


def _param_presence(body, names):
    """برای هر نام پارامتر فقط «وجود دارد؟» و «طول مقدار؟» را گزارش می‌کند؛
    مقدار هرگز برنمی‌گردد.
    علاوه بر شکل‌های معمول، در رشته‌های JS، بلاب‌های JSON،
    data-attributeها و URLهای کدشده (%22 و %3D) هم جست‌وجو می‌کند."""
    out = {}
    # «بازنشده» متن: %22 -> " ، %3D -> = و غیره، تا پارامترهای
    # داخل رشته‌های JS کدشده هم پیدا شوند.
    try:
        decoded = urllib.parse.unquote(body)
    except Exception:
        decoded = body
    haystacks = (body, decoded)
    for name in names:
        found_len = 0
        for hay in haystacks:
            # شکل‌ها: ticket=..., "ticket": "...", 'ticket': '...',
            # data-ticket="...", ticket%3D..., ticket : "..."
            for pat in (
                    name + r"[\"'\s]*[:=][\"'\s]*([A-Za-z0-9\-_./+%=]{4,})",
                    name + r"%3D([A-Za-z0-9\-_./+%=]{4,})",
                    r"data-" + name + r"=[\"']([^\"']{4,})[\"']",
            ):
                m = re.search(pat, hay, flags=re.IGNORECASE)
                if m:
                    found_len = max(found_len, len(m.group(1)))
        out[name] = {"present": found_len > 0, "value_length": found_len}
    return out


# مقادیر مشکوک که هرگز یک توکن واقعی نیستند (نام متغیر/عبارت کد JS).
_JS_IDENTIFIER_REJECT = {
    "window", "location", "search", "substring", "indexof", "msidtoken",
    "msidtoken2", "undefined", "null", "true", "false", "document",
    "navigator", "function", "return",
}


def _is_token_like(value):
    """آیا این رشته شبیه یک مقدار توکن واقعی است؟
    دست‌کم ۸ کاراکتر، فقط حروف/عدد/-/_، بدون نقطه، و نه یک نام متغیر JS.
    این دقیقاً جلوی باگ قبلی را می‌گیرد که `msidToken2` یا
    `window.location...` را به‌عنوان msid-token می‌فرستاد."""
    if not value or not isinstance(value, str):
        return False
    v = value.strip().strip("\"'")
    if len(v) < 8:
        return False
    if "." in v or "/" in v or " " in v or "=" in v:
        return False
    if not re.fullmatch(r"[A-Za-z0-9\-_]+", v):
        return False
    if v.lower() in _JS_IDENTIFIER_REJECT:
        return False
    if v.lower().startswith(("msidtoken", "window", "location")):
        return False
    return True


def _extract_msid_token(body, url=""):
    """msid-token واقعی را فقط از دو جای معتبر می‌خواند:
    1) پارامتر کوئری `msid-token` / `msidToken` در یک URL
       (مثلاً ...?msid-token=<value>) — مقدار باید token-like باشد.
    2) یک literal داخل گیومه: `"msid-token": "<value>"` یا
       `"msidToken": "<value>"` — باز هم token-like.
    عبارت‌های کد JS مثل `msidToken = window.location...` یا
    `msidToken = msidToken2` قبول نمی‌شوند. اگر چیزی پیدا نشد،
    None برمی‌گردد و تلاش F باید رد شود (نه با مقدار ساختگی)."""
    # 1) کوئری URLها — اول URL اصلی، بعد هر URL داخل بدنه.
    urls = []
    if url:
        urls.append(url)
    urls += re.findall(r"https?://[^\s\"'<>]+", body or "")
    for u in urls:
        try:
            q = dict(urllib.parse.parse_qsl(
                urllib.parse.urlsplit(u).query, keep_blank_values=True))
        except Exception:
            continue
        for key in ("msid-token", "msidToken"):
            v = q.get(key)
            if v and _is_token_like(v):
                return v
    # 2) literal داخل گیومه در JSON/JS.
    text = body or ""
    for pat in (
            r"[\"' ]msid-token[\"' ]*[:=][\"' ]*([A-Za-z0-9\-_]{8,})[\"' ]",
            r"[\"' ]msidToken[\"' ]*[:=][\"' ]*([A-Za-z0-9\-_]{8,})[\"' ]",
    ):
        for m in re.finditer(pat, text):
            v = m.group(1)
            if _is_token_like(v):
                return v
    return None


def summarize_text_frame(text):
    """خلاصه پوشانده‌شده یک فریم متنی: فقط نام فیلدها، بدون مقدار.
    برمی‌گرداند dict با keys/method/type/status/is_idle_timeout."""
    out = {"keys": [], "method": None, "type": None, "status": None,
           "code": None, "is_idle_timeout": False,
           "is_connect_success": False, "is_connect_error": False,
           "is_heartbeat": False, "is_on_responder_success": False,
           "is_accepted": False, "connect_code": None,
           "connect_description": None,
           "preview": ""}
    try:
        obj = json.loads(text)
    except Exception:
        out["preview"] = redact_text(text[:200])
        return out
    if isinstance(obj, dict):
        out["keys"] = list(obj.keys())
        out["method"] = obj.get("method")
        out["type"] = obj.get("type")
        out["status"] = obj.get("status")
        out["code"] = obj.get("code")
        # تشخیص پذیرش/رد connect — فقط رشته‌های ثابت پروتکل، نه مقدار توکن.
        if "NetConnection.Connect.Success" in text:
            out["is_connect_success"] = True
        # حلقه keep-alive : heartbeat سرور و جواب @getStats.
        if obj.get("type") == "WSFunc" and obj.get("method") == "heartbeat":
            out["is_heartbeat"] = True
        if "NetConnection.Call.Success" in text:
            out["is_on_responder_success"] = True
        if ("NetConnection.Connect.Failed" in text
                or "NetConnection.Connect.Rejected" in text
                or "NetConnection.Connect.Closed" in text):
            out["is_connect_error"] = True
            # کد + توضیح رد شدن (مثل Invalid application name) — این‌ها
            # مقدار حساس نیستند؛ در probe.json و لاگ ثبت می‌شوند تا علت
            # رد شدن معلوم شود. اجرای قبلی روی همین‌ها متوقف می‌شود.
            st = obj.get("status")
            if isinstance(st, dict):
                out["connect_code"] = st.get("code")
                out["connect_description"] = st.get("description", "")
        # «accepted» دروازه (PROTOCOL.md §3): بعد از Connect.Success،
        # سرور onCommand با command="accepted" می‌فرستد؛ تا آن نرسد،
        # عملیات استریم بی‌صدا نادیده گرفته می‌شود.
        if "onCommand" in text and '"accepted"' in text:
            out["is_accepted"] = True
        # فقط نام فیلدها + نوع مقدار — مقدارها هرگز در preview نیستند.
        parts = []
        for k, v in obj.items():
            parts.append(f"{k}:{type(v).__name__}")
        out["preview"] = "{" + ", ".join(parts) + "}"
    else:
        out["preview"] = f"<{type(obj).__name__}>"
    status = str(out.get("status") or "").lower()
    if out.get("method") == "onError" and "idle" in status and "timeout" in status:
        out["is_idle_timeout"] = True
    return out


def _param_value(body, name):
    """مقدار یک پارامتر را فقط برای استفاده داخلی (ارسال به سرور) می‌خواند؛
    این مقدار هرگز لاگ یا ذخیره نمی‌شود."""
    try:
        decoded = urllib.parse.unquote(body)
    except Exception:
        decoded = body
    for hay in (body, decoded):
        m = re.search(
            name + r"[\"'\s]*[:=][\"'\s]*([A-Za-z0-9\-_./+%=]{4,})",
            hay, flags=re.IGNORECASE)
        if m:
            return html.unescape(m.group(1))
    return None


def extract_page_info(url, body):
    """اطلاعات قابل‌گزارش صفحه: شناسه ضبط، پارامترها (فقط طول)،
    اسکریپت‌های مرتبط، لینک‌های mp4/m3u8."""
    parts = urllib.parse.urlsplit(url)
    rec_id = parts.path.strip("/").split("/")[0] if parts.path.strip("/") else ""
    info = {
        "host": parts.hostname or "",
        "recording_id": rec_id,
        "params": _param_presence(
            body, ["ticket", "appInstance", "sco-id", "scoId",
                   "accountId", "account-id", "BREEZESESSION"]),
        "scripts": [],
        "mp4_urls": [],
        "m3u8_urls": [],
    }
    text = html.unescape(body)
    for src in re.findall(r"""(?:src|href)=["']([^"']+)["']""", text):
        low = src.lower()
        if any(k in low for k in ("worker", "player", "html_client",
                                  "recording", "meeting", "flv")):
            r = redact_url(urllib.parse.urljoin(url, src))
            if r not in info["scripts"]:
                info["scripts"].append(r)
    for pat, key in ((r"https?://[^\s\"'<>]+\.mp4(?:\?[^\s\"'<>]*)?", "mp4_urls"),
                     (r"https?://[^\s\"'<>]+\.m3u8(?:\?[^\s\"'<>]*)?", "m3u8_urls")):
        for u in re.findall(pat, text, flags=re.IGNORECASE):
            r = redact_url(u.rstrip(".,;"))
            if r not in info[key]:
                info[key].append(r)
    return info


def download_true_check(opener_url, out_name, timeout=20):
    """بررسی ?download=true: آیا سرور فایل ویدیو می‌دهد یا صفحه پخش‌کننده؟"""
    parts = urllib.parse.urlsplit(opener_url)
    q = dict(urllib.parse.parse_qsl(parts.query, keep_blank_values=True))
    q.update({"download": "true", "name": out_name})
    dl_url = urllib.parse.urlunsplit(
        (parts.scheme, parts.netloc, parts.path,
         urllib.parse.urlencode(q), parts.fragment))
    jar = CookieJar()
    opener = urllib.request.build_opener(_https_handler(), urllib.request.HTTPCookieProcessor(jar))
    opener.addheaders = [("User-Agent", FIREFOX_USER_AGENT),
                         ("Accept", "text/html,application/xhtml+xml,"
                          "application/xml;q=0.9,*/*;q=0.8"),
                         ("Accept-Language", "en-US,en;q=0.5")]
    try:
        req = urllib.request.Request(dl_url, method="HEAD")
        with opener.open(req, timeout=timeout) as resp:
            return {"url": redact_url(dl_url), "status": resp.status,
                    "content_type": resp.headers.get("Content-Type", ""),
                    "content_length": resp.headers.get("Content-Length", ""),
                    "final_url": redact_url(resp.geturl())}
    except urllib.error.HTTPError as e:
        return {"url": redact_url(dl_url), "status": e.code,
                "content_type": e.headers.get("Content-Type", ""),
                "content_length": e.headers.get("Content-Length", ""),
                "final_url": redact_url(e.geturl())}
    except Exception as e:
        return {"url": redact_url(dl_url), "status": None,
                "content_type": "", "content_length": "",
                "final_url": "", "error": redact_text(str(e))}


# ---------------------------------------------------------------------------
# دانلود مستقیم MP4 — اجرای قبلی (مسیر اصلی، پیش از WebSocket)
# ---------------------------------------------------------------------------
def _mp4_base_url(original_url, rec_id):
    """آدرس مستقیم WebRTC MP4:
    <scheme>://<host>/<rec_id>/output/webrtc/recording.mp4"""
    parts = urllib.parse.urlsplit(original_url)
    return urllib.parse.urlunsplit(
        (parts.scheme, parts.netloc, f"/{rec_id}/output/webrtc/recording.mp4",
         "", ""))


def _is_video_response(content_type, peek):
    """آیا پاسخ، ویدیو است؟ video/* یا octet-stream با بایت‌های MP4/FLV."""
    ct = (content_type or "").lower()
    if ct.startswith("video/"):
        return True
    if "octet-stream" in ct and len(peek) >= 8 and (
            b"ftyp" in peek[:16] or peek[:3] == b"FLV"):
        return True
    return False


def _is_not_authorized(peek, content_type):
    """آیا پاسخ، صفحه «Not Authorized» است؟"""
    if "text/html" not in (content_type or "").lower():
        return False
    low = peek.lower()
    return b"not authorized" in low or b"do not have permission" in low


def _peek_mp4_attempt(opener, url, referer, timeout=30):
    """یک تلاش MP4 را فقط «چشمی» بررسی می‌کند: GET با Range کوچک،
    خواندن هدرها + حداکثر 4096 بایت اول. فایل کامل دانلود نمی‌شود.
    برمی‌گرداند dict با status/content_type/content_length/
    is_video/not_authorized/first16_hex/error."""
    req = urllib.request.Request(url, method="GET")
    req.add_header("User-Agent", FIREFOX_USER_AGENT)
    req.add_header("Accept", "video/mp4,video/*,*/*;q=0.8")
    req.add_header("Accept-Language", "en-US,en;q=0.5")
    req.add_header("Range", "bytes=0-4095")
    if referer:
        req.add_header("Referer", referer)
    try:
        resp = opener.open(req, timeout=timeout)
        return _peek_from_response(resp)
    except urllib.error.HTTPError as e:
        return _peek_from_response(e)
    except Exception as e:
        return {"url": redact_url(url), "status": None,
                "content_type": "", "content_length": "",
                "is_video": False, "not_authorized": False,
                "first16_hex": "", "error": redact_text(str(e))}


def _peek_from_response(resp):
    ctype = resp.headers.get("Content-Type", "") if resp.headers else ""
    try:
        peek = resp.read(4096)
    except Exception:
        peek = b""
    try:
        resp.close()
    except Exception:
        pass
    status = getattr(resp, "status", None)
    return {"url": redact_url(resp.geturl()) if hasattr(resp, "geturl") else "",
            "status": status,
            "content_type": ctype,
            "content_length": resp.headers.get("Content-Length", "")
            if resp.headers else "",
            "is_video": _is_video_response(ctype, peek),
            "not_authorized": _is_not_authorized(peek, ctype),
            "first16_hex": peek[:16].hex() if peek else ""}


def _download_mp4_full(opener, url, referer, out_path, timeout=120):
    """دانلود کامل MP4 با استریم (chunked) و بررسی بایت‌های اول.
    برمی‌گرداند (ok, bytes_written, first16_hex, error)."""
    req = urllib.request.Request(url, method="GET")
    req.add_header("User-Agent", FIREFOX_USER_AGENT)
    req.add_header("Accept", "video/mp4,video/*,*/*;q=0.8")
    req.add_header("Accept-Language", "en-US,en;q=0.5")
    if referer:
        req.add_header("Referer", referer)
    try:
        with opener.open(req, timeout=timeout) as resp:
            ctype = (resp.headers.get("Content-Type") or "").lower()
            total = resp.headers.get("Content-Length")
            first = b""
            done = 0
            with open(out_path, "wb") as f:
                while True:
                    chunk = resp.read(1024 * 256)
                    if not chunk:
                        break
                    if not first:
                        first = chunk[:16]
                    f.write(chunk)
                    done += len(chunk)
                    if total and total.isdigit():
                        print(f"\r  پیشرفت: {done * 100 // int(total)}% "
                              f"({done}/{total} بایت)", end="", flush=True)
            print()
            if done < 100_000:
                return False, done, first.hex(), \
                    "file too small for a lecture video"
            if not _is_video_response(ctype, first):
                return False, done, first.hex(), \
                    f"unexpected content-type after download: {ctype or '?'}"
            return True, done, first.hex(), ""
    except Exception as e:
        return False, 0, "", redact_text(str(e))


def _breeze_cookie(host, session_value, secure=True):
    """یک کوکی BREEZESESSION=<session> می‌سازد (مقدار هرگز لاگ نمی‌شود).
    secure فقط برای https درست است؛ روی http کوکی secure فرستاده نمی‌شود."""
    return Cookie(
        version=0, name="BREEZESESSION", value=session_value,
        port=None, port_specified=False, domain=host,
        domain_specified=True, domain_initial_dot=False,
        path="/", path_specified=True, secure=secure,
        expires=None, discard=True, comment=None, comment_url=None,
        rest={}, rfc2109=False)


def _session_cookie_jar(host, session_value, secure=True):
    """یک CookieJar تازه که فقط کوکی BREEZESESSION=<session> را دارد.
    مقدار session هرگز لاگ نمی‌شود."""
    jar = CookieJar()
    if session_value:
        jar.set_cookie(_breeze_cookie(host, session_value, secure=secure))
    return jar


def _merged_cookie_jar(base_jar, host, session_value, secure=True):
    """کوکی‌های launch (BREEZESESSION، BreezeCCookie، JSESSIONID و...)
    را کپی می‌کند و کوکی BREEZESESSION را با مقدار session جایگذاری
    می‌کند. این ترکیب «query + session-cookie + launch-cookies» است که
    مرورگر هم دقیقاً همین را دارد، ولی تلاش A آن را نداشت: در A،
    BREEZESESSION کوکی‌ای بود که سرور در جریان launch داده بود و ممکن
    بود با مقدار session فرق کند."""
    jar = CookieJar()
    for c in base_jar:
        if c.name.lower() == "breezesession":
            continue
        jar.set_cookie(c)
    if session_value:
        jar.set_cookie(_breeze_cookie(host, session_value, secure=secure))
    return jar


def try_direct_mp4(original_url, rec_id, session, jar, stem,
                   download=False, timeout=30, msid_token=None):
    """قدم مستقیم MP4  — پیش از WebSocket.
    چند شکل احراز هویت را جداگانه امتحان و ثبت می‌کند:
      A) session در کوئری + کوکی‌های launch + Referer
      E) session در کوئری + session به‌عنوان کوکی BREEZESESSION
         + همه کوکی‌های launch + Referer (ترکیب کامل مرورگر)
      B) session در کوئری + ?download=true + کوکی‌ها + Referer
      C) فقط کوکی‌های launch (بدون کوئری) + Referer
      D) session به‌عنوان کوکی BREEZESESSION (بدون کوئری) + Referer
      F) session در کوئری + msid-token (فقط اگر در صفحه پیدا شد)
    دلیل تلاش E: تست مستقیم در مرورگر با توکن تازه هم «Not Authorized»
    داد؛ یعنی ?session= به‌تنهایی کافی نیست و ممکن است سرور هم‌زمان
    کوکی BREEZESESSION برابر با session را هم بخواهد.
    در حالت probe (download=False) فقط peek می‌زند و فایل کامل
    دانلود نمی‌شود. در حالت دانلود (download=True) اولین تلاشی که
    ویدیو برگرداند، کامل دانلود می‌شود و تابع همان‌جا برمی‌گردد.
    اگر هیچ تلاشی ویدیو نداد، نتیجه صراحتاً «مسدود» گزارش می‌شود.
    برمی‌گرداند dict با attempts / downloaded / path / bytes / attempt."""
    base = _mp4_base_url(original_url, rec_id)
    parts0 = urllib.parse.urlsplit(original_url)
    host = parts0.hostname or ""
    secure = parts0.scheme == "https"
    attempts = []
    result = {"base_url": redact_url(base), "attempts": attempts,
              "downloaded": False, "available_via": None,
              "path": None, "bytes": 0, "blocked": False}
    if not rec_id:
        result["reason"] = ("no recording_id in the URL; "
                            "cannot build the direct MP4 URL")
        return result
    out_path = stem + ".mp4"
    if not session:
        # بدون session در URL هم تلاش‌های کوکی‌محور ارزش تشخیصی دارند:
        # کوکی‌های launch (مثل BREEZESESSION) ممکن است به‌تنهایی کافی باشند.
        log("  هشدار: در URL اصلی ?session= نیست؛ تلاش‌های MP4 فقط با "
            "کوکی‌های launch انجام می‌شوند.")
        specs = [
            ("A-no-session-query+cookies",
             base,
             _make_opener(jar, referer=original_url)),
            ("B-no-session+download=true",
             base + "?" + urllib.parse.urlencode(
                 {"download": "true", "name": os.path.basename(out_path)}),
             _make_opener(jar, referer=original_url)),
            ("C-cookies-only",
             base,
             _make_opener(jar, referer=original_url)),
        ]
    else:
        specs = [
            ("A-session-query+cookies",
             base + "?" + urllib.parse.urlencode({"session": session}),
             _make_opener(jar, referer=original_url)),
            ("E-session-query+session-cookie+launch-cookies",
             base + "?" + urllib.parse.urlencode({"session": session}),
             _make_opener(
                 _merged_cookie_jar(jar, host, session, secure=secure),
                 referer=original_url)),
            ("B-session-query+download=true",
             base + "?" + urllib.parse.urlencode(
                 {"session": session, "download": "true",
                  "name": os.path.basename(out_path)}),
             _make_opener(jar, referer=original_url)),
            ("C-cookies-only",
             base,
             _make_opener(jar, referer=original_url)),
            ("D-session-as-cookie",
             base,
             _make_opener(_session_cookie_jar(host, session, secure=secure),
                          referer=original_url)),
        ]
        if msid_token and _is_token_like(msid_token):
            specs.append(
                ("F-session-query+msid-token",
                 base + "?" + urllib.parse.urlencode(
                     {"session": session, "msid-token": msid_token}),
                 _make_opener(jar, referer=original_url)))
    if msid_token and not _is_token_like(msid_token):
        log("  تلاش F رد شد: msid-token پیدا شده شبیه توکن واقعی نیست "
            "(msid-token not found as a real token value).")
    for label, attempt_url, opener in specs:
        peek = _peek_mp4_attempt(opener, attempt_url, original_url,
                                 timeout=timeout)
        peek["attempt"] = label
        peek["url"] = redact_url(attempt_url)
        attempts.append(peek)
        log(f"  تلاش {label}: وضعیت: {peek.get('status')} | "
            f"نوع: {peek.get('content_type') or '?'} | "
            f"اندازه: {peek.get('content_length') or '?'} | "
            f"ویدیو: {'بله' if peek.get('is_video') else 'خیر'} | "
            f"Not Authorized: {'بله' if peek.get('not_authorized') else 'خیر'}")
        if peek.get("is_video"):
            result["available_via"] = label
            if not download:
                log(f"  => فایل MP4 از طریق {label} در دسترس است "
                    f"(در حالت probe دانلود کامل نمی‌شود).")
                return result
            log(f"  => دانلود کامل MP4 از طریق {label} ...")
            ok, nbytes, first16, err = _download_mp4_full(
                opener, attempt_url, original_url, out_path)
            if ok:
                result.update({"downloaded": True, "path": out_path,
                               "bytes": nbytes, "first16_hex": first16})
                log(f"  => دانلود شد: {out_path} ({nbytes} بایت) | "
                    f"۱۶ بایت اول (hex): {first16}")
                return result
            log(f"  => دانلود کامل ناموفق بود: {err}")
            # تلاش بعدی را هم امتحان کن
    result["blocked"] = True
    log("  نتیجه: مسیر مستقیم MP4 مسدود است — هیچ‌کدام از شکل‌های احراز "
        "هویت (session در کوئری، session به‌عنوان کوکی، کوکی‌های launch، "
        "download=true) ویدیو نداد. Direct MP4 path is blocked for "
        "students; WebSocket capture remains the fallback.")
    return result


# ---------------------------------------------------------------------------
# Handshake — حدسی و تاییدنشده (EXPERIMENTAL)
# ---------------------------------------------------------------------------
def _sub_placeholders(text, ticket, rec_id, host, session, sco_id="",
                       rtmp_url="", rtmp_id=""):
    return (text.replace("{ticket}", ticket or "")
                .replace("{recording_id}", rec_id or "")
                .replace("{host}", host or "")
                .replace("{session}", session or "")
                .replace("{sco_id}", sco_id or "")
                .replace("{sco-id}", sco_id or "")
                .replace("{rtmp_url}", rtmp_url or "")
                .replace("{rtmp_id}", rtmp_id or "")
                .replace("{timestamp}", str(int(time.time() * 1000))))


def load_handshake_file(path, ticket, rec_id, host, session, sco_id="",
                         rtmp_url="", rtmp_id=""):
    """فایل handshake کاربر را می‌خواند و لیستی از
    (label, kind, payload) برمی‌گرداند؛ kind برابر "text" یا "binary"
    و payload برای text یک رشته و برای binary بایت‌هاست.
    دو قالب قبول می‌شود (قالب جدید DevTools + قالب قدیمی):
    - جدید: {"direction":"out","type":"text","data":{...}}
             {"direction":"out","type":"binary","data":"<hex>"}
             خط‌های direction="in" (پیام‌های سرور) فرستاده نمی‌شوند
             و فقط شمرده می‌شوند.
    - قدیمی: {"label":"...","frame":{...}} یا {"frame":"..."}
    جای‌نگهدارها {ticket} و {recording_id} و {host} و {session} و
    {sco_id} به‌صورت محلی جایگذاری می‌شوند. فایل هرگز جایی فرستاده نمی‌شود.
    توجه: این فایل handshake واقعی را «تامین» نمی‌کند؛ فقط پیام‌هایی را
    که کاربر از DevTools دیده و پوشانده، به همان ترتیب بازپخش می‌کند."""
    frames = []
    skipped_in = 0
    with open(path, encoding="utf-8") as f:
        for lineno, line in enumerate(f, 1):
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            obj = json.loads(line)
            if not isinstance(obj, dict):
                raise ValueError(f"line {lineno}: expected a JSON object")
            direction = str(obj.get("direction", "out")).lower()
            if direction == "in":
                skipped_in += 1
                continue
            kind = str(obj.get("type", "text")).lower()
            label = obj.get("label", f"line-{lineno}")
            if "data" in obj:
                data = obj["data"]
                if kind == "binary":
                    if isinstance(data, str):
                        hexstr = data.strip()
                        if hexstr.lower().startswith("0x"):
                            hexstr = hexstr[2:]
                        hexstr = "".join(hexstr.split())
                        try:
                            payload = bytes.fromhex(hexstr)
                        except ValueError:
                            # اگر hex نبود، فرض کن base64 است.
                            payload = base64.b64decode(hexstr)
                    elif isinstance(data, (list, tuple)):
                        payload = bytes(data)
                    else:
                        raise ValueError(
                            f"line {lineno}: binary data must be hex string")
                    frames.append((label, "binary", payload))
                else:
                    text = data if isinstance(data, str) else json.dumps(
                        data, ensure_ascii=False)
                    text = _sub_placeholders(text, ticket, rec_id, host,
                                             session, sco_id,
                                             rtmp_url, rtmp_id)
                    frames.append((label, "text", text))
            else:
                # قالب قدیمی: {"label":..., "frame": {...}}
                frame = obj.get("frame", obj)
                text = frame if isinstance(frame, str) else json.dumps(
                    frame, ensure_ascii=False)
                text = _sub_placeholders(text, ticket, rec_id, host,
                                         session, sco_id,
                                         rtmp_url, rtmp_id)
                frames.append((label, "text", text))
    if skipped_in:
        log(f"  (خط‌های direction=in: {skipped_in} مورد — پیام‌های سرور، "
            f"فرستاده نمی‌شوند.)")
    return frames


def experimental_handshake_frames(ticket, rec_id, host):
    """حدس اول برای handshake — تاییدنشده! فقط برای مشاهده واکنش سرور.
    ساختار از مفاهیم عمومی RTMP (اتصال + تیکت + شناسه ضبط) ساخته شده،
    نه از روی مستندات یک ابزار دیگر. اگر سرور جواب «accepted» نداد،
    یعنی این حدس درست نیست و باید با پیام‌های واقعی DevTools جایگزین شود."""
    frame = {
        "action": "connect",
        "ticket": ticket or "",
        "recordingId": rec_id or "",
        "recording": True,
        "client": f"ac-recorder/{VERSION}",
    }
    return [("experimental-connect", "text",
             json.dumps(frame, ensure_ascii=False))]


# ---------------------------------------------------------------------------
# Handshake واقعی از پیام‌های اول یک بارگذاری تازه در DevTools
# (Firefox، Response تب، 11:15:40.576؛ هر 4 پیام ارسالی، 487 بایت،
# 0 بایت دریافتی تا آن لحظه). ترتیب دقیق ارسال:
#   1) WSFunc startHeartbeat=true
#   2) WSFunc allowPacketDrop=false
#   3) WSFunc fragmentVideoPacket=true
#   4) NCFunc connect, url=rtmp://<host>:1935/?rtmp://localhost:8506/
#      flvplayeras3app/<acct>/<id>/output/ (شکل درست PROTOCOL.md §2 —
#      در اجرای قبلی اشتباهاً /rtmp// بود و سرور ردش کرد)،
#      params={ticket, reconnection:false,
#      swfUrl=.../common/meetinghtml/index.html?timestamp=<ms>, Recording:true}
# مقدار ticket هرگز در کد/لاگ/گزارش نوشته نمی‌شود؛ فقط {ticket} است.
# پیام‌های بعد از connect (createStream/play و...) هنوز معلوم نیستند
# و در این نسخه ساخته نشده‌اند — فرضیه نیست، «نامعلوم» است.
# ---------------------------------------------------------------------------
def _extract_ticket(body, url=""):
    """ticket واقعی را فقط از جای معتبر می‌خواند: literal داخل گیومه
    ("ticket": "<value>") یا پارامتر کوئری ticket=<value> در یک URL.
    مقدار باید token-like باشد (_is_token_like). اگر نبود، None."""
    text = body or ""
    for pat in (
            r"[\"' ]ticket[\"' ]*[:=][\"' ]*([A-Za-z0-9\-_]{8,})[\"' ]",
            r"ticket=([A-Za-z0-9\-_]{8,})",
    ):
        for m in re.finditer(pat, text):
            v = m.group(1)
            if _is_token_like(v):
                return v
    urls = []
    if url:
        urls.append(url)
    urls += re.findall(r"https?://[^\s\"'<>]+", text)
    for u in urls:
        try:
            q = dict(urllib.parse.parse_qsl(
                urllib.parse.urlsplit(u).query, keep_blank_values=True))
        except Exception:
            continue
        v = q.get("ticket")
        if v and _is_token_like(v):
            return v
    return None


def _extract_rtmp_url(body):
    """آدرس کامل rtmp://... را اگر در صفحه/JS بود برمی‌گرداند،
    وگرنه None. مقدار rtmp-id داخل آن هم جداگانه استخراج می‌شود."""
    text = body or ""
    for m in re.finditer(r"rtmp://[^\s\"'<>]+", text):
        u = html.unescape(m.group(0)).rstrip(".,;")
        if "flvplayeras3app" in u or "/output/" in u:
            return u
    return None


def _extract_rtmp_id(body):
    """بخش <id> بعد از flvplayeras3app/7/ و قبل از /output/ را
    برمی‌گرداند (مثلاً شکلی مثل <digits>-<digits>)؛ اگر نبود None."""
    text = body or ""
    for pat in (
            r"flvplayeras3app/7/([A-Za-z0-9\-_]+)/output",
            r"flvplayeras3app[^\"'\s]*?/(\d+-\d+)/",
    ):
        m = re.search(pat, text)
        if m:
            return m.group(1)
    return None


# ---------------------------------------------------------------------------
# کشف خودکار ticket و rtmp-id — اجرای قبلی (فقط با لینک)
# منابع (عمومی، در docstring بالای فایل ذکر شده‌اند):
#  - Adobe Connect Web Services (helpx.adobe.com): /api/xml?action=
#    common-info | sco-info&sco-id=... | sco-shortcuts — session با
#    پارامتر session= یا کوکی BREEZESESSION فرستاده می‌شود.
#  - AdobeConnectDownloader/docs/PROTOCOL.md (GitHub، 12.10.0، تاییدشده
#    روی نشست واقعی): صفحه ضبط را بگیر و ticket=([A-Za-z0-9]+) و
#    appInstance=(\d+)/(\d+-1)/output را استخراج کن؛ ticket با هر بار
#    خواندن صفحه دوباره ساخته می‌شود و برای ثبت یک‌بارمصرف است.
# نکته امنیتی: این توابع مقدار ticket را فقط در حافظه نگه می‌دارند و
# برمی‌گردانند تا به سرور فرستاده شود؛ هیچ‌وقت آن را لاگ نمی‌کنند.
# در همه گزارش‌ها فقط «پیدا شد/نشد» و طول مقدار ثبت می‌شود.
# ---------------------------------------------------------------------------
_DISCOVERY_KEYWORDS = ("ticket", "appInstance", "flvplayeras3app", "rtmp",
                       "api/xml", "sco-info", "getTicket", "worker")


def _keyword_hits(text):
    """کدام کلمه‌های کلیدی مرتبط در این متن هست؟ فقط نام‌ها برگردانده
    می‌شوند — نه هیچ مقداری."""
    low = (text or "").lower()
    return [k for k in _DISCOVERY_KEYWORDS if k.lower() in low]


def _extract_ticket_appinstance(text):
    r"""ticket و appInstance را با الگوهای PROTOCOL.md می‌خواند:
    - ticket=([A-Za-z0-9]+) — به‌صورت کوئری، داخل گیومه، یا کدشده (%3D)
    - appInstance=(\d+)/(\d+-1)/output — گروه 1 = account-id،
      گروه 2 = rtmp-id (شکل <sco>-1)
    - flvplayeras3app/(\d+)/(\d+-1)/output — همان appInstance در URL RTMP
    برمی‌گرداند (ticket, account_id, rtmp_id) — هر کدام یا None.
    مقدارها فقط برای استفاده داخلی‌اند و هرگز لاگ نمی‌شوند."""
    ticket = None
    account_id = None
    rtmp_id = None
    text = text or ""
    try:
        decoded = urllib.parse.unquote(text)
    except Exception:
        decoded = text
    for hay in (text, decoded):
        if ticket is None:
            for pat in (
                    r"ticket=([A-Za-z0-9]{8,})",
                    r"[\"' ]ticket[\"' ]*[:=][\"' ]*([A-Za-z0-9]{8,})[\"' ]",
            ):
                for m in re.finditer(pat, hay):
                    v = m.group(1)
                    if _is_token_like(v):
                        ticket = v
                        break
                if ticket is not None:
                    break
        if account_id is None or rtmp_id is None:
            for pat in (
                    r"appInstance[\"' ]*[:=][\"' ]*(\d+)/(\d+-\d+)/output",
                    r"flvplayeras3app/(\d+)/(\d+-\d+)/output",
                    r"appInstance=(\d+)%2F(\d+-\d+)%2Foutput",
            ):
                m = re.search(pat, hay)
                if m:
                    if account_id is None:
                        account_id = m.group(1)
                    if rtmp_id is None:
                        rtmp_id = m.group(2)
                    break
    return ticket, account_id, rtmp_id


def _parse_api_xml(text):
    """پاسخ XML یک action از /api/xml را پارس می‌کند (helpx.adobe.com).
    برمی‌گرداند dict با فقط «وجود/مقدار داخلی» برای:
    status code، sco account-id / sco-id / source-sco-id، url-path،
    common user-id / account-id، host. مقدارها فقط داخلی‌اند."""
    out = {"status_code": None, "sco_account_id": None, "sco_id": None,
           "source_sco_id": None, "url_path": None, "user_id": None,
           "account_id": None, "host": None}
    try:
        root = ET.fromstring((text or "").strip())
    except Exception:
        return out
    status = root.find(".//status")
    if status is not None:
        out["status_code"] = status.get("code")
    sco = root.find(".//sco")
    if sco is not None:
        out["sco_account_id"] = sco.get("account-id")
        out["sco_id"] = sco.get("sco-id")
        out["source_sco_id"] = sco.get("source-sco-id")
        url_path = sco.find("url-path")
        if url_path is not None and url_path.text:
            out["url_path"] = url_path.text.strip()
    user = root.find(".//user")
    if user is not None:
        out["user_id"] = user.get("user-id")
    account = root.find(".//account")
    if account is not None:
        out["account_id"] = account.get("account-id")
    common = root.find(".//common")
    if common is not None:
        host_el = common.find("host")
        if host_el is not None and host_el.text:
            out["host"] = host_el.text.strip()
    return out


def _js_script_urls(body, base_url, limit=8):
    """URLهای فایل‌های JS همان هاست را از یک صفحه HTML می‌خواند
    (src=...js) + هر فایل *.worker.js که در متن ذکر شده باشد."""
    host = urllib.parse.urlsplit(base_url).hostname or ""
    found = []
    text = html.unescape(body or "")
    for src in re.findall(r"""(?:src|href)=["']([^"']+)["']""", text):
        if ".js" not in src.lower():
            continue
        u = urllib.parse.urljoin(base_url, src)
        if urllib.parse.urlsplit(u).hostname != host:
            continue
        if u not in found:
            found.append(u)
    for name in re.findall(r"([A-Za-z0-9_\-./]+\.worker\.js)", text):
        u = urllib.parse.urljoin(base_url, name)
        if urllib.parse.urlsplit(u).hostname == host and u not in found:
            found.append(u)
    return found[:limit]


def auto_discover(host, scheme, original_url, rec_id, session, page_jar,
                  launch_body, final_url, sco_id_value="", timeout=30,
                  url_style="new"):
    """زنجیره کشف خودکار ticket و rtmp-id، فقط با لینک.
    همه درخواست‌ها با session + کوکی‌های launch + Referer انجام می‌شوند
    و فقط به همان هاست می‌روند. ticket با هر بار خواندن صفحه دوباره
    ساخته می‌شود و تک‌مصرف است (PROTOCOL.md)، پس **جفت‌کردن** مهم است:
    به‌محض اینکه یک منبع ticket و appInstance را با هم — از یک خواندن
    صفحه — بدهد، کشف همان‌جا متوقف می‌شود و بعد از گرفتن ticket دیگر
    هیچ صفحه‌ای خوانده نمی‌شود؛ ticket از یک خواندن و appInstance از
    خواندنی دیگر قاطی نمی‌شوند. اگر منبعی فقط ticket بدهد (بدون
    appInstance)، ticket نگه داشته می‌شود و فقط منابع غیرصفحه‌ای
    (JS/API) برای appInstance جست‌وجو می‌شوند — صفحه ضبط دیگر دوباره
    خوانده نمی‌شود تا ticket کهنه نشود. کشف دقیقاً قبل از اتصال
    WebSocket اجرا می‌شود.
    برمی‌گرداند dict با ticket/rtmp_id/rtmp_url (فقط داخلی) +
    ticket_source/rtmp_id_source (نام منبع) + paired_source (منبعی که
    جفت کامل را داد، اگر بود) + attempts (لیست پوشانده‌شده
    هر منبع: نام، URL پوشانده، وضعیت، نوع محتوا، اندازه، ticket/
    appInstance/rtmp-id پیدا شد؟، کلمه‌های کلیدی) + api (خلاصه XML)."""
    base = f"{scheme}://{host}"
    attempts = []
    ticket = None
    ticket_source = None
    account_id = None
    rtmp_id = None
    rtmp_id_source = None
    # جفت‌کردن: اولین منبعی که ticket و appInstance را با هم
    # (از یک خواندن) بدهد، جفت کامل است و کشف همان‌جا متوقف می‌شود.
    paired_source = None
    pair_complete = False
    api_summary = {}
    # بدنه‌هایی که برای جست‌وجوی فایل‌های JS نگه داشته می‌شوند
    # (صفحه launch در قدم 2/3، و meetinghtml در قدم 5) — بدنه نهایی
    # مرحله ۱ صفحه webrtc است و JS ندارد، پس به‌تنهایی کافی نیست.
    seen_bodies = []
    # کوکی‌های launch + BREEZESESSION=<session> (همان ترکیب مرورگر).
    merged_jar = _merged_cookie_jar(page_jar, host, session,
                                    secure=(scheme == "https"))
    opener = _make_opener(merged_jar, referer=original_url)

    def _record(name, url, status, ctype, text, note=""):
        nonlocal ticket, ticket_source, account_id, rtmp_id, rtmp_id_source, \
            paired_source, pair_complete
        t, a, r = _extract_ticket_appinstance(text or "")
        hits = _keyword_hits(text or "")
        if name in ("launch-page-session-cookie", "launch-page-refetch",
                    "meetinghtml-index"):
            seen_bodies.append((text or "", url))
        if t is not None and ticket is None:
            # اولین ticket گرفته‌شده می‌ماند — جایگزین نمی‌شود، چون
            # خواندن دوباره صفحه ticket تازه می‌سازد و قبلی را کهنه می‌کند.
            ticket, ticket_source = t, name
        if a is not None and account_id is None:
            account_id = a
        if r is not None and rtmp_id is None:
            rtmp_id, rtmp_id_source = r, name
        if (t is not None and a is not None and r is not None
                and not pair_complete):
            # جفت کامل از یک خواندن واحد — کشف همین‌جا متوقف می‌شود.
            pair_complete = True
            paired_source = name
        attempts.append({
            "source": name, "url": redact_url(url),
            "status": status, "content_type": ctype or "",
            "size_bytes": len(text or ""),
            "ticket_found": t is not None,
            "ticket_length": len(t) if t else 0,
            "appinstance_found": (a is not None and r is not None),
            "rtmp_id_found": r is not None,
            "keyword_hits": hits, "note": note})
        log(f"  منبع {name}: وضعیت {status} | اندازه "
            f"{len(text or '')} بایت | ticket: "
            f"{'پیدا شد' if t is not None else 'نشد'} | appInstance: "
            f"{'پیدا شد' if (a is not None and r is not None) else 'نشد'}"
            f"{' | ' + note if note else ''}")
        return t, a, r

    def _finish():
        """نتیجه نهایی کشف — rtmp_url با شکل درست اجرای قبلی ساخته می‌شود."""
        rtmp_url = build_rtmp_url(host, rtmp_id, account_id or "7",
                                  style=url_style) if rtmp_id else None
        if paired_source:
            pairing_note = (f"ticket+appInstance from a single read "
                            f"({paired_source}); no further page reads "
                            f"after taking it")
        elif ticket and rtmp_id:
            pairing_note = (f"mixed: ticket from {ticket_source}, "
                            f"rtmp-id from {rtmp_id_source} "
                            f"(appInstance identifiers are stable; "
                            f"only the ticket is single-use)")
        else:
            pairing_note = "no ticket/rtmp-id pair found"
        return {"ticket": ticket, "ticket_source": ticket_source,
                "account_id": account_id,
                "account_id_present": bool(account_id),
                "rtmp_id": rtmp_id, "rtmp_id_source": rtmp_id_source,
                "rtmp_url": rtmp_url,
                "rtmp_url_source": (f"built from rtmp-id "
                                    f"({rtmp_id_source})"
                                    if rtmp_url else None),
                "paired_source": paired_source,
                "pairing_note": pairing_note,
                "attempts": attempts,
                "sources_tried": [a["source"] for a in attempts],
                "api": api_summary}

    # 1) بدنه نهایی مرحله ۱ (صفحه webrtc / Not Authorized) که قبلاً
    #    خوانده شد (بدون fetch اضافه). صفحه launch اولیه در قدم‌های
    #    2 و 3 دوباره خوانده می‌شود، پس جداگانه اینجا نیست.
    _record("final-page-webrtc", final_url, None, "", launch_body,
            note="final page body from step 1; no extra request")
    # 2) خواندن دوباره صفحه با کوکی BREEZESESSION=<session> — محتمل‌ترین
    #    جایی که سرور به‌جای صفحه launch، صفحه پخش‌کننده با ticket می‌دهد.
    try:
        st, ct, fin, b = _fetch_once(opener, original_url, timeout)
        _record("launch-page-session-cookie", fin, st, ct, b)
    except Exception as e:
        attempts.append({"source": "launch-page-session-cookie",
                         "url": redact_url(original_url), "status": None,
                         "content_type": "", "size_bytes": 0,
                         "ticket_found": False, "ticket_length": 0,
                         "appinstance_found": False, "rtmp_id_found": False,
                         "keyword_hits": [], "note": redact_text(str(e))})
        log(f"  منبع launch-page-session-cookie: خطا: {redact_text(str(e))}")
    if pair_complete:
        log(f"  جفت کامل ticket+appInstance از یک خواندن "
            f"({paired_source}) — کشف همین‌جا متوقف می‌شود؛ "
            f"دیگر هیچ صفحه‌ای خوانده نمی‌شود.")
        return _finish()
    # 3) خواندن دوباره با فقط کوکی‌های launch — فقط اگر هنوز هیچ
    #    ticketای گرفته نشده باشد؛ خواندن دوباره ticket را دوباره
    #    می‌سازد و ticket قبلی را کهنه می‌کند.
    if ticket is not None:
        log("  خواندن دوباره صفحه رد می‌شود — ticket گرفته شده و "
            "خواندن دوباره آن را کهنه می‌کند.")
        _skip_refetch = True
    else:
        _skip_refetch = False
    if not _skip_refetch:
        try:
            opener2 = _make_opener(page_jar, referer=original_url)
            st, ct, fin, b = _fetch_once(opener2, original_url, timeout)
            _record("launch-page-refetch", fin, st, ct, b)
        except Exception as e:
            attempts.append({"source": "launch-page-refetch",
                             "url": redact_url(original_url), "status": None,
                             "content_type": "", "size_bytes": 0,
                             "ticket_found": False, "ticket_length": 0,
                             "appinstance_found": False, "rtmp_id_found": False,
                             "keyword_hits": [], "note": redact_text(str(e))})
            log(f"  منبع launch-page-refetch: خطا: {redact_text(str(e))}")
        if pair_complete:
            log(f"  جفت کامل ticket+appInstance از یک خواندن "
                f"({paired_source}) — کشف همین‌جا متوقف می‌شود.")
            return _finish()
    # 5) meetinghtml/index.html — صفحه پخش‌کننده HTML5.
    mh_url = (f"{base}/common/meetinghtml/index.html"
              f"?timestamp={int(time.time() * 1000)}")
    if session:
        mh_url += "&session=" + urllib.parse.quote(session)
    try:
        st, ct, fin, b = _fetch_once(opener, mh_url, timeout)
        _record("meetinghtml-index", fin, st, ct, b)
    except Exception as e:
        attempts.append({"source": "meetinghtml-index",
                         "url": redact_url(mh_url), "status": None,
                         "content_type": "", "size_bytes": 0,
                         "ticket_found": False, "ticket_length": 0,
                         "appinstance_found": False, "rtmp_id_found": False,
                         "keyword_hits": [], "note": redact_text(str(e))})
        log(f"  منبع meetinghtml-index: خطا: {redact_text(str(e))}")
    if pair_complete:
        log(f"  جفت کامل ticket+appInstance از یک خواندن "
            f"({paired_source}) — کشف همین‌جا متوقف می‌شود.")
        return _finish()
    # 6) همه فایل‌های JS صفحه launch و meetinghtml (meetingLaunchIA.js و...).
    js_urls = []
    for src_body, src_base in seen_bodies:
        js_urls += _js_script_urls(src_body, src_base)
    js_urls += _js_script_urls(launch_body, final_url)
    # تکراری‌ها را حذف کن — در اجرای قبلی همان فایل‌های JS تا سه بار خوانده شدند.
    js_urls = list(dict.fromkeys(js_urls))
    for js_url in js_urls:
        try:
            st, ct, fin, b = _fetch_once(opener, js_url, timeout)
            _record("js-file", fin, st, ct, b,
                    note=f"script: {os.path.basename(urllib.parse.urlsplit(js_url).path)}")
        except Exception as e:
            attempts.append({"source": "js-file",
                             "url": redact_url(js_url), "status": None,
                             "content_type": "", "size_bytes": 0,
                             "ticket_found": False, "ticket_length": 0,
                             "appinstance_found": False,
                             "rtmp_id_found": False, "keyword_hits": [],
                             "note": redact_text(str(e))})
            log(f"  منبع js-file: خطا: {redact_text(str(e))}")
    if pair_complete:
        log(f"  جفت کامل ticket+appInstance از یک خواندن "
            f"({paired_source}) — کشف همین‌جا متوقف می‌شود.")
        return _finish()
    # 7) APIهای رسمی Adobe Connect (helpx.adobe.com).
    api_calls = [("api-common-info",
                  f"{base}/api/xml?action=common-info"),
                 ("api-sco-shortcuts",
                  f"{base}/api/xml?action=sco-shortcuts")]
    if sco_id_value:
        api_calls.append(("api-sco-info-sco-id",
                          f"{base}/api/xml?action=sco-info"
                          f"&sco-id={urllib.parse.quote(sco_id_value)}"))
    if rec_id:
        api_calls.append(("api-sco-info-recording-id",
                          f"{base}/api/xml?action=sco-info"
                          f"&sco-id={urllib.parse.quote(rec_id)}"))
    for name, api_url in api_calls:
        if session:
            sep = "&" if "?" in api_url else "?"
            api_url = api_url + sep + "session=" + urllib.parse.quote(session)
        try:
            st, ct, fin, b = _fetch_once(opener, api_url, timeout)
            parsed = _parse_api_xml(b)
            api_summary[name] = {
                "status_code": parsed["status_code"],
                "sco_id_present": bool(parsed["sco_id"]),
                "sco_account_id_present": bool(parsed["sco_account_id"]),
                "source_sco_id_present": bool(parsed["source_sco_id"]),
                "url_path_present": bool(parsed["url_path"]),
                "user_id_present": bool(parsed["user_id"]),
                "account_id_present": bool(parsed["account_id"]),
                "host_present": bool(parsed["host"])}
            if parsed["sco_id"] and parsed["sco_id"].isdigit():
                cand = parsed["sco_id"] + "-1"
                if rtmp_id is None:
                    rtmp_id, rtmp_id_source = cand, name + " (sco-id)"
                if account_id is None and parsed["sco_account_id"]:
                    account_id = parsed["sco_account_id"]
            if parsed["account_id"] and account_id is None:
                account_id = parsed["account_id"]
            _record(name, fin, st, ct, b,
                    note=f"api status={parsed['status_code']}")
        except Exception as e:
            attempts.append({"source": name,
                             "url": redact_url(api_url), "status": None,
                             "content_type": "", "size_bytes": 0,
                             "ticket_found": False, "ticket_length": 0,
                             "appinstance_found": False,
                             "rtmp_id_found": False, "keyword_hits": [],
                             "note": redact_text(str(e))})
            log(f"  منبع {name}: خطا: {redact_text(str(e))}")
    return _finish()


def _derive_rtmp_id(sco_id, rec_id):
    """تلاش برای استخراج rtmp-id از sco-id / recording_id.
    در اجرای واقعی، sco-id فقط 4 کاراکتر بود و recording_id هم
    الفبایی-عددی (مثل pzlv72c7izwm) است — هیچ‌کدام با الگوی
    عددی <digits>-<digits> جور نیست. پس فقط وقتی sco-id عددی و
    دست‌کم 6 رقم بود، فرضیه <sco-id>-1 برگردانده می‌شود (unproven)؛
    در غیر این صورت (None, دلیل) تا recorder آن را اختراع نکند."""
    sco = (sco_id or "").strip()
    if sco and re.fullmatch(r"\d{6,}", sco):
        return sco + "-1", "derived from numeric sco-id (UNPROVEN hypothesis)"
    return None, (
        f"no plausible derivation: sco-id length {len(sco)} "
        f"(not a numeric id of 6+ digits) and recording_id "
        f"{'is not numeric' if not (rec_id or '').isdigit() else 'is numeric'}"
        " — rtmp-id cannot be derived; supply --rtmp-url / --rtmp-id")


def build_rtmp_url(host, rtmp_id, account_id="7", style="new"):
    """آدرس RTMP برای NCFunc connect — اجرای قبلی (PROTOCOL.md §2):
    شکل درست (پیش‌فرض، style="new"):
        rtmp://<host>:1935/?rtmp://localhost:8506/
        flvplayeras3app/<acct>/<id>/output/
    یعنی `/?` و آدرس داخلی در کوئری؛ نام اپلیکیشن RTMP خالی است و
    دروازه WS آدرس داخلی را برای اتصال به localhost:8506 می‌خواند.
    شکل قدیمی اجرای قبلی (style="old") `rtmp://<host>:1935/rtmp//localhost:8506/...`
    بود و سرور واقعی آن را رد کرد: «Invalid application name
    (rtmp//localhost:8506/flvplayeras3app/...)» — FMS مسیر بعد از
    `:1935/` را نام اپلیکیشن می‌خواند. شکل قدیمی فقط برای تشخیص
    (با --connect-url-style old) نگه داشته شده است.
    account_id گروه اول appInstance است (در مشاهده واقعی: 7)؛ اگر
    معلوم نبود، پیش‌فرض 7 استفاده می‌شود و این در probe.json ثبت است."""
    if style == "old":
        return (f"rtmp://{host}:1935/rtmp//localhost:8506/"
                f"flvplayeras3app/{account_id}/{rtmp_id}/output/")
    return (f"rtmp://{host}:1935/?rtmp://localhost:8506/"
            f"flvplayeras3app/{account_id}/{rtmp_id}/output/")


def normalize_rtmp_url(url):
    """اگر یک آدرس RTMP به شکل قدیمی اجرای قبلی بود
    (`:1935/rtmp//localhost:8506/...`)، آن را به شکل درست `/?`
    تبدیل می‌کند و (new_url, True) برمی‌گرداند؛ در غیر این صورت
    (url, False). برای آدرس‌هایی که از صفحه/JS استخراج می‌شوند
    استفاده می‌شود — آدرس دستی --rtmp-url دست‌نخورده می‌ماند."""
    if not url:
        return url, False
    old = ":1935/rtmp//localhost:8506/"
    new = ":1935/?rtmp://localhost:8506/"
    if old in url:
        return url.replace(old, new, 1), True
    return url, False


def build_real_handshake_frames(ticket, rtmp_url, host="vc11.sbu.ac.ir",
                              fragment_video_packet=True,
                              reconnection=False):
    """هر 4 پیام handshake واقعی، دقیقاً به ترتیب ارسال مرورگر.
    swfUrl با timestamp جاری (میلی‌ثانیه) ساخته می‌شود، مثل مرورگر.
    پارامتر reconnection: اتصال اول reconnection:false
    می‌فرستد؛ اتصال‌های بعدی (مدیا، اتصال دوباره) ممکن است true لازم
    داشته باشند (فرضیه H3 از اجرای واقعی قبلی run 2: اتصال مدیا با
    ticket تازه و reconnection:false به gateway accepted نرسید).
    برمی‌گرداند لیست (label, kind, payload-text)."""
    ts = int(time.time() * 1000)
    swf_url = (f"https://{host}/common/meetinghtml/index.html"
               f"?timestamp={ts}")
    return [
        ("real-wsfunc-startHeartbeat", "text", json.dumps(
            {"type": "WSFunc", "method": "startHeartbeat", "value": True},
            ensure_ascii=False)),
        ("real-wsfunc-allowPacketDrop", "text", json.dumps(
            {"type": "WSFunc", "method": "allowPacketDrop", "value": False},
            ensure_ascii=False)),
        ("real-wsfunc-fragmentVideoPacket", "text", json.dumps(
            {"type": "WSFunc", "method": "fragmentVideoPacket",
             "value": bool(fragment_video_packet)},
            ensure_ascii=False)),
        ("real-ncfunc-connect", "text", json.dumps(
            {"type": "NCFunc", "method": "connect", "url": rtmp_url,
             "params": {"ticket": ticket or "", "reconnection": bool(reconnection),
                        "swfUrl": swf_url, "Recording": True}},
            ensure_ascii=False)),
    ]


# ---------------------------------------------------------------------------
# Keep-alive حلقه حالت پایدار (فرضیه از اسکرین‌شات بعدی)
# مرورگر (یک اتصال WS، 38.52 ثانیه، 2084 پیام):
#   سرور -> کلاینت: {"type":"WSFunc","method":"heartbeat"} ~هر 2 ثانیه
#   کلاینت -> سرور: {"type":"NCFunc","method":"call",
#                     "method-name":"@getStats","responderId":N} دقیقاً هر 5 ثانیه
#   سرور -> کلاینت: {"method":"onResponder","params":{"arg_0":{
#                     "code":"NetConnection.Call.Success","data":{...}}}}
#                     ~6-8 میلی‌ثانیه بعد از هر @getStats
# این حلقه «اولین پیام‌های بعد از connect» نیست — آن‌ها هنوز نامعلوم‌اند؛
# این فقط حلقه‌ای است که اتصال را بعد از پذیرش connect زنده نگه می‌دارد.
# ---------------------------------------------------------------------------
GETSTATS_INTERVAL_SECONDS = 5.0
GETSTATS_WAIT_FOR_SUCCESS_SECONDS = 10.0


def build_getstats_frame(responder_id):
    """یک فریم NCFunc call @getStats، دقیقاً با شکل مشاهده‌شده در مرورگر.
    responderId فقط یک شمارنده است و مقدار حساسی ندارد."""
    return json.dumps(
        {"type": "NCFunc", "method": "call", "method-name": "@getStats",
         "responderId": int(responder_id)},
        ensure_ascii=False)


class KeepAlive:
    """برنامه‌ریز @getStats: هر 5 ثانیه یک بار، با responderId افزایشی
    از 1. اولین ارسال 5 ثانیه بعد از handshake برنامه‌ریزی شده است.
    اگر تا 10 ثانیه بعد از handshake هیچ Connect.Success-like نیامد،
    حلقه با لاگ شروع می‌شود (fallback) تا recorder بیکار نماند و
    سرور idle Timeout ندهد؛ در این صورت first_sent_after_success=False
    ثبت می‌شود تا در تست مشخص باشد کدام ترتیب رخ داده است."""

    def __init__(self, interval=GETSTATS_INTERVAL_SECONDS,
                 wait_for_success=GETSTATS_WAIT_FOR_SUCCESS_SECONDS):
        self.interval = interval
        self.wait_for_success = wait_for_success
        self.responder_id = 0
        self.sent = 0
        self.next_due = None
        self.started_at = None
        self.first_sent_after_success = None
        self.waited_for_success = False

    def start(self):
        self.started_at = time.time()
        self.next_due = self.started_at + self.interval

    def due_in(self, now=None):
        if self.next_due is None:
            return None
        return max(0.0, self.next_due - (now if now is not None else time.time()))

    def maybe_send(self, ws, now, handshake_accepted):
        """اگر موعد @getStats رسیده، آن را می‌فرستد و dict آن را
        برمی‌گرداند؛ در غیر این صورت None. اگر Success هنوز نیامده و
        مهلت fallback نگذشته، ارسال 1 ثانیه به تعویق می‌افتد."""
        if self.next_due is None or now < self.next_due:
            return None
        if not handshake_accepted and self.started_at is not None \
                and (now - self.started_at) < self.wait_for_success:
            self.waited_for_success = True
            self.next_due = now + 1.0
            return None
        self.responder_id += 1
        payload = build_getstats_frame(self.responder_id)
        ws.send_text(payload)
        self.sent += 1
        if self.first_sent_after_success is None:
            self.first_sent_after_success = bool(handshake_accepted)
        self.next_due = now + self.interval
        return {"responder_id": self.responder_id, "payload": payload}

    def next_responder_id(self):
        """شمارنده مشترک NCFunc callها: @getStats و callهای playback
        (startLoadEditInfo / preloadStreams) یک responderId سراسری دارند —
        مثل مرورگر که responderIdهای @getStats پشت سر هم زیاد می‌شوند."""
        self.responder_id += 1
        return self.responder_id

    def summary(self):
        return {
            "getstats_sent": self.sent,
            "getstats_interval_seconds": self.interval,
            "first_getstats_after_connect_success": self.first_sent_after_success,
            "waited_for_connect_success": self.waited_for_success,
            "last_responder_id": self.responder_id,
        }



# ---------------------------------------------------------------------------
# Playback توالی واقعی Play-click (شواهد مرورگر، جایگزین فرضیه قبلی)
# پیام‌های واقعی کلیک Play (31 پیام Sent، یک اتصال، 12:06:35–12:06:57):
#   createNetStream nsID_3 mediaAvailable:false -> play f1stage2
#     (start:0, length:-1, reset:3)
#   createNetStream nsID_4 mediaAvailable:false -> play f1chat0
#   createNetStream nsID_5 mediaAvailable:false -> play f1content1
#   play transcriptstream روی nsID_2 (ساخته‌شده در جای دیگر)
#   createNetStream nsID_6 mediaAvailable:false (play آن در پنجره نیست)
#   ~18 ثانیه بعد: createNetStream nsID_7 mediaAvailable:true
#     (+ streamName "*/camer…" بریده‌شده) -> receiveAudio(true) ->
#     play cameraVoip_1_3 (start:0.128, length:-1) -> receiveAudio(true)
#   بعد: destroySharedObject "public/all/4/videoPodNonPersistent" و
#   pause nsID_7 pause:true isSeeking:false (ظاهراً pause دستی کاربر —
#   تقلید نمی‌شود).
# پس: هیچ play indexstreamای نیست (حذف شد)؛ استریم‌های داده اول و AV
# آخر play می‌شوند؛ play با فیلدهای سطح بالا streamName/start/length/
# reset است (نه params.arg_* فرضیه قبلی)؛ AV فقط receiveAudio دارد
# (قبل و بعد از play)، نه receiveVideo.
# receiveVideo اضافه شد (فرضیه، نه مشاهده): در اجرای واقعی
# اجرای قبلی، فقط receiveAudio فرستاده شد و 0 فریم باینری رسید؛ در معنای RTMP
# کلاینت باید ویدیو را هم subscribe کند و مرورگر ویدیو را پخش می‌کرد.
# واحد start: startTime ایندکس میلی‌ثانیه است، start در
# play ثانیه است (startTime تقسیم بر 1000)؛ اجرای قبلی آن را وارونه
# فرستاد و سرور start=158.0 را 158 ثانیه خواند (اولین pacingTick
# 158821). انتظار StreamCreated: receiveAudio/play فقط بعد
# از onStatus Success/StreamCreated همان nsId فرستاده می‌شوند؛ اجرای
# اجرای قبلی با burst چهارپیامی ده خطای «Failed to parse input message» گرفت.
# نام استریم‌ها مختص هر ضبط‌اند و فقط از ایندکس سرور (onMetaData /
# playEvent با {streamName, streamType, startTime}) یاد گرفته می‌شوند.
# اگر ایندکس نیامد، چیزی play نمی‌شود و نامی اختراع نمی‌شود.
# فقط درخواست ایندکس (createNetStream nsID_0 + startLoadEditInfo +
# preloadStreams) هنوز از PROTOCOL.md §4 است و فرضیه باقی می‌ماند —
# چون آن پیام‌ها روی اتصال‌های موازی دیگر مرورگر بوده‌اند.
# با --no-playback خاموش می‌شود.
#
# unpause بعد از play AV (شواهد مرورگر):
#   {"type":"NSFunc","method":"pause","nsId":"nsID_7","pause":false}
# روی nsId استریم AV. با --no-unpause خاموش می‌شود. pause:true هرگز
# فرستاده نمی‌شود.
# fallback nsID_7 حذف شد: اگر هیچ استریم AVای play نشده،
# هیچ pauseای فرستاده نمی‌شود (در اجرای واقعی قبلی سرور به pause روی
# nsID_7 ساخته‌نشده، onError «Net Stream not found» داد).
# ---------------------------------------------------------------------------
MEDIA_STREAM_TYPES = ("cameraVoip", "screenshare")
# نام استریم‌های داده (ثابت‌های مشاهده‌شده در مرورگر، نه مختص
# یک ضبط): مرورگر واقعی در Play-click اول این چهار استریم را play
# می‌کند (f1stage2، f1chat0، f1content1، بعد transcriptstream) و
# شماره اسلاید PDF روی f1content1 می‌آید (setPdfContentSo). این نام‌ها
# در ایندکس سرور نیستند، پس هرگز از ایندکس گرفته نمی‌شوند و نام
# دیگری هم اختراع نمی‌شود؛ فقط همین چهار نام، فقط روی اتصال control.
# اصلاح نام‌ها (اثبات زنده pjkr2p55u5j6): نام‌های f1* غلط
# بودند و سرور برای هر سه NetStream.Play.StreamNotFound می‌داد، پس
# هیچ رویداد صفحه‌ای نمی‌رسید. نام درست از layoutManagerSerialized
# خود ضبط می‌آید (indexInfo.fileName مثل FtContent1 → ftcontent1)؛
# این چهار نام فقط fallback اصلاح‌شده‌اند.
DATA_STREAM_NAMES = ("ftstage2", "ftchat0", "ftcontent1",
                     "transcriptstream")
INDEX_WAIT_SECONDS = 10.0
# مهلت هشدار برای رسیدن StreamCreated هر nsId؛ اگر در این مدت
# نیامد، یک بار لاگ می‌شود و receiveAudio/play همان استریم نگه داشته
# می‌شوند (منتظر می‌مانیم، play نمی‌فرستیم).
STREAM_CREATED_WAIT_SECONDS = 5.0


def _redact_obj(obj):
    """مقادیر رشته‌ای یک object را با redact_text می‌پوشاند (بازگشتی) —
    برای لاگ پیام‌های ارسالی : اگر جایی مقداری شبه‌توکن بود،
    پوشانده می‌شود؛ پیام‌های playback اصلاً توکن ندارند، ولی احتیاط
    حفظ می‌شود."""
    if isinstance(obj, dict):
        return {k: _redact_obj(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_redact_obj(v) for v in obj]
    if isinstance(obj, str):
        return redact_text(obj)
    return obj


def _is_av_stream(stream):
    """استریم صوتی/تصویری است؟ بر اساس نام (cameraVoip_1_3 در
    مرورگر واقعی) یا streamType. بقیه استریم‌ها (f1stage2، f1chat0،
    f1content1، transcriptstream، ...) استریم داده/محتوا هستند و
    الگوی play متفاوتی دارند (بدون receiveAudio، mediaAvailable:false)."""
    name = (stream.get("streamName") or "")
    stype = (stream.get("streamType") or "")
    return (stype in MEDIA_STREAM_TYPES
            or name.startswith(("cameraVoip", "screenshare", "camera"))
            or stype.startswith(("cameraVoip", "screenshare")))


def parse_binary_frame(payload):
    """یک فریم باینری را طبق PROTOCOL.md §5 پارس می‌کند:
    [1B type][4B BE timestamp ms][4B BE nsIdLen][nsId ascii][FLV tag body]
    type: 0x03=audio (Nellymoser)، 0x04=video (VP6)، 0x01=fragment
    (وقتی fragmentVideoPacket=true است). اگر چیدمان نخورد، None."""
    if not isinstance(payload, (bytes, bytearray)) or len(payload) < 9:
        return None
    ns_len = struct.unpack(">I", bytes(payload[5:9]))[0]
    if ns_len <= 0 or ns_len > 64 or len(payload) < 9 + ns_len:
        return None
    try:
        ns_id = bytes(payload[9:9 + ns_len]).decode("ascii")
    except Exception:
        return None
    if not ns_id or not all(32 <= ord(c) < 127 for c in ns_id):
        return None
    return {"type": int(payload[0]),
            "timestamp_ms": struct.unpack(">I", bytes(payload[1:5]))[0],
            "ns_id": ns_id, "ns_id_len": ns_len,
            "body": bytes(payload[9 + ns_len:])}


def build_create_netstream_frame(ns_id, media_available=False,
                                 stream_name=None):
    """شکل دقیق مشاهده‌شده در مرورگر (Play-click):
    {"type":"NCFunc","method":"createNetStream","nsId":"nsID_3",
     "mediaAvailable":false} — برای استریم AV (nsID_7) مقدار true است.
    فیلد streamName استریم AV در اسکرین‌شات تازه مرورگر
    (همان ضبط phodejzzmc7t، فیلتر Sent) کامل دیده شد:
    {"type":"NCFunc","method":"createNetStream","nsId":"nsID_7",
     "mediaAvailable":true,"streamName":"*/cameraVoip_1_3"} — یعنی
    نام bare با پیشوند "*/" (wildcard). استریم‌های داده streamName
    ندارند (فقط mediaAvailable:false). اگر stream_name داده نشد،
    فیلد streamName اصلاً در JSON نمی‌آید (نه null)."""
    _obj = {"type": "NCFunc", "method": "createNetStream", "nsId": ns_id,
            "mediaAvailable": bool(media_available)}
    if stream_name is not None:
        _obj["streamName"] = stream_name
    return (f"playback-createNetStream-{ns_id}", "text", json.dumps(
        _obj, ensure_ascii=False))


def build_nc_call_frame(method_name, ns_id, responder_id=None):
    obj = {"type": "NCFunc", "method": "call", "method-name": method_name,
           "nsId": ns_id}
    if responder_id is not None:
        obj["responderId"] = int(responder_id)
    return (f"playback-call-{method_name}", "text", json.dumps(
        obj, ensure_ascii=False))


def _played_stream_name(raw_name, play_name_slash="strip"):
    """نام استریمی که در پیام NSFunc play فرستاده می‌شود:
    به‌طور پیش‌فرض (strip) یک «/» اول نام حذف می‌شود. درس اجرای واقعی
    اجرای قبلی (ضبط ptqo518cy6su): ایندکس نام را «/cameraVoip_0_3» می‌دهد،
    ولی مرورگر واقعی «cameraVoip_1_3» (بدون «/»)، «f1stage2» و
    «f1content1» را play می‌کند — همه بدون «/». سرور به play با «/» هم
    Play.Start می‌دهد (در توضیحش نام بدون «/» است)، ولی مسیریابی مدیا
    ممکن است دقیقاً نام bare منتشرشده را بخواهد. فقط یک «/» اول حذف
    می‌شود؛ نام بدون «/» و نام «indexstream» دست نمی‌خورند. با keep،
    نام خام ایندکس همان‌طور فرستاده می‌شود (رفتار قبلی و قبل)."""
    if (play_name_slash == "strip" and isinstance(raw_name, str)
            and raw_name.startswith("/")):
        return raw_name[1:]
    return raw_name


def build_ns_play_frame(ns_id, stream_name, start=0, length=-1, reset=3,
                        play_name_slash="strip", media_available=None):
    """شکل دقیق مشاهده‌شده در مرورگر (Play-click)، با فیلدهای
    سطح بالا (نه params.arg_* که فرضیه قبلی بود):
    {"type":"NSFunc","method":"play","nsId":"nsID_3",
     "streamName":"f1stage2","start":0,"length":-1,"reset":3}
    streamName فرستاده‌شده همان نام play است (به‌طور پیش‌فرض
    بدون «/» اول؛ رجوع به _played_stream_name)؛ label هم همان نام
    فرستاده‌شده را نشان می‌دهد و نام خام ایندکس فقط در media_played
    (streamName) و index_streams می‌ماند.
    فیلد mediaAvailable و مقدار reset به‌ازای نوع استریم
    فرق می‌کنند (اسکرین‌شات کامل تازه مرورگر، همان ضبط
    phodejzzmc7t): play استریم AV برابر
    {"type":"NSFunc","method":"play","nsId":"nsID_7",
     "streamName":"cameraVoip_1_3","start":0.231,"length":-1,
     "reset":1,"mediaAvailable":true} و play استریم داده برابر
    {"type":"NSFunc","method":"play","nsId":"nsID_4",
     "streamName":"f1chat0","start":0,"length":-1,"reset":3,
     "mediaAvailable":false} است — یعنی AV با reset:1 و
    mediaAvailable:true، داده با reset:3 و mediaAvailable:false.
    اگر media_available داده نشد (None)، فیلد mediaAvailable اصلاً
    در JSON نمی‌آید (رفتار قبلی و قبل — برای سازگاری تست‌های قدیمی)."""
    played = _played_stream_name(stream_name, play_name_slash)
    _obj = {"type": "NSFunc", "method": "play", "nsId": ns_id,
            "streamName": played, "start": start, "length": length,
            "reset": reset}
    if media_available is not None:
        _obj["mediaAvailable"] = bool(media_available)
    return (f"playback-play-{played}", "text", json.dumps(
        _obj, ensure_ascii=False))


def build_ns_receive_frame(ns_id, method):
    """شکل دقیق مشاهده‌شده در مرورگر (Play-click):
    {"type":"NSFunc","method":"receiveAudio","nsId":"nsID_7",
     "action":true} — فیلد سطح بالا action، نه params.arg_0."""
    return (f"playback-{method}-{ns_id}", "text", json.dumps(
        {"type": "NSFunc", "method": method, "nsId": ns_id,
         "action": True}, ensure_ascii=False))


def build_ns_pause_frame(ns_id, pause, is_seeking=None):
    """شکل دقیقِ مشاهده‌شده در مرورگر (بدون params):
    {"type":"NSFunc","method":"pause","nsId":"nsID_7","pause":false}
    و برای pause:true یک فیلد isSeeking:false هم دارد. recorder فقط
    pause:false می‌فرستد؛ pause:true هرگز ساخته/فرستاده نمی‌شود."""
    obj = {"type": "NSFunc", "method": "pause", "nsId": ns_id,
           "pause": bool(pause)}
    if is_seeking is not None:
        obj["isSeeking"] = bool(is_seeking)
    return (f"playback-pause-{pause}-{ns_id}", "text", json.dumps(
        obj, ensure_ascii=False))


def _find_duration(obj):
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == "duration" and isinstance(v, (int, float)):
                return float(v)
            r = _find_duration(v)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = _find_duration(v)
            if r is not None:
                return r
    return None


def _find_index_streams(obj):
    """هر dictای که streamName دارد را به‌عنوان یک استریم ایندکس برمی‌گرداند
    (playEvent.arg_2[] در PROTOCOL.md §4: {streamName, streamType,
    startTime})."""
    found = []
    if isinstance(obj, dict):
        if isinstance(obj.get("streamName"), str):
            found.append({"streamName": obj["streamName"],
                          "streamType": obj.get("streamType", ""),
                          "startTime": obj.get("startTime", 0)})
        for v in obj.values():
            found.extend(_find_index_streams(v))
    elif isinstance(obj, list):
        for v in obj:
            found.extend(_find_index_streams(v))
    return found


def _as_int(value):
    """مقدار را به int تبدیل می‌کند (رشته «34» و float 34.0 هم
    قبول‌اند)؛ اگر نشد None. برای tPgNum/totalSlides که در JSON گاهی
    رشته‌اند و گاهی عدد."""
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value)
    if isinstance(value, str):
        try:
            return int(float(value.strip()))
        except Exception:
            return None
    return None


def _as_float_ms(value):
    """مقدار زمان (میلی‌ثانیه) را به float تبدیل می‌کند؛ اگر
    نشد None."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.strip())
        except Exception:
            return None
    return None


def _walk_dicts(obj):
    """همه dictهای داخل یک object (تو در تو، در لیست‌ها هم) را
    به ترتیب دیدن برمی‌گرداند؛ برای پیدا کردن memento با tPgNum که
    عمق دقیقش در پیام setPdfContentSo معلوم نیست."""
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _walk_dicts(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk_dicts(v)



def parse_memento_string(value):
    """memento رشته‌ای setPdfContentSo را پارس می‌کند:
    "|rotn-0|tPgNum-14|bPgNum-15|tPgPct-0|bPgPct-0.01|zmR-1.36|...".
    tPgNum صفرمبنا است (صفحه بالای viewport منهای ۱) و bPgNum
    شمارهٔ یک‌مبنای صفحه پایین viewport است (برابر t+1 یا t+2).
    صفحه رندرشده از rendered_page می‌آید (رجوع به آن): bPgNum،
    چون در اسکرول اول b جلو می‌رود و t بعد دنبالش می‌آید.
    برمی‌گرداند {"t_page", "b_page", "t_pct", "b_pct"} یا None."""
    if not isinstance(value, str) or "tPgNum-" not in value:
        return None
    def _num(key, cast):
        _m = re.search(r"(?:^|\|)" + key + r"-(-?[0-9]*\.?[0-9]+)",
                       value)
        if not _m:
            return None
        try:
            return cast(_m.group(1))
        except Exception:
            return None
    _t = _num("tPgNum", int)
    if _t is None:
        return None
    return {"t_page": _t, "b_page": _num("bPgNum", int),
            "t_pct": _num("tPgPct", float),
            "b_pct": _num("bPgPct", float)}


def rendered_page(t_page, b_page):
    """صفحه‌ای که در ویدیو رندر می‌شود، از tPgNum/bPgNum.

    شواهد pjkr2p55u5j6 (دو اجرا): با صفحه = tPgNum+1 صفحه‌های
    ۲، ۷، ۱۲، ۱۷، ۲۲ و ۲۷ اصلاً در ویدیو نیامدند و بقیه دیر
    عوض شدند، چون استاد اسکرول می‌کند: اول صفحه تازه از پایین
    viewport دیده می‌شود (bPgNum جلو می‌رود: ۴۵۷٫۶ ثانیه b=2 با
    t=0؛ ۸۰۸٫۷ b=6 با t=4؛ ۲۱۵۹٫۷ b=16 با t=14؛ ۲۴۳۰ b=21 با
    t=19) و tPgNum فقط وقتی جلو می‌رود که بالای viewport از
    صفحه قبلی رد شده باشد. پس محتوای تازه‌ای که استاد نشان
    می‌دهد/درباره‌اش حرف می‌زند صفحه پایین (bPgNum) است و همان
    رندر می‌شود؛ tPgNum+1 فقط fallback وقتی bPgNum نیست یا
    نامعتبر است. هر دو مقدار خام در slides.json ثبت می‌شوند تا
    این انتخاب در اجرای بعدی قابل راستی‌آزمایی باشد."""
    try:
        _t = int(t_page)
    except (TypeError, ValueError):
        _t = None
    try:
        _b = int(b_page)
    except (TypeError, ValueError):
        _b = None
    if _b is not None and _b >= 1 and (_t is None or _b >= _t + 1):
        return _b
    if _t is not None:
        return _t + 1
    return _b


def derive_data_stream_names(obj):
    """نام استریم‌های داده (پادها) را از رویداد layout خود
    ضبط می‌گیرد: layoutManagerSerialized (و podAdded/
    roomLayoutChanged اگر آمدند) در modules هر layout،
    indexInfo.fileName دارد (مثل FtChat0/FtContent1/FtStage2)؛ نام
    استریم همان با حروف کوچک است (ftchat0/ftcontent1/ftstage2).
    fileName تهی (مثل FtPeopleList/FtTitle) رد می‌شود؛ هر نام فقط
    یک بار، به ترتیب دیدن. تابع خالص است."""
    _names = []
    try:
        for _d in _walk_dicts(obj):
            _ii = _d.get("indexInfo")
            if not isinstance(_ii, dict):
                continue
            _fn = _ii.get("fileName")
            if not isinstance(_fn, str) or not _fn.strip():
                continue
            _n = _fn.strip().lower()
            if re.fullmatch(r"ft[a-z]+\d*", _n) and _n not in _names:
                _names.append(_n)
    except Exception:
        pass
    return _names


def parse_register_so_events(obj):
    """ثبت‌های __registerSo__ را استخراج می‌کند:
    arg_2 لیستی از {"soEventName", "soName", "soPersist"} است؛ مثلاً
    {"soEventName": "setPdfContentSo",
     "soName": "public/all/13_pdfContent8"} یعنی رویدادهای صفحه روی
    همین nsId مال سند ctID=13 هستند. برمی‌گرداند لیست
    {"so_name", "so_event_name", "ct_id"} (ct_id از پیشوند عددی
    بخش آخر soName؛ اگر نبود None). تابع خالص است."""
    _out = []
    try:
        if not isinstance(obj, dict):
            return []
        params = obj.get("params")
        if not isinstance(params, dict):
            return []
        if params.get("arg_1") != "__registerSo__":
            return []
        _arg2 = params.get("arg_2")
        if not isinstance(_arg2, list):
            return []
        for _it in _arg2:
            if not isinstance(_it, dict):
                continue
            _so = _it.get("soName")
            if not isinstance(_so, str) or not _so:
                continue
            _m = re.search(r"/(\d+)_", _so)
            _out.append({"so_name": _so,
                         "so_event_name": _it.get("soEventName"),
                         "ct_id": int(_m.group(1)) if _m else None})
    except Exception:
        return []
    return _out


def parse_pdf_slide_events(obj):
    """رویدادهای تغییر صفحه PDF (setPdfContentSo) را استخراج
    می‌کند. شکل واقعی (اثبات زنده pjkr2p55u5j6، روی ftcontent1):
    playEvent/onData با arg_1 برابر "setPdfContentSo" و arg_2 لیست
    تغییرها؛ تغییر memento یک رشته است
    ("|rotn-0|tPgNum-14|bPgNum-15|...") و uID تغییر جداگانه‌ای است.
    page از rendered_page می‌آید (bPgNum، صفحه پایین viewport که
    در اسکرول اول جلو می‌رود) و t_page/b_page خام می‌مانند. شکل dict قدیمی (memento به‌صورت dict با
    tPgNum) هم به‌عنوان fallback پارس می‌شود. time_ms از
    params.arg_0.time می‌آید (زمان کلاس، میلی‌ثانیه)؛ اگر نبود None
    است و درایور رویداد را رد می‌کند. تابع خالص است."""
    try:
        if not isinstance(obj, dict):
            return []
        params = obj.get("params")
        if not isinstance(params, dict):
            return []
        if params.get("arg_1") != "setPdfContentSo":
            return []
        _arg0 = params.get("arg_0")
        _time = None
        if isinstance(_arg0, dict):
            _time = _as_float_ms(_arg0.get("time"))
        _arg2 = params.get("arg_2")
        _uid = None
        if isinstance(_arg2, list):
            for _ch in _arg2:
                if isinstance(_ch, dict) and _ch.get("name") == "uID":
                    _uid = _as_int(_ch.get("newValue"))
        events = []
        if isinstance(_arg2, list):
            for _ch in _arg2:
                if not isinstance(_ch, dict):
                    continue
                if _ch.get("name") != "memento":
                    continue
                _nv = _ch.get("newValue")
                if isinstance(_nv, str):
                    _m = parse_memento_string(_nv)
                    if _m is not None:
                        events.append(
                            {"time_ms": _time,
                             "page": rendered_page(_m["t_page"], _m["b_page"]),
                             "t_page": _m["t_page"],
                             "b_page": _m["b_page"],
                             "t_pct": _m["t_pct"],
                             "b_pct": _m["b_pct"], "uid": _uid})
                elif isinstance(_nv, dict) and "tPgNum" in _nv:
                    _tp = _as_int(_nv.get("tPgNum"))
                    if _tp is not None:
                        events.append(
                            {"time_ms": _time,
                             "page": rendered_page(
                                 _tp, _as_int(_nv.get("bPgNum"))),
                             "t_page": _tp,
                             "b_page": _as_int(_nv.get("bPgNum")),
                             "uid": _uid})
        if not events:
            for _d in _walk_dicts(_arg2):
                if "tPgNum" not in _d:
                    continue
                _tp = _as_int(_d.get("tPgNum"))
                if _tp is None:
                    continue
                events.append({"time_ms": _time,
                               "page": rendered_page(
                                   _tp, _as_int(_d.get("bPgNum"))),
                               "t_page": _tp,
                               "b_page": _as_int(_d.get("bPgNum")),
                               "uid": _d.get("uID", _uid)})
        return events
    except Exception:
        return []


_DOC_FIELD_KEYS = ("theName", "theSuffix", "theType", "theUrl",
                   "scoID", "scoPath", "originatingSco",
                   "registerContentUrl", "playbackFileName",
                   "playbackFileNameHTMLClient", "fileSize",
                   "totalSlides", "contentW", "contentH",
                   "version", "supportsPlaybackContentOutputPath")
_SECRET_QUERY_KEYS = ("session", "token", "ticket", "auth",
                      "password", "key")


def sanitize_document_fields(doc):
    """مقدارهای غیرمحرمانهٔ documentDescriptor برای تشخیص سند
    بدون downloadUrl (مثل Arzyaabi.pptx): فقط کلیدهای سفیدفهرست،
    پارامترهای محرمانهٔ query حذف، مقدار بلند بریده. تابع خالص."""
    _out = {}
    if not isinstance(doc, dict):
        return _out
    for _k in _DOC_FIELD_KEYS:
        _v = doc.get(_k)
        if _v is None or isinstance(_v, (dict, list)):
            continue
        if isinstance(_v, str):
            if "?" in _v:
                _base, _q = _v.split("?", 1)
                _keep = []
                for _pair in _q.split("&"):
                    _qk = _pair.split("=", 1)[0].lower()
                    if any(_s in _qk for _s in _SECRET_QUERY_KEYS):
                        continue
                    _keep.append(_pair)
                _v = _base + (("?" + "&".join(_keep)) if _keep
                              else "")
            _v = _v[:300]
        _out[_k] = _v
    return _out


def parse_content_so_events(obj):
    """رویدادهای setContentSo (ContentManagerId_Mainstream) را
    از یک فریم متنی پارس‌شده استخراج می‌کند. شکل واقعی از ضبط
    محاسبات (lecture1-vmtest.text.jsonl): playEvent/onData با
    arg_1 برابر "setContentSo" و arg_2 لیستی از تغییرها
    {"code": "change"/"delete", "name": <ctID یا "maxCTID">,
    "newValue": {...}, "oldValue": {...}}؛ newValue با
    documentDescriptor یعنی سند (theName، totalSlides)، با
    shareType "screen" و screenDescriptor یعنی اشتراک صفحه
    (streamID)، با shareType "wb" و whiteboardDescriptor یعنی
    وایت‌برد (theName). برمی‌گرداند لیست {"action": "share"/"delete",
    "kind": "document"/"screenshare"/"whiteboard", "name",
    "total_slides", "time_ms", "ct_id"}؛ تغییرهای maxCTID/version
    (بدون newValue محتوایی) رد می‌شوند. اگر arg_1 برابر
    "setContentSo" نباشد (مثلاً "__registerSo__" که soEventName آن
    setContentSo است)، لیست خالی است. تابع خالص است و هرگز استثنا
    نمی‌دهد."""
    try:
        if not isinstance(obj, dict):
            return []
        params = obj.get("params")
        if not isinstance(params, dict):
            return []
        if params.get("arg_1") != "setContentSo":
            return []
        _arg0 = params.get("arg_0")
        _time = None
        if isinstance(_arg0, dict):
            _time = _as_float_ms(_arg0.get("time"))
        _arg2 = params.get("arg_2")
        if not isinstance(_arg2, list):
            return []
        events = []
        for _ch in _arg2:
            if not isinstance(_ch, dict):
                continue
            _code = _ch.get("code")
            if _code not in ("change", "delete"):
                continue
            # newValue برای change، oldValue برای delete منبع حقیقت است.
            _val = _ch.get("newValue") if _code == "change" \
                else _ch.get("oldValue")
            if not isinstance(_val, dict):
                continue
            _ct = _as_int(_val.get("ctID"))
            # phase و بود/نبود oldValue برای تشخیص فعال‌شدن:
            # دسته snapshot شروع ضبط oldValue ندارد؛ change تکراری
            # محتوای فعال oldValue دارد (رجوع به یادداشت VERSION).
            _old = _ch.get("oldValue")
            _extra = {"phase": _val.get("phase"),
                      "had_old_value": isinstance(_old, dict),
                      "old_phase": (_old.get("phase")
                                    if isinstance(_old, dict)
                                    else None)}
            if isinstance(_val.get("documentDescriptor"), dict):
                _doc = _val["documentDescriptor"]
                _name = _doc.get("theName")
                if not isinstance(_name, str) or not _name:
                    continue
                # آدرس دانلود PDF و مسیرهای محتوای تبدیل‌شده
                # (pdf2swf) هم در رویداد می‌ماند تا دانلود PDF حین
                # ضبط ممکن شود؛ contentOutputPath/playback... به
                # محتوای SWF اشاره می‌کنند، نه تصویر صفحه (رجوع به
                # یادداشت قبلی در download_share_pod_pdf).
                # شکار downloadUrl: بعضی سندها (Arzyaabi.pptx
                # در piwwwm3lmxbq، فعال ۰ تا ۱۴۲۹٫۶ ثانیه) در
                # رویداد فعال‌سازی‌شان downloadUrl نداشتند و اصلاً
                # دانلود نشدند. آدرس ممکن است در خود _val، در
                # documentDescriptorِ oldValue (change تکراری)، یا
                # تودرتو در توصیف سند باشد؛ همه جست‌وجو می‌شوند.
                # URL حدس زده نمی‌شود. کلیدهای رویداد (فقط نام
                # کلیدها، بدون مقدار و بدون توکن) هم می‌ماند تا اگر
                # باز هم پیدا نشد، تشخیص بعدی ممکن باشد.
                _dl_url = None
                _old_doc = (_old.get("documentDescriptor")
                            if isinstance(_old, dict) else None)
                for _src in (_doc, _val, _old_doc, _old):
                    if isinstance(_src, dict) and isinstance(
                            _src.get("downloadUrl"), str) \
                            and _src.get("downloadUrl"):
                        _dl_url = _src["downloadUrl"]
                        break
                if not _dl_url:
                    for _d in _walk_dicts(_val):
                        if isinstance(_d.get("downloadUrl"), str) \
                                and _d.get("downloadUrl"):
                            _dl_url = _d["downloadUrl"]
                            break
                if not _dl_url and isinstance(_old, dict):
                    for _d in _walk_dicts(_old):
                        if isinstance(_d.get("downloadUrl"), str) \
                                and _d.get("downloadUrl"):
                            _dl_url = _d["downloadUrl"]
                            break
                _event_keys = {
                    "value_keys": sorted(
                        str(_k) for _k in _val.keys()),
                    "document_keys": sorted(
                        str(_k) for _k in _doc.keys()),
                    "old_value_keys": sorted(
                        str(_k) for _k in _old.keys())
                    if isinstance(_old, dict) else [],
                    "change_keys": sorted(
                        str(_k) for _k in _ch.keys())}
                events.append({"action": ("share" if _code == "change"
                                         else "delete"),
                               "kind": "document", "name": _name,
                               "total_slides": _as_int(
                                   _doc.get("totalSlides")),
                               "time_ms": _time, "ct_id": _ct, **_extra,
                               "download_url": _dl_url,
                               "document_fields":
                                   sanitize_document_fields(_doc),
                               "event_keys": _event_keys,
                               "content_output_path": (
                                   _doc.get("contentOutputPath")
                                   if isinstance(
                                       _doc.get("contentOutputPath"),
                                       str) else None),
                               "playback_content_output_path": (
                                   _doc.get("playbackContentOutputPath")
                                   if isinstance(
                                       _doc.get(
                                           "playbackContentOutputPath"),
                                       str) else None)})
            elif _val.get("shareType") == "screen":
                _sd = _val.get("screenDescriptor")
                _name = (_sd.get("streamID") if isinstance(_sd, dict)
                         else None)
                if not isinstance(_name, str) or not _name:
                    continue
                events.append({"action": ("share" if _code == "change"
                                         else "delete"),
                               "kind": "screenshare", "name": _name,
                               "total_slides": None,
                               "time_ms": _time, "ct_id": _ct,
                               **_extra})
            elif (_val.get("shareType") == "wb"
                    or isinstance(_val.get("whiteboardDescriptor"), dict)):
                _wd = _val.get("whiteboardDescriptor")
                _name = (_wd.get("theName") if isinstance(_wd, dict)
                         else None)
                if not isinstance(_name, str) or not _name:
                    continue
                events.append({"action": ("share" if _code == "change"
                                         else "delete"),
                               "kind": "whiteboard", "name": _name,
                               "total_slides": None,
                               "time_ms": _time, "ct_id": _ct,
                               **_extra})
        return events
    except Exception:
        return []


def full_end_check(now, *, index_received, index_duration,
                   playback_started_at, played_nsids, stopped_nsids,
                   last_binary_at, idle_seconds=None,
                   grace_seconds=None, media_seconds=None,
                   media_complete_since=None,
                   media_complete_grace_seconds=None,
                   all_segments_done=None, effective_duration=None):
    """منطق خالص پایان ضبط کامل (--full)، بدون وابستگی به
    حلقه ضبط (تا در تست واحد با زمان‌های ساختگی بررسی شود).
    برمی‌گرداند (end_reason_or_None, cap_deadline_or_None):
    - cap_deadline = playback_started_at + index_duration + grace
      (فقط وقتی ایندکس رسیده است؛ سقف ایمنی (ج)).
    - "duration_cap" وقتی now به cap_deadline رسید.
    - "all_segments_done" : وقتی همه سگمنت‌ها تمام شده‌اند
      (done یا dead — پنجره سگمنت مرده به control واگذار شده است).
      این پایان اصلی حالت سگمنت است وقتی دم کلاس سکوت است و مدیا
      هرگز به مدت ایندکس نمی‌رسد.
    - "media_complete" (پایان اصلی، اجرای قبلی): وقتی media_seconds
      (بیشینه موقعیت مدیا از روی timestamp باینری) به مدت ایندکس
      رسید و از آن لحظه دست‌کم media_complete_grace_seconds
      (پیش‌فرض 60 ثانیه، برای فریم‌های دیررس) گذشته باشد.
      با تلورانس MEDIA_COMPLETE_TOLERANCE_SECONDS (۲ ثانیه):
      اگر مدیا فقط چند میلی‌ثانیه از مدت ایندکس کم آورد، باز هم
      media_complete است (در اجرای واقعی قبلی، ۲۹ میلی‌ثانیه
      کمبود باعث شد ضبط تا سقف +300 ثانیه منتظر بماند).
      اگر effective_duration داده شده باشد (انتهای آخرین
      استریم، وقتی دم کلاس سکوت است)، media_complete و آستانه 95٪
      با آن سنجیده می‌شوند، نه با مدت ایندکس؛ سقف duration_cap
      همچنان با مدت ایندکس حساب می‌شود.
      media_complete_since همان لحظه‌ای است که مدیا اولین بار به
      مدت کلاس رسید (حلقه ضبط آن را نگه می‌دارد؛ None یعنی هنوز
      نرسیده است).
    - "all_streams_stopped_idle" وقتی دست‌کم یک استریم play شده، همه
      nsIdهای playشده Play.Stop گرفته‌اند و از آخرین فریم باینری
      (روی هر اتصال؛ اگر باینری هرگز نیامد، از شروع playback) دست‌کم
      idle_seconds گذشته است (الف) — و فقط وقتی مدیا دست‌کم به 95٪
      مدت کلاس رسیده باشد (اجرای قبلی: در اجرای واقعی قبلی، ساعت playhead
      با 12 تا 32 برابر سرعت واقعی جلو می‌رفت و Play.Stop همه
      استریم‌ها خیلی زودتر از رسیدن مدیا آمد؛ ضبط 69 دقیقه‌ای بعد
      از ~23 دقیقه تمام شد).
    - اگر ایندکس نرسیده باشد، (None, None) است — در این حالت حلقه
      ضبط با همان مدت ثابت --capture-seconds تمام می‌شود.
    idle_seconds و grace_seconds و media_complete_grace_seconds اگر
    None باشند، از ثابت‌های ماژول خوانده می‌شوند تا تست بتواند آن‌ها
    را monkeypatch کند."""
    if not index_received:
        return None, None
    if idle_seconds is None:
        idle_seconds = FULL_IDLE_SECONDS
    if grace_seconds is None:
        grace_seconds = FULL_DURATION_GRACE_SECONDS
    if media_complete_grace_seconds is None:
        media_complete_grace_seconds = MEDIA_COMPLETE_GRACE_SECONDS
    cap_deadline = None
    if playback_started_at is not None and index_duration is not None:
        cap_deadline = (playback_started_at + float(index_duration)
                        + float(grace_seconds))
        if now >= cap_deadline:
            return "duration_cap", cap_deadline
    # همه سگمنت‌ها تمام شده‌اند (حالت سگمنت): ضبط خودش تمام
    # می‌شود، حتی اگر مدیا به مدت ایندکس نرسیده باشد (دم کلاس سکوت
    # است و آخرین استریم زودتر تمام شده است).
    if all_segments_done:
        return "all_segments_done", cap_deadline
    # آستانه media_complete و 95٪ با مدت مؤثر (انتهای آخرین
    # استریم) سنجیده می‌شود، وقتی معلوم است؛ وگرنه با مدت ایندکس.
    _eff = (float(effective_duration)
            if effective_duration is not None
            else (float(index_duration)
                  if index_duration is not None else None))
    # پایان اصلی: مدیا به انتهای کلاس رسیده است.
    # با تلورانس ۲ ثانیه (MEDIA_COMPLETE_TOLERANCE_SECONDS).
    if (media_seconds is not None and _eff is not None
            and float(media_seconds) >= _eff
            - MEDIA_COMPLETE_TOLERANCE_SECONDS):
        if (media_complete_since is not None
                and now - float(media_complete_since)
                >= float(media_complete_grace_seconds)):
            return "media_complete", cap_deadline
    played = set(played_nsids or ())
    if played and played <= set(stopped_nsids or ()):
        # این شرط زودهنگام فقط وقتی مجاز است که مدیا دست‌کم
        # به 95٪ مدت کلاس رسیده باشد؛ وگرنه Play.Stopهای جلوافتاده
        # (playhead تند) ضبط را ناتمام قطع می‌کنند.
        _media_ok = (
            media_seconds is not None and _eff is not None
            and float(media_seconds) >= 0.95 * float(_eff))
        if _media_ok:
            _idle_base = last_binary_at
            if _idle_base is None:
                _idle_base = playback_started_at
            if _idle_base is not None and now - _idle_base >= idle_seconds:
                return "all_streams_stopped_idle", cap_deadline
    return None, cap_deadline


def compute_media_seconds(media_played, caps):
    """موقعیت فعلی مدیا (ثانیه) برای گزارش پیشرفت GUI:
    بیشینه روی استریم‌های playشده از (start ثانیه‌ای + آخرین
    timestamp باینری آن nsId بر حسب میلی‌ثانیه / 1000). caps لیست
    Captureهاست (control + مدیا؛ nsIdها در هر اتصال مستقل‌اند و
    بیشینه دو اتصال گرفته می‌شود). اگر هنوز باینری نیامده، اجرای قبلی است.
    تابع خالص و قابل تست با داده ساختگی."""
    best = 0.0
    for m in (media_played or []):
        _ns = m.get("nsId")
        if not _ns:
            continue
        try:
            _start = float(m.get("start") or 0.0)
        except Exception:
            _start = 0.0
        _last_ts = None
        for _cap in (caps or []):
            if _cap is None:
                continue
            _ts = (_cap.binary_last_ts_ms or {}).get(_ns)
            if _ts is not None and (_last_ts is None or _ts > _last_ts):
                _last_ts = _ts
        if _last_ts is not None:
            _val = _start + float(_last_ts) / 1000.0
            if _val > best:
                best = _val
    return best


def progress_payload(*, media_seconds=0.0, total_seconds=None,
                     binary_frames=0, binary_bytes=0,
                     elapsed_seconds=0.0, stage="",
                     phase="download", download_fraction=None,
                     build_percent=None):
    """دیکشنری یک خط __PROGRESS__ (JSON) برای app.

    دو فاز جدا دارد: download (نوار دانلود) و build (نوار
    ساختن فایل). media_seconds فقط دادهٔ داخلی/تشخیصی است و دیگر
    به‌صورت «دقیقهٔ دانلودشده» نمایش داده نمی‌شود؛ کسر نوار دانلود
    از پوشش پنجره‌های سگمنت‌ها می‌آید (download_fraction) تا دم
    خالی یا حفرهٔ میانی، درصد را گمراه نکند."""
    out = {
        "phase": str(phase or "download"),
        "media_seconds": round(float(media_seconds or 0.0), 3),
        "total_seconds": (None if total_seconds is None
                          else round(float(total_seconds), 3)),
        "binary_frames": int(binary_frames or 0),
        "binary_bytes": int(binary_bytes or 0),
        "elapsed_seconds": round(float(elapsed_seconds or 0.0), 3),
        "stage": str(stage or ""),
    }
    if download_fraction is not None:
        try:
            out["download_fraction"] = round(
                max(0.0, min(1.0, float(download_fraction))), 6)
        except (TypeError, ValueError):
            pass
    if build_percent is not None:
        try:
            out["build_percent"] = round(
                max(0.0, min(100.0, float(build_percent))), 3)
        except (TypeError, ValueError):
            pass
    return out


_BUILD_PROGRESS_MAX = [0.0]

# آمار کلی اجرا برای خط‌های پیشرفت: حجم/فریم دانلودشده و
# مبدأ زمان گذشته. فاز ساخت و رویداد پایان دانلود قبلاً صفر
# می‌فرستادند و نمایش GUI صفر می‌شد (حسین: حجم باید ثابت بماند و
# زمان گذشته ادامه پیدا کند). مقادیر یکنوا نگه داشته می‌شوند.
_RUN_PROGRESS = {"t0": None, "binary_bytes": 0, "binary_frames": 0}


def note_run_progress(binary_bytes=0, binary_frames=0,
                      elapsed_seconds=0.0):
    """آمار دانلود را برای خط‌های پیشرفت بعدی ثبت می‌کند."""
    try:
        _RUN_PROGRESS["binary_bytes"] = max(
            _RUN_PROGRESS["binary_bytes"], int(binary_bytes or 0))
    except (TypeError, ValueError):
        pass
    try:
        _RUN_PROGRESS["binary_frames"] = max(
            _RUN_PROGRESS["binary_frames"], int(binary_frames or 0))
    except (TypeError, ValueError):
        pass
    try:
        _elapsed = float(elapsed_seconds or 0.0)
    except (TypeError, ValueError):
        _elapsed = 0.0
    if _elapsed > 0:
        _t0 = time.time() - _elapsed
        if _RUN_PROGRESS["t0"] is None or _t0 < _RUN_PROGRESS["t0"]:
            _RUN_PROGRESS["t0"] = _t0
    elif _RUN_PROGRESS["t0"] is None:
        _RUN_PROGRESS["t0"] = time.time()
    return dict(_RUN_PROGRESS)


def current_run_stats():
    """(binary_bytes, binary_frames, elapsed_seconds) فعلی اجرا؛
    زمان گذشته از شروع اجرا تا همین حالا حساب می‌شود تا در فاز
    ساخت هم ادامه پیدا کند و صفر نشود."""
    _t0 = _RUN_PROGRESS["t0"]
    _elapsed = (time.time() - _t0) if _t0 else 0.0
    return (_RUN_PROGRESS["binary_bytes"],
            _RUN_PROGRESS["binary_frames"],
            max(0.0, _elapsed))


def reset_run_progress():
    _RUN_PROGRESS.update({"t0": None, "binary_bytes": 0,
                          "binary_frames": 0})


def reset_build_progress():
    _BUILD_PROGRESS_MAX[0] = 0.0


def emit_build_progress(percent, stage="build", done=False):
    """پیشرفت ساختن فایل را به app می‌فرستد.

    درصد یکنوا (monotonic) است و قبل از تمام‌شدن و راستی‌آزمایی
    MP4 هرگز ۱۰۰ نمی‌شود؛ سقف مرحلهٔ ساخت ۹۹ است و ۱۰۰ فقط با
    done=True (بعد از ffprobe موفق فایل نهایی) می‌آید."""
    try:
        _pct = float(percent)
    except (TypeError, ValueError):
        _pct = 0.0
    _pct = max(0.0, min(100.0, _pct))
    if not done:
        _pct = min(_pct, 99.0)
    if done:
        _pct = 100.0
    _pct = max(_BUILD_PROGRESS_MAX[0], _pct)
    _BUILD_PROGRESS_MAX[0] = _pct
    _bytes, _frames, _elapsed = current_run_stats()
    print("__PROGRESS__ " + json.dumps(progress_payload(
        binary_frames=_frames, binary_bytes=_bytes,
        elapsed_seconds=_elapsed,
        stage=stage, phase="build", build_percent=_pct),
        ensure_ascii=False), flush=True)
    return _pct


def emit_download_complete(segments_done=None, segments_total=None):
    """پایان فاز دانلود: نوار دانلود ۱۰۰٪ می‌شود، حتی اگر
    تکه‌ای از کلاس گمشده باشد (حسین: نوار روی ۹۶٪ گیر کرده بود
    درحالی‌که ساخت شروع شده بود). کامل‌بودن واقعی در پیام نهایی
    گفته می‌شود، نه با نیمه‌کاره ماندن نوار."""
    _extra = {}
    if segments_total:
        _extra["segments"] = [{"done": i < (segments_done or 0)}
                              for i in range(int(segments_total))]
        _extra["segments_done"] = int(segments_done or 0)
    _bytes, _frames, _elapsed = current_run_stats()
    print("__PROGRESS__ " + json.dumps(
        {**progress_payload(binary_frames=_frames,
                            binary_bytes=_bytes,
                            elapsed_seconds=_elapsed,
                            stage="capture_done", phase="download",
                            download_fraction=1.0), **_extra},
        ensure_ascii=False), flush=True)
    return 1.0


def timeline_end_cap(media_total_seconds, slide_ends=None,
                     timeline_total_seconds=None, tail_seconds=1.0,
                     open_slide_ends=None, page_event_ends=None,
                     screenshare_ends=None):
    """انتهای تایم‌لاین: حداکثرِ انتهای واقعی مدیا + حداکثر ۱ ثانیه
    دم؛ نه مدت ایندکس (padding دارد و فایل از کلاس واقعی بلندتر
    می‌شد).

    «انتهای واقعی» یعنی: انتهای صدا/مدیا
    (media_total_seconds)، انتهای بازه‌های اسلایدِ بسته
    (slide_ends)، زمان رویدادهای تغییر صفحه (page_event_ends) و
    انتهای اسکرین‌شیر (screenshare_ends). بازهٔ اسلاید باز
    (open_slide_ends — سندی که تا پایان ضبط روی صفحه مانده و
    پایانش فقط مدت ایندکس است) تایم‌لاین را جلو نمی‌برد: در
    piwwwm3lmxbq آخرین صدا در ۴۰۱۳٫۷ ثانیه تمام می‌شد ولی بازهٔ
    باز تا انتهای ایندکس ۴۶۱۸٫۷ می‌رفت و حدود ۱۰ دقیقه دم
    سیاه/سکوت به فایل اضافه می‌شد. بازهٔ بسته یا رویداد صفحه بعد
    از انتهای صدا محتوای واقعی است و تایم‌لاین تا همان‌جا می‌رود.
    فقط اگر هیچ انتهای واقعی‌ای نباشد، انتهای بازهٔ باز ملاک است
    (کلاس فقط‌اسلاید بدون صدا). timeline_total_seconds (مدت
    ایندکس) فقط سقف بالایی است، نه هدف."""
    def _vals(seq):
        _out = []
        for _v in (seq or []):
            try:
                _f = float(_v)
            except (TypeError, ValueError):
                continue
            if _f > 0:
                _out.append(_f)
        return _out
    _ends = (_vals([media_total_seconds]) + _vals(slide_ends)
             + _vals(page_event_ends) + _vals(screenshare_ends))
    if not _ends:
        _ends = _vals(open_slide_ends)
    if not _ends:
        return None
    _total = max(_ends) + max(0.0, min(1.0, float(tail_seconds)))
    if timeline_total_seconds:
        try:
            _cap = float(timeline_total_seconds)
        except (TypeError, ValueError):
            _cap = None
        if _cap and _cap > 0:
            # سقف ایندکس فقط وقتی اعمال می‌شود که از انتهای واقعی
            # مدیا/اسلاید کوتاه‌تر نباشد (وگرنه محتوای واقعی
            # بریده می‌شود).
            _total = min(_total, max(_cap, max(_ends)))
    return round(_total, 3)

# --- بازیابی با لینک تازه ---
# درخواست لینک تازه سقف تعداد ندارد (حسین: یک دانلود ممکن
# است ۱۰ بار لینک جدید لازم داشته باشد). هر درخواست منتظر جواب
# کاربر می‌ماند و گزینهٔ «همین‌قدر کافی است، فایل را بساز» همیشه
# هست؛ برای همان وضعیتِ دقیقاً یکسان بدون هیچ پیشرفت دانلود،
# دوباره پرسیده نمی‌شود تا حلقهٔ تنگ ساخته نشود.


def need_link_signature(segment, reason, missing_ranges=None):
    """امضای وضعیت درخواست لینک: سگمنت + علت + بازه‌های گمشده
    (گردشده)؛ برای تشخیص «همان وضعیت قبلی» استفاده می‌شود."""
    _ranges = tuple(
        (round(float(_a), 1), round(float(_b), 1))
        for _a, _b in (missing_ranges or []))
    return (segment, str(reason or ""), _ranges)


def need_link_should_ask(asks_state, signature, progress_bytes=0):
    """آیا برای این وضعیت باید لینک تازه خواست؟

    تعداد درخواست نامحدود است؛ فقط وقتی همان امضا قبلاً پرسیده
    شده و از آن موقع هیچ بایت مدیای تازه‌ای نیامده (پیشرفتی
    نبوده)، دوباره پرسیده نمی‌شود."""
    _last = (asks_state or {}).get("last_ask") or {}
    # اگر کاربر لینک تازه داد و تلاش دوباره هم نشد، دوباره
    # پرسیده می‌شود (نامحدود)؛ ساختن فایل ناقص فقط انتخاب
    # خود کاربر است، نه پایان ساکت برنامه.
    if _last.get("outcome") == "accepted":
        return True
    if _last.get("signature") == signature:
        try:
            _prev = int(_last.get("progress_bytes") or 0)
            _now = int(progress_bytes or 0)
        except (TypeError, ValueError):
            return True
        if _now <= _prev:
            return False
    return True


def need_link_record_ask(asks_state, signature, progress_bytes=0):
    if asks_state is not None:
        asks_state["last_ask"] = {
            "signature": signature,
            "progress_bytes": int(progress_bytes or 0)}
    return asks_state


def recording_id_from_url(url):
    """شناسه ضبط از مسیر لینک (اولین بخش مسیر)؛ بدون session."""
    try:
        _path = urllib.parse.urlsplit(str(url or "")).path
    except Exception:
        return ""
    _parts = [x for x in _path.split("/") if x]
    return _parts[0] if _parts else ""


def need_link_payload(reason, message_fa, missing_ranges=None,
                      ask_no=1):
    """دیکشنری خط __NEED_LINK__ برای app (بدون هیچ توکنی)."""
    return {"reason": str(reason), "message_fa": str(message_fa),
            "missing_ranges": [[round(float(a), 3), round(float(b), 3)]
                               for a, b in (missing_ranges or [])],
            # سقف تعداد نیست؛ None یعنی نامحدود.
            "ask_no": int(ask_no), "max_asks": None}


def request_fresh_link(reason, message_fa, *, current_recording_id,
                       asks_state, read_line_fn, emit_fn=None,
                       missing_ranges=None, stop_fn=None):
    """از کاربر لینک تازه می‌خواهد؛ اجرای قبلی بدون سقف تعداد.

    emit_fn(payload) خط __NEED_LINK__ را چاپ می‌کند؛ read_line_fn()
    یک خط پاسخ می‌خواند: لینک تازه، یا «BUILD»/خالی یعنی «همین‌قدر
    کافی است، فایل را بساز». لینک ضبط دیگر رد می‌شود و دوباره
    خواسته می‌شود (کلاس‌ها قاطی نمی‌شوند)؛ این پرسش دوباره هم
    منتظر جواب کاربر می‌ماند. برمی‌گرداند (status, new_url):
    status یکی از accepted / declined / stopped. مقدار session
    هرگز لاگ نمی‌شود.
    """
    _emit = emit_fn or (lambda _pl: print(
        "__NEED_LINK__ " + json.dumps(_pl, ensure_ascii=False),
        flush=True))
    while True:
        if stop_fn is not None and stop_fn():
            return "stopped", None
        asks_state["asks"] = asks_state.get("asks", 0) + 1
        _emit(need_link_payload(reason, message_fa,
                                missing_ranges=missing_ranges,
                                ask_no=asks_state["asks"]))
        try:
            _line = read_line_fn()
        except Exception:
            _line = None
        if stop_fn is not None and stop_fn():
            return "stopped", None
        _line = (_line or "").strip()
        if not _line or _line.upper() == "BUILD":
            return "declined", None
        _new_id = recording_id_from_url(_line)
        if (current_recording_id and _new_id
                and _new_id != current_recording_id):
            log("  لینک تازه برای ضبط دیگری است "
                f"({_new_id} به‌جای {current_recording_id}) — قبول "
                "نمی‌شود تا دو کلاس قاطی نشوند؛ لینک همین کلاس را بده.")
            reason = "wrong_recording"
            message_fa = ("این لینک برای ضبط دیگری است و قبول نشد. "
                          "لینک تازهٔ همین کلاس را از LMS بگیر و بده، "
                          "یا «همین‌قدر کافی است» را بزن تا فایل با "
                          "دانلودشده‌ها ساخته شود.")
            continue
        return "accepted", _line


_STDIN_QUEUE = None

def _stdin_lines():
    global _STDIN_QUEUE
    if _STDIN_QUEUE is None:
        _STDIN_QUEUE = queue.Queue()
        def _reader():
            try:
                for _line in sys.stdin:
                    _STDIN_QUEUE.put(_line)
            except Exception:
                pass
            _STDIN_QUEUE.put(None)
        threading.Thread(target=_reader, daemon=True).start()
    return _STDIN_QUEUE

def read_stdin_line(stop_fn=None, poll_seconds=0.25):
    """یک خط از stdin می‌خواند؛ وسط انتظار، توقف را هم می‌بیند.
    خواندن در نخ جدا + صف است، چون select روی لولهٔ stdin در
    ویندوز کار نمی‌کند و readline مسدود می‌ماند و توقف دیده
    نمی‌شد. None یعنی EOF/توقف."""
    _q = _stdin_lines()
    while True:
        if stop_fn is not None and stop_fn():
            return None
        try:
            return _q.get(timeout=poll_seconds)
        except queue.Empty:
            continue

def _merge_intervals(intervals, start=None, end=None):
    _ivs = []
    for _iv in (intervals or []):
        try:
            _a, _b = float(_iv[0]), float(_iv[1])
        except Exception:
            continue
        if start is not None:
            _a = max(_a, float(start))
        if end is not None:
            _b = min(_b, float(end))
        if _b > _a:
            _ivs.append((_a, _b))
    _ivs.sort()
    _merged = []
    for _a, _b in _ivs:
        if _merged and _a <= _merged[-1][1]:
            if _b > _merged[-1][1]:
                _merged[-1] = (_merged[-1][0], _b)
        else:
            _merged.append((_a, _b))
    return _merged


def missing_ranges(intervals, start, end, tolerance=None,
                   exclude_ranges=None):
    """بازه‌های گمشدهٔ [start,end] نسبت به پوشش intervals.

    exclude_ranges بازه‌هایی‌اند که اصلاً مدیا ندارند (مثل پنجرهٔ
    بدون استریم) و گمشده حساب نمی‌شوند. گاف‌های کوچک‌تر از
    tolerance نادیده گرفته می‌شوند. خروجی [[a,b], ...] ثانیه‌ای."""
    if tolerance is None:
        tolerance = SEGMENT_HANDOVER_TOLERANCE_SECONDS
    try:
        _start, _end = float(start), float(end)
    except (TypeError, ValueError):
        return []
    if _end <= _start:
        return []
    _covered = _merge_intervals(
        list(intervals or []) + list(exclude_ranges or []),
        _start, _end)
    _out = []
    _cursor = _start
    for _a, _b in _covered:
        if _a - _cursor > float(tolerance):
            _out.append([round(_cursor, 3), round(_a, 3)])
        _cursor = max(_cursor, _b)
    if _end - _cursor > float(tolerance):
        _out.append([round(_cursor, 3), round(_end, 3)])
    return _out


def _fa_num(value, digits=1):
    _txt = ("%.*f" % (digits, float(value))).rstrip("0").rstrip(".")
    return (_txt.replace(".", "٫")
            .translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")))


def classify_missing_ranges(holes, audio_ranges, tolerance=None):
    """حفره‌های پوشش را جدا می‌کند: حفرهٔ دانلود (داخل
    بازه‌ای که استریم صدای cameraVoip در ایندکس فعال است) در برابر
    سکوت واقعی ضبط (هیچ استریم صدایی فعال نیست؛ دانلودنشده نیست).
    audio_ranges خالی/نامعلوم یعنی طبقه‌بندی ممکن نیست و همهٔ
    حفره‌ها دانلود حساب می‌شوند (رفتار قبلی)."""
    if tolerance is None:
        tolerance = SEGMENT_HANDOVER_TOLERANCE_SECONDS
    _audio = _merge_intervals(audio_ranges or [])
    if not _audio:
        return {"download_holes": [list(_h) for _h in (holes or [])],
                "genuine_silence": [], "classification_known": False}
    _dl, _sil = [], []
    for _a, _b in (holes or []):
        _cursor = float(_a)
        for _x, _y in _audio:
            if _y <= _cursor or _x >= _b:
                continue
            if _x > _cursor and _x - _cursor > float(tolerance):
                _sil.append([round(_cursor, 3),
                             round(min(_x, _b), 3)])
            _s0, _s1 = max(_cursor, _x), min(float(_b), _y)
            if _s1 - _s0 > float(tolerance):
                _dl.append([round(_s0, 3), round(_s1, 3)])
            _cursor = max(_cursor, _s1)
        if float(_b) - _cursor > float(tolerance):
            _sil.append([round(_cursor, 3), round(float(_b), 3)])
    return {"download_holes": _dl, "genuine_silence": _sil,
            "classification_known": True}



def audio_ranges_with_unknown(index_streams, stream_ranges,
                              index_duration=None):
    """بازه‌های صدای cameraVoip برای طبقه‌بندی سکوت.

    استریمی که انتهایش از onMetaData معلوم نیست تا پایان ایندکس
    فرض می‌شود (نامعلوم = ممکن است پوشش بدهد)؛ حذفش از فهرست
    باعث می‌شد بازه‌ای که شاید صدا داشته «سکوت واقعی» حساب شود
    (اجرای pjkr2p55u5j6: cameraVoip_0_3 بدون مدت معلوم بود و دم
    ۳۴۸۹ تا ۴۰۱۰ ثانیه سکوت جا زده شد)."""
    _ranges = stream_ranges or {}
    _out = []
    for _x in (index_streams or []):
        if (_x or {}).get("streamType") != "cameraVoip":
            continue
        _name = _x.get("streamName")
        _r = _ranges.get(_name)
        if _r:
            _out.append([float(_r[0]), float(_r[1])])
        elif index_duration:
            _st = _stream_start_s(_x)
            if float(index_duration) > _st:
                _out.append([_st, float(index_duration)])
    return _out


def proven_media_end(index_streams, stream_ranges,
                     index_duration=None, observed_end=None):
    """انتهای مدیای اثبات‌شده.

    فقط وقتی مدت همهٔ استریم‌های AV معلوم است انتها می‌تواند از
    مدت ایندکس کوتاه‌تر باشد (دم سکوت اثبات‌شده). وگرنه انتها
    همان مدت ایندکس است و دم نامعلوم «گمشده/اثبات‌نشده» حساب
    می‌شود، نه سکوت. observed_end (پوشش دانلودشده) هرگز انتها را
    از ایندکس کوتاه‌تر نمی‌کند."""
    _av = [x for x in (index_streams or [])
           if _is_av_stream(x or {})]
    _ranges = stream_ranges or {}
    if _av and all(x.get("streamName") in _ranges for x in _av):
        try:
            _last = max(float(_ranges[x["streamName"]][1])
                        for x in _av)
        except Exception:
            _last = None
        if _last is not None:
            if index_duration:
                return min(float(index_duration), _last)
            return _last
    if index_duration:
        return float(index_duration)
    return observed_end


def audio_gap_ranges(audio_segments, total_seconds=None):
    """بازه‌های بدون صدا روی تایم‌لاین مطلق کلاس.

    این بازه‌ها در فایل نهایی با سکوتِ دقیقاً هم‌مدت و در همان
    جای کلاس پر می‌شوند (پایهٔ anullsrc به مدت کل تایم‌لاین +
    adelay مطلق هر سگمنت صدا)؛ هیچ فشرده‌سازی گافی نیست و
    اسلاید/صدای بعد از گاف جلو نمی‌افتد."""
    _ivs = []
    for _s in (audio_segments or []):
        try:
            _a, _b = float(_s["start"]), float(_s["end"])
        except Exception:
            continue
        if _b > _a:
            _ivs.append((_a, _b))
    _end = total_seconds
    if _end is None:
        _end = max([_b for _a, _b in _ivs], default=0.0)
    return missing_ranges(_ivs, 0.0, float(_end), tolerance=0.05)


def completeness_report(intervals, index_duration=None,
                        known_media_end=None, tolerance=None,
                        exclude_ranges=None, audio_ranges=None,
                        tail_proven_silence=False,
                        tail_probe=None):
    """گزارش صادقانهٔ کامل‌بودن دانلود.

    known_media_end انتهای مدیای واقعاً دریافت‌شده است. اگر مدت
    ایندکس از آن جلوتر باشد، دم کلاس «دریافت‌نشده» است: هرگز
    complete حساب نمی‌شود و سکوت واقعی هم جا زده نمی‌شود، حتی
    اگر مدت همهٔ استریم‌های ایندکس معلوم باشد — چون ممکن است
    استریمی اصلاً در ایندکس نیامده باشد (pjkr2p55u5j6: مدیا تا
    ۳۴۸۹٫۹۷۶، ایندکس ۴۰۱۰٫۸۵۷، خروجی ۵۸:۱۱ با ادعای کامل).
    دم در پیام نهایی با عدد گفته می‌شود و تایم‌لاین فایل تا
    انتهای ایندکس ادامه دارد (سکوت + آخرین اسلاید/سیاه).
    tail_probe نتیجهٔ آزمودن نام‌های محتمل استریم دم است
    (dict یا None) و در گزارش ثبت می‌شود.
    audio_ranges سکوت واقعی وسط کلاس را از حفرهٔ دانلود جدا
    می‌کند؛ سکوت وسط کلاس سر جایش می‌ماند و گمشده نیست."""
    _tol = float(SEGMENT_HANDOVER_TOLERANCE_SECONDS
                 if tolerance is None else tolerance)
    _idx = None
    if index_duration is not None:
        try:
            _idx = float(index_duration)
        except (TypeError, ValueError):
            _idx = None
    _media_end = None
    if known_media_end is not None:
        try:
            _media_end = float(known_media_end)
        except (TypeError, ValueError):
            _media_end = None
    if _media_end is None and intervals:
        try:
            _media_end = max(float(_b) for _a, _b in intervals)
        except Exception:
            _media_end = None
    _end = _idx if _idx is not None else _media_end
    if _end is None:
        return {"complete": None, "missing_seconds": None,
                "missing_ranges": [], "known_media_end": None,
                "media_received_end": None,
                "index_duration": index_duration,
                "tail_unreceived_seconds": None,
                "tail_unreceived_range": None,
                "tail_probe": tail_probe, "line": None}
    _holes = missing_ranges(intervals, 0.0, float(_end),
                            tolerance=tolerance,
                            exclude_ranges=exclude_ranges)
    _cls = classify_missing_ranges(_holes, audio_ranges,
                                   tolerance=tolerance)
    _ranges = _cls["download_holes"]
    _silence = _cls["genuine_silence"]
    # دم دریافت‌نشده از سکوت واقعی جدا می‌شود: هر تکهٔ سکوت/
    # حفره بعد از انتهای مدیای دریافت‌شده، دم است نه سکوت وسط.
    _tail = 0.0
    _tail_range = None
    if _idx is not None and _media_end is not None \
            and _idx - _media_end > _tol:
        _tail = round(_idx - _media_end, 3)
        _tail_range = [round(_media_end, 3), round(_idx, 3)]
        _silence = [[_a, min(_b, _media_end)] for _a, _b in _silence
                    if _a < _media_end - _tol]
        _ranges = [[_a, min(_b, _media_end)] for _a, _b in _ranges
                   if _a < _media_end - _tol]
    _missing = round(sum(_b - _a for _a, _b in _ranges), 3)
    _complete = bool(_missing <= _tol and _tail <= _tol)
    _parts = []
    if _missing > _tol:
        _rng = "، ".join(
            "دقیقهٔ %s تا %s" % (_fa_num(_a / 60.0),
                                 _fa_num(_b / 60.0))
            for _a, _b in _ranges)
        _parts.append("حدود %s دقیقه از وسط کلاس دانلود نشد: %s"
                      % (_fa_num(_missing / 60.0), _rng))
    if _tail > _tol:
        _probe_txt = ""
        if isinstance(tail_probe, dict) and tail_probe.get("names"):
            _probe_txt = (" نام‌های محتمل استریم دم هم آزموده شدند "
                          "(%s) و مدیایی از آن‌ها نیامد."
                          % "، ".join(tail_probe["names"]))
        _parts.append(
            "مدیای دریافت‌شده تا دقیقهٔ %s است ولی مدت کلاس "
            "(ایندکس) %s دقیقه است؛ دم کلاس (حدود %s دقیقه، از "
            "دقیقهٔ %s تا %s) هیچ صدایی دریافت نشد — ممکن است دم "
            "ضبط واقعاً خالی باشد یا استریمی در ایندکس نیامده "
            "باشد.%s فایل تا انتهای کلاس با سکوت و آخرین "
            "اسلاید/سیاه ادامه دارد و بریده نشده است."
            % (_fa_num(_media_end / 60.0), _fa_num(_idx / 60.0),
               _fa_num(_tail / 60.0), _fa_num(_media_end / 60.0),
               _fa_num(_idx / 60.0), _probe_txt))
    return {"complete": _complete,
            "missing_seconds": _missing,
            "missing_ranges": _ranges,
            "genuine_silence_ranges": _silence,
            "genuine_silence_seconds": round(
                sum(_b - _a for _a, _b in _silence), 3),
            "classification_known": _cls["classification_known"],
            "known_media_end": (None if _media_end is None
                                else round(_media_end, 3)),
            "media_received_end": (None if _media_end is None
                                   else round(_media_end, 3)),
            "index_duration": (None if _idx is None
                               else round(_idx, 3)),
            "tail_unreceived_seconds": _tail,
            "tail_unreceived_range": _tail_range,
            "tail_probe": tail_probe,
            "line": " ".join(_parts) if _parts else None}

def should_handover_partial(start_s, end_s, known_media_end,
                            missing_seconds,
                            already_attempted=False):
    """آیا پنجرهٔ جزئی باید به control واگذار شود؟

    فقط وقتی بازهٔ گمشده داخل مدیای شناخته‌شده است؛ دم خالی
    (شروع پنجره بعد از انتهای مدیا) هرگز واگذار نمی‌شود تا پایان
    خودکار اجرای قبلی آویزان نشود."""
    if already_attempted:
        return False
    try:
        _start, _end = float(start_s), float(end_s)
        _known = float(known_media_end)
        _missing = float(missing_seconds or 0.0)
    except (TypeError, ValueError):
        return False
    return bool(
        _missing > SEGMENT_HANDOVER_TOLERANCE_SECONDS
        and _start < _known - SEGMENT_HANDOVER_TOLERANCE_SECONDS
        and _end > _start)


def handover_outcome(now, started_at, deadline, last_progress_at,
                     missing_seconds):
    """نتیجهٔ واگذاری: recovered / failed / pending (تابع خالص)."""
    try:
        _missing = float(missing_seconds or 0.0)
        _now = float(now)
    except (TypeError, ValueError):
        return "failed"
    if _missing <= SEGMENT_HANDOVER_TOLERANCE_SECONDS:
        return "recovered"
    if deadline is not None and _now >= float(deadline):
        return "failed"
    _base = last_progress_at if last_progress_at is not None \
        else started_at
    if _base is not None and (_now - float(_base)
                              >= SEGMENT_HANDOVER_NO_PROGRESS_SECONDS):
        return "failed"
    return "pending"


def segment_download_fraction(windows, intervals, done_flags=None):
    """کسر نوار دانلود از پوشش واقعی هر پنجره (۰ تا ۱).

    پنجرهٔ تمام‌شده (از جمله دم خالی) ۱ است؛ پنجرهٔ ناقص به اندازهٔ
    پوشش union داخل خودش. این با «دقیقهٔ دانلودشده» فرق دارد:
    حفرهٔ میانی و دم خالی درصد را درست نگه می‌دارند."""
    _wins = list(windows or [])
    if not _wins:
        return 0.0
    _done = list(done_flags or [])
    _total = 0.0
    for _i, _win in enumerate(_wins):
        try:
            _a, _b = float(_win[0]), float(_win[1])
        except Exception:
            continue
        if _b <= _a:
            _total += 1.0
            continue
        if _i < len(_done) and _done[_i]:
            _total += 1.0
            continue
        _covered = sum(_y - _x for _x, _y in _merge_intervals(
            intervals, _a, _b))
        _total += max(0.0, min(1.0, _covered / (_b - _a)))
    return max(0.0, min(1.0, _total / len(_wins)))


# اعتبار فاز اتصال در نوار دانلود: اتصال سگمنت‌ها پشت‌سرهم
# برقرار می‌شود و تا قبل از آن مدیایی نمی‌رسد؛ بدون این اعتبار
# نوار مدت‌ها روی صفر می‌ماند و بعد ناگهان می‌پرد. اعتبار کوچک
# است (حداکثر ۵٪) و ادعای دانلود مدیا نیست؛ وضعیت متنی همان
# «در حال اتصال» را می‌گوید. تابع خالص.
CONNECT_PROGRESS_CREDIT = 0.05


def display_download_fraction(media_fraction, connected=0, total=0,
                              all_done=False):
    """کسر نمایشی نوار دانلود: پوشش واقعی مدیا، با کفِ اعتبار
    اتصال (سگمنت‌های وصل‌شده) تا نوار از اول حرکت کند. ۱۰۰٪
    فقط وقتی همهٔ پنجره‌ها تمام‌اند؛ وگرنه سقف ۹۹٪."""
    try:
        _media = max(0.0, min(1.0, float(media_fraction or 0.0)))
    except (TypeError, ValueError):
        _media = 0.0
    _credit = 0.0
    try:
        if int(total or 0) > 0:
            _credit = CONNECT_PROGRESS_CREDIT * max(
                0.0, min(1.0, float(connected or 0)
                         / float(total)))
    except (TypeError, ValueError):
        _credit = 0.0
    _frac = max(_media, _credit)
    if not all_done:
        _frac = min(_frac, 0.99)
    return max(0.0, min(1.0, _frac))


# ---------------------------------------------------------------------------
# دانلود موازی با سگمنت‌ها 
# ---------------------------------------------------------------------------
def _stream_start_s(stream):
    """startTime ایندکس (میلی‌ثانیه) را به ثانیه تبدیل می‌کند."""
    try:
        return float(stream.get("startTime") or 0) / 1000.0
    except (TypeError, ValueError):
        return 0.0


def tail_probe_candidates(index_streams, stream_ranges,
                          index_duration):
    """نام‌های محتمل استریم AV دم کلاس که در ایندکس نیستند.

    وقتی انتهای آخرین استریم AV شناخته‌شده از مدت ایندکس خیلی
    جلوتر است (دم دریافت‌نشده)، ممکن است استریم بعدی اصلاً در
    ایندکس نیامده باشد. از الگوی نام آخرین استریم cameraVoip
    (مثل /cameraVoip_0_4) سه نام بعدی ساخته می‌شود
    (_0_5، _0_6، _0_7) تا در پنجرهٔ دم play و آزموده شوند؛
    نتیجهٔ هرکدام (Play.Start/StreamNotFound/فریم) در probe
    ثبت می‌شود. شروع فرضی هر نامزد انتهای آخرین استریم
    شناخته‌شده است تا offset play درست حساب شود. تابع خالص."""
    try:
        _dur = float(index_duration)
    except (TypeError, ValueError):
        return []
    _ranges = stream_ranges or {}
    _av = [x for x in (index_streams or [])
           if _is_av_stream(x or {}) and x.get("streamName")]
    if not _av or not all(x["streamName"] in _ranges for x in _av):
        return []
    try:
        _last_end = max(float(_ranges[x["streamName"]][1])
                        for x in _av)
    except Exception:
        return []
    if _dur - _last_end <= SEGMENT_HANDOVER_TOLERANCE_SECONDS:
        return []
    _last = max(_av, key=lambda x: float(
        _ranges[x["streamName"]][1]))
    _name = _last["streamName"]
    _m = re.match(r"^(.*?)(\d+)$", _name)
    if not _m:
        return []
    _prefix, _num = _m.group(1), int(_m.group(2))
    _known = {x["streamName"] for x in _av}
    _out = []
    for _i in (1, 2, 3):
        _cand = "%s%d" % (_prefix, _num + _i)
        if _cand in _known:
            continue
        _out.append({"streamName": _cand,
                     "streamType": _last.get("streamType")
                     or "cameraVoip",
                     "start_s": round(_last_end, 3),
                     "end_s": round(_dur, 3),
                     "tail_probe": True})
    return _out


def tail_wait_ready(now, *, data_played_at=None, window_len=None,
                    data_all_stopped=False, probe_played_at=None):
    """آیا سگمنت دم می‌تواند تمام شود؟

    سگمنت دم (پنجره‌اش بعد از انتهای مدیای شناخته‌شده ادامه
    دارد) نباید با رسیدن AV به انتهای آخرین استریم فوراً بسته
    شود: استریم‌های دادهٔ همان پنجره با pacing حدود ۱x
    رویدادهای صفحهٔ دم را می‌فرستند و probe نام‌های محتمل هم
    باید فرصت جواب داشته باشد. آماده است وقتی همهٔ استریم‌های
    داده Play.Stop گرفته‌اند، یا از play داده به اندازهٔ طول
    پنجره (+۱۰ ثانیه) گذشته است. تابع خالص."""
    if data_all_stopped:
        return True
    _base = data_played_at if data_played_at is not None \
        else probe_played_at
    if _base is None:
        return False
    try:
        _elapsed = float(now) - float(_base)
        _win = float(window_len or 0.0)
    except (TypeError, ValueError):
        return False
    return _elapsed >= _win + 10.0


def plan_segments(index_streams, index_duration, n_segments,
                  overlap_s=SEGMENT_OVERLAP_SECONDS, stream_ranges=None):
    """برنامه‌ریزی سگمنت‌های موازی، بر اساس محدوده واقعی هر
    استریم (نه فقط مدت کل کلاس). برمی‌گرداند لیست سگمنت‌ها:
      {"index", "start_s", "end_s", "plays": [{"streamName",
       "streamType", "start_s", "stream_start_s", "stream_end_s"}]}
    - کلاس [0, index_duration] به n_segments قسمت مساوی تقسیم
      می‌شود؛ سگمنت‌های مجاور overlap_s ثانیه هم‌پوشانی دارند (مرز
      k*D/N با ±overlap_s، مثل تست زنده C: [0, 1059.486] و
      [1049.486, 2113.972] با 5 ثانیه هم‌پوشانی).
    - هر استریم فقط به سگمنت‌هایی می‌رسد که محدوده‌اش [startTime،
      startTime+duration] با پنجره آن سگمنت هم‌پوشانی داشته باشد؛
      play آن استریم در آن سگمنت از max(شروع استریم، شروع سگمنت)
      شروع می‌شود. start_s در plan هدف مطلق است؛ درایور هنگام
      فرستادن play آن را به offset نسبی داخل استریم تبدیل می‌کند
      (اجرای قبلی _play_offset_s) — چون start در پیام play نسبت به ابتدای
      استریم است، نه زمان مطلق کلاس. استریمی که در ~2994.9 ثانیه تمام می‌شود
      (مثل /cameraVoip_0_3 در تست C) برای سگمنت شروع‌شونده در
      3158 ثانیه اصلاً play نمی‌شود — درس تست C که سگمنت 4 صفر
      فریم گرفت چون محدوده استریم در برنامه‌ریزی لحاظ نشده بود.
    - stream_ranges: {streamName: (start_s, end_s)} از onMetaData
      هر استریم؛ استریمی که مدتش هنوز معلوم نیست تا پایان کلاس
      فرض می‌شود (end = index_duration).
    - سگمنتی که هیچ استریمی ندارد، با plays=[] برمی‌گردد تا
      فراخواننده برای آن اتصال باز نکند.
    - اگر index_duration معلوم نباشد یا n_segments برابر 1 باشد،
      یک سگمنت [0, D] با همه استریم‌ها (حالت تک‌اتصالی) یا []
      برمی‌گردد. تابع خالص است."""
    if index_duration is None:
        return []
    try:
        _dur = float(index_duration)
    except (TypeError, ValueError):
        return []
    if _dur <= 0:
        return []
    n = max(1, int(n_segments))
    ranges = stream_ranges or {}
    _streams = []
    for s in (index_streams or []):
        _name = s.get("streamName")
        if not _name:
            continue
        _st = _stream_start_s(s)
        _en = _dur
        if _name in ranges:
            try:
                _en = float(ranges[_name][1])
            except Exception:
                _en = _dur
        if _en <= _st:
            _en = _st
        _streams.append({"streamName": _name,
                         "streamType": s.get("streamType", ""),
                         "start_s": _st, "end_s": _en})
    if n == 1:
        return [{"index": 0, "start_s": 0.0, "end_s": _dur,
                 "plays": [{"streamName": s["streamName"],
                            "streamType": s["streamType"],
                            "start_s": s["start_s"],
                            "stream_start_s": s["start_s"],
                            "stream_end_s": s["end_s"]}
                           for s in _streams]}]
    try:
        _ov = float(overlap_s)
    except (TypeError, ValueError):
        _ov = SEGMENT_OVERLAP_SECONDS
    _ov = max(0.0, _ov)
    out = []
    for i in range(n):
        _b0 = i * _dur / n
        _b1 = (i + 1) * _dur / n
        _s0 = 0.0 if i == 0 else max(0.0, _b0 - _ov)
        _e0 = _dur if i == n - 1 else min(_dur, _b1 + _ov)
        _plays = []
        # دم اثبات‌نشده: آخرین استریم AV شناخته‌شده در پنجره‌های
        # بعد از انتهای ثبت‌شده‌اش هم تا پایان ایندکس play می‌شود
        # (probe دم)؛ محدودهٔ onMetaData ممکن است ناقص باشد و
        # سگمنت آخر نباید بدون آزمودن آن استریم خالی تمام شود
        # (pjkr2p55u5j6: سگمنت ۹ فقط cameraVoip_0_3 را play کرد).
        _av_ends = [s["end_s"] for s in _streams
                    if s["streamType"] == "cameraVoip"
                    and s["streamName"] in ranges]
        _last_av_end = max(_av_ends) if _av_ends else None
        for s in _streams:
            _tail_probe = bool(
                _last_av_end is not None
                and s["streamType"] == "cameraVoip"
                and s["end_s"] == _last_av_end
                and s["end_s"] < _dur
                and _s0 >= s["end_s"])
            if (s["start_s"] < _e0 and s["end_s"] > _s0) \
                    or _tail_probe:
                _plays.append({"streamName": s["streamName"],
                               "streamType": s["streamType"],
                               "start_s": max(s["start_s"], _s0),
                               "stream_start_s": s["start_s"],
                               "stream_end_s": s["end_s"]})
        # probe دم: نام‌های محتمل استریم بعدی در سگمنت‌هایی که
        # پنجره‌شان به دم دریافت‌نشده می‌رسد play می‌شوند.
        for _cand in tail_probe_candidates(
                index_streams, ranges, _dur):
            if _e0 > _cand["start_s"] and _s0 < _dur:
                _plays.append(
                    {"streamName": _cand["streamName"],
                     "streamType": _cand["streamType"],
                     "start_s": max(_cand["start_s"], _s0),
                     "stream_start_s": _cand["start_s"],
                     "stream_end_s": _cand["end_s"],
                     "tail_probe": True})
        out.append({"index": i, "start_s": round(_s0, 3),
                    "end_s": round(_e0, 3), "plays": _plays})
    return out


def union_covered_seconds(intervals):
    """طول کل union بازه‌های [start, end] (ثانیه)؛ بازه‌های
    هم‌پوشان/چسبیده یکی می‌شوند. تابع خالص؛ برای پیشرفت تجمیعی
    سگمنت‌ها (که پنجره‌هایشان هم‌پوشانی 5 ثانیه‌ای دارند و اتصال
    control ممکن است با خرابی یک سگمنت پنجره‌اش را گسترش داده
    باشد — جمع ساده دوبار می‌شمرد، union نه)."""
    _iv = []
    for _a, _b in (intervals or []):
        try:
            _a = float(_a)
            _b = float(_b)
        except (TypeError, ValueError):
            continue
        if _b > _a:
            _iv.append((_a, _b))
    if not _iv:
        return 0.0
    _iv.sort()
    _total = 0.0
    _cs, _ce = _iv[0]
    for _a, _b in _iv[1:]:
        if _a <= _ce:
            if _b > _ce:
                _ce = _b
        else:
            _total += _ce - _cs
            _cs, _ce = _a, _b
    _total += _ce - _cs
    return _total


def segment_coverage(driver, cap, seg_start_s, seg_end_s):
    """پوشش یک سگمنت: بازه‌های مطلق [play_start،
    min(play_start + آخرین timestamp باینری، پایان سگمنت)] به‌ازای
    هر استریم playشده، بریده‌شده به پنجره سگمنت. برمی‌گرداند
    (position_s, covered_s, intervals) که position بیشینه انتهای
    بازه‌هاست (یا شروع سگمنت اگر هنوز باینری نیامده) و covered طول
    union بازه‌ها داخل پنجره است. driver/cap ممکن است None باشند
    (سگمنت هنوز باز نشده) — در آن صورت (seg_start, اجرای قبلی, []) است.
    از بیشینه timestamp (binary_max_ts_ms) استفاده می‌شود،
    نه آخرین (binary_last_ts_ms): اگر فریم‌ها نامرتب برسند، «آخرین»
    می‌تواند از «بیشینه» کمتر باشد و موقعیت را عقب ببرد."""
    if driver is None or cap is None:
        return float(seg_start_s), 0.0, []
    _ivs = []
    for m in (driver.media_played or []):
        _ns = m.get("nsId")
        if not _ns:
            continue
        try:
            _start = float(m.get("start") or 0.0)
        except (TypeError, ValueError):
            _start = 0.0
        _max_ts = getattr(cap, "binary_max_ts_ms", None) or {}
        _ts = _max_ts.get(_ns)
        if _ts is None:
            _ts = (cap.binary_last_ts_ms or {}).get(_ns)
        if _ts is None:
            continue
        _end = min(_start + float(_ts) / 1000.0, float(seg_end_s))
        _a = max(_start, float(seg_start_s))
        if _end > _a:
            _ivs.append((_a, _end))
    if not _ivs:
        return float(seg_start_s), 0.0, []
    _pos = max(_b for _a, _b in _ivs)
    return _pos, union_covered_seconds(_ivs), _ivs


def segment_play_covered_till(plays, cap):
    """انتهای پوشش هر استریم playشده: {streamName:
    covered_till_s}. covered_till هر play = start + بیشینه timestamp
    باینری آن nsId (binary_max_ts_ms؛ اگر نبود binary_last_ts_ms —
    همان قاعدهٔ اجرای قبلی در segment_coverage). استریمی که هیچ فریم
    باینری‌ای نگرفته، در نتیجه نیست (بعد از اتصال دوباره از سر
    پنجره‌اش play می‌شود، نه از موقعیت پوشش). روی چند epoch بیشینه
    گرفته می‌شود — caller برای هر epoch صدا می‌زند و max می‌گیرد.
    تابع خالص؛ برای از سرگیری playها بعد از مرگ خاموش/بستن اتصال."""
    _out = {}
    if cap is None:
        return _out
    _max_ts = getattr(cap, "binary_max_ts_ms", None) or {}
    _last_ts = getattr(cap, "binary_last_ts_ms", None) or {}
    for m in (plays or []):
        if not isinstance(m, dict):
            continue
        _ns = m.get("nsId")
        _nm = m.get("streamName")
        if not _ns or not _nm:
            continue
        _ts = _max_ts.get(_ns)
        if _ts is None:
            _ts = _last_ts.get(_ns)
        if _ts is None:
            continue
        try:
            _till = float(m.get("start") or 0.0) + float(_ts) / 1000.0
        except (TypeError, ValueError):
            continue
        if _nm not in _out or _till > _out[_nm]:
            _out[_nm] = _till
    return _out


def aggregate_covered_seconds(segment_states):
    """مدیای تجمیعی پوشش‌داده‌شده (ثانیه) روی همه سگمنت‌ها:
    union بازه‌های مطلق همه اتصال‌ها (هر استریم playشده با آخرین
    timestamp باینری‌اش، بریده‌شده به پنجره سگمنتش). این همان عددی
    است که در تست زنده C «unique media covered: 380.2 ثانیه»
    اندازه‌گیری شد (مجموع مدیای یکتای 3 سگمنت در 120 ثانیه)."""
    _all = []
    for st in (segment_states or []):
        _pos, _cov, _ivs = segment_coverage(
            st.get("driver"), st.get("cap"),
            st.get("start_s", 0.0), st.get("end_s", 0.0))
        _all.extend(_ivs)
    return union_covered_seconds(_all)


def segment_last_stream_end(plan_plays, live_ranges=None,
                            own_ranges=None):
    """انتهای آخرین استریم یک سگمنت (ثانیه مطلق): بیشینه
    پایان استریم‌های plan آن سگمنت. پایان هر استریم اول از
    live_ranges (محدوده‌های تازه اتصال control، از onMetaData)
    خوانده می‌شود، بعد از own_ranges (محدوده‌های خود درایور
    سگمنت)، و در آخر از stream_end_s خود plan. اگر برای هیچ
    استریمی پایانی معلوم نباشد، None است. تابع خالص."""
    _best = None
    for _pl in (plan_plays or []):
        if (_pl or {}).get("tail_probe"):
            continue
        _nm = (_pl or {}).get("streamName")
        if not _nm:
            continue
        _end = None
        for _src in (live_ranges, own_ranges):
            if isinstance(_src, dict) and _nm in _src:
                try:
                    _end = float(_src[_nm][1])
                except Exception:
                    _end = None
                break
        if _end is None:
            try:
                _end = float(_pl.get("stream_end_s"))
            except (TypeError, ValueError):
                _end = None
        if _end is not None and (_best is None or _end > _best):
            _best = _end
    return _best


def segment_done_ready(*, pos, start_s, end_s, covered, idle,
                       all_stopped, last_stream_end,
                       coverage_tolerance=None, media_tolerance=None):
    """آیا سگمنت «تمام» شده است؟ pos موقعیت مطلق مدیا و
    end_s انتهای مطلق پنجره است. برمی‌گرداند (ready, kind) که kind
    یکی از این‌هاست یا None:
    - "window_end" (اجرای قبلی، مسیر اصلی): موقعیت به انتهای پنجره رسید
      و پوشش یکتا دست‌کم طول پنجره منهای تلورانس است، یا 120 ثانیه
      سکوت باینری بوده است.
    - "last_stream_end": موقعیت به انتهای آخرین استریم سگمنت رسید
      (وقتی دم کلاس سکوت است و پنجره تا انتهای کلاس می‌رود ولی
      آخرین استریم زودتر تمام شده است — اثبات زنده پنجره تا
      4415.1 ولی آخرین صدا تا 3613.3).
    - "stopped_silence": همه استریم‌های playشده Play.Stop گرفته‌اند
      و 120 ثانیه هیچ فریم باینری‌ای نیامده است، و دست‌کم کمی مدیا
      رسیده است (covered > 0 — سگمنتی که هیچ مدیایی نگرفته با این
      مسیر تمام نمی‌شود؛ آن را منطق retry/dead پوشش می‌دهد).
    ترتیب اولویت: window_end، بعد last_stream_end، بعد
    stopped_silence. تابع خالص."""
    if coverage_tolerance is None:
        coverage_tolerance = SEGMENT_DONE_COVERAGE_TOLERANCE_SECONDS
    if media_tolerance is None:
        media_tolerance = MEDIA_COMPLETE_TOLERANCE_SECONDS
    try:
        _pos = float(pos)
        _end = float(end_s)
        _start = float(start_s)
        _cov = float(covered)
    except (TypeError, ValueError):
        return False, None
    _win_len = _end - _start
    if _pos >= _end - 0.001 and (
            _cov >= _win_len - float(coverage_tolerance) or idle):
        return True, "window_end"
    if last_stream_end is not None:
        try:
            if _pos >= float(last_stream_end) - float(media_tolerance):
                return True, "last_stream_end"
        except (TypeError, ValueError):
            pass
    if all_stopped and idle and _cov > 0:
        return True, "stopped_silence"
    return False, None


def segment_is_stalled(state, now, timeout=None):
    """آیا اتصال یک سگمنت مردهٔ خاموش است؟ تابع خالص.
    فقط سکوت کامل می‌شمرد: هیچ فریم متنی و هیچ فریم باینری برای
    timeout ثانیه (پیش‌فرض SEGMENT_STALL_TIMEOUT_SECONDS = 30).
    اتصالی که heartbeat می‌گیرد (ولی هنوز باینری نگرفته — مثلاً
    استریم‌هایش هنوز شروع نشده‌اند) مرده نیست؛ اتصال بسته/تمام/مرده
    یا اتصالی که needs_reconnect دارد هم مشمول نیست (ws باید باز
    باشد). برمی‌گرداند (stalled_bool, silent_seconds_or_None).
    مبنای زمان: آخرین فریم دریافتی (last_frame_at) و اگر هنوز هیچ
    فریمی نرسیده، زمان باز شدن اتصال (connected_at)."""
    if timeout is None:
        timeout = SEGMENT_STALL_TIMEOUT_SECONDS
    try:
        _now = float(now)
        _to = float(timeout)
    except (TypeError, ValueError):
        return False, None
    if not isinstance(state, dict):
        return False, None
    if state.get("done") or state.get("dead"):
        return False, None
    if state.get("ws") is None:
        return False, None
    if state.get("needs_reconnect"):
        return False, None
    _last = state.get("last_frame_at")
    if _last is None:
        _last = state.get("connected_at")
    if _last is None:
        return False, None
    try:
        _silent = _now - float(_last)
    except (TypeError, ValueError):
        return False, None
    if _silent < 0:
        return False, 0.0
    return (_silent >= _to), round(_silent, 3)


def segment_media_silence_action(now, *, binary_frames=0,
                                 last_binary_at=None,
                                 play_started_at=None,
                                 connected_at=None,
                                 start_s=None, known_media_end=None,
                                 others_all_done=False,
                                 media_silence_reconnects=0):
    """سکوت باینری یک سگمنت چه اقدامی می‌خواهد؟ تابع خالص.
    فریم متنی/heartbeat حساب نمی‌شود؛ فقط باینری مدیا مهم است
    (درس اجرای piwwwm3lmxbq: سگمنت دم خالی صفر باینری گرفت ولی
    متن می‌آمد و هیچ شرط پایانی فعال نشد). برمی‌گرداند
    (action, silent_seconds) که action یکی از این‌هاست یا None:
    - "done_empty": هیچ باینری‌ای هرگز نیامده و مهلت گذشته است —
      پنجره خالی است (بیرون از مدیای واقعی) و سگمنت تمام می‌شود.
      مهلت: SEGMENT_EMPTY_GRACE_SECONDS از شروع play؛ اگر شروع
      پنجره از انتهای مدیای شناخته‌شده جلوتر باشد یا همه
      سگمنت‌های دیگر تمام شده باشند،
      SEGMENT_EMPTY_BEYOND_END_SECONDS. اگر play اصلاً شروع نشده،
      مبنا باز شدن اتصال + SEGMENT_NO_PLAY_GRACE_SECONDS است.
    - "reconnect": مدیا آمده ولی
      SEGMENT_MEDIA_SILENCE_SECONDS سکوت باینری بوده و هنوز سقف
      اتصال دوباره سکوت مدیا تمام نشده — مثل مرگ خاموش، اتصال
      دوباره با ازسرگیری از پوشش.
    - "done_partial": مدیا آمده، سکوت باینری ادامه دارد و اتصال
      دوباره‌های سکوت مدیا تمام شده‌اند — سگمنت با پوشش جزئی
      تمام می‌شود (نه واگذاری به control).
    صدا زدن فقط برای سگمنت‌های 1 به بعدِ باز و در حال خواندن است؛
    سگمنت بازنشده/در حال اتصال دوباره را منطق retry خودش اداره
    می‌کند."""
    try:
        _now = float(now)
        _frames = int(binary_frames or 0)
    except (TypeError, ValueError):
        return None, None
    if _frames <= 0:
        if play_started_at is not None:
            try:
                _silent = _now - float(play_started_at)
            except (TypeError, ValueError):
                return None, None
            _grace = SEGMENT_EMPTY_GRACE_SECONDS
            _beyond = False
            if start_s is not None and known_media_end is not None:
                try:
                    _beyond = (float(start_s)
                               >= float(known_media_end) - 1.0)
                except (TypeError, ValueError):
                    _beyond = False
            if _beyond or others_all_done:
                _grace = SEGMENT_EMPTY_BEYOND_END_SECONDS
            if _silent >= _grace:
                return "done_empty", round(_silent, 3)
            return None, round(max(0.0, _silent), 3)
        if connected_at is not None:
            try:
                _silent = _now - float(connected_at)
            except (TypeError, ValueError):
                return None, None
            if _silent >= SEGMENT_NO_PLAY_GRACE_SECONDS:
                return "done_empty", round(_silent, 3)
            return None, round(max(0.0, _silent), 3)
        return None, None
    if last_binary_at is None:
        return None, None
    try:
        _silent = _now - float(last_binary_at)
    except (TypeError, ValueError):
        return None, None
    if _silent < SEGMENT_MEDIA_SILENCE_SECONDS:
        return None, round(max(0.0, _silent), 3)
    try:
        _rec = int(media_silence_reconnects or 0)
    except (TypeError, ValueError):
        _rec = 0
    if _rec < SEGMENT_MEDIA_SILENCE_MAX_RECONNECTS:
        return "reconnect", round(_silent, 3)
    return "done_partial", round(_silent, 3)


def effective_media_duration(index_duration, stream_ranges,
                             index_streams):
    """مدت مؤثر کلاس برای سنجش media_complete (ثانیه):
    min(مدت ایندکس، انتهای آخرین استریم صوتی/تصویری)، فقط وقتی
    مدت همه استریم‌های AV از onMetaData معلوم باشد؛ وگرنه مدت
    ایندکس. دم کلاس که سکوت است (آخرین استریم زودتر تمام شده)،
    media_complete با انتهای آخرین استریم سنجیده می‌شود، نه با
    مدت ایندکس. تابع خالص."""
    try:
        _dur = float(index_duration)
    except (TypeError, ValueError):
        return None
    _av = [s.get("streamName") for s in (index_streams or [])
           if _is_av_stream(s or {}) and s.get("streamName")]
    if not _av:
        return _dur
    _ranges = stream_ranges or {}
    if not all(_n in _ranges for _n in _av):
        return _dur
    try:
        _last = max(float(_ranges[_n][1]) for _n in _av)
    except Exception:
        return _dur
    return min(_dur, _last)


def segment_initial_done(plan_plays):
    """سگمنتی که در plan هیچ استریمی ندارد (پنجره خالی —
    همه استریم‌ها پیش از شروع پنجره تمام شده‌اند)، از همان اول
    «تمام» است؛ وگرنه ضبط تا سقف مدت منتظر می‌ماند. برمی‌گرداند
    (done, reason_or_None). تابع خالص."""
    if plan_plays:
        return False, None
    return True, ("در این سگمنت استریمی نیست (همه استریم‌ها پیش از "
                  "شروع پنجره تمام شده‌اند)")


def _merged_coverage_gaps(frames, index_duration):
    """پوشش و شکاف‌های تجمیعی روی فریم‌های مرج‌شده.
    frames: لیست (streamName, abs_ms, typ, body, label)؛
    index_duration در ثانیه (یا None). به‌ازای هر استریم،
    timestampهای مطلق یکتا با گاف حداکثر 200 میلی‌ثانیه به بازه
    تبدیل می‌شوند و union آن‌ها پوشش کل است؛ شکاف‌های بیشتر از
    200 میلی‌ثانیه در [0, index_duration] برمی‌گردند:
    (covered_seconds, gaps) که هر gap [شروع_ثانیه، پایان_ثانیه،
    میلی‌ثانیه] است. اگر index_duration نباشد یا نامعتبر باشد،
    پوشش حساب می‌شود ولی شکافی نیست. همان منطقی است که قبلاً
    در انتهای merge_segment_frames بود (حالا برای پر کردن شکاف‌ها
    هم استفاده می‌شود)."""
    _per_stream_ts = {}
    for _name, _abs_ms, _typ, _body, _label in frames:
        _per_stream_ts.setdefault(_name, set()).add(int(_abs_ms))
    _intervals = []
    for _name, _tss in _per_stream_ts.items():
        _sorted = sorted(_tss)
        if not _sorted:
            continue
        _s = _p = _sorted[0]
        for _t in _sorted[1:]:
            if _t - _p <= 200:
                _p = _t
            else:
                _intervals.append((_s / 1000.0, _p / 1000.0))
                _s = _p = _t
        _intervals.append((_s / 1000.0, _p / 1000.0))
    _covered = union_covered_seconds(_intervals)
    _gaps = []
    if index_duration is not None:
        try:
            _dur = float(index_duration)
        except (TypeError, ValueError):
            _dur = None
        if _dur is not None and _dur > 0:
            _merged = []
            for _a, _b in sorted(_intervals):
                if _merged and _a <= _merged[-1][1] + 0.2:
                    _merged[-1] = (_merged[-1][0],
                                   max(_merged[-1][1], _b))
                else:
                    _merged.append((_a, _b))
            _cursor = 0.0
            for _a, _b in _merged:
                if _a - _cursor > 0.2:
                    _gaps.append([round(_cursor, 3), round(_a, 3),
                                  round((_a - _cursor) * 1000.0)])
                _cursor = max(_cursor, _b)
            if _dur - _cursor > 0.2:
                _gaps.append([round(_cursor, 3), round(_dur, 3),
                              round((_dur - _cursor) * 1000.0)])
    return _covered, _gaps


def merge_segment_frames(sources, out_path, index_duration=None):
    """ادغام فریم‌های باینری همه سگمنت‌ها در یک frames.bin:
    sources لیستی از dict با کلیدهای label (نام اتصال)، frames_path،
    plays ([{"ns_id", "stream_name", "stream_type", "start_s"}] از
    driver.media_played آن اتصال)، seg_start_s و seg_end_s (پنجره
    آن سگمنت، ثانیه).
    - timestamp مطلق هر فریم = play_start + ts نسبی (مدل اثبات‌شده
      در تست زنده C)؛ فریم‌هایی که timestamp مطلقشان بیرون از پنجره
      سگمنتشان است دور انداخته می‌شوند (اتصال سگمنت ممکن است بعد
      از انتهای پنجره‌اش هم فریم بفرستد — آن‌ها مال سگمنت دیگری‌اند)،
      مگر اینکه داخل یک شکاف پوشش تجمیعی بیفتند (اجرای قبلی — پر کردن
      شکاف: اتصالی که بعد از پنجره‌اش هم ادامه داده، مدیای واقعی
      همان زمان کلاس را دارد؛ اگر هیچ سگمنتی آن بازه را پوشش نداده،
      فریم نگه داشته می‌شود تا حفرهٔ سکوت نماند؛ dedup هم‌پوشانی
      را حذف می‌کند).
    - dedup با کلید (streamName, abs_ts_ms, md5(body)) — هم‌پوشانی
      5 ثانیه‌ای سگمنت‌های مجاور دقیقاً همین‌جا حذف می‌شود (در تست
      C: 4087 فریم یکتا، فقط 3 تکراری).
    - هر استریم (به نام، نه به اتصال) یک nsId کانونی تازه می‌گیرد
      (nsID_1، nsID_2، ...) و timestampهایش re-base می‌شوند: اولین
      فریم نگه‌داشته‌شده ts=0 می‌گیرد و start گروه = زمان مطلق همان
      فریم می‌شود — چون _build_timeline_mp4 هر FLV را با
      setpts=PTS-STARTPTS+start روی تایم‌لاین می‌گذارد و span آن
      (آخرین منهای اولین timestamp) را می‌خواند؛ اگر 5 ثانیه اول
      یک گروه در dedup افتاده باشد، بدون re-base کل گروه 5 ثانیه
      زودتر می‌نشست.
    - برمی‌گرداند (stream_info, stats) که stream_info همان ورودی
      try_reconstruct است ({canonical_ns_id: {streamType,
      streamName, start}}) و stats شامل unique_frames،
      dupes_removed، covered_seconds (union روی تایم‌لاین کلاس) و
      gaps_over_200ms است."""
    _kept = []  # (stream_name, abs_ts_ms, type, body, src_label)
    _stats_sources = []
    _n_read = 0
    _n_unparsed = 0
    _n_unknown_ns = 0
    _n_out = 0
    # نامزدهای پر کردن شکاف: (name, abs_ms, typ, body,
    # label, src_index) — فریم‌های بیرون‌پنجره که timestamp مطلقشان
    # داخل یک شکاف پوشش می‌افتد.
    _out_candidates = []
    for _si, src in enumerate(sources or []):
        _label = src.get("label", "?")
        _plays = {p.get("ns_id"): p for p in (src.get("plays") or [])
                  if p.get("ns_id")}
        _s0_ms = int(round(float(src.get("seg_start_s", 0.0)) * 1000.0))
        _e0_ms = int(round(float(src.get("seg_end_s", 0.0)) * 1000.0))
        _read = 0
        _kept_src = 0
        try:
            _payloads = read_frame_payloads(src["frames_path"])
        except Exception:
            _payloads = []
        for _p in _payloads:
            _read += 1
            _f = parse_binary_frame(_p)
            if _f is None:
                _n_unparsed += 1
                continue
            _play = _plays.get(_f["ns_id"])
            if _play is None:
                _n_unknown_ns += 1
                continue
            _abs_ms = (int(round(float(_play.get("start_s") or 0.0)
                                 * 1000.0))
                       + int(_f["timestamp_ms"]))
            if _abs_ms < _s0_ms or _abs_ms > _e0_ms:
                # دور نریز؛ شاید داخل یک شکاف پوشش باشد
                # (پر کردن شکاف، بعد از خواندن همهٔ منابع).
                _out_candidates.append(
                    (_play.get("stream_name") or "?",
                     _abs_ms, int(_f["type"]),
                     bytes(_f["body"]), _label, _si))
                continue
            _kept.append((_play.get("stream_name") or "?",
                          _abs_ms, int(_f["type"]),
                          bytes(_f["body"]), _label))
            _kept_src += 1
        _n_read += _read
        _stats_sources.append({"label": _label,
                               "frames_path": src.get("frames_path"),
                               "frames_read": _read,
                               "frames_kept": _kept_src,
                               "hole_fillers": 0})
    # --- پر کردن شکاف‌ها با فریم‌های بیرون‌پنجره ---
    # شکاف‌ها از پوشش فریم‌های داخل‌پنجره حساب می‌شوند؛ فریمی
    # بیرون‌پنجره که timestamp مطلقش داخل یک شکاف می‌افتد، نگه
    # داشته می‌شود (مدیای واقعی همان زمان کلاس است). تصمیم با
    # شکاف‌های اولیه گرفته می‌شود (نه تدریجی)، پس همهٔ فریم‌های
    # داخل یک شکاف نگه داشته می‌شوند و dedup هم‌پوشانی را حذف
    # می‌کند. فریم بیرون‌پنجره‌ای که داخل هیچ شکافی نیست، مثل قبل
    # دور ریخته می‌شود. اگر index_duration نباشد، شکافی نیست و همه
    # مثل قبل دور ریخته می‌شوند.
    _n_hole = 0
    _hole_by_src = {}
    if _out_candidates and index_duration is not None:
        _, _base_gaps = _merged_coverage_gaps(_kept, index_duration)
        _gap_ms = [(int(round(_g[0] * 1000.0)),
                    int(round(_g[1] * 1000.0))) for _g in _base_gaps]
        for _cand in _out_candidates:
            _in_gap = False
            for _gs, _ge in _gap_ms:
                if _gs <= _cand[1] <= _ge:
                    _in_gap = True
                    break
            if not _in_gap:
                continue
            _kept.append(_cand[:5])
            _n_hole += 1
            _hole_by_src[_cand[5]] = _hole_by_src.get(_cand[5], 0) + 1
    for _si2, _hc in _hole_by_src.items():
        _stats_sources[_si2]["frames_kept"] += _hc
        _stats_sources[_si2]["hole_fillers"] = _hc
    _n_out = len(_out_candidates) - _n_hole
    _seen = set()
    _unique = []
    _n_dupes = 0
    for _name, _abs_ms, _typ, _body, _label in _kept:
        _key = (_name, _abs_ms,
                hashlib.md5(_body).hexdigest())
        if _key in _seen:
            _n_dupes += 1
            continue
        _seen.add(_key)
        _unique.append((_name, _abs_ms, _typ, _body, _label))
    # گروه‌بندی فقط بر اساس نام استریم (نه اتصال): یک استریم در
    # چند سگمنت play شده است و فریم‌های همه آن‌ها باید زیر یک nsId
    # کانونی واحد روی یک تایم‌لاین بنشینند — اگر بر اساس (اتصال،
    # استریم) گروه‌بندی شود، همان استریم چند بار در try_reconstruct
    # ظاهر می‌شود و صدا/تصویر دوبار روی هم می‌نشیند.
    _groups = {}
    _order = []
    for _name, _abs_ms, _typ, _body, _label in _unique:
        if _name not in _groups:
            _groups[_name] = []
            _order.append(_name)
        _groups[_name].append((_abs_ms, _typ, _body))
    _stream_info = {}
    _group_meta = []
    _ns_counter = 0
    _out_payloads = []
    for _name in _order:
        _frames = sorted(_groups[_name], key=lambda x: x[0])
        _ns_counter += 1
        _cns = f"nsID_{_ns_counter}"
        _first_abs = _frames[0][0]
        _play = None
        _play_label = None
        for _src in (sources or []):
            for _p in (_src.get("plays") or []):
                if _p.get("stream_name") == _name:
                    _play = _p
                    _play_label = _src.get("label")
                    break
            if _play is not None:
                break
        _stype = (_play or {}).get("stream_type", "")
        # start گروه = زمان مطلق اولین فریم نگه‌داشته‌شده؛ tsها
        # نسبت به همان فریم re-base می‌شوند.
        _group_start_s = _first_abs / 1000.0
        for _abs_ms, _typ, _body in _frames:
            _rel_ms = _abs_ms - _first_abs
            _ns_b = _cns.encode("ascii")
            _payload = (bytes([_typ])
                        + int(_rel_ms).to_bytes(4, "big")
                        + len(_ns_b).to_bytes(4, "big") + _ns_b + _body)
            _out_payloads.append(_payload)
        _stream_info[_cns] = {"streamType": _stype,
                              "streamName": _name,
                              "start": round(_group_start_s, 3)}
        _group_meta.append({"ns_id": _cns, "label": _play_label,
                            "stream_name": _name,
                            "stream_type": _stype,
                            "start_s": round(_group_start_s, 3),
                            "frames": len(_frames),
                            "first_abs_ms": _first_abs,
                            "last_abs_ms": _frames[-1][0]})
    with open(out_path, "wb") as _f:
        for _pl in _out_payloads:
            _f.write(struct.pack(">I", len(_pl)))
            _f.write(_pl)
    # پوشش تایم‌لاین کلاس و گاف‌ها — بعد از dedup و با احتساب
    # فریم‌های پرکنندهٔ شکاف : همان هلپر _merged_coverage_gaps.
    _covered, _gaps = _merged_coverage_gaps(_unique, index_duration)
    _stats = {"sources": _stats_sources,
              "frames_read": _n_read,
              "frames_unparsed": _n_unparsed,
              "frames_unknown_ns": _n_unknown_ns,
              "frames_out_of_window": _n_out,
              "hole_fillers_kept": _n_hole,
              "unique_frames": len(_unique),
              "dupes_removed": _n_dupes,
              "groups": _group_meta,
              "covered_seconds": round(_covered, 3),
              "gaps_over_200ms": _gaps,
              "merged_frames_file": out_path}
    return _stream_info, _stats


class PlaybackDriver:
    """ماشین حالت «زدن دکمه Play» بعد از accepted — state machine، نه
    حدس کور: فقط بعد از gateway_accepted شروع می‌شود، اول ایندکس را
    می‌خواهد، بعد فقط استریم‌هایی را play می‌کند که سرور در ایندکس
    معرفی کرده است. اگر ایندکس نیامد، چیزی play نمی‌شود و نام استریم
    اختراع نمی‌شود.
    پیش‌زمینه: در مرورگر، ضبط خودبه‌خود پخش نمی‌شود؛ کاربر اول دکمه
    Play را می‌زند (مشاهده حسین) — پس این توالی، تقلید همان کلیک
    Play است، نه یک قدم خودکار بعد از accepted.
    توالی از پیام‌های واقعی Play-click در مرورگر آمده و
    جایگزین فرضیه قبلی (play indexstream) شده است: استریم‌های داده
    اول (mediaAvailable:false، play با start/length/reset)، بعد
    استریم AV (cameraVoip، mediaAvailable:true، receiveAudio قبل و
    بعد از play، start از ایندکس). نام استریم‌ها مختص هر ضبط‌اند و
    فقط از ایندکس سرور یاد گرفته می‌شوند؛ مثال‌های دیده‌شده
    (f1stage2، f1chat0، f1content1، transcriptstream، cameraVoip_1_3)
    هرگز hardcode نمی‌شوند. فقط درخواست ایندکس (createNetStream
    nsID_0 + startLoadEditInfo + preloadStreams) هنوز از PROTOCOL.md
    §4 است و فرضیه باقی می‌ماند — چون پیام‌های ایندکس روی اتصال‌های
    موازی دیگر مرورگر بوده‌اند و در این پنجره دیده نشده‌اند."""

    def __init__(self, enabled=True, play_all=False, log_fn=None,
                 responder_fn=None, index_wait=INDEX_WAIT_SECONDS,
                 unpause=True, index_play=True, receive_video=True,
                 sent_log_path=None,
                 stream_created_wait=STREAM_CREATED_WAIT_SECONDS,
                 label_prefix="", play_name_slash="strip",
                 pause_cycle=False, av_play_reset=1,
                 av_create_name="wildcard", data_streams=True,
                 segment_start_s=None, segment_end_s=None,
                 data_start_s=None, tail_probe_streams=None):
        self.enabled = enabled
        self.play_all = play_all
        self.log_fn = log_fn or (lambda *a, **k: None)
        self.responder_fn = responder_fn
        self.index_wait = index_wait
        self.unpause_enabled = bool(unpause)
        # پیشوند label برای درایور اتصال مدیا ("media-"): پیام‌های
        # ارسالی دو اتصال در یک sent.jsonl می‌روند و با همین پیشوند از
        # هم جدا می‌شوند؛ nsIdها در هر اتصال مستقل‌اند (media-nsID_1...).
        self.label_prefix = label_prefix or ""
        # play indexstream (PROTOCOL.md §4) دوباره روشن است:
        # ایندکس باید با play درخواست شود؛ دو call کشف به‌تنهایی در
        # اجرای واقعی قبلی جواب خالی دادند ({} و null).
        self.index_play = bool(index_play)
        self.index_play_sent = False
        # receiveVideo (فرضیه): NSFunc receiveVideo با
        # action:true قبل و بعد از play استریم AV، آینه receiveAudio.
        # در پنجره Play-click مرورگر دیده نشد، ولی مرورگر ویدیو را
        # پخش می‌کرد؛ پس جایی باید subscribe ویدیو را بفرستد.
        self.receive_video = bool(receive_video)
        # لاگ پیام‌های ارسالی: JSON کامل هر پیام (پوشانده‌شده)
        # در sent_log_path نوشته می‌شود؛ اگر None بود، فقط در حافظه
        # می‌ماند و شمارش آن در summary می‌آید.
        self.sent_log_path = sent_log_path
        self.sent_records = []
        # انتظار StreamCreated: برای هر nsId، createNetStream
        # فرستاده می‌شود و receiveAudio/play فقط بعد از رسیدن onStatus
        # Success/StreamCreated همان nsId فرستاده می‌شوند. در اجرای
        # واقعی اجرای قبلی، فرستادن 4 پیام در یک burst ده خطای «Failed to
        # parse input message» داد و فقط 2 استریم از 7 تا Play.Start
        # گرفتند.
        self.stream_created = set()
        self.create_sent_names = set()
        self.ns_for_name = {}
        # jump-play (پوشش پنجره سگمنت مرده روی اتصال control):
        # {streamName: start_s} — استریمی که یک بار از ابتدای خودش
        # play شده، یک بار دیگر هم از شروع یک پنجره مرده play می‌شود
        # (nsId تازه، start تازه). jump_played: {(name, start)} های
        # انجام‌شده؛ jump_ns_for_name: nsId هر jump-play (جدا از
        # ns_for_name تا نگاشت play اول خراب نشود).
        self.jump_plays = {}
        self.jump_played = set()
        self.jump_ns_for_name = {}
        # nsId -> {"stream", "av", "since", "warned"}
        self.created_wait = {}
        self.created_wait_timeout = float(stream_created_wait)
        # responderIdهای دو call کشف (startLoadEditInfo / preloadStreams)
        # تا جواب‌هایشان با شکل کامل params لاگ شوند.
        self.discovery_responder_ids = set()
        self.discovery_replies = []
        self.started = False
        self.started_at = None
        self.stage = "idle"
        self.index_duration = None
        self.index_streams = []
        self.index_received = False
        self.index_timeout_logged = False
        self.media_started = False
        self.media_played = []
        self.played_names = set()
        # ردیابی Play.Start/Play.Stop (برای پایان ضبط کامل
        # --full): nsIdهایی که سرور Play.Start و Play.Stopشان را
        # فرستاده است. با اتصال دوباره صفر می‌شوند (nsIdها روی اتصال
        # تازه دوباره استفاده می‌شوند و Stop اتصال قبلی نباید حساب شود).
        self.play_started = set()
        self.play_stopped = set()
        # رویدادهای اسلاید (PDF) روی استریم‌های داده: playEvent/
        # onData با setPdfContentSo و مانند آن (متن کامل فریم بررسی
        # می‌شود؛ روی اتصال دوباره صفر نمی‌شوند — دانش تجمعی است).
        # اگر ضبطی اصلاً استریم screenshare نداشته باشد، همین‌ها تنها
        # رد اسلایدها هستند و در گزارش بازسازی می‌آیند تا نسخه بعدی
        # بتواند اسلایدها را از روی داده بازسازی کند.
        self.slide_event_streams = set()
        self.slide_event_count = 0
        # خط زمانی اسلایدها (تجمعی روی اتصال دوباره صفر
        # نمی‌شوند — دانش تجمعی است، مثل slide_event_count):
        # slide_changes: [{"time_ms", "time_s", "page", "prev_page",
        #   "b_page", "uid"}] به ترتیب رسیدن؛ slide_document: سند
        # به‌اشتراک‌گذاشته‌شده {"name", "totalSlides", "start_ms"} یا
        # None؛ slide_segments: سگمنت‌های محتوا [{"kind", "name",
        #   "start_ms", "end_ms", "ctID"}] که end_ms تا وقتی سگمنت
        # باز است None می‌ماند. slide_events_parsed: رویدادهای
        # setPdfContentSo که با موفقیت پارس شدند (با زمان معتبر).
        self.slide_changes = []
        self.slide_document = None
        self.slide_segments = []
        self.slide_events_parsed = 0
        # فعال‌سازی‌های محتوا [{time_ms, ct_id, kind, name,
        # via}] به ترتیب رسیدن؛ تجمعی (روی اتصال دوباره صفر نمی‌شود).
        # _first_content_ms زمان اولین رویداد محتواست: دسته snapshot
        # شروع ضبط همه همان timestamp را دارد و فعال‌سازی نیست.
        self.content_activations = []
        self._first_content_ms = None
        # استریم‌های داده (فقط اتصال control): نام‌های
        # DATA_STREAM_NAMES با همان قانون دوفازی اجرای قبلی (create اول،
        # play فقط بعد از StreamCreated همان nsId) play می‌شوند.
        # data_played_names_cum تجمعی است (روی اتصال دوباره صفر
        # نمی‌شود) و شمار data_streams_played در slides.json از
        # روی آن است؛ بقیه وضعیت اتصال با reset_for_reconnect صفر
        # می‌شوند تا روی اتصال تازه دوباره ساخته شوند.
        self.data_streams_enabled = bool(data_streams)
        # شروع play استریم داده: control از 0 با length=-1؛
        # درایور سگمنت از شروع پنجرهٔ خودش با طول پنجره، تا
        # رویدادهای صفحهٔ انتهای کلاس هم برسند (play تکی از 0
        # روی control با pacing عقب می‌ماند و ضبط با تمام‌شدن
        # سگمنت‌های AV تمام می‌شد — اقتصاد ct16).
        self.data_start_s = data_start_s
        # تشخیص رویداد صفحه: شمارش بر اساس ct نسبت‌داده‌شده،
        # بدون نسبت، و آخرین زمان رویداد دیده‌شده.
        self.page_events_by_ct = {}
        self.page_events_unattributed = 0
        self.page_event_max_time_ms = None
        self.data_create_sent_names = set()
        self.data_created_wait = {}
        self.data_played = []
        self.data_played_names = set()
        self.data_played_at = None
        self.data_stopped_ns = set()
        self.tail_probe_played_at = None
        self.data_played_names_cum = set()
        # نام استریم‌های داده: اول fallback اصلاح‌شده
        # (ftstage2/ftchat0/ftcontent1/transcriptstream)، بعد هر نام
        # تازه‌ای که از layoutManagerSerialized خود ضبط بیاید (مثل
        # ftcontent6 برای پاد محتوای دوم) به آن اضافه و play می‌شود.
        # data_stream_results نتیجه Play.Start/StreamNotFound هر
        # استریم داده است (StreamNotFound دیگر هرگز ساکت نمی‌ماند)؛
        # pdf_ct_by_ns نگاشت nsId→ctID از ثبت __registerSo__
        # (public/all/<ctID>_pdfContent8) برای نسبت‌دادن رویدادهای
        # صفحه به سند درست است. هر سه تجمعی‌اند؛ pdf_ct_by_ns با
        # اتصال دوباره صفر می‌شود (nsIdها دوباره استفاده می‌شوند).
        self.data_stream_names = list(DATA_STREAM_NAMES)
        self.data_stream_results = {}
        # probe دم: نامزدهای استریم AV که در ایندکس نیستند
        # (از plan سگمنت)؛ نتیجهٔ هرکدام و زمان play داده/Probe
        # برای نگه‌داشتن سگمنت دم تا رسیدن رویدادهای صفحهٔ دم.
        self.tail_probe_streams = list(tail_probe_streams or [])
        self.tail_probe_results = {}
        self.tail_probe_played_at = None
        self.data_played_at = None
        self.data_stopped_ns = set()
        self.pdf_ct_by_ns = {}
        self.pdf_so_registrations = []
        self.av_played = False
        self.unpause_sent = False
        self.unpause_ns_id = None
        self.unpause_fallback = False
        self.sent = []
        self.ns_counter = 0
        # حذف «/» اول نام استریم در play (پیش‌فرض strip؛ با
        # keep نام خام ایندکس فرستاده می‌شود). مقدار نامعتبر رد می‌شود.
        if play_name_slash not in ("strip", "keep"):
            raise ValueError(
                f"play_name_slash must be 'strip' or 'keep', "
                f"got {play_name_slash!r}")
        self.play_name_slash = play_name_slash
        # چرخه pause اختیاری (پیش‌فرض خاموش): بعد از Play.Start
        # هر استریم AV، pause:false، بعد ~1 ثانیه pause:true با
        # isSeeking:false، بعد ~1 ثانیه دوباره pause:false — تقلید
        # جفت‌های pause مرورگر وسط جلسه. غیربلوکه‌کننده است: on_text
        # چرخه را در pause_cycle_pending می‌گذارد و maybe_pause_cycle
        # که از حلقه ضبط صدا زده می‌شود، هر قدم را سر موعدش می‌فرستد.
        # pause_cycles (برای summary) تجمعی است و با reset_for_reconnect
        # صفر نمی‌شود؛ pending و cycled با اتصال دوباره صفر می‌شوند تا
        # چرخه روی اتصال تازه دوباره انجام شود.
        self.pause_cycle = bool(pause_cycle)
        self.pause_cycle_pending = {}
        self.pause_cycled = set()
        self.pause_cycles = []
        # پیام‌های دقیق مرورگر به‌ازای نوع استریم (اسکرین‌شات
        # کامل تازه، همان ضبط phodejzzmc7t): play استریم AV با reset:1
        # و mediaAvailable:true؛ play استریم داده با reset:3 و
        # mediaAvailable:false. createNetStream استریم AV با streamName
        # "*/<bare>" و mediaAvailable:true؛ استریم داده بدون streamName.
        # av_play_reset فقط 1 یا 3 و av_create_name فقط "wildcard" یا
        # "plain" قبول می‌شود؛ مقدار نامعتبر رد می‌شود.
        if av_play_reset not in (1, 3):
            raise ValueError(
                f"av_play_reset must be 1 or 3, got {av_play_reset!r}")
        if av_create_name not in ("wildcard", "plain"):
            raise ValueError(
                f"av_create_name must be 'wildcard' or 'plain', "
                f"got {av_create_name!r}")
        self.av_play_reset = int(av_play_reset)
        self.av_create_name = av_create_name
        # پنجره سگمنت این درایور (ثانیه مطلق کلاس؛ None یعنی
        # بدون پنجره = رفتار هر استریم از startTime خودش play
        # می‌شود). اتصال control پنجره [0, D/N] و اتصال سگمنت i پنجره
        # خودش را دارد؛ استریمی که محدوده‌اش با پنجره هم‌پوشانی ندارد
        # اصلاً play نمی‌شود و play استریم‌های داخل پنجره از
        # max(شروع استریم، شروع پنجره) شروع می‌شود.
        try:
            self.segment_start_s = (None if segment_start_s is None
                                    else float(segment_start_s))
        except (TypeError, ValueError):
            self.segment_start_s = None
        try:
            self.segment_end_s = (None if segment_end_s is None
                                  else float(segment_end_s))
        except (TypeError, ValueError):
            self.segment_end_s = None
        # مدت واقعی هر استریم (ثانیه) از onMetaData همان
        # استریم (nsId) + محدوده آن (start_s, end_s)؛ برای
        # برنامه‌ریزی سگمنت‌ها (درس تست C: استریم اصلی در ~2994.9
        # ثانیه تمام می‌شد و سگمنت شروع‌شونده در 3158 ثانیه نباید
        # آن را play می‌کرد). first_pacing_ms: اولین pacingTick هر
        # nsId (ساعت مطلق مدیا، میلی‌ثانیه) برای تشخیص رد شدن شروع
        # دلخواه؛ start_rejected_streams: استریم‌هایی که سرور شروع
        # درخواستی‌شان را نادیده گرفت (تجمعی، روی اتصال دوباره هم
        # می‌ماند — آن استریم را فقط اتصال control پوشش می‌دهد).
        self.stream_durations = {}
        self.stream_ranges = {}
        self.first_pacing_ms = {}
        self.start_rejected_streams = set()
        self.segment_skipped_names = set()
        # از سرگیری از پوشش بعد از اتصال دوباره:
        # {streamName: covered_till_s}؛ _windowed_play_start برای
        # استریم‌های داخل این dict از انتهای پوشش ادامه می‌دهد
        # (به‌جای شروع پنجره) تا مدیای گرفته‌شده دوباره دانلود
        # نشود. استریمی که در dict نیست (تازه آمده یا هنوز باینری
        # نگرفته) مثل قبل از شروع پنجره‌اش play می‌شود.
        self.resume_starts = {}

    def _send(self, ws, label, kind, payload):
        # پیشوند اتصال مدیا ("media-") روی label، تا پیام‌های
        # ارسالی دو اتصال در sent.jsonl و frames_sent از هم جدا باشند.
        label = f"{self.label_prefix}{label}"
        if kind == "binary":
            ws.send_binary(payload)
        else:
            ws.send_text(payload)
        self.sent.append(label)
        # sent log: JSON کامل هر پیام ارسالی playback، با
        # پوشاندن مقادیر شبه‌توکن؛ تا اجرای قبلی فقط label ثبت می‌شد و خطاهای
        # parse سرور را نمی‌شد به پیام دقیقی نسبت داد. هر رکورد همان
        # موقع نوشته می‌شود تا با kill شدن فرایند هم بماند.
        try:
            _obj = json.loads(payload) if kind != "binary" else None
        except Exception:
            _obj = None
        if isinstance(_obj, dict):
            _rec = {"label": label, "message": _redact_obj(_obj)}
        elif kind == "binary":
            _rec = {"label": label,
                    "payload": f"binary {len(payload)} bytes"}
        else:
            _rec = {"label": label, "payload": redact_text(payload)}
        self.sent_records.append(_rec)
        if self.sent_log_path:
            try:
                with open(self.sent_log_path, "a",
                          encoding="utf-8") as _sf:
                    _sf.write(json.dumps(_rec, ensure_ascii=False) + "\n")
            except Exception:
                pass
        self.log_fn(f"    playback [{label}]: "
                    f"{_describe_frame_payload(kind, payload)}")

    def _next_responder(self):
        if self.responder_fn is not None:
            try:
                return int(self.responder_fn())
            except Exception:
                return None
        return None

    def start(self, ws):
        """کشف استریم: createNetStream nsID_0 + startLoadEditInfo +
        preloadStreams + NSFunc play "indexstream" روی nsID_0
        (PROTOCOL.md §4 — ایندکس onMetaData.duration و playEvent
        با لیست استریم‌ها را برمی‌گرداند).
        play indexstream برگشت. در اجرای قبلی حذف شده بود چون
        مرورگر واقعی در پنجره Play-click هیچ «indexstream»ای play
        نمی‌کند — ولی آن پنجره از جایی شروع می‌شود که ایندکس قبلاً
        گرفته شده (روی اتصال موازی دیگر / زودتر در جلسه)، پس نبودنش
        آنجا هیچ چیزی را ثابت نمی‌کند. و در اجرای واقعی قبلی، دو call
        کشف به‌تنهایی جواب خالی دادند (onResponder responderId=1 با
        params {"arg_0": {}} و responderId=2 با params null) و ایندکس
        هرگز نیامد. با --no-index-play می‌شود این قدم را خاموش کرد."""
        if not self.enabled or self.started:
            return False
        self.started = True
        self.started_at = time.time()
        self.stage = "discovery_sent"
        _r1 = self._next_responder()
        _r2 = self._next_responder()
        for _r in (_r1, _r2):
            if _r is not None:
                self.discovery_responder_ids.add(int(_r))
        frames = [build_create_netstream_frame("nsID_0"),
                  build_nc_call_frame("startLoadEditInfo", "nsID_0", _r1),
                  build_nc_call_frame("preloadStreams", "nsID_0", _r2)]
        for label, kind, payload in frames:
            self._send(ws, label, kind, payload)
            time.sleep(0.05)
        if self.index_play:
            # indexstream یک استریم داده است: reset:3 و
            # mediaAvailable:false (مثل play استریم‌های داده مرورگر).
            self._send(ws, *build_ns_play_frame(
                "nsID_0", "indexstream", 0, -1, 3,
                play_name_slash=self.play_name_slash,
                media_available=False))
            self.index_play_sent = True
            time.sleep(0.05)
            self.log_fn("    playback: discovery sent (createNetStream "
                        "nsID_0 + startLoadEditInfo + preloadStreams + "
                        "play indexstream روی nsID_0) — منتظر onMetaData/"
                        "playEvent با لیست استریم‌ها هستیم.")
        else:
            self.log_fn("    playback: discovery sent (createNetStream "
                        "nsID_0 + startLoadEditInfo + preloadStreams) — "
                        "play indexstream با --no-index-play خاموش است؛ "
                        "منتظر onMetaData/playEvent با لیست استریم‌ها هستیم.")
        return True

    def on_text(self, text):
        """فریم متنی دریافتی را برای ایندکس بررسی می‌کند: onMetaData
        (duration) و playEvent.arg_2 (streamName/streamType/startTime).
        اگر ایندکس تازه‌ای رسید، True برمی‌گرداند."""
        try:
            obj = json.loads(text)
        except Exception:
            return False
        if not isinstance(obj, dict):
            return False
        # StreamCreated: onStatus با code "Success" و
        # description "StreamCreated" روی یک nsId یعنی آن استریم روی
        # سرور ساخته شده و حالا می‌شود receiveAudio/play رویش فرستاد.
        # در اجرای واقعی قبلی، همه nsID_0 تا nsID_7 این جواب را دادند
        # (خط‌های 3، 633، 750، 841، 843، 1024، 1028، 1029) — ولی
        # recorder قبل از رسیدن این جواب‌ها play را فرستاده بود و سرور
        # ده بار «Failed to parse input message» داد.
        if obj.get("method") == "onStatus":
            _st = obj.get("status") or {}
            if (isinstance(_st, dict)
                    and _st.get("code") == "Success"
                    and _st.get("description") == "StreamCreated"
                    and isinstance(obj.get("nsId"), str)):
                _ns = obj["nsId"]
                if _ns not in self.stream_created:
                    self.stream_created.add(_ns)
                    self.log_fn("    playback: StreamCreated رسید "
                                f"({_ns}) — حالا می‌شود روی آن "
                                "receiveAudio/play فرستاد.")
            # ردیابی Play.Start/Play.Stop برای پایان ضبط کامل
            # (--full): هر nsId که Play.Start گرفت در play_started و
            # هر nsId که Play.Stop گرفت در play_stopped می‌رود (روی
            # هر دو نوع استریم، داده و AV). در اجرای واقعی قبلی،
            # Play.Start 20 بار و Play.Stop 17 بار آمد (شکل دقیق:
            # {"method":"onStatus","nsId":"nsID_3","status":{"code":
            # "NetStream.Play.Stop",...},"type":"NsSync"}).
            if (isinstance(_st, dict)
                    and _st.get("code") == "NetStream.Play.Start"
                    and isinstance(obj.get("nsId"), str)):
                self.play_started.add(obj["nsId"])
            if (isinstance(_st, dict)
                    and _st.get("code") == "NetStream.Play.Stop"
                    and isinstance(obj.get("nsId"), str)):
                _ns = obj["nsId"]
                if _ns not in self.play_stopped:
                    self.play_stopped.add(_ns)
                    self.log_fn("    playback: Play.Stop روی "
                                f"{_ns} رسید — این استریم تمام شد.")
            # Play.Start یک استریم AV (فقط با --pause-cycle):
            # چرخه pause را در صف می‌گذارد؛ maybe_pause_cycle که از
            # حلقه ضبط صدا زده می‌شود، قدم‌ها را سر موعد می‌فرستد.
            # فقط استریم‌های AVای که همین درایور play کرده و هنوز چرخه
            # نگرفته‌اند (تکراری و غیر-AV رد می‌شوند).
            if (isinstance(_st, dict)
                    and _st.get("code") == "NetStream.Play.Start"
                    and isinstance(obj.get("nsId"), str)):
                _ns = obj["nsId"]
                if (self.pause_cycle
                        and _ns not in self.pause_cycled
                        and _ns not in self.pause_cycle_pending
                        and any(m.get("nsId") == _ns and m.get("av")
                                for m in self.media_played)):
                    self.pause_cycle_pending[_ns] = {
                        "step": 0, "due": time.time()}
                    self.log_fn("    playback: Play.Start روی "
                                f"{_ns} رسید — چرخه pause در صف است "
                                "(pause:false، بعد pause:true، بعد "
                                "pause:false).")
        # جواب دو call کشف را با شکل کامل params لاگ کن: در
        # اجرای واقعی قبلی، startLoadEditInfo با onResponder
        # responderId=1 و params {"arg_0": {}} و preloadStreams با
        # responderId=2 و params null جواب دادند — خالی بودن جواب،
        # خودش تشخیص است و نباید فقط شمرده شود.
        if obj.get("method") == "onResponder":
            try:
                _rid = int(obj.get("responderId"))
            except Exception:
                _rid = None
            if _rid in self.discovery_responder_ids:
                _params = obj.get("params")
                if _params is None:
                    _shape = "null"
                elif _params == {}:
                    _shape = "empty-dict"
                elif isinstance(_params, dict):
                    _shape = "keys=" + ",".join(sorted(_params.keys()))
                else:
                    _shape = type(_params).__name__
                _rec = {"responderId": _rid, "params_shape": _shape}
                if _rec not in self.discovery_replies:
                    self.discovery_replies.append(_rec)
                    self.log_fn("    playback: جواب discovery رسید "
                                f"(onResponder responderId={_rid}، "
                                f"params: {_shape})")
        # مدت واقعی هر استریم از onMetaData همان nsId: در
        # ضبط واقعی محاسبات، onMetaData روی nsID_1 (cameraVoip) مدت
        # 2346.773 و روی nsID_2 (screenshare) مدت 1985.727 داشت —
        # یعنی مدت کل استریم از شروع خودش، نه باقی‌مانده؛ محدوده آن
        # [startTime/1000، startTime/1000 + duration] است و
        # برنامه‌ریز سگمنت‌ها با همین محدوده کار می‌کند. onMetaData
        # روی nsID_0 مدت کل کلاس است و nsId آن در ns_for_name نیست،
        # پس اینجا نادیده گرفته می‌شود.
        if (obj.get("cmdString") == "onMetaData"
                and isinstance(obj.get("nsId"), str)):
            _dur = _find_duration(obj)
            _ns2name = {v: k for k, v in self.ns_for_name.items()}
            _nm = _ns2name.get(obj["nsId"])
            if _dur is not None and _nm is not None:
                self.stream_durations[_nm] = float(_dur)
                _st = 0.0
                for _s in self.index_streams:
                    if _s.get("streamName") == _nm:
                        try:
                            _st = float(_s.get("startTime") or 0) / 1000.0
                        except (TypeError, ValueError):
                            _st = 0.0
                        break
                self.stream_ranges[_nm] = (_st, _st + float(_dur))
        # اولین pacingTick هر nsId: ساعت مطلق مدیا
        # (میلی‌ثانیه) که سرور با play شروع می‌کند. در تست زنده A،
        # برای play با start=600 اولین tick در 601035 بود — یعنی
        # سرور شروع دلخواه را پذیرفت. اگر اولین tick خیلی عقب‌تر از
        # شروع درخواستی باشد، سرور شروع را نادیده گرفته است
        # (رجوع به check_start_rejection).
        if (obj.get("cmdString") == "pacingTick"
                and isinstance(obj.get("nsId"), str)):
            _ns = obj["nsId"]
            if _ns not in self.first_pacing_ms:
                try:
                    _arg0 = (obj.get("params") or {}).get("arg_0")
                    if isinstance(_arg0, (int, float)):
                        self.first_pacing_ms[_ns] = float(_arg0)
                except Exception:
                    pass
        # رویداد اسلاید روی استریم داده (share-pod): playEvent/
        # onData با setPdfContentSo (یا هر PdfContent) یعنی اسلاید PDF
        # عوض شد / حاشیه‌نویسی شد. نام استریم (یا nsId) ثبت می‌شود تا
        # اگر ضبط استریم screenshare نداشت، در گزارش بازسازی معلوم
        # باشد اسلایدها روی کدام استریم داده بوده‌اند.
        _low = text.lower()
        # نام استریم‌های پاد از layout خود ضبط: هر نام تازه
        # (مثل ftcontent6) به فهرست داده اضافه می‌شود و
        # maybe_play_media همان موقع playش می‌کند.
        if ("layoutmanagerserialized" in _low or "podadded" in _low
                or "roomlayoutchanged" in _low):
            try:
                for _dn in derive_data_stream_names(obj):
                    if _dn not in self.data_stream_names:
                        self.data_stream_names.append(_dn)
                        self.log_fn(
                            "    playback: استریم داده تازه از layout "
                            f"ضبط پیدا شد: {_dn} — play می‌شود.")
            except Exception:
                pass
        # ثبت __registerSo__: رویدادهای setPdfContentSo روی
        # این nsId مال سند ctID داخل soName هستند
        # (public/all/13_pdfContent8 → ctID 13).
        if "__registerso__" in _low:
            try:
                for _reg in parse_register_so_events(obj):
                    _rec = dict(_reg)
                    _rec["nsId"] = obj.get("nsId")
                    if _rec not in self.pdf_so_registrations:
                        self.pdf_so_registrations.append(_rec)
                    if (_reg.get("so_event_name") == "setPdfContentSo"
                            and _reg.get("ct_id") is not None
                            and isinstance(obj.get("nsId"), str)):
                        self.pdf_ct_by_ns[obj["nsId"]] = _reg["ct_id"]
                        self.log_fn(
                            "    playback: رویدادهای صفحه "
                            f"({obj['nsId']}) مال سند ctID="
                            f"{_reg['ct_id']} هستند "
                            f"({_reg['so_name']}).")
            except Exception:
                pass
        # نتیجه play هر استریم داده صریح لاگ و ثبت می‌شود؛
        # StreamNotFound (علت سه نسخه بی‌رویداد صفحه) دیگر ساکت
        # نمی‌ماند.
        if (obj.get("method") == "onStatus"
                and isinstance(obj.get("status"), dict)):
            _code = obj["status"].get("code") or ""
            if "Play.Stop" in _code:
                _ns_stop = obj.get("nsId")
                for _dn, _dns in (self.ns_for_name or {}).items():
                    if _dns == _ns_stop and \
                            _dn in self.data_stream_names:
                        self.data_stopped_ns.add(_ns_stop)
                for _pn, _pns in (self.ns_for_name or {}).items():
                    if _pns == _ns_stop and any(
                            _c.get("streamName") == _pn
                            for _c in self.tail_probe_streams):
                        self.tail_probe_results.setdefault(
                            _pn, "Play.Stop")
            if "Play.Start" in _code or "StreamNotFound" in _code:
                _ns = obj.get("nsId")
                _nm = None
                for _k, _v in self.ns_for_name.items():
                    if _v == _ns:
                        _nm = _k
                        break
                if any(_c.get("streamName") == _nm
                       for _c in self.tail_probe_streams):
                    _res_p = ("StreamNotFound"
                              if "StreamNotFound" in _code
                              else "Play.Start")
                    if self.tail_probe_results.get(_nm) != _res_p:
                        self.tail_probe_results[_nm] = _res_p
                        self.log_fn(
                            f"    playback: probe دم {_nm} "
                            f"({_ns}): {_res_p}")
                if _nm in self.data_stream_names:
                    _res = ("StreamNotFound"
                            if "StreamNotFound" in _code
                            else "Play.Start")
                    if self.data_stream_results.get(_nm) != _res:
                        self.data_stream_results[_nm] = _res
                        self.log_fn(
                            f"    playback: استریم داده {_nm} "
                            f"({_ns}): {_res}"
                            + (" — هشدار: سرور این استریم را پیدا "
                               "نکرد و رویدادهای آن نمی‌رسند."
                               if _res == "StreamNotFound" else ""))
        if "pdfcontent" in _low or "setpdf" in _low:
            _ns = obj.get("nsId") if isinstance(obj.get("nsId"), str) \
                else None
            _name = None
            if _ns is not None:
                for _nm, _n in self.ns_for_name.items():
                    if _n == _ns:
                        _name = _nm
                        break
            self.slide_event_streams.add(_name or _ns or "?")
            self.slide_event_count += 1
        # پارس رویدادهای اسلاید و محتوا (هرگز ضبط را
        # نمی‌کشد: شکل ناقص/عجیب فقط لاگ و رد می‌شود — پیام
        # setPdfContentSo واقعی فقط از مرورگر دیده شده و شکل دقیق
        # memento آن معلوم نیست، پس پارس تحمل‌پذیر نوشته شده است).
        if "setpdf" in _low or "pdfcontent" in _low:
            try:
                _pdf_ct = self.pdf_ct_by_ns.get(obj.get("nsId"))
                for _ev in parse_pdf_slide_events(obj):
                    self._apply_slide_event(_ev, ct_id=_pdf_ct)
            except Exception as _e:
                self.log_fn("    playback: رویداد setPdfContentSo پارس "
                            f"نشد ({type(_e).__name__}) — رد شد، ضبط "
                            "ادامه دارد.")
        if "setcontentso" in _low:
            try:
                for _ev in parse_content_so_events(obj):
                    self._apply_content_event(_ev)
            except Exception as _e:
                self.log_fn("    playback: رویداد setContentSo پارس "
                            f"نشد ({type(_e).__name__}) — رد شد، ضبط "
                            "ادامه دارد.")
        changed = False
        dur = _find_duration(obj)
        if dur is not None and self.index_duration is None:
            self.index_duration = dur
            changed = True
        for s in _find_index_streams(obj):
            if s["streamName"] not in [x["streamName"]
                                       for x in self.index_streams]:
                self.index_streams.append(s)
                changed = True
        if changed:
            self.index_received = True
            self.stage = "index_received"
        return changed

    def _apply_slide_event(self, ev, ct_id=None):
        """یک رویداد setPdfContentSo پارس‌شده را به خط زمانی
        اضافه می‌کند: {"time_ms", "page", "b_page", "uid"}. بدون زمان
        معتبر رد می‌شود (زمان، ستون اصلی خط زمانی است) و اگر صفحه
        با صفحه قبلی یکی بود، تغییر نیست و فقط شمرده می‌شود (نه
        اینکه یک ردیف تکراری به slide_changes اضافه شود)."""
        _t = ev.get("time_ms")
        _page = ev.get("page")
        if _t is None or _page is None:
            self.log_fn("    playback: رویداد اسلاید بدون زمان یا "
                        "شماره صفحه رسید — رد شد.")
            return False
        self.slide_events_parsed += 1
        _ct = ct_id if ct_id is not None else ev.get("ct_id")
        if _ct is None:
            self.page_events_unattributed += 1
        else:
            _k = str(_ct)
            self.page_events_by_ct[_k] = \
                self.page_events_by_ct.get(_k, 0) + 1
        if (self.page_event_max_time_ms is None
                or float(_t) > self.page_event_max_time_ms):
            self.page_event_max_time_ms = float(_t)
        # بازپخش دقیق همان رویداد (اتصال دوباره/سگمنت هم‌پوشان)
        # ردیف تازه نمی‌سازد.
        for _c in self.slide_changes:
            if (abs(_c.get("time_ms", -1) - float(_t)) < 0.5
                    and _c.get("page") == int(_page)
                    and _c.get("ct_id") == _ct):
                return False
        # صفحه قبلی همان سند (ctID از ثبت pdfContent) ملاک
        # تکراری‌بودن است؛ بدون ctID، آخرین تغییر کلی.
        _prev = None
        for _c in reversed(self.slide_changes):
            if _ct is None or _c.get("ct_id") == _ct:
                _prev = _c["page"]
                break
        if _prev == _page:
            return False
        self.slide_changes.append(
            {"time_ms": float(_t), "time_s": round(float(_t) / 1000.0, 3),
             "page": int(_page), "prev_page": _prev,
             "b_page": ev.get("b_page"), "uid": ev.get("uid"),
             "ct_id": _ct, "t_page": ev.get("t_page"),
             "t_pct": ev.get("t_pct"), "b_pct": ev.get("b_pct"),
             "page_basis": ("bPgNum" if ev.get("b_page") is not None
                            else "tPgNum+1"),
             # منبع رویداد برای اثبات جای اسلاید در اجرای بعدی:
             # پنجرهٔ سگمنتی که این رویداد از play داده‌اش آمد.
             "source_window": (
                 [self.segment_start_s, self.segment_end_s]
                 if self.segment_start_s is not None else None)})
        return True

    def _record_activation(self, ev, via):
        """یک فعال‌سازی محتوا ثبت می‌کند (تکراریِ دقیق با
        همان ctID/kind/name/time دوباره ثبت نمی‌شود — بازپخش بعد از
        اتصال دوباره). سند فعال در slide_document هم می‌نشیند."""
        _act = {"time_ms": ev.get("time_ms"), "ct_id": ev.get("ct_id"),
                "kind": ev.get("kind"), "name": ev.get("name"),
                "via": via}
        if any(_a.get("time_ms") == _act["time_ms"]
               and _a.get("ct_id") == _act["ct_id"]
               and _a.get("kind") == _act["kind"]
               and _a.get("name") == _act["name"]
               for _a in self.content_activations):
            return False
        self.content_activations.append(_act)
        if ev.get("kind") == "document":
            self.slide_document = {
                "name": ev.get("name"),
                "totalSlides": ev.get("total_slides"),
                "start_ms": ev.get("time_ms")}
        return True

    def _apply_content_event(self, ev):
        """یک رویداد setContentSo پارس‌شده را به سگمنت‌های
        محتوا اضافه می‌کند: share یک سگمنت تازه باز می‌کند (سند،
        اشتراک صفحه، وایت‌برد)، delete سگمنت بازِ همان ctID (یا
        همان kind+name) را می‌بندد (end_ms). سندِ
        به‌اشتراک‌گذاشته‌شده در slide_document هم می‌ماند تا در
        slides.json جدا بیاید.
        فعال‌سازی جدا ثبت می‌شود: (الف) change تکراری سگمنت
        باز (با oldValue؛ مثل OR.pdf در 553ms ضبط pd8 و screenshare
        محاسبات در 2277/5295ms) یعنی همان محتوا روی صفحه است؛
        (ب) سگمنت تازه‌ای که بعد از دسته snapshot شروع ضبط ساخته
        می‌شود (timestamp بزرگ‌تر از اولین رویداد محتوا، یا گذار
        awaitingAddContent→ready با oldValue) یعنی ارائه‌دهنده همان
        موقع آن را share کرده است. دسته snapshot (همه با timestamp
        اولین رویداد، بدون oldValue) فقط فهرست محتواهای
        ازقبل‌بارگذاری‌شده است و فعال‌سازی نیست."""
        _kind = ev.get("kind")
        _name = ev.get("name")
        _t = ev.get("time_ms")
        _ct = ev.get("ct_id")
        if _kind not in ("document", "screenshare", "whiteboard") \
                or not _name:
            return False
        if _t is not None and self._first_content_ms is None:
            self._first_content_ms = _t
        if ev.get("action") == "delete":
            _closed = False
            for _seg in reversed(self.slide_segments):
                if _seg.get("end_ms") is not None:
                    continue
                # تطبیق فقط با ctID وقتی معلوم است؛ سندهای
                # هم‌نام در scoهای مختلف (مثل دو 0201-ECO-06.pdf در
                # ضبط pv1odb76uiwp) سگمنت جدا هستند و نباید با هم
                # قاطی شوند. فقط وقتی ctID معلوم نیست، kind+name
                # ملاک است.
                if _ct is not None:
                    _match = _seg.get("ctID") == _ct
                else:
                    _match = (_seg.get("kind") == _kind
                              and _seg.get("name") == _name)
                if _match:
                    _seg["end_ms"] = _t
                    _closed = True
                    break
            return _closed
        # share: اگر همین سگمنت (ctID یا kind+name) باز است، سگمنت
        # تازه نمی‌سازد — ولی همین change تکراری (با oldValue)
        # نشانه فعال‌بودن همان محتواست و فعال‌سازی ثبت می‌شود.
        # تکرار بدون oldValue (بازپخش snapshot) فعال‌سازی نیست.
        for _seg in self.slide_segments:
            if _seg.get("end_ms") is not None:
                continue
            if _ct is not None:
                _match = _seg.get("ctID") == _ct
            else:
                _match = (_seg.get("kind") == _kind
                          and _seg.get("name") == _name)
            if _match:
                # رویداد تکراری ممکن است downloadUrl داشته
                # باشد درحالی‌که رویداد اول نداشت (Arzyaabi.pptx)؛
                # سگمنت باز همان‌جا کامل می‌شود تا thread دانلود
                # در poll بعدی پیدایش کند.
                if ev.get("download_url") and not _seg.get(
                        "download_url"):
                    _seg["download_url"] = ev["download_url"]
                if ev.get("event_keys") and not _seg.get(
                        "event_keys"):
                    _seg["event_keys"] = ev["event_keys"]
                if ev.get("document_fields") and not _seg.get(
                        "document_fields"):
                    _seg["document_fields"] = ev["document_fields"]
                if ev.get("had_old_value"):
                    return self._record_activation(ev, "repeat_change")
                return False
        _seg = {"kind": _kind, "name": _name, "start_ms": _t,
                "end_ms": None, "ctID": _ct,
                # آدرس دانلود PDF (فقط برای سند؛ برای
                # وایت‌برد/اسکرین‌شیر None) تا دانلود حین ضبط ممکن
                # شود. download_url روی سگمنت می‌ماند حتی اگر سند
                # بعداً delete شد.
                "download_url": ev.get("download_url"),
                # کلیدهای رویداد سند (فقط نام‌ها) برای
                # تشخیص سند بدون آدرس دانلود.
                "event_keys": ev.get("event_keys"),
                "document_fields": ev.get("document_fields"),
                "content_output_path": ev.get("content_output_path"),
                "playback_content_output_path": ev.get(
                    "playback_content_output_path")}
        self.slide_segments.append(_seg)
        if _kind == "document":
            self.slide_document = {
                "name": _name,
                "totalSlides": ev.get("total_slides"),
                "start_ms": _t}
        # سگمنت تازه بعد از دسته snapshot = share همان لحظه
        # (فعال‌سازی). عضو دسته snapshot (timestamp برابر اولین
        # رویداد و بدون oldValue) فعال‌سازی نیست.
        if ev.get("had_old_value") or (
                _t is not None and self._first_content_ms is not None
                and _t > self._first_content_ms):
            self._record_activation(ev, "new_share")
        return True

    def sync_index_from(self, other):
        """ایندکس یادگرفته‌شده روی اتصال control را به درایور
        اتصال مدیا می‌دهد: اتصال مدیا خودش discovery نمی‌کند (play
        indexstream روی آن فرستاده نمی‌شود) و همان استریم‌هایی را play
        می‌کند که اتصال control از ایندکس یاد گرفته است. هر بار که
        ایندکس control استریم تازه‌ای یاد گرفت، با همین تابع به مدیا
        هم می‌رسد و maybe_play_media همان موقع استریم تازه را روی مدیا
        play می‌کند (افزایشی، مثل control)."""
        if other is None or not getattr(other, "index_received", False):
            return False
        if not self.started:
            self.started = True
            self.started_at = time.time()
        if (self.index_duration is None
                and other.index_duration is not None):
            self.index_duration = other.index_duration
        changed = False
        for s in other.index_streams:
            if s["streamName"] not in [x["streamName"]
                                       for x in self.index_streams]:
                self.index_streams.append(dict(s))
                changed = True
        # مدت/محدوده واقعی استریم‌ها هم sync می‌شود تا پنجره
        # سگمنت روی اتصال سگمنت هم درست کار کند (بدون آن، درایور
        # سگمنت پایان استریم را نمی‌دانست و مثل تست C استریم
        # تمام‌شده را از 3158 ثانیه play می‌کرد و صفر فریم می‌گرفت).
        for _n, _d in (other.stream_durations or {}).items():
            if _n not in self.stream_durations:
                self.stream_durations[_n] = _d
        for _n, _r in (other.stream_ranges or {}).items():
            if _n not in self.stream_ranges:
                self.stream_ranges[_n] = tuple(_r)
        if changed:
            self.index_received = True
            self.stage = "index_received"
        return changed

    def reset_for_reconnect(self):
        """وضعیت اتصال را برای اتصال دوباره وسط ضبط صفر می‌کند،
        ولی دانش ایندکس را نگه می‌دارد: روی اتصال تازه باید discovery
        (createNetStream nsID_0 + startLoadEditInfo + preloadStreams +
        play indexstream) دوباره فرستاده شود و استریم‌ها با nsIdهای
        تازه دوباره ساخته و play شوند؛ ولی نام استریم‌ها و مدت ایندکس
        از قبل معلوم‌اند و دوباره یاد گرفته نمی‌شوند. sent/sent_records
        دست نمی‌خورند — رکورد کامل همه اتصال‌ها می‌مانند."""
        self.started = False
        self.started_at = None
        self.index_play_sent = False
        self.stream_created = set()
        self.create_sent_names = set()
        self.ns_for_name = {}
        # jump-playها روی اتصال تازه دوباره ساخته و play
        # می‌شوند: درخواست‌ها (jump_plays) می‌مانند، ولی انجام‌شده‌ها
        # و nsIdها صفر می‌شوند (nsIdها روی اتصال تازه دوباره استفاده
        # می‌شوند).
        self.jump_played = set()
        self.jump_ns_for_name = {}
        self.created_wait = {}
        self.played_names = set()
        self.media_played = []
        self.av_played = False
        # Play.Start/Play.Stop اتصال قبلی روی اتصال تازه حساب
        # نمی‌شوند (nsIdها دوباره استفاده می‌شوند).
        self.play_started = set()
        self.play_stopped = set()
        self.unpause_sent = False
        self.unpause_ns_id = None
        # چرخه pause روی اتصال تازه دوباره انجام می‌شود
        # (pending و cycled صفر می‌شوند؛ pause_cycles تجمعی می‌ماند).
        self.pause_cycle_pending = {}
        self.pause_cycled = set()
        self.media_started = False
        self.discovery_responder_ids = set()
        self.discovery_replies = []
        # استریم‌های داده روی اتصال تازه دوباره ساخته و play
        # می‌شوند (وضعیت اتصال صفر می‌شود)؛ ولی خط زمانی اسلاید
        # (slide_changes، slide_document، slide_segments،
        # slide_events_parsed) و نام‌های داده‌ای که تا حالا play
        # شده‌اند (data_played_names_cum) تجمعی‌اند و صفر نمی‌شوند —
        # وگرنه رویدادهای قبل از بستن اتصال از slides.json می‌افتادند.
        self.data_create_sent_names = set()
        self.data_created_wait = {}
        self.data_played = []
        self.data_played_names = set()
        # نگاشت nsId→ctID روی اتصال تازه دوباره از ثبت
        # __registerSo__ ساخته می‌شود (nsIdها دوباره استفاده می‌شوند).
        self.pdf_ct_by_ns = {}
        self.ns_counter = 0
        self.index_timeout_logged = False
        # پنجره سگمنت، مدت/محدوده استریم‌ها و استریم‌های ردشده
        # دانش تجمعی‌اند و روی اتصال دوباره می‌مانند (پنجره همان
        # سگمنت است و play دوباره هم از همان شروع پنجره است)؛ ولی
        # ساعت pacing (first_pacing_ms) مال اتصال قبلی است و صفر
        # می‌شود تا تشخیص رد شروع روی اتصال تازه دوباره انجام شود.
        self.first_pacing_ms = {}
        # از سرگیری از پوشش روی اتصال تازه صفر می‌شود؛
        # _drive_segments قبل از هر اتصال دوباره آن را از پوشش
        # فعلی حساب می‌کند و _open_segment_conn روی درایور اعمال
        # می‌کند.
        self.resume_starts = {}
        self.stage = "reconnecting"
        self.log_fn("    playback: وضعیت اتصال صفر شد (اتصال دوباره) — "
                    "discovery و play استریم‌ها روی اتصال تازه دوباره "
                    "انجام می‌شوند؛ ایندکس یادگرفته‌شده نگه داشته شد.")

    def all_played_stopped(self):
        """آیا همه استریم‌هایی که این درایور play کرده،
        Play.Stop گرفته‌اند؟ دست‌کم یک استریم باید play شده باشد؛
        در غیر این صورت False است (قبل از play نباید ضبط تمام شود).
        درایور مدیا جداگانه همین را دارد، ولی شرط سکوت باینری (روی
        هر دو اتصال) در حلقه ضبط بررسی می‌شود، پس همین‌جا فقط همین
        درایور (control) کافی است."""
        if not self.media_played:
            return False
        _played_ns = {m.get("nsId") for m in self.media_played}
        return bool(_played_ns) and _played_ns <= self.play_stopped

    def maybe_unpause(self, ws):
        """قدم unpause فقط بعد از play استریم AV: NSFunc pause
        با pause:false (شکل دقیق مشاهده‌شده در مرورگر) روی nsId
        استریم AVای که همین اتصال ساخته و play کرده است.
        اگر هیچ استریم AVای play نشده، هیچ pauseای فرستاده نمی‌شود:
        fallback nsID_7 در اجرای قبلی حذف شد — در اجرای واقعی قبلی، unpause
        روی nsID_7 فرستاده شد در حالی که nsID_7 روی این اتصال ساخته
        نشده بود و سرور onError «Net Stream not found» داد. فقط یک
        بار فرستاده می‌شود. pause:true هرگز فرستاده نمی‌شود: در پنجره
        Play-click هم pause:true در 12:06:57 آمد که ظاهراً pause دستی
        کاربر بعد از پخش است."""
        if (not self.enabled or not self.unpause_enabled
                or self.unpause_sent or ws is None):
            return False
        av_entries = [m for m in self.media_played if m.get("av")]
        if not av_entries:
            self.log_fn("    playback: unpause فرستاده نمی‌شود — هیچ "
                        "استریم AVای روی این اتصال play نشده است "
                        "(fallback nsID_7 در اجرای قبلی حذف شد؛ در اجرای قبلی "
                        "سرور به آن onError «Net Stream not found» داد).")
            return False
        ns_id = av_entries[0]["nsId"]
        self._send(ws, *build_ns_pause_frame(ns_id, False))
        self.unpause_sent = True
        self.unpause_ns_id = ns_id
        self.unpause_fallback = False
        self.stage = "unpaused"
        self.log_fn("    playback: unpause (NSFunc pause pause:false on "
                    f"{ns_id}) — روی استریم AV (cameraVoip) playشده.")
        return True

    def maybe_pause_cycle(self, ws):
        """چرخه pause اختیاری (فقط با --pause-cycle، پیش‌فرض
        خاموش): برای هر استریم AV که Play.Start آن رسیده و در صف
        pause_cycle_pending است، قدم‌ها را سر موعد می‌فرستد:
        قدم 0: NSFunc pause pause:false (بلافاصله)؛ قدم 1 (بعد از
        ~PAUSE_CYCLE_STEP_SECONDS): pause:true با isSeeking:false؛ قدم 2
        (بعد از ~همان فاصله): دوباره pause:false — تقلید جفت‌های
        pause:false و بعد pause:true (با 199 میلی‌ثانیه فاصله، 11 ثانیه
        بعد تکرار) که مرورگر وسط جلسه روی nsID_7 می‌فرستد. شاید همین
        کنترل جریان، تحویل مدیا را به سرعت 1x تنظیم می‌کند (در اجرای
        واقعی اجرای قبلی، ساعت pacingTick با ~32 برابر سرعت واقعی جلو رفت).
        غیربلوکه‌کننده است: اگر موعد قدمی نرسیده، صبر می‌کند و در
        صدای بعدی حلقه دوباره چک می‌شود. فقط روی استریم‌های AV انجام
        می‌شود (هر nsId حداکثر یک بار در هر اتصال)."""
        if (not self.enabled or not self.pause_cycle or ws is None
                or not self.pause_cycle_pending):
            return False
        now = time.time()
        sent_any = False
        for ns_id in sorted(
                list(self.pause_cycle_pending.keys()),
                key=lambda n: int(n.replace("nsID_", "") or 0)):
            info = self.pause_cycle_pending.get(ns_id)
            if info is None or now < info["due"]:
                continue
            step = info["step"]
            if step == 0:
                self._send(ws, *build_ns_pause_frame(ns_id, False))
                info["step"] = 1
                info["due"] = now + PAUSE_CYCLE_STEP_SECONDS
                self.log_fn("    playback: چرخه pause روی "
                            f"{ns_id} — قدم 1/3: pause:false.")
            elif step == 1:
                self._send(ws, *build_ns_pause_frame(
                    ns_id, True, is_seeking=False))
                info["step"] = 2
                info["due"] = now + PAUSE_CYCLE_STEP_SECONDS
                self.log_fn("    playback: چرخه pause روی "
                            f"{ns_id} — قدم 2/3: pause:true "
                            "(isSeeking:false).")
            else:
                self._send(ws, *build_ns_pause_frame(ns_id, False))
                del self.pause_cycle_pending[ns_id]
                self.pause_cycled.add(ns_id)
                self.pause_cycles.append(ns_id)
                self.log_fn("    playback: چرخه pause روی "
                            f"{ns_id} تمام شد — قدم 3/3: pause:false.")
            sent_any = True
        return sent_any

    def index_timed_out(self, ws=None):
        """مهلت index_wait فقط اولین بررسی است، نه پایان کار:
        اگر ایندکس در index_wait ثانیه نیامد، یک بار لاگ می‌شود، ولی
        گوش دادن به ایندکس تا پایان ضبط ادامه دارد — در مرورگر هم
        استریم AV حدود 18 ثانیه بعد از استریم‌های داده آمد. دیگر
        بعد از این مهلت unpauseای فرستاده نمی‌شود (در اجرای قبلی همین‌جا
        unpause با fallback nsID_7 فرستاده می‌شد و سرور onError
        «Net Stream not found» می‌داد)."""
        if not self.started or self.index_received:
            return False
        if time.time() - self.started_at > self.index_wait:
            if not self.index_timeout_logged:
                self.index_timeout_logged = True
                self.log_fn("    playback: ایندکس در "
                            f"{self.index_wait:g} ثانیه نیامد "
                            "(نه onMetaData، نه playEvent با لیست استریم) — "
                            "هنوز هیچ استریم مدیایی play نمی‌شود؛ گوش دادن "
                            "به ایندکس تا پایان ضبط ادامه دارد (ایندکس "
                            "ممکن است دیرتر برسد).")
            return True
        return False

    def _stream_range_s(self, stream):
        """محدوده مطلق یک استریم (start_s, end_s): شروع از
        startTime ایندکس؛ پایان از مدت onMetaData همان استریم، وگرنه
        مدت کل کلاس (index_duration)، وگرنه بی‌نهایت."""
        _name = stream.get("streamName")
        _st = 0.0
        try:
            _st = float(stream.get("startTime") or 0) / 1000.0
        except (TypeError, ValueError):
            _st = 0.0
        if _name in self.stream_ranges:
            return self.stream_ranges[_name]
        _en = self.index_duration
        if _en is None:
            _en = float("inf")
        return (_st, float(_en))

    def _in_segment_window(self, stream):
        """آیا محدوده این استریم با پنجره سگمنت این درایور
        هم‌پوشانی دارد؟ بدون پنجره همیشه True است."""
        if self.segment_start_s is None or self.segment_end_s is None:
            return True
        _st, _en = self._stream_range_s(stream)
        return _st < self.segment_end_s and _en > self.segment_start_s

    def _windowed_play_start(self, stream):
        """شروع مطلق play این استریم روی این اتصال (ثانیه):
        بدون پنجره همان startTime؛ با پنجره max(شروع استریم، شروع
        پنجره) — یعنی سگمنت 2 استریم را از مرز خودش شروع می‌کند،
        نه از ابتدای استریم. این مقدار هدف مطلق است، نه مقداری که
        در پیام play فرستاده می‌شود (رجوع به _play_offset_s).
        از سرگیری از پوشش: اگر این استریم در resume_starts
        باشد (در اتصال قبلی play شده و پوششش معلوم است)، از انتهای
        پوشش ادامه می‌دهد — نه از شروع پنجره. چرا به‌ازای هر استریم
        جدا؟ چون استریم‌های یک سگمنت از شروع‌های مختلف می‌آیند و
        اگر همه از بیشینهٔ موقعیت سگمنت ادامه می‌دادند، استریمی که
        مدیایش عقب‌تر است و محدوده‌اش زودتر تمام می‌شود، از دست
        می‌رفت (اجرای قبلی، سگمنت 6: دو استریم در ~1758 و ~1849؛
        از سرگیری از 1849 استریم اول را تا 1796.8 از دست می‌داد).
        با resume به‌ازای هر استریم، هر استریم از جایی که خودش
        رسیده ادامه می‌دهد؛ هم‌پوشانی در مرج حذف می‌شود."""
        _st = 0.0
        try:
            _st = float(stream.get("startTime") or 0) / 1000.0
        except (TypeError, ValueError):
            _st = 0.0
        _rs = getattr(self, "resume_starts", None) or {}
        _rn = stream.get("streamName")
        if _rn in _rs:
            try:
                return max(_st, float(_rs[_rn]))
            except (TypeError, ValueError):
                pass
        if self.segment_start_s is not None:
            _st = max(_st, float(self.segment_start_s))
        return _st

    def _play_offset_s(self, absolute_target_s, stream):
        """offset فرستاده‌شده در پیام NSFunc play (ثانیه):
        start در پیام play نسبت به ابتدای استریم است، نه زمان مطلق
        کلاس — اثبات زنده (ضبط pv1odb76uiwp): cameraVoip_0_7
        (شروع 2269.977) به‌تنهایی با start=2269.977 مطلق در 90
        ثانیه صفر فریم باینری گرفت (Play.Stop فوری)، ولی با
        start=668.424 نسبی — یعنی هدف مطلق 2938.401 — در 90 ثانیه
        1028 فریم باینری داد و اولین pacingTick در 2938481
        میلی‌ثانیه بود (شروع استریم + offset). پس مقدار فرستاده‌شده
        = max(0, هدف مطلق - شروع استریم). در media_played، «start»
        همان هدف مطلق می‌ماند (پوشش/مرج/تشخیص رد شروع همه با زمان
        مطلق کار می‌کنند) و مقدار فرستاده‌شده در «sent_start» ثبت
        می‌شود. اجرای قبلی مقدار startTime/1000 را مطلق می‌فرستاد —
        برای استریم اول (شروع ~0.15) درست بود، ولی برای استریم‌های
        بعدی (شروع 1931+ ثانیه) از طول استریم بیشتر می‌شد و سرور
        فوراً Play.Stop می‌داد؛ به همین دلیل در اجرای واقعی قبلی فقط
        cameraVoip_0_3 مدیا داد و سگمنت 2 صفر فریم گرفت."""
        _ss = 0.0
        try:
            _ss = float(stream.get("startTime") or 0) / 1000.0
        except (TypeError, ValueError):
            _ss = 0.0
        try:
            _t = float(absolute_target_s)
        except (TypeError, ValueError):
            _t = _ss
        return max(0.0, _t - _ss)

    def request_jump_play(self, stream_name, start_s):
        """درخواست play دوم یک استریم از یک شروع تازه (jump):
        وقتی پنجره یک سگمنت مرده به اتصال control واگذار می‌شود،
        control همان استریم را یک بار دیگر هم از شروع همان پنجره
        play می‌کند (nsId تازه) تا آن بازه مستقیم پوشش داده شود —
        به‌جای اینکه play اول از ابتدای استریم، ترتیبی و با سرعت
        1x تا آن بازه برسد (همان چیزی که در اجرای واقعی قبلی باعث
        قفل‌شدن پیشرفت روی 29.9 دقیقه شد). اگر همان (نام، شروع)
        قبلاً درخواست یا انجام شده باشد، دوباره ثبت نمی‌شود."""
        try:
            _start = float(start_s)
        except (TypeError, ValueError):
            return False
        if not stream_name:
            return False
        if (stream_name, _start) in self.jump_played:
            return False
        if self.jump_plays.get(stream_name) == _start:
            return False
        self.jump_plays[stream_name] = _start
        self.log_fn(f"    playback: jump-play درخواست شد: {stream_name} "
                    f"از {_start:g} ثانیه (پوشش پنجره سگمنت مرده).")
        return True

    def check_start_rejection(self):
        """استریم‌هایی که سرور شروع دلخواهی‌شان را نادیده
        گرفت: به‌ازای هر play استریم AV که شروعش جلوتر از شروع
        استریم است (یعنی سگمنت 1 به بعد)، اولین pacingTick باید
        نزدیک شروع درخواستی باشد؛ اگر ساعت مدیا دست‌کم
        START_REJECT_TOLERANCE_SECONDS عقب‌تر بود، سرور از ابتدای
        استریم پخش کرده است. استریم‌های تازه‌ردشده را برمی‌گرداند و
        در start_rejected_streams می‌گذارد (آن استریم روی این اتصال
        دیگر play نمی‌شود؛ اتصال control آن را از ابتدایش پوشش
        می‌دهد)."""
        _new = []
        if self.segment_start_s is None:
            return _new
        for m in (self.media_played or []):
            _name = m.get("streamName")
            if not _name or not m.get("av") or m.get("tail_probe"):
                continue
            if _name in self.start_rejected_streams:
                continue
            try:
                _play_start = float(m.get("start") or 0.0)
            except (TypeError, ValueError):
                continue
            _stream_start = 0.0
            for _s in self.index_streams:
                if _s.get("streamName") == _name:
                    try:
                        _stream_start = float(
                            _s.get("startTime") or 0) / 1000.0
                    except (TypeError, ValueError):
                        _stream_start = 0.0
                    break
            if _play_start <= _stream_start + 1.0:
                continue
            _first = self.first_pacing_ms.get(m.get("nsId"))
            if _first is None:
                continue
            if _first < _play_start * 1000.0 - (
                    START_REJECT_TOLERANCE_SECONDS * 1000.0):
                self.start_rejected_streams.add(_name)
                _new.append(_name)
                # فریم‌های این استریم که تا اینجا رسیدند، با start
                # اشتباه در frames.bin می‌مانند — play آن از
                # media_played حذف می‌شود تا مرج آن فریم‌ها را
                # (بدون نگاشت play) رد کند؛ اتصال control همان
                # استریم را از ابتدایش پوشش می‌دهد. played_names
                # دست نمی‌خورد تا درایور دوباره آن را نسازد.
                # فقط ورودی همان nsId ردشده حذف می‌شود، نه
                # همه playهای آن نام: روی اتصال control یک استریم
                # می‌تواند دو play داشته باشد (play اول + jump-play) و
                # رد شدن jump-play نباید play اول را پاک کند.
                _rej_ns = m.get("nsId")
                self.media_played = [
                    _m for _m in self.media_played
                    if _m.get("nsId") != _rej_ns]
                self.log_fn("    playback: سرور شروع دلخواه استریم "
                            f"{_name} را نادیده گرفت (play از "
                            f"{_play_start:g} ثانیه خواسته شد ولی اولین "
                            f"pacingTick در {_first / 1000.0:g} ثانیه "
                            "است) — این استریم روی این اتصال دیگر play "
                            "نمی‌شود و فقط اتصال control آن را پوشش "
                            "می‌دهد.")
        return _new

    def maybe_play_media(self, ws):
        """استریم‌های یادگرفته‌شده از ایندکس را با الگوی واقعی
        Play-click مرورگر play می‌کند (افزایشی: هر استریمی که تازه یاد
        گرفته شد، همان موقع play می‌شود — چون در مرورگر هم استریم AV
        حدود 18 ثانیه بعد از استریم‌های داده آمد؛ دلیل آن فاصله
        نامعلوم است و تقلید نمی‌شود، ولی play افزایشی همان ترتیب
        طبیعی را می‌دهد اگر سرور اطلاعات AV را دیرتر بفرستد).
        ترتیب در هر دسته: استریم‌های داده اول، استریم AV آخر.
        - استریم داده (f1stage2، f1chat0، f1content1، transcriptstream):
          createNetStream با mediaAvailable:false (بدون streamName)،
          بعد play با start بر حسب ثانیه، length:-1، reset:3،
          mediaAvailable:false.
        - استریم AV (cameraVoip/screenshare): createNetStream با
          mediaAvailable:true و streamName "*/<bare>" (پیش‌فرض
          wildcard در اجرای قبلی؛ با --av-create-name plain فیلد streamName
          حذف می‌شود)، بعد receiveAudio(true) و receiveVideo
          (true)، بعد play با start بر حسب ثانیه (برای cameraVoip_1_3
          دیده‌شده 0.231 در ضبط phodejzzmc7t)، length:-1، reset:1
          (پیش‌فرض اجرای قبلی؛ با --av-play-reset 3 رفتار قبلی برمی‌گردد) و
          mediaAvailable:true، بعد دوباره receiveAudio(true) و
          receiveVideo(true).
        نام استریم‌ها فقط از ایندکس می‌آیند؛ اگر ایندکس نیامد، چیزی
        play نمی‌شود و نامی اختراع نمی‌شود. با play_all همه استریم‌های
        ایندکس (نه فقط مدیا) — پیش‌فرض در همه استریم‌های ایندکس،
        چون مرورگر هم همه را play می‌کند؛ play_all دیگر فقط برای
        سازگاری نگه داشته شده است.
        دو فاز، با انتظار StreamCreated (درس اجرای واقعی
        اجرای قبلی): فاز A فقط createNetStream می‌فرستد؛ فاز B برای هر استریمی
        که onStatus Success/StreamCreated همان nsId رسیده باشد،
        receiveAudio/receiveVideo/play را می‌فرستد. تا اجرای قبلی هر 4 پیام در
        یک burst فرستاده می‌شدند و سرور ده بار «Failed to parse input
        message» داد و فقط 2 استریم از 7 تا Play.Start گرفتند. اگر
        StreamCreated بعد از ~5 ثانیه نیامد، یک بار هشدار لاگ می‌شود و
        play همان استریم نگه داشته می‌شود (منتظر می‌مانیم؛ play
        زودهنگام همان چیزی است که خطا می‌داد).
        واحد start: startTime ایندکس بر حسب میلی‌ثانیه
        است، ولی start در play بر حسب ثانیه است (اثبات از pacingTick
        اجرای اولین tick روی nsID_1 در 158821 بود، یعنی
        start=158.0 به‌عنوان 158 ثانیه خوانده شد؛ در مرورگر start
        برابر 0.128 بود). پس startTime تقسیم بر 1000 می‌شود.
        تصحیح مهم: start فرستاده‌شده در پیام play،
        offset داخل استریم است، نه زمان مطلق کلاس (اثبات زنده در
        استریمی با شروع 2269.977 با start مطلق صفر فریم گرفت،
        با offset نسبی 668.424 مدیا داد). پس مقدار فرستاده‌شده =
        هدف مطلق منهای شروع استریم (_play_offset_s)؛ در
        media_played، «start» همان هدف مطلق می‌ماند تا پوشش و مرج
        درست بمانند.
        receiveVideo (فرضیه): در پنجره Play-click مرورگر
        دیده نشد، ولی مرورگر ویدیو را پخش می‌کرد؛ پس subscribe ویدیو
        جایی لازم است. با --no-receive-video خاموش می‌شود.
        استریم‌های داده (f1stage2، f1chat0، f1content1،
        transcriptstream) فقط روی اتصال control، بعد از discovery و
        قبل از استریم‌های AV play می‌شوند — با همان قانون دوفازی
        اجرای قبلی (create اول، play فقط بعد از StreamCreated همان nsId) و
        با شکل دقیق مرورگر (create با mediaAvailable:false و بدون
        streamName؛ play با start:0 و length:-1 و reset:3 و
        mediaAvailable:false). این نام‌ها ثابت‌های مشاهده‌شده در
        مرورگرند، نه مختص یک ضبط، و هرگز از ایندکس گرفته
        نمی‌شوند. با --no-data-streams خاموش می‌شوند؛ روی اتصال
        مدیا هرگز play نمی‌شوند (درایور مدیا با data_streams=False
        ساخته می‌شود)."""
        if not self.enabled or not self.started or not self.index_received:
            return False
        sent_any = False
        now = time.time()
        # فاز A-داده: ساخت چهار استریم داده (فقط اتصال control،
        # بعد از discovery، قبل از استریم‌های AV): createNetStream با
        # mediaAvailable:false و بدون streamName (دقیقاً شکل مرورگر).
        # play تا رسیدن StreamCreated نگه داشته می‌شود (قانون دوفازی
        # اجرای قبلی) و بین createها 0.05 ثانیه مکث است، نه burst — در اجرای قبلی،
        # burst چهارپیامی ده خطای «Failed to parse input message» داد.
        if self.data_streams_enabled:
            for _dname in list(self.data_stream_names):
                if (_dname in self.data_create_sent_names
                        or _dname in self.data_played_names):
                    continue
                self.ns_counter += 1
                _dns_id = f"nsID_{self.ns_counter}"
                self._send(ws, *build_create_netstream_frame(
                    _dns_id, media_available=False))
                self.data_create_sent_names.add(_dname)
                self.ns_for_name[_dname] = _dns_id
                self.data_created_wait[_dns_id] = {
                    "name": _dname, "since": now, "warned": False}
                self.media_started = True
                sent_any = True
                time.sleep(0.05)
        # فاز A — ساخت استریم‌های تازه: فقط createNetStream؛
        # receiveAudio/play تا رسیدن StreamCreated نگه داشته می‌شوند.
        # با پنجره سگمنت: استریمی که محدوده‌اش با پنجره
        # هم‌پوشانی ندارد اصلاً ساخته نمی‌شود (مثل استریم تمام‌شده
        # در ~2994.9 ثانیه برای سگمنت شروع‌شونده در 3158 ثانیه در
        # تست C) و استریمی که سرور شروعش را رد کرده هم ساخته
        # نمی‌شود؛ هیچ‌کدام در played_names علامت نمی‌خورند تا اگر
        # پنجره اتصال control گسترش یافت، همان موقع ساخته شوند.
        _probe_as_streams = [
            {"streamName": _c["streamName"],
             "streamType": _c.get("streamType") or "cameraVoip",
             "startTime": float(_c.get("start_s") or 0.0) * 1000.0,
             "tail_probe": True}
            for _c in self.tail_probe_streams]
        pending_new = [s for s in list(self.index_streams)
                       + _probe_as_streams
                       if s["streamName"] not in self.played_names
                       and s["streamName"] not in self.create_sent_names
                       and s["streamName"]
                       not in self.start_rejected_streams
                       and self._in_segment_window(s)]
        for s in list(self.index_streams) + _probe_as_streams:
            if (s["streamName"] not in self.played_names
                    and s["streamName"] not in self.create_sent_names
                    and s["streamName"]
                    not in self.start_rejected_streams
                    and not self._in_segment_window(s)):
                self.segment_skipped_names.add(s["streamName"])
        # استریم‌های داده اول، AV آخر (ترتیب مرورگر)؛ ترتیب داخل هر
        # دسته همان ترتیب ایندکس است (sort پایدار).
        pending_new.sort(key=lambda s: 1 if _is_av_stream(s) else 0)
        for s in pending_new:
            av = _is_av_stream(s)
            self.ns_counter += 1
            ns_id = f"nsID_{self.ns_counter}"
            # createNetStream استریم AV در مرورگر streamName
            # "*/<bare>" دارد (پیش‌فرض wildcard)؛ استریم داده
            # streamName ندارد. نام بعد از "*/" همیشه نام bare است
            # (یک «/» اول حذف می‌شود) — مستقل از --play-name-slash:
            # مرورگر در createNetStream هم همیشه "*/cameraVoip_1_3"
            # می‌فرستد و پرچم keep فقط نام play را به حالت قدیمی
            # برمی‌گرداند (برای اینکه دو آزمایش از هم جدا بمانند).
            _create_name = None
            if av and self.av_create_name == "wildcard":
                _create_name = "*/" + _played_stream_name(
                    s["streamName"], "strip")
            self._send(ws, *build_create_netstream_frame(
                ns_id, media_available=av, stream_name=_create_name))
            self.create_sent_names.add(s["streamName"])
            self.ns_for_name[s["streamName"]] = ns_id
            self.created_wait[ns_id] = {"stream": s, "av": bool(av),
                                        "since": now, "warned": False}
            self.media_started = True
            sent_any = True
            time.sleep(0.05)
        # فاز A-jump: play دوم استریم‌هایی که jump-playشان
        # درخواست شده (پنجره سگمنت مرده روی اتصال control): nsId
        # تازه، create جدا؛ play آن در فاز B با شروع درخواستی خودش
        # انجام می‌شود (نه با _windowed_play_start). استریمی که
        # سرور شروعش را رد کرده، jump-play نمی‌شود.
        for _jname, _jstart in sorted(self.jump_plays.items()):
            if (_jname, _jstart) in self.jump_played:
                continue
            # create یک jump فقط یک بار فرستاده می‌شود: اگر
            # nsId آن هنوز در created_wait است (create فرستاده شده و
            # منتظر StreamCreated)، دوباره ساخته نمی‌شود. بدون این
            # نگهبان، هر فراخوانی maybe_play_media تا رسیدن
            # StreamCreated یک nsId تازه برای همان jump می‌ساخت و همان
            # jump چند بار play می‌شد (در mock چهار دوره‌ای: دو بار،
            # nsID_6 و nsID_7).
            _existing_jns = self.jump_ns_for_name.get((_jname, _jstart))
            if (_existing_jns is not None
                    and _existing_jns in self.created_wait):
                continue
            if _jname in self.start_rejected_streams:
                continue
            _js = next((x for x in self.index_streams
                        if x.get("streamName") == _jname), None)
            if _js is None or not _is_av_stream(_js):
                continue
            _jav = True
            self.ns_counter += 1
            _jns_id = f"nsID_{self.ns_counter}"
            _jcreate_name = None
            if self.av_create_name == "wildcard":
                _jcreate_name = "*/" + _played_stream_name(
                    _js["streamName"], "strip")
            self._send(ws, *build_create_netstream_frame(
                _jns_id, media_available=True,
                stream_name=_jcreate_name))
            self.jump_ns_for_name[(_jname, _jstart)] = _jns_id
            self.created_wait[_jns_id] = {
                "stream": _js, "av": True, "since": now,
                "warned": False, "play_start": float(_jstart),
                "jump": True}
            self.media_started = True
            sent_any = True
            time.sleep(0.05)
        # فاز B-داده: play استریم‌های داده‌ای که StreamCreated
        # آن‌ها رسیده است — با شکل دقیق مرورگر: play با start:0 و
        # length:-1 و reset:3 و mediaAvailable:false.
        if self.data_streams_enabled:
            _data_played_now = []
            for _dns_id in sorted(
                    list(self.data_created_wait.keys()),
                    key=lambda n: int(n.replace("nsID_", "") or 0)):
                _dinfo = self.data_created_wait.get(_dns_id)
                if _dinfo is None or _dns_id not in self.stream_created:
                    continue
                _dname = _dinfo["name"]
                _dplayed = _played_stream_name(
                    _dname, self.play_name_slash)
                _dstart = (float(self.data_start_s)
                           if self.data_start_s else 0)
                _dlen = -1
                if self.data_start_s and self.segment_end_s:
                    _dlen = max(1.0, float(self.segment_end_s)
                                - float(self.data_start_s))
                self._send(ws, *build_ns_play_frame(
                    _dns_id, _dname, _dstart, _dlen, 3,
                    play_name_slash=self.play_name_slash,
                    media_available=False))
                self.data_played.append(
                    {"nsId": _dns_id, "streamName": _dname,
                     "played_streamName": _dplayed,
                     "start": _dstart, "length": _dlen})
                self.data_played_names.add(_dname)
                self.data_played_names_cum.add(_dname)
                if self.data_played_at is None:
                    self.data_played_at = time.time()
                del self.data_created_wait[_dns_id]
                _data_played_now.append((_dname, _dns_id))
                sent_any = True
                time.sleep(0.05)
            if _data_played_now:
                self.stage = "data_playing"
                self.log_fn("    playback: استریم‌های داده play شدند: "
                            + ", ".join(f"{_n} ({_i})"
                                        for _n, _i in _data_played_now))
        # فاز B — play استریم‌هایی که StreamCreatedشان رسیده است.
        played_now = []
        for ns_id in sorted(
                list(self.created_wait.keys()),
                key=lambda n: int(n.replace("nsID_", "") or 0)):
            info = self.created_wait.get(ns_id)
            if info is None or ns_id not in self.stream_created:
                continue
            s = info["stream"]
            av = info["av"]
            # شروع play با پنجره سگمنت: max(شروع استریم، شروع
            # پنجره). بدون پنجره همان startTime/1000 است (رفتار قبلی).
            # jump-play از شروع درخواستی خودش play می‌شود،
            # نه از پنجره (پنجره control از ابتدای استریم است).
            # هر دو مقدار بالا هدف مطلق‌اند؛ مقدار فرستاده‌شده در
            # پیام play offset نسبی است (اجرای قبلی _play_offset_s).
            if info.get("jump") and info.get("play_start") is not None:
                start = float(info["play_start"])
            else:
                start = self._windowed_play_start(s)
            sent_start = self._play_offset_s(start, s)
            if av:
                self._send(ws, *build_ns_receive_frame(ns_id, "receiveAudio"))
                if self.receive_video:
                    self._send(ws, *build_ns_receive_frame(ns_id, "receiveVideo"))
            # نام فرستاده‌شده در play (به‌طور پیش‌فرض بدون «/»
            # اول)؛ نام خام ایندکس در streamName می‌ماند تا در گزارش
            # قابل ردیابی باشد (رجوع به _played_stream_name).
            # play دقیق مرورگر به‌ازای نوع استریم: AV با
            # reset:1 (پیش‌فرض av_play_reset) و mediaAvailable:true؛
            # داده با reset:3 و mediaAvailable:false.
            _played = _played_stream_name(
                s["streamName"], self.play_name_slash)
            _reset = self.av_play_reset if av else 3
            _ma = True if av else False
            self._send(ws, *build_ns_play_frame(
                ns_id, s["streamName"], sent_start, -1, _reset,
                play_name_slash=self.play_name_slash,
                media_available=_ma))
            if av:
                self._send(ws, *build_ns_receive_frame(ns_id, "receiveAudio"))
                if self.receive_video:
                    self._send(ws, *build_ns_receive_frame(ns_id, "receiveVideo"))
            if s.get("tail_probe") and \
                    self.tail_probe_played_at is None:
                self.tail_probe_played_at = time.time()
            self.media_played.append(
                {"nsId": ns_id, "streamName": s["streamName"],
                 "tail_probe": bool(s.get("tail_probe")),
                 "played_streamName": _played,
                 "streamType": s.get("streamType", ""), "av": bool(av),
                 "start": start, "sent_start": sent_start,
                 "played_reset": _reset,
                 "played_mediaAvailable": _ma})
            # jump-play انجام‌شده علامت می‌خورد تا دوباره
            # ساخته نشود (نام استریم در played_names هم می‌ماند —
            # play اول همان نام سر جایش است).
            if info.get("jump"):
                self.jump_played.add((s["streamName"], float(start)))
            self.played_names.add(s["streamName"])
            del self.created_wait[ns_id]
            played_now.append(s["streamName"])
            if av:
                self.av_played = True
            sent_any = True
            time.sleep(0.05)
        if played_now:
            self.stage = "media_playing"
            self.log_fn(f"    playback: {len(played_now)} استریم play شد: "
                        + ", ".join(f"{m['streamName']} ({m['nsId']})"
                                    for m in self.media_played
                                    if m["streamName"] in played_now))
        elif self.created_wait or self.data_created_wait:
            self.stage = "awaiting_stream_created"
        # فاز C — هشدار تایم‌اوت StreamCreated (یک بار برای هر nsId):
        # play نگه داشته می‌شود و منتظر می‌مانیم.
        for ns_id, info in self.created_wait.items():
            if (not info["warned"]
                    and now - info["since"] > self.created_wait_timeout):
                info["warned"] = True
                self.log_fn(f"    playback: StreamCreated برای {ns_id} "
                            f"({info['stream'].get('streamName')}) بعد از "
                            f"{self.created_wait_timeout:g} ثانیه نیامد — "
                            "receiveAudio/play نگه داشته شده‌اند و هنوز "
                            "منتظریم (در اجرای قبلی، فرستادن play قبل از "
                            "StreamCreated ده خطای «Failed to parse input "
                            "message» داد).")
        # هشدار تایم‌اوت StreamCreated برای استریم‌های داده هم
        # (همان قانون: play نگه داشته می‌شود و منتظر می‌مانیم).
        for _dns_id, _dinfo in self.data_created_wait.items():
            if (not _dinfo["warned"]
                    and now - _dinfo["since"] > self.created_wait_timeout):
                _dinfo["warned"] = True
                self.log_fn(f"    playback: StreamCreated برای "
                            f"{_dns_id} (استریم داده "
                            f"{_dinfo['name']}) بعد از "
                            f"{self.created_wait_timeout:g} ثانیه نیامد — "
                            "play نگه داشته شده است و هنوز منتظریم.")
        # قدم unpause فقط بعد از play استریم AV (روی nsId آن).
        if self.av_played:
            self.maybe_unpause(ws)
        return sent_any

    def summary(self):
        return {"enabled": self.enabled,
                "hypothesis": "play sequence is the REAL browser "
                              "Play-click sequence (createNetStream + play "
                              "with streamName/start/length/reset, "
                              "receiveAudio around AV play) — observed, not "
                              "invented. Index fetch is createNetStream "
                              "nsID_0 + startLoadEditInfo + preloadStreams "
                              "+ NSFunc play indexstream (PROTOCOL.md §4) "
                              "— the two calls alone returned EMPTY in the "
                              "earlier real run (responderId=1 params "
                              "{arg_0:{}}; responderId=2 params null). "
                              "Index is listened for for the WHOLE capture, "
                              "not just the first 10 s. Unpause is sent "
                              "ONLY on an AV stream this connection played "
                              "— no nsID_7 fallback (it caused 'Net Stream "
                              "not found' in the earlier real run). "
                              "receiveAudio/play are sent ONLY after "
                              "onStatus Success/StreamCreated for that nsId "
                              "(the earlier real run sent 4 messages in one "
                              "burst and got 10x 'Failed to parse input "
                              "message', only 2 of 7 streams reached "
                              "Play.Start); play start is in SECONDS "
                              "(startTime/1000 — the earlier real run sent "
                              "startTime verbatim in ms and the server read "
                              "start=158.0 as 158 s, first pacingTick "
                              "158821); receiveVideo(true) is sent around "
                              "AV play (HYPOTHESIS — not seen in the "
                              "browser window, but the browser played "
                              "video). a second parallel WS "
                              "connection (media connection) with a fresh "
                              "ticket replays the same streams — the real "
                              "earlier run got Play.Start+Data.Start on all 7 "
                              "streams and still 0 binary, while @getStats "
                              "counters jumped ~3.9 MB / ~15,000 msgs "
                              "between responderId 3 and 4, suggesting "
                              "media flows on another connection "
                              "(alternative: server-side aggregate "
                              "counters). the media connection opens "
                              "EARLY (right after control gateway accepted) "
                              "and tries same-ticket first, then fresh "
                              "ticket, then fresh ticket with "
                              "reconnection:true, waiting up to 10 s for "
                              "its own gateway accepted before playing "
                              "(the earlier real run 2 media connection got "
                              "Connect.Success but never gateway accepted, "
                              "yet 7 createNetStream were sent blindly); "
                              "mid-capture closes reconnect (up to 3, fresh "
                              "ticket); close frames carry forensics and a "
                              "suspect_parser_misalignment flag (the real "
                              "earlier run 1 closed with code 29285 and a JSON "
                              "fragment as reason). play streamName is "
                              "sent WITHOUT its leading '/' by default (the "
                              "earlier real run played '/cameraVoip_0_3' and got "
                              "Play.Start but 0 binary on BOTH connections "
                              "even with same-ticket media gateway accepted, "
                              "while the browser plays bare names like "
                              "'cameraVoip_1_3'); --play-name-slash keep "
                              "restores the old behaviour. A frame-level "
                              "receive log (<stem>.frames.log + "
                              "capture.frame_opcodes) now proves whether any "
                              "binary frame reaches the socket. --pause-cycle "
                              "(off by default) mirrors the browser's "
                              "pause:false->pause:true pairs after AV "
                              "Play.Start. AV play is sent with "
                              "reset:1 and mediaAvailable:true and AV "
                              "createNetStream with streamName '*/<bare>' "
                              "(data streams keep reset:3 and "
                              "mediaAvailable:false, no streamName) — the "
                              "exact complete browser messages from the "
                              "real phodejzzmc7t run (the earlier build sent AV play "
                              "with reset:3 and no mediaAvailable, and AV "
                              "createNetStream without streamName, yet got "
                              "Play.Start on all 18 streams and still 0 "
                              "binary, with frame_opcodes proving the "
                              "server sent zero binary to the socket). "
                              "--av-play-reset 3 / --av-create-name plain "
                              "restore the earlier shapes for diagnosis. "
                              "PROVEN on real SBU (recording "
                              "phodejzzmc7t, 120 s): binary_frames > 0 on "
                              "BOTH connections (control 1667, media "
                              "1734) and MP4s built and ffprobe-verified "
                              "(AAC mono 22050 Hz, 75.48 s / 81.41 s); all "
                              "binary frames were type 3 (audio), 0 video, "
                              "and only the first 2 of 18 streams produced "
                              "binary in 120 s, with media time advancing "
                              "~1x real time — so a full class takes "
                              "roughly the class length to capture. "
                              "--full captures until the class ends "
                              "(all played streams Play.Stop + 120 s "
                              "without binary, or index_duration + 180 s "
                              "cap; fixed --capture-seconds fallback if "
                              "the index never arrives). the four "
                              "browser-observed data streams (f1stage2 / "
                              "f1chat0 / f1content1 / transcriptstream) "
                              "are played on the CONTROL connection only, "
                              "after discovery and before AV, with the "
                              "browser-exact shapes (createNetStream "
                              "mediaAvailable:false, no streamName; play "
                              "start:0 / length:-1 / reset:3 / "
                              "mediaAvailable:false) and the same "
                              "two-phase StreamCreated wait as AV streams; "
                              "setPdfContentSo events are parsed into "
                              "slide_changes (time_ms / page / prev_page) "
                              "and setContentSo into document / segments, "
                              "written to <stem>.slides.json at the end of "
                              "a capture (UNPROVEN on the real server).",
                "play_started": sorted(
                    self.play_started,
                    key=lambda n: int(n.replace("nsID_", "") or 0)),
                "play_stopped": sorted(
                    self.play_stopped,
                    key=lambda n: int(n.replace("nsID_", "") or 0)),
                "all_played_stopped": self.all_played_stopped(),
                "slide_event_streams": sorted(self.slide_event_streams),
                "slide_event_count": self.slide_event_count,
                "data_streams_enabled": self.data_streams_enabled,
                "data_streams_played": sorted(self.data_played_names_cum),
                "data_played": self.data_played,
                "data_stream_names": list(self.data_stream_names),
                "data_stream_results": dict(
                    self.data_stream_results),
                "tail_probe": {
                    "names": [_c.get("streamName")
                              for _c in self.tail_probe_streams],
                    "results": dict(self.tail_probe_results)},
                "pdf_so_registrations": list(
                    self.pdf_so_registrations),
                "slides": {
                    "document": self.slide_document,
                    "segments": self.slide_segments,
                    "activations": self.content_activations,
                    "slide_changes": self.slide_changes,
                    "slide_events_seen": self.slide_events_parsed},
                "stage": self.stage,
                "index_received": self.index_received,
                "index_duration_seconds": self.index_duration,
                "index_streams": self.index_streams,
                "index_play_enabled": self.index_play,
                "index_play_sent": self.index_play_sent,
                "discovery_responder_ids": sorted(
                    self.discovery_responder_ids),
                "discovery_replies": self.discovery_replies,
                "receive_video": self.receive_video,
                "play_name_slash": self.play_name_slash,
                "av_play_reset": self.av_play_reset,
                "av_create_name": self.av_create_name,
                "pause_cycle": self.pause_cycle,
                "pause_cycles": sorted(
                    self.pause_cycles,
                    key=lambda n: int(n.replace("nsID_", "") or 0)),
                "stream_created": sorted(self.stream_created),
                "awaiting_stream_created": sorted(self.created_wait.keys()),
                "stream_created_wait_seconds": self.created_wait_timeout,
                "media_played": self.media_played,
                # پنجره سگمنت این درایور + مدت/محدوده واقعی
                # استریم‌ها (از onMetaData) + استریم‌هایی که سرور
                # شروع دلخواه‌شان را رد کرد + استریم‌هایی که به‌خاطر
                # پنجره play نشدند.
                "segment_window": (
                    {"start_s": self.segment_start_s,
                     "end_s": self.segment_end_s}
                    if self.segment_start_s is not None
                    and self.segment_end_s is not None else None),
                "stream_durations": dict(self.stream_durations),
                "stream_ranges": {
                    _n: [round(_r[0], 3), round(_r[1], 3)]
                    for _n, _r in self.stream_ranges.items()},
                "start_rejected_streams": sorted(
                    self.start_rejected_streams),
                "segment_skipped_streams": sorted(
                    self.segment_skipped_names),
                "unpause_enabled": self.unpause_enabled,
                "unpause_sent": self.unpause_sent,
                "unpause_ns_id": self.unpause_ns_id,
                "unpause_fallback_nsID_7": False,
                "unpause": ("unpause (NSFunc pause pause:false on "
                            f"{self.unpause_ns_id})"
                            if self.unpause_sent else None),
                "frames_sent": self.sent,
                "sent_messages": len(self.sent_records),
                "sent_log_file": (os.path.basename(self.sent_log_path)
                                  if self.sent_log_path else None)}


def resolve_handshake_sources(cli_ticket, cli_rtmp_url, cli_rtmp_id,
                              body, final_url, rec_id, host, session,
                              sco_id_value="", discovery=None,
                              url_style="new"):
    """منبع ticket و rtmp-url/id را با اولویت حل می‌کند:
    (الف) خط فرمان، (ب) کشف خودکار اجرای قبلی (auto_discover)، (ج) استخراج
    از صفحه، (د) استخراج rtmp-id از sco-id (فقط اگر plausible باشد —
    معمولاً نیست).
    آدرس RTMP با شکل درست `/?` ساخته می‌شود (PROTOCOL.md §2)؛
    account_id از همان جفت appInstance می‌آید؛ آدرسی که از صفحه/JS
    استخراج شده و به شکل قدیمی `/rtmp/` بود، به شکل `/?` تبدیل
    می‌شود (normalize) و این در گزارش ثبت است؛ آدرس دستی --rtmp-url
    دست‌نخورده می‌ماند.
    برمی‌گرداند dict با مقدارها (فقط برای استفاده داخلی — هرگز
    مستقیم در گزارش/لاگ نروند) + منبع هر کدام (فقط نام منبع) +
    missing (لیست نام‌های گمشده) + derivation_note."""
    page_ticket = _extract_ticket(body, final_url)
    page_rtmp_url = _extract_rtmp_url(body)
    page_rtmp_id = _extract_rtmp_id(body)
    derived_id, derivation_note = _derive_rtmp_id(sco_id_value, rec_id)
    disc = discovery or {}
    # account_id از جفت appInstance کشف خودکار (گروه اول appInstance)؛
    # اگر کشف نشد، پیش‌فرض مشاهده‌شده 7 استفاده می‌شود (در گزارش ثبت است).
    account_id = disc.get("account_id") or None
    account_id_defaulted = False
    if cli_ticket:
        ticket, ticket_source = cli_ticket, "cli --ticket"
    elif disc.get("ticket"):
        ticket, ticket_source = disc["ticket"], \
            f"auto-discover ({disc.get('ticket_source')})"
    elif page_ticket:
        ticket, ticket_source = page_ticket, "page"
    else:
        ticket, ticket_source = None, None
    if cli_rtmp_id:
        rtmp_id, rtmp_id_source = cli_rtmp_id, "cli --rtmp-id"
    elif disc.get("rtmp_id"):
        rtmp_id, rtmp_id_source = disc["rtmp_id"], \
            f"auto-discover ({disc.get('rtmp_id_source')})"
    elif page_rtmp_id:
        rtmp_id, rtmp_id_source = page_rtmp_id, "page"
    elif derived_id:
        rtmp_id, rtmp_id_source = derived_id, "derived-from-sco-id (UNPROVEN)"
    else:
        rtmp_id, rtmp_id_source = None, None
    rtmp_url_normalized = False
    if cli_rtmp_url:
        # آدرس دستی دست‌نخورده می‌ماند (انتخاب صریح کاربر).
        rtmp_url, rtmp_url_source = cli_rtmp_url, "cli --rtmp-url"
        rtmp_url_style = "cli-verbatim"
    elif disc.get("rtmp_url"):
        rtmp_url, rtmp_url_source = disc["rtmp_url"], \
            f"auto-discover ({disc.get('rtmp_url_source')})"
        rtmp_url_style = url_style
    elif page_rtmp_url:
        rtmp_url, rtmp_url_normalized = normalize_rtmp_url(page_rtmp_url)
        rtmp_url_source = "page (normalized to ?-form)" \
            if rtmp_url_normalized else "page"
        rtmp_url_style = url_style
    elif rtmp_id:
        if account_id is None:
            account_id, account_id_defaulted = "7", True
        rtmp_url = build_rtmp_url(host, rtmp_id, account_id,
                                  style=url_style)
        rtmp_url_source = f"built from rtmp-id ({rtmp_id_source})"
        rtmp_url_style = url_style
    else:
        rtmp_url, rtmp_url_source = None, None
        rtmp_url_style = url_style
    if account_id is None and rtmp_id:
        account_id, account_id_defaulted = "7", True
    missing = []
    if not ticket:
        missing.append("ticket")
    if not rtmp_url:
        missing.append("rtmp-url/rtmp-id")
    return {"ticket": ticket, "rtmp_url": rtmp_url, "rtmp_id": rtmp_id,
            "ticket_source": ticket_source,
            "rtmp_url_source": rtmp_url_source,
            "rtmp_id_source": rtmp_id_source,
            "ticket_present": bool(ticket),
            "rtmp_url_present": bool(rtmp_url),
            "rtmp_id_present": bool(rtmp_id),
            "page_ticket_found": bool(page_ticket),
            "page_rtmp_url_found": bool(page_rtmp_url),
            "page_rtmp_id_found": bool(page_rtmp_id),
            "derivation_note": derivation_note,
            "account_id_present": bool(account_id),
            "account_id_defaulted_to_7": account_id_defaulted,
            "rtmp_url_style": rtmp_url_style,
            "rtmp_url_normalized": rtmp_url_normalized,
            "pairing_note": disc.get("pairing_note"),
            "paired_source": disc.get("paired_source"),
            "missing": missing}


def _describe_frame_payload(kind, payload):
    """توصیف پوشانده‌شده یک فریم ارسالی: فقط type/method/keys و اندازه؛
    مقدار ticket/session هرگز در آن نیست (log() هم دوباره می‌پوشاند)."""
    if kind == "binary":
        data = payload if isinstance(payload, (bytes, bytearray)) else b""
        return f"binary {len(data)} بایت first16={bytes(data[:16]).hex()}"
    text = payload if isinstance(payload, str) else payload.decode("utf-8", errors="replace")
    try:
        obj = json.loads(text)
    except Exception:
        return f"text {len(text)} بایت"
    if isinstance(obj, dict):
        t = obj.get("type")
        m = obj.get("method")
        keys = ",".join(obj.keys())
        return f"text type={t} method={m} keys=[{keys}] {len(text)} بایت"
    return f"text {len(text)} بایت"


def listen_for_frames(ws, seconds, on_frame):
    """به مدت seconds به پیام‌های سرور گوش می‌دهد.
    برمی‌گرداند لیست خلاصه‌ها: (direction, kind, size, preview)."""
    summaries = []
    deadline = time.time() + seconds
    while time.time() < deadline:
        remaining = max(0.1, deadline - time.time())
        try:
            opcode, payload = ws.recv_frame(timeout=remaining)
        except WSClosed as e:
            summaries.append(("in", "close", 0,
                              f"code={e.code} reason={redact_text(e.reason)}"))
            # خلاصه فریم‌های رسیده تا لحظه بسته‌شدن را به استثنا
            # بچسبان؛ وگرنه _probe_url آن‌ها را گم می‌کند (در تست mock،
            # سرور بعد از فرستادن فریم‌های باینری اتصال را بست و همه
            # فریم‌ها از server_frames حذف شدند).
            e.summaries = summaries
            raise
        except (socket.timeout, TimeoutError):
            break
        except Exception as e:
            summaries.append(("in", "error", 0, redact_text(str(e))))
            break
        if opcode == 1:
            text = payload.decode("utf-8", errors="replace")
            preview = redact_text(text[:300])
            summaries.append(("in", "text", len(payload), preview))
            on_frame("text", payload)
        elif opcode == 2:
            preview = payload[:16].hex()
            summaries.append(("in", "binary", len(payload),
                              f"first16={preview}"))
            on_frame("binary", payload)
        else:
            summaries.append(("in", f"opcode-{opcode}", len(payload), ""))
            on_frame("other", payload)
    return summaries


def listen_with_keepalive(ws, seconds, on_frame, keepalive=None,
                          accepted_fn=None, stop_check=None):
    """مثل listen_for_frames، ولی در طول گوش دادن حلقه keep-alive اجرای قبلی
    را هم می‌فرستد: @getStats هر 5 ثانیه (با KeepAlive.maybe_send).
    accepted_fn() باید بگوید آیا تا حالا Connect.Success-like رسیده
    (اگر رسید، اولین @getStats بعد از آن است؛ اگر نه، تا 10 ثانیه
    صبر می‌شود و بعد fallback شروع می‌شود — ترتیب در summary ثبت است).
    stop_check() اگر True برگرداند (مثلاً connect رد شد)،
    گوش دادن همان‌جا متوقف می‌شود و دیگر @getStats فرستاده نمی‌شود.
    برمی‌گرداند (summaries, keepalive). فریم‌های heartbeat در summary
    شمرده می‌شوند، نه با متن کامل."""
    if keepalive is None:
        keepalive = KeepAlive()
        keepalive.start()
    if accepted_fn is None:
        accepted_fn = lambda: False
    summaries = []
    deadline = time.time() + seconds
    logged_wait = False
    while time.time() < deadline:
        if stop_check is not None and stop_check():
            break
        now = time.time()
        remaining = deadline - now
        due = keepalive.due_in(now)
        timeout = min(remaining, due if due is not None else 0.5, 0.5)
        try:
            opcode, payload = ws.recv_frame(timeout=max(0.05, timeout))
        except WSClosed as e:
            summaries.append(("in", "close", 0,
                              f"code={e.code} reason={redact_text(e.reason)}"))
            # مثل listen_for_frames — خلاصه فریم‌ها را ضمیمه کن تا
            # _probe_url آن‌ها را از دست ندهد.
            e.summaries = summaries
            raise
        except (socket.timeout, TimeoutError):
            if stop_check is not None and stop_check():
                break
            sent = keepalive.maybe_send(ws, time.time(), accepted_fn())
            if sent is not None:
                summaries.append(("out", "text", len(sent["payload"]),
                                  f"NCFunc call @getStats "
                                  f"responderId={sent['responder_id']}"))
                log(f"    keep-alive: @getStats ارسال شد "
                    f"(responderId={sent['responder_id']})")
            elif keepalive.waited_for_success and not logged_wait:
                logged_wait = True
                log("    keep-alive: منتظر Connect.Success هستیم؛ اولین "
                    "@getStats تا رسیدن آن به تعویق افتاد.")
            continue
        except Exception as e:
            summaries.append(("in", "error", 0, redact_text(str(e))))
            break
        if opcode == 1:
            text = payload.decode("utf-8", errors="replace")
            preview = redact_text(text[:300])
            summaries.append(("in", "text", len(payload), preview))
            on_frame("text", payload)
        elif opcode == 2:
            preview = payload[:16].hex()
            summaries.append(("in", "binary", len(payload),
                              f"first16={preview}"))
            on_frame("binary", payload)
        else:
            summaries.append(("in", f"opcode-{opcode}", len(payload), ""))
            on_frame("other", payload)
        # اگر همین فریم connect را رد کرد، دیگر @getStats نفرست.
        if stop_check is not None and stop_check():
            break
        # بعد از هر فریم دریافتی هم ممکن است موعد @getStats رسیده باشد
        # (مثلاً Success همین حالا آمد و موعدِ به‌تعویق‌افتاده گذشت).
        sent = keepalive.maybe_send(ws, time.time(), accepted_fn())
        if sent is not None:
            summaries.append(("out", "text", len(sent["payload"]),
                              f"NCFunc call @getStats "
                              f"responderId={sent['responder_id']}"))
            log(f"    keep-alive: @getStats ارسال شد "
                f"(responderId={sent['responder_id']})")
    return summaries, keepalive


def classify_probe_outcome(result):
    """نتیجه یک اتصال probe را به یک کلمه خلاصه می‌کند:
    accepted / connect_success_no_gateway / rejected / closed /
    idle_timeout / silent / partial / error.
    silent یعنی: handshake فرستاده شد، ولی سرور در پنجره probe هیچ
    پاسخی نداد — نه رد کرد، نه پذیرفت. این با «سرور منتظر handshake
    است» فرق می‌کند؛ handshake رسیده و سرور بی‌صدا مانده است."""
    if not isinstance(result, dict):
        return "error"
    if not result.get("ok"):
        return "error"
    if result.get("handshake_accepted") and result.get("gateway_accepted"):
        return "accepted"
    if result.get("handshake_accepted"):
        return "connect_success_no_gateway"
    if result.get("connect_rejected"):
        return "rejected"
    if result.get("idle_timeout"):
        return "idle_timeout"
    if result.get("close_info"):
        return "closed"
    frames = result.get("server_frames") or []
    if frames:
        return "partial"
    if result.get("handshake_sent"):
        return "silent"
    return "no_handshake"


def _probe_url(url, index, wait_seconds, frames_to_send=None,
               playback=True, play_all=False, unpause=True,
               index_play=True, ws_via_proxy=None, ws_proxy=None,
               receive_video=True, play_name_slash="strip",
               pause_cycle=False, av_play_reset=1,
               av_create_name="wildcard"):
    """یک اتصال WebSocket به URL داده‌شده را باز می‌کند و نتیجه‌اش را
    برمی‌گرداند (بدون چاپ مستقیم؛ چاپ متمرکز در probe_connections
    انجام می‌شود تا خروجی موازی به‌هم نریزد).
    مهم: اگر handshake برای ارسال هست، **بلافاصله بعد از
    connect** فرستاده می‌شود. در اجرای واقعی قبلی، recorder بعد از 101
    8 ثانیه بیکار ماند و سرور با WSFunc onError / idle Timeout اتصال
    را بست؛ پس انتظار بیکار، خودش باعث timeout است."""
    ws = WSClient(url, via_proxy=ws_via_proxy, proxy_url=ws_proxy)
    t_start = time.time()
    close_info = {}
    try:
        info = ws.connect()
        # handshake را همین‌جا و فوری بفرست، نه بعد از انتظار.
        # هر فریم ارسالی فقط با type/method لاگ می‌شود، نه مقدار.
        for label, kind, payload in (frames_to_send or []):
            log(f"    ارسال handshake [{label}]: "
                f"{_describe_frame_payload(kind, payload)}")
            if kind == "binary":
                ws.send_binary(payload)
            else:
                ws.send_text(payload)
        summaries = []
        text_summaries = []
        idle_timeout = False
        handshake_accepted = False
        gateway_accepted = False
        # رد شدن connect — به‌محض رسیدن، گوش دادن و @getStats
        # متوقف می‌شوند (در اجرای قبلی بعد از رد شدن ~70 ثانیه ادامه داد).
        connect_rejected = {}
        heartbeats = 0
        onresponder_success = 0
        # در probe تا وقتی Connect.Success نرسیده، @getStats
        # کور فرستاده نمی‌شود: fallback را به بعد از پنجره probe موکول
        # می‌کنیم (wait_for_success = probe + 60s). سکوت بعد از connect
        # باید «silent» گزارش شود، نه با @getStats پوشانده شود.
        keepalive = KeepAlive(
            wait_for_success=max(10.0, wait_seconds + 60.0))
        keepalive.start()
        # PlaybackDriver: بعد از gateway accepted، «دکمه Play» را
        # می‌زند (کشف استریم + play indexstream + play استریم‌های مدیا).
        # در مرورگر، ضبط خودبه‌خود پخش نمی‌شود؛ کاربر اول Play را می‌زند
        # (مشاهده حسین) — بدون این قدم، سرور فقط heartbeat/@getStats
        # می‌فرستد و هیچ فریم باینری‌ای نمی‌رسد (اجرای قبلی، 60 ثانیه،
        # frames.bin صفر بایت). شکل پیام‌ها فرضیه است (رجوع به PlaybackDriver).
        playback_driver = PlaybackDriver(
            enabled=playback, play_all=play_all, log_fn=log,
            responder_fn=keepalive.next_responder_id, unpause=unpause,
            index_play=index_play, receive_video=receive_video,
            play_name_slash=play_name_slash, pause_cycle=pause_cycle,
            av_play_reset=av_play_reset, av_create_name=av_create_name)

        def _collect(kind, payload):
            nonlocal idle_timeout, handshake_accepted, heartbeats, \
                onresponder_success, gateway_accepted
            if kind == "text":
                _txt = payload.decode("utf-8", errors="replace")
                # play افزایشی است — هر بار که ایندکسِ تازه‌ای
                # رسید (مثلاً اطلاعات AV دیرتر آمد)، استریم‌های تازه
                # play می‌شوند؛ پس قفل media_started اینجا چک نمی‌شود
                # (خود maybe_play_media فقط استریم‌های تازه را play می‌کند).
                if playback_driver.on_text(_txt):
                    playback_driver.maybe_play_media(ws)
                elif playback_driver.index_received:
                    # StreamCreated هم باید maybe_play_media را
                    # صدا بزند: استریم‌هایی که createNetStreamشان
                    # فرستاده شده و منتظر StreamCreated مانده‌اند، با
                    # رسیدن همان فریم play می‌شوند؛ وگرنه (on_text
                    # برای StreamCreated چیزی برنمی‌گرداند) در probe
                    # هرگز play نمی‌شدند.
                    playback_driver.maybe_play_media(ws)
                elif (playback_driver.started
                        and not playback_driver.index_received):
                    # اگر ایندکس در مهلت نیامد، تایم‌اوت همین‌جا
                    # در حین گوش دادن هم چک می‌شود (فقط لاگ؛ گوش دادن
                    # به ایندکس تا پایان ادامه دارد و دیگر unpauseای
                    # فرستاده نمی‌شود).
                    playback_driver.index_timed_out(ws)
                # چرخه pause (فقط با --pause-cycle): قدم‌های
                # سررسیده بعد از Play.Start استریم AV را می‌فرستد.
                playback_driver.maybe_pause_cycle(ws)
                summ = summarize_text_frame(
                    payload.decode("utf-8", errors="replace"))
                summ["size_bytes"] = len(payload)
                text_summaries.append(summ)
                if summ.get("is_idle_timeout"):
                    idle_timeout = True
                if summ.get("is_connect_success"):
                    handshake_accepted = True
                if summ.get("is_accepted"):
                    gateway_accepted = True
                    # به‌محض accepted، Play را می‌زنیم.
                    if not playback_driver.started:
                        playback_driver.start(ws)
                if summ.get("is_connect_error") and not connect_rejected:
                    connect_rejected.update({
                        "code": summ.get("connect_code"),
                        "description": redact_text(
                            summ.get("connect_description") or ""),
                        "seconds_after_start": round(
                            time.time() - t_start, 3)})
                if summ.get("is_heartbeat"):
                    heartbeats += 1
                if summ.get("is_on_responder_success"):
                    onresponder_success += 1

        try:
            frames, keepalive = listen_with_keepalive(
                ws, wait_seconds, _collect, keepalive,
                accepted_fn=lambda: handshake_accepted,
                stop_check=lambda: bool(connect_rejected))
            summaries = frames
        except WSClosed as e:
            close_info = describe_close(
                e, seconds_until_close=round(time.time() - t_start, 3))
            # اگر listen_with_keepalive خلاصه فریم‌ها را ضمیمه کرده،
            # آن‌ها را نگه دار (وگرنه همه فریم‌های رسیده قبل از close گم
            # می‌شوند؛ از جمله فریم‌های باینری).
            summaries = list(getattr(e, "summaries", None) or summaries)
            if not summaries or summaries[-1][1] != "close":
                summaries.append(("in", "close", 0,
                                  f"code={e.code} reason={redact_text(e.reason)}"))
        if playback_driver.started and not playback_driver.index_received:
            playback_driver.index_timed_out(ws)
        ka = keepalive.summary()
        ka.update({"heartbeats_received": heartbeats,
                   "onresponder_success_received": onresponder_success})
        _outcome = classify_probe_outcome({
            "ok": True, "handshake_accepted": handshake_accepted,
            "gateway_accepted": gateway_accepted,
            "connect_rejected": connect_rejected or None,
            "idle_timeout": idle_timeout,
            "close_info": close_info,
            "server_frames": summaries,
            "handshake_sent": len(frames_to_send or [])})
        return {"index": index, "ok": True, "info": info,
                "ws_via": ws.ws_via,
                "outcome": _outcome,
                "silent_after_connect": (_outcome == "silent"),
                "listen_seconds": wait_seconds,
                "server_frames": summaries,
                "text_frame_summaries": text_summaries,
                "idle_timeout": idle_timeout,
                "handshake_accepted": handshake_accepted,
                "gateway_accepted": gateway_accepted,
                "connect_rejected": connect_rejected or None,
                "connect_frame_sent": [
                    {"label": label, "kind": kind,
                     "size_bytes": len(payload)}
                    for label, kind, payload in (frames_to_send or [])],
                "close_info": close_info,
                "handshake_sent": len(frames_to_send or []),
                "keepalive": ka,
                "playback": playback_driver.summary()}
    except WSClosed as e:
        return {"index": index, "ok": False,
                "ws_via": ws.ws_via,
                "error": redact_text(str(e)),
                "close_info": describe_close(
                    e, seconds_until_close=round(time.time() - t_start, 3))}
    except Exception as e:
        return {"index": index, "ok": False,
                "ws_via": ws.ws_via,
                "error": redact_text(str(e))}
    finally:
        try:
            ws.close()
        except Exception:
            pass


def probe_connections(host, port, path, count, wait_seconds,
                      frames_to_send=None, playback=True, play_all=False,
                      unpause=True, index_play=True,
                      ws_via_proxy=None, ws_proxy=None,
                      receive_video=True, play_name_slash="strip",
                      pause_cycle=False, av_play_reset=1,
                      av_create_name="wildcard"):
    """به تعداد count اتصال WebSocket باز می‌کند (مرورگر 3 اتصال باز می‌کند)
    و برای هر کدام وضعیت handshake و هدرها را گزارش می‌کند.
    اتصال‌ها موازی باز می‌شوند، مثل مرورگر — نه یکی‌یکی.
    handshake (اگر داده شده) بلافاصله بعد از connect
    فرستاده می‌شود؛ و بستن اتصال توسط سرور با کد/دلیل و مدت تا بستن
    ثبت می‌شود. اگر هیچ handshakeای نباشد، صراحتاً هشدار داده می‌شود
    که سرور با idle Timeout می‌بندد."""
    count = max(1, count)
    if not frames_to_send:
        log("  هشدار: هیچ handshakeای برای ارسال نیست — سرور بعد از 101 "
            "منتظر پیام کلاینت می‌ماند و اگر چیزی نرسد، با "
            "WSFunc onError / idle Timeout اتصال را می‌بندد. "
            "برای handshake واقعی از --handshake-file استفاده کن.")
    if frames_to_send and count > 1:
        log("  هشدار: ticket تک‌مصرف است (PROTOCOL.md) — همان ticket در "
            f"همه {count} اتصال موازی فرستاده می‌شود و ممکن است فقط "
            "اتصال اول ثبت شود و بقیه بی‌صدا بمانند؛ برای تست معنادار "
            "handshake از --connections 1 استفاده کن (پیش‌فرض اجرای قبلی).")
    log(f"  باز کردن {count} اتصال موازی (مثل مرورگر)...")
    url = f"wss://{host}:{port}{path}"
    if count == 1:
        results = [_probe_url(url, 1, wait_seconds, frames_to_send,
                              playback=playback, play_all=play_all,
                              unpause=unpause, index_play=index_play,
                              ws_via_proxy=ws_via_proxy, ws_proxy=ws_proxy,
                              receive_video=receive_video,
                              play_name_slash=play_name_slash,
                              pause_cycle=pause_cycle,
                              av_play_reset=av_play_reset,
                              av_create_name=av_create_name)]
    else:
        with concurrent.futures.ThreadPoolExecutor(max_workers=count) as ex:
            futs = [ex.submit(_probe_url, url, i + 1,
                              wait_seconds, frames_to_send,
                              playback=playback, play_all=play_all,
                              unpause=unpause, index_play=index_play,
                              ws_via_proxy=ws_via_proxy, ws_proxy=ws_proxy,
                              receive_video=receive_video,
                              play_name_slash=play_name_slash,
                              pause_cycle=pause_cycle,
                              av_play_reset=av_play_reset,
                              av_create_name=av_create_name)
                    for i in range(count)]
            results = [f.result() for f in futs]
    results.sort(key=lambda r: r["index"] if isinstance(r.get("index"), int) else 0)
    for r in results:
        i = r["index"]
        if r.get("ok"):
            info = r["info"]
            log(f"  اتصال {i}/{count}: وضعیت: {info['status_line']} | "
                f"مسیر اتصال: {r.get('ws_via') or info.get('ws_via') or '-'}")
            log(f"    Server: {info['server'] or '(اعلام نشده)'}")
            log(f"    Upgrade: {info['upgrade'] or '-'} | "
                f"Connection: {info['connection'] or '-'} | "
                f"Sec-WebSocket-Accept: {'موجود' if info['accept_present'] else 'ناموجود'}")
            log(f"    زمان اتصال: {info['connect_seconds']} ثانیه")
            if r.get("handshake_sent"):
                log(f"    handshake ارسال شد: {r['handshake_sent']} فریم "
                    f"(بلافاصله بعد از connect)")
            if r.get("handshake_accepted"):
                log("    *** handshake accepted — سرور connect را پذیرفت "
                    "(NetConnection.Connect.Success) — پیام‌های بعدی "
                    "کلاینت هنوز لازم‌اند. ***")
            if r.get("connect_rejected"):
                _cr = r["connect_rejected"]
                log(f"    *** connect rejected: {_cr.get('code')} — "
                    f"{_cr.get('description')} — اتصال RTMP بسته شد؛ "
                    f"دیگر @getStats نمی‌فرستم. ***")
            if r.get("gateway_accepted"):
                log("    *** gateway accepted — سرور onCommand با "
                    "command=\"accepted\" فرستاد (ثبت در جلسه انجام شد). ***")
            _pb = r.get("playback") or {}
            if _pb.get("enabled"):
                log(f"    playback: stage={_pb.get('stage')} | "
                    f"index_received={_pb.get('index_received')} | "
                    f"index_duration={_pb.get('index_duration_seconds')} | "
                    f"index_streams={len(_pb.get('index_streams') or [])} | "
                    f"media_played={len(_pb.get('media_played') or [])} | "
                    f"unpause={_pb.get('unpause')}")
            ka = r.get("keepalive") or {}
            if ka:
                log(f"    keep-alive: @getStats ارسالی: {ka.get('getstats_sent', 0)} | "
                    f"heartbeat دریافتی: {ka.get('heartbeats_received', 0)} | "
                    f"onResponder موفق: {ka.get('onresponder_success_received', 0)} | "
                    f"اولین @getStats بعد از Success بود؟ "
                    f"{ka.get('first_getstats_after_connect_success')}")
            # نتیجه هر اتصال جدا و صریح گزارش می‌شود.
            log(f"    نتیجه اتصال: {classify_probe_outcome(r)}")
            frames = r.get("server_frames") or []
            if frames:
                for d, kind, size, preview in frames:
                    _dir = "ورودی" if d == "in" else "خروجی"
                    log(f"    پیام {_dir}: {kind} | {size} بایت | {preview}")
            elif r.get("handshake_sent"):
                # پیام گمراه‌کننده اجرای قبلی اصلاح شد: handshake فرستاده شده،
                # پس «سرور منتظر handshake است» درست نیست — سرور بی‌صدا
                # مانده است (نه رد کرده، نه پذیرفته).
                log(f"    در {wait_seconds} ثانیه بعد از ارسال handshake "
                    f"هیچ پاسخی از سرور نرسید (silent after connect) — "
                    f"نه رد شد، نه پذیرفته شد؛ سرور یا منتظر پیام بعدی "
                    f"کلاینت است یا اتصال را بی‌صدا رها کرده است. "
                    f"@getStats کور هم فرستاده نشد.")
            else:
                log(f"    در {wait_seconds} ثانیه هیچ پیام خودجوشی از سرور نرسید "
                    f"(طبیعی است؛ سرور منتظر handshake کلاینت است).")
            for summ in r.get("text_frame_summaries") or []:
                log(f"    فریم متنی (فقط نام فیلدها): {summ.get('preview')} | "
                    f"اندازه: {summ.get('size_bytes')} بایت")
            if r.get("idle_timeout"):
                log("    *** سرور منتظر handshake ماند و timeout داد "
                    "(WSFunc onError / idle Timeout) — یعنی handshake "
                    "ارسال نشده یا اشتباه بوده است. ***")
            if r.get("close_info"):
                ci = r["close_info"]
                log(f"    سرور اتصال را بست بعد از {ci.get('seconds_until_close')} "
                    f"ثانیه: code={ci.get('code')} reason={ci.get('reason')}")
        else:
            log(f"  اتصال {i}/{count}: خطا: {r.get('error', '')}")
            if r.get("close_info"):
                ci = r["close_info"]
                log(f"    بستن اتصال: code={ci.get('code')} "
                    f"reason={ci.get('reason')} "
                    f"بعد از {ci.get('seconds_until_close')} ثانیه")
    return results


# ---------------------------------------------------------------------------
# Capture retry retry ترتیبی در حالت capture (مثل probe اجرای قبلی)
# درس اجرای واقعی قبلی روی ضبط pqgaq2vjilop: اتصال capture ساکت ماند و
# recorder ‏68 ثانیه روی همان اتصال نشست تا سرور idle Timeout داد؛
# در حالی که probe با ticket تازه در تلاش دوم پذیرفته شده بود.
# پس capture هم اول «فاز اتصال» دارد: هر تلاش handshake می‌فرستد و تا
# connect_wait ثانیه برای NetConnection.Connect.Success صبر می‌کند؛
# در این فاز @getStats فرستاده نمی‌شود (که سکوت را نپوشاند) و تایمر
# ضبط هنوز شروع نشده است. فقط با اولین Success، همان اتصالِ باز به
# حلقه ضبط تحویل داده می‌شود و تایمر ضبط از آن لحظه شروع می‌شود.
# ---------------------------------------------------------------------------
CAPTURE_CONNECT_WAIT_SECONDS = 10.0


def _capture_connect_attempt(ws_url, frames_to_send, cap, wait_seconds,
                             ws_via_proxy=None, ws_proxy=None,
                             wait_for_gateway=False,
                             gateway_wait=MEDIA_GATEWAY_WAIT_SECONDS):
    """یک تلاش اتصال در فاز اتصال capture: WS را باز می‌کند، handshake
    را بلافاصله می‌فرستد و تا wait_seconds برای Connect.Success گوش
    می‌دهد. فریم‌های رسیده همان‌جا به cap.on_frame داده می‌شوند (پس
    در .text.jsonl / .frames.bin ثبت و handshake_accepted /
    gateway_accepted در cap ست می‌شوند).
    برمی‌گرداند (ws_or_None, attempt_dict): اگر Success رسید، ws باز
    است و attempt outcome برابر "connect_success" است؛ در غیر این
    صورت ws بسته شده و None است. outcomeها: connect_success /
    rejected / idle_timeout / closed / silent / gateway_timeout / error.
    wait_for_gateway (فقط اتصال مدیا): بعد از Connect.Success
    تا gateway_wait ثانیه برای onCommand «accepted» هم صبر می‌کند؛
    اگر نیامد، outcome برابر «gateway_timeout» است و اتصال بسته
    می‌شود تا تلاش بعدی با استراتژی دیگر (ticket تازه / reconnection)
    انجام شود. درس اجرای واقعی قبلی run 2: اتصال مدیا Connect.Success
    گرفت ولی gateway هرگز نیامد، و درایور با این حال 7 بار
    createNetStream کور فرستاد و هیچ جوابی نگرفت."""
    ws = WSClient(ws_url, via_proxy=ws_via_proxy, proxy_url=ws_proxy)
    t_start = time.time()
    # پرچم‌های اتصالِ تلاش قبلی را صفر کن تا تلاش تازه با وضعیت تمیز
    # شروع شود (وگرنه idle_timeout تلاش قبل، تلاش بعد را همان اول
    # قطع می‌کند). فریم‌های ثبت‌شده در cap (text.jsonl / frames.bin)
    # دست نمی‌خورند — آن‌ها رکورد همه تلاش‌ها هستند.
    cap.handshake_accepted = False
    cap.gateway_accepted = False
    cap.connect_rejected = None
    cap.idle_timeout = False
    cap.close_info = {}
    n_text0, n_bin0 = cap.n_text, cap.n_binary
    hb0 = cap.heartbeats_received
    attempt = {"handshake_accepted": False, "gateway_accepted": False,
               "connect_rejected": None, "close_info": {},
               "idle_timeout": False, "server_frames": 0,
               "text_frames": 0, "heartbeats_received": 0,
               "seconds": 0.0, "outcome": "error", "ws_via": None}
    try:
        info = ws.connect()
        attempt["ws_via"] = ws.ws_via
    except Exception as e:
        attempt.update({"outcome": "error",
                        "error": redact_text(str(e)),
                        "ws_via": ws.ws_via,
                        "seconds": round(time.time() - t_start, 3)})
        try:
            ws.close()
        except Exception:
            pass
        return None, attempt
    for label, kind, payload in (frames_to_send or []):
        log(f"    ارسال handshake [{label}]: "
            f"{_describe_frame_payload(kind, payload)}")
        if kind == "binary":
            ws.send_binary(payload)
        else:
            ws.send_text(payload)
        time.sleep(0.05)
    outcome = "silent"
    close_info = {}
    deadline = time.time() + max(0.5, wait_seconds)
    while time.time() < deadline:
        if cap.handshake_accepted:
            outcome = "connect_success"
            break
        if cap.connect_rejected is not None:
            outcome = "rejected"
            break
        if cap.idle_timeout:
            outcome = "idle_timeout"
            break
        try:
            opcode, payload = ws.recv_frame(
                timeout=max(0.05, min(0.5, deadline - time.time())))
        except WSClosed as e:
            close_info = describe_close(
                e, seconds_until_close=round(time.time() - t_start, 3))
            cap.close_info = close_info
            outcome = "closed"
            break
        except (socket.timeout, TimeoutError):
            continue
        except Exception as e:
            attempt["error"] = redact_text(str(e))
            outcome = "error"
            break
        if opcode == 1:
            cap.on_frame("text", payload)
        elif opcode == 2:
            cap.on_frame("binary", payload)
        if cap.handshake_accepted:
            outcome = "connect_success"
            break
        if cap.connect_rejected is not None:
            outcome = "rejected"
            break
        if cap.idle_timeout:
            outcome = "idle_timeout"
            break
    # انتظار gateway بعد از Connect.Success (فقط وقتی خواسته
    # شده): فریم‌ها همان‌جا به cap می‌روند تا در text.jsonl ثبت شوند.
    gateway_waited = 0.0
    if outcome == "connect_success" and wait_for_gateway:
        _gw_t0 = time.time()
        _gw_deadline = _gw_t0 + max(0.5, gateway_wait)
        while (not cap.gateway_accepted
               and time.time() < _gw_deadline):
            try:
                _op, _pl = ws.recv_frame(
                    timeout=max(0.05, min(0.5, _gw_deadline - time.time())))
            except WSClosed as e:
                close_info = describe_close(
                    e, seconds_until_close=round(time.time() - t_start, 3))
                cap.close_info = close_info
                outcome = "closed"
                break
            except (socket.timeout, TimeoutError):
                continue
            except Exception as e:
                attempt["error"] = redact_text(str(e))
                outcome = "error"
                break
            if _op == 1:
                cap.on_frame("text", _pl)
            elif _op == 2:
                cap.on_frame("binary", _pl)
        gateway_waited = round(time.time() - _gw_t0, 3)
        if outcome == "connect_success" and not cap.gateway_accepted:
            log(f"  gateway accepted در {gateway_wait:g} ثانیه نیامد "
                f"(Connect.Success بود) — این تلاش «gateway_timeout» "
                f"است و اتصال بسته می‌شود.")
            outcome = "gateway_timeout"
    attempt.update({
        "outcome": outcome,
        "handshake_accepted": cap.handshake_accepted,
        "gateway_accepted": cap.gateway_accepted,
        "connect_rejected": cap.connect_rejected,
        "close_info": close_info,
        "idle_timeout": cap.idle_timeout,
        "server_frames": (cap.n_text - n_text0) + (cap.n_binary - n_bin0),
        "text_frames": cap.n_text - n_text0,
        "heartbeats_received": cap.heartbeats_received - hb0,
        "seconds": round(time.time() - t_start, 3),
        "gateway_wait_seconds": gateway_waited,
        "waited_for_gateway": bool(wait_for_gateway),
        "server": (info or {}).get("server", ""),
        "status_line": (info or {}).get("status_line", ""),
    })
    if outcome != "connect_success":
        try:
            ws.close()
        except Exception:
            pass
        return None, attempt
    return ws, attempt


def connect_capture_ws(ws_url, make_frames, cap, max_attempts=8,
                       connect_wait=CAPTURE_CONNECT_WAIT_SECONDS,
                       ws_via_proxy=None, ws_proxy=None,
                       wait_for_gateway=False,
                       gateway_wait=MEDIA_GATEWAY_WAIT_SECONDS):
    """حلقه retry فاز اتصال capture: تا max_attempts تلاش می‌کند و با
    اولین Connect.Success متوقف می‌شود و اتصالِ باز را برمی‌گرداند.
    make_frames(attempt_no) باید فریم‌های handshake آن تلاش را بدهد
    (در main: تلاش اول فریم‌های ساخته‌شده، تلاش‌های بعد با کشف دوباره
    ticket تازه — یا همان فریم‌ها اگر کشف دوباره ممکن نیست)؛ اگر None
    بدهد، retry همان‌جا متوقف می‌شود (مثلاً کشف دوباره ticket نداد).
    rejected صریح، retry نمی‌شود (سرور connect را رد کرده؛ مثل اجرای قبلی).
    برمی‌گرداند (ws_or_None, attempts_list, outcome): outcome برابر
    "connect_success" یا outcome آخرین تلاش است."""
    attempts = []
    max_attempts = max(1, int(max_attempts))
    for attempt_no in range(1, max_attempts + 1):
        if attempt_no > 1:
            delay = RETRY_BACKOFF_SECONDS[
                min(attempt_no - 2, len(RETRY_BACKOFF_SECONDS) - 1)]
            log(f"\n  تلاش اتصال capture {attempt_no}/{max_attempts} — "
                f"مکث {delay} ثانیه، بعد ticket تازه و اتصال دوباره "
                f"(مثل مرورگر بعد از بستن اتصال توسط سرور).")
            time.sleep(delay)
        frames = make_frames(attempt_no)
        if frames is None:
            log("  کشف دوباره ticket/rtmp نداد — retry متوقف می‌شود.")
            attempts.append({"attempt": attempt_no,
                             "outcome": "discovery_failed"})
            break
        log(f"  تلاش اتصال capture {attempt_no}/{max_attempts} — "
            f"handshake فرستاده می‌شود، تا {connect_wait:g} ثانیه برای "
            f"Connect.Success صبر می‌کنم.")
        ws, att = _capture_connect_attempt(
            ws_url, frames, cap, connect_wait,
            ws_via_proxy=ws_via_proxy, ws_proxy=ws_proxy,
            wait_for_gateway=wait_for_gateway, gateway_wait=gateway_wait)
        att["attempt"] = attempt_no
        attempts.append(att)
        log(f"  نتیجه تلاش {attempt_no}: {att['outcome']} "
            f"(مسیر: {att.get('ws_via') or '-'} | پذیرش: "
            f"{att['handshake_accepted']} | gateway: "
            f"{att['gateway_accepted']} | فریم سرور: "
            f"{att['server_frames']} | {att['seconds']} ثانیه)")
        if att["outcome"] == "connect_success":
            log("  *** سرور connect را پذیرفت — retry متوقف می‌شود "
                f"(موفقیت در تلاش {attempt_no}/{max_attempts})؛ تایمر "
                f"ضبط از همین حالا شروع می‌شود. ***")
            return ws, attempts, "connect_success"
        if att["outcome"] == "rejected":
            log("  *** connect رد شد — retry نمی‌کنم (رد صریح سرور). ***")
            return None, attempts, "rejected"
        if attempt_no < max_attempts:
            log(f"  سرور جواب مثبت نداد ({att['outcome']}) — دوباره "
                f"تلاش می‌کنم (مثل مرورگر).")
    outcome = attempts[-1]["outcome"] if attempts else "error"
    return None, attempts, outcome


def preview_handshake_file(path):
    """فایل handshake را فقط به‌صورت «نام فیلدها» نشان می‌دهد:
    برای هر فریم، جهت/نوع و کلیدهای JSON را چاپ می‌کند، نه مقدار را.
    برمی‌گرداند لیست (label, direction, type, [keys])."""
    out = []
    with open(path, encoding="utf-8") as f:
        for lineno, line in enumerate(f, 1):
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            obj = json.loads(line)
            label = obj.get("label", f"line-{lineno}")
            direction = str(obj.get("direction", "out"))
            kind = str(obj.get("type", "text"))
            data = obj.get("data", obj.get("frame", obj))
            if isinstance(data, dict):
                keys = list(data.keys())
            elif isinstance(data, str):
                try:
                    parsed = json.loads(data)
                    keys = list(parsed.keys()) if isinstance(parsed, dict) else ["<text>"]
                except Exception:
                    keys = ["<text>"]
            else:
                keys = ["<binary-hex>"]
            out.append((label, direction, kind, keys))
    return out


# ---------------------------------------------------------------------------
# ضبط و بازسازی
# ---------------------------------------------------------------------------
class FrameLog:
    """لاگ سطح فریم WebSocket (تشخیصی): هر فریم دریافتی (هر دو
    اتصال) یک خط JSON می‌گیرد: زمان (UTC)، نام اتصال (control/media)،
    opcode، طول payload، و برای فریم باینری فقط 16 بایت اول به‌صورت
    hex (نه محتوای کامل — محتوای باینری همان‌طور در .frames.bin
    می‌رود). شمارش بر اساس opcode در summary می‌آید تا در probe.json
    زیر capture.frame_opcodes ثبت شود. این لاگ یک بار برای همیشه مشخص
    می‌کند که روی مسیر واقعی (پروکسی + سرور واقعی) اصلاً فریم باینری
    به سوکت می‌رسد یا نه — اگر opcode=2 در آن صفر بود، سرور باینری
    نمی‌فرستد؛ اگر غیرصفر بود و frames.bin خالی ماند، کلاینت آن را
    گم می‌کند. هر رکورد همان موقع flush می‌شود تا با kill شدن فرایند
    هم بماند. توکن/session در این لاگ نیست (فقط opcode/طول/hex)."""

    def __init__(self, path):
        self.path = path
        self.opcodes = {}
        self.f = open(path, "w", encoding="utf-8")

    def record(self, conn, opcode, payload):
        try:
            _op = int(opcode)
        except Exception:
            _op = 0
        rec = {
            "ts": datetime.datetime.now(
                datetime.timezone.utc).isoformat(),
            "conn": conn,
            "opcode": _op,
            "length": len(payload),
        }
        if _op == 2:
            rec["first16_hex"] = bytes(payload[:16]).hex()
        self.f.write(json.dumps(rec, ensure_ascii=False) + "\n")
        self.f.flush()
        _d = self.opcodes.setdefault(conn, {})
        _d[str(_op)] = _d.get(str(_op), 0) + 1

    def summary(self):
        return {c: dict(v) for c, v in self.opcodes.items() if v}

    def close(self):
        try:
            self.f.close()
        except Exception:
            pass


class Capture:
    """ذخیره فریم‌های خام با پیشوند طول (4 بایت big-endian) + گزارش متنی.
    خلاصه پوشانده‌شده هر فریم متنی (فقط نام فیلدها) و
    اطلاعات بستن اتصال هم نگه داشته می‌شوند تا در probe.json بروند."""

    def __init__(self, stem):
        self.stem = stem
        self.frames_path = stem + ".frames.bin"
        self.text_path = stem + ".text.jsonl"
        self.n_binary = 0
        self.n_text = 0
        self.bytes_binary = 0
        self.first_binary_hex = ""
        self.text_summaries = []
        self.close_info = {}
        self.idle_timeout = False
        self.handshake_accepted = False
        # رد شدن connect — کد + توضیح + زمان؛ به‌محض رسیدن،
        # ضبط متوقف می‌شود (دیگر @getStats نمی‌فرستد).
        self.connect_rejected = None
        self.started_at = time.time()
        # onCommand "accepted" دروازه (PROTOCOL.md §3) + چیدمان
        # اولین فریم باینری ([1B type][4B ts][4B nsIdLen][nsId][FLV tag]).
        self.gateway_accepted = False
        self.first_binary_layout = {}
        # شمارنده‌های keep-alive اجرای قبلی (heartbeat سرور هر ~2 ثانیه است؛
        # به‌صورت تکی لاگ نمی‌شود، فقط شمرده می‌شود).
        self.getstats_sent = 0
        self.heartbeats_received = 0
        self.onresponder_success_received = 0
        self.keepalive_first_after_success = None
        self.keepalive_waited_for_success = False
        # شمارش فریم‌های باینری به‌ازای هر nsId و هر type
        # (PROTOCOL.md §5) + درایور playback (بعد از accepted).
        self.binary_by_ns = {}
        self.binary_types = {}
        # آخرین timestamp باینری (میلی‌ثانیه) به‌ازای هر nsId،
        # برای محاسبه موقعیت مدیا در گزارش پیشرفت GUI.
        self.binary_last_ts_ms = {}
        # بیشینه timestamp باینری به‌ازای هر nsId (نه آخرین):
        # اگر فریم‌ها نامرتب برسند، «آخرین» می‌تواند کمتر از «بیشینه»
        # باشد و موقعیت را عقب ببرد؛ پوشش سگمنت با بیشینه حساب
        # می‌شود تا یک فریم دیررسِ قدیمی موقعیت را خراب نکند.
        self.binary_max_ts_ms = {}
        # زمان آخرین فریم باینری روی این اتصال (برای شرط سکوت
        # پایان ضبط کامل --full: 120 ثانیه بدون باینری روی هیچ اتصال).
        self.last_binary_at = None
        self.playback_driver = None
        # فریم‌های متنی بزرگ‌تر از سقف لاگ کامل
        # (TEXT_FRAME_LOG_MAX_BYTES)؛ در اجرای قبلی فریم 5739 بایتی
        # loginHandler در 2000 کاراکتر بریده و JSON نامعتبر شده بود.
        # فریم‌های بزرگ‌تر از سقف، کامل در فایل overflow جدا می‌روند.
        self.text_frames_truncated = 0
        self.text_overflow_files = []
        # لاگ سطح فریم (FrameLog مشترک دو اتصال؛ None یعنی
        # خاموش، مثل حالت probe) و برچسب این اتصال برای آن لاگ.
        self.frame_log = None
        self.conn_label = "control"
        self.f = open(self.frames_path, "wb")
        self.tf = open(self.text_path, "w", encoding="utf-8")

    def on_frame(self, kind, payload):
        # هر فریم دریافتی (از فاز اتصال تا پایان ضبط، هر دو
        # اتصال) در frames.log ثبت می‌شود: opcode متن=1، باینری=2.
        if self.frame_log is not None:
            _op = 1 if kind == "text" else (2 if kind == "binary" else 0)
            try:
                self.frame_log.record(self.conn_label, _op, payload)
            except Exception:
                pass
        if kind == "binary":
            # پارس چیدمان PROTOCOL.md §5 برای آمار هر nsId/type.
            _pf = parse_binary_frame(payload)
            if _pf is not None:
                _ns = _pf["ns_id"]
                _e = self.binary_by_ns.setdefault(
                    _ns, {"frames": 0, "bytes": 0, "types": {}})
                _e["frames"] += 1
                _e["bytes"] += len(payload)
                _e["types"][str(_pf["type"])] =                     _e["types"].get(str(_pf["type"]), 0) + 1
                self.binary_types[str(_pf["type"])] =                     self.binary_types.get(str(_pf["type"]), 0) + 1
                # آخرین timestamp این nsId (برای پیشرفت مدیا).
                self.binary_last_ts_ms[_ns] = _pf["timestamp_ms"]
                # بیشینه timestamp این nsId (برای پوشش سگمنت).
                _prev_max = self.binary_max_ts_ms.get(_ns)
                if (_prev_max is None
                        or _pf["timestamp_ms"] > _prev_max):
                    self.binary_max_ts_ms[_ns] = _pf["timestamp_ms"]
            if self.n_binary == 0:
                self.first_binary_hex = payload[:16].hex()
                # چیدمان PROTOCOL.md §5 — فقط برای تشخیص فرمت، نه مقدار.
                if len(payload) >= 9:
                    ns_len = struct.unpack(">I", payload[5:9])[0]
                    if 0 < ns_len <= 32 and len(payload) >= 9 + ns_len:
                        self.first_binary_layout = {
                            "type": payload[0],
                            "timestamp_ms": struct.unpack(
                                ">I", payload[1:5])[0],
                            "ns_id": payload[9:9 + ns_len].decode(
                                "ascii", errors="replace"),
                            "ns_id_len": ns_len}
            self.f.write(struct.pack(">I", len(payload)))
            self.f.write(payload)
            self.n_binary += 1
            self.bytes_binary += len(payload)
            # زمان آخرین باینری (هر اتصال جدا؛ حلقه ضبط
            # بیشینه دو اتصال را می‌گیرد).
            self.last_binary_at = time.time()
        elif kind == "text":
            text = payload.decode("utf-8", errors="replace")
            # فریم متنی کامل نوشته می‌شود، تا 64 KiB؛ بریدن
            # در 2000 کاراکتر  فریم 5739 بایتی loginHandler را
            # به یک خط JSON نامعتبر تبدیل کرده بود و تشخیص بعدی را
            # کور می‌کرد. اگر فریمی بزرگ‌تر از سقف بود، متن کاملش در
            # یک فایل overflow جدا ذخیره می‌شود و در text.jsonl فقط
            # یک خط JSON معتبر با ارجاع به آن فایل می‌آید — پس هیچ
            # خطی وسط JSON بریده نمی‌شود.
            if len(text) > TEXT_FRAME_LOG_MAX_BYTES:
                self.text_frames_truncated += 1
                _ovf = (f"{self.stem}.text-overflow-"
                        f"{self.text_frames_truncated}.json")
                try:
                    with open(_ovf, "w", encoding="utf-8") as _of:
                        _of.write(redact_text(text))
                    self.text_overflow_files.append(_ovf)
                except Exception:
                    pass
                self.tf.write(json.dumps(
                    {"_overflow": True,
                     "file": os.path.basename(_ovf),
                     "size_bytes": len(payload),
                     "preview": redact_text(text[:200])},
                    ensure_ascii=False) + "\n")
            else:
                self.tf.write(redact_text(text) + "\n")
            self.tf.flush()
            self.n_text += 1
            summ = summarize_text_frame(text)
            summ["size_bytes"] = len(payload)
            self.text_summaries.append(summ)
            if summ.get("is_idle_timeout"):
                self.idle_timeout = True
            if summ.get("is_connect_success"):
                self.handshake_accepted = True
            if summ.get("is_connect_error") and self.connect_rejected is None:
                self.connect_rejected = {
                    "code": summ.get("connect_code"),
                    "description": redact_text(
                        summ.get("connect_description") or ""),
                    "seconds_after_start": round(
                        time.time() - self.started_at, 3)}
            if summ.get("is_accepted"):
                self.gateway_accepted = True
            if self.playback_driver is not None:
                self.playback_driver.on_text(text)
            if summ.get("is_heartbeat"):
                self.heartbeats_received += 1
            if summ.get("is_on_responder_success"):
                self.onresponder_success_received += 1

    def close(self):
        try:
            self.f.close()
        except Exception:
            pass
        try:
            self.tf.close()
        except Exception:
            pass

    def summary(self):
        return {
            "frames_file": self.frames_path,
            "text_file": self.text_path,
            "binary_frames": self.n_binary,
            "binary_bytes": self.bytes_binary,
            "text_frames": self.n_text,
            "text_frames_truncated_over_64kib": self.text_frames_truncated,
            "text_frame_log_max_bytes": TEXT_FRAME_LOG_MAX_BYTES,
            "text_overflow_files": self.text_overflow_files,
            "first_binary_16_hex": self.first_binary_hex,
            "first_binary_layout": self.first_binary_layout,
            "binary_by_ns": self.binary_by_ns,
            "binary_types": self.binary_types,
            "playback": (self.playback_driver.summary()
                         if self.playback_driver is not None else {}),
            "text_frame_summaries": self.text_summaries,
            "idle_timeout": self.idle_timeout,
            "handshake_accepted": self.handshake_accepted,
            "connect_rejected": self.connect_rejected,
            "gateway_accepted": self.gateway_accepted,
            "close_info": self.close_info,
            "keepalive": {
                "getstats_sent": self.getstats_sent,
                "heartbeats_received": self.heartbeats_received,
                "onresponder_success_received":
                    self.onresponder_success_received,
                "first_getstats_after_connect_success":
                    self.keepalive_first_after_success,
                "waited_for_connect_success":
                    self.keepalive_waited_for_success,
            },
        }


def read_frame_payloads(frames_path):
    """فایل .frames.bin را می‌خواند و لیست payloadها را برمی‌گرداند."""
    payloads = []
    with open(frames_path, "rb") as f:
        data = f.read()
    off = 0
    while off + 4 <= len(data):
        (ln,) = struct.unpack(">I", data[off:off + 4])
        off += 4
        if ln > len(data) - off or ln > 128 * 1024 * 1024:
            break
        payloads.append(data[off:off + ln])
        off += ln
    return payloads


def _probe_media_json(path):
    """ffprobe یک فایل و برگرداندن JSON پارس‌شده؛ اگر نشد None."""
    ffprobe = tool_path("ffprobe")
    if not ffprobe:
        return None
    try:
        r = subprocess.run(
            [ffprobe, "-v", "error", "-show_entries",
             "stream=codec_type,codec_name,profile,level,pix_fmt,"
             "width,height,duration,"
             "avg_frame_rate,r_frame_rate,sample_rate,channels",
             "-show_entries", "format=duration",
             "-of", "json", str(path)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60, **_no_window_kwargs())
        if r.returncode != 0:
            return None
        return json.loads(r.stdout or "{}")
    except Exception:
        return None


def _ffprobe_duration(probe):
    """مدت یک فایل از روی JSON ffprobe (ثانیه)؛ اگر نبود None."""
    if not probe:
        return None
    try:
        fmt = probe.get("format") or {}
        if fmt.get("duration"):
            return float(fmt["duration"])
    except (TypeError, ValueError):
        pass
    for s in probe.get("streams", []):
        try:
            if s.get("duration"):
                return float(s["duration"])
        except (TypeError, ValueError):
            continue
    return None


# ---------------------------------------------------------------------------
# انتخاب رمزگذار ویدیو: GPU اگر واقعاً کار کند، وگرنه CPU
#
# قرارداد خروجی روی همهٔ مسیرها یکی است و عمداً سازگارترین انتخاب
# ممکن است: H.264 High profile، ‏yuv420p هشت‌بیتی، AAC-LC استریو
# 44100Hz، ‏MP4 با +faststart. HEVC/VP9/AV1 سازگاری کمتری دارند و
# استفاده نمی‌شوند. تشخیص GPU سه شرط دارد: نام رمزگذار در
# ffmpeg -encoders باشد، دستگاهش روی سیستم باشد، و یک encode آزمایشی
# چندفریمی واقعاً موفق شود؛ هرکدام نباشد، libx264 با preset
# veryfast و CRF 20 (متن اسلاید خوانا بماند) fallback است.
# ---------------------------------------------------------------------------
_ENCODER_MODE = ["auto"]
_ENCODER_CACHE = {}


def set_encoder_mode(mode):
    _mode = str(mode or "auto").lower()
    if _mode not in ("auto", "gpu", "cpu"):
        _mode = "auto"
    _ENCODER_MODE[0] = _mode
    return _mode


def parse_ffmpeg_encoders(text):
    _names = set()
    for _line in str(text or "").splitlines():
        _m = re.match(r"^\s*[A-Z.]{6}\s+(\S+)\s", _line)
        if _m:
            _names.add(_m.group(1))
    return _names


def _ffmpeg_encoder_names(runner=None):
    _ffmpeg = tool_path("ffmpeg")
    if not _ffmpeg:
        return set()
    _run = runner or subprocess.run
    try:
        _r = _run([_ffmpeg, "-hide_banner", "-encoders"],
                  capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30, **_no_window_kwargs(_run))
        return parse_ffmpeg_encoders(
            (_r.stdout or "") + "\n" + (_r.stderr or ""))
    except Exception:
        return set()


def _gpu_device_candidates(name, exists=None, glob_fn=None):
    _exists = exists or os.path.exists
    _glob = glob_fn or glob.glob
    if name in ("h264_vaapi", "h264_qsv"):
        try:
            _devs = sorted(_glob("/dev/dri/renderD*"))
        except Exception:
            _devs = []
        return [_d for _d in _devs if _exists(_d)]
    if name == "h264_nvenc":
        return [_d for _d in ("/dev/nvidia0", "/dev/nvidiactl")
                if _exists(_d)]
    if name == "h264_amf":
        # AMF ‏(AMD، به‌خصوص ویندوز) گره دستگاه لینوکسی
        # ندارد؛ روی ویندوز اصلاً /dev نیست. دروازهٔ واقعی همان
        # encode آزمایشی است: اگر ران‌تایم AMF یا کارت AMD نباشد،
        # تست شکست می‌خورد و زنجیره جلو می‌رود.
        return ["amf"]
    return []


def encoder_test_command(name, device=None, ffmpeg="ffmpeg"):
    _base = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error"]
    _src = ["-f", "lavfi", "-i",
            "color=c=black:s=1280x720:r=10:d=0.3"]
    if name == "h264_vaapi":
        return (_base + ["-vaapi_device", str(device)] + _src
                + ["-vf", "format=nv12,hwupload",
                   "-c:v", "h264_vaapi", "-profile:v", "high",
                   "-qp", "20", "-f", "null", "-"])
    if name == "h264_qsv":
        return (_base + ["-init_hw_device", "qsv=hw",
                         "-filter_hw_device", "hw"] + _src
                + ["-vf", "format=nv12,hwupload=extra_hw_frames=64",
                   "-c:v", "h264_qsv", "-profile:v", "high",
                   "-global_quality", "20", "-f", "null", "-"])
    if name == "h264_nvenc":
        return (_base + _src
                + ["-c:v", "h264_nvenc", "-profile:v", "high",
                   "-preset", "p4", "-rc", "vbr", "-cq", "20",
                   "-b:v", "0", "-pix_fmt", "yuv420p",
                   "-f", "null", "-"])
    if name == "h264_amf":
        return (_base + _src
                + ["-vf", "format=nv12",
                   "-c:v", "h264_amf", "-profile:v", "high",
                   "-quality", "balanced", "-rc", "cqp",
                   "-qp_i", "20", "-qp_p", "20",
                   "-f", "null", "-"])
    return (_base + _src
            + ["-c:v", "libx264", "-profile:v", "high",
               "-preset", "veryfast", "-crf", "20",
               "-pix_fmt", "yuv420p", "-f", "null", "-"])


def _run_encoder_test(name, device=None, runner=None):
    _ffmpeg = tool_path("ffmpeg") or "ffmpeg"
    _run = runner or subprocess.run
    try:
        _r = _run(encoder_test_command(name, device, _ffmpeg),
                  capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30, **_no_window_kwargs(_run))
        return _r.returncode == 0
    except Exception:
        return False


def select_video_encoder(mode=None, encoder_names=None, exists=None,
                         glob_fn=None, test_runner=None,
                         use_cache=True):
    """رمزگذار ویدیو را انتخاب می‌کند؛ dict برمی‌گرداند.

    ترتیب GPU: NVENC، بعد VAAPI (اینتل/AMD لینوکس)، بعد QSV،
    بعد AMF ‏(AMD، به‌خصوص ویندوز؛ اجرای قبلی). مک/VideoToolbox طبق
    گفتهٔ حسین فعلاً اضافه نمی‌شود. روی T480 حسین، VAAPI روی
    render node اینتل انتظار می‌رود. نتیجه در هر اجرا cache
    می‌شود تا تست آزمایشی تکرار نشود."""
    _mode = str(mode or _ENCODER_MODE[0] or "auto").lower()
    if _mode not in ("auto", "gpu", "cpu"):
        _mode = "auto"
    _real = (encoder_names is None and exists is None
             and glob_fn is None and test_runner is None)
    if use_cache and _real and _mode in _ENCODER_CACHE:
        return dict(_ENCODER_CACHE[_mode])
    if _mode == "cpu":
        _choice = {"name": "libx264", "device": None, "mode": _mode,
                   "gpu": False, "tested": [],
                   "reason": "حالت CPU انتخاب شده است"}
    else:
        _names = (set(encoder_names) if encoder_names is not None
                  else _ffmpeg_encoder_names())
        _tested = []
        _choice = None
        for _name in ("h264_nvenc", "h264_vaapi", "h264_qsv",
                      "h264_amf"):
            if _name not in _names:
                _tested.append({"name": _name, "device": None,
                                "ok": False,
                                "reason": "در ffmpeg نیست"})
                continue
            _devs = _gpu_device_candidates(
                _name, exists=exists, glob_fn=glob_fn)
            if not _devs:
                _tested.append({"name": _name, "device": None,
                                "ok": False,
                                "reason": "دستگاه GPU پیدا نشد"})
                continue
            for _dev in _devs:
                _ok = _run_encoder_test(_name, _dev,
                                        runner=test_runner)
                _tested.append({
                    "name": _name, "device": _dev, "ok": bool(_ok),
                    "reason": ("تست encode موفق بود" if _ok
                               else "تست encode ناموفق بود")})
                if _ok:
                    _choice = {"name": _name, "device": _dev,
                               "mode": _mode, "gpu": True,
                               "tested": _tested,
                               "reason": "GPU با تست واقعی تأیید شد"}
                    break
            if _choice is not None:
                break
        if _choice is None:
            _choice = {"name": "libx264", "device": None,
                       "mode": _mode, "gpu": False,
                       "tested": _tested,
                       "reason": ("GPU قابل استفاده‌ای پیدا نشد؛ "
                                  "CPU استفاده می‌شود")}
    if use_cache and _real:
        _ENCODER_CACHE[_mode] = dict(_choice)
    return _choice


def current_video_encoder():
    return select_video_encoder()


def video_encoder_global_args(choice):
    _name = (choice or {}).get("name")
    if _name == "h264_vaapi":
        return ["-vaapi_device",
                str((choice or {}).get("device")
                    or "/dev/dri/renderD128")]
    if _name == "h264_qsv":
        return ["-init_hw_device", "qsv=hw",
                "-filter_hw_device", "hw"]
    return []


def video_encoder_args(choice):
    """آرگومان‌های رمزگذار؛ همه H.264 High و 8-bit 4:2:0."""
    _name = (choice or {}).get("name") or "libx264"
    # کیفیت: اسلاید تقریباً ثابت است؛ QP/CQ ۲۷ روی GPU و
    # CRF ۲۳ روی CPU تقریباً کیفیت بصری CRF20-23 می‌دهد بدون
    # فایل غول‌پیکر (QP20 روی VAAPI برای ۶۷ دقیقه ۱۸۱MB شد).
    if _name == "h264_vaapi":
        return ["-c:v", "h264_vaapi", "-profile:v", "high",
                "-qp", "27"]
    if _name == "h264_qsv":
        return ["-c:v", "h264_qsv", "-profile:v", "high",
                "-preset", "veryfast", "-global_quality", "27"]
    if _name == "h264_nvenc":
        return ["-c:v", "h264_nvenc", "-profile:v", "high",
                "-preset", "p4", "-rc", "vbr", "-cq", "27",
                "-b:v", "0", "-pix_fmt", "yuv420p"]
    if _name == "h264_amf":
        # ورودی nv12 است (video_format_filter)؛ خروجی H.264 High
        # ‏4:2:0 هشت‌بیتی و ffprobe بررسی‌اش می‌کند.
        return ["-c:v", "h264_amf", "-profile:v", "high",
                "-quality", "balanced", "-rc", "cqp",
                "-qp_i", "27", "-qp_p", "27"]
    return ["-c:v", "libx264", "-profile:v", "high",
            "-preset", "veryfast", "-crf", "23",
            "-pix_fmt", "yuv420p"]


def audio_encoder_args():
    """AAC-LC استریو 44100Hz روی همهٔ مسیرهای خروجی."""
    return ["-c:a", "aac", "-profile:a", "aac_low",
            "-ar", "44100", "-ac", "2"]


def video_format_filter(choice):
    _name = (choice or {}).get("name")
    if _name == "h264_qsv":
        return "format=nv12,hwupload=extra_hw_frames=64"
    if _name == "h264_vaapi":
        return "format=nv12,hwupload"
    if _name == "h264_amf":
        return "format=nv12"
    return "format=yuv420p"


def _ffmpeg_progress_fraction(line, total_seconds):
    if not total_seconds or float(total_seconds) <= 0:
        return None
    _line = str(line or "").strip()
    _seconds = None
    if _line.startswith(("out_time_us=", "out_time_ms=")):
        try:
            _seconds = float(_line.split("=", 1)[1]) / 1000000.0
        except (TypeError, ValueError):
            return None
    elif _line.startswith("out_time="):
        _val = _line.split("=", 1)[1].strip()
        try:
            _h, _m, _sec = _val.split(":")
            _seconds = int(_h) * 3600 + int(_m) * 60 + float(_sec)
        except Exception:
            return None
    if _seconds is None:
        return None
    return max(0.0, min(1.0, _seconds / float(total_seconds)))


# خط‌های ماشینی -progress ffmpeg (کلید=مقدار) برای نوار ساخت
# پارس می‌شوند و خام در لاگ نمی‌آیند.
_FFMPEG_PROGRESS_KEYS = frozenset([
    "frame", "fps", "bitrate", "total_size", "out_time_us",
    "out_time_ms", "out_time", "dup_frames", "drop_frames",
    "speed", "progress"])


def _is_ffmpeg_progress_line(line):
    _line = str(line or "").strip()
    if "=" not in _line:
        return False
    _key = _line.split("=", 1)[0].strip()
    return (_key in _FFMPEG_PROGRESS_KEYS
            or _key.startswith("stream_"))


# هشدارهای پرتکرار ffmpeg: فقط اولی در لاگ می‌آید و بقیه شمرده
# و در پایان خلاصه می‌شوند تا لاگ پر از اسپم نشود.
_FFMPEG_REPETITIVE_PHRASES = (
    "Past duration", "non-monotonic DTS",
    "deprecated pixel format", "Changing audio frame size",
    "Queue input is backward", "invalid dropping",
    "Application provided invalid", "Estimating duration from bitrate",
    "frame duplication", "More than 1000 frames duplicated")

_FFMPEG_LOG_MAX_LINES = 500


class _FfmpegLogFilter:
    """پالایهٔ لاگ زندهٔ ffmpeg: خط معنادار (ورودی/خروجی/نگاشت
    استریم/هشدار/خطا/خلاصهٔ پایانی) همان لحظه با برچسب زمان در
    لاگ می‌نشیند؛ خط تکراری و هشدار پرتکرار سرکوب و شمرده
    می‌شود؛ خط خطا حتی بعد از سقف هم می‌آید."""

    def __init__(self):
        self._seen = set()
        self._logged = 0
        self.suppressed = 0

    def feed(self, line):
        _line = str(line or "").strip()
        if not _line or _is_ffmpeg_progress_line(_line):
            return
        if _line.startswith("frame=") and "fps=" in _line:
            return  # خط آمار لحظه‌ای، نه لاگ معنادار
        _key = _line
        for _phrase in _FFMPEG_REPETITIVE_PHRASES:
            if _phrase in _line:
                _key = "phrase:" + _phrase
                break
        _is_error = any(_w in _line.lower() for _w in (
            "error", "failed", "invalid argument",
            "no such file", "permission denied",
            "conversion failed"))
        if _key in self._seen:
            self.suppressed += 1
            return
        if self._logged >= _FFMPEG_LOG_MAX_LINES and not _is_error:
            self.suppressed += 1
            return
        self._seen.add(_key)
        self._logged += 1
        log("ffmpeg: " + _line)

    def finish(self):
        if self.suppressed:
            log("ffmpeg: %d خط تکراری/اضافی دیگر نمایش داده نشد."
                % self.suppressed)
            self.suppressed = 0


def _run_ffmpeg(argv, timeout=1800, global_args=None,
                progress_total_seconds=None, progress_callback=None,
                log_output=False):
    """اجرای ffmpeg؛ با progress_callback، خروجی -progress خوانده
    می‌شود و کسر پیشرفت (۰ تا ۱) بر اساس مدت تایم‌لاین صدا زده
    می‌شود. با log_output، لاگ ffmpeg (سطح info) زنده و خط‌به‌خط
    با برچسب زمان در لاگ برنامه می‌نشیند تا در رابط گرافیکی و
    ترمینال همان لحظه دیده شود؛ خط‌های ماشینی -progress خام
    لاگ نمی‌شوند. خواندن در همین نخ با select است و لولهٔ ffmpeg
    هیچ‌وقت پر و مسدود نمی‌ماند. CompletedProcess برمی‌گرداند
    (stderr جمع‌شده؛ خط‌های خطا قبل از برگشت در لاگ آمده‌اند)."""
    ffmpeg = tool_path("ffmpeg")
    if not ffmpeg:
        raise FileNotFoundError("ffmpeg not installed")
    _global = [str(a) for a in (global_args or [])]
    _argv = [str(a) for a in argv]
    if progress_callback is None and not log_output:
        return subprocess.run(
            [ffmpeg, "-y", "-v", "error"] + _global + _argv,
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout, **_no_window_kwargs())
    _level = "info" if log_output else "error"
    _cmd = ([ffmpeg, "-y", "-hide_banner", "-v", _level, "-nostats",
             "-progress", "pipe:1"] + _global + _argv)
    _log_filter = _FfmpegLogFilter() if log_output else None
    _proc = subprocess.Popen(
        _cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, **_no_window_kwargs())
    _deadline = time.time() + float(timeout)
    _chunks = queue.Queue()
    def _reader():
        try:
            while True:
                _c = os.read(_proc.stdout.fileno(), 65536)
                if not _c:
                    break
                _chunks.put(_c)
        except Exception:
            pass
        _chunks.put(None)
    threading.Thread(target=_reader, daemon=True).start()
    _buf = b""
    _stderr_lines = []
    try:
        while True:
            if _proc.poll() is not None:
                _chunk = _proc.stdout.read() if _proc.stdout else b""
                if _chunk:
                    _buf += _chunk
                break
            _remain = _deadline - time.time()
            if _remain <= 0:
                _proc.kill()
                raise subprocess.TimeoutExpired(_cmd, timeout)
            try:
                _chunk = _chunks.get(timeout=min(1.0, _remain))
            except queue.Empty:
                continue
            if _chunk is None:
                break
            if not _chunk:
                break
            _buf += _chunk.replace(b"\r", b"\n")
            while b"\n" in _buf:
                _raw, _buf = _buf.split(b"\n", 1)
                _line = _raw.decode("utf-8", errors="replace").strip()
                _frac = _ffmpeg_progress_fraction(
                    _line, progress_total_seconds)
                if _frac is not None:
                    if progress_callback is not None:
                        try:
                            progress_callback(_frac)
                        except Exception:
                            pass
                elif not _is_ffmpeg_progress_line(_line) and _line:
                    _stderr_lines.append(_line)
                    if _log_filter is not None:
                        _log_filter.feed(_line)
        _proc.wait(timeout=max(1.0, _deadline - time.time()))
    except Exception:
        try:
            _proc.kill()
        except Exception:
            pass
        raise
    if _buf:
        _line = _buf.decode("utf-8", errors="replace").strip()
        _frac = _ffmpeg_progress_fraction(_line, progress_total_seconds)
        if _frac is not None:
            if progress_callback is not None:
                try:
                    progress_callback(_frac)
                except Exception:
                    pass
        elif not _is_ffmpeg_progress_line(_line) and _line:
            _stderr_lines.append(_line)
            if _log_filter is not None:
                _log_filter.feed(_line)
    if _log_filter is not None:
        _log_filter.finish()
    return subprocess.CompletedProcess(
        _cmd, _proc.returncode, stdout="",
        stderr="\n".join(_stderr_lines))


def _file_size(path):
    try:
        return os.path.getsize(path) if path and os.path.exists(path) else 0
    except OSError:
        return 0


def _parse_fps(rate):
    """پارس نرخ‌فریم ffprobe مثل "10/1" به float؛ اگر نامعتبر بود None."""
    if not rate:
        return None
    try:
        if "/" in str(rate):
            num, den = str(rate).split("/", 1)
            v = float(num) / float(den)
        else:
            v = float(rate)
    except (TypeError, ValueError, ZeroDivisionError):
        return None
    if v <= 0 or v > 120:
        return None
    return v


def _fmt_num(value):
    """فرمت عدد برای ffmpeg (بدون نماد علمی)."""
    return ("%.3f" % float(value)).rstrip("0").rstrip(".") or "0"


def _ffprobe_media_info(path):
    """اطلاعات ترک‌های یک فایل مدیا از روی ffprobe.

    برمی‌گرداند dict با ok / streams / duration_seconds /
    video_duration_seconds / audio_duration_seconds / has_audio /
    has_video. وقتی ffprobe شکست بخورد یا استریمی نباشد ok=False."""
    out = {
        "ok": False,
        "streams": [],
        "duration_seconds": None,
        "video_duration_seconds": None,
        "audio_duration_seconds": None,
        "has_audio": False,
        "has_video": False,
    }
    probe = _probe_media_json(path)
    if probe is None:
        return out
    streams = probe.get("streams", [])
    if not streams:
        return out
    out["streams"] = streams
    out["ok"] = True
    out["duration_seconds"] = _ffprobe_duration(probe)
    for s in streams:
        d = None
        try:
            d = float(s.get("duration")) if s.get("duration") else None
        except (TypeError, ValueError):
            d = None
        if s.get("codec_type") == "video":
            out["has_video"] = True
            if d is not None:
                out["video_duration_seconds"] = d
        elif s.get("codec_type") == "audio":
            out["has_audio"] = True
            if d is not None:
                out["audio_duration_seconds"] = d
    if out["video_duration_seconds"] is None and out["has_video"]:
        out["video_duration_seconds"] = out["duration_seconds"]
    if out["audio_duration_seconds"] is None and out["has_audio"]:
        out["audio_duration_seconds"] = out["duration_seconds"]
    return out


def _video_normalize_filter(width, height, choice=None):
    """فیلتر نرمال‌سازی ویدیو برای MP4 سازگار با VLC:
    ویدیوی VP6 اسکرین‌شیر 1920x1088 است (غیراستاندارد)؛ ۸ خط
    پایین بریده می‌شود تا 1920x1080 شود. بقیه ابعاد دست‌نخورده
    می‌مانند؛ yuv420p همیشه اجباری است (libx264 High). اگر ابعادی
    نبود، فقط format برمی‌گردد."""
    try:
        _w = int(width or 0)
        _h = int(height or 0)
    except (TypeError, ValueError):
        _w, _h = 0, 0
    _fmt = video_format_filter(choice)
    if _w and _h == 1088:
        return "crop=%d:1080:0:0,%s" % (_w, _fmt)
    return _fmt


def _fill_output_codec(out, mp4_path):
    """کدک/ابعاد فایل MP4 خروجی را (نه FLV منبع) در dict
    گزارش می‌نویسد: video_codec_name/audio_codec_name یعنی کدک
    خروجی (مثلاً h264/AAC) و output_video_width/height/fps و
    output_audio_sample_rate/channels. کدک منبع FLV در
    source_video_codec_name/source_audio_codec_name می‌ماند.
    اگر ffprobe خروجی را نخواند، چیزی عوض نمی‌شود."""
    _probe = _probe_media_json(mp4_path) or {}
    for _s in _probe.get("streams", []):
        if _s.get("codec_type") == "video":
            out["video_codec_name"] = _s.get("codec_name")
            try:
                out["output_video_width"] = int(_s.get("width") or 0)
            except (TypeError, ValueError):
                pass
            try:
                out["output_video_height"] = int(_s.get("height") or 0)
            except (TypeError, ValueError):
                pass
            out["output_video_fps"] = _parse_fps(
                _s.get("avg_frame_rate") or _s.get("r_frame_rate"))
            out["output_video_profile"] = _s.get("profile")
            try:
                out["output_video_level"] = int(_s.get("level") or 0) \
                    or None
            except (TypeError, ValueError):
                pass
            out["output_video_pix_fmt"] = _s.get("pix_fmt")
        elif _s.get("codec_type") == "audio":
            out["audio_codec_name"] = _s.get("codec_name")
            out["output_audio_profile"] = _s.get("profile")
            try:
                out["output_audio_sample_rate"] = int(
                    _s.get("sample_rate") or 0) or None
            except (TypeError, ValueError):
                pass
            try:
                out["output_audio_channels"] = int(
                    _s.get("channels") or 0) or None
            except (TypeError, ValueError):
                pass


def _probe_and_convert(flv_path, mp4_path, convert=True,
                       encoder_choice=None):
    """ffprobe + ffmpeg re-encode؛ برای یک FLV. برمی‌گرداند
    dict با ok / ffprobe / mode / stderrها.

    هیچ‌وقت stream copy نیست: ویدیوی VP6 (و صدای
    Nellymoser) اگر با copy داخل MP4 بروند، VLC نمی‌تواند بازشان
    کند («codec not supported»، فقط صدا پخش می‌شود) ولی mpv چون
    ffmpeg-محور است بازشان می‌کند (گزارش واقعی حسین، ۲۰۲۶-۱۲-۲۶).
    پس همیشه re-encode به libx264 + AAC، با نرمال‌سازی VLC
    (1920x1080، yuv420p، AAC با 44100 Hz استریو).

    اگر تبدیل ترکیبی (صدا+ویدیو) شکست، جداگانه تلاش
    «فقط صدا» و «فقط ویدیو» هم می‌شود تا کاربر هیچ‌وقت با دست
    خالی نماند (وقتی صدا قابل رمزگشایی است). موفقیت جزئی یعنی
    ok=True روی خروجی جایگزین ولی combined_ok=False و
    audio_ok=True؛ مسیر فایل جایگزین در mp4_path می‌آید.
    خروجی همچنین ابعاد/نرخ‌فریم ویدیو، نرخ‌نمونه‌برداری صدا
    و «video_decodable» را می‌دهد (برای ساخت تایم‌لاین نهایی):
    ویدیویی که ffprobe آن را بدون codec_name یا با ابعاد ۰×۰ ببیند،
    غیرقابل رمزگشایی است (همان وضعیتی که در اجرای واقعی mohasebat
    رخ داد)."""
    out = {"ok": False, "flv_path": flv_path,
           "flv_bytes": _file_size(flv_path),
           "mp4_path": mp4_path, "mp4_bytes": 0,
           "ffmpeg_mode": None, "duration_seconds": None,
           "combined_ok": False, "audio_ok": False,
           "audio_mp4_path": None, "audio_mp4_bytes": 0,
           "audio_duration_seconds": None,
           "video_ok": False, "video_mp4_path": None,
           "video_mp4_bytes": 0, "video_duration_seconds": None,
           "has_audio": False, "has_video": False,
           "video_decodable": False, "video_width": 0,
           "video_height": 0, "video_fps": None,
           "audio_sample_rate": None, "audio_channels": None,
           "video_codec_name": None, "audio_codec_name": None,
           "source_video_codec_name": None,
           "source_audio_codec_name": None,
           "output_video_width": 0, "output_video_height": 0,
           "output_video_fps": None, "output_video_profile": None,
           "output_video_level": None, "output_video_pix_fmt": None,
           "output_audio_sample_rate": None,
           "output_audio_channels": None,
           "output_audio_profile": None,
           "probe_only": False, "video_encoder": None}
    probe = _probe_media_json(flv_path)
    if probe is not None:
        try:
            out["ffprobe"] = redact_text(
                json.dumps(probe, ensure_ascii=False)[:2000])
        except Exception:
            pass
        streams = probe.get("streams", [])
        out["has_audio"] = any(s.get("codec_type") == "audio"
                               for s in streams)
        out["has_video"] = any(s.get("codec_type") == "video"
                               for s in streams)
        vstream = next((s for s in streams
                        if s.get("codec_type") == "video"), None)
        astream = next((s for s in streams
                        if s.get("codec_type") == "audio"), None)
        if vstream is not None:
            try:
                out["video_width"] = int(vstream.get("width") or 0)
                out["video_height"] = int(vstream.get("height") or 0)
            except (TypeError, ValueError):
                pass
            out["source_video_codec_name"] = vstream.get("codec_name")
            out["video_fps"] = _parse_fps(
                vstream.get("avg_frame_rate")
                or vstream.get("r_frame_rate"))
            # ویدیو فقط وقتی قابل رمزگشایی است که کدک شناخته‌شده و
            # ابعاد واقعی داشته باشد؛ وگرنه مثل mohasebat است
            # (codec_name ندارد، ابعاد ۰×۰).
            out["video_decodable"] = bool(
                vstream.get("codec_name")
                and out["video_width"] > 0 and out["video_height"] > 0)
        if astream is not None:
            out["source_audio_codec_name"] = astream.get("codec_name")
            try:
                out["audio_sample_rate"] = int(
                    astream.get("sample_rate") or 0) or None
            except (TypeError, ValueError):
                out["audio_sample_rate"] = None
            try:
                out["audio_channels"] = int(
                    astream.get("channels") or 0) or None
            except (TypeError, ValueError):
                out["audio_channels"] = None
        if not streams:
            out["reason"] = "FLV has no streams"
            return out
    else:
        out["ffprobe_error"] = "ffprobe failed on FLV"
    if not convert:
        # فقط probe: encode تشخیصی هر استریم حذف شد. قبلاً
        # برای هر استریم صدا یک MP4 جدا ساخته می‌شد (در اجرای حسین
        # ۷ encode) و بعد تایم‌لاین نهایی دوباره encode می‌کرد؛
        # حالا فقط یک encode نهایی هست و تبدیل جداگانه فقط اگر
        # تایم‌لاین شکست بخورد، برای بهترین استریم انجام می‌شود.
        out["probe_only"] = True
        out["reason"] = ("probe only; diagnostic per-stream encode "
                         "skipped ")
        return out
    if not tool_path("ffmpeg"):
        out["reason"] = "ffmpeg not installed; FLV saved, run ffmpeg manually"
        return out
    _choice = encoder_choice or current_video_encoder()
    out["video_encoder"] = _choice.get("name")
    # فقط re-encode (بدون stream copy): VP6/Nellymoser هرگز
    # با copy داخل MP4 نمی‌روند. نرمال‌سازی VLC: ویدیو libx264
    # High با yuv420p و برش 1088→1080، صدا AAC با 44100 Hz استریو.
    _argv = ["-i", flv_path]
    if out["has_video"]:
        _argv += ["-vf", _video_normalize_filter(
            out["video_width"], out["video_height"], _choice)]
        _argv += video_encoder_args(_choice)
    if out["has_audio"]:
        _argv += audio_encoder_args()
    _argv += ["-movflags", "+faststart", mp4_path]
    log("  بازسازی: %s -> %s (re-encode)..." % (flv_path, mp4_path))
    try:
        r = _run_ffmpeg(
            _argv, timeout=1800,
            global_args=video_encoder_global_args(_choice))
    except Exception as e:
        out["ffmpeg_error"] = redact_text(str(e))
        return out
    if r.returncode == 0 and _file_size(mp4_path) > 0:
        out.update({"ok": True, "combined_ok": True,
                    "mp4_bytes": _file_size(mp4_path),
                    "ffmpeg_mode": "re-encode"})
        info = _ffprobe_media_info(mp4_path)
        if info["ok"]:
            out["duration_seconds"] = info["duration_seconds"]
        # کدک گزارش‌شده، کدک فایل MP4 خروجی است، نه FLV
        # منبع (قبلاً video_codec_name از روی FLV می‌آمد و vp6f
        # نشان می‌داد، در حالی که خروجی h264 بود).
        _fill_output_codec(out, mp4_path)
        return out
    out["ffmpeg_reencode_stderr"] = redact_text(
        (r.stderr or "").strip()[:1000])
    log("  بازسازی: حالت re-encode شکست: %s"
        % ((r.stderr or "").strip().splitlines()[-1]
           if r.stderr else "ffmpeg error"))
    # --- اجرای قبلی fallback: فقط صدا / فقط ویدیو ---
    if out["has_audio"]:
        audio_mp4 = os.path.splitext(str(mp4_path))[0] + ".audio.mp4"
        log("  بازسازی: تبدیل ترکیبی نشد؛ تلاش فقط-صدا -> %s"
            % audio_mp4)
        try:
            r = _run_ffmpeg(["-i", flv_path, "-map", "0:a"]
                            + audio_encoder_args()
                            + ["-movflags", "+faststart", audio_mp4])
        except Exception as e:
            r = None
            out["ffmpeg_error"] = redact_text(str(e))
        if r is not None and r.returncode == 0 and _file_size(audio_mp4) > 0:
            out["audio_ok"] = True
            out["audio_mp4_path"] = audio_mp4
            out["audio_mp4_bytes"] = _file_size(audio_mp4)
            info = _ffprobe_media_info(audio_mp4)
            if info["ok"]:
                out["audio_duration_seconds"] = info["duration_seconds"]
            out["video_codec_name"] = None
            _fill_output_codec(out, audio_mp4)
            # اگر هیچ MP4 ترکیبی نداریم، خروجی اصلی همین فایل صوتی
            # است (موفقیت جزئی؛ mp4_path به آن اشاره می‌کند).
            if not out["combined_ok"]:
                out["mp4_path"] = audio_mp4
                out["mp4_bytes"] = out["audio_mp4_bytes"]
                out["ffmpeg_mode"] = "audio-only"
                out["duration_seconds"] = out["audio_duration_seconds"]
                out["ok"] = True
    if out["has_video"]:
        video_mp4 = os.path.splitext(str(mp4_path))[0] + ".video.mp4"
        log("  بازسازی: تلاش فقط-ویدیو -> %s" % video_mp4)
        try:
            r = _run_ffmpeg(
                ["-i", flv_path, "-map", "0:v", "-vf",
                 _video_normalize_filter(out["video_width"],
                                         out["video_height"], _choice)]
                + video_encoder_args(_choice)
                + ["-movflags", "+faststart", video_mp4],
                global_args=video_encoder_global_args(_choice))
        except Exception as e:
            r = None
            out["ffmpeg_error"] = redact_text(str(e))
        if r is not None and r.returncode == 0 and _file_size(video_mp4) > 0:
            out["video_ok"] = True
            out["video_mp4_path"] = video_mp4
            out["video_mp4_bytes"] = _file_size(video_mp4)
            info = _ffprobe_media_info(video_mp4)
            if info["ok"]:
                out["video_duration_seconds"] = info["duration_seconds"]
            out["audio_codec_name"] = None
            _fill_output_codec(out, video_mp4)
            if not out["combined_ok"] and not out["audio_ok"]:
                out["mp4_path"] = video_mp4
                out["mp4_bytes"] = out["video_mp4_bytes"]
                out["ffmpeg_mode"] = "video-only"
                out["duration_seconds"] = out["video_duration_seconds"]
                out["ok"] = True
    if not out["ok"]:
        out["reason"] = ("ffmpeg could not decode the reconstructed FLV "
                         "(combined, audio-only and video-only attempts "
                         "failed)")
    return out


def _mux_flv_pair(video_flv, audio_flv, out_mp4):
    """Mux ساده اجرای قبلی (fallback): ویدیو از FLV اسکرین‌شیر، صدا از
    FLV دوربین‌صدا. ویدیوی دوربین هرگز map نمی‌شود، پس نمی‌تواند در
    خروجی بیاید.
    همیشه re-encode (libx264 + AAC، نرمال‌سازی VLC):
    حالت copy حذف شد — VP6 اگر با copy داخل MP4 برود، VLC
    «codec not supported» می‌دهد و فقط صدا را پخش می‌کند (گزارش
    واقعی حسین، ۲۰۲۶-۱۲-۲۶؛ mpv چون ffmpeg-محور است بازش
    می‌کند). برمی‌گرداند dict با ok/mode/error."""
    out = {"ok": False, "mode": None, "mp4_path": str(out_mp4),
           "mp4_bytes": 0, "error": None}
    if not tool_path("ffmpeg"):
        out["error"] = "ffmpeg not installed"
        return out
    # ابعاد ویدیو برای برش 1088→1080 (اگر لازم بود).
    _vprobe = _probe_media_json(video_flv) or {}
    _vstream = next((s for s in _vprobe.get("streams", [])
                     if s.get("codec_type") == "video"), None)
    _vw = _vstream.get("width") if _vstream else None
    _vh = _vstream.get("height") if _vstream else None
    _choice = current_video_encoder()
    out["video_encoder"] = _choice.get("name")
    argv = (["-i", video_flv, "-i", audio_flv,
             "-map", "0:v", "-map", "1:a",
             "-vf", _video_normalize_filter(_vw, _vh, _choice)]
            + video_encoder_args(_choice)
            + audio_encoder_args()
            + ["-movflags", "+faststart", out_mp4])
    log("  ترکیب ساده: %s + %s -> %s (re-encode)..."
        % (video_flv, audio_flv, out_mp4))
    try:
        r = _run_ffmpeg(
            argv, global_args=video_encoder_global_args(_choice),
            log_output=True)
    except Exception as e:
        out["error"] = redact_text(str(e))
        return out
    if r.returncode == 0 and _file_size(out_mp4) > 0:
        out["ok"] = True
        out["mode"] = "re-encode"
        out["mp4_bytes"] = _file_size(out_mp4)
        return out
    out["error"] = ("simple mux failed (re-encode): %s"
                    % ((r.stderr or "").strip().splitlines()[-1]
                       if r.stderr else "ffmpeg error"))
    log("  ترکیب ساده (re-encode) شکست: %s" % out["error"])
    return out


def _build_timeline_mp4(video_segments, audio_segments, total_seconds,
                        out_mp4, width, height, fps, audio_rate,
                        audio_channels, filtergraph_path=None,
                        image_segments=None, encoder_choice=None,
                        progress_callback=None):
    """ساخت MP4 نهایی روی یک تایم‌لاین پیوسته .

    ترک ویدیو هرگز فاصله ندارد و هرگز از صدا کوتاه‌تر نیست:
      * ویدیوی پایه یک منبع سیاه (color) به مدت total_seconds است
        (همان ابعاد/نرخ‌فریم ویدیوی اسکرین‌شیر)؛
      * هر سگمنت قابل‌رمزگشایی اسکرین‌شیر با setpts به آفست مطلقش
        شیفت داده می‌شود و با overlay=enable='between(t,start,end)'
        روی پایه سیاه می‌نشیند — پس سیاه وقتی اسلاید آمد متوقف
        می‌شود و وقتی رفت دوباره برمی‌گردد؛
      * تصویرهای اسلاید (image_segments: {image_path, start,
        end}) هم همین‌طور روی پایه سیاه می‌نشینند، ولی زیر ویدیوی
        اسکرین‌شیر (اگر هر دو در یک لحظه باشند، ویدیوی زنده بالاتر
        است)؛ تصویر با scale+pad به ابعاد بوم می‌رسد تا نسبت تصویر
        حفظ شود؛
      * ترک صدا یک پایه سکوت (anullsrc) به مدت total_seconds است و
        هر سگمنت صدای cameraVoip با adelay به آفست مطلقش می‌رود و
        با amix (بدون نرمال‌سازی — سگمنت‌ها هم‌پوشانی ندارند، پس
        میکس فقط جای‌گذاری است) با آن ترکیب می‌شود؛
      * همه‌چیز یک فراخوانی ffmpeg با فیلترگراف اسکریپتی است، با
        یک بار re-encode (libx264 + AAC).
    خروجی نرمال‌سازی می‌شود (VLC): ویدیو 1920x1080
    (برش ۸ خط پایینِ 1088)، yuv420p، libx264 High؛ صدا AAC با
    44100 Hz استریو (منبع Nellymoser با 22050 Hz مونو است).
    video_segments/audio_segments لیستی از dict با کلیدهای flv_path /
    start (ثانیه، آفست مطلق تایم‌لاین) / end (ثانیه، پایان مطلق) /
    ns_id هستند. سگمنتی که FLV ندارد رد می‌شود. برمی‌گرداند dict با
    ok/mode/error/mp4_bytes/duration_seconds."""
    out = {"ok": False, "mode": None, "mp4_path": str(out_mp4),
           "mp4_bytes": 0, "duration_seconds": None, "error": None,
           "video_encoder": None}
    if total_seconds is None or total_seconds <= 0:
        out["error"] = "no timeline duration"
        return out
    if not audio_segments:
        out["error"] = "no audio segments"
        return out
    if not tool_path("ffmpeg"):
        out["error"] = "ffmpeg not installed"
        return out
    width = int(width or 0) or DEFAULT_BLACK_WIDTH
    height = int(height or 0) or DEFAULT_BLACK_HEIGHT
    fps = _parse_fps(fps) or DEFAULT_BLACK_FPS
    audio_rate = int(audio_rate or 0) or DEFAULT_AUDIO_RATE
    audio_channels = int(audio_channels or 0) or 1
    # نرمال‌سازی خروجی برای سازگاری با پلیرها (VLC):
    # ویدیوی VP6 اسکرین‌شیر 1920x1088 است (غیراستاندارد)؛ خروجی
    # 1920x1080 می‌شود (برش ۸ خط پایین) و صدا همیشه AAC با
    # 44100 Hz استریو (منبع Nellymoser با 22050 Hz مونو است).
    src_width, src_height = width, height
    if height == 1088:
        height = 1080
    audio_rate, audio_channels = 44100, 2
    channel_layout = "stereo"
    total = round(float(total_seconds), 3)
    # --- ورودی‌ها: ۰ = ویدیوی سیاه پایه، بعد سگمنت‌های ویدیو، بعد
    # پایه سکوت، بعد سگمنت‌های صدا ---
    inputs = [["-f", "lavfi", "-i",
               "color=c=black:s=%dx%d:r=%s:d=%s"
               % (width, height, _fmt_num(fps), _fmt_num(total))]]
    # ورودی‌های تصویر اسلاید: هر تصویر با -loop 1 به مدت
    # بازه‌اش تکرار می‌شود؛ end=None یعنی تا پایان کلاس.
    image_inputs = []
    for seg in (image_segments or []):
        if not seg.get("image_path"):
            continue
        try:
            _istart = max(0.0, float(seg.get("start") or 0.0))
            _iend = seg.get("end")
            _iend = float(total) if _iend is None else float(_iend)
        except (TypeError, ValueError):
            continue
        if _iend - _istart < 0.05:
            continue
        image_inputs.append((len(inputs), _istart,
                             min(_iend, float(total))))
        inputs.append(["-loop", "1", "-framerate", _fmt_num(fps),
                       "-t", _fmt_num(_iend - _istart),
                       "-i", str(seg["image_path"])])
    video_inputs = []
    for seg in video_segments:
        if not seg.get("flv_path"):
            continue
        video_inputs.append(len(inputs))
        inputs.append(["-i", str(seg["flv_path"])])
    audio_base_idx = len(inputs)
    inputs.append(["-f", "lavfi", "-i",
                   "anullsrc=r=%d:cl=%s:d=%s"
                   % (audio_rate, channel_layout, _fmt_num(total))])
    audio_inputs = []
    for seg in audio_segments:
        if not seg.get("flv_path"):
            continue
        audio_inputs.append(len(inputs))
        inputs.append(["-i", str(seg["flv_path"])])
    if not audio_inputs:
        out["error"] = "no usable audio inputs"
        return out
    # --- فیلترگراف ---
    graph = []
    prev = "0:v"
    chain = 0
    # اول تصویرهای اسلاید روی پایه سیاه می‌نشینند (زیر ویدیوی
    # اسکرین‌شیر)؛ scale+pad نسبت تصویر اسلاید را حفظ می‌کند.
    for k, (_idx, _start, _end) in enumerate(image_inputs):
        graph.append("[%d:v]scale=%d:%d:force_original_aspect_ratio="
                     "decrease,pad=%d:%d:(ow-iw)/2:(oh-ih)/2:black,"
                     "format=yuv420p,setpts=PTS-STARTPTS+%s/TB[img%d]"
                     % (_idx, width, height, width, height,
                        _fmt_num(_start), k))
        graph.append("[%s][img%d]overlay=enable='between(t,%s,%s)'"
                     "[ov%d]" % (prev, k, _fmt_num(_start),
                                 _fmt_num(_end), chain))
        prev = "ov%d" % chain
        chain += 1
    for k, seg in enumerate(video_segments):
        if k >= len(video_inputs):
            break
        idx = video_inputs[k]
        start = max(0.0, float(seg["start"]))
        end = max(start + 0.05, float(seg["end"]))
        if (width, height) != (src_width, src_height):
            graph.append("[%d:v]crop=%d:%d:0:0,setpts=PTS-STARTPTS+%s/TB"
                         "[vseg%d]"
                         % (idx, width, height, _fmt_num(start), k))
        else:
            graph.append("[%d:v]setpts=PTS-STARTPTS+%s/TB[vseg%d]"
                         % (idx, _fmt_num(start), k))
        graph.append("[%s][vseg%d]overlay=enable='between(t,%s,%s)'"
                     "[ov%d]" % (prev, k, _fmt_num(start),
                                 _fmt_num(end), chain))
        prev = "ov%d" % chain
        chain += 1
    _choice = encoder_choice or current_video_encoder()
    out["video_encoder"] = _choice.get("name")
    if _choice.get("name") in ("h264_vaapi", "h264_qsv",
                                "h264_amf"):
        # ورودی سخت‌افزاری nv12 است؛ بیت‌استریم خروجی H.264
        # ‏4:2:0 هشت‌بیتی (yuv420p) می‌شود و ffprobe بررسی‌اش می‌کند.
        # AMF ‏ آپلود سخت‌افزاری نمی‌خواهد؛ فقط nv12.
        if _choice.get("name") == "h264_amf":
            graph.append("[%s]format=nv12,fps=fps=%s[vout]"
                         % (prev, _fmt_num(fps)))
        else:
            _hw = ("hwupload=extra_hw_frames=64"
                   if _choice.get("name") == "h264_qsv"
                   else "hwupload")
            graph.append("[%s]format=nv12,fps=fps=%s,%s[vout]"
                         % (prev, _fmt_num(fps), _hw))
    else:
        graph.append("[%s]format=yuv420p,fps=fps=%s[vout]"
                     % (prev, _fmt_num(fps)))
    amix_inputs = ["%d:a" % audio_base_idx]
    for k, seg in enumerate(audio_segments):
        if k >= len(audio_inputs):
            break
        idx = audio_inputs[k]
        delay_ms = int(round(max(0.0, float(seg["start"])) * 1000))
        graph.append("[%d:a]asetpts=PTS-STARTPTS,adelay=%d:all=1[aseg%d]"
                     % (idx, delay_ms, k))
        amix_inputs.append("aseg%d" % k)
    graph.append("%samix=inputs=%d:duration=longest:normalize=0[aout]"
                 % ("".join("[%s]" % x for x in amix_inputs),
                    len(amix_inputs)))
    graph_text = ";\n".join(graph) + "\n"
    if filtergraph_path is None:
        filtergraph_path = (os.path.splitext(str(out_mp4))[0]
                            + ".filtergraph.txt")
    try:
        # فایل فیلترگراف فقط برای عیب‌یابی نگه داشته می‌شود؛ اگر
        # نوشته نشد، ساخت تایم‌لاین ادامه می‌یابد.
        with open(filtergraph_path, "w", encoding="utf-8") as _fg:
            _fg.write(graph_text)
    except OSError:
        pass
    argv = []
    for inp in inputs:
        argv.extend(inp)
    # توجه: ffmpeg 9 گزینه -filter_complex_script را ندارد (حذف
    # شده است) — گراف اینلاین با -filter_complex پاس داده می‌شود.
    argv.extend(["-filter_complex", graph_text,
                 "-map", "[vout]", "-map", "[aout]"]
                + video_encoder_args(_choice)
                + audio_encoder_args()
                + ["-movflags", "+faststart",
                   "-t", _fmt_num(total), str(out_mp4)])
    log("  تایم‌لاین نهایی: %d سگمنت ویدیو + %d تصویر اسلاید + "
        "%d سگمنت صدا روی مدت %.1f ثانیه (%dx%d@%s)..."
        % (len(video_inputs), len(image_inputs), len(audio_inputs),
           total, width, height, _fmt_num(fps)))
    def _timeline_progress(_frac):
        if progress_callback is not None:
            progress_callback(_frac)
        else:
            emit_build_progress(10.0 + 85.0 * float(_frac),
                                stage="build")
    try:
        r = _run_ffmpeg(
            argv, timeout=3600,
            global_args=video_encoder_global_args(_choice),
            progress_total_seconds=total,
            progress_callback=_timeline_progress,
            log_output=True)
    except Exception as e:
        out["error"] = "timeline ffmpeg error: %s" % redact_text(str(e))
        return out
    if r.returncode == 0 and _file_size(out_mp4) > 0:
        out["ok"] = True
        out["mode"] = "timeline"
        out["mp4_bytes"] = _file_size(out_mp4)
        info = _ffprobe_media_info(out_mp4)
        if info["ok"]:
            out["duration_seconds"] = info["duration_seconds"]
        return out
    out["error"] = ("timeline build failed: %s"
                    % ((r.stderr or "").strip().splitlines()[-1]
                       if r.stderr else "ffmpeg error"))
    log("  تایم‌لاین نهایی شکست: %s" % out["error"])
    return out


def reassemble_video_fragments(frames):
    """بازچیدمان فریم‌های ویدیویی تکه‌تکه (fragmented VP6).

    فرمت واقعی تکه‌ها (اثبات‌شده با decode اسلاید کاملاً خوانا از
    ضبط واقعی محاسبات، pp49pxlp3ev7):
      بدنه هر فرگمنت ویدیو (type 4) = [0x00][remaining][داده...]
      * بایت 0 همیشه 0x00 است؛
      * بایت 1 = تعداد فرگمنت‌های باقی‌مانده‌ی همین فریم بعد از
        این فرگمنت (در هر فریم دقیقاً یکی‌یکی کم می‌شود و به 0
        می‌رسد؛ فریم تک‌فرگمنتی remaining=0 دارد)؛
      * داده از بایت 2 شروع می‌شود؛ در اولین فرگمنت فریم، بایت 2
        همان بایت تگ FLV است (0x14 کی‌فریم / 0x24 اینترفریم) و در
        فرگمنت‌های بعدی ادامه‌ی مستقیم بیت‌استریم VP6 است.
    پس بازچیدمان = الحاق body[2:] فرگمنت‌های یک فریم به ترتیب
    رسیدن. اشتباه نسخه‌های قبل (اجرای قبلی و قبل‌تر) این بود که هدر را
    3 بایت فرض می‌کردند و body[3:] را می‌چسباندند — یعنی از هر
    فرگمنت یک بایت واقعی داده حذف می‌شد و بیت‌استریم VP6 از هم
    می‌پاشید (ffmpeg کدک را «none» و ابعاد را 0x0 می‌دید و ویدیوی
    نهایی سیاه می‌شد).
    ورودی: لیست فریم‌های parseشده‌ی یک nsId (مرتب‌شده بر اساس
    timestamp؛ مرتب‌سازی پایدار پایتون ترتیب رسیدن فرگمنت‌های
    هم‌timestamp را حفظ می‌کند — مهم است، چون چند فریم می‌توانند
    یک timestamp داشته باشند، مثل ویدیوی دوربین در ts=0).
    خروجی: (frames_out, stats)؛ frames_out همان فریم‌هاست با این
    تفاوت که فرگمنت‌های ویدیو با فریم کامل بازچیده‌شده (با
    timestamp فرگمنت اول گروه، در همان جای فریم اول) جایگزین
    شده‌اند. صدا (type 3) دست‌نخورده رد می‌شود — فریم‌های صدا
    بین فرگمنت‌های یک فریم ویدیو می‌آیند (cameraVoip صدا+ویدیو
    را در یک nsId دارد) و دنباله‌ی remaining را قطع نمی‌کنند.
    ویدیوی تکه‌نشده (بایت اول 0x14/0x24/0x13/0x23) هم دست‌نخورده
    رد می‌شود. فریم ناقص (دنباله‌ی remaining قطع شده، یعنی
    فرگمنتی گم شده) دور انداخته و در stats شمرده می‌شود."""
    out = []
    stats = {"fragmented_video_fragments": 0,
             "reassembled_video_frames": 0,
             "dropped_incomplete_video_frames": 0,
             "unfragmented_video_frames": 0}
    buf = None          # bytearray بدنه تگ FLV فریم در حال ساخت
    buf_ts = None       # timestamp فرگمنت اول گروه
    buf_ns = None
    buf_idx = None      # جای فریم در out (جای فرگمنت اول)
    expected = None     # remaining موردانتظار برای فرگمنت بعدی
    for f in frames:
        body = f["body"]
        ftype = f["type"]
        if ftype == 4 and len(body) >= 2 and body[0] == 0x00:
            # فرگمنت ویدیو (fragmented VP6).
            stats["fragmented_video_fragments"] += 1
            rem = body[1]
            chunk = body[2:]
            if buf is None:
                buf = bytearray(chunk)
                buf_ts = f["timestamp_ms"]
                buf_ns = f["ns_id"]
                buf_idx = len(out)
                expected = rem - 1
                if rem == 0:
                    out.insert(buf_idx, {"type": 4,
                                         "timestamp_ms": buf_ts,
                                         "ns_id": buf_ns,
                                         "body": bytes(buf)})
                    stats["reassembled_video_frames"] += 1
                    buf = None
                    expected = None
            elif rem == expected:
                buf += chunk
                expected -= 1
                if rem == 0:
                    out.insert(buf_idx, {"type": 4,
                                         "timestamp_ms": buf_ts,
                                         "ns_id": buf_ns,
                                         "body": bytes(buf)})
                    stats["reassembled_video_frames"] += 1
                    buf = None
                    expected = None
            else:
                # دنباله قطع شده (فرگمنت گم شده یا فریم جدید):
                # فریم ناقص قبلی دور انداخته می‌شود و با این
                # فرگمنت یک فریم تازه شروع می‌شود.
                stats["dropped_incomplete_video_frames"] += 1
                buf = bytearray(chunk)
                buf_ts = f["timestamp_ms"]
                buf_ns = f["ns_id"]
                buf_idx = len(out)
                expected = rem - 1
                if rem == 0:
                    out.insert(buf_idx, {"type": 4,
                                         "timestamp_ms": buf_ts,
                                         "ns_id": buf_ns,
                                         "body": bytes(buf)})
                    stats["reassembled_video_frames"] += 1
                    buf = None
                    expected = None
        else:
            # صدا یا ویدیوی تکه‌نشده: بافر ویدیو دست نمی‌خورد —
            # فریم‌های صدا بین فرگمنت‌های یک فریم ویدیو می‌آیند.
            if ftype == 4:
                if buf is not None:
                    # ویدیوی تکه‌نشده وسط یک فریم تکه‌تکه: فریم
                    # ناقص قبلی را دور بینداز.
                    stats["dropped_incomplete_video_frames"] += 1
                    buf = None
                    expected = None
                stats["unfragmented_video_frames"] += 1
            out.append(f)
    if buf is not None:
        stats["dropped_incomplete_video_frames"] += 1
    return out, stats


def _try_reconstruct_heuristic(payloads, flv_path, mp4_path):
    """بازسازی ابتکاری قدیمی (اجرای قبلی): payloadها را خام به هم می‌چسباند.
    فقط وقتی استفاده می‌شود که هیچ فریمی چیدمان PROTOCOL.md §5 را نداشته
    باشد — یعنی فرمت فریم‌ها چیز دیگری است."""
    joined = b"".join(payloads)
    if payloads[0][:3] == b"FLV":
        data, method = joined, "payloads already form an FLV stream"
    else:
        idx = joined.find(b"FLV")
        if idx >= 0:
            data, method = joined[idx:], f"FLV header found at offset {idx}"
        else:
            data, method = FLV_HEADER + joined, \
                "no FLV header found; FLV header prepended (heuristic)"
    with open(flv_path, "wb") as f:
        f.write(data)
    result = {"ok": False, "method": method, "flv_path": flv_path,
              "flv_bytes": len(data), "payload_count": len(payloads)}
    conv = _probe_and_convert(flv_path, mp4_path)
    result.update({k: v for k, v in conv.items()
                   if k not in ("flv_path", "flv_bytes")})
    if not result.get("ok") and "reason" not in result:
        result["reason"] = "ffmpeg could not decode the reconstructed FLV"
    return result


def merge_driver_slide_data(main, others):
    """دادهٔ اسلاید درایورهای سگمنت را در درایور control ادغام
    می‌کند: تغییر صفحه (تکراریِ زمان+صفحه حذف، ct معلوم بر
    نامعلوم ترجیح)، سگمنت محتوا، فعال‌سازی، ثبت pdfContent و
    شمارنده‌های تشخیصی. تابع خالص نسبت به شبکه؛ main را
    برمی‌گرداند."""
    if main is None:
        return main
    for _o in (others or []):
        if _o is None or _o is main:
            continue
        _seen = {(round(float(_c.get("time_ms") or 0), 1),
                  _c.get("page")): _c
                 for _c in (main.slide_changes or [])}
        for _c in (getattr(_o, "slide_changes", None) or []):
            _key = (round(float(_c.get("time_ms") or 0), 1),
                    _c.get("page"))
            _ex = _seen.get(_key)
            if _ex is None:
                _nc = dict(_c)
                main.slide_changes.append(_nc)
                _seen[_key] = _nc
            elif _ex.get("ct_id") is None and _c.get("ct_id") \
                    is not None:
                _ex["ct_id"] = _c["ct_id"]
        _seg_seen = {(x.get("kind"), x.get("name"), x.get("ctID"),
                      x.get("start_ms"))
                     for x in (main.slide_segments or [])}
        for _sg in (getattr(_o, "slide_segments", None) or []):
            _key = (_sg.get("kind"), _sg.get("name"),
                    _sg.get("ctID"), _sg.get("start_ms"))
            if _key in _seg_seen:
                for _ex in main.slide_segments:
                    if ((_ex.get("kind"), _ex.get("name"),
                         _ex.get("ctID"), _ex.get("start_ms"))
                            == _key):
                        for _f in ("download_url", "event_keys",
                                   "document_fields",
                                   "content_output_path",
                                   "playback_content_output_path",
                                   "end_ms"):
                            if not _ex.get(_f) and _sg.get(_f):
                                _ex[_f] = _sg[_f]
                        break
                continue
            main.slide_segments.append(dict(_sg))
            _seg_seen.add(_key)
        for _a in (getattr(_o, "content_activations", None)
                   or []):
            if not any(x.get("time_ms") == _a.get("time_ms")
                       and x.get("ct_id") == _a.get("ct_id")
                       and x.get("kind") == _a.get("kind")
                       and x.get("name") == _a.get("name")
                       for x in main.content_activations):
                main.content_activations.append(dict(_a))
        for _r in (getattr(_o, "pdf_so_registrations", None)
                   or []):
            if _r not in main.pdf_so_registrations:
                main.pdf_so_registrations.append(dict(_r))
        main.slide_events_parsed += int(
            getattr(_o, "slide_events_parsed", 0) or 0)
        main.slide_event_count += int(
            getattr(_o, "slide_event_count", 0) or 0)
        main.slide_event_streams |= set(
            getattr(_o, "slide_event_streams", None) or [])
        main.data_played_names_cum |= set(
            getattr(_o, "data_played_names_cum", None) or [])
        for _k, _v in (getattr(_o, "data_stream_results", None)
                       or {}).items():
            main.data_stream_results.setdefault(_k, _v)
        for _k, _v in (getattr(_o, "page_events_by_ct", None)
                       or {}).items():
            main.page_events_by_ct[_k] = \
                main.page_events_by_ct.get(_k, 0) + int(_v)
        main.page_events_unattributed += int(
            getattr(_o, "page_events_unattributed", 0) or 0)
        _mt = getattr(_o, "page_event_max_time_ms", None)
        if _mt is not None and (
                main.page_event_max_time_ms is None
                or _mt > main.page_event_max_time_ms):
            main.page_event_max_time_ms = _mt
        if main.slide_document is None:
            main.slide_document = getattr(_o, "slide_document",
                                          None)
    main.slide_changes.sort(key=lambda c: c.get("time_ms") or 0)
    return main


def build_slides_data(driver, data_streams_enabled=True, pdf_report=None,
                      active_timeline=None):
    """داده خط زمانی اسلایدها برای <stem>.slides.json، از وضعیت
    تجمعی درایور control: سند، سگمنت‌های محتوا، تغییرهای اسلاید
    (مرتب بر اساس زمان، بدون ردیف تکراری با همان زمان و صفحه)، و
    شمارش‌ها. اگر هیچ رویداد اسلایدی نیامد، slide_changes خالی
    می‌ماند و note صریح می‌گوید چرا (استریم‌های داده خاموش بودند،
    یا play شدند ولی سرور رویدادی نفرستاد، یا اصلاً play نشدند).
    تابع خالص است (driver=None هم قبول است) و هرگز استثنا نمی‌دهد.
    با pdf_report (گزارش دانلود/رندر PDFها) و active_timeline
    (خط زمانی محتوای فعال)، آن‌ها هم در داده می‌آیند."""
    try:
        _changes = []
        _seen = set()
        if driver is not None:
            for _c in (driver.slide_changes or []):
                try:
                    _t = float(_c.get("time_ms"))
                    _p = int(_c.get("page"))
                except Exception:
                    continue
                _key = (_t, _p, _c.get("ct_id"))
                if _key in _seen:
                    continue
                _seen.add(_key)
                _changes.append({"time_ms": _t,
                                 "time_s": round(_t / 1000.0, 3),
                                 "page": _p,
                                 "prev_page": _c.get("prev_page"),
                                 "b_page": _c.get("b_page"),
                                 "uid": _c.get("uid"),
                                 "ct_id": _c.get("ct_id"),
                                 "t_page": _c.get("t_page"),
                                 "t_pct": _c.get("t_pct"),
                                 "b_pct": _c.get("b_pct"),
                                 "page_basis": _c.get("page_basis"),
                                 "source_window": _c.get(
                                     "source_window")})
        _changes.sort(key=lambda c: c["time_ms"])
        # prev_page را بعد از مرتب‌سازی دوباره حساب کن تا با ترتیب
        # زمانی بخواند (رویدادها معمولاً به ترتیب می‌رسند، ولی بعد
        # از اتصال دوباره ممکن است بازپخش نامرتب بیاید).
        _prev_by_ct = {}
        for _c in _changes:
            _c["prev_page"] = _prev_by_ct.get(_c.get("ct_id"))
            _prev_by_ct[_c.get("ct_id")] = _c["page"]
        _doc = None
        _segs = []
        _acts = []
        _played = []
        _seen_events = 0
        _ds_results = {}
        _ds_names = []
        if driver is not None:
            _doc = driver.slide_document
            _segs = list(driver.slide_segments or [])
            _acts = list(getattr(driver, "content_activations", [])
                         or [])
            _played = sorted(driver.data_played_names_cum or [])
            _seen_events = int(driver.slide_events_parsed or 0)
            _ds_results = dict(getattr(driver, "data_stream_results",
                                       {}) or {})
            _ds_names = list(getattr(driver, "data_stream_names", [])
                             or [])
        _note = None
        if not _changes:
            if not data_streams_enabled:
                _note = ("استریم‌های داده با --no-data-streams خاموش "
                         "بودند؛ پس هیچ رویداد اسلایدی انتظار نمی‌رفت.")
            elif not _played:
                _note = ("هیچ استریم داده‌ای play نشد (ایندکس نیامد یا "
                         "playback خاموش بود)؛ پس هیچ رویداد اسلایدی "
                         "نرسید.")
            else:
                _note = ("استریم‌های داده play شدند ولی سرور هیچ رویداد "
                         "تغییر اسلاید (setPdfContentSo) نفرستاد — یا "
                         "در این ضبط اسلاید PDF عوض نشد، یا رویداد روی "
                         "اتصال دیگری آمد.")
        _out = {"recorder": f"ac-recorder/{VERSION}",
                "document": _doc,
                "segments": _segs,
                "activations": _acts,
                "slide_changes": _changes,
                "counts": {"slide_events_seen": _seen_events,
                           "page_events_seen": _seen_events,
                           "slide_changes": len(_changes),
                           "data_streams_played": len(_played)},
                "data_streams": {"enabled": bool(data_streams_enabled),
                                 "played": _played,
                                 "names": _ds_names,
                                 "results": _ds_results},
                "note": _note,
                "page_event_diagnostics": {
                    "by_ct": dict(getattr(
                        driver, "page_events_by_ct", None) or {}),
                    "unattributed": int(getattr(
                        driver, "page_events_unattributed", 0)
                        or 0),
                    "max_event_time_s": (
                        round(float(driver.page_event_max_time_ms)
                              / 1000.0, 3)
                        if getattr(driver,
                                   "page_event_max_time_ms",
                                   None) is not None else None),
                    "registrations": list(getattr(
                        driver, "pdf_so_registrations", None)
                        or [])}}
        # گزارش دانلود/رندر PDFها و خط زمانی محتوای فعال.
        if pdf_report is not None:
            _out["pdf_downloads"] = pdf_report
        if active_timeline is not None:
            _out["active_timeline"] = active_timeline
            # بازه‌های صفحه رندرشده (سند، صفحه، شروع، پایان)
            # جدا هم ثبت می‌شوند تا معلوم باشد کدام صفحه کی در
            # ویدیو نشسته است.
            _ivs = (active_timeline.get("intervals")
                    if isinstance(active_timeline, dict)
                    else active_timeline) or []
            _out["page_intervals_rendered"] = [
                {"document": _iv.get("name"),
                 "ct_id": _iv.get("ct_id"),
                 "page": _iv.get("page"),
                 "page_source": _iv.get("page_source"),
                 "start": _iv.get("start"), "end": _iv.get("end")}
                for _iv in _ivs
                if isinstance(_iv, dict)
                and _iv.get("kind") == "document"]
        return _out
    except Exception:
        return {"recorder": f"ac-recorder/{VERSION}",
                "document": None, "segments": [], "activations": [],
                "slide_changes": [],
                "counts": {"slide_events_seen": 0, "slide_changes": 0,
                           "data_streams_played": 0},
                "data_streams": {"enabled": bool(data_streams_enabled),
                                 "played": []},
                "note": "خط زمانی اسلاید ساخته نشد (خطای داخلی). "}


def write_slides_file(driver, stem, data_streams_enabled=True,
                      pdf_report=None, active_timeline=None):
    """فایل <stem>.slides.json را می‌نویسد و (path, data) را
    برمی‌گرداند. همیشه نوشته می‌شود، حتی اگر هیچ رویداد اسلایدی
    نیامده باشد (در آن صورت slide_changes خالی است و note علت را
    می‌گوید). با pdf_report (گزارش دانلود/رندر PDFها) و
    active_timeline (خط زمانی محتوای فعال)، آن‌ها هم در فایل
    می‌آیند."""
    data = build_slides_data(driver, data_streams_enabled,
                             pdf_report=pdf_report,
                             active_timeline=active_timeline)
    path = stem + ".slides.json"
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return path, data


# ---------------------------------------------------------------------------
# رندر اسلایدهای PDF در ویدیوی نهایی
#
# مسئله (اثبات‌شده زنده): ضبط‌های pv1odb76uiwp و pd8v167vipjg هیچ
# استریم screenshare ندارند (فقط صدای cameraVoip)، ولی share pod
# آن‌ها پر از PDF/PPTX است و MP4 نهایی سیاه + صدا می‌شود. رویداد
# تغییر صفحه (setPdfContentSo) هم در این ضبط‌ها نمی‌رسد، پس
# زمان‌بندی صفحه از رویداد نیست. راه‌حل: PDFها را با همان نشست،
# حین ضبط، از downloadUrl سند دانلود کن؛ صفحه‌ها را با pdftoppm
# رندر کن؛ خط زمانی «محتوای فعال» را از رویدادهای setContentSo
# (کدام سند کی فعال شد) بساز؛ و تصویر اسلاید را در بازه فعالش جای
# صفحه سیاه بگذار (اسکرین‌شیر ویدیویی، اگر باشد، بالاتر از تصویر
# می‌نشیند). PPTX با LibreOffice (soffice) به PDF تبدیل می‌شود.
# نکته صادقانه: contentOutputPath/playbackContentOutputPath در
# توصیف سند به محتوای تبدیل‌شده pdf2swf (SWF + viewer.swf) اشاره
# می‌کنند، نه تصویر صفحه و نه مانیفست زمان‌بندی — پس منبع تصویر
# صفحه فقط خود PDF است. خطوط وایت‌برد هم در داده ضبط نیست و رندر
# نمی‌شود (گزارش صادقانه می‌گوید).
# ---------------------------------------------------------------------------
PDF_RENDER_DPI = 150
PDF_DOWNLOAD_POLL_SECONDS = 20
PDF_DOWNLOAD_TIMEOUT = 120


def safe_slide_filename(name, ct_id):
    """نام فایل امن و یکتا برای یک سند share pod: ct<ctID>_نام.
    دو سند هم‌نام در scoهای مختلف (مثل دو 0201-OR-04.pdf) با ctID
    از هم جدا می‌مانند."""
    _base = re.sub(r"[^A-Za-z0-9_.\-\u0600-\u06FF ]+", "_",
                   str(name or "document"))
    _base = _base.strip().replace(" ", "_") or "document"
    if len(_base) > 80:
        _stem, _ext = os.path.splitext(_base)
        _base = _stem[:max(1, 80 - len(_ext))] + _ext
    _prefix = ("ct%s_" % ct_id) if ct_id is not None else ""
    return _prefix + _base


def _extract_file_share_target(body, page_url):
    """از صفحه HTML «Adobe Connect File Share» هدف مستقیم
    دانلود را بیرون می‌کشد: action فرم (مثل
    /_a7/<id>/source/<name>.pdf) یا href لینک. اولویت با هدفی است
    که /source/ دارد یا به .pdf/.pptx/.ppt ختم می‌شود. برمی‌گرداند
    URL مطلق یا None."""
    try:
        _text = body.decode("utf-8", "ignore")
    except Exception:
        return None
    _cands = []
    for _m in re.finditer(
            r"<form\b[^>]*\baction\s*=\s*(?:\"([^\"]*)\"|'([^']*)')",
            _text, re.IGNORECASE):
        _cands.append((_m.group(1) or _m.group(2) or "").strip())
    for _m in re.finditer(
            r"<a\b[^>]*\bhref\s*=\s*(?:\"([^\"]*)\"|'([^']*)')",
            _text, re.IGNORECASE):
        _cands.append((_m.group(1) or _m.group(2) or "").strip())
    _best = None
    _best_score = -1
    for _c in _cands:
        if not _c or _c.startswith(("#", "javascript:", "mailto:")):
            continue
        _c = html.unescape(_c)
        _path = urllib.parse.urlparse(_c).path.lower()
        _score = 0
        if "/source/" in _path:
            _score += 4
        if _path.endswith((".pdf", ".pptx", ".ppt")):
            _score += 3
        if "download" in _path:
            _score += 1
        if _score > _best_score:
            _best_score = _score
            _best = _c
    if not _best:
        return None
    return urllib.parse.urljoin(page_url, _best)


PDF_DOWNLOAD_MAX_ATTEMPTS = 3
PDF_DOWNLOAD_CHUNK_BYTES = 256 * 1024


def validate_document_file(path, is_pptx=False, page_counter=None):
    """اعتبارسنجی فایل سند دانلودشده قبل از قبول‌کردنش.

    PDF: باید با %PDF شروع شود، با %%EOF تمام شود (فضای خالی
    انتهایی مجاز است) و pdfinfo دست‌کم ۱ صفحه بخواند. PPTX: باید
    ZIP سالم با [Content_Types].xml باشد؛ PPT قدیمی امضای OLE.
    در اجرای قبلی حسین، PDFهای بزرگ فعال ناقص دانلود شده بودند
    (xref/trailer نداشتند) ولی ok حساب شدند و اسلایدها سیاه
    ماندند؛ حالا چنین فایلی هرگز معتبر شمرده نمی‌شود.
    برمی‌گرداند {valid, pages, error}. اگر pdfinfo نصب نباشد،
    سربرگ+EOF ملاک است و pages صفر می‌ماند (پیش‌نیاز جداگانه
    هشدار داده می‌شود؛ رندر با ابزار دیگر هنوز ممکن است)."""
    _out = {"valid": False, "pages": 0, "error": None}
    try:
        _size = os.path.getsize(str(path))
        with open(str(path), "rb") as _f:
            _head = _f.read(8)
            _f.seek(max(0, _size - 4096))
            _tail = _f.read()
    except OSError as _e:
        _out["error"] = "فایل خوانده نشد: %s" % _e
        return _out
    if _size <= 0:
        _out["error"] = "فایل خالی است"
        return _out
    if is_pptx:
        if _head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            _out["valid"] = True
            return _out
        if _head[:4] != b"PK\x03\x04":
            _out["error"] = "امضای ZIP/PPTX نیست (دانلود ناقص یا پاسخ اشتباه)"
            return _out
        try:
            with zipfile.ZipFile(str(path)) as _z:
                _names = _z.namelist()
                _bad = _z.testzip()
        except Exception as _e:
            _out["error"] = "ZIP سالم نیست: %s" % redact_text(str(_e))[:160]
            return _out
        if _bad is not None:
            _out["error"] = "ZIP خراب است (عضو %s خوانده نشد)" % _bad
            return _out
        if "[Content_Types].xml" not in _names:
            _out["error"] = "ZIP هست ولی PPTX نیست ([Content_Types].xml ندارد)"
            return _out
        _out["valid"] = True
        return _out
    if _head[:4] != b"%PDF":
        _out["error"] = "سربرگ %PDF نیست (دانلود ناقص یا پاسخ اشتباه)"
        return _out
    if b"%%EOF" not in _tail.rstrip()[-1024:]:
        _out["error"] = ("پایان %%EOF نیست — دانلود ناقص مانده است "
                         "(xref/trailer در انتهای فایل است)")
        return _out
    _counter = page_counter or pdf_page_count
    try:
        _pages = int(_counter(str(path)) or 0)
    except Exception:
        _pages = 0
    _out["pages"] = _pages
    if _pages <= 0:
        if page_counter is None and not tool_path("pdfinfo"):
            _out["valid"] = True
            _out["error"] = None
            return _out
        _out["error"] = "pdfinfo هیچ صفحه‌ای نخواند — PDF سالم نیست"
        return _out
    _out["valid"] = True
    return _out


def download_share_pod_pdf(download_url, host, opener, out_path,
                           timeout=PDF_DOWNLOAD_TIMEOUT, scheme="https",
                           max_attempts=PDF_DOWNLOAD_MAX_ATTEMPTS,
                           refresh_opener=None, page_counter=None,
                           sleep_fn=None):
    """دانلود یک سند share pod با همان نشست (opener با کوکی‌های
    نشست)، کامل و بررسی‌شده.

    مسیر: downloadUrl نسبی است؛ اول همان URL، بعد با download=true
    تلاش می‌شود. اثبات زنده 2026-12-28 (pjkr2p55u5j6): هر دو تلاش
    صفحه HTML «Adobe Connect File Share» برمی‌گردانند و PDF واقعی
    از هدف مستقیم داخل فرم همان صفحه می‌آید
    (/_a7/<id>/source/<name>.pdf با همان کوکی‌ها)؛ پس اگر پاسخ
    HTML بود، هدف فرم/لینک آن استخراج و دانلود می‌شود.

    بدنه streaming و تکه‌تکه روی فایل موقت نوشته می‌شود
    (فایل بزرگ در حافظه نمی‌نشیند و timeout فقط بی‌فعالیتی سوکت
    است، نه سقف کل دانلود). بایت دریافتی با Content-Length
    سنجیده می‌شود و فایل فقط وقتی قبول است که
    validate_document_file تأییدش کند (PDF: ‏%PDF + ‏%%EOF +
    صفحه>۰؛ PPTX: ‏ZIP سالم). دانلود ناقص/خراب — مثل PDFهای
    بزرگ اجرای قبلی حسین که xref نداشتند ولی ok شدند — هرگز
    پذیرفته نمی‌شود: تا max_attempts تلاش (پیش‌فرض ۳) از اول، با
    دنبال‌کردن دوبارهٔ فرم File Share با همان نشست؛ اگر پاسخ
    نشانهٔ مردن نشست بود و refresh_opener داده شده باشد، opener
    تازه گرفته می‌شود. هر تلاش با بایت موردانتظار/دریافتی و
    نتیجهٔ اعتبارسنجی در لاگ و attempts گزارش می‌ماند.
    برمی‌گرداند {ok, bytes, error, partial, via, attempts,
    content_length, valid, pages}. هیچ توکنی در گزارش نمی‌آید.
    scheme فقط برای تست محلی است."""
    import http.client
    _sleep = sleep_fn or time.sleep
    if not download_url or not host or opener is None:
        return {"ok": False, "bytes": 0,
                "error": "آدرس دانلود یا نشست نیست",
                "partial": False, "via": None, "attempts": [],
                "content_length": None, "valid": False, "pages": 0}
    _url = urllib.parse.urljoin("%s://%s/" % (scheme, host), download_url)
    _sep = "&" if "?" in _url else "?"
    _is_pptx = str(out_path).lower().endswith((".pptx", ".ppt"))
    _out_dir = os.path.dirname(os.path.abspath(str(out_path)))
    _attempts = []
    _last_err = None
    _last_cl = None
    _any_partial = False
    _cur_opener = opener

    def _is_doc_head(_b):
        if not _b:
            return False
        if _b[:4] == b"%PDF":
            return not _is_pptx
        if _is_pptx and (_b[:4] == b"PK\x03\x04"
                         or _b[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            return True
        return False

    def _fetch_stream(_u, _opener):
        """پاسخ را streaming روی فایل موقت می‌نویسد. برمی‌گرداند
        dict با kind: doc/html/error، مسیر موقت یا بدنهٔ HTML،
        received، content_length، incomplete، error، final_url."""
        _res = {"kind": "error", "tmp_path": None, "body": None,
                "received": 0, "content_length": None,
                "incomplete": False, "error": None, "final_url": _u,
                "auth_dead": False}
        _tmp_path = None
        try:
            os.makedirs(_out_dir, exist_ok=True)
            _fd, _tmp_path = tempfile.mkstemp(
                prefix=".ac-dl-", dir=_out_dir)
        except OSError as _e:
            _res["error"] = "فایل موقت ساخته نشد: %s" % _e
            return _res
        _head = b""
        try:
            _req = urllib.request.Request(_u, method="GET")
            with _opener.open(_req, timeout=timeout) as _resp:
                _res["final_url"] = _resp.geturl() or _u
                _cl = _resp.headers.get("Content-Length")
                try:
                    _res["content_length"] = int(_cl) if _cl else None
                except (TypeError, ValueError):
                    _res["content_length"] = None
                with os.fdopen(_fd, "wb") as _f:
                    _fd = None
                    while True:
                        try:
                            _chunk = _resp.read(
                                PDF_DOWNLOAD_CHUNK_BYTES)
                        except http.client.IncompleteRead as _e:
                            _chunk = _e.partial or b""
                            if _chunk:
                                _f.write(_chunk)
                                _res["received"] += len(_chunk)
                                if len(_head) < 8192:
                                    _head += _chunk[:8192 - len(_head)]
                            _res["incomplete"] = True
                            _res["error"] = (
                                "اتصال وسط دانلود قطع شد "
                                "(IncompleteRead)")
                            break
                        if not _chunk:
                            break
                        _f.write(_chunk)
                        _res["received"] += len(_chunk)
                        if len(_head) < 8192:
                            _head += _chunk[:8192 - len(_head)]
        except urllib.error.HTTPError as _e:
            _res["error"] = "HTTP %s" % _e.code
            _res["auth_dead"] = _e.code in (401, 403)
            try:
                _cl = _e.headers.get("Content-Length")
                _res["content_length"] = int(_cl) if _cl else None
            except Exception:
                pass
        except Exception as _e:
            _res["error"] = redact_text(str(_e))[:200]
            _res["incomplete"] = _res["received"] > 0
        finally:
            if _fd is not None:
                try:
                    os.close(_fd)
                except OSError:
                    pass
        _cl = _res["content_length"]
        if _cl is not None and _res["received"] != _cl:
            _res["incomplete"] = True
        if _is_doc_head(_head):
            _res["kind"] = "doc"
            _res["tmp_path"] = _tmp_path
            return _res
        # سند نیست — صفحه HTML (File Share / ورود)؟
        _body = b""
        try:
            with open(_tmp_path, "rb") as _f:
                _body = _f.read(2 * 1024 * 1024)
        except OSError:
            pass
        try:
            os.remove(_tmp_path)
        except OSError:
            pass
        _head_low = _body[:4096].lower()
        if (b"<html" in _head_low or b"<form" in _head_low
                or _body.lstrip()[:1] == b"<"):
            _res["kind"] = "html"
            _res["body"] = _body
            if b"login" in _head_low or b"password" in _head_low:
                _res["auth_dead"] = True
        elif not _res["error"]:
            _res["error"] = "پاسخ سند نبود (بدنه ناشناخته برگشت)"
        return _res

    for _attempt_no in range(1, max(1, int(max_attempts)) + 1):
        _queue = [(_url, "download_url"),
                  (_url + _sep + "download=true", "download_true")]
        _seen = set()
        _followed_form = False
        _attempt_auth_dead = False
        while _queue:
            _u, _via = _queue.pop(0)
            if _u in _seen:
                continue
            _seen.add(_u)
            _r = _fetch_stream(_u, _cur_opener)
            _last_cl = _r["content_length"] or _last_cl
            if _r["auth_dead"]:
                _attempt_auth_dead = True
            if _r["kind"] == "doc":
                _received = _r["received"]
                _cl = _r["content_length"]
                if _cl is not None and _received != _cl:
                    _valid = False
                    _pages = 0
                    _verr = ("دانلود ناقص: %d بایت از %d بایت "
                             "موردانتظار رسید" % (_received, _cl))
                elif _r["incomplete"]:
                    _valid = False
                    _pages = 0
                    _verr = _r["error"] or "دانلود ناقص ماند"
                else:
                    _v = validate_document_file(
                        _r["tmp_path"], is_pptx=_is_pptx,
                        page_counter=page_counter)
                    _valid = bool(_v["valid"])
                    _pages = int(_v["pages"] or 0)
                    _verr = _v["error"]
                _attempts.append({
                    "attempt": _attempt_no, "via": _via,
                    "content_length": _cl, "received": _received,
                    "valid": _valid, "error": _verr})
                log(f"  دانلود سند «{os.path.basename(str(out_path))}» "
                    f"تلاش {_attempt_no}: {_received} بایت رسید"
                    + (f" از {_cl} بایت موردانتظار" if _cl else "")
                    + (" — سالم و کامل است" if _valid
                       else f" — قبول نشد: {_verr}"))
                if _valid:
                    try:
                        os.replace(_r["tmp_path"], str(out_path))
                    except OSError as _e:
                        try:
                            os.remove(_r["tmp_path"])
                        except OSError:
                            pass
                        return {"ok": False, "bytes": 0,
                                "error": "نوشتن فایل نشد: %s" % _e,
                                "partial": False, "via": None,
                                "attempts": _attempts,
                                "content_length": _cl,
                                "valid": False, "pages": 0}
                    return {"ok": True, "bytes": _received,
                            "error": None, "partial": False,
                            "via": _via, "attempts": _attempts,
                            "content_length": _cl, "valid": True,
                            "pages": _pages}
                _any_partial = True
                _last_err = _verr
                try:
                    os.remove(_r["tmp_path"])
                except OSError:
                    pass
                # سند خراب/ناقص: تلاش بعدی از اول (فرم دوباره
                # دنبال می‌شود)، نه ادامهٔ همین صف.
                break
            if _r["kind"] == "html":
                if not _followed_form:
                    _target = _extract_file_share_target(
                        _r["body"], _r["final_url"] or _u)
                    if _target and _target not in _seen:
                        _followed_form = True
                        _queue.insert(0, (_target, "file_share_form"))
                        continue
                    _last_err = ("پاسخ سند نبود (صفحه HTML برگشت) و "
                                 "فرم/لینک دانلود مستقیمی در آن "
                                 "پیدا نشد")
                elif _via == "file_share_form":
                    _last_err = ("هدف فرم صفحه File Share هم صفحه "
                                 "HTML برگرداند (سند نیامد)")
                else:
                    _last_err = "پاسخ سند نبود (صفحه HTML برگشت)"
                _attempts.append({
                    "attempt": _attempt_no, "via": _via,
                    "content_length": _r["content_length"],
                    "received": _r["received"], "valid": False,
                    "error": _last_err})
                continue
            # خطای شبکه/HTTP
            _last_err = _r["error"] or "دانلود نشد"
            if _r["incomplete"]:
                _any_partial = True
            _attempts.append({
                "attempt": _attempt_no, "via": _via,
                "content_length": _r["content_length"],
                "received": _r["received"], "valid": False,
                "error": _last_err})
        if _attempt_no < max(1, int(max_attempts)):
            if _attempt_auth_dead and refresh_opener is not None:
                try:
                    _fresh = refresh_opener()
                except Exception:
                    _fresh = None
                if _fresh is not None:
                    _cur_opener = _fresh
                    log("  نشست دانلود سند تازه شد و تلاش بعدی با "
                        "opener تازه انجام می‌شود.")
            try:
                _sleep(min(2.0 * _attempt_no, 10.0))
            except Exception:
                pass
    return {"ok": False, "bytes": 0,
            "error": (_last_err or "دانلود نشد")
            + " (بعد از %d تلاش)" % len(
                {_a["attempt"] for _a in _attempts} or {1}),
            "partial": _any_partial, "via": None,
            "attempts": _attempts, "content_length": _last_cl,
            "valid": False, "pages": 0}


def pdf_page_count(pdf_path):
    """تعداد صفحه‌های یک PDF؛ اول PyMuPDF (همراه بیلد ویندوز)،
    بعد pdfinfo (poppler). اگر نشد 0."""
    try:
        import fitz
        with fitz.open(str(pdf_path)) as _doc:
            return int(_doc.page_count)
    except Exception:
        pass
    try:
        _r = subprocess.run([tool_path("pdfinfo") or "pdfinfo", str(pdf_path)],
                            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30, **_no_window_kwargs())
        for _line in (_r.stdout or "").splitlines():
            if _line.lower().startswith("pages:"):
                return int(_line.split(":", 1)[1].strip())
    except Exception:
        pass
    return 0


def _render_attempt_record(tool, argv, returncode=None, stderr="",
                           error=None, dpi=None):
    """رکورد یک تلاش رندر/تبدیل برای لاگ و probe/slides.json:
    ابزار، کد خروج و دم stderr — علت دقیق شکست دیگر گم نمی‌شود
    (اجرای قبلی حسین: «رندر صفحه ۱ نشد» بدون هیچ علتی)."""
    _tail = (stderr or "").strip().splitlines()
    return {"tool": tool,
            "argv0": os.path.basename(str(argv[0])) if argv else tool,
            "dpi": dpi, "returncode": returncode,
            "stderr_tail": "\n".join(_tail[-5:])[:800],
            "error": (str(error)[:300] if error else None)}


def render_pdf_page_detailed(pdf_path, page_no, out_dir,
                             dpi=PDF_RENDER_DPI, runner=None,
                             which=None):
    """رندر یک صفحهٔ PDF با زنجیرهٔ fallback و ثبت علت هر
    شکست. ترتیب: pdftoppm با dpi اصلی ← pdftoppm با dpi کمتر ←
    pdftocairo ← pdfimages (تصویر جاسازی‌شدهٔ صفحه) ← تبدیل
    PDF→PDF با soffice و رندر دوباره. نام خروجی ASCII امن است
    (هش مسیر) تا نام فارسی سند در پیشوند خروجی مشکل نسازد؛ مسیر
    ورودی همیشه آرگومان argv است، نه shell. برمی‌گرداند
    (مسیر PNG یا None, لیست تلاش‌ها)."""
    _run = runner or subprocess.run
    _which = which or tool_path
    _attempts = []
    try:
        _page = int(page_no)
    except (TypeError, ValueError):
        return None, _attempts
    if _page < 1 or not pdf_path or not os.path.exists(str(pdf_path)):
        _attempts.append(_render_attempt_record(
            "render", ["render"], error="pdf_missing_or_bad_page"))
        return None, _attempts
    try:
        os.makedirs(str(out_dir), exist_ok=True)
    except OSError as _e:
        _attempts.append(_render_attempt_record(
            "render", ["render"], error=str(_e)))
        return None, _attempts
    _key = hashlib.sha1(
        ("%s|%d" % (os.path.abspath(str(pdf_path)), _page))
        .encode("utf-8", "replace")).hexdigest()[:12]
    _prefix = os.path.join(str(out_dir), "slide-%s-p%d" % (_key, _page))

    def _clean_old():
        for _old in glob.glob(_prefix + "-*.png") + \
                glob.glob(_prefix + "-*.jpg"):
            try:
                os.remove(_old)
            except OSError:
                pass

    def _try_tool(tool, argv, timeout=300, dpi_used=None):
        _clean_old()
        try:
            _r = _run(argv, capture_output=True, text=True, encoding="utf-8", errors="replace",
                      timeout=timeout, **_no_window_kwargs(_run))
        except Exception as _e:
            _attempts.append(_render_attempt_record(
                tool, argv, error=_e, dpi=dpi_used))
            return None
        _outs = sorted(glob.glob(_prefix + "-*.png")
                       + glob.glob(_prefix + "-*.jpg"))
        _ok = (_r.returncode == 0 and bool(_outs)
               and os.path.getsize(_outs[0]) > 0)
        _attempts.append(_render_attempt_record(
            tool, argv, returncode=_r.returncode,
            stderr=getattr(_r, "stderr", "") or "",
            error=None if _ok else "no_output", dpi=dpi_used))
        return _outs[0] if _ok else None

    try:
        import fitz
        with fitz.open(str(pdf_path)) as _doc:
            if 1 <= _page <= _doc.page_count:
                _pix = _doc.load_page(_page - 1).get_pixmap(
                    dpi=int(dpi))
                _out = _prefix + "-mupdf.png"
                _pix.save(_out)
                if os.path.getsize(_out) > 0:
                    _attempts.append(_render_attempt_record(
                        "pymupdf", ["pymupdf"], returncode=0,
                        dpi=int(dpi)))
                    return _out, _attempts
    except Exception as _e:
        _attempts.append(_render_attempt_record(
            "pymupdf", ["pymupdf"], error=_e, dpi=int(dpi)))
    if _which("pdftoppm"):
        for _dpi in (int(dpi), 100):
            _img = _try_tool(
                "pdftoppm",
                [_which("pdftoppm") or "pdftoppm", "-png", "-r", str(_dpi),
                 "-f", str(_page), "-l", str(_page),
                 str(pdf_path), _prefix],
                dpi_used=_dpi)
            if _img:
                return _img, _attempts
    else:
        _attempts.append(_render_attempt_record(
            "pdftoppm", ["pdftoppm"], error="not_installed"))
    if _which("pdftocairo"):
        _img = _try_tool(
            "pdftocairo",
            [_which("pdftocairo") or "pdftocairo", "-png", "-r", "120",
             "-f", str(_page), "-l", str(_page),
             "-singlefile", str(pdf_path), _prefix + "-cairo"],
            dpi_used=120)
        if _img:
            return _img, _attempts
        # pdftocairo با -singlefile خروجی را <prefix>-cairo.png
        # می‌نویسد که در glob بالا نیست؛ جداگانه بررسی می‌شود.
        _single = _prefix + "-cairo.png"
        if os.path.exists(_single) and os.path.getsize(_single) > 0:
            return _single, _attempts
    if _which("pdfimages"):
        _img = _try_tool(
            "pdfimages",
            [_which("pdfimages") or "pdfimages", "-png", "-f", str(_page), "-l", str(_page),
             str(pdf_path), _prefix])
        if _img:
            return _img, _attempts
    if _which("soffice") and _which("pdftoppm"):
        # آخرین راه: PDF را با LibreOffice دوباره به PDF تبدیل کن
        # (PDF خراب/عجیب گاهی این‌طور خوانا می‌شود) و رندر کن.
        try:
            _tmpdir = tempfile.mkdtemp(prefix="ac-pdf-repair-")
        except Exception:
            _tmpdir = None
        if _tmpdir:
            try:
                _profile = tempfile.mkdtemp(prefix="ac-pdf-profile-")
                _argv = [_which("soffice") or "soffice", "--headless", "--norestore",
                         "-env:UserInstallation=%s" % _file_url(_profile),
                         "--convert-to", "pdf", "--outdir", _tmpdir,
                         str(pdf_path)]
                try:
                    _r = _run(_argv, capture_output=True, text=True, encoding="utf-8", errors="replace",
                              timeout=300, **_no_window_kwargs(_run))
                    _attempts.append(_render_attempt_record(
                        "soffice-pdf-repair", _argv,
                        returncode=_r.returncode,
                        stderr=getattr(_r, "stderr", "") or ""))
                except Exception as _e:
                    _attempts.append(_render_attempt_record(
                        "soffice-pdf-repair", _argv, error=_e))
                    _r = None
                shutil.rmtree(_profile, ignore_errors=True)
                _repaired = sorted(glob.glob(
                    os.path.join(_tmpdir, "*.pdf")))
                if _repaired:
                    _img = _try_tool(
                        "pdftoppm-after-soffice",
                        [_which("pdftoppm") or "pdftoppm", "-png", "-r", "120",
                         "-f", str(_page), "-l", str(_page),
                         _repaired[0], _prefix], dpi_used=120)
                    if _img:
                        return _img, _attempts
            finally:
                shutil.rmtree(_tmpdir, ignore_errors=True)
    return None, _attempts


def render_pdf_page(pdf_path, page_no, out_dir, dpi=PDF_RENDER_DPI):
    """رندر یک صفحهٔ PDF به PNG (زنجیرهٔ fallback اجرای قبلی)؛ مسیر یا
    None. جزئیات تلاش‌ها در render_pdf_page_detailed است."""
    _img, _attempts = render_pdf_page_detailed(
        pdf_path, page_no, out_dir, dpi=dpi)
    return _img



_LO_ASKED = {"done": False, "ok": False}

def ensure_libreoffice():
    """Windows: LO not bundled; on first PPTX need ask GUI card
    (__NEED_LIBREOFFICE__) or CLI prompt, download once to AppData.
    Linux: system soffice only, unchanged. Returns True if usable."""
    if tool_path("soffice"):
        return True
    if os.name != "nt":
        return False
    if _LO_ASKED["done"]:
        return _LO_ASKED["ok"] and bool(tool_path("soffice"))
    _LO_ASKED["done"] = True
    _m = lo_manifest()
    if not _m:
        log("بخش پاورپوینت (LibreOffice) در برنامه نیست؛ "
            "اسلایدهای PPTX بدون آن ساخته نمی‌شوند.")
        return False
    if os.environ.get("CONNECTDL_GUI") == "1":
        print("__NEED_LIBREOFFICE__ " + json.dumps(
            {"version": _m.get("version"), "size": _m.get("size"),
             "asset": LO_ASSET_NAME}, ensure_ascii=False), flush=True)
        _line = (read_stdin_line() or "").strip().upper()
        _LO_ASKED["ok"] = _line == "LO_READY" and bool(tool_path("soffice"))
        if not _LO_ASKED["ok"]:
            log("بدون بخش پاورپوینت ادامه می‌دهم؛ اسلایدهای PPTX "
                "در فایل نهایی نمی‌آیند.")
        return _LO_ASKED["ok"]
    # CLI recorder: clear Persian prompt, then download here.
    try:
        _mb = (int(_m.get("size") or 0)) / (1024 * 1024)
        _ans = input(
            "برای اسلایدهای پاورپوینت باید بخش LibreOffice "
            "(حدود %.0f مگابایت، فقط همین یک بار) دانلود شود. "
            "دانلود کنم؟ [y/N] " % _mb)
    except (EOFError, KeyboardInterrupt):
        _ans = ""
    if (_ans or "").strip().lower() not in ("y", "yes", "بله"):
        log("بدون بخش پاورپوینت ادامه می‌دهم؛ اسلایدهای PPTX "
            "در فایل نهایی نمی‌آیند.")
        return False
    try:
        _last = [0]
        def _prog(done, total, speed):
            if done - _last[0] >= 5 * 1024 * 1024 or done == total:
                _last[0] = done
                log("دانلود بخش پاورپوینت: %.0f از %.0f مگابایت "
                    "(%.1f مگابایت بر ثانیه)" % (
                        done / 1048576, (total or done) / 1048576,
                        speed / 1048576))
        download_libreoffice(progress_cb=_prog)
        _LO_ASKED["ok"] = bool(tool_path("soffice"))
        return _LO_ASKED["ok"]
    except Exception as _e:
        log("دانلود بخش پاورپوینت نشد: %s — بدون اسلاید PPTX "
            "ادامه می‌دهم." % _e)
        return False

def convert_pptx_to_pdf_detailed(pptx_path, out_dir, timeout=240,
                                 runner=None, which=None):
    """تبدیل PPTX به PDF با LibreOffice و علت صریح شکست.
    برمی‌گرداند (مسیر PDF یا None, علت فارسی یا None, تلاش‌ها).
    پروفایل موقت جدا استفاده می‌شود تا پروفایل کاربر دست نخورد."""
    _run = runner or subprocess.run
    _which = which or tool_path
    _attempts = []
    if not _which("soffice"):
        ensure_libreoffice()
    if not _which("soffice"):
        _attempts.append(_render_attempt_record(
            "soffice", ["soffice"], error="not_installed"))
        return None, ("LibreOffice در دسترس نیست؛ اسلاید PPTX "
                      "بدون آن به PDF تبدیل نمی‌شود"
                      + ("" if os.name == "nt" else
                         " (Arch: sudo pacman -S libreoffice)")), _attempts
    try:
        os.makedirs(str(out_dir), exist_ok=True)
    except Exception as _e:
        return None, "پوشهٔ خروجی تبدیل ساخته نشد: %s" % _e, _attempts
    _pdf = os.path.join(
        str(out_dir),
        os.path.splitext(os.path.basename(str(pptx_path)))[0] + ".pdf")
    for _fmt in ("pdf", "pdf:impress_pdf_Export"):
        try:
            _profile = tempfile.mkdtemp(prefix="ac-pptx-profile-")
        except Exception as _e:
            return None, "پروفایل موقت ساخته نشد: %s" % _e, _attempts
        _argv = [_which("soffice") or "soffice", "--headless", "--norestore",
                 "-env:UserInstallation=%s" % _file_url(_profile),
                 "--convert-to", _fmt, "--outdir", str(out_dir),
                 str(pptx_path)]
        try:
            _r = _run(_argv, capture_output=True, text=True, encoding="utf-8", errors="replace",
                      timeout=timeout, **_no_window_kwargs(_run))
            _ok = _r.returncode == 0 and os.path.exists(_pdf)
            _attempts.append(_render_attempt_record(
                "soffice", _argv, returncode=_r.returncode,
                stderr=getattr(_r, "stderr", "") or "",
                error=None if _ok else "no_output"))
            if _ok:
                return _pdf, None, _attempts
        except subprocess.TimeoutExpired as _e:
            _attempts.append(_render_attempt_record(
                "soffice", _argv, error="timeout_%ss" % timeout,
                stderr=(getattr(_e, "stderr", "") or "")))
        except Exception as _e:
            _attempts.append(_render_attempt_record(
                "soffice", _argv, error=_e))
        finally:
            shutil.rmtree(_profile, ignore_errors=True)
    _last = _attempts[-1] if _attempts else {}
    _detail = _last.get("stderr_tail") or _last.get("error") or ""
    return None, ("تبدیل PPTX به PDF با LibreOffice نشد"
                  + (" (%s)" % _detail if _detail else "")), _attempts


def convert_pptx_to_pdf(pptx_path, out_dir, timeout=240):
    """تبدیل PPTX به PDF؛ مسیر یا None (جزئیات در نسخهٔ detailed)."""
    _pdf, _reason, _attempts = convert_pptx_to_pdf_detailed(
        pptx_path, out_dir, timeout=timeout)
    return _pdf


def build_active_content_timeline(segments, slide_changes,
                                  total_seconds=None, activations=None):
    """خط زمانی «محتوای فعال» (کدام محتوا کی روی صفحه بود)،
    تابع خالص. segments: سگمنت‌های محتوا از driver.slide_segments
    (kind/name/start_ms/end_ms/ctID، به ترتیب رسیدن)؛ slide_changes:
    تغییرهای صفحه از setPdfContentSo ([{time_ms, page}]، مرتب).
    قاعده فعال‌بودن از activations می‌آید
    (driver.content_activations: change تکراری با oldValue یا share
    تازه بعد از دسته snapshot — رجوع به _apply_content_event): در هر
    لحظه آخرین فعال‌سازی‌ای که سگمنتش هنوز باز است فعال است؛ اگر
    سگمنت فعال delete شده باشد، فعال‌سازی قبلیِ هنوزباز برمی‌گردد و
    اگر هیچ‌کدام باز نباشد آن بازه سیاه می‌ماند (سند اشتباه نشان
    داده نمی‌شود). قبل از اولین فعال‌سازی، اگر سگمنت همان فعال‌سازی
    از snapshot باز بوده، از شروع سگمنتش فعال حساب می‌شود (محتوا از
    اول ضبط روی صفحه بوده و تکرارش چندصد میلی‌ثانیه بعد آمده)؛
    وگرنه آن تکه سیاه می‌ماند. فقط وقتی هیچ
    فعال‌سازی‌ای در ضبط نیست، قاعده اجرای قبلی fallback است: آخرین
    محتوای shareشده و هنوزباز (بیشترین start_ms؛ در تساوی آخرین در
    لیست) — استنتاج ضعیف‌تر، و note صریح می‌گوید. صفحه داخل
    بازه سند: اگر رویداد setPdfContentSo در بازه باشد، صفحه دقیق از
    رویداد می‌آید؛ وگرنه صفحه ۱ (جلد) برای کل بازه، با
    page_source="fallback_first_page" (صادقانه: زمان‌بندی صفحه در
    این ضبط نیست). وایت‌برد/اسکرین‌شیر بازه بدون صفحه می‌گیرند.
    برمی‌گرداند (intervals, notes): intervals لیستی از
    {kind, name, ct_id, page, page_source, start, end} که end
    وقتی total_seconds معلوم نباشد برای آخرین بازه None است؛ notes
    خط‌های فارسی صادقانه است."""
    _segs = []
    for _i, _s in enumerate(segments or []):
        if not isinstance(_s, dict):
            continue
        try:
            _start = float(_s.get("start_ms")) / 1000.0
        except (TypeError, ValueError):
            continue
        _end = _s.get("end_ms")
        try:
            _end = float(_end) / 1000.0 if _end is not None else None
        except (TypeError, ValueError):
            _end = None
        _segs.append({"kind": _s.get("kind"), "name": _s.get("name"),
                      "ct_id": _s.get("ctID"), "start": _start,
                      "end": _end, "index": _i})
    _changes = []
    for _c in (slide_changes or []):
        try:
            _t = float(_c.get("time_ms")) / 1000.0
            _p = int(_c.get("page"))
        except (TypeError, ValueError):
            continue
        if _t >= 0 and _p >= 1:
            # صفحه از t/b خام دوباره حساب می‌شود تا slides.json
            # اجرای قبلی (page=tPgNum+1) هم با قاعدهٔ bPgNum
            # بازسازی شود.
            if _c.get("t_page") is not None or \
                    _c.get("b_page") is not None:
                _p = rendered_page(_c.get("t_page"),
                                   _c.get("b_page")) or _p
            # ct_id رویداد (از ثبت pdfContent) هم می‌ماند تا
            # تغییر صفحه هر سند فقط روی بازه همان سند بنشیند.
            _changes.append((_t, _p, _c.get("ct_id"),
                             _c.get("t_page"), _c.get("b_page")))
    _changes.sort()
    _total = None
    if total_seconds is not None:
        try:
            _total = float(total_seconds)
        except (TypeError, ValueError):
            _total = None
        if _total is not None and _total <= 0:
            _total = None
    # فعال‌سازی‌ها به سگمنت متناظرشان وصل می‌شوند (ctID؛ اگر
    # نبود kind+name). فعال‌سازی بدون سگمنت متناظر نادیده گرفته
    # می‌شود.
    _acts = []
    for _a in (activations or []):
        if not isinstance(_a, dict):
            continue
        try:
            _at = float(_a.get("time_ms")) / 1000.0
        except (TypeError, ValueError):
            continue
        _seg = None
        for _s in _segs:
            if _a.get("ct_id") is not None:
                _m = _s["ct_id"] == _a.get("ct_id")
            else:
                _m = (_s["kind"] == _a.get("kind")
                      and _s["name"] == _a.get("name"))
            # سگمنتی که در زمان فعال‌سازی باز بوده (یا دیرترین شروع
            # قبل از آن)؛ برای share تازه شروع سگمنت = زمان فعال‌سازی.
            if _m and _s["start"] <= _at + 0.001 and (
                    _seg is None or _s["start"] >= _seg["start"]):
                _seg = _s
        if _seg is not None:
            _acts.append({"time": _at, "seg": _seg})
    _acts.sort(key=lambda _x: _x["time"])

    _crit = {0.0}
    for _s in _segs:
        _crit.add(_s["start"])
        if _s["end"] is not None:
            _crit.add(_s["end"])
    for _t, _p, _ct, _tp, _bp in _changes:
        _crit.add(_t)
    for _a in _acts:
        _crit.add(_a["time"])
    if _total is not None:
        _crit.add(_total)
    _pts = sorted(_p for _p in _crit if _p >= 0
                  and (_total is None or _p <= _total))

    def _last_open_at(_t):
        _best = None
        for _s in _segs:
            if _s["start"] <= _t and (_s["end"] is None
                                     or _s["end"] > _t):
                if _best is None or (_s["start"], _s["index"]) >= (
                        _best["start"], _best["index"]):
                    _best = _s
        return _best

    def _active_at(_t):
        if not _acts:
            return _last_open_at(_t)
        if _t < _acts[0]["time"]:
            # قبل از اولین فعال‌سازی: اگر سگمنتش از snapshot باز
            # بوده، همان از شروع سگمنتش روی صفحه بوده است.
            _seg0 = _acts[0]["seg"]
            if _seg0["start"] <= _t and (_seg0["end"] is None
                                         or _seg0["end"] > _t):
                return _seg0
            # سگمنت اولین فعال‌سازی در snapshot نبوده و هیچ محتوای
            # دیگری هم فعال نشده: آن تکه سیاه می‌ماند، نه حدس
            # آخرین عضو snapshot (در ضبط محاسبات نه وایت‌برد تکرار
            # شد نه pptx و اشتراک صفحه از اجرای قبلی ثانیه شروع شد).
            return None
        for _a in reversed(_acts):
            if _a["time"] > _t:
                continue
            _s = _a["seg"]
            if _s["start"] <= _t and (_s["end"] is None
                                      or _s["end"] > _t):
                return _s
        return None

    _spans = []
    for _a, _b in zip(_pts, _pts[1:]):
        if _b - _a < 0.05:
            continue
        _act = _active_at(_a)
        if _act is None:
            continue
        if (_spans and _spans[-1]["kind"] == _act["kind"]
                and _spans[-1]["name"] == _act["name"]
                and _spans[-1]["ct_id"] == _act["ct_id"]
                and abs(_spans[-1]["end"] - _a) < 0.001):
            _spans[-1]["end"] = _b
        else:
            _spans.append({"kind": _act["kind"], "name": _act["name"],
                           "ct_id": _act["ct_id"], "start": _a,
                           "end": _b})
    # اگر مدت کل معلوم نیست و محتوای فعالِ آخرین نقطه بحرانی
    # هنوز باز است (end=None)، بازه‌اش تا پایان کلاس ادامه دارد
    # (end=None)؛ وگرنه آخرین بازه در آخرین رویداد بریده می‌شد
    # (اثبات زنده pjkr2p55u5j6: تصویر Binder1 فقط 0.257 تا 0.506
    # ثانیه در ویدیو نشست و بقیه کلاس سیاه ماند).
    if _total is None and _pts:
        _act = _active_at(_pts[-1])
        if _act is not None and _act["end"] is None:
            if (_spans and _spans[-1]["kind"] == _act["kind"]
                    and _spans[-1]["name"] == _act["name"]
                    and _spans[-1]["ct_id"] == _act["ct_id"]
                    and abs(_spans[-1]["end"] - _pts[-1]) < 0.001):
                _spans[-1]["end"] = None
            else:
                _spans.append({"kind": _act["kind"],
                               "name": _act["name"],
                               "ct_id": _act["ct_id"],
                               "start": _pts[-1], "end": None})
    # نسبت‌دهی دوباره: رویدادی که ct ثبت‌شده‌اش در زمان خودش
    # فعال نیست ولی سند دیگری فعال است، مال سند فعال است (ثبت
    # pdfContent سند تازه ممکن است نرسیده باشد و نگاشت nsId روی
    # سند قبلی مانده باشد)؛ رویداد بدون ct هم به سند فعال
    # زمان خودش نسبت داده می‌شود. رویداد هرگز به‌خاطر نبود ثبت
    # دور انداخته نمی‌شود.
    _doc_spans = [_sp for _sp in _spans
                  if _sp["kind"] == "document"]
    def _span_at(_t, _ct=None):
        for _sp in _doc_spans:
            if _ct is not None and _sp["ct_id"] != _ct:
                continue
            if _sp["start"] <= _t and (_sp["end"] is None
                                       or _t < _sp["end"]):
                return _sp
        return None
    _changes = [(_t, _p, (_ct if _span_at(_t, _ct) is not None
                          else ((_span_at(_t) or {}).get("ct_id")
                                if _span_at(_t) else _ct)), _tp, _bp)
                for _t, _p, _ct, _tp, _bp in _changes]
    intervals = []
    notes = []
    _has_doc_span = False
    _has_whiteboard_span = False
    _applied_changes = set()
    _any_page_event_span = False
    _any_fallback_span = False
    for _sp in _spans:
        if _sp["kind"] == "document":
            _has_doc_span = True
            # فقط تغییرهای همان سند (ct_id برابر؛ رویداد
            # بدون ct_id برای همه سندها حساب می‌شود).
            _mine = [(_t, _p, _tp, _bp)
                     for _t, _p, _ct, _tp, _bp in _changes
                     if _ct is None or _ct == _sp["ct_id"]]
            _in = [(_t, _p, _tp, _bp) for _t, _p, _tp, _bp in _mine
                   if _sp["start"] <= _t and (_sp["end"] is None
                                             or _t < _sp["end"])]
            for _t, _p, _tp, _bp in _in:
                _applied_changes.add((_t, _p, _sp["ct_id"]))
            _cur_start = _sp["start"]
            _cur_t = _cur_b = None
            # صفحه شروع بازه از آخرین رویداد قبل/در شروع بازه
            # می‌آید (رویداد اول معمولاً قبل از فعال‌سازی سند است؛
            # مثلاً tPgNum=0 در 0.092 ثانیه و شروع بازه 0.257).
            _before = [(_t, _p, _tp, _bp)
                       for _t, _p, _tp, _bp in _mine
                       if _t <= _sp["start"]]
            if _before:
                _cur_page = _before[-1][1]
                _cur_t, _cur_b = _before[-1][2], _before[-1][3]
                _cur_source = "page_event"
                _applied_changes.add(
                    (_before[-1][0], _before[-1][1], _sp["ct_id"]))
            else:
                _cur_page = 1
                _cur_source = "fallback_first_page"
            if _in or _before:
                _any_page_event_span = True
            else:
                _any_fallback_span = True
            for _t, _p, _tp, _bp in _in:
                if _t - _cur_start >= 0.05:
                    intervals.append(
                        {"kind": "document", "name": _sp["name"],
                         "ct_id": _sp["ct_id"], "page": _cur_page,
                         "t_page": _cur_t, "b_page": _cur_b,
                         "page_source": _cur_source,
                         "start": _cur_start, "end": _t})
                _cur_start = _t
                _cur_page = _p
                _cur_t, _cur_b = _tp, _bp
                _cur_source = "page_event"
            if _sp["end"] is None or _sp["end"] - _cur_start >= 0.05:
                intervals.append(
                    {"kind": "document", "name": _sp["name"],
                     "ct_id": _sp["ct_id"], "page": _cur_page,
                     "t_page": _cur_t, "b_page": _cur_b,
                     "page_source": _cur_source,
                     "start": _cur_start, "end": _sp["end"]})
        else:
            if _sp["kind"] == "whiteboard":
                _has_whiteboard_span = True
            intervals.append({"kind": _sp["kind"], "name": _sp["name"],
                              "ct_id": _sp["ct_id"], "page": None,
                              "page_source": None,
                              "start": _sp["start"], "end": _sp["end"]})
    # ادغام بازه‌های پشت‌سرهم یکسان (مثلاً تغییر صفحه به همان صفحه‌ای
    # که بود).
    _merged = []
    for _iv in intervals:
        if (_merged and _merged[-1]["kind"] == _iv["kind"]
                and _merged[-1]["name"] == _iv["name"]
                and _merged[-1]["ct_id"] == _iv["ct_id"]
                and _merged[-1]["page"] == _iv["page"]
                and _merged[-1]["page_source"] == _iv["page_source"]
                and _merged[-1]["end"] is not None
                and abs(_merged[-1]["end"] - _iv["start"]) < 0.001):
            _merged[-1]["end"] = _iv["end"]
        else:
            _merged.append(dict(_iv))
    intervals = _merged
    if _acts:
        notes.append("محتوای فعال از رویدادهای فعال‌سازی setContentSo "
                     "آمده است (تغییر تکراری همان محتوا یا share تازه "
                     "بعد از فهرست اولیه share pod)؛ محتواهای "
                     "ازقبل‌بارگذاری‌شده‌ای که فعال نشدند نشان داده "
                     "نمی‌شوند.")
    elif _segs:
        notes.append("هیچ رویداد فعال‌سازی محتوایی در این ضبط نیست؛ "
                     "محتوای فعال با استنتاج «آخرین محتوای "
                     "shareشده» حدس زده شده و ممکن است سند اشتباه "
                     "باشد.")
    if _has_doc_span and not _changes:
        notes.append("زمان‌بندی دقیق صفحه‌ها در این ضبط نیست (سرور هیچ "
                     "رویداد تغییر صفحه setPdfContentSo نفرستاد)؛ برای "
                     "هر سند، صفحه اول (جلد) در تمام بازه فعال آن نشان "
                     "داده می‌شود.")
    if _has_doc_span and _any_page_event_span:
        notes.append("زمان‌بندی صفحه‌ها از رویدادهای تغییر صفحه "
                     "(setPdfContentSo) آمده است؛ صفحه‌ها با جلو رفتن "
                     "استاد در ویدیو عوض می‌شوند.")
    if _has_doc_span and _changes and _any_fallback_span:
        notes.append("برای سندی که رویداد تغییر صفحه نداشت، صفحه اول "
                     "(جلد) در تمام بازه فعال آن نشان داده می‌شود.")
    if _has_whiteboard_span:
        notes.append("وایت‌برد در بازه‌هایی فعال بود؛ خطوط و نوشته‌های "
                     "آن در داده ضبط نیست و نمی‌توان آن را رندر کرد — "
                     "آن بازه‌ها سیاه می‌مانند.")
    if _changes and len(_applied_changes) < len(_changes):
        notes.append(f"{len(_changes) - len(_applied_changes)} رویداد تغییر "
                     "صفحه وقتی رسید که هیچ سندی فعال نبود و نادیده "
                     "گرفته شد.")
    if not intervals:
        notes.append("هیچ محتوای فعالی (سند/وایت‌برد/اسکرین‌شیر) در "
                     "خط زمانی نیست؛ ویدیو سراسر سیاه می‌ماند.")
    return intervals, notes


def build_slide_image_segments(timeline, pdf_by_ctid, images_dir,
                               dpi=PDF_RENDER_DPI):
    """از روی خط زمانی محتوای فعال، برای هر بازه سند تصویر
    صفحه لازم را رندر می‌کند و سگمنت‌های تصویری تایم‌لاین را
    می‌سازد. pdf_by_ctid: {ct_id: {"pdf_path"|"pptx_path", "name",
    "pages", "ok"}} از thread دانلود. صفحه ۱ برای بازه‌های
    fallback و صفحه رویداد برای بازه‌های page_event رندر می‌شود؛
    هر (سند، صفحه) فقط یک بار رندر می‌شود. PPTX اول با soffice به
    PDF تبدیل می‌شود؛ اگر soffice نیست، آن سند در failed می‌آید با
    علت صریح. برمی‌گرداند (image_segments, report): image_segments
    لیستی از {image_path, start, end, document, ct_id, page,
    page_source} و report با rendered/failed/notes."""
    _segments = []
    _rendered = []
    _failed = []
    _failed_keys = set()
    _render_attempts = []
    _cache = {}
    _converted = {}

    def _add_failed(_item):
        # شکست یکسان (همان سند/صفحه/علت) فقط یک بار گزارش
        # می‌شود؛ در اجرای قبلی همان خط دو بار در پیام نهایی آمد.
        _k = (_item.get("ct_id"), _item.get("page"),
              _item.get("reason"))
        if _k in _failed_keys:
            return
        _failed_keys.add(_k)
        _failed.append(_item)
    for _iv in (timeline or []):
        if _iv.get("kind") != "document":
            continue
        _ct = _iv.get("ct_id")
        _page = _iv.get("page") or 1
        _name = _iv.get("name")
        _entry = None
        if (pdf_by_ctid or {}).get(_ct) is not None:
            _entry = pdf_by_ctid[_ct]
        else:
            for _v in (pdf_by_ctid or {}).values():
                if isinstance(_v, dict) and _v.get("name") == _name:
                    _entry = _v
                    break
        if _entry is None:
            _add_failed({"document": _name, "ct_id": _ct,
                            "page": _page,
                            "reason": "PDF دانلود نشده است"})
            continue
        # صفحه رویداد به تعداد صفحه‌های PDF محدود می‌شود
        # (tPgNum+1 ممکن است از آخر سند رد شود).
        _pages = _entry.get("pages") or 0
        if _pages and _page > _pages:
            _page = int(_pages)
        _pdf = _entry.get("pdf_path")
        if not _pdf and _entry.get("pptx_path"):
            if _ct not in _converted:
                _conv_pdf, _conv_reason, _conv_att = \
                    convert_pptx_to_pdf_detailed(
                        _entry["pptx_path"], images_dir)
                _converted[_ct] = (_conv_pdf, _conv_reason)
                for _a in _conv_att:
                    _render_attempts.append(
                        {"document": _name, "ct_id": _ct, **_a})
            _pdf, _conv_reason = _converted.get(_ct, (None, None))
            if not _pdf:
                _add_failed(
                    {"document": _name, "ct_id": _ct, "page": _page,
                     "reason": _conv_reason or
                     "تبدیل PPTX به PDF نشد"})
                continue
        if not _pdf or not os.path.exists(_pdf):
            # علت دقیق دانلود (آدرس نبود / ناقص ماند / ...)
            # در پیام نهایی می‌آید، نه فقط «در دسترس نیست».
            _add_failed({"document": _name, "ct_id": _ct,
                            "page": _page,
                            "reason": _entry.get("error")
                            or "فایل PDF در دسترس نیست"})
            continue
        _key = (_ct, _page)
        if _key not in _cache:
            _img, _att = render_pdf_page_detailed(
                _pdf, _page, images_dir, dpi=dpi)
            _cache[_key] = _img
            for _a in _att:
                _render_attempts.append(
                    {"document": _name, "ct_id": _ct,
                     "page": _page, **_a})
                if not _img:
                    log(f"  رندر اسلاید «{_name}» صفحه {_page} با "
                        f"{_a.get('tool')} نشد "
                        f"(کد خروج {_a.get('returncode')}"
                        + (f"، {_a.get('error')}" if _a.get("error")
                           else "")
                        + (f": {_a.get('stderr_tail')}"
                           if _a.get("stderr_tail") else "")
                        + ")")
            if _img:
                _rendered.append({"document": _name, "ct_id": _ct,
                                  "page": _page,
                                  "image": os.path.basename(_img)})
            elif not tool_path("pdftoppm"):
                _add_failed({"document": _name, "ct_id": _ct,
                                "page": _page,
                                "reason": "pdftoppm (poppler) نصب نیست "
                                          "(Arch: sudo pacman -S "
                                          "poppler)"})
                continue
        _img = _cache.get(_key)
        if not _img:
            _last_err = ""
            for _a in reversed(_render_attempts):
                if _a.get("ct_id") == _ct and _a.get("page") == _page:
                    _last_err = (_a.get("stderr_tail")
                                 or _a.get("error") or "")
                    break
            _add_failed({"document": _name, "ct_id": _ct,
                            "page": _page,
                            "reason": "رندر صفحه %d نشد" % _page
                            + (" (%s)" % _last_err if _last_err
                               else "")})
            continue
        _segments.append({"image_path": _img, "start": _iv["start"],
                          "end": _iv.get("end"), "document": _name,
                          "ct_id": _ct, "page": _page,
                          "page_source": _iv.get("page_source")})
    _report = {"rendered": _rendered, "failed": _failed,
               "render_attempts": _render_attempts,
               "image_segments": len(_segments),
               "images_dir": str(images_dir)}
    return _segments, _report


class PdfDownloadThread(threading.Thread):
    """دانلود PDFهای share pod در یک thread جدا، حین ضبط:
    هر PDF_DOWNLOAD_POLL_SECONDS ثانیه فهرست سندهای درایور control
    را می‌خواند و هر سندی که download_url دارد و هنوز تلاش نشده را
    دانلود می‌کند (همان نشست؛ دانلود نباید تا پایان ضبط صبر کند،
    چون نشست ~۱ ساعت عمر دارد و ضبط طولانی ممکن است دیرتر تمام
    شود). thread daemon است؛ main() بعد از ضبط stop() می‌کند و با
    timeout join می‌گیرد. results: {ct_id: {name, ct_id, pdf_path/
    pptx_path, bytes, pages, ok, error, partial}}."""
    def __init__(self, get_documents, opener, host, slides_dir,
                 poll_seconds=PDF_DOWNLOAD_POLL_SECONDS, scheme="https",
                 refresh_opener=None):
        super().__init__(daemon=True)
        self.get_documents = get_documents
        self.opener = opener
        self.host = host
        self.slides_dir = str(slides_dir)
        self.poll_seconds = poll_seconds
        self.scheme = scheme
        # اگر نشست دانلود مرد، opener تازه از این callback
        # گرفته می‌شود (تلاش بعدی دانلود سند با آن انجام می‌شود).
        self.refresh_opener = refresh_opener
        self.stop_event = threading.Event()
        self.results = {}
        self.attempted = set()
        # سندهایی که هنوز downloadUrl ندارند: attempted نمی‌شوند،
        # چون رویداد بعدی همان ctID ممکن است آدرس را بیاورد
        # (Arzyaabi.pptx)؛ در پایان ضبط با علت و کلیدهای رویداد
        # در results ثبت می‌شوند.
        self.pending_no_url = {}

    def stop(self):
        self.stop_event.set()

    def run(self):
        try:
            os.makedirs(self.slides_dir, exist_ok=True)
        except OSError:
            return
        while not self.stop_event.is_set():
            try:
                self._poll_once()
            except Exception:
                pass
            self.stop_event.wait(self.poll_seconds)
        # آخرین poll بعد از توقف: رویدادهای دیررس (از جمله
        # downloadUrl سندی که اول نداشت) جا نمانند؛ بعد سندهای
        # بدون آدرس با علت صریح ثبت می‌شوند.
        try:
            self._poll_once()
        except Exception:
            pass
        self._finalize_no_url()

    def _finalize_no_url(self):
        """سندهایی که تا پایان ضبط هیچ downloadUrlای در هیچ
        رویدادی نداشتند، با نام و علت و کلیدهای رویداد در results
        می‌مانند (پیام نهایی نامشان را می‌گوید؛ تشخیص بعدی از
        event_keys ممکن است). URL حدس زده نمی‌شود."""
        for _key, _pend in list(self.pending_no_url.items()):
            if _key in self.results:
                continue
            self.results[_key] = {
                "name": _pend.get("name"), "ct_id": _pend.get("ct_id"),
                "pdf_path": None, "pptx_path": None, "bytes": 0,
                "pages": 0, "ok": False,
                "error": ("آدرس دانلود در هیچ رویدادی نبود "
                          "(downloadUrl در رویدادهای این سند "
                          "نیامد)"),
                "partial": False, "via": None, "attempts": [],
                "content_length": None, "valid": False,
                "download_url_missing": True,
                "event_keys": _pend.get("event_keys"),
                "document_fields": _pend.get("document_fields")}
            log(f"  دانلود سند «{_pend.get('name')}» نشد: آدرس "
                "دانلود در هیچ رویدادی نبود.")
        self.pending_no_url = {}

    def _poll_once(self):
        try:
            _docs = self.get_documents() or []
        except Exception:
            return
        # شکار downloadUrl در همهٔ سگمنت‌های همان ctID:
        # سند ممکن است چند سگمنت داشته باشد (share/delete/share)
        # و آدرس فقط در یکی از رویدادها آمده باشد.
        _url_by_key = {}
        _keys_by_key = {}
        _fields_by_key = {}
        for _d in _docs:
            if not isinstance(_d, dict) or _d.get("kind") != "document":
                continue
            _ct = _d.get("ctID")
            _key = _ct if _ct is not None else _d.get("name")
            if _d.get("download_url") and _key not in _url_by_key:
                _url_by_key[_key] = _d["download_url"]
            if _d.get("event_keys") and _key not in _keys_by_key:
                _keys_by_key[_key] = _d["event_keys"]
            if _d.get("document_fields") and _key not in \
                    _fields_by_key:
                _fields_by_key[_key] = _d["document_fields"]
        for _d in _docs:
            if not isinstance(_d, dict):
                continue
            if _d.get("kind") != "document":
                continue
            _ct = _d.get("ctID")
            _key = _ct if _ct is not None else _d.get("name")
            if _key in self.attempted:
                continue
            _url = _d.get("download_url") or _url_by_key.get(_key)
            if not _url:
                # مسیر خود سرور در theUrl (نه URL حدسی): اگر
                # downloadUrl نیامد ولی theUrl مسیر هم‌میزبان
                # است، همان با اعتبارسنجی دانلود آزموده می‌شود.
                _tu = ((_d.get("document_fields") or {})
                       .get("theUrl")
                       or (_fields_by_key.get(_key) or {})
                       .get("theUrl"))
                if isinstance(_tu, str) and _tu.startswith("/"):
                    _url = _tu
            _name = _d.get("name") or "document.pdf"
            if not _url:
                # هنوز آدرس ندارد: attempted نمی‌شود تا رویداد
                # بعدی همان سند شانس بیاورد؛ فقط برای گزارش
                # پایانی نگه داشته می‌شود.
                self.pending_no_url[_key] = {
                    "name": _name, "ct_id": _ct,
                    "event_keys": _d.get("event_keys")
                    or _keys_by_key.get(_key),
                    "document_fields": _d.get("document_fields")
                    or _fields_by_key.get(_key)}
                continue
            self.pending_no_url.pop(_key, None)
            self.attempted.add(_key)
            _is_pptx = str(_name).lower().endswith((".pptx", ".ppt"))
            _fname = safe_slide_filename(_name, _ct)
            _path = os.path.join(self.slides_dir, _fname)
            _res = download_share_pod_pdf(
                _url, self.host, self.opener, _path,
                scheme=self.scheme,
                refresh_opener=self.refresh_opener)
            _pages = int(_res.get("pages") or 0)
            if _res.get("ok") and not _is_pptx and not _pages:
                _pages = pdf_page_count(_path)
            self.results[_key] = {
                "name": _name, "ct_id": _ct,
                "pdf_path": _path if (_res.get("ok") and not _is_pptx)
                else None,
                "pptx_path": _path if (_res.get("ok") and _is_pptx)
                else None,
                "bytes": _res.get("bytes", 0), "pages": _pages,
                "ok": bool(_res.get("ok")), "error": _res.get("error"),
                "partial": bool(_res.get("partial")),
                "via": _res.get("via"),
                "attempts": _res.get("attempts") or [],
                "content_length": _res.get("content_length"),
                "valid": bool(_res.get("valid")),
                "download_url_missing": False,
                "event_keys": _d.get("event_keys")
                or _keys_by_key.get(_key),
                "document_fields": _d.get("document_fields")
                or _fields_by_key.get(_key)}
            log(f"  دانلود PDF «{_name}»: "
                f"{'انجام شد' if _res.get('ok') else 'نشد'}"
                f" ({_res.get('bytes', 0)} بایت"
                f"{', ' + str(_pages) + ' صفحه' if _pages else ''}"
                f"{' — ' + str(_res.get('error')) if _res.get('error') else ''})")

def _ns_stream_info(driver):
    """اطلاعات استریم برای بازسازی: nsId -> {streamType,
    streamName, start}؛ از media_played درایور (هر استریم playشده)
    + index_streams (استریم‌های ایندکس که play نشده‌اند — برای
    تشخیص no_slides_video و slide_data_streams، با کلید
    «index:<name>» چون nsId ندارند). start به ثانیه است."""
    info = {}
    if driver is None:
        return info
    for m in (driver.media_played or []):
        if m.get("nsId"):
            info[m["nsId"]] = {
                "streamType": m.get("streamType", ""),
                "streamName": m.get("streamName"),
                "start": m.get("start", 0.0)}
    _played_names = {v.get("streamName") for v in info.values()}
    for s in (driver.index_streams or []):
        name = s.get("streamName")
        if name and name not in _played_names:
            try:
                st = float(s.get("startTime") or 0) / 1000.0
            except (TypeError, ValueError):
                st = 0.0
            info["index:" + name] = {
                "streamType": s.get("streamType", ""),
                "streamName": name, "start": st}
    return info


def _verify_final_mp4(result, mp4_path):
    """راستی‌آزمایی فایل MP4 نهایی بعد از ساخت:
    ffprobe فایل نهایی را می‌خواند و کدک/پروفایل/سطح/pix_fmt/
    ابعاد/fps ویدیو و کدک/نرخ‌نمونه‌برداری/کانال صدا را در result
    می‌نویسد (final_video_codec و ...). اگر ترک ویدیو هست ولی
    کدکش H.264 نیست (یا pix_fmt آن yuv420p نیست، یا ارتفاعش
    1088 غیراستاندارد است)، یک بار re-encode تعمیری انجام
    می‌شود (libx264 High + AAC با 44100 Hz استریو) و دوباره
    بررسی می‌شود؛ اگر درست شد، فایل تعمیرشده جایگزین می‌شود و
    final_repaired=True می‌شود. اگر نشد، partial=True و یک هشدار
    صریح فارسی (vlc_warning) در result می‌ماند تا کاربر فایل
    غیرقابل‌پخش در VLC را بی‌خبر تحویل نگیرد."""
    def _fill():
        _fprobe = _probe_media_json(mp4_path) or {}
        for _s in _fprobe.get("streams", []):
            if _s.get("codec_type") == "video":
                result["final_video_codec"] = _s.get("codec_name")
                try:
                    _vw = int(_s.get("width") or 0)
                except (TypeError, ValueError):
                    _vw = 0
                try:
                    _vh = int(_s.get("height") or 0)
                except (TypeError, ValueError):
                    _vh = 0
                if _vw:
                    result["final_video_width"] = _vw
                if _vh:
                    result["final_video_height"] = _vh
                result["final_video_profile"] = _s.get("profile")
                try:
                    result["final_video_level"] = int(
                        _s.get("level") or 0) or None
                except (TypeError, ValueError):
                    pass
                result["final_video_pix_fmt"] = _s.get("pix_fmt")
                result["final_video_fps"] = _parse_fps(
                    _s.get("avg_frame_rate") or _s.get("r_frame_rate"))
            elif _s.get("codec_type") == "audio":
                result["final_audio_codec"] = _s.get("codec_name")
                result["final_audio_profile"] = _s.get("profile")
                try:
                    result["final_audio_rate"] = int(
                        _s.get("sample_rate") or 0) or None
                except (TypeError, ValueError):
                    pass
                try:
                    result["final_audio_channels"] = int(
                        _s.get("channels") or 0) or None
                except (TypeError, ValueError):
                    pass
    _fill()
    _has_video = bool(result.get("final_has_video"))
    _has_audio = bool(result.get("final_has_audio"))
    _vcodec = result.get("final_video_codec")
    _vprofile = str(result.get("final_video_profile") or "")
    _vpix = result.get("final_video_pix_fmt")
    _vh = result.get("final_video_height") or 0
    _acodec = result.get("final_audio_codec")
    _aprofile = str(result.get("final_audio_profile") or "")
    # قرارداد سازگاری صریح: H.264 High + yuv420p و
    # AAC-LC استریو 44100Hz. هر انحرافی یک بار با CPU تعمیر
    # می‌شود (اگر GPU خروجی ناسازگار داده باشد، همان GPU دوباره
    # همان را می‌دهد؛ تعمیر فقط در همین حالت نادر کند است).
    _video_bad = bool(_has_video and (
        _vcodec != "h264"
        or _vprofile.lower() != "high"
        or _vpix != "yuv420p"
        or _vh == 1088))
    _audio_bad = bool(_has_audio and (
        _acodec != "aac"
        or _aprofile.lower() not in ("lc", "aac lc", "aac-lc")
        or result.get("final_audio_rate") != 44100
        or result.get("final_audio_channels") != 2))
    result["codec_compatible"] = not (_video_bad or _audio_bad)
    if not (_video_bad or _audio_bad):
        return
    _reasons = []
    if _has_video and _vcodec != "h264":
        _reasons.append("کدک %s" % (_vcodec or "نامشخص"))
    if _has_video and _vprofile.lower() != "high":
        _reasons.append("پروفایل %s" % (_vprofile or "نامشخص"))
    if _has_video and _vpix != "yuv420p":
        _reasons.append("pix_fmt %s" % (_vpix or "نامشخص"))
    if _vh == 1088:
        _reasons.append("ارتفاع 1088")
    if _audio_bad:
        _reasons.append("صدا %s/%s" % (_acodec or "نامشخص",
                                       _aprofile or "نامشخص"))
    log("  هشدار: فایل نهایی استاندارد نیست (%s)؛ تلاش برای تعمیر "
        "با re-encode..." % "، ".join(_reasons))
    _repaired = str(mp4_path) + ".repaired.mp4"
    _cpu = {"name": "libx264", "device": None, "gpu": False}
    result["final_repair_encoder"] = "libx264"
    if _has_video:
        _argv = (["-i", mp4_path,
                  "-vf", _video_normalize_filter(
                      result.get("final_video_width"),
                      result.get("final_video_height"), _cpu)]
                 + video_encoder_args(_cpu))
        if _has_audio:
            _argv += audio_encoder_args()
        _argv += ["-movflags", "+faststart", _repaired]
    else:
        _argv = (["-i", mp4_path, "-map", "0:a"]
                 + audio_encoder_args()
                 + ["-movflags", "+faststart", _repaired])
    try:
        _rr = _run_ffmpeg(_argv, timeout=3600, log_output=True)
    except Exception as e:
        _rr = None
        result["final_repair_error"] = redact_text(str(e))
    if _rr is not None and _rr.returncode == 0 \
            and _file_size(_repaired) > 0:
        _rprobe = _probe_media_json(_repaired) or {}
        _rv = next((s for s in _rprobe.get("streams", [])
                    if s.get("codec_type") == "video"), None)
        _ra = next((s for s in _rprobe.get("streams", [])
                    if s.get("codec_type") == "audio"), None)
        _repair_ok = True
        if _has_video:
            _repair_ok = bool(
                _rv is not None
                and _rv.get("codec_name") == "h264"
                and str(_rv.get("profile") or "").lower() == "high"
                and _rv.get("pix_fmt") == "yuv420p")
        if _has_audio:
            _repair_ok = bool(_repair_ok and _ra is not None
                              and _ra.get("codec_name") == "aac")
        if _repair_ok:
            try:
                shutil.move(_repaired, mp4_path)
            except Exception:
                pass
            result["final_repaired"] = True
            result["codec_compatible"] = True
            result["final_repair_from_codec"] = _vcodec
            result["mp4_bytes"] = _file_size(mp4_path)
            _fill()
            return
        result["final_repair_error"] = (
            "repaired file still not H.264 High/yuv420p + AAC-LC")
    else:
        if "final_repair_error" not in result:
            result["final_repair_error"] = (
                (_rr.stderr or "").strip().splitlines()[-1]
                if _rr is not None and _rr.stderr else "ffmpeg error")
    try:
        os.remove(_repaired)
    except OSError:
        pass
    result["partial"] = True
    result["codec_compatible"] = False
    result["vlc_warning"] = (
        "کدک ویدیوی فایل نهایی H.264 نیست (%s است)؛ ممکن است در "
        "VLC باز نشود و فقط صدا پخش شود. فایل‌های خام (.frames.bin "
        "و .flv) سالم‌اند؛ با دستور زیر می‌شود فایل را تعمیر کرد: "
        "ffmpeg -i <فایل> -c:v libx264 -pix_fmt yuv420p -c:a aac "
        "<فایل-جدید>.mp4"
        % (_vcodec or "نامشخص"))


def _anchored_audio_wav(flv_path, frames_meta, out_wav, sample_rate):
    """صدای یک استریم را روی timestamp فریم‌هایش قفل می‌کند.

    علت ریشه‌ای ناهمگامی (آزمایش‌شده با ffmpeg واقعی): فیلترگراف
    تایم‌لاین صدای رمزگشایی‌شده را بر اساس تعداد نمونه پشت‌سرهم
    می‌چیند و فاصله‌های زمانی بین تگ‌های FLV را فشرده می‌کند.
    فریم Nellymoser این ضبط‌ها ۵۱۲ بایت داده = ۲۰۴۸ نمونه در
    ۲۲۰۵۰ هرتز = ۹۲٫۹ میلی‌ثانیه است، ولی span زمانی فریم‌ها
    بزرگ‌تر است (سکوت‌های وسط کلاس فریم ندارند)؛ پس صدا به‌تدریج
    جلو می‌افتاد (شواهد pjkr2p55u5j6: استریم اول span ‏۲۷۵۵٫۱
    ثانیه با ۲۸۲۳۰ فریم = فقط ۲۶۲۱٫۹ ثانیه نمونه، یعنی تا ۱۳۳
    ثانیه جلوافتادگی در انتهای استریم).

    این تابع FLV را به PCM خام رمزگشایی می‌کند و نمونه‌های هر
    فریم را دقیقاً سر نمونهٔ متناظر با timestamp خودش می‌نشاند؛
    جاهای بدون فریم سکوت می‌ماند. frames_meta لیست
    (timestamp_ms, body_len, body_first_byte) فریم‌های صدا به
    ترتیب timestamp است. فقط برای Nellymoser (هر بلوک ۶۴ بایتی
    = ۲۵۶ نمونه)؛ در غیر این صورت یا ناهمخوانی تعداد نمونه،
    None برمی‌گردد تا مسیر قبلی استفاده شود."""
    if not frames_meta or not sample_rate:
        return None
    sr = int(sample_rate)
    expected = []
    for _ts, _blen, _b0 in frames_meta:
        if (_b0 >> 4) != 6:  # کدک FLV شماره ۶ = Nellymoser
            return None
        _data = _blen - 1
        if _data <= 0 or _data % 64:
            return None
        expected.append(_data // 64 * 256)
    if not tool_path("ffmpeg"):
        return None
    try:
        r = subprocess.run(
            [tool_path("ffmpeg") or "ffmpeg", "-hide_banner", "-v", "error", "-i",
             str(flv_path), "-vn", "-ac", "1", "-ar", str(sr),
             "-f", "s16le", "-"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            timeout=1800, **_no_window_kwargs())
    except Exception:
        return None
    if r.returncode != 0 or not r.stdout:
        return None
    pcm = r.stdout
    total_samples = len(pcm) // 2
    want = sum(expected)
    # رمزگشا ممکن است چند نمونهٔ اول/آخر را کم‌وزیاد کند؛ اختلاف
    # بزرگ یعنی مدل نمونه‌به‌فریم درست نیست و نباید حدس زد.
    if abs(total_samples - want) > max(4096, want // 50):
        return None
    first_ts = frames_meta[0][0]
    last_ts = frames_meta[-1][0]
    span_samples = int(round((last_ts - first_ts) * sr / 1000.0)) \
        + expected[-1]
    out = bytearray(span_samples * 2)
    src = 0
    placed = 0
    gap_samples = 0
    for (_ts, _blen, _b0), _n in zip(frames_meta, expected):
        dst = int(round((_ts - first_ts) * sr / 1000.0))
        chunk = pcm[src * 2:(src + _n) * 2]
        src += _n
        if dst > placed:
            gap_samples += dst - placed
        # هم‌پوشانی کوچک: دم فریم قبلی با شروع فریم تازه بریده
        # می‌شود تا هیچ فریمی از timestamp خودش جلو نزند.
        end = min(dst + _n, span_samples)
        if end > dst:
            out[dst * 2:end * 2] = chunk[:(end - dst) * 2]
        placed = max(placed, end)
    try:
        with wave.open(str(out_wav), "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(sr)
            wf.writeframes(bytes(out))
    except Exception:
        return None
    return {"wav_path": str(out_wav), "sample_rate": sr,
            "frames": len(frames_meta),
            "decoded_seconds": round(want / sr, 3),
            "span_seconds": round(span_samples / sr, 3),
            "silence_inserted_seconds": round(gap_samples / sr, 3)}


def try_reconstruct(frames_path, flv_path, mp4_path, stream_info=None,
                    slide_event_streams=None, slide_event_count=0,
                    slide_image_segments=None,
                    timeline_total_seconds=None, completeness=None,
                    slide_render_failed=None, page_event_times=None):
    """بازسازی اجرای قبلی + اجرای قبلی + طبق PROTOCOL.md §5، هر فریم باینری
    [1B type][4B ts][4B nsIdLen][nsId][FLV tag body] است:
    - فریم‌ها به‌ازای هر nsId جدا می‌شوند، بر اساس timestamp مرتب
      می‌شوند و فقط timestampهای صعودی نگه داشته می‌شوند (§7).
    - ویدیوی VP6 تکه‌تکه (fragmentVideoPacket=true، مثل
      مرورگر) اول با reassemble_video_fragments بازچیده می‌شود:
      بدنه فرگمنت [0x00][remaining][داده] است و فقط ۲ بایت هدر
      دارد؛ الحاق body[2:] فریم کامل FLV (0x14/0x24) را می‌سازد.
      (اثبات: اسلاید کاملاً خوانا از ضبط واقعی محاسبات.)
    - بدنه هر فریم یا خودش یک تگ FLV کامل است (بایت اول 8/9/18) و
      همان‌طور نوشته می‌شود، یا داده تگ است و با هدر تگ FLV
      (type/dataSize/timestamp/streamID) بسته‌بندی می‌شود.
    - به‌ازای هر nsId یک FLV جدا (و MP4 تشخیصی جدا) ساخته می‌شود.
    فایل نهایی <stem>.mp4 دیگر «بزرگ‌ترین استریم» نیست؛
    تایم‌لاین پیوسته است:
      * ویدیو از استریم(های) screenshare + صدا از استریم(های)
        cameraVoip (همه سگمنت‌ها، با آفست مطلق تایم‌لاین)؛ ویدیوی
        دوربین هرگز در فایل نهایی نمی‌آید؛
      * هر جایی از کلاس که ویدیوی اسلاید نیست (قبل از اولین سگمنت،
        بین سگمنت‌ها، بعد از آخرین سگمنت، یا کل کلاس وقتی اصلاً
        screenshare نیست) با صفحه سیاه پر می‌شود تا ترک ویدیو
        پیوسته و هم‌مدت صدا باشد؛
      * اگر ویدیوی اسلاید قابل رمزگشایی نباشد، همان سگمنت‌ها سیاه
        می‌مانند و گزارش می‌گوید کدک ویدیو شناسایی نشد؛
      * اگر هیچ screenshareای نباشد، ویدیو سراسر سیاه است و پیام
        «در این ضبط ویدیوی اسلاید نیست؛ اسلایدها فقط به‌صورت داده
        (PDF) در ضبط‌اند» در گزارش می‌آید + استریم‌های داده‌ای که
        رویداد اسلاید داشته‌اند.
    slide_image_segments (تصویرهای اسلاید رندرشده از PDFها):
    در بازه فعال هر سند جای صفحه سیاه می‌نشینند (زیر ویدیوی
    اسکرین‌شیر)؛ اگر در ضبطی screenshare نباشد ولی تصویر اسلاید
    باشد، ویدیو دیگر سراسر سیاه نیست و partial هم نمی‌شود.
    stream_info: dict از ns_id به {streamType, streamName, start}
    (start به ثانیه، آفست مطلق در تایم‌لاین مدیا؛ از ایندکس/درایور).
    اگر stream_info نباشد، نوع استریم از روی ترکیب فریم‌ها حدس زده
    می‌شود (فقط-ویدیو = screenshare، فقط-صدا = cameraVoip) و start=0.
    اگر هیچ فریمی این چیدمان را نداشت، به heuristic قدیمی برمی‌گردد."""
    reset_build_progress()
    emit_build_progress(2.0, stage="build")
    _encoder_choice = current_video_encoder()
    log("  ساختن فایل: رمزگذار ویدیو %s (%s) — خروجی H.264 High، "
        "yuv420p، صدا AAC-LC استریو."
        % (_encoder_choice.get("name"),
           "GPU" if _encoder_choice.get("gpu") else "CPU"))
    payloads = read_frame_payloads(frames_path)
    if not payloads:
        return {"ok": False, "reason": "no binary frames captured"}
    parsed = []
    for p in payloads:
        f = parse_binary_frame(p)
        if f is not None:
            parsed.append(f)
    if not parsed:
        return _try_reconstruct_heuristic(payloads, flv_path, mp4_path)
    groups = {}
    for f in parsed:
        groups.setdefault(f["ns_id"], []).append(f)
    frag1 = sum(1 for f in parsed if f["type"] == 1)
    base, _ext = os.path.splitext(flv_path)
    mp4_base, _mext = os.path.splitext(mp4_path)
    stream_info = stream_info or {}
    streams = []
    for ns_id, frames in sorted(groups.items()):
        frames.sort(key=lambda x: x["timestamp_ms"])
        # فیلتر تکراری‌ها: فقط فریم‌هایی که timestamp و بدنه
        # یکسان دارند حذف می‌شوند (بازپخش/تکرار). فیلتر قبلی («فقط
        # timestamp صعودی») تگ‌های متفاوتی با timestamp یکسان را هم
        # حذف می‌کرد — مثل AVC sequence header و اولین keyframe در
        # ts=0 — و FLV ویدیو هیچ فریم قابل رمزگشایی‌ای نداشت (در
        # اجرای واقعی mohasebat هم فقط 1032 از 4037 فریم screenshare
        # نگه داشته شده بود). timestampهای مساوی در FLV قانونی‌اند.
        kept = []
        _seen = set()
        for f in frames:
            _key = (f["timestamp_ms"], f["body"])
            if _key in _seen:
                continue
            _seen.add(_key)
            kept.append(f)
        # بازچیدمان فریم‌های ویدیویی تکه‌تکه (fragmented VP6)
        # قبل از نوشتن تگ‌های FLV؛ صدا دست‌نخورده می‌ماند.
        kept, _reasm = reassemble_video_fragments(kept)
        # حذف دوباره‌ی تکراری‌ها بعد از بازچیدمان (دو گروه فرگمنت
        # ممکن است یک فریم یکسان بسازند).
        _seen2 = set()
        _kept2 = []
        for f in kept:
            _key2 = (f["timestamp_ms"], f["body"])
            if _key2 in _seen2:
                continue
            _seen2.add(_key2)
            _kept2.append(f)
        kept = _kept2
        data = bytearray(FLV_HEADER)
        for f in kept:
            body = f["body"]
            if len(body) >= 11 and body[0] in (8, 9, 18):
                data += body
                data += struct.pack(">I", len(body))
            else:
                tag_type = 8 if f["type"] == 3 else 9 if f["type"] == 4 else 18
                ts = f["timestamp_ms"]
                tag = (bytes([tag_type])
                       + len(body).to_bytes(3, "big")
                       + (ts & 0xFFFFFF).to_bytes(3, "big")
                       + bytes([(ts >> 24) & 0xFF]) + b"\x00\x00\x00" + body)
                data += tag
                data += struct.pack(">I", len(tag))
        s_flv = f"{base}.{ns_id}.flv"
        s_mp4 = f"{mp4_base}.{ns_id}.mp4"
        with open(s_flv, "wb") as fh:
            fh.write(bytes(data))
        conv = _probe_and_convert(
            s_flv, s_mp4, convert=False,
            encoder_choice=_encoder_choice)
        audio_frames = sum(1 for f in kept if f["type"] == 3)
        video_frames = sum(1 for f in kept if f["type"] == 4)
        # صدا روی timestamp فریم‌ها قفل می‌شود تا سکوت‌های وسط
        # کلاس فشرده نشوند و صدا از اسلایدها جلو نیفتد.
        _anchor = None
        if audio_frames:
            _meta = [(f["timestamp_ms"], len(f["body"]),
                      f["body"][0] if f["body"] else 0)
                     for f in kept if f["type"] == 3]
            _anchor = _anchored_audio_wav(
                s_flv, _meta, f"{base}.{ns_id}.anchored.wav",
                conv.get("audio_sample_rate") or 22050)
            if _anchor:
                log("  صدای %s روی timestamp فریم‌ها قفل شد: "
                    "نمونهٔ رمزگشایی %.1f ثانیه، span زمانی %.1f "
                    "ثانیه، سکوت سر جایش %.1f ثانیه."
                    % (ns_id, _anchor["decoded_seconds"],
                       _anchor["span_seconds"],
                       _anchor["silence_inserted_seconds"]))
        info = stream_info.get(ns_id) or {}
        stype = info.get("streamType")
        if not stype:
            # حدس fallback وقتی stream_info نیست: فقط-ویدیو =
            # screenshare، فقط-صدا = cameraVoip، هر دو = cameraVoip
            # (ویدیوی دوربین) — چون ویدیوی آن در فایل نهایی نمی‌آید.
            if video_frames and not audio_frames:
                stype = "screenshare"
            else:
                stype = "cameraVoip"
        try:
            start = float(info.get("start") or 0.0)
        except (TypeError, ValueError):
            start = 0.0
        first_ts = kept[0]["timestamp_ms"] if kept else 0
        last_ts = kept[-1]["timestamp_ms"] if kept else 0
        streams.append({"ns_id": ns_id, "frames": len(frames),
                        "frames_kept": len(kept),
                        "audio_frames": audio_frames,
                        "video_frames": video_frames,
                        "video_fragments": _reasm[
                            "fragmented_video_fragments"],
                        "video_frames_reassembled": _reasm[
                            "reassembled_video_frames"],
                        "video_frames_dropped_incomplete": _reasm[
                            "dropped_incomplete_video_frames"],
                        "video_frames_unfragmented": _reasm[
                            "unfragmented_video_frames"],
                        "first_ts_ms": first_ts,
                        "last_ts_ms": last_ts,
                        "stream_name": info.get("streamName"),
                        "stream_type": stype,
                        "start_seconds": start,
                        "flv_path": s_flv, "flv_bytes": len(data),
                        "anchored_wav_path": (_anchor or {}).get(
                            "wav_path"),
                        "audio_anchor": _anchor,
                        "mp4_path": conv.get("mp4_path"),
                        "mp4_bytes": conv.get("mp4_bytes"),
                        "ok": conv.get("ok", False),
                        "combined_ok": conv.get("combined_ok", False),
                        "audio_ok": conv.get("audio_ok", False),
                        "audio_mp4_path": conv.get("audio_mp4_path"),
                        "video_ok": conv.get("video_ok", False),
                        "video_mp4_path": conv.get("video_mp4_path"),
                        "video_decodable": conv.get("video_decodable",
                                                    False),
                        "video_width": conv.get("video_width", 0),
                        "video_height": conv.get("video_height", 0),
                        "video_fps": conv.get("video_fps"),
                        "video_codec_name": conv.get("video_codec_name"),
                        "audio_codec_name": conv.get("audio_codec_name"),
                        "source_video_codec_name": conv.get(
                            "source_video_codec_name"),
                        "source_audio_codec_name": conv.get(
                            "source_audio_codec_name"),
                        "output_video_width": conv.get("output_video_width"),
                        "output_video_height": conv.get(
                            "output_video_height"),
                        "output_video_fps": conv.get("output_video_fps"),
                        "output_video_profile": conv.get(
                            "output_video_profile"),
                        "output_video_level": conv.get("output_video_level"),
                        "output_video_pix_fmt": conv.get(
                            "output_video_pix_fmt"),
                        "output_audio_sample_rate": conv.get(
                            "output_audio_sample_rate"),
                        "output_audio_channels": conv.get(
                            "output_audio_channels"),
                        "audio_sample_rate": conv.get("audio_sample_rate"),
                        "audio_channels": conv.get("audio_channels"),
                        "ffmpeg_mode": conv.get("ffmpeg_mode"),
                        "probe_only": conv.get("probe_only", False),
                        "diagnostic_encode_skipped": bool(
                            conv.get("probe_only")),
                        "ffprobe": conv.get("ffprobe"),
                        "reason": conv.get("reason"),
                        "ffmpeg_copy_stderr": conv.get("ffmpeg_copy_stderr"),
                        "ffmpeg_reencode_stderr": conv.get(
                            "ffmpeg_reencode_stderr")})
    emit_build_progress(8.0, stage="build")
    result = {"ok": False, "partial": False,
              "video_encoder": _encoder_choice,
              "encoder_used": _encoder_choice.get("name"),
              "completeness": completeness,
              "method": "parsed binary frames per nsId (PROTOCOL.md §5)",
              "flv_path": flv_path, "streams": streams,
              "fragment_type1_frames": frag1,
              "payload_count": len(payloads),
              "parsed_frames": len(parsed)}
    # خلاصه بازچیدمان ویدیوی تکه‌تکه روی همه استریم‌ها.
    result["video_reassembly"] = {
        "fragmented_video_fragments": sum(
            s.get("video_fragments", 0) for s in streams),
        "reassembled_video_frames": sum(
            s.get("video_frames_reassembled", 0) for s in streams),
        "dropped_incomplete_video_frames": sum(
            s.get("video_frames_dropped_incomplete", 0)
            for s in streams),
        "unfragmented_video_frames": sum(
            s.get("video_frames_unfragmented", 0) for s in streams)}
    if result["video_reassembly"]["fragmented_video_fragments"]:
        result["fragmented_video_note"] = (
            "ویدیوی VP6 به‌صورت تکه‌تکه (fragmented) رسیده بود؛ "
            "فرگمنت‌ها با فرمت [0x00][remaining][داده] بازچیده شدند "
            " و فریم کامل FLV ساخته شد.")
    if frag1:
        result["fragment_note"] = (
            f"{frag1} frame(s) with type 1 (fragment) — handshake used "
            "fragmentVideoPacket=true like the browser; PROTOCOL.md §3 says "
            "false gives clean unfragmented VP6. Retry with "
            "--fragment-video-packet false if the FLV does not decode.")
    # بزرگ‌ترین استریم، <stem>.flv ترکیبی (خام) هم می‌گیرد — فقط
    # برای عیب‌یابی/تعمیر بعدی؛ فایل نهایی MP4 جدا ساخته می‌شود.
    best = max(streams, key=lambda s: s["flv_bytes"])
    try:
        shutil.copyfile(best["flv_path"], flv_path)
    except Exception:
        pass
    result["flv_bytes"] = best["flv_bytes"]
    result["best_ns_id"] = best["ns_id"]

    # --- سگمنت‌های تایم‌لاین ---
    def _seg_end(s):
        span = (s["last_ts_ms"] - s["first_ts_ms"]) / 1000.0
        return s["start_seconds"] + max(0.0, span)

    audio_streams = [s for s in streams if s["audio_frames"] > 0]
    audio_segments = [
        {"ns_id": s["ns_id"],
         "flv_path": s.get("anchored_wav_path") or s["flv_path"],
         "start": s["start_seconds"], "end": _seg_end(s),
         "audio_frames": s["audio_frames"]}
        for s in sorted(
            (s for s in audio_streams
             if s["stream_type"] == "cameraVoip"),
            key=lambda x: (x["start_seconds"], x["ns_id"]))]
    if not audio_segments and audio_streams:
        # اگر stream_info نوع را نگفته بود، هر استریم صدادار را بگیر.
        audio_segments = [
            {"ns_id": s["ns_id"],
             "flv_path": s.get("anchored_wav_path") or s["flv_path"],
             "start": s["start_seconds"], "end": _seg_end(s),
             "audio_frames": s["audio_frames"]}
            for s in sorted(audio_streams,
                            key=lambda x: (x["start_seconds"], x["ns_id"]))]
    screenshare_streams = [s for s in streams
                           if s["stream_type"] == "screenshare"]
    video_segments = [
        {"ns_id": s["ns_id"], "flv_path": s["flv_path"],
         "start": s["start_seconds"], "end": _seg_end(s),
         "video_frames": s["video_frames"]}
        for s in sorted(
            (s for s in screenshare_streams
             if s["video_frames"] > 0 and s["video_decodable"]),
            key=lambda x: (x["start_seconds"], x["ns_id"]))]
    has_screenshare = bool(screenshare_streams)
    # ایندکس ممکن است استریم screenshare داشته باشد که اصلاً فریم
    # باینری نداده (پس در groups نیست)؛ آن را از stream_info بخوان —
    # وگرنه پیام «ویدیوی اسلاید نیست» اشتباه می‌شود (ویدیو هست، فقط
    # فریم نرسیده).
    index_has_screenshare = any(
        (v or {}).get("streamType") == "screenshare"
        for v in stream_info.values())
    screenshare_has_video = any(s["video_frames"] > 0
                                for s in screenshare_streams)
    video_undecodable = bool(
        has_screenshare and screenshare_has_video and not video_segments)
    video_no_frames = bool(index_has_screenshare and not has_screenshare)
    no_slides_video = not (has_screenshare or index_has_screenshare)
    # استریم‌های داده (share-pod) که اسلاید PDF را حمل می‌کنند:
    # نوعشان نه cameraVoip است نه screenshare (مثل f1content1).
    slide_data_streams = sorted({
        (stream_info.get(s["ns_id"]) or {}).get("streamName")
        or s["ns_id"]
        for s in streams
        if s["stream_type"] not in ("cameraVoip", "screenshare")})
    # استریم‌های داده از stream_info (در media_played درایور) — این‌ها
    # فریم باینری ندارند و در groups نیستند، ولی اسلاید PDF را حمل
    # می‌کنند (f1content1/f1stage2).
    for _v in stream_info.values():
        if (_v or {}).get("streamType") not in ("cameraVoip",
                                                "screenshare"):
            if (_v or {}).get("streamName"):
                slide_data_streams.append(_v["streamName"])
    slide_data_streams = sorted(set(slide_data_streams))
    if slide_event_streams:
        slide_data_streams = sorted(set(slide_data_streams)
                                    | set(slide_event_streams))
    result["video_ns_ids"] = [v["ns_id"] for v in video_segments]
    result["audio_ns_ids"] = [a["ns_id"] for a in audio_segments]
    result["video_segments"] = [
        {"ns_id": v["ns_id"], "start": round(v["start"], 3),
         "end": round(v["end"], 3)} for v in video_segments]
    result["audio_segments"] = [
        {"ns_id": a["ns_id"], "start": round(a["start"], 3),
         "end": round(a["end"], 3)} for a in audio_segments]
    result["no_slides_video"] = no_slides_video
    result["video_undecodable"] = video_undecodable
    result["video_no_frames"] = video_no_frames
    if video_no_frames:
        result["video_codec_note"] = (
            "استریم اسکرین‌شیر در ایندکس ضبط هست، ولی هیچ فریم "
            "باینری‌ای از آن نرسید؛ ویدیوی نهایی سراسر سیاه است و "
            "فقط صدا دارد.")
    result["slide_data_streams"] = slide_data_streams
    result["slide_events_seen"] = bool(slide_event_count)
    result["slide_event_streams"] = sorted(slide_event_streams or [])
    result["slide_event_count"] = int(slide_event_count or 0)
    media_total_seconds = None
    if audio_segments:
        media_total_seconds = max(a["end"] for a in audio_segments)
    elif video_segments:
        media_total_seconds = max(v["end"] for v in video_segments)
    elif streams:
        media_total_seconds = max(_seg_end(s) for s in streams)
    # اسلایدها سر وقت کلاس خودشان می‌مانند و جای خالی
    # سکوت/سیاه است، نه اینکه همه‌چیز به عقب فشرده شود.
    # انتهای تایم‌لاین سقف دارد: حداکثرِ انتهای واقعی
    # صدا/مدیا و انتهای بازه‌های اسلاید + حداکثر ۱ ثانیه دم؛ مدت
    # ایندکس (با padding چندثانیه‌ای‌اش) دیگر هدف نیست و فایل از
    # کلاس واقعی بلندتر نمی‌شود.
    # بازهٔ اسلاید باز (end=None، یا پایانش دقیقاً انتهای
    # ایندکس است و هیچ رویداد صفحه‌ای آن را نبسته) انتهای واقعی
    # نیست و تایم‌لاین را جلو نمی‌برد؛ بازهٔ بسته و زمان رویداد
    # صفحه بعد از انتهای صدا محتوای واقعی‌اند.
    _slide_ends = []
    _open_slide_ends = []
    _page_event_ends = [float(_t) for _t in (page_event_times or [])
                        if isinstance(_t, (int, float)) and _t > 0]
    for _im in (slide_image_segments or []):
        if not isinstance(_im, dict):
            continue
        if _im.get("page_source") == "page_event":
            try:
                _page_event_ends.append(float(_im.get("start") or 0))
            except (TypeError, ValueError):
                pass
        if _im.get("end") is None:
            _open_slide_ends.append(
                float(timeline_total_seconds)
                if timeline_total_seconds else 0.0)
            continue
        try:
            _e = float(_im["end"])
        except (TypeError, ValueError):
            continue
        if (timeline_total_seconds
                and abs(_e - float(timeline_total_seconds)) < 0.01
                and _im.get("page_source") != "page_event"):
            _open_slide_ends.append(_e)
        else:
            _slide_ends.append(_e)
    _video_ends = [v["end"] for v in video_segments]
    total_seconds = timeline_end_cap(
        media_total_seconds,
        slide_ends=_slide_ends,
        timeline_total_seconds=timeline_total_seconds,
        open_slide_ends=_open_slide_ends,
        page_event_ends=_page_event_ends,
        screenshare_ends=_video_ends)
    # دم گمشدهٔ اثبات‌نشده: تایم‌لاین تا انتهای کلاس (ایندکس)
    # ادامه دارد و جایش سکوت + آخرین اسلاید/سیاه می‌نشیند؛
    # فایل بی‌صدا در ۵۸ دقیقه بریده نمی‌شود و کمبود در پیام
    # نهایی گفته می‌شود. دم سکوت اثبات‌شده (missing=0) مثل قبل
    # با سقف مدیای واقعی بریده می‌شود.
    if timeline_total_seconds:
        # تایم‌لاین تا انتهای ایندکس (مدت کلاس) ادامه دارد؛ دم
        # دریافت‌نشده با سکوت + آخرین اسلاید/سیاه پر می‌شود و
        # فایل بی‌صدا در انتهای مدیا بریده نمی‌شود.
        _idx_total = round(float(timeline_total_seconds), 3)
        if total_seconds is None or _idx_total > total_seconds:
            result["timeline_extended_to_index"] = True
        total_seconds = max(total_seconds or 0.0, _idx_total)
        if media_total_seconds is not None and \
                _idx_total - float(media_total_seconds) > \
                SEGMENT_HANDOVER_TOLERANCE_SECONDS:
            result["tail_unreceived_range"] = [
                round(float(media_total_seconds), 3), _idx_total]
            result["tail_unreceived_seconds"] = round(
                _idx_total - float(media_total_seconds), 3)
    result["audio_silence_ranges"] = audio_gap_ranges(
        audio_segments, total_seconds)
    result["media_total_seconds"] = media_total_seconds
    result["timeline_total_seconds"] = total_seconds
    result["total_seconds"] = total_seconds
    # سگمنت‌های تصویری اسلاید: end=None یعنی تا پایان کلاس؛
    # بازه‌های بیرون [0, total] یا کوتاه‌تر از اجرای قبلی ثانیه رد می‌شوند.
    _img_segs = []
    for _im in (slide_image_segments or []):
        if not isinstance(_im, dict) or not _im.get("image_path"):
            continue
        try:
            _s = max(0.0, float(_im.get("start") or 0.0))
            _e = _im.get("end")
            _e = float(total_seconds) if _e is None else float(_e)
        except (TypeError, ValueError):
            continue
        if total_seconds and _s >= float(total_seconds):
            continue
        if _e - _s < 0.05:
            continue
        _img_segs.append({"image_path": _im["image_path"],
                          "start": _s,
                          "end": min(_e, float(total_seconds))
                          if total_seconds else _e,
                          "document": _im.get("document"),
                          "page": _im.get("page"),
                          "page_source": _im.get("page_source")})
    result["slide_images"] = {
        "rendered": bool(_img_segs),
        "count": len(_img_segs),
        "intervals": [{"document": _i.get("document"),
                       "page": _i.get("page"),
                       "page_source": _i.get("page_source"),
                       "start": round(_i["start"], 3),
                       "end": round(_i["end"], 3)}
                      for _i in _img_segs]}
    if no_slides_video:
        if _img_segs:
            result["slide_message"] = (
                "در این ضبط ویدیوی اسکرین‌شیر نیست، ولی اسلایدهای PDF "
                "در ویدیو رندر شدند")
        elif slide_render_failed:
            # اسلاید هست و دانلود هم شده، ولی رندرش نشد؛
            # پیام نباید طوری باشد که انگار کلاس اسلاید نداشته.
            _f0 = slide_render_failed[0] or {}
            result["slide_message"] = (
                "اسلایدهای این ضبط دانلود شدند، ولی رندرشان در "
                "ویدیو نشد"
                + (f" («{_f0.get('document')}»: {_f0.get('reason')})"
                   if _f0.get("document") else "")
                + "؛ برای همین ویدیو سیاه است. سند دیگری جای آن "
                  "گذاشته نشد تا محتوای اشتباه در جای اشتباه نیاید")
            result["slide_render_failed"] = slide_render_failed
        else:
            result["slide_message"] = (
                "در این ضبط ویدیوی اسکرین‌شیر نیست و سندی برای "
                "رندر اسلاید در ویدیو پیدا نشد")
    # ابعاد/نرخ‌فریم ویدیوی نهایی از پر‌فریم‌ترین سگمنت اسکرین‌شیر؛
    # وگرنه پیش‌فرض سیاه (1280x720@10).
    width, height, fps = 0, 0, None
    if video_segments:
        richest = max(streams, key=lambda s: (
            s["video_frames"] if s["ns_id"] in result["video_ns_ids"]
            else -1))
        width = richest.get("video_width") or 0
        height = richest.get("video_height") or 0
        fps = richest.get("video_fps")
    audio_rate, audio_channels = None, None
    if audio_segments:
        richest_a = max(audio_streams, key=lambda s: s["audio_frames"])
        audio_rate = richest_a.get("audio_sample_rate")
        audio_channels = richest_a.get("audio_channels")
    result["final_video_width"] = width or DEFAULT_BLACK_WIDTH
    result["final_video_height"] = height or DEFAULT_BLACK_HEIGHT
    result["final_video_fps"] = fps or DEFAULT_BLACK_FPS
    # بازه‌های سیاه در تایم‌لاین ویدیو (داخل [0, total]).
    black_ranges = []
    if total_seconds:
        # پوشش ویدیو = اسکرین‌شیر + تصویرهای اسلاید.
        covered = sorted([(v["start"], v["end"]) for v in video_segments]
                         + [(i["start"], i["end"]) for i in _img_segs])
        cursor = 0.0
        for s0, e0 in covered:
            if s0 - cursor > TIMELINE_SEGMENT_MERGE_GAP_SECONDS:
                black_ranges.append([round(cursor, 3), round(s0, 3)])
            cursor = max(cursor, e0)
        if total_seconds - cursor > TIMELINE_SEGMENT_MERGE_GAP_SECONDS:
            black_ranges.append([round(cursor, 3),
                                 round(total_seconds, 3)])
    result["black_fill_ranges"] = black_ranges
    result["video_black_fill"] = bool(black_ranges)
    result["video_black_fill_whole"] = (
        bool(total_seconds) and not video_segments and not _img_segs)

    # --- ساخت فایل نهایی ---
    final_kind = None
    final_info = None
    if audio_segments and total_seconds:
        # ۱) تایم‌لاین پیوسته: سیاه + اسلایدها + صدا (هدف اصلی).
        emit_build_progress(10.0, stage="build")
        tl = _build_timeline_mp4(
            video_segments, audio_segments, total_seconds, mp4_path,
            width, height, fps, audio_rate, audio_channels,
            image_segments=_img_segs,
            encoder_choice=_encoder_choice)
        if tl["ok"]:
            final_kind = "muxed"
            final_info = tl
            result["muxed"] = True
            result["mux_mode"] = "timeline"
            result["ffmpeg_mode"] = "timeline"
        else:
            result["timeline_error"] = tl["error"]
            # ۲) ترکیب ساده (یک ویدیو + یک صدا) — بدون تضمین سیاه.
            if video_segments:
                best_v = max(video_segments,
                             key=lambda v: v["video_frames"])
                best_a = max(audio_segments,
                             key=lambda a: a["audio_frames"])
                v_flv = next(s["flv_path"] for s in streams
                             if s["ns_id"] == best_v["ns_id"])
                a_flv = next(s["flv_path"] for s in streams
                             if s["ns_id"] == best_a["ns_id"])
                mx = _mux_flv_pair(v_flv, a_flv, mp4_path)
                if mx["ok"]:
                    final_kind = "muxed"
                    final_info = mx
                    result["muxed"] = True
                    result["mux_mode"] = "simple"
                    result["ffmpeg_mode"] = mx["mode"]
                    result["video_black_fill"] = False
                    result["black_fill_ranges"] = []
                else:
                    result["simple_mux_error"] = mx["error"]
            # ۳) fallback فقط-صدا : بهترین استریم صدادار.
            if final_kind is None:
                best_a = max(audio_segments,
                             key=lambda a: a["audio_frames"])
                a_stream = next(s for s in streams
                                if s["ns_id"] == best_a["ns_id"])
                if not (a_stream.get("mp4_path")
                        and os.path.exists(a_stream["mp4_path"])):
                    _conv = _probe_and_convert(
                        a_stream["flv_path"],
                        "%s.%s.mp4" % (mp4_base, a_stream["ns_id"]),
                        convert=True,
                        encoder_choice=_encoder_choice)
                    a_stream.update({
                        "mp4_path": _conv.get("mp4_path"),
                        "mp4_bytes": _conv.get("mp4_bytes"),
                        "ok": _conv.get("ok", False),
                        "audio_ok": _conv.get("audio_ok", False),
                        "ffmpeg_mode": _conv.get("ffmpeg_mode"),
                        "probe_only": False})
                a_mp4 = a_stream.get("mp4_path")
                if a_mp4 and os.path.exists(a_mp4):
                    try:
                        shutil.copyfile(a_mp4, mp4_path)
                        final_kind = "audio-only"
                        final_info = {"mp4_bytes": _file_size(mp4_path)}
                        result["ffmpeg_mode"] = a_stream.get(
                            "ffmpeg_mode")
                    except Exception:
                        pass
    elif video_segments and total_seconds:
        # صدا نیست ولی ویدیو هست: فقط ویدیو.
        best_v = max(video_segments, key=lambda v: v["video_frames"])
        v_stream = next(s for s in streams
                        if s["ns_id"] == best_v["ns_id"])
        if not (v_stream.get("mp4_path")
                and os.path.exists(v_stream["mp4_path"])):
            _conv = _probe_and_convert(
                v_stream["flv_path"],
                "%s.%s.mp4" % (mp4_base, v_stream["ns_id"]),
                convert=True, encoder_choice=_encoder_choice)
            v_stream.update({
                "mp4_path": _conv.get("mp4_path"),
                "mp4_bytes": _conv.get("mp4_bytes"),
                "ok": _conv.get("ok", False),
                "video_ok": _conv.get("video_ok", False),
                "ffmpeg_mode": _conv.get("ffmpeg_mode"),
                "probe_only": False})
        v_mp4 = v_stream.get("mp4_path")
        if v_mp4 and os.path.exists(v_mp4):
            try:
                shutil.copyfile(v_mp4, mp4_path)
                final_kind = "video-only"
                final_info = {"mp4_bytes": _file_size(mp4_path)}
                result["ffmpeg_mode"] = v_stream.get("ffmpeg_mode")
            except Exception:
                pass
    if final_kind is None:
        # ۴) آخرین راه: تبدیل جداگانهٔ بهترین استریم (اجرای قبلی: فقط
        # همین‌جا، نه برای همهٔ استریم‌ها از اول).
        for _s in sorted(streams, key=lambda x: -x["flv_bytes"]):
            if _s.get("ok") and _s.get("mp4_path") \
                    and os.path.exists(_s["mp4_path"]):
                break
            _conv = _probe_and_convert(
                _s["flv_path"],
                "%s.%s.mp4" % (mp4_base, _s["ns_id"]),
                convert=True, encoder_choice=_encoder_choice)
            _s.update({"mp4_path": _conv.get("mp4_path"),
                       "mp4_bytes": _conv.get("mp4_bytes"),
                       "ok": _conv.get("ok", False),
                       "audio_ok": _conv.get("audio_ok", False),
                       "video_ok": _conv.get("video_ok", False),
                       "ffmpeg_mode": _conv.get("ffmpeg_mode"),
                       "probe_only": False})
            if _s.get("ok"):
                break
        ok_streams = [s for s in streams if s.get("ok")
                      and s.get("mp4_path")
                      and os.path.exists(s["mp4_path"])]
        if ok_streams:
            single = max(ok_streams, key=lambda s: s["flv_bytes"])
            try:
                shutil.copyfile(single["mp4_path"], mp4_path)
                final_kind = ("audio-only"
                              if single.get("ffmpeg_mode") == "audio-only"
                              else "video-only"
                              if single.get("ffmpeg_mode") == "video-only"
                              else "single-stream")
                final_info = {"mp4_bytes": _file_size(mp4_path)}
                result["ffmpeg_mode"] = single.get("ffmpeg_mode")
                result["single_stream_ns_id"] = single["ns_id"]
            except Exception:
                pass
    if final_kind is not None:
        result["ok"] = True
        result["mp4_kind"] = final_kind
        result["mp4_path"] = mp4_path
        result["mp4_bytes"] = (final_info or {}).get(
            "mp4_bytes", _file_size(mp4_path))
        info = _ffprobe_media_info(mp4_path)
        if info["ok"]:
            result["duration_seconds"] = info["duration_seconds"]
            result["final_video_duration_seconds"] = \
                info["video_duration_seconds"]
            result["final_audio_duration_seconds"] = \
                info["audio_duration_seconds"]
            result["final_has_video"] = info["has_video"]
            result["final_has_audio"] = info["has_audio"]
        # راستی‌آزمایی فایل نهایی (کدک واقعی + تعمیر
        # خودکار اگر ویدیو H.264 نبود)؛ final_video_width/height
        # که بالاتر از روی منبع گذاشته شدند، اینجا با ابعاد واقعی
        # خروجی اصلاح می‌شوند.
        emit_build_progress(97.0, stage="build")
        _verify_final_mp4(result, mp4_path)
        # جزئی = هر چیزی غیر از muxed با اسلاید واقعی. وقتی
        # screenshare نیست ولی تصویر اسلاید رندر شده، نتیجه کامل است.
        _missing = 0.0
        if isinstance(completeness, dict):
            try:
                _missing = float(
                    completeness.get("missing_seconds") or 0.0)
                _missing += float(
                    completeness.get("tail_unreceived_seconds")
                    or 0.0)
            except (TypeError, ValueError):
                _missing = 0.0
        _missing += float(
            result.get("tail_unreceived_seconds") or 0.0) \
            if not isinstance(completeness, dict) else 0.0
        result["partial"] = bool(
            final_kind in ("audio-only", "video-only", "single-stream")
            or (no_slides_video and not _img_segs)
            or video_undecodable or video_no_frames
            or result.get("vlc_warning")
            or _missing > SEGMENT_HANDOVER_TOLERANCE_SECONDS)
        result["audio_ok"] = bool(
            audio_segments
            and (final_kind in ("muxed", "audio-only")))
        if video_undecodable:
            result["video_codec_note"] = (
                "ویدیوی اسلاید در این ضبط قابل رمزگشایی نیست؛ "
                "تگ‌های ویدیو کدک/ابعاد قابل شناسایی ندارند "
                "(مثل mohasebat: codec_name ندارد، ابعاد ۰×۰). "
                "برای forensics هنوز .frames.bin لازم است؛ "
                "در این فایل، ویدیو سراسر سیاه است و فقط صدا دارد.")
        # ۹۹ یعنی ساخته و بررسی شد؛ ۱۰۰ را main بعد از پایان همهٔ
        # بازسازی‌ها می‌فرستد.
        emit_build_progress(99.0, stage="build")
        return result
    result["ok"] = False
    result["mp4_kind"] = None
    result["audio_ok"] = any(s.get("audio_ok") for s in streams)
    result["reason"] = ("ffmpeg could not decode any reconstructed FLV "
                        "stream")
    if video_undecodable:
        result["video_codec_note"] = (
            "ویدیوی اسلاید در این ضبط قابل رمزگشایی نیست؛ "
            "تگ‌های ویدیو کدک/ابعاد قابل شناسایی ندارند. "
            "برای forensics هنوز .frames.bin لازم است.")
    return result


# ---------------------------------------------------------------------------
# بازسازی از فایل‌های ذخیره‌شده (--rebuild)
#
# مسئله (اجرای واقعی حسین، 2026-12-28، piwwwm3lmxbq): دانلود
# 60.2 دقیقه انجام شده بود ولی MP4 ساخته نشد (خاتمه اجباری وسط
# ساخت) و هیچ راهی برای ساختن فایل از فریم‌های خام بدون دانلود
# دوباره نبود. روی دیسک او فقط این‌ها مانده بود:
# lecture1.frames.bin + lecture1.merged.frames.bin +
# lecture1.seg1..seg9.frames.bin + پوشه lecture1.slides/ (PDFها)؛
# probe.json/slides.json/text.jsonl نبودند (probe/slides اصلاً
# نوشته نشده بودند و text.jsonl را cleanup پاک کرده بود).
# --rebuild <stem> بدون لینک، از همان فایل‌ها MP4 می‌سازد و از
# همان خط لوله موجود (try_reconstruct + خط زمانی محتوای فعال +
# رندر صفحه) استفاده می‌کند؛ پیاده‌سازی دومی نیست.
# تنزل صادقانه: هر تکه‌ای که نباشد، یادداشت فارسی صریح می‌گوید و
# چیزی حدس زده نمی‌شود — مخصوصاً وقتی خط زمانی اسلاید نیست، هیچ
# PDFی به‌عنوان محتوای کلاس نشان داده نمی‌شود (ویدیو سیاه یا
# اسکرین‌شیر واقعی می‌ماند و PDFها در پوشه slides برای دیدن دستی
# هستند). فایل‌های خام ورودی هرگز پاک نمی‌شوند.
# ---------------------------------------------------------------------------

class _SlidesShim:
    """درایور ساختگی برای build_slides_data در بازسازی:
    همان فیلدهایی که build_slides_data از درایور control می‌خواند،
    از slides.json ذخیره‌شده یا بازپخش text.jsonl پر می‌شود."""

    def __init__(self):
        self.slide_changes = []
        self.slide_document = None
        self.slide_segments = []
        self.content_activations = []
        self.data_played_names_cum = set()
        self.slide_events_parsed = 0
        self.data_stream_results = {}
        self.data_stream_names = []


def _rebuild_load_json(path):
    try:
        with open(path, encoding="utf-8") as _f:
            _data = json.load(_f)
        return _data if isinstance(_data, dict) else None
    except Exception:
        return None


def _rebuild_scan_slides_dir(stem, segments):
    """PDF/PPTXهای پوشه <stem>.slides را پیدا می‌کند:
    {ct_id: {name, ct_id, pdf_path/pptx_path, pages, ok}} با همان
    شکل نتیجه thread دانلود، تا build_slide_image_segments بدون
    تغییر کار کند. نام سند از سگمنت‌های خط زمانی (اگر بود) وگرنه
    از نام فایل (ct<id>_<name>) می‌آید."""
    _dir = stem + ".slides"
    _names = {}
    for _s in (segments or []):
        if isinstance(_s, dict) and _s.get("ctID") is not None:
            _names[_s["ctID"]] = _s.get("name")
    _out = {}
    try:
        _files = sorted(os.listdir(_dir))
    except Exception:
        return _out
    for _fn in _files:
        _m = re.match(r"ct(\d+)_(.+)\.(pdf|pptx|ppt)$", _fn,
                      re.IGNORECASE)
        if not _m:
            continue
        _ct = int(_m.group(1))
        _ext = _m.group(3).lower()
        _path = os.path.join(_dir, _fn)
        if not os.path.isfile(_path) or os.path.getsize(_path) <= 0:
            continue
        _name = _names.get(_ct) or (_m.group(2) + "." + _ext)
        _is_pptx = _ext in ("pptx", "ppt")
        # فایل ذخیره‌شده هم اعتبارسنجی می‌شود: PDF ناقص
        # اجرای قبلی (بدون %%EOF/xref) در بازسازی ok حساب نمی‌شود
        # و علت دقیقش در گزارش می‌آید.
        _v = validate_document_file(_path, is_pptx=_is_pptx)
        _ok = bool(_v["valid"])
        _out[_ct] = {
            "name": _name, "ct_id": _ct,
            "pdf_path": _path if (_ok and not _is_pptx) else None,
            "pptx_path": _path if (_ok and _is_pptx) else None,
            "bytes": os.path.getsize(_path),
            "pages": int(_v["pages"] or 0),
            "ok": _ok,
            "error": None if _ok else (
                "فایل ذخیره‌شده سالم نیست: %s" % _v["error"]),
            "via": "saved_slides_dir", "attempts": [],
            "content_length": None, "valid": _ok,
            "download_url_missing": False, "event_keys": None}
    return _out


def _rebuild_replay_text(text_path):
    """فریم‌های متنی ذخیره‌شده را روی یک PlaybackDriver
    تازه بازپخش می‌کند تا خط زمانی اسلاید/صفحه‌ها و ایندکس از
    همان منطق ضبط زنده دربیاید (on_text فقط وضعیت را به‌روز
    می‌کند و چیزی نمی‌فرستد). برمی‌گرداند driver یا None."""
    try:
        _drv = PlaybackDriver(enabled=True, log_fn=lambda *a, **k: None,
                              sent_log_path=None, data_streams=True)
        _n = 0
        with open(text_path, encoding="utf-8", errors="replace") as _f:
            for _line in _f:
                _line = _line.strip()
                if not _line:
                    continue
                try:
                    _obj = json.loads(_line)
                except Exception:
                    continue
                if isinstance(_obj, dict) and _obj.get("_overflow"):
                    continue
                _drv.on_text(_line)
                _n += 1
        return _drv if _n else None
    except Exception:
        return None


def _rebuild_frame_groups(frames_path):
    """گروه‌های فریم یک frames.bin: {ns_id: {audio, video,
    frames, last_ts_ms}} برای تصمیم‌گیری stream_info در بازسازی."""
    _groups = {}
    try:
        _payloads = read_frame_payloads(frames_path)
    except Exception:
        return _groups
    for _p in _payloads:
        _f = parse_binary_frame(_p)
        if _f is None:
            continue
        _g = _groups.setdefault(
            _f["ns_id"],
            {"audio": 0, "video": 0, "frames": 0, "last_ts_ms": 0})
        _g["frames"] += 1
        if _f["type"] == 3:
            _g["audio"] += 1
        elif _f["type"] in (1, 4):
            _g["video"] += 1
        if _f["timestamp_ms"] > _g["last_ts_ms"]:
            _g["last_ts_ms"] = _f["timestamp_ms"]
    return _groups


def _rebuild_stream_info(frames_path, is_merged, probe, text_driver):
    """stream_info برای try_reconstruct از فایل‌های
    ذخیره‌شده، به ترتیب اعتبار: probe.json (استریم‌های بازسازی یا
    گروه‌های مرج یا media_played)؛ بازپخش text.jsonl (ایندکس، با
    نگاشت ترتیبی — استنتاج)؛ چیدن پشت‌سرهم گروه‌های صوتی فایل
    ادغام‌شده (استنتاج، وقتی هیچ گزارشی نیست — مثل دیسک حسین)؛
    وگرنه خالی (حدس داخلی try_reconstruct). برمی‌گرداند
    (info, source, notes)."""
    _notes = []
    _groups = _rebuild_frame_groups(frames_path)
    _group_ids = set(_groups)

    def _valid(_info):
        return bool(_info) and set(_info) <= _group_ids

    if isinstance(probe, dict):
        _streams = (probe.get("reconstruction") or {}).get(
            "streams") or []
        _info = {}
        for _s in _streams:
            if isinstance(_s, dict) and _s.get("ns_id"):
                _info[_s["ns_id"]] = {
                    "streamType": _s.get("stream_type", ""),
                    "streamName": _s.get("stream_name"),
                    "start": _s.get("start_seconds", 0.0)}
        if _valid(_info):
            return _info, "probe.json:reconstruction.streams", _notes
        _merge = (((probe.get("capture") or {}).get(
            "segment_report") or {}).get("merge") or {})
        _info = {}
        for _g in (_merge.get("groups") or []):
            if isinstance(_g, dict) and _g.get("ns_id"):
                _info[_g["ns_id"]] = {
                    "streamType": _g.get("stream_type", ""),
                    "streamName": _g.get("stream_name"),
                    "start": _g.get("start_s", 0.0)}
        if _valid(_info):
            return _info, "probe.json:segment_report.merge", _notes
        _played = ((probe.get("capture") or {}).get(
            "playback") or {}).get("media_played") or []
        _info = {}
        for _m in _played:
            if isinstance(_m, dict) and _m.get("nsId"):
                _info[_m["nsId"]] = {
                    "streamType": _m.get("streamType", ""),
                    "streamName": _m.get("streamName"),
                    "start": _m.get("start", 0.0)}
        if _valid(_info):
            return _info, "probe.json:playback.media_played", _notes
    if text_driver is not None and is_merged:
        _av = [s for s in (text_driver.index_streams or [])
               if _is_av_stream(s or {}) and s.get("streamName")]
        _av.sort(key=lambda s: float(s.get("startTime") or 0))
        _ns_sorted = sorted(
            _group_ids,
            key=lambda n: int(re.sub(r"\D", "", n) or 0))
        if _av and len(_av) == len(_ns_sorted):
            _info = {}
            for _ns, _s in zip(_ns_sorted, _av):
                _info[_ns] = {
                    "streamType": _s.get("streamType", ""),
                    "streamName": _s.get("streamName"),
                    "start": float(_s.get("startTime") or 0) / 1000.0}
            _notes.append(
                "نگاشت استریم‌ها از ایندکس داخل text.jsonl و به "
                "ترتیب شروع استریم‌ها استنتاج شد (probe.json نبود).")
            return _info, "text.jsonl:index_streams", _notes
    if is_merged and len(_groups) > 1:
        # هیچ گزارشی نیست: گروه‌های صوتی فایل ادغام‌شده پشت سر هم
        # چیده می‌شوند (استریم‌های cameraVoip معمولاً پیوسته‌اند؛
        # فاصله واقعی بینشان معلوم نیست و ممکن است چند ثانیه
        # جابه‌جایی باشد). گروه ویدیویی از صفر شروع می‌شود.
        _info = {}
        _cursor = 0.0
        for _ns in sorted(
                _group_ids,
                key=lambda n: int(re.sub(r"\D", "", n) or 0)):
            _g = _groups[_ns]
            if _g["video"] and not _g["audio"]:
                _info[_ns] = {"streamType": "screenshare",
                              "streamName": None, "start": 0.0}
            else:
                _info[_ns] = {"streamType": "cameraVoip",
                              "streamName": None,
                              "start": round(_cursor, 3)}
                _cursor += _g["last_ts_ms"] / 1000.0
        _notes.append(
            "زمان شروع استریم‌ها در فایل‌های ذخیره‌شده نبود "
            "(probe.json/text.jsonl نیست)؛ استریم‌های صدا پشت سر "
            "هم چیده شدند — این استنتاج است و فاصله واقعی بین "
            "استریم‌ها ممکن است چند ثانیه فرق داشته باشد.")
        return _info, "chained_audio_groups", _notes
    if len(_groups) > 1:
        _notes.append(
            "اطلاعات استریم‌ها در فایل‌های ذخیره‌شده نبود؛ نوع و "
            "شروع هر استریم از روی خود فریم‌ها حدس زده شد.")
    return {}, "heuristic", _notes


def rebuild_from_saved(stem):
    """ساخت MP4 از فایل‌های خام ذخیره‌شده کنار stem، بدون
    لینک و بدون دانلود دوباره. فریم‌ها: <stem>.merged.frames.bin
    (ترجیح) وگرنه <stem>.frames.bin. خط زمانی اسلاید از
    <stem>.slides.json وگرنه بازپخش <stem>.text.jsonl؛ PDFها از
    پوشه <stem>.slides. هر تکه نباشد، یادداشت فارسی صریح می‌آید و
    چیزی حدس زده نمی‌شود. فایل‌های خام ورودی پاک نمی‌شوند؛ فقط
    خروجی‌های موقت خود بازسازی (flvها) بعد از موفقیت پاک
    می‌شوند. برمی‌گرداند کد خروج (0 موفق، 1 ناموفق)."""
    stem = str(stem or "").strip()
    if stem.lower().endswith(".mp4"):
        stem = stem[:-4]
    if not stem:
        log("خطا: مسیر بازسازی خالی است؛ مثال: "
            "python3 ac-recorder.py --rebuild ~/fun/test2/lecture1")
        return 1
    # سیگنال وسط ساخت، فایل را خراب نکند (مثل ضبط زنده).
    def _ignore_signal(signum, frame):
        log("*** سیگنال توقف وسط بازسازی نادیده گرفته شد تا فایل "
            "نهایی کامل ساخته شود. ***")
    _old_int = signal.signal(signal.SIGINT, _ignore_signal)
    _old_term = signal.signal(signal.SIGTERM, _ignore_signal)
    try:
        return _rebuild_from_saved_inner(stem)
    finally:
        try:
            signal.signal(signal.SIGINT, _old_int)
            signal.signal(signal.SIGTERM, _old_term)
        except Exception:
            pass


def _rebuild_from_saved_inner(stem):
    log(f"ConnectDL نسخه {VERSION} — بازسازی از فایل‌های "
        f"ذخیره‌شده: {stem}")
    _merged = stem + ".merged.frames.bin"
    _plain = stem + ".frames.bin"
    if os.path.isfile(_merged) and os.path.getsize(_merged) > 0:
        _frames_path, _is_merged = _merged, True
    elif os.path.isfile(_plain) and os.path.getsize(_plain) > 0:
        _frames_path, _is_merged = _plain, False
    else:
        log(f"خطا: فایل فریم خامی کنار این مسیر پیدا نشد؛ دنبال "
            f"این‌ها گشتم: {_merged} و {_plain}")
        _segs = sorted(glob.glob(stem + ".seg*.frames.bin"))
        if _segs:
            log("فایل‌های سگمنت هستند ("
                + ", ".join(os.path.basename(_s) for _s in _segs)
                + ") ولی فایل ادغام‌شده/control نیست؛ بدون آن‌ها "
                "بازسازی مطمئن ممکن نیست.")
        return 1
    _notes = []
    _probe_path = stem + ".probe.json"
    _slides_path = stem + ".slides.json"
    _text_path = stem + ".text.jsonl"
    _probe = _rebuild_load_json(_probe_path)
    _slides_saved = _rebuild_load_json(_slides_path)
    _has_text = os.path.isfile(_text_path)
    _sources = {
        "frames_file": os.path.basename(_frames_path),
        "merged": _is_merged,
        "probe_json": _probe is not None,
        "slides_json": _slides_saved is not None,
        "text_jsonl": bool(_has_text),
        "slides_dir": os.path.isdir(stem + ".slides"),
    }
    log(f"فایل فریم‌ها: {_frames_path} "
        f"({os.path.getsize(_frames_path)} بایت"
        f"{'، ادغام‌شده سگمنت‌ها' if _is_merged else ''})")
    # --- خط زمانی اسلاید ---
    _shim = _SlidesShim()
    _text_driver = None
    _timeline_source = None
    if _slides_saved is not None:
        _shim.slide_segments = _slides_saved.get("segments") or []
        _shim.content_activations = (
            _slides_saved.get("activations") or [])
        _shim.slide_changes = (
            _slides_saved.get("slide_changes") or [])
        _shim.slide_document = _slides_saved.get("document")
        _counts = _slides_saved.get("counts") or {}
        _shim.slide_events_parsed = int(
            _counts.get("page_events_seen")
            or _counts.get("slide_events_seen") or 0)
        _ds = _slides_saved.get("data_streams") or {}
        _shim.data_played_names_cum = set(_ds.get("played") or [])
        _shim.data_stream_results = _ds.get("results") or {}
        _shim.data_stream_names = _ds.get("names") or []
        _timeline_source = "slides.json"
    elif _has_text:
        _text_driver = _rebuild_replay_text(_text_path)
        if _text_driver is not None:
            _shim.slide_segments = _text_driver.slide_segments
            _shim.content_activations = (
                _text_driver.content_activations)
            _shim.slide_changes = _text_driver.slide_changes
            _shim.slide_document = _text_driver.slide_document
            _shim.slide_events_parsed = (
                _text_driver.slide_events_parsed)
            _shim.data_played_names_cum = set(
                _text_driver.data_played_names_cum)
            _shim.data_stream_results = (
                _text_driver.data_stream_results)
            _shim.data_stream_names = _text_driver.data_stream_names
            _timeline_source = "text.jsonl"
    if _timeline_source is None:
        _notes.append(
            "خط زمانی اسلاید و رویدادهای تغییر صفحه در فایل‌های "
            "ذخیره‌شده نیست (slides.json و text.jsonl هر دو "
            "نبودند)؛ پس معلوم نیست کدام سند کی روی صفحه بوده و "
            "هیچ PDFی حدسی در ویدیو گذاشته نمی‌شود — ویدیو سیاه "
            "می‌ماند (یا اسکرین‌شیر واقعی، اگر در فریم‌ها باشد) و "
            "PDFهای دانلودشده در پوشه slides کنار فایل برای دیدن "
            "دستی هستند.")
    elif not _shim.slide_changes:
        _notes.append(
            "خط زمانی محتوا هست ولی رویداد تغییر صفحه در داده "
            "ذخیره‌شده نیست؛ صفحه اول (جلد) هر سند در بازه‌اش "
            "نشان داده می‌شود (fallback صادقانه).")
    _pdf_by_ctid = _rebuild_scan_slides_dir(
        stem, _shim.slide_segments)
    if _pdf_by_ctid:
        log(f"سندهای ذخیره‌شده در پوشه slides: "
            f"{len(_pdf_by_ctid)} فایل ("
            + ", ".join(sorted(
                str(_r.get('name')) for _r in _pdf_by_ctid.values()))
            + ")")
    elif _timeline_source is not None:
        _notes.append(
            "پوشه slides سند دانلودشده‌ای ندارد؛ اسلایدی در ویدیو "
            "رندر نمی‌شود.")
    _active_timeline, _timeline_notes = \
        build_active_content_timeline(
            _shim.slide_segments, _shim.slide_changes,
            total_seconds=None,
            activations=_shim.content_activations)
    _image_segments, _render_report = build_slide_image_segments(
        _active_timeline, _pdf_by_ctid, stem + ".slides")
    _render_report["timeline_notes"] = _timeline_notes
    _render_report["pdf_downloads"] = [
        {"name": _r.get("name"), "ct_id": _r.get("ct_id"),
         "bytes": _r.get("bytes", 0), "pages": _r.get("pages", 0),
         "ok": bool(_r.get("ok")), "error": _r.get("error"),
         "via": _r.get("via"),
         "attempts": _r.get("attempts") or [],
         "content_length": _r.get("content_length"),
         "valid": bool(_r.get("valid")),
         "download_url_missing": bool(
             _r.get("download_url_missing")),
         "event_keys": _r.get("event_keys"),
         "document_fields": _r.get("document_fields")}
        for _r in _pdf_by_ctid.values()]
    if _image_segments:
        log(f"اسلایدها رندر شدند: {len(_image_segments)} بازه "
            f"تصویری.")
    # --- اطلاعات استریم + بازسازی ---
    if _text_driver is None and _has_text:
        _text_driver = _rebuild_replay_text(_text_path)
    _stream_info, _info_source, _info_notes = _rebuild_stream_info(
        _frames_path, _is_merged, _probe, _text_driver)
    _notes.extend(_info_notes)
    log("در حال ساختن فایل نهایی از فریم‌های ذخیره‌شده…")
    _old_capture = (_probe or {}).get("capture") or {}
    _old_seg_report = _old_capture.get("segment_report") or {}
    _rebuild_completeness = _old_seg_report.get("completeness")
    _rebuild_timeline_total = None
    if _old_capture.get("end_reason") in (
            "all_segments_done", "media_complete",
            "all_streams_stopped_idle", "duration_cap"):
        _detail = _old_capture.get("full_end_detail") or {}
        _rebuild_timeline_total = _detail.get("index_duration")
        if not _rebuild_timeline_total:
            _plan_old = _old_seg_report.get("plan") or []
            if _plan_old:
                _rebuild_timeline_total = max(
                    float(_p.get("end_s") or 0) for _p in _plan_old)
    emit_download_complete()
    _rec = try_reconstruct(
        _frames_path, stem + ".flv", stem + ".mp4",
        stream_info=_stream_info,
        slide_image_segments=_image_segments,
        timeline_total_seconds=_rebuild_timeline_total,
        completeness=_rebuild_completeness,
        slide_render_failed=_render_report.get("failed"),
        page_event_times=[
            (float(_c.get("time_ms")) / 1000.0)
            for _c in (_shim.slide_changes or [])
            if isinstance(_c, dict)
            and _c.get("time_ms") is not None])
    # خط زمانی نهایی با مدت واقعی (مثل ضبط زنده) برای slides.json.
    _rec_total = _rec.get("total_seconds")
    if _rec_total and _timeline_source is not None:
        try:
            _active_timeline, _timeline_notes = \
                build_active_content_timeline(
                    _shim.slide_segments, _shim.slide_changes,
                    total_seconds=_rec_total,
                    activations=_shim.content_activations)
            _render_report["timeline_notes"] = _timeline_notes
        except Exception:
            pass
    _slides_path_out, _slides_data = write_slides_file(
        _shim, stem, data_streams_enabled=True,
        pdf_report=_render_report,
        active_timeline={"intervals": _active_timeline,
                         "notes": _timeline_notes})
    _report = {
        "recorder": f"ac-recorder/{VERSION}",
        "rebuild": {
            "stem": stem,
            "sources": _sources,
            "timeline_source": _timeline_source,
            "stream_info_source": _info_source,
            "notes": _notes,
        },
        "capture": (_probe or {}).get("capture"),
        "reconstruction": _rec,
        "slides": {
            "file": os.path.basename(_slides_path_out),
            "slide_changes": len(_shim.slide_changes),
            "pdf_downloaded": len(_pdf_by_ctid),
            "slides_rendered": _render_report.get(
                "image_segments", 0),
            "active_timeline_notes": _timeline_notes,
        },
    }
    with open(_probe_path, "w", encoding="utf-8") as _f:
        json.dump(_report, _f, ensure_ascii=False, indent=2)
    for _nt in _notes:
        log(f"  توجه: {_nt}")
    for _nt in _timeline_notes:
        log(f"  خط زمانی محتوا: {_nt}")
    if _rec.get("ok"):
        emit_build_progress(100.0, stage="build", done=True)
        # نسخه‌های تشخیص هم داخل پوشه slides می‌مانند (اصلشان کنار
        # stem دست‌نخورده می‌ماند، چون ورودی بازسازی‌اند).
        try:
            os.makedirs(stem + ".slides", exist_ok=True)
            for _diag in (_probe_path, _slides_path_out):
                if os.path.isfile(_diag):
                    shutil.copyfile(
                        _diag,
                        os.path.join(stem + ".slides",
                                     os.path.basename(_diag)))
        except Exception:
            pass
        log(f"موفق: فایل نهایی ساخته شد: {stem}.mp4 "
            f"({_rec.get('mp4_bytes', 0)} بایت، مدت "
            f"{_rec.get('duration_seconds')} ثانیه) — بدون دانلود "
            f"دوباره، از فریم‌های ذخیره‌شده.")
        if _rec.get("slide_images", {}).get("rendered"):
            log(f"اسلایدهای PDF در ویدیو رندر شدند "
                f"({_rec['slide_images'].get('count', 0)} بازه).")
        elif _timeline_source is None:
            log("ویدیو اسلاید ندارد (خط زمانی در فایل‌های ذخیره‌شده "
                "نبود)؛ صدا و اسکرین‌شیر واقعی، اگر بوده، در فایل "
                "هست و PDFها در پوشه slides هستند.")
        # فقط خروجی‌های موقت خود بازسازی پاک می‌شوند؛ فایل‌های
        # خام ورودی (frames/text/json/slides) دست‌نخورده می‌مانند.
        for _pat in (stem + ".flv", stem + ".nsID_*.flv",
                     stem + ".nsID_*.mp4", stem + ".nsID_*.anchored.wav",
                     stem + ".filtergraph.txt"):
            for _tmp in glob.glob(_pat):
                try:
                    os.remove(_tmp)
                except Exception:
                    pass
        return 0
    log(f"بازسازی موفق نشد: {_rec.get('reason', 'نامشخص')} — "
        f"فایل‌های خام دست‌نخورده ماندند.")
    return 1


# پاک‌سازی فایل‌های موقت بعد از پایان ضبط: همه فایل‌های
# میانی پاک می‌شوند و فقط فایل نهایی MP4 می‌ماند. برمی‌گرداند dict
# با: deleted (تعداد)، deleted_files ([basename])، kept_final
# (مسیر MP4 نهایی یا None)، kept_raw (bool: آیا فایل‌های خام نگه
# داشته شدند؟)، line (خط فارسی برای نمایش).
# استثنا: اگر اصلاً MP4 ساخته نشده باشد، فایل‌های خام (.frames.bin
# و .flv) و probe.json و slides.json نگه داشته می‌شوند تا داده از
# دست نرود (بازسازی دوباره ممکن بماند) و بقیه پاک می‌شوند.
# best-effort است: هر حذفی که نشد، فقط شمرده نمی‌شود و هرگز ضبط را
# نمی‌کشد. فایل نهایی از final_mp4_paths می‌آید (مسیرهای MP4 که
# بازسازی آن‌ها ok بوده)؛ اگر خالی بود، از روی وجود فایل
# <stem>.mp4 (وگرنه <stem>.media.mp4) حدس زده می‌شود.
INTERMEDIATE_GLOBS = [
    "*.frames.bin", "*.flv", "*.text.jsonl", "*.text-overflow-*.json",
    "*.frames.log", "*.sent.jsonl", "*.filtergraph.txt",
    "*.anchored.wav",
    "*.probe.json", "*.slides.json", "*.mp4",
]


def cleanup_intermediates(stem, final_mp4_paths=None, keep=False,
                          log_fn=None):
    """فایل‌های موقت یک ضبط را پاک می‌کند (رجوع به توضیح
    بالای INTERMEDIATE_GLOBS). stem همان stem خروجی است
    (مثل /home/hossein/Downloads/lecture1)."""
    _log = log_fn or (lambda _m: None)
    if keep:
        # نگه داشتن فایل‌ها بی‌صداست: وقتی app.py این پرچم را
        # می‌دهد، خودش بعد از خواندن probe.json پاک‌سازی را انجام
        # می‌دهد و خطش را نشان می‌دهد.
        return {"deleted": 0, "deleted_files": [], "kept_final": None,
                "kept_raw": True,
                "line": "فایل‌های موقت نگه داشته شدند "
                        "(--keep-intermediates)."}
    _stem = str(stem or "")
    _keep = set()
    for _p in (final_mp4_paths or []):
        if _p:
            _keep.add(os.path.abspath(str(_p)))
    if not _keep:
        # فقط stem.mp4 به‌صورت خودکار فایل نهایی فرض
        # می‌شود؛ stem.media.mp4 نه: وقتی main() یا app.py مسیر
        # نهایی را صریح نمی‌دهند، یعنی این اجرا MP4ای نساخته و
        # media.mp4 روی دیسک یا از اجرای قبلی مانده یا جزئیِ یک
        # بازسازی ناموفق است — اگر آن را «نهایی» فرض کنیم، هم
        # فایل کهنه می‌ماند و هم فایل‌های خام این اجرا پاک
        # می‌شوند (نقض T5). وقتی media.mp4 واقعاً نهایی باشد،
        # main() و result_summary آن را صریح پاس می‌دهند.
        _cand = _stem + ".mp4"
        try:
            if (os.path.exists(_cand)
                    and os.path.getsize(_cand) > 0):
                _keep.add(os.path.abspath(_cand))
        except Exception:
            pass
    _has_final = bool(_keep)
    _keep_raw = not _has_final
    _deleted = []
    _kept_diagnosis = []
    if _has_final:
        # گزارش‌های تشخیص کوچک‌اند و هر عیب‌یابی به آن‌ها
        # نیاز دارد؛ داخل پوشه slides می‌مانند و بقیه پاک می‌شود.
        try:
            _slides_dir = _stem + ".slides"
            os.makedirs(_slides_dir, exist_ok=True)
            for _suffix in (".probe.json", ".slides.json"):
                _src = _stem + _suffix
                if os.path.isfile(_src):
                    _dst = os.path.join(
                        _slides_dir, os.path.basename(_src))
                    if os.path.abspath(_src) != os.path.abspath(_dst):
                        shutil.copyfile(_src, _dst)
                    _kept_diagnosis.append(_dst)
        except Exception:
            pass
    try:
        _base = os.path.dirname(os.path.abspath(_stem)) or "."
        _prefix = os.path.basename(_stem)
        for _pat in INTERMEDIATE_GLOBS:
            try:
                # الگوها با "*" شروع می‌شوند و به stem می‌چسبند:
                # "*.frames.bin" یعنی "<stem>*.frames.bin" (همه
                # .frames.bin های control و media و seg* و merged).
                _gpat = (os.path.join(_base, _prefix + "*" + _pat[1:])
                         if _pat.startswith("*")
                         else os.path.join(_base, _pat))
                _paths = glob.glob(_gpat)
            except Exception:
                continue
            for _path in _paths:
                try:
                    _abs = os.path.abspath(_path)
                    if _abs in _keep:
                        continue
                    if os.path.isdir(_abs):
                        # پوشه اسلایدها (<stem>.slides با
                        # PDFها و تصویرهای رندرشده) هرگز پاک نمی‌شود.
                        continue
                    if _keep_raw and (
                            _abs.endswith(".frames.bin")
                            or _abs.endswith(".flv")
                            or _abs.endswith(".probe.json")
                            or _abs.endswith(".slides.json")
                            # text.jsonl هم می‌ماند: رویدادهای
                            # صفحه/خط زمانی اسلاید در آن است و پاک
                            # کردنش کیفیت بازسازی بعدی را نابود
                            # می‌کند (اجرای piwwwm3lmxbq: 12 فایل
                            # موقت پاک شد و خط زمانی از دست رفت).
                            or _abs.endswith(".text.jsonl")):
                        continue
                    os.remove(_path)
                    _deleted.append(os.path.basename(_path))
                except Exception:
                    continue
    except Exception:
        pass
    if _has_final:
        _final_name = (os.path.basename(sorted(_keep)[0])
                       if _keep else "MP4")
        _line = (f"فایل‌های موقت پاک شد: {len(_deleted)} فایل؛ "
                 f"فایل نهایی ماند: {_final_name}")
        if _kept_diagnosis:
            _line += (f"؛ گزارش‌های تشخیص در پوشه "
                      f"{os.path.basename(_stem)}.slides ماندند "
                      f"(probe.json و slides.json).")
    else:
        _line = ("MP4 ساخته نشد — فایل‌های خام (.frames.bin و .flv و "
                 "probe.json و slides.json و text.jsonl) نگه داشته "
                 "شدند تا با --rebuild دوباره بازسازی شوند؛ "
                 f"{len(_deleted)} فایل موقت دیگر پاک شد.")
    _log(_line)
    return {"deleted": len(_deleted), "deleted_files": _deleted,
            "kept_final": (sorted(_keep)[0] if _keep else None),
            "kept_raw": _keep_raw,
            "kept_diagnosis": _kept_diagnosis, "line": _line}


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(
        description="Adobe Connect 12.11 WebSocket recorder (v%s)"
                    % VERSION)
    ap.add_argument("url", nargs="?", default=None,
                    help="لینک کامل ضبط، شامل ?session=... "
                         "(با --rebuild لازم نیست)")
    ap.add_argument("--rebuild", metavar="STEM", default=None,
                    help="ساخت MP4 از فایل‌های خام ذخیره‌شده "
                         "کنار STEM، بدون لینک و بدون دانلود دوباره؛ "
                         "مثال: --rebuild ~/fun/test2/lecture1 "
                         "(فریم‌ها از <STEM>.merged.frames.bin یا "
                         "<STEM>.frames.bin، اسلایدها از پوشه "
                         "<STEM>.slides و خط زمانی از slides.json/"
                         "text.jsonl اگر باشند؛ فایل‌های خام پاک "
                         "نمی‌شوند)")
    ap.add_argument("-o", "--output", default="lecture",
                    help="پیشوند فایل‌های خروجی (پیش‌فرض: lecture)")
    ap.add_argument("--probe-only", action="store_true",
                    help="فقط بررسی اتصال و handshake؛ ضبط نمی‌کند")
    ap.add_argument("--probe-seconds", type=float, default=8,
                    help="مدت گوش دادن به پیام‌های سرور در probe (پیش‌فرض: 8 ثانیه)")
    ap.add_argument("--connections", type=int, default=1,
                    help="تعداد اتصال‌های موازی WebSocket در probe "
                         "(پیش‌فرض: 1 در ticket تک‌مصرف است و "
                         "اتصال موازی همان ticket را می‌سوزاند؛ مرورگر "
                         "چند اتصال می‌سازد ولی هر کدام ticket خودش را "
                         "دارد)")
    ap.add_argument("--max-attempts", type=int, default=MAX_WS_ATTEMPTS,
                    help="حداکثر تلاش‌های ترتیبی با ticket تازه — هم در "
                         "probe  و هم در capture  — "
                         "(پیش‌فرض: 8 — مثل مرورگر که بعد از بستن اتصال "
                         "توسط سرور دوباره تلاش می‌کند؛ 1 یعنی بدون retry)")
    ap.add_argument("--no-retry", action="store_true",
                    help="غیرفعال کردن retry ترتیبی (فقط یک تلاش — هم در "
                         "probe و هم در capture)")
    ap.add_argument("--connect-wait-seconds", type=float, default=10.0,
                    help="در حالت capture، هر تلاش چقدر برای "
                         "NetConnection.Connect.Success صبر کند (پیش‌فرض: "
                         "10 ثانیه — اگر در این مدت Success نیامد، اتصال "
                         "ساکت فرض می‌شود و با ticket تازه دوباره تلاش "
                         "می‌شود؛ تایمر ضبط فقط بعد از Success شروع می‌شود)")
    ap.add_argument("--dump-page", action="store_true",
                    help="ذخیره HTML پوشانده‌شده صفحه در <output>.page.html "
                         "تا ببینی recorder دقیقاً چه چیزی دیده است")
    ap.add_argument("--skip-direct-mp4", action="store_true",
                    help="رد کردن قدم دانلود مستقیم MP4 و رفتن مستقیم به WebSocket "
                         "(فقط برای تست مسیر WS)")
    ap.add_argument("--duration", type=float, default=120,
                    help="مدت ضبط در حالت capture، به ثانیه (پیش‌فرض: 120؛ با Ctrl+C هم متوقف می‌شود)")
    ap.add_argument("--capture-seconds", type=float, default=None,
                    help="نام جدید برای مدت ضبط (مترادف --duration؛ اگر داده شد، بر --duration اولویت دارد)")
    ap.add_argument("--full", action="store_true",
                    help="ضبط کامل کلاس در اجرای قبلی (منطق پایان در اجرای قبلی "
                         "درست شد): بعد از رسیدن ایندکس، ضبط تا وقتی "
                         "ادامه می‌یابد که media_seconds (موقعیت مدیا از "
                         "روی timestamp باینری) به مدت ایندکس برسد + 60 "
                         "ثانیه مهلت فریم‌های دیررس؛ یا همه استریم‌های "
                         "playشده Play.Stop بگیرند و 120 ثانیه هیچ فریم "
                         "باینری‌ای نرسد (فقط وقتی مدیا دست‌کم به 95٪ مدت "
                         "کلاس رسیده باشد)؛ یا زمان از شروع playback به "
                         "مدت ایندکس + 300 ثانیه برسد (سقف ایمنی). اگر "
                         "ایندکس هرگز نیامد، همان مدت ثابت "
                         "--capture-seconds اعمال می‌شود. بدون این گزینه، "
                         "مثل قبل فقط به اندازه --capture-seconds ضبط "
                         "می‌شود.")
    ap.add_argument("--handshake-file",
                    help="فایل JSON-lines با فریم‌های handshake مشاهده‌شده در DevTools. "
                         "قالب جدید: {\"direction\":\"out\",\"type\":\"text\",\"data\":{...}} "
                         "یا binary با data به‌صورت hex. جای‌نگهدارها: {ticket} و {recording_id} "
                         "و {host} و {session} و {sco_id}. قالب قدیمی {\"label\":...,\"frame\":{...}} هم قبول می‌شود.")
    ap.add_argument("--ticket",
                    help="تیکت اتصال RTMP (مقدار واقعی فقط همین‌جا و به‌صورت محلی "
                         "داده می‌شود؛ هرگز لاگ یا ذخیره نمی‌شود). اگر در صفحه "
                         "پیدا نشد، بدون آن recorder به WebSocket وصل نمی‌شود.")
    ap.add_argument("--rtmp-url",
                    help="آدرس کامل RTMP برای connect، مثلاً "
                         "rtmp://vc11.sbu.ac.ir:1935/rtmp//localhost:8506/"
                         "flvplayeras3app/7/<id>/output/ — فقط محلی، هرگز لاگ نمی‌شود.")
    ap.add_argument("--rtmp-id",
                    help="بخش <id> بعد از flvplayeras3app/7/ در آدرس RTMP "
                         "(اگر --rtmp-url ندادی، آدرس از روی همین ساخته می‌شود).")
    ap.add_argument("--connect-url-style", choices=["new", "old"],
                    default="new",
                    help="شکل آدرس RTMP در NCFunc connect: new (پیش‌فرض، "
                         "PROTOCOL.md — rtmp://<host>:1935/?rtmp://localhost:8506/...) "
                         "یا old (شکل rtmp://<host>:1935/rtmp//localhost:8506/... "
                         "که سرور واقعی آن را با Invalid application name رد کرد؛ "
                         "فقط برای تشخیص).")
    ap.add_argument("--no-auto-discover", action="store_true",
                    help="غیرفعال کردن کشف خودکار ticket/rtmp در اجرای قبلی؛ "
                         "در این صورت ticket/rtmp فقط از --ticket و "
                         "--rtmp-url/--rtmp-id یا صفحه خوانده می‌شوند.")
    ap.add_argument("--no-playback", action="store_true",
                    help="خاموش کردن درخواست پخش اجرای قبلی بعد از accepted؛ "
                         "در این صورت بعد از accepted فقط keep-alive می‌ماند "
                         "و مثل اجرای قبلی هیچ فریم باینری‌ای نمی‌رسد (برای تشخیص).")
    ap.add_argument("--play-all-streams", action="store_true",
                    help="برای سازگاری با اجرای قبلی نگه داشته شده؛ در اجرای قبلی همه "
                         "استریم‌های یادگرفته‌شده از ایندکس (داده + AV) "
                         "به‌طور پیش‌فرض play می‌شوند، چون مرورگر واقعی "
                         "هم همه را play می‌کند.")
    ap.add_argument("--no-unpause", action="store_true",
                    help="خاموش کردن قدم unpause در اجرای قبلی (NSFunc pause با "
                         "pause:false بعد از play استریم‌ها)؛ در این صورت "
                         "فقط توالی play در اجرای قبلی اجرا می‌شود (برای تشخیص).")
    ap.add_argument("--no-index-play", action="store_true",
                    help="خاموش کردن قدم play indexstream در اجرای قبلی (NSFunc "
                         "play با streamName \"indexstream\" روی nsID_0 "
                         "بعد از startLoadEditInfo/preloadStreams)؛ در "
                         "اجرای واقعی قبلی، دو call کشف به‌تنهایی جواب "
                         "خالی دادند ({} و null) و ایندکس هرگز نیامد، پس "
                         "این قدم پیش‌فرض روشن است (برای تشخیص).")
    ap.add_argument("--no-data-streams", action="store_true",
                    help="خاموش کردن استریم‌های داده در اجرای قبلی (f1stage2، "
                         "f1chat0، f1content1، transcriptstream — فقط روی "
                         "اتصال control، بعد از discovery و قبل از AV)؛ "
                         "در این صورت شماره اسلاید (setPdfContentSo) "
                         "نمی‌رسد و <stem>.slides.json فقط سند/سگمنت‌های "
                         "indexstream را دارد (برای تشخیص).")
    ap.add_argument("--no-receive-video", action="store_true",
                    help="خاموش کردن قدم receiveVideo در اجرای قبلی (NSFunc "
                         "receiveVideo با action:true قبل و بعد از play "
                         "استریم AV، آینه receiveAudio)؛ در اجرای واقعی "
                         "اجرای قبلی، بدون receiveVideo هیچ فریم باینری‌ای نرسید، "
                         "پس این قدم پیش‌فرض روشن است (فرضیه — برای تشخیص).")
    ap.add_argument("--play-name-slash", choices=["strip", "keep"],
                    default="strip",
                    help="نام استریم در پیام NSFunc play در strip "
                         "(پیش‌فرض — یک «/» اول نام حذف می‌شود؛ ایندکس "
                         "«/cameraVoip_0_3» می‌دهد ولی مرورگر واقعی "
                         "«cameraVoip_1_3» بدون «/» را play می‌کند و سرور "
                         "به play با «/» هم Play.Start می‌دهد ولی باینری "
                         "نمی‌فرستد) یا keep (نام خام ایندکس همان‌طور "
                         "فرستاده می‌شود، رفتار قبلی و قبل — برای تشخیص).")
    ap.add_argument("--av-play-reset", type=int, choices=[1, 3],
                    default=1,
                    help="مقدار reset در پیام NSFunc play استریم AV در "
                         "اجرای قبلی (پیش‌فرض 1): مرورگر واقعی play استریم "
                         "cameraVoip را با reset:1 و mediaAvailable:true "
                         "می‌فرستد، در حالی که recorder تا اجرای قبلی برای همه "
                         "استریم‌ها reset:3 و بدون mediaAvailable "
                         "می‌فرستاد و با Play.Start روی هر 18 استریم هم "
                         "0 باینری گرفت؛ با 3 رفتار قبلی برای play استریم "
                         "AV برمی‌گردد (برای تشخیص). استریم‌های داده "
                         "همیشه reset:3 و mediaAvailable:false می‌گیرند.")
    ap.add_argument("--av-create-name", choices=["wildcard", "plain"],
                    default="wildcard",
                    help="نام استریم در createNetStream استریم AV در اجرای قبلی "
                         "(پیش‌فرض wildcard): مرورگر واقعی "
                         "streamName \"*/cameraVoip_1_3\" (نام bare با "
                         "پیشوند \"*/\") و mediaAvailable:true "
                         "می‌فرستد؛ با plain فیلد streamName حذف "
                         "می‌شود و فقط mediaAvailable:true می‌ماند "
                         "(رفتار برای تشخیص). استریم‌های داده "
                         "همیشه بدون streamName و با mediaAvailable:false "
                         "ساخته می‌شوند.")
    ap.add_argument("--pause-cycle", action="store_true",
                    help="چرخه pause اختیاری در اجرای قبلی (پیش‌فرض خاموش): بعد "
                         "از Play.Start هر استریم AV، NSFunc pause با "
                         "pause:false، بعد ~1 ثانیه pause:true با "
                         "isSeeking:false، بعد ~1 ثانیه دوباره pause:false "
                         "فرستاده می‌شود — تقلید جفت‌های pause:false و بعد "
                         "pause:true مرورگر وسط جلسه (آزمایش بعدی اگر حذف "
                         "«/» باینری نداد؛ اجرای واقعی قبلی فقط با حذف «/» "
                         "انجام می‌شود).")
    ap.add_argument("--no-media-conn", action="store_true",
                    help="خاموش کردن اتصال موازی دوم مدیا در اجرای قبلی؛ در این "
                         "صورت فقط همان یک اتصال control مثل اجرای قبلی ضبط "
                         "می‌کند (برای تشخیص: اگر با اتصال دوم باینری آمد "
                         "و بدون آن نیامد، مدیا روی اتصال دوم است).")
    ap.add_argument("--segments", type=int, default=SEGMENT_DEFAULT_N,
                    help="تعداد بخش‌های موازی دانلود (پیش‌فرض: 10؛ 1 یعنی "
                         "تک‌اتصالی، بدون موازی‌سازی؛ 2 تا 10 یعنی کلاس "
                         "به همان تعداد سگمنت تقسیم و همه هم‌زمان دانلود "
                         "می‌شوند — در تست زنده 3 اتصال 3.17 برابر سرعت "
                         "داد). عدد باید بین 1 تا 10 باشد.")
    ap.add_argument("--encoder", choices=["auto", "gpu", "cpu"],
                    default="auto",
                    help="رمزگذار ویدیوی فایل نهایی (پیش‌فرض: auto — "
                         "GPU اگر با تست واقعی کار کند، وگرنه CPU؛ "
                         "خروجی همیشه H.264 High و yuv420p است)")
    ap.add_argument("--no-segments", action="store_true",
                    help="غیرفعال کردن دانلود موازی (معادل "
                         "--segments 1 — همان حالت تک‌اتصالی).")
    ap.add_argument("--keep-intermediates", action="store_true",
                    help="نگه داشتن همه فایل‌های موقت بعد از پایان ضبط "
                         "(برای عیب‌یابی). پیش‌فرض: بعد از پایان، همه "
                         "فایل‌های موقت پاک می‌شوند و فقط فایل نهایی MP4 "
                         "می‌ماند؛ اگر اصلاً MP4 ساخته نشد، فایل‌های خام "
                         "(.frames.bin و .flv) و probe.json نگه داشته "
                         "می‌شوند.")
    ap.add_argument("--media-conn-only", action="store_true",
                    help="فقط برای تشخیص در روی اتصال control چیزی "
                         "play نمی‌شود (فقط ایندکس گرفته می‌شود) و "
                         "استریم‌ها فقط روی اتصال دوم مدیا play می‌شوند؛ "
                         "با این گزینه می‌شود «مدیا به اتصال دوم نیاز "
                         "دارد» را از «مدیا به یک play دوم نیاز دارد» جدا "
                         "کرد.")
    ap.add_argument("--fragment-video-packet", choices=["true", "false"],
                    default="true",
                    help="مقدار WSFunc fragmentVideoPacket در handshake: "
                         "true (پیش‌فرض، مثل مرورگر) یا false (طبق "
                         "PROTOCOL.md §3 فریم VP6 تمیز و بدون تکه‌تکه شدن "
                         "می‌دهد؛ اگر بازسازی با true نشد، با false امتحان کن).")
    ap.add_argument("--try-experimental-handshake", action="store_true",
                    help="ارسال یک handshake حدسی و تاییدنشده و ثبت واکنش سرور")
    ap.add_argument("--ws-url",
                    help="فقط برای تست محلی: جایگزینی آدرس WebSocket "
                         "(مثلاً ws://127.0.0.1:PORT/)")
    ap.add_argument("--ws-port", type=int, default=1443,
                    help="پورت WebSocket (پیش‌فرض: 1443)")
    ap.add_argument("--ws-path", default="/",
                    help="مسیر WebSocket (پیش‌فرض: /)")
    ap.add_argument("--ws-via-proxy", choices=["auto", "always", "never"],
                    default="auto",
                    help="مسیر اتصال WebSocket (اجرای قبلی): auto (پیش‌فرض — "
                         "اول مستقیم، در صورت شکست از پروکسی)، always "
                         "(همیشه از پروکسی)، never (فقط مستقیم). در VM موس، "
                         "TCP مستقیم به 1443 را runtime می‌بندد و فقط مسیر "
                         "پروکسی جواب می‌دهد.")
    ap.add_argument("--ws-proxy", default=None,
                    help="آدرس پروکسی HTTP برای WebSocket (مثلاً "
                         "http://user:pass@host:3128)؛ اگر داده نشد، از "
                         "متغیرهای محیطی HTTPS_PROXY/https_proxy استفاده "
                         "می‌شود. اعتبار پروکسی هرگز لاگ نمی‌شود.")
    args = ap.parse_args()

    # تعداد بخش‌های موازی باید بین 1 تا 10 باشد؛ بیشتر یا
    # کمتر از آن با پیام فارسی روشن رد می‌شود (به‌جای بریدن بی‌صدا)
    # — قبل از هر شبکه‌ای، تا اجرای نامعتبر وقت تلف نکند.
    try:
        _seg_arg = int(args.segments)
    except (TypeError, ValueError):
        _seg_arg = SEGMENT_DEFAULT_N
    if _seg_arg < 1 or _seg_arg > SEGMENT_MAX_N:
        print(with_log_timestamp(
            f"خطا: تعداد بخش‌های موازی باید بین 1 تا "
            f"{SEGMENT_MAX_N} باشد؛ {_seg_arg} قبول نیست."),
            file=sys.stderr)
        return 2
    args.segments = _seg_arg
    set_encoder_mode(args.encoder)

    # بازسازی از فایل‌های ذخیره‌شده: لینک لازم نیست و هیچ
    # شبکه‌ای در کار نیست.
    if args.rebuild:
        return rebuild_from_saved(args.rebuild)
    if not (args.url or "").strip():
        print(with_log_timestamp(
            "خطا: لینک ضبط لازم است؛ یا برای ساخت فایل از "
            "فایل‌های خام ذخیره‌شده: "
            "python3 ac-recorder.py --rebuild <stem>"),
            file=sys.stderr)
        return 2

    # در اولین خط لاگ می‌آید تا نسخه‌ای که واقعاً اجرا
    # شده همیشه مشخص باشد (حسین یک بار با فایل‌های اجرای قبلی اجرا کرد در
    # حالی که فکر می‌کرد اجرای قبلی است؛ probe.json هم «recorder» را دارد).
    log(f"ConnectDL نسخه {VERSION} — شروع")

    url = args.url.strip()
    parts = urllib.parse.urlsplit(url)
    host = parts.hostname or ""
    session = dict(urllib.parse.parse_qsl(parts.query)).get("session", "")
    if parts.scheme not in ("http", "https") or not host:
        log("خطا: لینک کلاس درست نیست؛ لینک کامل ضبط را از مرورگر کپی کن.")
        return 2
    if "session=" not in url:
        warn("در لینک ?session= دیده نشد؛ لینک را دقیقاً از نوار آدرس مرورگر "
             "بعد از باز شدن ضبط از LMS کپی کن.")

    # --capture-seconds مترادف --duration است و اولویت دارد.
    capture_seconds = args.capture_seconds if args.capture_seconds is not None else args.duration
    args.duration = capture_seconds

    stem = args.output
    # دانلود PDFهای share pod (thread جدا، حین ضبط)؛ slides_dir
    # کنار فایل نهایی است و از پاک‌سازی معاف می‌شود (PDFهای کلاس
    # برای کاربر نگه داشته می‌شوند).
    _pdf_dl = {"thread": None, "slides_dir": stem + ".slides"}
    # وضعیت رندر اسلاید (قبل از بازسازی پر می‌شود؛ اینجا فقط
    # مقدار پیش‌فرض است تا همه مسیرهای main امن باشند).
    _pdf_results = {}
    _image_segments = []
    _slide_render_report = {"rendered": [], "failed": [], "notes": [],
                            "image_segments": 0,
                            "images_dir": stem + ".slides",
                            "timeline_notes": [], "pdf_downloads": []}
    _active_timeline = []
    _timeline_notes = []
    _slides_early = {"segments": [], "slide_changes": []}
    # فقط host:port پروکسی در گزارش می‌آید، نه اعتبار آن.
    _proxy_cfg = _proxy_config(args.ws_proxy)
    report = {
        "recorder": f"ac-recorder/{VERSION}",
        "user_agent": FIREFOX_USER_AGENT,
        "host": host,
        "ws_port": args.ws_port,
        "ws_path": args.ws_path,
        "ws_via_proxy": args.ws_via_proxy,
        "ws_proxy": _proxy_label(_proxy_cfg),
        "probe_only": args.probe_only,
        "experimental_handshake": bool(args.try_experimental_handshake),
        "handshake_file": bool(args.handshake_file),
    }

    # ---- مرحله ۱: صفحه ضبط (با دنبال کردن جریان launch) ----
    log(f"== مرحله ۱: خواندن صفحه ضبط ==")
    log(f"هاست: {host}")
    status, ctype, final_url, body, cookie_names, chain, page_jar, _opener = \
        fetch_page_with_chain(url)
    log(f"وضعیت صفحه: {status} | نوع محتوا: {ctype or '?'} | "
        f"اندازه: {len(body)} بایت")
    log(f"آدرس نهایی: {redact_url(final_url)}")
    log(f"کوکی‌های دریافتی (فقط نام): {cookie_names or 'هیچ‌کدام'}")
    log("زنجیره launch (URLها پوشانده شده‌اند):")
    for step in chain:
        log(f"  قدم {step['step']} [{step['kind']}]: {step['url']} | "
            f"وضعیت: {step['status']} | اندازه: {step['size_bytes']} بایت")
    launch_dead_end = _is_launch_page(body)
    if launch_dead_end:
        log("نتیجه: صفحه نهایی هنوز صفحه launch است (meetingLaunchIA.js / "
            "لینک‌های راهنما) و به صفحه پخش‌کننده نرسید؛ یعنی پارامترهای "
            "handshake در این HTML نیستند و باید از WS > Messages آمد.")
    else:
        log("نتیجه: صفحه نهایی دیگر صفحه launch به نظر نمی‌رسد.")
    if args.dump_page:
        dumped = dump_page(body, stem)
        log(f"HTML پوشانده‌شده ذخیره شد: {dumped}")
    info = extract_page_info(final_url, body)
    # شناسه ضبط را از URL اولیه نگه دار: بعد از ریدایرکت به
    # /player/<id>/ اولین بخش مسیر «player» می‌شود و اشتباه است.
    _orig_rec = urllib.parse.urlsplit(url).path.strip("/").split("/")[0] \
        if urllib.parse.urlsplit(url).path.strip("/") else ""
    if _orig_rec:
        info["recording_id"] = _orig_rec
    report["page"] = {"status": status, "content_type": ctype,
                      "size_bytes": len(body),
                      "final_url": redact_url(final_url),
                      "cookies": cookie_names, "info": info,
                      "launch_chain": chain,
                      "launch_page_dead_end": launch_dead_end}
    log(f"شناسه ضبط (از مسیر URL): {info['recording_id'] or '?'}")
    for name, v in info["params"].items():
        log(f"  پارامتر {name}: {'موجود (طول مقدار: ' + str(v['value_length']) + ')' if v['present'] else 'پیدا نشد'}")
    if info["scripts"]:
        log("  اسکریپت‌های مرتبط در صفحه:")
        for s in info["scripts"][:10]:
            log(f"    - {s}")
    if info["mp4_urls"]:
        log(f"  لینک MP4 در صفحه: {len(info['mp4_urls'])} مورد")
    if info["m3u8_urls"]:
        log(f"  لینک m3u8 در صفحه: {len(info['m3u8_urls'])} مورد")

    # ---- مرحله ۱ب: دانلود مستقیم MP4 — مسیر اصلی در اجرای قبلی، پیش از WebSocket ----
    # Direct MP4 tried first; WS only if MP4 failed.
    mp4_result = {"attempts": [], "downloaded": False,
                  "available_via": None, "skipped": True}
    if not args.skip_direct_mp4:
        log("\n== مرحله ۱ب: دانلود مستقیم MP4 (مسیر اصلی) ==")
        log("Direct MP4 tried first; WS only if MP4 failed.")
        # msid-token فقط برای استفاده داخلی خوانده می‌شود و هرگز لاگ نمی‌شود؛
        # در صفحه Not Authorized دیده شده که صفحه login دنبال آن می‌گردد.
        # استخراج سخت‌گیرانه (_extract_msid_token) — فقط یک
        # literal داخل گیومه یا پارامتر کوئری با مقدار token-like قبول
        # می‌شود؛ نام متغیر JS مثل msidToken2 یا عبارت window.location...
        # قبول نمی‌شود. اگر نبود، تلاش F رد می‌شود.
        msid_token = _extract_msid_token(body, final_url)
        if msid_token:
            log("  msid-token در صفحه پیدا شد (فقط طول آن ثبت می‌شود، نه مقدار).")
        else:
            log("  msid-token در صفحه پیدا نشد (msid-token not found) — "
                "تلاش F رد می‌شود؛ فقط عبارت‌های کد JS مثل msidToken2 "
                "در صفحه بودند، که مقدار توکن نیستند.")
        mp4_result = try_direct_mp4(
            url, info["recording_id"], session, page_jar, stem,
            download=not args.probe_only, msid_token=msid_token)
        mp4_result["skipped"] = False
        if mp4_result.get("downloaded"):
            log("\nتمام شد: فایل MP4 مستقیم دانلود شد؛ نیازی به WebSocket نبود.")
            report["direct_mp4"] = mp4_result
            report["download_true"] = {"skipped": True,
                                       "reason": "MP4 already downloaded"}
            report["probe"] = {"skipped": True,
                               "reason": "MP4 already downloaded"}
            with open(stem + ".probe.json", "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=2)
            log(f"گزارش کامل ذخیره شد: {stem}.probe.json")
            return 0
        if args.probe_only and mp4_result.get("available_via"):
            log(f"نتیجه probe: MP4 از طریق {mp4_result['available_via']} "
                f"در دسترس است؛ برای دانلود کامل، همین دستور را بدون "
                f"--probe-only اجرا کن.")
        elif not mp4_result.get("available_via"):
            log("نتیجه: مسیر مستقیم MP4 برای این ضبط مسدود است — "
                "تست مستقیم در مرورگر با توکن تازه هم «Not Authorized» داد. "
                "ادامه با WebSocket (fallback)، که تنها مسیر باقی‌مانده است.")
    else:
        log("\n(قدم دانلود مستقیم MP4 با --skip-direct-mp4 رد شد.)")
    report["direct_mp4"] = mp4_result

    # ---- مرحله ۲: download=true (برای مستندسازی؛ قبلاً جواب نداده بود) ----
    log("\n== مرحله ۲: بررسی ?download=true ==")
    dl = download_true_check(url, os.path.basename(stem) + ".mp4")
    report["download_true"] = dl
    log(f"وضعیت: {dl.get('status')} | نوع: {dl.get('content_type') or '?'} | "
        f"اندازه: {dl.get('content_length') or '?'}")
    if (dl.get("content_type") or "").lower().startswith(("video", "application/octet")):
        log("به نظر می‌رسد سرور فایل MP4 می‌دهد؛ این ضبط را می‌شود با روش HTTP دانلود کرد.")
    else:
        log("سرور فایل مستقیم نداد (مثل قبل: صفحه پخش‌کننده برگشت). ادامه با WebSocket.")

    # ---- مرحله ۲ب: handshake واقعی اجرای قبلی + کشف خودکار ---
    # اولویت: (الف) خط فرمان، (ب) کشف خودکار (فقط با لینک)،
    # (ج) استخراج از صفحه، (د) استخراج rtmp-id از sco-id (فقط اگر
    # plausible باشد). مقدارها هرگز لاگ نمی‌شوند؛ فقط نام منبع و
    # «پیدا شد/نشد» گزارش می‌شود.
    # کشف خودکار دقیقاً اینجا اجرا می‌شود — بعد از MP4 و download=true
    # و درست قبل از اتصال WebSocket — چون ticket با هر بار خواندن صفحه
    # دوباره ساخته می‌شود و باید تازهِ تازه به WS برسد (PROTOCOL.md).
    sco_value = _param_value(body, "sco-id") or ""
    discovery = {}
    if args.no_auto_discover:
        log("\n== مرحله ۲ب: کشف خودکار با --no-auto-discover خاموش شد ==")
    elif args.ticket and (args.rtmp_url or args.rtmp_id):
        log("\n== مرحله ۲ب: کشف خودکار لازم نیست — --ticket و --rtmp "
            "از خط فرمان داده شده‌اند ==")
    else:
        log("\n== مرحله ۲ب: کشف خودکار ticket و rtmp-id (فقط با لینک) ==")
        log("منابع: صفحه launch با کوکی BREEZESESSION، خواندن دوباره، "
            "صفحه webrtc، meetinghtml، فایل‌های JS، APIهای "
            "common-info / sco-info / sco-shortcuts.")
        discovery = auto_discover(
            host, parts.scheme, url, info["recording_id"], session,
            page_jar, body, final_url, sco_value,
            url_style=args.connect_url_style)
        log(f"  نتیجه کشف: ticket: "
            f"{'پیدا شد (' + str(discovery['ticket_source']) + ')' if discovery['ticket'] else 'پیدا نشد'} | "
            f"rtmp-id: "
            f"{'پیدا شد (' + str(discovery['rtmp_id_source']) + ')' if discovery['rtmp_id'] else 'پیدا نشد'}")
        if discovery.get("paired_source"):
            log(f"  جفت ticket+appInstance از یک خواندن: "
                f"{discovery['paired_source']}")
    resolved = resolve_handshake_sources(
        args.ticket, args.rtmp_url, args.rtmp_id, body, final_url,
        info["recording_id"], host, session, sco_value,
        discovery=discovery, url_style=args.connect_url_style)
    report["handshake"] = {
        "version": "real+keepalive",
        "messages": ["WSFunc startHeartbeat=true",
                     "WSFunc allowPacketDrop=false",
                     "WSFunc fragmentVideoPacket=true",
                     "NCFunc connect (rtmp, ticket, reconnection=false, "
                     "swfUrl, Recording=true)"],
        "keepalive": {
            "client_sends": "NCFunc call @getStats every 5 seconds, "
                            "responderId starting at 1 and incrementing",
            "server_sends": "WSFunc heartbeat about every 2 seconds",
            "server_reply": "onResponder NetConnection.Call.Success "
                            "~6-8 ms after each @getStats",
            "status": "hypothesis from a later steady-state screenshot, "
                      "not from the first messages after connect",
            "first_getstats_after_connect_success": None,
        },
        "ticket_source": resolved["ticket_source"],
        "rtmp_url_source": resolved["rtmp_url_source"],
        "rtmp_id_source": resolved["rtmp_id_source"],
        "ticket_present": resolved["ticket_present"],
        "rtmp_url_present": resolved["rtmp_url_present"],
        "rtmp_id_present": resolved["rtmp_id_present"],
        "page_ticket_found": resolved["page_ticket_found"],
        "page_rtmp_url_found": resolved["page_rtmp_url_found"],
        "page_rtmp_id_found": resolved["page_rtmp_id_found"],
        "derivation_note": resolved["derivation_note"],
        "missing": resolved["missing"],
        # ساختار آدرس connect (فقط الگو، بدون مقدار):
        # rtmp://<host>:1935/?rtmp://localhost:8506/flvplayeras3app/
        # <acct>/<rtmp-id>/output/ — شکل درست PROTOCOL.md §2.
        "connect_url_style": resolved["rtmp_url_style"],
        "connect_url_pattern": (
            "rtmp://<host>:1935/?rtmp://localhost:8506/"
            "flvplayeras3app/<acct>/<rtmp-id>/output/"
            if resolved["rtmp_url_style"] != "old" else
            "rtmp://<host>:1935/rtmp//localhost:8506/"
            "flvplayeras3app/<acct>/<rtmp-id>/output/"),
        "connect_url_account_id_present": resolved["account_id_present"],
        "account_id_defaulted_to_7": resolved["account_id_defaulted_to_7"],
        "rtmp_url_normalized": resolved["rtmp_url_normalized"],
        "pairing_note": resolved.get("pairing_note"),
        "paired_source": resolved.get("paired_source"),
        "auto_discovery": {
            "attempts": (discovery.get("attempts") if discovery else []),
            "sources_tried": (discovery.get("sources_tried") if discovery
                              else []),
            "ticket_source": (discovery.get("ticket_source") if discovery
                              else None),
            "rtmp_id_source": (discovery.get("rtmp_id_source") if discovery
                               else None),
            "account_id_present": (discovery.get("account_id_present")
                                   if discovery else False),
            "api": (discovery.get("api") if discovery else {}),
            "disabled": bool(args.no_auto_discover),
            "skipped_cli_override": bool(
                args.ticket and (args.rtmp_url or args.rtmp_id))},
        "fourth_message_known": True,
        "next_messages_after_connect": "unknown — first received messages "
            "immediately after the 4 sent handshake messages must come "
            "from the browser (check 'Keep all future messages' in "
            "Firefox before reloading, or the earliest messages are "
            "truncated)",
    }
    log("\n== مرحله ۲ب: handshake واقعی  ==")
    log(f"  منبع ticket: {resolved['ticket_source'] or 'پیدا نشد'} | "
        f"منبع rtmp-url: {resolved['rtmp_url_source'] or 'پیدا نشد'} | "
        f"منبع rtmp-id: {resolved['rtmp_id_source'] or 'پیدا نشد'}")
    log(f"  ساختار URL ارسالی connect: {report['handshake']['connect_url_pattern']} "
        f"(style={resolved['rtmp_url_style']})")
    if resolved.get("pairing_note"):
        log(f"  جفت‌کردن: {resolved['pairing_note']}")
    log(f"  استخراج rtmp-id از sco-id: {resolved['derivation_note']}")
    real_frames = []
    handshake_file_needs_ticket = False
    if args.handshake_file:
        try:
            with open(args.handshake_file, encoding="utf-8") as _hf:
                _hf_text = _hf.read()
            handshake_file_needs_ticket = ("{ticket}" in _hf_text
                                           or "{rtmp_url}" in _hf_text)
        except Exception:
            handshake_file_needs_ticket = False
    if args.handshake_file and handshake_file_needs_ticket \
            and resolved["missing"]:
        log("  توقف تمیز: فایل handshake به {ticket}/{rtmp_url} نیاز دارد "
            "ولی آن‌ها پیدا نشدند — بدون آن‌ها به WebSocket وصل نمی‌شوم "
            "(وگرنه سرور با idle Timeout می‌بندد). "
            "با --ticket <...> و --rtmp-url <...> دوباره اجرا کن.")
        report["ws_stopped_cleanly"] = {
            "reason": "handshake-file needs ticket/rtmp-url, not found",
            "missing": resolved["missing"]}
        with open(stem + ".probe.json", "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        log(f"گزارش کامل ذخیره شد: {stem}.probe.json")
        return 2
    if args.try_experimental_handshake and not resolved["ticket"]:
        log("  توقف تمیز: handshake آزمایشی هم به ticket نیاز دارد و "
            "در صفحه پیدا نشد — ticket not found in page — supply --ticket.")
        report["ws_stopped_cleanly"] = {
            "reason": "experimental handshake needs ticket, not found",
            "missing": resolved["missing"]}
        with open(stem + ".probe.json", "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        log(f"گزارش کامل ذخیره شد: {stem}.probe.json")
        return 2
    if not args.handshake_file and not args.try_experimental_handshake:
        if resolved["missing"]:
            log("  توقف تمیز: handshake کامل نیست — "
                f"گمشده: {', '.join(resolved['missing'])}. "
                "بدون ticket/rtmp به WebSocket وصل نمی‌شوم؛ وگرنه سرور "
                "با WSFunc onError / idle Timeout اتصال را می‌بندد.")
            if discovery:
                log("  منابع امتحان‌شده در کشف خودکار (وضعیت/یافت‌شدن "
                    "در probe.json بخش auto_discovery):")
                for _a in discovery.get("attempts", []):
                    log(f"    - {_a['source']}: وضعیت {_a['status']} | "
                        f"ticket: {'پیدا شد' if _a['ticket_found'] else 'نشد'} | "
                        f"appInstance: {'پیدا شد' if _a['appinstance_found'] else 'نشد'}")
                log("  راه‌حل موقت: --ticket <...> و --rtmp-url <...> "
                    "(یا --rtmp-id) را از DevTools بده؛ راه‌حل دائمی: "
                    "منبعی که ticket را دارد در probe.json پیدا کن و "
                    "بگو تا در نسخه بعد اضافه شود.")
            if "ticket" in resolved["missing"]:
                log("  ticket not found in page — supply --ticket")
            report["ws_stopped_cleanly"] = {
                "reason": "real handshake incomplete",
                "missing": resolved["missing"]}
            with open(stem + ".probe.json", "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=2)
            log(f"گزارش کامل ذخیره شد: {stem}.probe.json")
            return 2
        real_frames = build_real_handshake_frames(
            resolved["ticket"], resolved["rtmp_url"], host,
            fragment_video_packet=(args.fragment_video_packet == "true"))
        log("  handshake واقعی آماده است: 4 پیام به ترتیب "
            "startHeartbeat -> allowPacketDrop -> fragmentVideoPacket "
            "-> NCFunc connect (بلافاصله بعد از 101 فرستاده می‌شوند).")

    # ---- مرحله ۳: اتصال WebSocket (fallback — فقط اگر MP4 نشد) ----
    ws_url = args.ws_url or f"wss://{host}:{args.ws_port}{args.ws_path}"
    log(f"\n== مرحله ۳: اتصال WebSocket (fallback) ==")
    log("Direct MP4 tried first; WS only if MP4 failed.")
    log(f"آدرس: {redact_url(ws_url)}")
    # حالت مسیر WS را نشان بده (فقط host:port پروکسی، نه اعتبار).
    log(f"مسیر اتصال WS: --ws-via-proxy={args.ws_via_proxy}"
        + (f" (پروکسی: {_proxy_label(_proxy_cfg)})"
           if _proxy_cfg else " (پروکسی تنظیم نشده)"))
    if args.probe_only:
        # handshake (اگر داده شده) را همین‌جا آماده کن و
        # بلافاصله بعد از connect بفرست؛ بدون آن، سرور idle-timeout می‌دهد.
        probe_frames = []
        if args.handshake_file:
            try:
                _pv = preview_handshake_file(args.handshake_file)
                log("پیش‌نمایش handshake-file (فقط نام فیلدها، نه مقدارها):")
                for _label, _dir, _kind, _keys in _pv:
                    log(f"  [{_label}] {_dir}/{_kind}: {', '.join(_keys)}")
                probe_frames = load_handshake_file(
                    args.handshake_file, resolved["ticket"],
                    info["recording_id"], host, session, sco_id="",
                    rtmp_url=resolved["rtmp_url"] or "",
                    rtmp_id=resolved["rtmp_id"] or "")
                log(f"فریم‌های handshake از فایل خوانده شد: {len(probe_frames)} مورد "
                    f"— بلافاصله بعد از connect فرستاده می‌شوند.")
            except Exception as e:
                log(f"خطا در خواندن handshake-file: {redact_text(str(e))}")
                return 2
        elif args.try_experimental_handshake:
            warn("handshake حدسی و تاییدنشده ارسال می‌شود؛ "
                 "اگر سرور جواب accepted نداد، یعنی این حدس اشتباه است.")
            probe_frames = experimental_handshake_frames(
                resolved["ticket"], info["recording_id"], host)
        else:
            # اجرای قبلی پیش‌فرض: handshake واقعی (4 پیام) که در مرحله ۲ب ساخته شد.
            probe_frames = list(real_frames)
            log(f"handshake واقعی {len(probe_frames)} پیام — "
                f"بلافاصله بعد از connect فرستاده می‌شوند.")
        results = []
        if args.ws_url:
            # فقط برای تست محلی: به‌جای wss پیش‌فرض، همان ws-url داده‌شده
            # بررسی می‌شود تا اتصال آزمایشی به 127.0.0.1:1443 نرود.
            # به تعداد --connections (پیش‌فرض 3) موازی باز می‌شود.
            log("  (حالت تست محلی: فقط --ws-url بررسی می‌شود)")
            n = max(1, args.connections)
            log(f"  باز کردن {n} اتصال موازی به --ws-url...")
            if n == 1:
                results = [_probe_url(args.ws_url, 1, args.probe_seconds,
                                     probe_frames,
                                     playback=not args.no_playback,
                                     play_all=args.play_all_streams,
                                     unpause=not args.no_unpause,
                                     index_play=not args.no_index_play,
                                     ws_via_proxy=args.ws_via_proxy,
                                     ws_proxy=args.ws_proxy,
                                     receive_video=not args.no_receive_video,
                                     play_name_slash=args.play_name_slash,
                                     pause_cycle=args.pause_cycle,
                                     av_play_reset=args.av_play_reset,
                                     av_create_name=args.av_create_name)]
            else:
                with concurrent.futures.ThreadPoolExecutor(max_workers=n) as ex:
                    futs = [ex.submit(_probe_url, args.ws_url, i + 1,
                                      args.probe_seconds, probe_frames,
                                      playback=not args.no_playback,
                                      play_all=args.play_all_streams,
                                      unpause=not args.no_unpause,
                                      index_play=not args.no_index_play,
                                      ws_via_proxy=args.ws_via_proxy,
                                      ws_proxy=args.ws_proxy,
                                      receive_video=not args.no_receive_video,
                                      play_name_slash=args.play_name_slash,
                                      pause_cycle=args.pause_cycle,
                                      av_play_reset=args.av_play_reset,
                                      av_create_name=args.av_create_name) for i in range(n)]
                    results = [f.result() for f in futs]
            results.sort(key=lambda r: r["index"])
            for r in results:
                if r.get("ok"):
                    log(f"  اتصال {r['index']}/{n}: {r['info']['status_line']} | "
                        f"مسیر: {r.get('ws_via') or '-'} | "
                        f"Server: {r['info']['server'] or '(اعلام نشده)'}")
                    for d, kind, size, preview in r.get("server_frames") or []:
                        _dir = "ورودی" if d == "in" else "خروجی"
                        log(f"    پیام {_dir}: {kind} | {size} بایت | {preview}")
                    for _summ in r.get("text_frame_summaries") or []:
                        log(f"    فریم متنی (فقط نام فیلدها): {_summ.get('preview')} | "
                            f"اندازه: {_summ.get('size_bytes')} بایت")
                    _ka = r.get("keepalive") or {}
                    if _ka:
                        log(f"    keep-alive: @getStats ارسالی: {_ka.get('getstats_sent', 0)} | "
                            f"heartbeat دریافتی: {_ka.get('heartbeats_received', 0)} | "
                            f"onResponder موفق: {_ka.get('onresponder_success_received', 0)} | "
                            f"اولین @getStats بعد از Success بود؟ "
                            f"{_ka.get('first_getstats_after_connect_success')}")
                    if r.get("handshake_accepted"):
                        log("    *** handshake accepted — سرور connect را پذیرفت "
                            "(NetConnection.Connect.Success) — پیام‌های بعدی "
                            "کلاینت هنوز لازم‌اند. ***")
                    if r.get("connect_rejected"):
                        _cr = r["connect_rejected"]
                        log(f"    *** connect rejected: {_cr.get('code')} — "
                            f"{_cr.get('description')} — اتصال RTMP بسته شد؛ "
                            f"دیگر @getStats نمی‌فرستم. ***")
                    if r.get("idle_timeout"):
                        log("    *** سرور منتظر handshake ماند و timeout داد "
                            "(WSFunc onError / idle Timeout) — یعنی handshake "
                            "ارسال نشده یا اشتباه بوده است. ***")
                    if r.get("close_info"):
                        _ci = r["close_info"]
                        log(f"    سرور اتصال را بست بعد از {_ci.get('seconds_until_close')} "
                            f"ثانیه: code={_ci.get('code')} reason={_ci.get('reason')}")
                else:
                    log(f"  اتصال {r['index']}/{n}: خطا: {r.get('error', '')}")
        else:
            # retry ترتیبی مثل مرورگر (مشاهده حسین: خود
            # فایرفاکس هم بعد از بستن اتصال 101 توسط سرور، چند بار
            # دوباره تلاش می‌کند تا بالاخره صفحه باز شود؛ تعداد ثابت
            # نیست). هر تلاش یک ticket تازه می‌گیرد (کشف خودکار دوباره)
            # و اتصال‌ها ترتیبی‌اند، نه موازی — چون ticket تک‌مصرف است.
            # با اولین Connect.Success متوقف می‌شود.
            max_attempts = 1 if args.no_retry else max(1, args.max_attempts)
            ws_attempts = []
            results = []
            current_frames = list(probe_frames)
            probe_overall = "silent"
            for attempt_no in range(1, max_attempts + 1):
                if attempt_no > 1:
                    _delay = RETRY_BACKOFF_SECONDS[
                        min(attempt_no - 2, len(RETRY_BACKOFF_SECONDS) - 1)]
                    log(f"\n  تلاش {attempt_no}/{max_attempts} — مکث "
                        f"{_delay} ثانیه، بعد ticket تازه و اتصال دوباره "
                        f"(مثل مرورگر بعد از بستن اتصال توسط سرور).")
                    time.sleep(_delay)
                    _can_rediscover = (not args.handshake_file
                                       and not args.no_auto_discover
                                       and not (args.ticket and
                                                (args.rtmp_url or
                                                 args.rtmp_id)))
                    if _can_rediscover:
                        try:
                            _disc2 = auto_discover(
                                host, parts.scheme, url,
                                info["recording_id"], session, page_jar,
                                body, final_url, sco_value,
                                url_style=args.connect_url_style)
                            _res2 = resolve_handshake_sources(
                                args.ticket, args.rtmp_url, args.rtmp_id,
                                body, final_url, info["recording_id"],
                                host, session, sco_value,
                                discovery=_disc2,
                                url_style=args.connect_url_style)
                            if _res2["missing"]:
                                log("  کشف دوباره ticket/rtmp نداد — "
                                    "retry متوقف می‌شود.")
                                ws_attempts.append({
                                    "attempt": attempt_no,
                                    "outcome": "discovery_failed",
                                    "missing": _res2["missing"],
                                    "results": []})
                                probe_overall = "discovery_failed"
                                break
                            resolved = _res2
                            discovery = _disc2
                            current_frames = build_real_handshake_frames(
                                resolved["ticket"], resolved["rtmp_url"],
                                host,
                                fragment_video_packet=(
                                    args.fragment_video_packet == "true"))
                            report["handshake"]["ticket_source"] = \
                                resolved["ticket_source"]
                            report["handshake"]["rtmp_url_source"] = \
                                resolved["rtmp_url_source"]
                            report["handshake"]["rtmp_id_source"] = \
                                resolved["rtmp_id_source"]
                            log("  ticket تازه کشف شد "
                                f"({resolved['ticket_source']}) — "
                                f"handshake دوباره ساخته شد.")
                        except Exception as _e:
                            log(f"  خطا در کشف دوباره: "
                                f"{redact_text(str(_e))} — retry متوقف "
                                f"می‌شود.")
                            ws_attempts.append({
                                "attempt": attempt_no,
                                "outcome": "rediscovery_error",
                                "error": redact_text(str(_e)),
                                "results": []})
                            probe_overall = "rediscovery_error"
                            break
                    else:
                        log("  کشف دوباره ممکن نیست (handshake-file یا "
                            "override دستی) — همان ticket قبلی دوباره "
                            "استفاده می‌شود (ممکن است تک‌مصرف باشد).")
                results = probe_connections(
                    host, args.ws_port, args.ws_path,
                    max(1, args.connections), args.probe_seconds,
                    current_frames, playback=not args.no_playback,
                    play_all=args.play_all_streams,
                    unpause=not args.no_unpause,
                    index_play=not args.no_index_play,
                    ws_via_proxy=args.ws_via_proxy,
                    ws_proxy=args.ws_proxy,
                    receive_video=not args.no_receive_video,
                    play_name_slash=args.play_name_slash,
                    pause_cycle=args.pause_cycle,
                    av_play_reset=args.av_play_reset,
                    av_create_name=args.av_create_name)
                _outs = [classify_probe_outcome(r) for r in results
                         if isinstance(r, dict)]
                _precedence = ("accepted", "connect_success_no_gateway",
                               "rejected", "idle_timeout", "closed",
                               "partial", "silent", "error",
                               "no_handshake")
                probe_overall = next(
                    (o for o in _precedence if o in _outs), "silent")
                ws_attempts.append({
                    "attempt": attempt_no,
                    "outcome": probe_overall,
                    "connections": len(results),
                    "results": [{
                        "index": r.get("index"),
                        "outcome": classify_probe_outcome(r),
                        "handshake_accepted": r.get("handshake_accepted"),
                        "gateway_accepted": r.get("gateway_accepted"),
                        "connect_rejected": r.get("connect_rejected"),
                        "close_info": r.get("close_info"),
                        "idle_timeout": r.get("idle_timeout"),
                        "server_frames": len(r.get("server_frames") or []),
                        "text_frames": len(
                            r.get("text_frame_summaries") or []),
                        "heartbeats_received": (r.get("keepalive") or {}).get(
                            "heartbeats_received", 0),
                        "getstats_sent": (r.get("keepalive") or {}).get(
                            "getstats_sent", 0),
                    } for r in results if isinstance(r, dict)]})
                report["ws_attempts"] = ws_attempts
                report["probe"] = results
                report["probe_handshake_sent"] = len(current_frames)
                log(f"  نتیجه تلاش {attempt_no}: {probe_overall}")
                if probe_overall in ("accepted",
                                     "connect_success_no_gateway"):
                    log("  *** سرور connect را پذیرفت — retry متوقف "
                        "می‌شود (موفقیت در تلاش "
                        f"{attempt_no}/{max_attempts}). ***")
                    break
                if attempt_no < max_attempts:
                    log(f"  سرور جواب مثبت نداد ({probe_overall}) — "
                        f"دوباره تلاش می‌کنم (مثل مرورگر).")
            report["probe_outcome"] = probe_overall
            report["probe_attempts_made"] = len(ws_attempts)
        report["probe"] = results
        report["probe_handshake_sent"] = len(probe_frames)
        # مسیر --ws-url (تست محلی) retry ندارد؛ نتیجه کلی را همین‌جا
        # از نتایج همان یک دور محاسبه می‌کنیم.
        if "probe_outcome" not in report:
            _o = [classify_probe_outcome(r) for r in results
                  if isinstance(r, dict)]
            _prec = ("accepted", "connect_success_no_gateway", "rejected",
                     "idle_timeout", "closed", "partial", "silent", "error",
                     "no_handshake")
            report["probe_outcome"] = next(
                (o for o in _prec if o in _o), "silent")
            report["probe_attempts_made"] = 1
        if any(r.get("idle_timeout") for r in results if isinstance(r, dict)):
            report["idle_timeout"] = True
            log("\n*** نتیجه probe: سرور WSFunc onError / idle Timeout فرستاد — "
                "یعنی handshake به‌موقع نرسید. handshake واقعی را با "
                "--handshake-file بفرست. ***")
        report["missing_pieces"] = [
            "اگر MP4 مستقیم در دسترس بود، WebSocket لازم نیست؛ "
            "در غیر این صورت پیام‌های JSON اول که worker.js بعد از 101 "
            "می‌فرستد (نام فیلدها و ترتیب آن‌ها) — از DevTools تب WS > Messages",
            "فرمت دقیق فریم‌های باینری (آیا FLV است یا تکه‌تکه شده)",
            "نام استریم‌های صدا/تصویر/اشتراک صفحه (مثلاً کدام استریم اول پخش می‌شود)",
            "مقادیر appInstance / account / sco-id اگر در صفحه نبودند",
            "صفحه ضبط یک صفحه launch است و به پخش‌کننده نمی‌رسد؛ "
            "handshake باید از WS > Messages آمد (راهنما: ws-messages-guide.md)",
        ]
        with open(stem + ".probe.json", "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        log(f"\nگزارش probe ذخیره شد: {stem}.probe.json")
        log("این فایل حاوی توکن/تیکت نیست و می‌توانی آن را برای تشخیص بفرستی.")
        # کد خروج probe: رد شدن نهایی فقط وقتی همه تلاش‌ها
        # تمام شدند، کد 3 است؛ سکوت (silent) کد 3 نیست — سرور رد نکرده،
        # فقط بی‌صدا مانده و پیام بعدی کلاینت نامعلوم است.
        if report.get("probe_outcome") == "rejected":
            log(f"خروج با کد 3: connect در همه "
                f"{report.get('probe_attempts_made', 1)} تلاش رد شد.")
            return 3
        if report.get("probe_outcome") == "silent":
            log("نتیجه probe: silent after connect — سرور در هیچ‌کدام از "
                "تلاش‌ها پاسخی نداد (نه رد، نه پذیرش)؛ پیام بعدی کلاینت "
                "نامعلوم است.")
        return 0

    # ---- مرحله ۴: ضبط ----
    log("\n== مرحله ۴: ضبط WebSocket ==")
    if args.full:
        log("حالت --full: ضبط کامل کلاس — بعد از رسیدن ایندکس، تا وقتی "
            "ادامه می‌یابد که مدیا به انتهای کلاس برسد (media_seconds "
            "به مدت ایندکس + 60 ثانیه مهلت)، یا همه استریم‌ها Play.Stop "
            "+ 120 ثانیه بدون باینری (فقط وقتی مدیا دست‌کم به 95٪ مدت "
            "کلاس رسیده باشد)، یا مدت ایندکس + 300 ثانیه سقف ایمنی؛ اگر "
            f"ایندکس نیامد، بعد از {args.duration:g} ثانیه متوقف "
            "می‌شود. توقف با Ctrl+C هم ممکن است.")
    else:
        log(f"مدت: {args.duration} ثانیه (توقف با Ctrl+C)")
    frames_to_send = []
    if args.handshake_file:
        try:
            preview = preview_handshake_file(args.handshake_file)
            log("پیش‌نمایش handshake-file (فقط نام فیلدها، نه مقدارها):")
            for label, direction, kind, keys in preview:
                log(f"  [{label}] {direction}/{kind}: {', '.join(keys)}")
            frames_to_send = load_handshake_file(
                args.handshake_file, resolved["ticket"],
                info["recording_id"], host, session, sco_id="",
                rtmp_url=resolved["rtmp_url"] or "",
                rtmp_id=resolved["rtmp_id"] or "")
            log(f"فریم‌های handshake از فایل خوانده شد: {len(frames_to_send)} مورد")
        except Exception as e:
            log(f"خطا در خواندن handshake-file: {redact_text(str(e))}")
            return 2
    elif args.try_experimental_handshake:
        warn("handshake حدسی و تاییدنشده ارسال می‌شود؛ "
             "اگر سرور جواب accepted نداد، یعنی این حدس اشتباه است.")
        frames_to_send = experimental_handshake_frames(
            resolved["ticket"], info["recording_id"], host)
    else:
        # اجرای قبلی پیش‌فرض: handshake واقعی (4 پیام) که در مرحله ۲ب ساخته شد.
        frames_to_send = list(real_frames)
        log(f"handshake واقعی {len(frames_to_send)} پیام — "
            f"بلافاصله بعد از connect فرستاده می‌شوند.")

    cap = Capture(stem)
    # لاگ سطح فریم: هر فریم دریافتی هر دو اتصال در
    # <stem>.frames.log می‌رود (اتصال/زمان/opcode/طول/16 بایت اول
    # باینری) و شمارش بر اساس opcode در probe.json زیر
    # capture.frame_opcodes ثبت می‌شود.
    frame_log = FrameLog(stem + ".frames.log")
    cap.frame_log = frame_log
    cap.conn_label = "control"
    # PlaybackDriver: بعد از accepted، «دکمه Play» را می‌زنیم.
    # در مرورگر ضبط خودبه‌خود پخش نمی‌شود؛ کاربر اول Play را می‌زند
    # (مشاهده حسین) — بدون این قدم، 60 ثانیه ضبط اجرای قبلی صفر فریم باینری داد.
    playback_driver = PlaybackDriver(
        enabled=not args.no_playback, play_all=args.play_all_streams,
        log_fn=log, unpause=not args.no_unpause,
        index_play=not args.no_index_play,
        receive_video=not args.no_receive_video,
        sent_log_path=stem + ".sent.jsonl",
        play_name_slash=args.play_name_slash,
        pause_cycle=args.pause_cycle,
        av_play_reset=args.av_play_reset,
        av_create_name=args.av_create_name,
        data_streams=not args.no_data_streams)
    cap.playback_driver = playback_driver
    stop = {"flag": False, "signum": None, "again": False}
    # وضعیت بازیابی با لینک تازه (اجرای قبلی: بدون سقف تعداد).
    link_state = {"asks": 0, "events": [], "last_ask": None,
                  "last_discovery_failed": False}

    def _sigint(signum, frame):
        # SIGINT (Ctrl+C / دکمه توقف GUI) و SIGTERM هر دو
        # یعنی «ضبط را تمام کن و از دانلودشده‌ها MP4 بساز»؛ قبلاً
        # فقط SIGINT گرفته می‌شد و بعد از حلقه ضبط هم هندلر
        # برداشته می‌شد، پس terminate وسط ساخت MP4 فرایند را
        # می‌کشت و فایلی ساخته نمی‌شد (اجرای piwwwm3lmxbq: app
        # بعد از 15 ثانیه خاتمه اجباری داد). حالا هندلر تا پایان
        # ساخت می‌ماند و سیگنال دوم نادیده گرفته می‌شود تا ساخت
        # فایل نهایی کامل شود؛ خاتمه اجباری واقعی با kill است
        # (دکمه توقف دوم در GUI).
        if stop["flag"]:
            stop["again"] = True
            return
        stop["flag"] = True
        stop["signum"] = signum

    old_handler = signal.signal(signal.SIGINT, _sigint)
    old_term_handler = signal.signal(signal.SIGTERM, _sigint)
    # Graceful stop file (GUI Stop button): Windows cannot deliver
    # SIGINT to a child process, so app.py creates this file and we
    # poll it; same effect as SIGINT -> build partial MP4, exit 130.
    _stop_file = os.environ.get("CONNECTDL_STOP_FILE") or ""
    if _stop_file:
        def _stop_file_watcher():
            while not stop["flag"]:
                if os.path.isfile(_stop_file):
                    stop["flag"] = True
                    stop["signum"] = "stop-file"
                    log("درخواست توقف رسید — ضبط تمام می‌شود و از "
                        "دانلودشده‌ها فایل نهایی ساخته می‌شود.")
                    return
                time.sleep(0.25)
        threading.Thread(target=_stop_file_watcher,
                         daemon=True).start()
    capture_t0 = None
    # فاز اتصال capture با retry ترتیبی (مثل probe اجرای قبلی؛ درس
    # اجرای pqgaq2vjilop: اتصال ساکت 68 ثانیه نشست تا idle Timeout).
    # هر تلاش handshake می‌فرستد و تا connect_wait ثانیه برای
    # Connect.Success صبر می‌کند؛ فقط با Success، همان اتصالِ باز به
    # حلقه ضبط می‌رسد و تایمر ضبط از آن لحظه شروع می‌شود.
    max_capture_attempts = 1 if args.no_retry else max(1, args.max_attempts)
    connect_wait = max(0.5, args.connect_wait_seconds)
    _capture_frames = {"current": list(frames_to_send)}

    def _make_capture_frames(attempt_no):
        nonlocal resolved, discovery
        if attempt_no == 1:
            return list(_capture_frames["current"])
        _can_rediscover = (not args.handshake_file
                           and not args.no_auto_discover
                           and not (args.ticket and
                                    (args.rtmp_url or args.rtmp_id)))
        if not _can_rediscover:
            log("  کشف دوباره ممکن نیست (handshake-file یا override "
                "دستی) — همان ticket قبلی دوباره استفاده می‌شود "
                "(ممکن است تک‌مصرف باشد).")
            return list(_capture_frames["current"])
        try:
            _disc2 = auto_discover(
                host, parts.scheme, url, info["recording_id"], session,
                page_jar, body, final_url, sco_value,
                url_style=args.connect_url_style)
            _res2 = resolve_handshake_sources(
                args.ticket, args.rtmp_url, args.rtmp_id,
                body, final_url, info["recording_id"],
                host, session, sco_value,
                discovery=_disc2, url_style=args.connect_url_style)
            if _res2["missing"]:
                log("  کشف دوباره ticket/rtmp نداد — retry متوقف می‌شود.")
                return None
            resolved = _res2
            discovery = _disc2
            _frames2 = build_real_handshake_frames(
                resolved["ticket"], resolved["rtmp_url"], host,
                fragment_video_packet=(args.fragment_video_packet == "true"))
            _capture_frames["current"] = _frames2
            report["handshake"]["ticket_source"] = resolved["ticket_source"]
            report["handshake"]["rtmp_url_source"] = resolved["rtmp_url_source"]
            report["handshake"]["rtmp_id_source"] = resolved["rtmp_id_source"]
            log("  ticket تازه کشف شد "
                f"({resolved['ticket_source']}) — handshake دوباره ساخته شد.")
            return list(_frames2)
        except Exception as _e:
            log(f"  خطا در کشف دوباره: {redact_text(str(_e))} — "
                f"retry متوقف می‌شود.")
            return None

    # ---- اتصال موازی دوم (مدیا) ----
    # سرنخ از اجرای واقعی قبلی (lecture1-vmtest2.*): اتصال control به
    # Play.Start + Data.Start روی هر 7 استریم رسید و باز هم 0 فریم
    # باینری آمد، در حالی که جواب‌های @getStats (responderId 3 به 4)
    # پرش ~3.9 مگابایت / ~15,000 پیام را نشان دادند و اتصال Play-click
    # مرورگر هم در 22 ثانیه 0 بایت گرفت در حالی که کلاس پخش می‌شد —
    # پس مدیا احتمالاً روی اتصال دیگری از اتصال‌های موازی مرورگر
    # می‌آید (توضیح جایگزین: شمارنده‌های @getStats aggregate سمت سرور
    # باشند). دو درس از دو اجرای واقعی (run 2) اتصال
    # مدیا با ticket تازه و دیر باز شد و به Connect.Success رسید ولی
    # gateway هرگز نیامد — پس حالا زود باز می‌شود (بلافاصله بعد از
    # gateway accepted اتصال control، H2) و اول ticket اتصال control
    # را دوباره استفاده می‌کند (H1: مرورگر اتصال‌های موازی‌اش را با
    # همان یک ticket باز می‌کند)، بعد ticket تازه، بعد ticket تازه با
    # reconnection:true (H3)؛ و تا gateway accepted خودش نیامده،
    # چیزی روی آن play نمی‌شود. مقدار ticket هرگز لاگ نمی‌شود.
    # (run 1) سرور اتصال control را وسط ضبط بست و recorder خارج شد —
    # پس اتصال دوباره وسط ضبط هم هست (رجوع به _try_reconnect_control
    # و _maybe_reconnect_media). وضعیت در dict نگه داشته می‌شود تا
    # closureها بدون nonlocal به آن برسند.
    media_enabled = (not args.no_media_conn) and (not args.no_playback)
    media_state = {"ws": None, "cap": None, "driver": None,
                   "keepalive": None, "attempted": False,
                   "gateway_wait_logged": False,
                   "reconnects": 0, "needs_reconnect": False,
                   "dead": False}
    media_connection_report = {
        "enabled": media_enabled,
        "media_conn_only": bool(args.media_conn_only),
        "attempted": False, "outcome": None, "attempts": [],
        "ws_via": None, "ticket_source": None,
        "handshake_accepted": False, "gateway_accepted": False,
        "connect_rejected": None, "close_info": {},
        "text_frames": 0, "binary_frames": 0, "binary_bytes": 0,
        "binary_by_ns": {}, "frames_file": None, "text_file": None,
        "playback": {}, "reconnects": [],
    }

    # استراتژی‌های اتصال مدیا، به ترتیب آزمایش در یک اجرا:
    # H1: مرورگر اتصال‌های موازی‌اش را با همان یک ticket باز می‌کند
    # (صفحه را یک بار می‌خواند) — پس اول ticket اتصال control را
    # دوباره استفاده کن؛ ticket تازه refetch ممکن است برای ثبت دوم
    # نامعتبر باشد (در run 2 اجرای قبلی، اتصال مدیا با ticket تازه به
    # Connect.Success رسید ولی gateway هرگز نیامد).
    # H2: زمان‌بندی — مرورگر همه اتصال‌ها را تقریباً هم‌زمان با لود
    # صفحه باز می‌کند؛ پس اتصال مدیا زود باز می‌شود (بلافاصله بعد از
    # gateway accepted اتصال control)، نه دیر بعد از playها.
    # H3: اگر هیچ‌کدام نشد، یک بار با reconnection:true (و ticket تازه).
    # نسخه 6 تلاش، یعنی چرخه همان 3 استراتژی دو بار تکرار
    # می‌شود: در اجرای واقعی قبلی (ضبط phodejzzmc7t) هر 3 تلاش ساکت
    # ماندند (~11 ثانیه هر کدام، 0 فریم، با 101) — برخلاف اجرای قبلی که
    # same-ticket در تلاش 1 به gateway رسید؛ silent-accept سرور
    # ناپایدار است و 3 تلاش کم است. هر تلاش fresh یک ticket تازه با
    # کشف دوباره می‌گیرد (رجوع به _media_frames_for_strategy) و بین
    # تلاش‌ها مکث backoff موجود (RETRY_BACKOFF_SECONDS: 1/2/3/5
    # ثانیه) هست؛ مهلت 10 ثانیه‌ای gateway به‌ازای هر تلاش دست
    # نخورده است. اتصال دوباره وسط ضبط هنوز فقط دو استراتژی fresh
    # را می‌گیرد ([1] و [2] همین فهرست).
    _media_strategies = [
        {"name": "same-ticket", "ticket": "control",
         "reconnection": False},
        {"name": "fresh-ticket", "ticket": "fresh",
         "reconnection": False},
        {"name": "fresh-ticket-reconnection", "ticket": "fresh",
         "reconnection": True},
        {"name": "same-ticket", "ticket": "control",
         "reconnection": False},
        {"name": "fresh-ticket", "ticket": "fresh",
         "reconnection": False},
        {"name": "fresh-ticket-reconnection", "ticket": "fresh",
         "reconnection": True},
    ]

    def _media_frames_for_strategy(strategy):
        """فریم‌های handshake اتصال مدیا برای یک استراتژی: ticket اتصال
        control (same-ticket) یا ticket تازه با کشف دوباره (fresh).
        مقدار ticket هرگز برنمی‌گردد/لاگ نمی‌شود — فقط فریم‌ها."""
        if strategy["ticket"] == "control":
            log("  اتصال مدیا: استراتژی same-ticket — ticket اتصال "
                "control دوباره استفاده می‌شود (H1: مرورگر اتصال‌های "
                "موازی‌اش را با همان یک ticket باز می‌کند).")
            media_connection_report["ticket_source"] = (
                "same-ticket (control ticket reused)")
            return list(_capture_frames["current"])
        _can_rediscover = (not args.handshake_file
                           and not args.no_auto_discover
                           and not (args.ticket and
                                    (args.rtmp_url or args.rtmp_id)))
        if not _can_rediscover:
            log("  اتصال مدیا: کشف دوباره ممکن نیست (handshake-file یا "
                "override دستی) — استراتژی fresh رد می‌شود.")
            return None
        try:
            # نکته مهم: auto_discover با بدنه مرحله ۱ صدا
            # زده شود، منبع اول (final-page-webrtc) همان ticket
            # کهنه اتصال control را برمی‌گرداند و با جفت کامل
            # همان‌جا متوقف می‌شود — یعنی ticket «تازه» نمی‌شود.
            # پس launch_body خالی می‌فرستیم تا منبع اول چیزی پیدا
            # نکند و منبع دوم (خواندن دوباره لینک با کوکی session)
            # صفحه را دوباره بخواند و ticket تازه بسازد.
            _disc_m = auto_discover(
                host, parts.scheme, url, info["recording_id"],
                session, page_jar, "", final_url, sco_value,
                url_style=args.connect_url_style)
            _res_m = resolve_handshake_sources(
                args.ticket, args.rtmp_url, args.rtmp_id,
                body, final_url, info["recording_id"],
                host, session, sco_value,
                discovery=_disc_m, url_style=args.connect_url_style)
            if _res_m["missing"]:
                log("  اتصال مدیا: کشف دوباره ticket/rtmp نداد — "
                    "استراتژی fresh رد می‌شود.")
                return None
            _frames_m = build_real_handshake_frames(
                _res_m["ticket"], _res_m["rtmp_url"], host,
                fragment_video_packet=(
                    args.fragment_video_packet == "true"),
                reconnection=strategy["reconnection"])
            media_connection_report["ticket_source"] = (
                f"{strategy['name']} (media-conn-refetch "
                f"({_res_m['ticket_source']}))")
            log("  اتصال مدیا: ticket تازه کشف شد "
                f"({_res_m['ticket_source']}) — handshake با "
                f"reconnection={strategy['reconnection']} ساخته شد.")
            return list(_frames_m)
        except Exception as _e:
            log(f"  اتصال مدیا: خطا در کشف دوباره: "
                f"{redact_text(str(_e))}")
            return None

    def _open_media_conn(strategies=None, reuse=False):
        """اتصال دوم مدیا را با استراتژی‌های داده‌شده (به ترتیب) باز
        می‌کند: Capture جدا (فایل‌های <stem>.media.*) + PlaybackDriver
        جدا (labelهای media- در همان sent.jsonl) + keep-alive جدا.
        هر استراتژی یک connect_capture_ws با max_attempts=1 است که بعد
        از Connect.Success تا MEDIA_GATEWAY_WAIT_SECONDS برای gateway
        accepted هم صبر می‌کند؛ اگر gateway نیامد، outcome برابر
        «gateway_timeout» است و استراتژی بعدی آزمایش می‌شود.
        در صورت شکست همه استراتژی‌ها، فقط control ادامه می‌دهد.
        reuse=True (اتصال دوباره وسط ضبط): همان Capture/Driver قبلی
        دوباره استفاده می‌شوند و درایور با reset_for_reconnect صفر
        می‌شود (ایندکس نگه داشته می‌شود)."""
        if strategies is None:
            strategies = list(_media_strategies)
        if not reuse:
            media_state["attempted"] = True
            media_connection_report["attempted"] = True
        log("\n  == اتصال دوم مدیا  ==")
        if reuse:
            log("  اتصال مدیا وسط ضبط بسته شد — با استراتژی‌های تازه "
                "دوباره باز می‌کنم.")
        else:
            log("  اتصال control به gateway accepted رسید؛ حالا اتصال دوم "
                "را برای مدیا زود باز می‌کنم (H2: مرورگر همه اتصال‌ها "
                "را هم‌زمان با لود صفحه باز می‌کند).")
        _mcap = media_state["cap"]
        _mdriver = media_state["driver"]
        _mkeep = media_state["keepalive"]
        if _mcap is None or _mdriver is None or _mkeep is None:
            _mcap = Capture(stem + ".media")
            # اتصال مدیا هم در همان frames.log می‌رود، با برچسب
            # "media" (شمارش opcode به‌ازای هر اتصال جدا است).
            _mcap.frame_log = frame_log
            _mcap.conn_label = "media"
            _mdriver = PlaybackDriver(
                enabled=True, play_all=args.play_all_streams,
                log_fn=log, unpause=not args.no_unpause,
                index_play=False,
                receive_video=not args.no_receive_video,
                sent_log_path=stem + ".sent.jsonl",
                label_prefix="media-",
                play_name_slash=args.play_name_slash,
                pause_cycle=args.pause_cycle,
                av_play_reset=args.av_play_reset,
                av_create_name=args.av_create_name,
                # استریم‌های داده فقط روی اتصال control play
                # می‌شوند؛ اتصال مدیا فقط مدیا را تکرار می‌کند.
                data_streams=False)
            _mcap.playback_driver = _mdriver
            _mkeep = KeepAlive()
            _mdriver.responder_fn = _mkeep.next_responder_id
            media_state.update({"cap": _mcap, "driver": _mdriver,
                                "keepalive": _mkeep})
            media_connection_report["frames_file"] = _mcap.frames_path
            media_connection_report["text_file"] = _mcap.text_path
        elif reuse:
            _mdriver.reset_for_reconnect()
            media_state["gateway_wait_logged"] = False
        _last_outcome = None
        for _si, _strategy in enumerate(strategies):
            # مکث backoff موجود بین تلاش‌های اتصال مدیا (بعد
            # از هر تلاش ناموفق، قبل از تلاش بعدی؛ قبل از تلاش اول
            # مکثی نیست). RETRY_BACKOFF_SECONDS همان آرایه retry
            # ترتیبی probe/capture است (1/2/3/5 ثانیه).
            if _si > 0:
                _mdelay = RETRY_BACKOFF_SECONDS[
                    min(_si - 1, len(RETRY_BACKOFF_SECONDS) - 1)]
                log(f"  اتصال مدیا: مکث {_mdelay} ثانیه قبل از تلاش "
                    f"{_si + 1}/{len(strategies)}.")
                time.sleep(_mdelay)
            _frames = _media_frames_for_strategy(_strategy)
            if _frames is None:
                continue
            log(f"  اتصال مدیا: استراتژی {_strategy['name']} "
                f"(تلاش {_si + 1}/{len(strategies)}، "
                f"reconnection={_strategy['reconnection']}) — handshake "
                f"فرستاده می‌شود.")
            _mws, _mattempts, _moutcome = connect_capture_ws(
                ws_url, lambda _n, _f=_frames: list(_f), _mcap,
                max_attempts=1, connect_wait=connect_wait,
                ws_via_proxy=args.ws_via_proxy, ws_proxy=args.ws_proxy,
                wait_for_gateway=True,
                gateway_wait=MEDIA_GATEWAY_WAIT_SECONDS)
            for _a in _mattempts:
                _a["ticket_strategy"] = _strategy["name"]
                _a["reconnection"] = bool(_strategy["reconnection"])
            media_connection_report["attempts"].extend(_mattempts)
            media_connection_report["outcome"] = _moutcome
            _last_outcome = _moutcome
            if _mws is not None:
                media_state["ws"] = _mws
                _mkeep.start()
                media_connection_report["ws_via"] = _mws.ws_via
                media_connection_report["handshake_accepted"] = True
                media_connection_report["gateway_accepted"] = \
                    _mcap.gateway_accepted
                log(f"  *** اتصال مدیا برقرار شد (مسیر: {_mws.ws_via} | "
                    f"استراتژی: {_strategy['name']}) — gateway accepted: "
                    f"{_mcap.gateway_accepted}؛ حالا همان استریم‌ها روی "
                    f"اتصال دوم هم play می‌شوند. ***")
                return True
            log(f"  اتصال مدیا با استراتژی {_strategy['name']} نشد "
                f"({_moutcome}) — استراتژی بعدی.")
        log(f"  *** اتصال مدیا برقرار نشد ({_last_outcome}) — فقط با "
            f"اتصال control ادامه می‌دهم. ***")
        media_connection_report["handshake_accepted"] = \
            _mcap.handshake_accepted
        media_connection_report["gateway_accepted"] = \
            _mcap.gateway_accepted
        media_connection_report["connect_rejected"] = \
            _mcap.connect_rejected
        if not reuse:
            _mcap.close()
        return False

    def _sync_and_play_media():
        """ایندکس اتصال control را به درایور مدیا می‌دهد و استریم‌های
        تازه را روی اتصال مدیا play می‌کند (افزایشی).
        درایور مدیا فقط وقتی play می‌کند که gateway accepted
        خودش رسیده باشد: در run 2 اجرای قبلی، اتصال مدیا Connect.Success
        گرفت ولی gateway هرگز نیامد، و درایور 7 بار createNetStream
        کور فرستاد و هیچ جوابی نگرفت."""
        _mws = media_state["ws"]
        _md = media_state["driver"]
        _mcap = media_state["cap"]
        if _mws is None or _md is None or _mcap is None:
            return False
        if not _mcap.gateway_accepted:
            if not media_state.get("gateway_wait_logged"):
                media_state["gateway_wait_logged"] = True
                log("  اتصال مدیا: gateway accepted هنوز نیامده — play "
                    "نگه داشته شده است (در اجرای قبلی، createNetStream کور "
                    "فرستاده می‌شد و سرور هیچ جوابی نمی‌داد).")
            return False
        _md.sync_index_from(playback_driver)
        _played = _md.maybe_play_media(_mws)
        # چرخه pause اتصال مدیا (فقط با --pause-cycle).
        _cycled = _md.maybe_pause_cycle(_mws)
        return _played or _cycled

    def _maybe_open_media_conn():
        """محرک اتصال مدیا (فقط یک بار، زود): بلافاصله بعد از gateway
        accepted اتصال control (H2) — دیگر منتظر ایندکس و play
        اتصال control نمی‌مانیم؛ در اجرای قبلی باز کردن دیر (بعد از playها)
        یکی از مظنون‌های شکست gateway اتصال مدیا بود."""
        if (not media_enabled or media_state["attempted"]
                or media_state["ws"] is not None
                or not cap.gateway_accepted):
            return False
        return _open_media_conn()

    def _maybe_reconnect_media():
        """اتصال دوباره مدیا وسط ضبط (حداکثر 3 بار): بعد از بستن اتصال
        مدیا، با ticket تازه (و بعد با reconnection:true) دوباره باز
        می‌شود؛ درایور مدیا با reset_for_reconnect صفر می‌شود و
        استریم‌ها روی اتصال تازه دوباره play می‌شوند."""
        if (not media_enabled or not media_state.get("needs_reconnect")
                or media_state["ws"] is not None
                or media_state.get("dead")):
            return False
        if media_state["reconnects"] >= MAX_MID_CAPTURE_RECONNECTS:
            media_state["needs_reconnect"] = False
            media_state["dead"] = True
            log("  اتصال مدیا: سقف اتصال دوباره (3 بار) تمام شد — دیگر "
                "تلاش نمی‌کنم.")
            return False
        _delay = MID_CAPTURE_RECONNECT_BACKOFF_SECONDS[
            min(media_state["reconnects"],
                len(MID_CAPTURE_RECONNECT_BACKOFF_SECONDS) - 1)]
        media_state["reconnects"] += 1
        media_state["needs_reconnect"] = False
        log(f"  اتصال دوباره مدیا (تلاش {media_state['reconnects']}/"
            f"{MAX_MID_CAPTURE_RECONNECTS}) — مکث {_delay} ثانیه.")
        time.sleep(_delay)
        _ok = _open_media_conn(
            strategies=[_media_strategies[1], _media_strategies[2]],
            reuse=True)
        if not _ok and (media_state["reconnects"]
                        >= MAX_MID_CAPTURE_RECONNECTS):
            media_state["dead"] = True
            log("  اتصال مدیا: اتصال دوباره هم نشد و سقف تمام شد.")
        return _ok

    def _send_media_keepalive():
        """@getStats اتصال مدیا (هر 5 ثانیه، بعد از Success خودش)."""
        _mws = media_state["ws"]
        _mkeep = media_state["keepalive"]
        _mcap = media_state["cap"]
        if _mws is None or _mkeep is None or _mcap is None:
            return False
        sent = _mkeep.maybe_send(_mws, time.time(),
                                 _mcap.handshake_accepted)
        if sent is not None:
            _mcap.getstats_sent = _mkeep.sent
            _mcap.keepalive_first_after_success = \
                _mkeep.first_sent_after_success
            _mcap.keepalive_waited_for_success = \
                _mkeep.waited_for_success
            log(f"  keep-alive (مدیا): @getStats ارسال شد "
                f"(responderId={sent['responder_id']})")
            return True
        return False

    # ---- دانلود موازی با سگمنت‌ها ----
    # کلاس به N بخش مساوی تقسیم می‌شود و هر بخش روی یک اتصال
    # WebSocket جدا، هم‌زمان، دانلود می‌شود (تست زنده 2026-12-26:
    # 3 اتصال → 3.17 برابر). اتصال control خودش سگمنت 0 است
    # (discovery + استریم‌های داده + پنجره [0, D/N]) و جای اتصال
    # مدیای جداگانه  را سگمنت‌های 1 تا N-1 می‌گیرند — پس در
    # حالت سگمنت، media_enabled خاموش است و ماشین مدیا اصلاً
    # استفاده نمی‌شود. هر اتصال سگمنت یک thread خواننده جدا دارد
    # (اجباری — درس تست C اجرای اول: حلقه تک‌نخی round-robin با
    # recv بلوکه‌شونده نرخ خواندن 4 اتصال را به ~12 فریم/ثانیه
    # رساند). نخ اصلی فقط می‌فرستد (play/keep-alive) و threadها
    # فقط می‌خوانند؛ وضعیت مشترک (set/dict) با GIL اتمی است.
    segments_n = 1 if args.no_segments else _seg_arg
    segment_mode = bool(segments_n > 1 and not args.no_playback
                        and not args.media_conn_only)
    if segments_n > 1 and args.no_playback:
        log("حالت سگمنت با --no-playback خاموش است — تک‌اتصالی.")
    if segments_n > 1 and args.media_conn_only:
        log("حالت سگمنت با --media-conn-only خاموش است — اتصال مدیا جدا.")
    if segment_mode:
        media_enabled = False
        log(f"حالت سگمنت : کلاس به {segments_n} بخش تقسیم و "
            f"هم‌زمان دانلود می‌شود؛ اتصال مدیا جداگانه نیست.")
    seg_cfg = {"mode": segment_mode, "n": segments_n,
               "planned": False, "plan": [], "fallback": None,
               "index_first_seen_at": None,
               "index_last_change_at": None,
               "index_stream_count": 0}
    segment_report = {
        "enabled": segment_mode, "segments_n": segments_n,
        "mode": "segments" if segment_mode else "single",
        "planned": False, "plan": [], "fallback": None,
        "segments": [], "merge": None,
        "aggregate_speed_factor": None,
    }
    # سگمنت 0 = اتصال control (cap/driver از قبل ساخته شده‌اند؛
    # ws بعد از connect در حلقه ضبط ست می‌شود). پنجره‌اش بعد از
    # برنامه‌ریزی ست می‌شود ([0, D/N]).
    segment_states = [{
        "index": 0, "label": "control", "start_s": 0.0, "end_s": None,
        "ws": None, "cap": cap, "driver": playback_driver,
        "keepalive": None, "attempted": False,
        "gateway_accepted": False, "done": False, "done_at": None,
        "closed": False, "needs_reconnect": False, "reconnects": 0,
        "dead": False, "attempts": [], "open_attempts": 0,
        "handover_attempts": [], "handover_pending": False,
        "missing_ranges": [],
        "next_retry_at": 0.0, "play_started_at": None,
        "start_rejected": [], "epochs": [], "epoch_no": 1,
        "frames_file": cap.frames_path,
    }]

    def _snapshot_epoch(state):
        """یک epoch (دوره) از یک اتصال سگمنت را ببند: فایل
        فریم‌های فعلی + plays همان دوره در state["epochs"] می‌ماند
        تا مرج با نگاشت درست nsId→play انجام شود (بعد از اتصال
        دوباره، nsIdها دوباره استفاده می‌شوند ولی نگاشت همان است؛
        بعد از رد شدن یک استریم، نگاشت عوض می‌شود — پس epoch عوض
        می‌شود). فایل بسته نمی‌شود (thread خواننده ممکن است هنوز
        یک فریم به آن بنویسد)؛ فقط flush می‌شود و در finally بسته
        می‌شود. برمی‌گرداند snapshot یا None."""
        _drv = state.get("driver")
        _cap = state.get("cap")
        if _drv is None or _cap is None:
            return None
        try:
            _cap.f.flush()
            _cap.tf.flush()
        except Exception:
            pass
        _snap = {"label": state.get("label"),
                 "frames_path": _cap.frames_path,
                 "plays": [dict(m) for m in (_drv.media_played or [])]}
        state.setdefault("epochs", []).append(_snap)
        state.setdefault("epoch_caps", []).append(_cap)
        return _snap

    def _segment_epochs_sources(state):
        """منابع مرج برای یک سگمنت: epochهای بسته‌شده + epoch
        جاری (cap فعلی + media_played فعلی درایور). هر منبع
        {label, frames_path, plays, seg_start_s, seg_end_s} است و
        هر play به شکل مرج است: {ns_id, stream_name, stream_type,
        start_s}."""
        def _to_merge_plays(plays):
            return [{"ns_id": m.get("nsId"),
                     "stream_name": m.get("streamName"),
                     "stream_type": m.get("streamType", ""),
                     "start_s": m.get("start", 0.0)}
                    for m in (plays or []) if m.get("nsId")]
        _srcs = []
        for _ep in (state.get("epochs") or []):
            _srcs.append({"label": _ep.get("label"),
                          "frames_path": _ep.get("frames_path"),
                          "plays": _to_merge_plays(_ep.get("plays")),
                          "seg_start_s": state.get("start_s", 0.0),
                          "seg_end_s": state.get("end_s")})
        _drv = state.get("driver")
        _cap = state.get("cap")
        if _drv is not None and _cap is not None:
            _srcs.append({"label": state.get("label"),
                          "frames_path": _cap.frames_path,
                          "plays": _to_merge_plays(_drv.media_played),
                          "seg_start_s": state.get("start_s", 0.0),
                          "seg_end_s": state.get("end_s")})
        return _srcs

    def _segment_state_coverage(state, now=None):
        """پوشش یک سگمنت روی همه epochهایش: (position_s,
        covered_s, intervals). هر epoch یک جفت (plays, cap) دارد —
        epoch جاری (cap زنده + media_played فعلی) و epochهای
        بسته‌شده (cap در epoch_caps + plays snapshot).
        سقف اعتبار دیواری: موقعیت هر بازه به «شروع play +
        زمان دیواری گذشته از شروع play + تلورانس انفجار (90 ثانیه)»
        بریده می‌شود. سرور مدیا را ~1x می‌فرستد؛ اگر timestamp
        باینری بیشتر از این ادعا کرد (مثلاً timestamp ویدیو نسبت
        به ابتدای استریم باشد، نه نسبت به شروع play)، آن بازه
        بریده می‌شود تا سگمنت زودهنگام «تمام» نشود. تعداد بریدگی‌ها
        در state["position_clamps"] شمرده می‌شود و اولین بارش لاگ
        می‌شود (برای عیب‌یابی در probe.json)."""
        _end = state.get("end_s")
        if _end is None:
            return float(state.get("start_s", 0.0)), 0.0, []
        _now = time.time() if now is None else float(now)
        _play_started_at = state.get("play_started_at")
        _pairs = []
        _drv = state.get("driver")
        if _drv is not None and state.get("cap") is not None:
            _pairs.append((list(_drv.media_played or []),
                           state["cap"]))
        for _ep in (state.get("epochs") or []):
            _cap_obj = None
            for _ec in (state.get("epoch_caps") or []):
                if _ec.frames_path == _ep.get("frames_path"):
                    _cap_obj = _ec
                    break
            if _cap_obj is not None:
                _pairs.append((_ep.get("plays") or [], _cap_obj))
        _all = []
        _pos = float(state.get("start_s", 0.0))
        for _plays, _cap_obj in _pairs:
            for m in _plays:
                _ns = m.get("nsId")
                if not _ns:
                    continue
                try:
                    _start = float(m.get("start") or 0.0)
                except (TypeError, ValueError):
                    _start = 0.0
                _max_ts = getattr(_cap_obj, "binary_max_ts_ms",
                                  None) or {}
                _ts = _max_ts.get(_ns)
                if _ts is None:
                    _ts = (_cap_obj.binary_last_ts_ms or {}).get(_ns)
                if _ts is None:
                    continue
                _e = min(_start + float(_ts) / 1000.0, float(_end))
                if _play_started_at is not None:
                    _elapsed = max(
                        0.0, _now - float(_play_started_at))
                    _plausible = (
                        _start + _elapsed
                        + SEGMENT_POSITION_BURST_ALLOWANCE_SECONDS)
                    if _e > _plausible + 1.0:
                        state["position_clamps"] = (
                            state.get("position_clamps", 0) + 1)
                        if state.get("position_clamps", 0) == 1:
                            log(f"  سگمنت {state.get('index')}: "
                                f"timestamp باینری استریم "
                                f"{m.get('streamName')} بیشتر از حد "
                                f"ممکن است (موقعیت {_e:.1f} ولی با "
                                f"گذشت {_elapsed:.0f} ثانیه دیواری "
                                f"حداکثر {_plausible:.1f} ممکن است) — "
                                f"به سقف بریده شد تا سگمنت زودهنگام "
                                f"تمام نشود.")
                        _e = min(_e, _plausible)
                _a = max(_start, float(state.get("start_s", 0.0)))
                if _e > _a:
                    _all.append((_a, _e))
                    if _e > _pos:
                        _pos = _e
        return _pos, union_covered_seconds(_all), _all

    def _segment_resume_starts(state):
        """انتهای پوشش هر استریم playشدهٔ یک سگمنت:
        {streamName: covered_till_s} روی اتصال زنده + همهٔ epochها
        (بیشینه؛ همان جفت‌های (plays, cap) در
        _segment_state_coverage). برای از سرگیری playها بعد از
        اتصال دوباره (مرگ خاموش یا بستن شناسایی‌شده) استفاده
        می‌شود؛ استریمی که هیچ فریم باینری‌ای نگرفته در نتیجه
        نیست و از سر پنجره‌اش play می‌شود."""
        _pairs = []
        _drv = state.get("driver")
        if _drv is not None and state.get("cap") is not None:
            _pairs.append((list(_drv.media_played or []),
                           state["cap"]))
        for _ep in (state.get("epochs") or []):
            _cap_obj = None
            for _ec in (state.get("epoch_caps") or []):
                if _ec.frames_path == _ep.get("frames_path"):
                    _cap_obj = _ec
                    break
            if _cap_obj is not None:
                _pairs.append((_ep.get("plays") or [], _cap_obj))
        _out = {}
        for _plays, _cap_obj in _pairs:
            for _nm, _till in segment_play_covered_till(
                    _plays, _cap_obj).items():
                if _nm not in _out or _till > _out[_nm]:
                    _out[_nm] = _till
        return _out

    def _segment_reader_loop(state):
        """thread خواننده یک اتصال سگمنت: recv_frame می‌خواند
        و فریم را به Capture همان اتصال می‌دهد؛ on_text درایور هم
        همان‌جا (در thread) اجرا می‌شود. روی بسته شدن اتصال،
        needs_reconnect ست می‌شود تا نخ اصلی اتصال دوباره باز کند.
        اگر اتصال چون سگمنت تمام شده بسته شد (done)، اتصال دوباره
        نمی‌خواهد."""
        while (not state.get("stop_reader")
               and state.get("ws") is not None):
            _ws = state.get("ws")
            _cap = state.get("cap")
            if _ws is None or _cap is None:
                break
            try:
                _op, _pl = _ws.recv_frame(timeout=0.5)
            except WSClosed as e:
                if state.get("stop_reader") or state.get("done"):
                    break
                _elapsed = (round(time.time() - capture_t0, 3)
                            if capture_t0 else 0)
                _cap.close_info = describe_close(
                    e, seconds_until_close=_elapsed)
                log(f"  سگمنت {state['index']}: اتصال بسته شد بعد از "
                    f"{_elapsed} ثانیه: code={e.code} "
                    f"reason={redact_text(e.reason)} — اتصال دوباره "
                    "انجام می‌شود.")
                state["closed"] = True
                state["needs_reconnect"] = True
                # ws را هم خالی کن تا حلقهٔ اتصال دوباره
                # سگمنت را رد نکند (باگ سگمنت 6 بعد از 80
                # ثانیه بسته شد ولی چون ws خالی نشده بود، reconnect
                # نشد و تا Ctrl+C در probe ‏live: True‏ ماند؛
                # اتصال مدیا همین کار را می‌کند).
                state["ws"] = None
                break
            except (socket.timeout, TimeoutError):
                continue
            except Exception as e:
                if state.get("stop_reader") or state.get("done"):
                    break
                log(f"  سگمنت {state['index']}: خطا در خواندن فریم: "
                    f"{redact_text(str(e))} — اتصال دوباره انجام "
                    "می‌شود.")
                state["closed"] = True
                state["needs_reconnect"] = True
                state["ws"] = None  # مثل بستن شناسایی‌شده
                break
            # هر فریم رسیده (متنی یا باینری) یعنی اتصال
            # زنده است؛ زمانش برای تشخیص مرگ خاموش ثبت می‌شود.
            state["last_frame_at"] = time.time()
            if _op == 1:
                _cap.on_frame("text", _pl)
            elif _op == 2:
                _cap.on_frame("binary", _pl)

    def _start_segment_reader(state):
        """thread خواننده یک اتصال سگمنت را (اگر زنده نیست)
        شروع می‌کند."""
        _t = state.get("reader_thread")
        if _t is not None and _t.is_alive():
            return
        state["stop_reader"] = False
        _t = threading.Thread(target=_segment_reader_loop,
                              args=(state,), daemon=True,
                              name="reader-seg%d" % state["index"])
        state["reader_thread"] = _t
        _t.start()

    def _stop_segment_reader(state, join_timeout=3.0):
        """thread خواننده را متوقف می‌کند (در پایان ضبط)."""
        state["stop_reader"] = True
        _t = state.get("reader_thread")
        if _t is not None and _t.is_alive():
            _t.join(timeout=join_timeout)
        state["reader_thread"] = None

    def _segment_frames_for_strategy(seg_index, strategy):
        """فریم‌های handshake یک اتصال سگمنت برای یک استراتژی:
        same-ticket (ticket اتصال control) یا fresh (کشف دوباره).
        مقدار ticket هرگز برنمی‌گردد/لاگ نمی‌شود — فقط فریم‌ها.
        (آینه _media_frames_for_strategy، با لاگ «سگمنت i».)"""
        if strategy["ticket"] == "control":
            log(f"  سگمنت {seg_index}: استراتژی same-ticket — ticket "
                f"اتصال control دوباره استفاده می‌شود (در تست زنده، "
                f"همان یک ticket برای 4 اتصال هم‌زمان به gateway "
                f"رسید).")
            return list(_capture_frames["current"])
        _can_rediscover = (not args.handshake_file
                           and not args.no_auto_discover
                           and not (args.ticket and
                                    (args.rtmp_url or args.rtmp_id)))
        if not _can_rediscover:
            log(f"  سگمنت {seg_index}: کشف دوباره ممکن نیست "
                f"(handshake-file یا override دستی) — استراتژی fresh "
                f"رد می‌شود.")
            return None
        try:
            _disc_m = auto_discover(
                host, parts.scheme, url, info["recording_id"],
                session, page_jar, "", final_url, sco_value,
                url_style=args.connect_url_style)
            _res_m = resolve_handshake_sources(
                args.ticket, args.rtmp_url, args.rtmp_id,
                body, final_url, info["recording_id"],
                host, session, sco_value,
                discovery=_disc_m, url_style=args.connect_url_style)
            if _res_m["missing"]:
                # کشف ناموفق می‌تواند نشانهٔ منقضی‌شدن
                # نشست/لینک باشد؛ برای پنجرهٔ لینک تازه ثبت می‌شود.
                link_state["last_discovery_failed"] = True
                log(f"  سگمنت {seg_index}: کشف دوباره ticket/rtmp نداد "
                    f"— استراتژی fresh رد می‌شود.")
                return None
            _frames_m = build_real_handshake_frames(
                _res_m["ticket"], _res_m["rtmp_url"], host,
                fragment_video_packet=(
                    args.fragment_video_packet == "true"),
                reconnection=strategy["reconnection"])
            link_state["last_discovery_failed"] = False
            log(f"  سگمنت {seg_index}: ticket تازه کشف شد "
                f"({_res_m['ticket_source']}) — handshake با "
                f"reconnection={strategy['reconnection']} ساخته شد.")
            return list(_frames_m)
        except Exception as _e:
            link_state["last_discovery_failed"] = True
            log(f"  سگمنت {seg_index}: خطا در کشف دوباره: "
                f"{redact_text(str(_e))}")
            return None

    def _open_segment_conn(seg_index, reuse=False, strategies=None):
        """اتصال سگمنت seg_index را باز می‌کند: در اولین باز
        شدن، Capture جدا (stem.seg{i}) + PlaybackDriver پنجره‌دار
        (بدون استریم داده) + KeepAlive جدا؛ در اتصال دوباره
        (reuse)، epoch قبلی snapshot می‌شود و Capture تازه برای دوره
        تازه ساخته می‌شود (تا نگاشت nsId→play در مرج درست بماند).
        استراتژی‌ها به ترتیب: same-ticket، fresh،
        fresh+reconnection (نردبان اجرای قبلی). برمی‌گرداند True اگر اتصال
        با gateway accepted برقرار شد."""
        state = segment_states[seg_index]
        plan = seg_cfg["plan"][seg_index] if seg_index < len(
            seg_cfg["plan"]) else None
        if plan is None:
            return False
        if strategies is None:
            strategies = list(_media_strategies[:3])
        state["attempted"] = True
        state["open_attempts"] = state.get("open_attempts", 0) + 1
        log(f"\n  == اتصال سگمنت {seg_index} "
            f"[{plan['start_s']:g} تا {plan['end_s']:g} ثانیه] "
            f"(تلاش باز کردن #{state['open_attempts']}) ==")
        _cap = state.get("cap")
        _drv = state.get("driver")
        _keep = state.get("keepalive")
        if _cap is None or _drv is None or _keep is None:
            _cap = Capture(stem + f".seg{seg_index}")
            _cap.frame_log = frame_log
            _cap.conn_label = f"seg{seg_index}"
            _drv = PlaybackDriver(
                enabled=True, play_all=args.play_all_streams,
                log_fn=log, unpause=not args.no_unpause,
                index_play=False,
                receive_video=not args.no_receive_video,
                sent_log_path=stem + ".sent.jsonl",
                label_prefix=f"seg{seg_index}-",
                play_name_slash=args.play_name_slash,
                pause_cycle=args.pause_cycle,
                av_play_reset=args.av_play_reset,
                av_create_name=args.av_create_name,
                data_streams=not args.no_data_streams,
                segment_start_s=plan["start_s"],
                segment_end_s=plan["end_s"],
                data_start_s=plan["start_s"],
                tail_probe_streams=[
                    {"streamName": _pl["streamName"],
                     "streamType": _pl.get("streamType"),
                     "start_s": _pl.get("stream_start_s")}
                    for _pl in (plan.get("plays") or [])
                    if _pl.get("tail_probe")])
            _cap.playback_driver = _drv
            _keep = KeepAlive()
            _drv.responder_fn = _keep.next_responder_id
            state.update({"cap": _cap, "driver": _drv,
                          "keepalive": _keep,
                          "frames_file": _cap.frames_path,
                          "epoch_caps": []})
        elif reuse:
            _snapshot_epoch(state)
            _drv.reset_for_reconnect()
            state["epoch_no"] = state.get("epoch_no", 1) + 1
            _cap2 = Capture(
                stem + f".seg{seg_index}.r{state['epoch_no']}")
            _cap2.frame_log = frame_log
            _cap2.conn_label = f"seg{seg_index}"
            _cap2.playback_driver = _drv
            state["cap"] = _cap2
            state["frames_file"] = _cap2.frames_path
            _cap = _cap2
        _last_outcome = None
        for _si, _strategy in enumerate(strategies):
            # توقف وسط باز کردن اتصال: استراتژی بعدی شروع
            # نمی‌شود تا ساخت MP4 جزئی معطل نماند.
            if stop["flag"]:
                return False
            if _si > 0:
                _mdelay = RETRY_BACKOFF_SECONDS[
                    min(_si - 1, len(RETRY_BACKOFF_SECONDS) - 1)]
                log(f"  سگمنت {seg_index}: مکث {_mdelay} ثانیه قبل از "
                    f"تلاش {_si + 1}/{len(strategies)}.")
                time.sleep(_mdelay)
            _frames = _segment_frames_for_strategy(seg_index, _strategy)
            if _frames is None:
                continue
            log(f"  سگمنت {seg_index}: استراتژی {_strategy['name']} "
                f"(تلاش {_si + 1}/{len(strategies)}، "
                f"reconnection={_strategy['reconnection']}) — handshake "
                f"فرستاده می‌شود.")
            _ws, _attempts, _outcome = connect_capture_ws(
                ws_url, lambda _n, _f=_frames: list(_f), _cap,
                max_attempts=1, connect_wait=connect_wait,
                ws_via_proxy=args.ws_via_proxy, ws_proxy=args.ws_proxy,
                wait_for_gateway=True,
                gateway_wait=MEDIA_GATEWAY_WAIT_SECONDS)
            for _a in _attempts:
                _a["ticket_strategy"] = _strategy["name"]
                _a["reconnection"] = bool(_strategy["reconnection"])
            state["attempts"].extend(_attempts)
            _last_outcome = _outcome
            if _ws is not None:
                state["ws"] = _ws
                state["closed"] = False
                state["needs_reconnect"] = False
                _keep.start()
                state["gateway_accepted"] = _cap.gateway_accepted
                _start_segment_reader(state)
                # مبنای تشخیص مرگ خاموش: از همین لحظه
                # اتصال زنده است (هر فریم رسیده last_frame_at را
                # در thread خواننده تازه می‌کند).
                state["connected_at"] = time.time()
                state["last_frame_at"] = time.time()
                state["stalled_at"] = None
                # از سرگیری از پوشش: playها از انتهای پوشش
                # هر استریم ادامه یابند (به‌جای شروع پنجره)؛
                # resume_starts در حلقهٔ اتصال دوباره حساب شده است.
                _rs = state.get("resume_starts")
                if _rs:
                    _drv2 = state.get("driver")
                    if _drv2 is not None:
                        _drv2.resume_starts = dict(_rs)
                        log(f"  سگمنت {seg_index}: playها از انتهای "
                            "پوشش قبلی ادامه می‌یابند "
                            f"({len(_rs)} استریم) — فریم‌های تکراری "
                            "در مرج حذف می‌شوند.")
                    state["resume_starts"] = None
                log(f"  *** سگمنت {seg_index} برقرار شد (مسیر: "
                    f"{_ws.ws_via} | استراتژی: {_strategy['name']}) — "
                    f"gateway accepted: {_cap.gateway_accepted}؛ حالا "
                    f"استریم‌ها در پنجره این سگمنت play می‌شوند. ***")
                return True
            log(f"  سگمنت {seg_index} با استراتژی {_strategy['name']} "
                f"نشد ({_outcome}) — استراتژی بعدی.")
        log(f"  *** سگمنت {seg_index} برقرار نشد ({_last_outcome}) — "
            f"پنجره آن به اتصال control واگذار می‌شود. ***")
        return False

    def _expand_control_window(seg_index, skip_names=None,
                               start_s=None, resume_starts=None):
        """وقتی اتصال یک سگمنت باز نشد (یا همه playهایش رد
        شد)، پنجره اتصال control تا انتهای آن سگمنت گسترش می‌یابد تا
        همان استریم‌ها روی اتصال control (با سرعت 1x) پوشش داده
        شوند — به‌جای اینکه آن بخش کلاس اصلاً دانلود نشود. درایور
        control در maybe_play_media بعدی استریم‌های تازه‌هم‌پوشان را
        می‌سازد و play می‌کند (استریم‌های ردشده علامت نمی‌خورند).
        علاوه بر گسترش پنجره، برای هر استریم AV آن سگمنت یک
        jump-play از شروع پنجره روی اتصال control درخواست می‌شود تا
        آن بازه مستقیم پوشش داده شود — نه اینکه play اول (از ابتدای
        استریم) ترتیبی و با سرعت 1x تا آن بازه برسد؛ همان چیزی که
        در اجرای واقعی قبلی باعث شد بعد از تمام‌شدن سگمنت 1، پیشرفت
        تجمیعی ~29 دقیقه روی 29.9 قفل کند (control داشت بازه‌ای را
        که سگمنت 1 پوشش داده بود دوباره پوشش می‌داد). skip_names:
        استریم‌هایی که سرور شروعشان را رد کرده — jump-play برای
        آن‌ها بی‌فایده است و درخواست نمی‌شود."""
        plan = seg_cfg["plan"][seg_index] if seg_index < len(
            seg_cfg["plan"]) else None
        if plan is None:
            return False
        _cur_end = playback_driver.segment_end_s
        if _cur_end is None or plan["end_s"] > _cur_end:
            playback_driver.segment_end_s = float(plan["end_s"])
            segment_states[0]["end_s"] = float(plan["end_s"])
            seg_cfg["fallback"] = (
                f"segment {seg_index} failed; control window expanded "
                f"to {plan['end_s']:g}s")
            segment_report["fallback"] = seg_cfg["fallback"]
            log(f"  پنجره اتصال control تا {plan['end_s']:g} ثانیه "
                f"گسترش یافت (سگمنت {seg_index}) — بازهٔ گمشده روی "
                f"اتصال control پوشش داده می‌شود.")
        _skip = set(skip_names or [])
        _resume = resume_starts or {}
        _jumped = 0
        for _pl in (plan.get("plays") or []):
            _nm = _pl.get("streamName")
            if not _nm or _nm in _skip:
                continue
            if not _is_av_stream(_pl):
                continue
            _jump_start = float(_pl.get("start_s", plan["start_s"]))
            if start_s is not None:
                _jump_start = max(_jump_start, float(start_s))
            if _nm in _resume:
                _jump_start = max(_jump_start, float(_resume[_nm]))
            # از انتهای پنجره جلوتر jump نمی‌شود.
            _jump_start = min(_jump_start, float(plan["end_s"]))
            playback_driver.request_jump_play(_nm, _jump_start)
            _jumped += 1
        return bool(_jumped)

    def _aggregate_intervals():
        _ivs = []
        for _st in segment_states:
            try:
                _ivs.extend(_segment_state_coverage(_st)[2])
            except Exception:
                pass
        return _ivs

    def _audio_ranges_now():
        """بازه‌های استریم صدای cameraVoip از ایندکس + محدودهٔ
        شناخته‌شدهٔ هر استریم (control و سگمنت‌ها)."""
        _ranges = dict(playback_driver.stream_ranges or {})
        for _st in segment_states[1:]:
            _drv = _st.get("driver")
            if _drv is not None:
                for _k, _v in (getattr(_drv, "stream_ranges",
                                       None) or {}).items():
                    _ranges.setdefault(_k, _v)
        return audio_ranges_with_unknown(
            playback_driver.index_streams, _ranges,
            playback_driver.index_duration)

    def _real_missing_ranges(ranges):
        """فقط حفره‌های واقعی دانلود: بازه‌ای که هیچ استریم
        صدایی پوشش نمی‌دهد سکوت خود ضبط است و برایش نه
        واگذاری لازم است نه لینک تازه. طبقه‌بندی نامعلوم =
        رفتار قبلی (همه حفره حساب می‌شوند)."""
        _cls = classify_missing_ranges(ranges or [],
                                       _audio_ranges_now())
        if _cls["classification_known"]:
            return _cls["download_holes"]
        return [list(_r) for _r in (ranges or [])]

    def _known_media_end_for(state):
        """انتهای مدیای واقعی شناخته‌شده برای تصمیم واگذاری:
        بیشینهٔ موقعیت سگمنت‌های دیگر، و انتهای آخرین استریم فقط
        وقتی مدت همهٔ استریم‌های AV معلوم باشد. مدت ایندکس به‌تنهایی
        کافی نیست (دم خالی را مدیا حساب می‌کند)."""
        _known = None
        for _other in segment_states:
            if _other.get("index") == state.get("index"):
                continue
            try:
                _pos = _segment_state_coverage(_other)[0]
            except Exception:
                continue
            if _known is None or _pos > _known:
                _known = _pos
        _proven = proven_media_end(
            playback_driver.index_streams,
            playback_driver.stream_ranges,
            playback_driver.index_duration,
            observed_end=_known)
        if _proven is not None:
            _known = max(_known or 0.0, float(_proven))
        return _known

    def _start_handover(state, reason):
        """بازهٔ گمشدهٔ میانی را یک بار به control واگذار کن.

        سگمنت تا وقتی پوشش control بازه را پر کند یا مهلت/بی‌پیشرفتی
        تمام شود «تمام» حساب نمی‌شود؛ پس ضبط زودتر از بازیابی تمام
        نمی‌شود. دم خالی هرگز اینجا نمی‌آید."""
        if state.get("handover_attempts"):
            return False
        _known = _known_media_end_for(state)
        if _known is None:
            return False
        _win_start = float(state.get("start_s") or 0.0)
        _win_end = min(float(state.get("end_s") or _win_start),
                       float(_known))
        _ranges = _real_missing_ranges(missing_ranges(
            _aggregate_intervals(), _win_start, _win_end))
        _missing = sum(_b - _a for _a, _b in _ranges)
        if not should_handover_partial(
                state.get("start_s"), state.get("end_s"), _known,
                _missing,
                already_attempted=bool(
                    state.get("handover_attempts"))):
            return False
        _now = time.time()
        _deadline = _now + min(
            SEGMENT_HANDOVER_MAX_SECONDS,
            max(120.0, _missing + 120.0))
        state["handover_attempts"] = [{
            "reason": reason,
            "missing_ranges": _ranges,
            "missing_seconds": round(_missing, 3),
            "known_media_end": round(float(_known), 3),
            "started_at": round(_now, 3),
            "deadline_seconds": round(_deadline - _now, 3),
            "outcome": "pending",
        }]
        state["handover_pending"] = True
        state["handover_started_at"] = _now
        state["handover_deadline"] = _deadline
        state["handover_last_progress_at"] = _now
        state["handover_missing_baseline"] = _missing
        state["handover_known_media_end"] = float(_known)
        state["handover_original_kind"] = reason
        state["missing_ranges"] = _ranges
        state["done"] = False
        state["dead"] = False
        state["needs_reconnect"] = False
        _stop_segment_reader(state)
        try:
            _ws_h = state.get("ws")
            if _ws_h is not None:
                _ws_h.close()
        except Exception:
            pass
        state["ws"] = None
        _resume = _segment_resume_starts(state)
        _ok = _expand_control_window(
            state["index"],
            start_s=(_ranges[0][0] if _ranges else _win_start),
            resume_starts=_resume)
        log(f"  سگمنت {state['index']}: بازهٔ گمشدهٔ میانی "
            f"({_missing:.1f} ثانیه، دقیقهٔ "
            f"{_ranges[0][0] / 60:.1f} تا {_ranges[-1][1] / 60:.1f}) "
            f"به اتصال control واگذار شد تا قبل از پایان ضبط "
            f"بازیابی شود (حداکثر "
            f"{(_deadline - _now) / 60:.1f} دقیقه).")
        if not _ok:
            state["handover_pending"] = False
            state["handover_attempts"][0]["outcome"] = "failed"
            return False
        return True

    def _monitor_handovers(now=None):
        _now = time.time() if now is None else float(now)
        for _st in segment_states[1:]:
            if not _st.get("handover_pending"):
                continue
            _known = _st.get("handover_known_media_end")
            _win_start = float(_st.get("start_s") or 0.0)
            _win_end = float(_st.get("end_s") or _win_start)
            if _known is not None:
                _win_end = min(_win_end, float(_known))
            _ranges = _real_missing_ranges(missing_ranges(
                _aggregate_intervals(), _win_start, _win_end))
            _missing = sum(_b - _a for _a, _b in _ranges)
            _baseline = _st.get("handover_missing_baseline")
            if _baseline is None or _missing < _baseline - 1.0:
                _st["handover_missing_baseline"] = _missing
                _st["handover_last_progress_at"] = _now
            _outcome = handover_outcome(
                _now, _st.get("handover_started_at"),
                _st.get("handover_deadline"),
                _st.get("handover_last_progress_at"), _missing)
            if _outcome == "pending":
                continue
            _st["handover_pending"] = False
            _st["missing_ranges"] = _ranges
            if _st.get("handover_attempts"):
                _st["handover_attempts"][0]["outcome"] = _outcome
                _st["handover_attempts"][0][
                    "final_missing_ranges"] = _ranges
                _st["handover_attempts"][0][
                    "final_missing_seconds"] = round(_missing, 3)
            if _outcome != "recovered" and \
                    _missing > SEGMENT_HANDOVER_TOLERANCE_SECONDS and \
                    not stop["flag"]:
                # واگذاری هم نشد؛ قبل از تسلیم، لینک تازه
                # خواسته می‌شود (نشست تازه ممکن است حلش کند).
                # سقف تعداد درخواست نیست.
                _st["need_link_pending"] = {
                    "reason": "partial_segment",
                    "missing_ranges": _ranges,
                    "done_kind": _st.get("handover_original_kind")}
                _st["done"] = False
                log(f"  سگمنت {_st['index']}: واگذاری بازه را کامل "
                    f"نکرد؛ لینک تازه از کاربر خواسته می‌شود.")
                continue
            _st["done"] = True
            _st["done_at"] = _now
            if _outcome == "recovered":
                _st["done_kind"] = "handover_recovered"
                _st["done_reason"] = (
                    "بازهٔ گمشدهٔ میانی روی اتصال control بازیابی شد")
                log(f"  سگمنت {_st['index']}: بازهٔ گمشده روی "
                    f"control بازیابی شد — سگمنت کامل است.")
            else:
                _st["done_kind"] = (
                    _st.get("handover_original_kind")
                    or "media_silence_partial")
                _st["done_reason"] = (
                    f"واگذاری به control بازه را کامل نکرد؛ "
                    f"{_missing:.1f} ثانیه هنوز گمشده است")
                log(f"  سگمنت {_st['index']}: واگذاری به control "
                    f"بازه را کامل نکرد؛ {_missing:.1f} ثانیه "
                    f"گمشده می‌ماند و در گزارش نهایی گفته می‌شود.")

    def _ask_fresh_link(state):
        """پنجرهٔ لینک تازه برای یک سگمنت گیرکرده.

        دانلودشده‌ها سر جایشان می‌مانند؛ با لینک تازه فقط پنجرهٔ
        گمشده دوباره تلاش می‌شود. رد کردن = ساخت فایل با همان
        دانلودشده‌ها و گزارش صادقانهٔ کمبود. تعداد درخواست سقف
        ندارد ."""
        nonlocal url, session, page_jar, body, final_url, sco_value
        _pend = state.get("need_link_pending") or {}
        state["need_link_pending"] = None
        _reason = _pend.get("reason") or "partial_segment"
        _ranges = _pend.get("missing_ranges") or []
        if _reason in ("partial_segment", "session_expired"):
            _ranges = _real_missing_ranges(_ranges)
            if not _ranges:
                log(f"  سگمنت {state['index']}: بازهٔ به‌ظاهر "
                    f"گمشده سکوت واقعی ضبط است (استریم صدا "
                    f"ندارد) — لینک تازه خواسته نمی‌شود.")
                link_state["events"].append(
                    {"segment": state["index"],
                     "reason": _reason,
                     "outcome": "skipped_genuine_silence",
                     "asks": link_state["asks"],
                     "missing_ranges": []})
                report["need_link_events"] = link_state["events"]
                state["done"] = True
                state["done_at"] = time.time()
                state["needs_reconnect"] = False
                if not state.get("done_kind"):
                    state["done_kind"] = (_pend.get("done_kind")
                                          or "media_silence_partial")
                return False
        if _reason == "session_expired":
            _msg = ("اتصال دوباره برقرار نشد و گرفتن تیکت تازه از "
                    "لینک فعلی هم نشد؛ به‌احتمال زیاد لینک/نشست "
                    "منقضی شده است. لینک تازهٔ همین کلاس را از LMS "
                    "بگیر و بده تا دانلود از همان‌جا ادامه پیدا کند، "
                    "یا «همین‌قدر کافی است» را بزن تا فایل با "
                    "دانلودشده‌ها ساخته شود.")
        else:
            _where = ""
            if _ranges:
                _where = (" (دقیقهٔ %.1f تا %.1f کلاس)"
                          % (_ranges[0][0] / 60.0,
                             _ranges[-1][1] / 60.0))
            _msg = ("تکه‌ای از کلاس" + _where + " با اتصال دوباره و "
                    "واگذاری هم گرفته نشد. ممکن است لینک/نشست "
                    "منقضی شده باشد یا نشست تازه مشکل را حل کند. "
                    "لینک تازهٔ همین کلاس را از LMS بگیر و بده تا "
                    "فقط همان تکه دوباره گرفته شود، یا «همین‌قدر "
                    "کافی است» را بزن تا فایل با دانلودشده‌ها "
                    "ساخته شود.")
        log(f"  سگمنت {state['index']}: از کاربر لینک تازه خواسته "
            f"می‌شود (علت: {_reason}).")
        # سقف تعداد نیست، ولی برای همان وضعیت دقیقاً یکسان
        # بدون هیچ پیشرفت دانلود از درخواست قبلی، دوباره پرسیده
        # نمی‌شود (حلقهٔ تنگ ساخته نشود)؛ با دانلودشده‌ها ادامه
        # می‌دهیم و کمبود در گزارش نهایی گفته می‌شود.
        _sig = need_link_signature(state["index"], _reason, _ranges)
        _progress_bytes = current_run_stats()[0]
        if not need_link_should_ask(link_state, _sig,
                                    _progress_bytes):
            log(f"  سگمنت {state['index']}: همین وضعیت قبلاً "
                f"پرسیده شده و از آن موقع پیشرفتی نبوده — دوباره "
                f"لینک خواسته نمی‌شود.")
            link_state["events"].append(
                {"segment": state["index"], "reason": _reason,
                 "outcome": "skipped_no_progress",
                 "asks": link_state["asks"],
                 "missing_ranges": _ranges})
            report["need_link_events"] = link_state["events"]
            state["done"] = True
            state["done_at"] = time.time()
            state["needs_reconnect"] = False
            if not state.get("done_kind"):
                state["done_kind"] = _pend.get("done_kind") or _reason
            return False
        need_link_record_ask(link_state, _sig, _progress_bytes)
        _status, _new_url = request_fresh_link(
            _reason, _msg,
            current_recording_id=info.get("recording_id") or "",
            asks_state=link_state,
            read_line_fn=lambda: read_stdin_line(
                stop_fn=lambda: stop["flag"]),
            missing_ranges=_ranges,
            stop_fn=lambda: stop["flag"])
        link_state["events"].append(
            {"segment": state["index"], "reason": _reason,
             "outcome": _status, "asks": link_state["asks"],
             "missing_ranges": _ranges})
        report["need_link_events"] = link_state["events"]
        if link_state.get("last_ask") is not None:
            link_state["last_ask"]["outcome"] = _status
        if _status == "accepted" and _new_url:
            url = _new_url.strip()
            _parts = urllib.parse.urlsplit(url)
            session = dict(urllib.parse.parse_qsl(
                _parts.query)).get("session", "")
            try:
                (_st2, _ct2, final_url, body, _ck2, _ch2,
                 page_jar, _op2) = fetch_page_with_chain(url)
                sco_value = _param_value(body, "sco-id") or sco_value
            except Exception as _e:
                log(f"  خواندن صفحه با لینک تازه نشد: "
                    f"{redact_text(str(_e))} — کشف تیکت از خود لینک "
                    f"تلاش می‌شود.")
                body = ""
                final_url = url
            # فقط پنجرهٔ گمشده دوباره تلاش می‌شود؛ پوشش قبلی و
            # سگمنت‌های تمام‌شده دست نمی‌خورند.
            state.update({
                "done": False, "dead": False, "closed": False,
                "needs_reconnect": True, "reconnects": 0,
                "media_silence_reconnects": 0, "open_attempts": 0,
                "handover_attempts": [], "handover_pending": False,
                "next_retry_at": 0.0,
                "resume_starts": _segment_resume_starts(state)})
            log(f"  سگمنت {state['index']}: لینک تازه قبول شد — "
                f"فقط بازهٔ گمشده با نشست تازه دوباره گرفته می‌شود.")
            # سگمنت‌های بعدیِ خالی/مرده هم با نشست تازه دوباره
            # تلاش می‌شوند؛ خالی‌بودنشان کنار سگمنت مرده سکوت
            # واقعی حساب نمی‌شود.
            _from = (_ranges[0][0] if _ranges
                     else float(state.get("start_s") or 0.0))
            for _other in segment_states[1:]:
                if _other is state:
                    continue
                if float(_other.get("end_s") or 0.0) <= _from:
                    continue
                if _other.get("dead") or _other.get(
                        "done_kind") in ("empty_media_silence",
                                         "empty_window"):
                    _other.update({
                        "done": False, "dead": False,
                        "closed": False, "needs_reconnect": True,
                        "reconnects": 0,
                        "media_silence_reconnects": 0,
                        "open_attempts": 0, "done_kind": None,
                        "done_reason": None, "next_retry_at": 0.0,
                        "resume_starts":
                            _segment_resume_starts(_other)})
                    log(f"  سگمنت {_other['index']}: با لینک تازه "
                        f"دوباره تلاش می‌شود (قبلاً خالی/مرده بود).")
            return True
        log(f"  سگمنت {state['index']}: لینک تازه داده نشد "
            f"({_status}) — با دانلودشده‌ها ادامه می‌دهم و کمبود "
            f"در گزارش نهایی گفته می‌شود.")
        state["done"] = True
        state["done_at"] = time.time()
        state["needs_reconnect"] = False
        if not state.get("done_kind"):
            state["done_kind"] = _pend.get("done_kind") or _reason
        return False

    def _drive_segments():
        """قدم‌های سگمنت در هر تکرار حلقه ضبط (نخ اصلی =
        فرستنده؛ خطا هرگز حلقه را نمی‌کشد):
        - برنامه‌ریزی سگمنت‌ها وقتی ایندکس پایدار شد؛
        - باز کردن اتصال‌های سگمنت (حداکثر 3 تلاش باز کردن برای هر
          سگمنت، با backoff؛ اگر نشد، پنجره به control واگذار
          می‌شود)؛
        - sync ایندکس + play پنجره‌ای + keep-alive هر اتصال باز؛
        - تشخیص رد شدن شروع دلخواه (pacingTick)؛
        - بستن سگمنت‌های تمام‌شده بعد از مهلت فریم‌های دیررس؛
        - اتصال دوباره سگمنت‌های بسته‌شده (حداکثر 3 بار)."""
        if not seg_cfg["mode"]:
            return
        try:
            _now = time.time()
            # لنگر دیواری سگمنت 0 (control): وقتی درایور
            # control اولین play را فرستاد، زمان شروع play ثبت
            # می‌شود تا سقف اعتبار موقعیت (در _segment_state_coverage)
            # برای control هم کار کند.
            if (segment_states[0].get("play_started_at") is None
                    and playback_driver.media_played):
                segment_states[0]["play_started_at"] = (
                    playback_driver.started_at or capture_t0 or _now)
            if not seg_cfg["planned"]:
                if not playback_driver.index_received:
                    return
                if seg_cfg["index_first_seen_at"] is None:
                    seg_cfg["index_first_seen_at"] = _now
                    seg_cfg["index_last_change_at"] = _now
                    seg_cfg["index_stream_count"] = len(
                        playback_driver.index_streams)
                _n = len(playback_driver.index_streams)
                if _n != seg_cfg["index_stream_count"]:
                    seg_cfg["index_stream_count"] = _n
                    seg_cfg["index_last_change_at"] = _now
                _stable = (_now - seg_cfg["index_last_change_at"]
                           >= INDEX_STABILISE_SECONDS)
                _av = [s for s in playback_driver.index_streams
                       if _is_av_stream(s)]
                _dur_known = all(
                    s["streamName"] in playback_driver.stream_durations
                    for s in _av)
                _timed_out = (
                    _now - seg_cfg["index_first_seen_at"]
                    >= INDEX_STABILISE_TIMEOUT_SECONDS)
                if not (_stable and (_dur_known or _timed_out)):
                    return
                _dur = playback_driver.index_duration
                if _dur is None:
                    seg_cfg["mode"] = False
                    segment_report["fallback"] = (
                        "no index duration; single-connection mode")
                    log("  حالت سگمنت خاموش شد — مدت ایندکس معلوم نشد؛ "
                        "تک‌اتصالی ادامه می‌دهم.")
                    return
                _plan = plan_segments(
                    playback_driver.index_streams, _dur,
                    seg_cfg["n"],
                    stream_ranges=playback_driver.stream_ranges)
                if not _plan or not any(
                        p["plays"] for p in _plan):
                    seg_cfg["mode"] = False
                    segment_report["fallback"] = (
                        "no playable segments; single-connection mode")
                    log("  حالت سگمنت خاموش شد — هیچ سگمنتی استریم "
                        "قابل play ندارد؛ تک‌اتصالی ادامه می‌دهم.")
                    return
                seg_cfg["plan"] = _plan
                seg_cfg["planned"] = True
                segment_report["planned"] = True
                segment_report["plan"] = [
                    {"index": p["index"], "start_s": p["start_s"],
                     "end_s": p["end_s"],
                     "plays": [{"streamName": _pl["streamName"],
                                "streamType": _pl["streamType"],
                                "start_s": _pl["start_s"]}
                               for _pl in p["plays"]]}
                    for p in _plan]
                # پنجره اتصال control = سگمنت 0.
                playback_driver.segment_start_s = float(
                    _plan[0]["start_s"])
                playback_driver.segment_end_s = float(_plan[0]["end_s"])
                segment_states[0]["start_s"] = float(_plan[0]["start_s"])
                segment_states[0]["end_s"] = float(_plan[0]["end_s"])
                segment_states[0]["attempted"] = True
                # stateهای سگمنت 1 به بعد (cap/driver در
                # _open_segment_conn ساخته می‌شوند).
                # سگمنتی که در plan هیچ استریمی ندارد (پنجره
                # خالی) از همان اول «تمام» است؛ وگرنه ضبط تا سقف
                # مدت منتظر می‌ماند.
                for _i in range(1, len(_plan)):
                    _init_done, _init_reason = segment_initial_done(
                        _plan[_i].get("plays") or [])
                    if _init_done:
                        log(f"  سگمنت {_i}: {_init_reason} — از اول "
                            f"تمام حساب می‌شود.")
                    segment_states.append({
                        "index": _i, "label": f"seg{_i}",
                        "start_s": float(_plan[_i]["start_s"]),
                        "end_s": float(_plan[_i]["end_s"]),
                        "ws": None, "cap": None, "driver": None,
                        "keepalive": None, "attempted": False,
                        "gateway_accepted": False,
                        "done": _init_done, "done_at": None,
                        "done_reason": _init_reason,
                        "done_kind": ("empty_window"
                                      if _init_done else None),
                        "closed": False, "needs_reconnect": False,
                        "reconnects": 0, "dead": False,
                        # تشخیص مرگ خاموش: last_frame_at با
                        # هر فریم رسیده تازه می‌شود؛ connected_at
                        # زمان باز شدن اتصال است؛ stalls تعداد
                        # مرگ‌های خاموش، stalled_at زمان آخرین مرگ،
                        # last_stall_silent_s مدت سکوت آن؛
                        # resume_starts از سرگیری از پوشش است.
                        "stalls": 0, "stalled_at": None,
                        "last_stall_silent_s": None,
                        # اتصال دوباره‌های سکوت مدیا.
                        "media_silence_reconnects": 0,
                        "last_frame_at": None, "connected_at": None,
                        "resume_starts": None,
                        "handover_attempts": [],
                        "handover_pending": False,
                        "handover_started_at": None,
                        "handover_deadline": None,
                        "handover_last_progress_at": None,
                        "handover_missing_baseline": None,
                        "handover_known_media_end": None,
                        "handover_original_kind": None,
                        "missing_ranges": [],
                        "attempts": [], "open_attempts": 0,
                        "next_retry_at": 0.0, "play_started_at": None,
                        "start_rejected": [], "epochs": [],
                        "epoch_no": 1, "epoch_caps": [],
                        "frames_file": None,
                    })
                log(f"  *** برنامه سگمنت‌ها آماده شد ({len(_plan)} "
                    f"بخش، مدت کلاس {_dur:g} ثانیه): "
                    + "; ".join(
                        f"#{p['index']} [{p['start_s']:g}–"
                        f"{p['end_s']:g}] "
                        f"({len(p['plays'])} استریم)"
                        for p in _plan) + " ***")
                return
            _monitor_handovers(_now)
            # درخواست لینک تازه (اگر سگمنتی گیر کرده باشد)
            # همین‌جا انجام می‌شود؛ تا جواب کاربر، بقیهٔ سگمنت‌ها
            # در threadهای خودشان ادامه می‌دهند.
            for _st in segment_states[1:]:
                if _st.get("need_link_pending") and not stop["flag"]:
                    _ask_fresh_link(_st)
            # اتصال‌های سگمنت را باز کن. سگمنتی که باز نشد،
            # مردهٔ دائمی نیست: بعد از 3 تلاش ناموفق، هر 60 ثانیه
            # با ticket تازه دوباره تلاش می‌شود تا وقتی ضبط تمام شود؛
            # فقط بعد از 6 تلاش ناموفق پنجره‌اش به اتصال control
            # واگذار می‌شود (با jump-play از شروع همان پنجره).
            for _st in segment_states[1:]:
                if stop["flag"]:
                    break
                if _st.get("dead") or _st.get("done") \
                        or _st.get("handover_pending"):
                    continue
                if _st.get("ws") is not None:
                    continue
                _attempts = _st.get("open_attempts", 0)
                if _attempts >= SEGMENT_GIVE_UP_ATTEMPTS:
                    if not _st.get("dead"):
                        log(f"  سگمنت {_st['index']}: "
                            f"{SEGMENT_GIVE_UP_ATTEMPTS} تلاش باز کردن "
                            f"ناموفق بود — پنجره آن به اتصال control "
                            f"واگذار می‌شود.")
                        if not _start_handover(
                                _st, "open_attempts_exhausted"):
                            _st["dead"] = True
                            _expand_control_window(_st["index"])
                    continue
                if _attempts >= 3 and not _st.get("retry_logged"):
                    _st["retry_logged"] = True
                    log(f"  سگمنت {_st['index']}: 3 تلاش باز کردن "
                        f"ناموفق بود — هر "
                        f"{SEGMENT_RETRY_INTERVAL_SECONDS:g} ثانیه "
                        f"دوباره تلاش می‌کنم تا وقتی ضبط تمام شود.")
                if _now < _st.get("next_retry_at", 0.0):
                    continue
                _ok = _open_segment_conn(_st["index"])
                # اتصال‌ها پشت‌سرهم و مسدودکننده باز می‌شوند و
                # حلقهٔ اصلی (گزارش پیشرفت) در این مدت نمی‌چرخد؛
                # بعد از هر اتصال گزارش پیشرفت بفرست تا نوار
                # دانلود قدم‌به‌قدم حرکت کند، نه با پرش ناگهانی.
                try:
                    _emit_progress_if_due(force=True)
                except Exception:
                    pass
                if not _ok:
                    if _st.get("open_attempts", 0) >= 3:
                        _st["next_retry_at"] = (
                            _now + SEGMENT_RETRY_INTERVAL_SECONDS)
                    else:
                        _st["next_retry_at"] = _now + RETRY_BACKOFF_SECONDS[
                            min(_st.get("open_attempts", 1) - 1,
                                len(RETRY_BACKOFF_SECONDS) - 1)]
            # sync ایندکس + play + keep-alive اتصال‌های باز.
            for _st in segment_states[1:]:
                _ws = _st.get("ws")
                _drv = _st.get("driver")
                _cap = _st.get("cap")
                _keep = _st.get("keepalive")
                if _ws is None or _drv is None or _cap is None:
                    continue
                if not _cap.gateway_accepted:
                    continue
                try:
                    _drv.sync_index_from(playback_driver)
                    _played = _drv.maybe_play_media(_ws)
                    _drv.maybe_pause_cycle(_ws)
                    if _played and _st.get("play_started_at") is None:
                        _st["play_started_at"] = time.time()
                except (OSError, WSConnectionError, WSClosed):
                    _st["closed"] = True
                    _st["needs_reconnect"] = True
                except Exception as _e:
                    log(f"  سگمنت {_st['index']}: خطا در drive: "
                        f"{redact_text(str(_e))} — ادامه می‌دهم")
                try:
                    if _keep is not None:
                        _sent = _keep.maybe_send(
                            _ws, time.time(), _cap.handshake_accepted)
                        if _sent is not None:
                            _cap.getstats_sent = _keep.sent
                except Exception:
                    pass
                # تشخیص رد شدن شروع دلخواه.
                try:
                    _new_rej = _drv.check_start_rejection()
                except Exception:
                    _new_rej = []
                if _new_rej:
                    _st["start_rejected"] = sorted(
                        set(_st.get("start_rejected", []))
                        | set(_new_rej))
                    # فریم‌های استریم ردشده در cap با start اشتباه
                    # می‌مانند — epoch را ببند تا مرج آن‌ها را با
                    # نگاشت درست (بدون آن استریم) انجام دهد.
                    _snapshot_epoch(_st)
                    _cap2 = Capture(
                        stem + f".seg{_st['index']}"
                               f".r{_st.get('epoch_no', 1) + 1}")
                    _cap2.frame_log = frame_log
                    _cap2.conn_label = f"seg{_st['index']}"
                    _cap2.playback_driver = _drv
                    _st["cap"] = _cap2
                    _st["epoch_no"] = _st.get("epoch_no", 1) + 1
                    _st["frames_file"] = _cap2.frames_path
                    # اگر همه playهای این سگمنت رد شدند، اتصالش
                    # بی‌فایده است: ببند و پنجره را به control بده.
                    _played_names = {m["streamName"]
                                     for m in _drv.media_played}
                    _av_names = {
                        m["streamName"] for m in _drv.media_played
                        if m.get("av")}
                    if _av_names and _av_names <= set(
                            _drv.start_rejected_streams):
                        log(f"  سگمنت {_st['index']}: سرور شروع همه "
                            f"استریم‌های AV را رد کرد — اتصال سگمنت "
                            f"بسته می‌شود و اتصال control پوشش "
                            f"می‌دهد.")
                        _st["stop_reader"] = True
                        try:
                            _ws.close()
                        except Exception:
                            pass
                        _st["ws"] = None
                        _st["dead"] = True
                        # استریم‌های ردشده jump-play نمی‌شوند
                        # (سرور همان شروع را روی control هم رد می‌کند).
                        _expand_control_window(
                            _st["index"],
                            skip_names=_st.get("start_rejected"))
            # سگمنت‌های تمام‌شده: بعد از مهلت فریم‌های دیررس، اتصال
            # را ببند (اتصال control بسته نمی‌شود — حلقه اصلی به آن
            # وابسته است؛ فقط done علامت می‌خورد).
            # «تمام» شدن دو شرط دارد: (الف) موقعیت (بریده‌شده
            # به سقف دیواری) به انتهای پنجره رسیده باشد؛ (ب) پوشش
            # یکتای داخل پنجره دست‌کم به اندازه طول پنجره منهای
            # تلورانس باشد، یا 120 ثانیه هیچ فریم باینری‌ای روی این
            # سگمنت نرسیده باشد (شیر اطمینان برای پنجره‌ای که واقعاً
            # گاف مدیا دارد — وگرنه سگمنت هرگز تمام نمی‌شود). فقط
            # رسیدن یک timestamp پرت به انتها کافی نیست — وگرنه
            # سگمنت زودهنگام بسته می‌شود و پنجره‌اش دیگر پوشش داده
            # نمی‌شود (باگ اجرای واقعی قبلی).
            # دو مسیر دیگر هم «تمام» می‌کند (segment_done_ready):
            # (ج) موقعیت به انتهای آخرین استریم سگمنت رسید — وقتی دم
            # کلاس سکوت است و پنجره تا انتهای کلاس می‌رود ولی آخرین
            # استریم زودتر تمام شده است (اثبات زنده پنجره تا
            # 4415.1 ولی آخرین صدا تا 3613.3)؛ (د) همه استریم‌های
            # playشده Play.Stop گرفته‌اند و 120 ثانیه سکوت باینری
            # بوده است (با دست‌کم کمی مدیای رسیده).
            for _st in segment_states:
                if _st.get("done") or _st.get("end_s") is None \
                        or _st.get("handover_pending"):
                    continue
                _pos, _cov, _ivs = _segment_state_coverage(_st)
                _win_len = (float(_st["end_s"])
                            - float(_st["start_s"]))
                _last_bin = None
                for _c in ([_st.get("cap")]
                           + list(_st.get("epoch_caps") or [])):
                    if _c is not None \
                            and _c.last_binary_at is not None:
                        if (_last_bin is None
                                or _c.last_binary_at > _last_bin):
                            _last_bin = _c.last_binary_at
                _idle = (_last_bin is None
                         or (time.time() - _last_bin
                             >= FULL_IDLE_SECONDS))
                _drv_st = _st.get("driver")
                _all_stopped = (bool(_drv_st)
                                and _drv_st.all_played_stopped())
                _plan_plays = []
                _plan_all = seg_cfg.get("plan") or []
                if _st["index"] < len(_plan_all):
                    _plan_plays = (_plan_all[_st["index"]].get("plays")
                                   or [])
                _last_end = segment_last_stream_end(
                    _plan_plays,
                    live_ranges=playback_driver.stream_ranges,
                    own_ranges=(_drv_st.stream_ranges
                                if _drv_st is not None else None))
                _done_ready, _done_kind = segment_done_ready(
                    pos=_pos, start_s=float(_st["start_s"]),
                    end_s=float(_st["end_s"]), covered=_cov,
                    idle=_idle, all_stopped=_all_stopped,
                    last_stream_end=_last_end)
                if not _done_ready:
                    if _st.get("done_at") is not None:
                        _st["done_at"] = None
                        _st["done_kind"] = None
                    continue
                # سگمنت دم زود بسته نمی‌شود: رویدادهای صفحهٔ دم
                # روی استریم دادهٔ همین پنجره با pacing می‌رسند و
                # probe نام‌های محتمل هم باید جواب بگیرد.
                if (_done_kind == "last_stream_end"
                        and _drv_st is not None
                        and getattr(_drv_st, "tail_probe_streams",
                                    None)):
                    _data_stopped = bool(
                        _drv_st.data_played_names
                        and len(_drv_st.data_stopped_ns)
                        >= len(_drv_st.data_played_names))
                    if not tail_wait_ready(
                            time.time(),
                            data_played_at=_drv_st.data_played_at,
                            window_len=_win_len,
                            data_all_stopped=_data_stopped,
                            probe_played_at=(
                                _drv_st.tail_probe_played_at)):
                        continue
                _st["done_kind"] = _done_kind
                if _st.get("done_at") is None:
                    _st["done_at"] = time.time()
                    if _done_kind == "last_stream_end":
                        _why = (f"مدیا به انتهای آخرین استریم رسید "
                                f"(موقعیت {_pos:.1f}؛ آخرین استریم تا "
                                f"{_last_end:.1f})")
                    elif _done_kind == "stopped_silence":
                        _why = (f"همه استریم‌ها Play.Stop گرفتند و "
                                f"{FULL_IDLE_SECONDS:g} ثانیه سکوت "
                                f"باینری (پوشش {_cov:.1f} ثانیه)")
                    else:
                        _why = (f"مدیا به انتهای سگمنت رسید "
                                f"({_st['end_s']:g} ثانیه؛ پوشش "
                                f"{_cov:.1f} ثانیه از {_win_len:.1f})")
                    log(f"  سگمنت {_st['index']}: {_why} — "
                        f"{SEGMENT_END_GRACE_SECONDS:g} ثانیه مهلت "
                        f"برای فریم‌های دیررس.")
                elif (time.time() - _st["done_at"]
                        >= SEGMENT_END_GRACE_SECONDS):
                    _st["done"] = True
                    if _done_kind == "last_stream_end":
                        _st["done_reason"] = (
                            f"رسیدن مدیا به انتهای آخرین استریم "
                            f"(موقعیت {_pos:.1f}؛ آخرین استریم تا "
                            f"{_last_end:.1f}؛ پنجره تا "
                            f"{_st['end_s']:g})")
                    elif _done_kind == "stopped_silence":
                        _st["done_reason"] = (
                            f"همه استریم‌ها Play.Stop گرفتند و "
                            f"{FULL_IDLE_SECONDS:g} ثانیه سکوت باینری "
                            f"(موقعیت {_pos:.1f}، پوشش {_cov:.1f})")
                    else:
                        _st["done_reason"] = (
                            f"رسیدن مدیا به انتهای سگمنت (موقعیت "
                            f"{_pos:.1f}، پوشش {_cov:.1f} از پنجره "
                            f"{_win_len:.1f} ثانیه)")
                    if _st["index"] != 0 and _st.get("ws") is not None:
                        _st["stop_reader"] = True
                        try:
                            _st["ws"].close()
                        except Exception:
                            pass
                        _st["ws"] = None
                        log(f"  سگمنت {_st['index']}: تمام شد و "
                            f"اتصالش بسته شد (پوشش {_cov:.1f} ثانیه "
                            f"از {_win_len:.1f}؛ سگمنت‌های دیگر ادامه "
                            f"می‌دهند).")
                    else:
                        log(f"  سگمنت 0 (control): مدیا به انتهای "
                            f"سگمنت رسید — اتصال باز می‌ماند تا "
                            f"سگمنت‌های دیگر تمام شوند.")
            # --- تشخیص مرگ خاموش سگمنت‌ها ---
            # در اجرای قبلی سگمنت 6 بعد از 80 ثانیه بسته شد ولی چون ws
            # خالی نشده بود، reconnect نشد؛ و اگر اصلاً close
            # نیاید، needs_reconnect هم ست نمی‌شود و هیچ راه «تمام»
            # شدنی هم کار نمی‌کند — پس ضبط تا سقف مدت بی‌کار
            # می‌ماند. اتصالی که هیچ فریمی (نه متنی، نه باینری)
            # برای SEGMENT_STALL_TIMEOUT_SECONDS نفرستاده، بسته و
            # دوباره برقرار می‌شود؛ حلقهٔ اتصال دوبارهٔ زیر همان
            # تکرار، سقف 3 بار و واگذاری به control را انجام
            # می‌دهد. فقط سگمنت‌های 1 به بعد: control در حلقهٔ
            # اصلی خوانده می‌شود و مرگ خاموش آن خارج از این نسخه
            # است (در گزارش نهایی ذکر می‌شود).
            _now_stall = time.time()
            for _st in segment_states[1:]:
                if _st.get("done") or _st.get("dead") \
                        or _st.get("handover_pending"):
                    continue
                if _st.get("ws") is None or _st.get("needs_reconnect"):
                    continue
                _stalled, _silent = segment_is_stalled(_st, _now_stall)
                if not _stalled:
                    continue
                _pos2, _cov2, _ivs2 = _segment_state_coverage(_st)
                _st["stalls"] = _st.get("stalls", 0) + 1
                _st["stalled_at"] = _now_stall
                _st["last_stall_silent_s"] = _silent
                log(f"  سگمنت {_st['index']}: مرگ خاموش — "
                    f"{_silent:.1f} ثانیه هیچ فریمی نرسید (پوشش تا "
                    f"{_pos2:.1f}) — اتصال بسته و دوباره برقرار "
                    "می‌شود.")
                _stop_segment_reader(_st)
                try:
                    _ws2 = _st.get("ws")
                    if _ws2 is not None:
                        _ws2.close()
                except Exception:
                    pass
                _st["ws"] = None
                _st["closed"] = True
                _st["needs_reconnect"] = True
            # --- سکوت مدیا (باینری) سگمنت‌ها ---
            # سگمنت دم خالی (پنجره‌اش بیرون از مدیای واقعی است) صفر
            # باینری می‌گیرد ولی متن/heartbeat می‌آید؛ هیچ شرط
            # «تمام» شدنی و نه آشکارساز سکوت کامل فعال نمی‌شود و
            # ضبط آویزان می‌ماند (اجرای piwwwm3lmxbq حسین). اینجا
            # سکوت باینری به‌تنهایی سنجیده می‌شود: پنجره خالی تمام
            # می‌شود؛ مدیای آمده و بعد ساکت، اول اتصال دوباره
            # می‌گیرد و بعد با پوشش جزئی تمام می‌شود. انتهای مدیای
            # شناخته‌شده = بیشینه مدت مؤثر و موقعیت سگمنت‌های دیگر.
            _now_ms = time.time()
            _positions = {}
            for _st in segment_states:
                try:
                    _positions[_st["index"]] = \
                        _segment_state_coverage(_st)[0]
                except Exception:
                    _positions[_st["index"]] = float(
                        _st.get("start_s") or 0.0)
            _eff_end = effective_media_duration(
                playback_driver.index_duration,
                playback_driver.stream_ranges,
                playback_driver.index_streams)
            for _st in segment_states[1:]:
                if _st.get("done") or _st.get("dead") \
                        or _st.get("handover_pending"):
                    continue
                if _st.get("ws") is None \
                        or _st.get("needs_reconnect"):
                    continue
                _caps_ms = [_c for _c in
                            ([_st.get("cap")]
                             + list(_st.get("epoch_caps") or []))
                            if _c is not None]
                _bin_total = sum(_c.n_binary for _c in _caps_ms)
                _last_bin_ms = None
                for _c in _caps_ms:
                    if _c.last_binary_at is not None and (
                            _last_bin_ms is None
                            or _c.last_binary_at > _last_bin_ms):
                        _last_bin_ms = _c.last_binary_at
                _others_end = _eff_end
                for _oi, _op in _positions.items():
                    if _oi != _st["index"] and (
                            _others_end is None
                            or _op > _others_end):
                        _others_end = _op
                _others_done = all(
                    bool(_o.get("done") or _o.get("dead"))
                    for _o in segment_states
                    if _o["index"] != _st["index"])
                _action, _silent_ms = segment_media_silence_action(
                    _now_ms, binary_frames=_bin_total,
                    last_binary_at=_last_bin_ms,
                    play_started_at=_st.get("play_started_at"),
                    connected_at=_st.get("connected_at"),
                    start_s=_st.get("start_s"),
                    known_media_end=_others_end,
                    others_all_done=_others_done,
                    media_silence_reconnects=_st.get(
                        "media_silence_reconnects", 0))
                if _action is None:
                    continue
                _drv_ms = _st.get("driver")
                if (_action in ("done_empty", "done_partial")
                        and _drv_ms is not None
                        and getattr(_drv_ms, "tail_probe_streams",
                                    None)):
                    _data_stopped_ms = bool(
                        _drv_ms.data_played_names
                        and len(_drv_ms.data_stopped_ns)
                        >= len(_drv_ms.data_played_names))
                    if not tail_wait_ready(
                            _now_ms,
                            data_played_at=_drv_ms.data_played_at,
                            window_len=(float(_st["end_s"])
                                        - float(_st["start_s"])),
                            data_all_stopped=_data_stopped_ms,
                            probe_played_at=(
                                _drv_ms.tail_probe_played_at)):
                        continue
                _pos_ms, _cov_ms, _ivs_ms = \
                    _segment_state_coverage(_st)
                if _action == "reconnect":
                    _st["media_silence_reconnects"] = _st.get(
                        "media_silence_reconnects", 0) + 1
                    log(f"  سگمنت {_st['index']}: سکوت مدیا — "
                        f"{_silent_ms:.1f} ثانیه هیچ فریم باینری‌ای "
                        f"نیامد (پوشش {_cov_ms:.1f} ثانیه؛ متن/"
                        f"heartbeat حساب نمی‌شود) — اتصال بسته و "
                        f"دوباره برقرار می‌شود "
                        f"({_st['media_silence_reconnects']}/"
                        f"{SEGMENT_MEDIA_SILENCE_MAX_RECONNECTS}).")
                    _stop_segment_reader(_st)
                    try:
                        _ws_ms = _st.get("ws")
                        if _ws_ms is not None:
                            _ws_ms.close()
                    except Exception:
                        pass
                    _st["ws"] = None
                    _st["closed"] = True
                    _st["needs_reconnect"] = True
                    continue
                # اگر بازهٔ گمشده وسط کلاس است (نه دم
                # خالی)، اول به control واگذار می‌شود؛ دم خالی
                # همان‌طور که اجرای قبلی بود فوراً تمام می‌شود.
                if _start_handover(
                        _st,
                        "empty_media_silence"
                        if _action == "done_empty"
                        else "media_silence_partial"):
                    continue
                if _action == "done_partial" and \
                        not stop["flag"]:
                    _known_nl = _known_media_end_for(_st)
                    _win_end_nl = float(_st.get("end_s") or 0.0)
                    if _known_nl is not None:
                        _win_end_nl = min(_win_end_nl, float(_known_nl))
                    _ranges_nl = _real_missing_ranges(
                        missing_ranges(
                            _aggregate_intervals(),
                            float(_st.get("start_s") or 0.0),
                            _win_end_nl))
                    if sum(_b - _a for _a, _b in _ranges_nl) > \
                            SEGMENT_HANDOVER_TOLERANCE_SECONDS:
                        _st["need_link_pending"] = {
                            "reason": "partial_segment",
                            "missing_ranges": _ranges_nl,
                            "done_kind": "media_silence_partial"}
                        _stop_segment_reader(_st)
                        try:
                            _ws_nl = _st.get("ws")
                            if _ws_nl is not None:
                                _ws_nl.close()
                        except Exception:
                            pass
                        _st["ws"] = None
                        continue
                if _action == "done_empty" and not stop["flag"]:
                    # پنجرهٔ خالی قبل از انتهای ایندکس، کنار
                    # سگمنت مرده یا وقتی دم اثبات نشده، سکوت
                    # واقعی نیست: اگر بازهٔ واقعی گمشده دارد،
                    # لینک تازه خواسته می‌شود؛ تا وقتی بقیه هنوز
                    # در حال دانلودند تصمیم عقب می‌افتد.
                    _ranges_e = _real_missing_ranges(
                        missing_ranges(
                            _aggregate_intervals(),
                            float(_st.get("start_s") or 0.0),
                            float(_st.get("end_s") or 0.0)))
                    _adjacent_dead = any(
                        _o.get("dead") for _o in segment_states
                        if abs(int(_o.get("index") or 0)
                               - int(_st.get("index") or 0)) == 1)
                    if sum(_b - _a for _a, _b in _ranges_e) > \
                            SEGMENT_HANDOVER_TOLERANCE_SECONDS:
                        if not (_others_done or _adjacent_dead):
                            continue
                        _st["need_link_pending"] = {
                            "reason": "partial_segment",
                            "missing_ranges": _ranges_e,
                            "done_kind": "empty_media_silence"}
                        _stop_segment_reader(_st)
                        try:
                            _ws_e = _st.get("ws")
                            if _ws_e is not None:
                                _ws_e.close()
                        except Exception:
                            pass
                        _st["ws"] = None
                        log(f"  سگمنت {_st['index']}: پنجره خالی "
                            f"ماند ولی بازهٔ واقعی گمشده دارد — "
                            f"سکوت واقعی حساب نمی‌شود و لینک تازه "
                            f"خواسته می‌شود.")
                        continue
                _st["done"] = True
                _st["done_at"] = _now_ms
                if _action == "done_empty":
                    _st["done_kind"] = "empty_media_silence"
                    _st["done_reason"] = (
                        f"پنجره خالی: {_silent_ms:.1f} ثانیه بعد از "
                        f"play هیچ فریم باینری‌ای نیامد (پنجره "
                        f"{_st.get('start_s'):g} تا "
                        f"{_st.get('end_s'):g} ثانیه بیرون از مدیای "
                        f"واقعی است؛ انتهای مدیای شناخته‌شده "
                        f"{(_others_end or 0):.1f})")
                    log(f"  سگمنت {_st['index']}: پنجره خالی است — "
                        f"{_silent_ms:.1f} ثانیه هیچ فریم باینری‌ای "
                        f"نگرفت (پنجره {_st.get('start_s'):g} تا "
                        f"{_st.get('end_s'):g}؛ مدیای واقعی تا "
                        f"حدود {(_others_end or 0):.1f} ثانیه است) — "
                        f"تمام حساب می‌شود تا ضبط آویزان نماند.")
                else:
                    _st["done_kind"] = "media_silence_partial"
                    _st["done_reason"] = (
                        f"سکوت مدیا بعد از اتصال دوباره‌ها: "
                        f"{_silent_ms:.1f} ثانیه سکوت باینری؛ با "
                        f"پوشش جزئی {_cov_ms:.1f} ثانیه تمام شد "
                        f"(موقعیت {_pos_ms:.1f})")
                    log(f"  سگمنت {_st['index']}: بعد از "
                        f"{SEGMENT_MEDIA_SILENCE_MAX_RECONNECTS} بار "
                        f"اتصال دوباره باز هم {_silent_ms:.1f} ثانیه "
                        f"سکوت باینری بود — با پوشش جزئی "
                        f"{_cov_ms:.1f} ثانیه تمام حساب می‌شود.")
                _stop_segment_reader(_st)
                try:
                    _ws_ms = _st.get("ws")
                    if _ws_ms is not None:
                        _ws_ms.close()
                except Exception:
                    pass
                _st["ws"] = None
            # اتصال دوباره سگمنت‌های بسته‌شده (حداکثر 3 بار).
            for _st in segment_states[1:]:
                if stop["flag"]:
                    break
                if (not _st.get("needs_reconnect")
                        or _st.get("ws") is not None
                        or _st.get("dead") or _st.get("done")
                        or _st.get("handover_pending")):
                    continue
                if _st.get("reconnects", 0) >= MAX_MID_CAPTURE_RECONNECTS:
                    _st["needs_reconnect"] = False
                    log(f"  سگمنت {_st['index']}: سقف اتصال دوباره "
                        f"(3 بار) تمام شد — پنجره آن به اتصال control "
                        f"واگذار می‌شود.")
                    if not _start_handover(
                            _st, "reconnects_exhausted"):
                        if link_state.get(
                                "last_discovery_failed") and \
                                not stop["flag"]:
                            _st["need_link_pending"] = {
                                "reason": "session_expired",
                                "missing_ranges": missing_ranges(
                                    _aggregate_intervals(),
                                    float(_st.get("start_s") or 0.0),
                                    float(_st.get("end_s") or 0.0)),
                                "done_kind": "reconnects_exhausted"}
                        else:
                            _st["dead"] = True
                            _expand_control_window(_st["index"])
                    continue
                _delay = MID_CAPTURE_RECONNECT_BACKOFF_SECONDS[
                    min(_st["reconnects"],
                        len(MID_CAPTURE_RECONNECT_BACKOFF_SECONDS) - 1)]
                _st["reconnects"] += 1
                _st["needs_reconnect"] = False
                log(f"  اتصال دوباره سگمنت {_st['index']} (تلاش "
                    f"{_st['reconnects']}/"
                    f"{MAX_MID_CAPTURE_RECONNECTS}) — مکث {_delay} "
                    f"ثانیه.")
                time.sleep(_delay)
                # از سرگیری از پوشش: playها از انتهای پوشش
                # هر استریم ادامه یابند (به‌جای شروع پنجره)؛
                # استریمی که هنوز باینری نگرفته، از سر پنجره‌اش
                # play می‌شود. در _open_segment_conn روی درایور
                # اعمال می‌شود.
                _st["resume_starts"] = _segment_resume_starts(_st)
                _ok = _open_segment_conn(
                    _st["index"], reuse=True,
                    strategies=[_media_strategies[1],
                                _media_strategies[2]])
                if not _ok:
                    _st["needs_reconnect"] = True
                    _st["next_retry_at"] = time.time() + _delay
        except Exception as _e:
            log(f"  خطا در drive سگمنت‌ها: {redact_text(str(_e))} — "
                f"اتصال control ادامه می‌دهد")

    ws = None
    capture_attempts = []
    capture_connect_outcome = "error"
    # وضعیت حالت --full اینجا مقداردهی می‌شود تا اگر اتصال
    # capture اصلاً برقرار نشد و کد به خلاصه پایانی رسید، end_reason
    # با NameError نشکند (مقداردهی دوباره داخل try هم هست).
    full_mode = bool(args.full)
    full_end_reason = None
    full_cap_deadline = None
    # اتصال دوباره وسط ضبط (control و مدیا)؛ اینجا تعریف
    # می‌شود تا خلاصه پایانی هم اگر حلقه زودتر شکست، به آن برسد.
    reconnects = []
    # آیا حلقه ضبط چون اتصال دوباره ناموفق بود تمام شد؟ (برای
    # end_reason: در حالت غیر---full هم باید «connection_closed»
    # باشد، نه «fixed_seconds» — وگرنه GUI نمی‌تواند قطع اتصال را از
    # پایان عادی تشخیص بدهد.)
    ended_by_close = False
    # خطاهایی که از مسیر اتصال دوباره فرار کردند (نوع +
    # پیام، بدون توکن): به‌جای کشتن ضبط، به‌عنوان تلاش ناموفق
    # شمرده می‌شوند و در probe.json زیر capture.reconnect_error
    # می‌روند.
    reconnect_errors = []
    # وضعیت --full اینجا (قبل از try) مقداردهی می‌شود تا اگر
    # اتصال capture اصلاً برقرار نشد یا حلقه زودتر شکست، خلاصه
    # پایانی با NameError نشکند.
    _media_complete_state = {"since": None}
    _full_end_detail = {}
    try:
        ws, capture_attempts, capture_connect_outcome = connect_capture_ws(
            ws_url, _make_capture_frames, cap,
            max_attempts=(1 if not frames_to_send
                          else max_capture_attempts),
            connect_wait=connect_wait,
            ws_via_proxy=args.ws_via_proxy,
            ws_proxy=args.ws_proxy)
        report["capture_attempts"] = capture_attempts
        report["capture_connect_outcome"] = capture_connect_outcome
        report["capture_connect_attempts_made"] = len(capture_attempts)
        if ws is None:
            log(f"*** همه تلاش‌های اتصال capture بی‌نتیجه ماند "
                f"({capture_connect_outcome}) — ضبطی شروع نشد. ***")
        else:
            capture_t0 = time.time()
            # اتصال control همان سگمنت 0 است.
            segment_states[0]["ws"] = ws
            segment_states[0]["attempted"] = True
            # فریم connect دقیقاً چه بود — فقط label/نوع/
            # اندازه، تا با پیام مرورگر مقایسه شود (مقدار ticket
            # هرگز اینجا نیست).
            report["handshake"]["connect_frame_sent"] = [
                {"label": label, "kind": kind, "size_bytes": len(payload)}
                for label, kind, payload in _capture_frames["current"]]
            log("گوش دادن به پیام‌ها... (تایمر ضبط از همین حالا شروع شد)")
        # حلقه keep-alive @getStats هر 5 ثانیه، بعد از handshake.
        # اگر Connect.Success زودتر رسید، اولین @getStats بعد از آن است؛
        # اگر تا 10 ثانیه نیامد، fallback شروع می‌شود (در KeepAlive).
        keepalive = KeepAlive()
        keepalive.start()
        playback_driver.responder_fn = keepalive.next_responder_id
        logged_ka_wait = False

        def _send_keepalive():
            sent = keepalive.maybe_send(ws, time.time(),
                                        cap.handshake_accepted)
            if sent is not None:
                cap.getstats_sent = keepalive.sent
                cap.keepalive_first_after_success = \
                    keepalive.first_sent_after_success
                cap.keepalive_waited_for_success = \
                    keepalive.waited_for_success
                log(f"  keep-alive: @getStats ارسال شد "
                    f"(responderId={sent['responder_id']})")
                return True
            return False

        def _poll_media_once():
            """یک بار (non-blocking، تایم‌اوت 0.05 ثانیه) از اتصال مدیا
            می‌خواند و فریم را به Capture مدیا می‌دهد؛ بعد از فریم
            متنی، ایندکس تازه را sync و استریم‌های تازه را play
            می‌کند. اگر سرور اتصال مدیا را بست، فقط همان اتصال تمام
            می‌شود (control ادامه می‌دهد) و دلیل بستن در گزارش مدیا
            ثبت می‌شود. برمی‌گرداند True اگر فریمی رسید."""
            _mws = media_state["ws"]
            _mcap = media_state["cap"]
            if _mws is None or _mcap is None:
                return False
            try:
                _op, _pl = _mws.recv_frame(timeout=0.05)
            except WSClosed as e:
                _elapsed = (round(time.time() - capture_t0, 3)
                            if capture_t0 else 0)
                _mcap.close_info = describe_close(
                    e, seconds_until_close=_elapsed)
                log(f"  اتصال مدیا بسته شد بعد از {_elapsed} ثانیه: "
                    f"code={e.code} reason={redact_text(e.reason)} — "
                    f"{_mcap.n_text} فریم متنی / {_mcap.n_binary} فریم "
                    f"باینری (اتصال control ادامه می‌دهد)")
                if _mcap.close_info.get("suspect_parser_misalignment"):
                    log("  اتصال مدیا: بستن مشکوک به گم‌شدن همگام‌سازی "
                        "parser است (کد بیرون بازه معتبر یا reason شبیه "
                        "تکه JSON) — اتصال دوباره انجام می‌شود.")
                media_connection_report["reconnects"].append(
                    {"connection": "media",
                     "close_info": dict(_mcap.close_info),
                     "reconnect_attempt": media_state["reconnects"] + 1})
                reconnects.append(
                    {"connection": "media",
                     "close_info": dict(_mcap.close_info),
                     "reconnect_attempt": media_state["reconnects"] + 1})
                try:
                    _mws.close()
                except Exception:
                    pass
                media_state["ws"] = None
                media_state["needs_reconnect"] = True
                return False
            except (socket.timeout, TimeoutError):
                return False
            except Exception as e:
                log(f"  خطا در خواندن فریم از اتصال مدیا: "
                    f"{redact_text(str(e))} — اتصال مدیا بسته می‌شود "
                    f"(اتصال control ادامه می‌دهد)")
                media_connection_report["reconnects"].append(
                    {"connection": "media",
                     "close_info": {"error": redact_text(str(e))},
                     "reconnect_attempt": media_state["reconnects"] + 1})
                reconnects.append(
                    {"connection": "media",
                     "close_info": {"error": redact_text(str(e))},
                     "reconnect_attempt": media_state["reconnects"] + 1})
                try:
                    _mws.close()
                except Exception:
                    pass
                media_state["ws"] = None
                media_state["needs_reconnect"] = True
                return False
            if _op == 1:
                _mcap.on_frame("text", _pl)
                _sync_and_play_media()
            elif _op == 2:
                _mcap.on_frame("binary", _pl)
            return True

        deadline = time.time() + args.duration
        # حالت ضبط کامل (--full): deadline در ابتدا همان مدت
        # ثابت --capture-seconds است (fallback تا وقتی ایندکس نیامده)؛
        # به‌محض رسیدن ایندکس، deadline به سقف (شروع playback + مدت
        # ایندکس + 300 ثانیه) می‌رسد و پایان اصلی (اجرای قبلی: media_seconds
        # به مدت ایندکس) و شرط سکوت (همه استریم‌ها Play.Stop + 120
        # ثانیه بدون باینری، فقط وقتی مدیا به 95٪ مدت رسیده باشد) هر
        # تکرار بررسی می‌شوند. دلیل پایان در capture.end_reason و
        # جزئیات آن در capture.full_end_detail می‌رود.
        # (full_mode/full_end_reason/full_cap_deadline قبل از try
        # مقداردهی شده‌اند.)

        # _media_complete_state و _full_end_detail قبل از try
        # مقداردهی شده‌اند (بالا) تا خلاصه پایانی همیشه به آن‌ها برسد.

        def _check_full_end():
            """شرط‌های پایان --full را بررسی می‌کند؛ اگر وقتش بود،
            دلیل پایان را برمی‌گرداند، وگرنه None. اگر ایندکس تازه
            رسیده باشد، deadline را به سقف مدت کلاس می‌رساند.
            پایان اصلی  رسیدن media_seconds به مدت ایندکس
            است، نه Play.Stopها — چون playhead با 12 تا 32 برابر
            سرعت واقعی جلو می‌رود و Play.Stop همه استریم‌ها خیلی
            زودتر از رسیدن مدیا می‌آید."""
            nonlocal full_cap_deadline, deadline
            if not full_mode or not playback_driver.index_received:
                return None
            _now = time.time()
            if full_cap_deadline is None:
                _anchor = (playback_driver.started_at or capture_t0
                           or _now)
                _dur = playback_driver.index_duration
                if _dur is not None:
                    full_cap_deadline = (
                        _anchor + float(_dur)
                        + FULL_DURATION_GRACE_SECONDS)
                    deadline = full_cap_deadline
                    log(f"  حالت --full: ایندکس رسید (مدت "
                        f"{_dur:g} ثانیه) — ضبط تا پایان کلاس ادامه "
                        f"می‌یابد؛ سقف ایمنی: "
                        f"{FULL_DURATION_GRACE_SECONDS:g} ثانیه بعد از "
                        f"پایان مدت کلاس.")
            _last_bin = None
            for _c in (cap, media_state.get("cap")):
                if _c is not None and _c.last_binary_at is not None:
                    if (_last_bin is None
                            or _c.last_binary_at > _last_bin):
                        _last_bin = _c.last_binary_at
            # در حالت سگمنت، آخرین باینری روی همه اتصال‌های
            # سگمنت (همه epochها) هم حساب می‌شود.
            if seg_cfg["mode"]:
                for _st in segment_states:
                    for _c in ([_st.get("cap")]
                               + list(_st.get("epoch_caps") or [])):
                        if _c is not None \
                                and _c.last_binary_at is not None:
                            if (_last_bin is None
                                    or _c.last_binary_at > _last_bin):
                                _last_bin = _c.last_binary_at
            # موقعیت مدیا از روی timestamp باینری (همان
            # محاسبه گزارش پیشرفت): بیشینه روی استریم‌های playشده
            # از (start + آخرین timestamp باینری آن nsId).
            # در حالت سگمنت، موقعیت مدیا = پوشش تجمیعی
            # (union) همه سگمنت‌ها، نه بیشینه یک اتصال (در تست
            # زنده C، 3 سگمنت در 120 ثانیه 380.2 ثانیه مدیای یکتا
            # دادند — جمع، نه بیشینه).
            if seg_cfg["mode"]:
                _all_ivs = []
                for _st in segment_states:
                    _p, _cov, _ivs = _segment_state_coverage(_st)
                    _all_ivs.extend(_ivs)
                _media_s = union_covered_seconds(_all_ivs)
            else:
                _played_all = list(playback_driver.media_played)
                _mdrv = media_state.get("driver")
                if _mdrv is not None:
                    _seen_ns = {m.get("nsId") for m in _played_all}
                    for _m in (_mdrv.media_played or []):
                        if _m.get("nsId") not in _seen_ns:
                            _played_all.append(_m)
                _media_s = compute_media_seconds(
                    _played_all, [cap, media_state.get("cap")])
            _dur = playback_driver.index_duration
            # مدت مؤثر: وقتی دم کلاس سکوت است (آخرین استریم
            # زودتر از مدت ایندکس تمام شده)، media_complete با
            # انتهای آخرین استریم سنجیده می‌شود، نه با مدت ایندکس.
            # فقط وقتی مدت همه استریم‌های AV معلوم باشد؛ وگرنه مدت
            # ایندکس (رفتار قدیمی).
            _eff_dur = effective_media_duration(
                _dur, playback_driver.stream_ranges,
                playback_driver.index_streams)
            if (_eff_dur is not None and _dur is not None
                    and _media_s >= float(_eff_dur)
                    and _media_complete_state["since"] is None):
                _media_complete_state["since"] = _now
                if abs(float(_eff_dur) - float(_dur)) > 0.001:
                    log(f"  حالت --full: مدیا به انتهای آخرین استریم "
                        f"رسید ({_media_s:.1f} ثانیه؛ انتهای مؤثر "
                        f"{_eff_dur:.1f} به‌جای مدت ایندکس {_dur:g}) — "
                        f"{MEDIA_COMPLETE_GRACE_SECONDS:g} ثانیه مهلت "
                        f"برای فریم‌های دیررس.")
                else:
                    log(f"  حالت --full: مدیا به انتهای کلاس رسید "
                        f"({_media_s:.1f} ثانیه از {_dur:g}) — "
                        f"{MEDIA_COMPLETE_GRACE_SECONDS:g} ثانیه مهلت "
                        f"برای فریم‌های دیررس.")
            elif (_eff_dur is None or _dur is None
                    or _media_s < float(_eff_dur)):
                _media_complete_state["since"] = None
            # همه سگمنت‌ها تمام شده‌اند (done یا dead — پنجره
            # سگمنت مرده به control واگذار شده است)؟ فقط وقتی plan
            # اعمال شده باشد؛ وگرنه (پیش از برنامه‌ریزی) هرگز.
            _all_done = False
            if seg_cfg["mode"] and seg_cfg.get("planned") \
                    and segment_states:
                _all_done = all(
                    bool((_st.get("done") or _st.get("dead"))
                         and not _st.get("handover_pending"))
                    for _st in segment_states)
            # در حالت سگمنت، nsIdها روی اتصال‌های مختلف
            # تکرار می‌شوند (هر اتصال nsID_1 خودش را دارد)؛ پس
            # played/stopped با پیشوند برچسب اتصال یکی می‌شوند تا
            # Play.Stop یک اتصال، play اتصال دیگر را «تمام‌شده»
            # حساب نکند.
            if seg_cfg["mode"]:
                _played_ns = set()
                _stopped_ns = set()
                for _st in segment_states:
                    _drv = _st.get("driver")
                    if _drv is None:
                        continue
                    _pfx = f"{_st.get('label')}:"
                    _played_ns |= {_pfx + str(m.get("nsId"))
                                   for m in (_drv.media_played or [])}
                    _stopped_ns |= {_pfx + str(_n)
                                    for _n in (_drv.play_stopped or set())}
            else:
                _played_ns = {m.get("nsId")
                              for m in playback_driver.media_played}
                _stopped_ns = set(playback_driver.play_stopped)
            _reason, _ = full_end_check(
                _now, index_received=True,
                index_duration=_dur,
                playback_started_at=(playback_driver.started_at
                                     or capture_t0),
                played_nsids=_played_ns,
                stopped_nsids=_stopped_ns,
                last_binary_at=_last_bin,
                media_seconds=_media_s,
                media_complete_since=_media_complete_state["since"],
                all_segments_done=_all_done,
                effective_duration=_eff_dur)
            if _reason is not None:
                _full_end_detail.update({
                    "reason": _reason,
                    "media_seconds": round(float(_media_s), 3),
                    "index_duration": (_dur if _dur is None
                                      else round(float(_dur), 3)),
                    "effective_duration": (
                        None if _eff_dur is None
                        else round(float(_eff_dur), 3)),
                    "all_segments_done": bool(_all_done),
                    "elapsed_seconds": round(
                        _now - (capture_t0 or _now), 3)})
            return _reason

        # گزارش پیشرفت GUI: هر 5 ثانیه یک خط ماشین‌خوان
        # __PROGRESS__ با JSON (فلاش فوری) روی stdout؛ GUI آن را
        # می‌خواند و نوار پیشرفت/زمان باقی‌مانده را به‌روز می‌کند.
        # در --probe-only این حلقه اصلاً اجرا نمی‌شود، پس خط
        # پیشرفت هم چاپ نمی‌شود. print مستقیم (نه log) تا پیشوند یا
        # پوشاندن روی JSON اثر نکند.
        _progress_state = {"next_at": time.time()
                           + PROGRESS_INTERVAL_SECONDS,
                           "download_fraction_max": 0.0}

        def _emit_progress_if_due(force=False):
            _now = time.time()
            if not force and _now < _progress_state["next_at"]:
                return
            _progress_state["next_at"] = (
                _now + PROGRESS_INTERVAL_SECONDS)
            _extra = {}
            if seg_cfg["mode"]:
                # پیشرفت تجمیعی سگمنت‌ها (union پوشش همه
                # اتصال‌ها) + شمار/حجم باینری همه اتصال‌ها + وضعیت
                # هر سگمنت؛ GUI همان media_seconds/total_seconds را
                # می‌خواند و فیلدهای اضافه را نادیده می‌گیرد.
                _all_ivs = []
                _seg_rows = []
                _tot_frames = 0
                _tot_bytes = 0
                for _st in segment_states:
                    _p, _cov, _ivs = _segment_state_coverage(_st)
                    _all_ivs.extend(_ivs)
                    _seg_rows.append(
                        {"index": _st["index"],
                         "covered_seconds": round(_cov, 3),
                         "done": bool(_st.get("done")),
                         "handover_pending": bool(
                             _st.get("handover_pending"))})
                    for _c in ([_st.get("cap")]
                               + list(_st.get("epoch_caps") or [])):
                        if _c is not None:
                            _tot_frames += _c.n_binary
                            _tot_bytes += _c.bytes_binary
                _media_s = union_covered_seconds(_all_ivs)
                _plan = seg_cfg.get("plan") or []
                _windows = [(float(_p["start_s"]),
                             float(_p["end_s"])) for _p in _plan]
                _done_flags = [
                    bool(_st.get("done")
                         and not _st.get("handover_pending"))
                    for _st in segment_states[:len(_windows)]]
                _fraction = segment_download_fraction(
                    _windows, _all_ivs, _done_flags)
                # اعتبار فاز اتصال: سگمنت‌های وصل‌شده/تمام‌شده
                # (control هم یکی از آن‌هاست) تا نوار حین برقراری
                # اتصال‌های پشت‌سرهم حرکت کند و ناگهان نپرد.
                _connected = (
                    (1 if cap.handshake_accepted else 0)
                    + sum(1 for _st in segment_states[1:]
                          if _st.get("ws") is not None
                          or _st.get("done")))
                _conn_total = (len(_windows) if _windows
                               else int(seg_cfg["n"] or 1))
                _fraction = display_download_fraction(
                    _fraction, _connected, _conn_total,
                    all_done=bool(_windows)
                    and all(_done_flags))
                _fraction = max(
                    _progress_state["download_fraction_max"],
                    _fraction)
                _progress_state["download_fraction_max"] = _fraction
                _extra = {"segments_n": seg_cfg["n"],
                          "segments": _seg_rows,
                          "segments_done": sum(_done_flags),
                          "segments_total": len(_windows),
                          "segments_connected": _connected,
                          "segments_connect_total": _conn_total}
                if not seg_cfg["planned"]:
                    _stage = ("connecting"
                              if not cap.handshake_accepted
                              else "discovery")
                elif _connected < _conn_total:
                    _stage = "connecting"
                else:
                    _stage = "segments"
                note_run_progress(
                    _tot_bytes, _tot_frames,
                    _now - (capture_t0 or _now))
                print("__PROGRESS__ " + json.dumps(
                    {**progress_payload(
                        media_seconds=_media_s,
                        total_seconds=playback_driver.index_duration,
                        binary_frames=_tot_frames,
                        binary_bytes=_tot_bytes,
                        elapsed_seconds=_now - (capture_t0 or _now),
                        stage=_stage, phase="download",
                        download_fraction=_fraction), **_extra},
                    ensure_ascii=False), flush=True)
                return
            _played_all = list(playback_driver.media_played)
            _mdrv = media_state.get("driver")
            if _mdrv is not None:
                _seen_ns = {m.get("nsId") for m in _played_all}
                for _m in (_mdrv.media_played or []):
                    if _m.get("nsId") not in _seen_ns:
                        _played_all.append(_m)
            _mcaps = [cap, media_state.get("cap")]
            _media_s = compute_media_seconds(_played_all, _mcaps)
            _mcap = media_state.get("cap")
            _stage = playback_driver.stage
            if not cap.handshake_accepted:
                _stage = "connecting"
            elif not playback_driver.index_received:
                _stage = "discovery"
            _fraction = 0.0
            if playback_driver.index_duration:
                _fraction = max(0.0, min(
                    1.0, _media_s
                    / float(playback_driver.index_duration)))
            _fraction = display_download_fraction(
                _fraction,
                1 if cap.handshake_accepted else 0, 1,
                all_done=_fraction >= 1.0)
            _fraction = max(
                _progress_state["download_fraction_max"], _fraction)
            _progress_state["download_fraction_max"] = _fraction
            note_run_progress(
                cap.bytes_binary + (
                    _mcap.bytes_binary if _mcap is not None else 0),
                cap.n_binary + (
                    _mcap.n_binary if _mcap is not None else 0),
                _now - (capture_t0 or _now))
            print("__PROGRESS__ " + json.dumps(progress_payload(
                media_seconds=_media_s,
                total_seconds=playback_driver.index_duration,
                binary_frames=cap.n_binary + (
                    _mcap.n_binary if _mcap is not None else 0),
                binary_bytes=cap.bytes_binary + (
                    _mcap.bytes_binary if _mcap is not None else 0),
                elapsed_seconds=_now - (capture_t0 or _now),
                stage=_stage, phase="download",
                download_fraction=_fraction),
                ensure_ascii=False), flush=True)

        # اتصال دوباره وسط ضبط (درس run 1 اجرای سرور اتصال
        # control را 3.308 ثانیه بعد از Connect.Success بست و recorder
        # همان‌جا خارج شد؛ اتصال مدیا هرگز باز نشد). تا 3 بار، با
        # backoff 1/2/3 ثانیه و ticket تازه؛ درایور با
        # reset_for_reconnect صفر می‌شود (ایندکس نگه داشته می‌شود) و
        # discovery + play روی اتصال تازه دوباره انجام می‌شوند.
        control_reconnects = 0
        reconnect_frame_no = [1]

        def _make_reconnect_frames(_ignored_attempt_no):
            reconnect_frame_no[0] += 1
            return _make_capture_frames(reconnect_frame_no[0])

        def _try_reconnect_control():
            """یک اتصال دوباره control: ticket تازه (کشف دوباره)،
            backoff 1/2/3 ثانیه. برمی‌گرداند (ws_or_None, attempts,
            outcome)."""
            nonlocal control_reconnects
            if control_reconnects >= MAX_MID_CAPTURE_RECONNECTS:
                return None, [], "reconnects-exhausted"
            _delay = MID_CAPTURE_RECONNECT_BACKOFF_SECONDS[
                min(control_reconnects,
                    len(MID_CAPTURE_RECONNECT_BACKOFF_SECONDS) - 1)]
            control_reconnects += 1
            log(f"  اتصال دوباره control (تلاش {control_reconnects}/"
                f"{MAX_MID_CAPTURE_RECONNECTS}) — مکث {_delay} ثانیه، "
                f"بعد ticket تازه.")
            time.sleep(_delay)
            _remaining = deadline - time.time()
            if _remaining <= 0:
                return None, [], "deadline-passed"
            _rws, _rattempts, _routcome = connect_capture_ws(
                ws_url, _make_reconnect_frames, cap,
                max_attempts=1,
                connect_wait=min(connect_wait, max(0.5, _remaining)),
                ws_via_proxy=args.ws_via_proxy, ws_proxy=args.ws_proxy)
            capture_attempts.extend(_rattempts)
            report["capture_attempts"] = capture_attempts
            report["capture_connect_attempts_made"] = len(capture_attempts)
            return _rws, _rattempts, _routcome

        def _reset_full_idle_timers():
            """بعد از اتصال دوباره، تایمرهای سکوت --full صفر
            می‌شوند تا اتصال تازه فوراً «idle» قضاوت نشود (و وضعیت
            media_complete هم از اول سنجیده شود)."""
            for _c in (cap, media_state.get("cap")):
                if _c is not None:
                    _c.last_binary_at = None
            _media_complete_state["since"] = None

        def _reconnect_control_after_close(close_info):
            """اتصال دوباره control بعد از بستن وسط ضبط.
            ورودی در reconnects[] ثبت می‌شود (با outcome)؛ هر خطایی
            که از مسیر اتصال دوباره فرار کند، به‌جای کشتن ضبط، در
            capture.reconnect_error می‌رود (نوع + پیام، بدون توکن) و
            به‌عنوان تلاش ناموفق شمرده می‌شود. بعد از موفقیت،
            تایمرهای سکوت صفر و درایور reset می‌شود. برمی‌گرداند
            (ws_or_None, outcome)."""
            nonlocal ended_by_close
            _rentry = {"connection": "control",
                       "close_info": dict(close_info or {}),
                       "reconnect_attempt": control_reconnects + 1}
            reconnects.append(_rentry)
            try:
                _rws, _rattempts, _routcome = _try_reconnect_control()
            except Exception as e:
                _err = {"connection": "control",
                        "error_type": type(e).__name__,
                        "error": redact_text(str(e)),
                        "reconnect_attempt": control_reconnects + 1}
                reconnect_errors.append(_err)
                _rentry["outcome"] = "error"
                _rentry["reconnected"] = False
                _rentry["error"] = _err
                log(f"  خطا در مسیر اتصال دوباره control: "
                    f"{type(e).__name__}: {redact_text(str(e))} — "
                    f"به‌عنوان تلاش ناموفق شمرده شد.")
                ended_by_close = True
                return None, "error"
            _rentry["outcome"] = _routcome
            _rentry["reconnected"] = bool(_rws)
            if _rws is None:
                log(f"  اتصال دوباره control ناموفق بود ({_routcome}) — "
                    f"ضبط تمام می‌شود.")
                ended_by_close = True
                return None, _routcome
            _reset_full_idle_timers()
            playback_driver.reset_for_reconnect()
            log(f"  *** اتصال control دوباره برقرار شد (reconnect "
                f"#{control_reconnects}) — discovery و play روی اتصال "
                f"تازه دوباره انجام می‌شوند. ***")
            return _rws, _routcome

        def _drive_playback():
            """قدم‌های drive درایور بعد از gateway accepted:
            discovery (اگر هنوز شروع نشده) + play استریم‌ها (اگر
            ایندکس هست — از حافظه، حتی اگر discovery تازه هنوز جواب
            نداده باشد) + باز کردن/sync اتصال مدیا. خطای سوکت (send
            روی سوکت مرده) به فراخواننده می‌رسد تا اتصال دوباره
            انجام شود — این همان مسیری است که در اجرای mohasebat
            گم شد: discovery دوباره فرستاده شد ولی play هرگز انجام
            نشد و بعد ضبط با یک استثنای فراری تمام شد."""
            if cap.gateway_accepted and not playback_driver.started:
                playback_driver.start(ws)
                _maybe_open_media_conn()
                # ایندکس از اتصال قبلی نگه داشته شده: play را همان‌جا
                # (در همان تکرار) انجام بده، نه بعد از جواب discovery
                # تازه.
                if playback_driver.index_received \
                        and not args.media_conn_only:
                    playback_driver.maybe_play_media(ws)
                    playback_driver.maybe_pause_cycle(ws)
                _sync_and_play_media()
            elif playback_driver.index_received:
                # -media-conn-only: روی control چیزی play
                # نمی‌شود؛ فقط ایندکس گرفته می‌شود و play روی مدیا
                # است.
                if not args.media_conn_only:
                    playback_driver.maybe_play_media(ws)
                    # چرخه pause (فقط با --pause-cycle).
                    playback_driver.maybe_pause_cycle(ws)
                _maybe_open_media_conn()
                _sync_and_play_media()
            elif playback_driver.started:
                playback_driver.index_timed_out(ws)

        def _drive_media():
            """قدم‌های اتصال مدیا (poll + reconnect +
            keepalive)؛ خطای مدیا فقط لاگ می‌شود و هرگز حلقه
            control را نمی‌کشد (در اجرای قبلی، خطای مدیا می‌توانست به‌عنوان
            بستن control خوانده شود)."""
            try:
                _poll_media_once()
                _maybe_reconnect_media()
                _send_media_keepalive()
            except Exception as e:
                log(f"  خطا در اتصال مدیا: {redact_text(str(e))} — "
                    f"اتصال control ادامه می‌دهد")

        def _keepalive_guarded():
            """@getStats اتصال control؛ اگر send روی سوکت مرده
            خطای سوکت داد، True برمی‌گرداند تا فراخواننده اتصال
            دوباره کند؛ بقیه خطاها فقط لاگ می‌شوند."""
            try:
                _send_keepalive()
                return False
            except (OSError, WSConnectionError, WSClosed):
                return True
            except Exception as e:
                log(f"  خطا در keep-alive: {redact_text(str(e))} — "
                    f"ادامه می‌دهم")
                return False

        def _maybe_start_pdf_downloads():
            """به‌محض اینکه درایور control اولین سندهای share
            pod را یاد گرفت، دانلود PDFها در thread جدا شروع می‌شود
            (همان نشست؛ دانلود نباید تا پایان ضبط صبر کند، چون نشست
            ~۱ ساعت عمر دارد و ضبط طولانی دیرتر تمام می‌شود). هر
            تکرار حلقه این را صدا می‌زند؛ بعد از شروع، بلافاصله
            برمی‌گردد."""
            if _pdf_dl["thread"] is not None:
                return
            try:
                _segs = list(getattr(playback_driver, "slide_segments",
                                     []) or [])
            except Exception:
                return
            # حتی اگر هیچ سندی هنوز downloadUrl ندارد،
            # thread شروع می‌شود: آدرس ممکن است در رویداد بعدی
            # بیاید و سند بدون آدرس هم باید در گزارش پایانی با
            # علت بیاید (Arzyaabi.pptx اصلاً در گزارش نبود).
            if not any(isinstance(_s, dict)
                       and _s.get("kind") == "document"
                       for _s in _segs):
                return
            try:
                _jar2 = _merged_cookie_jar(page_jar, host, session,
                                           secure=True)
                _opener2 = _make_opener(_jar2, referer=url)
            except Exception as _e:
                log(f"  دانلود PDF شروع نشد (ساخت opener): "
                    f"{redact_text(str(_e))}")
                _pdf_dl["thread"] = False
                return
            def _refresh_doc_opener():
                _jar3 = _merged_cookie_jar(page_jar, host, session,
                                           secure=True)
                return _make_opener(_jar3, referer=url)
            def _all_documents():
                _docs = [dict(_s) for _s in
                         (getattr(playback_driver,
                                  "slide_segments", []) or [])]
                for _st in segment_states[1:]:
                    _drv = _st.get("driver")
                    if _drv is not None:
                        _docs.extend(
                            dict(_s) for _s in
                            (getattr(_drv, "slide_segments", [])
                             or []))
                return _docs
            _th = PdfDownloadThread(
                _all_documents,
                _opener2, host, _pdf_dl["slides_dir"],
                refresh_opener=_refresh_doc_opener)
            _th.start()
            _pdf_dl["thread"] = _th
            log("  دانلود PDFهای share pod شروع شد (در پس‌زمینه، "
                "حین ضبط).")

        # اگر فاز اتصال موفق نبود (ws is None)، حلقه ضبط اصلاً
        # شروع نمی‌شود — تایمر ضبط فقط بعد از Connect.Success است.
        while ws is not None and not stop["flag"] and time.time() < deadline:
            # شرط‌های پایان ضبط کامل (--full) سر هر تکرار
            # بررسی می‌شوند (همه مسیرهای continue حلقه از اینجا
            # می‌گذرند).
            if full_mode:
                _fr = _check_full_end()
                if _fr is not None:
                    full_end_reason = _fr
                    log(f"  *** پایان ضبط کامل (--full): {_fr} ***")
                    break
            # خط پیشرفت هر 5 ثانیه (سر هر تکرار حلقه بررسی
            # می‌شود؛ همه مسیرهای continue از اینجا می‌گذرند).
            _emit_progress_if_due()
            # دانلود PDFهای share pod (یک بار شروع می‌شود).
            _maybe_start_pdf_downloads()
            # برنامه‌ریزی/بازکردن/اتصال دوباره سگمنت‌ها سر
            # هر تکرار حلقه انجام می‌شود؛ وقتی کاری نیست، بلافاصله
            # برمی‌گردد و حلقه را کند نمی‌کند.
            _drive_segments()
            remaining = max(0.1, deadline - time.time())
            due = keepalive.due_in()
            try:
                opcode, payload = ws.recv_frame(
                    timeout=max(0.05, min(remaining,
                                          due if due is not None else 0.5,
                                          0.5)))
            except WSClosed as e:
                elapsed = round(time.time() - capture_t0, 3) if capture_t0 else 0
                cap.close_info = describe_close(
                    e, seconds_until_close=elapsed)
                log(f"سرور اتصال را بست بعد از {elapsed} ثانیه: "
                    f"code={e.code} reason={redact_text(e.reason)} — "
                    f"{cap.n_text} فریم متنی / {cap.n_binary} فریم باینری")
                if cap.close_info.get("suspect_parser_misalignment"):
                    log("  *** مشکوک به گم‌شدن همگام‌سازی parser: کد close "
                        "بیرون بازه معتبر است یا reason شبیه تکه JSON است "
                        "(نه بستن واقعی سرور) — اتصال دوباره انجام "
                        "می‌شود. ***")
                # اتصال دوباره از helper مشترک (تا سقف 3 بار؛
                # فقط وقتی سقف تمام شد ضبط تمام می‌شود).
                _rws, _routcome = _reconnect_control_after_close(
                    cap.close_info)
                if _rws is None:
                    break
                ws = _rws
                segment_states[0]["ws"] = ws
                continue
            except (socket.timeout, TimeoutError):
                # بدنه timeout هم محافظت شده است: send روی
                # سوکت مرده (در _drive_playback) اتصال دوباره
                # می‌شود، نه اینکه ضبط بمیرد.
                try:
                    _drive_playback()
                except (OSError, WSConnectionError, WSClosed) as e:
                    _rws, _routcome = _reconnect_control_after_close(
                        {"error": redact_text(str(e))})
                    if _rws is None:
                        break
                    ws = _rws
                    segment_states[0]["ws"] = ws
                    continue
                except Exception as e:
                    log(f"  خطا در drive بعد از timeout: "
                        f"{redact_text(str(e))} — ادامه می‌دهم")
                if keepalive.waited_for_success and not logged_ka_wait:
                    logged_ka_wait = True
                    log("  keep-alive: منتظر Connect.Success هستیم؛ اولین "
                        "@getStats تا رسیدن آن به تعویق افتاد.")
                if _keepalive_guarded():
                    _rws, _routcome = _reconnect_control_after_close(
                        {"error": "keepalive send failed"})
                    if _rws is None:
                        break
                    ws = _rws
                    segment_states[0]["ws"] = ws
                    continue
                _drive_media()
                continue
            except Exception as e:
                log(f"خطا در خواندن فریم: {redact_text(str(e))}")
                if isinstance(e, (OSError, WSConnectionError)):
                    _rws, _routcome = _reconnect_control_after_close(
                        {"error": redact_text(str(e))})
                    if _rws is not None:
                        ws = _rws
                        segment_states[0]["ws"] = ws
                        continue
                break
            if opcode == 1:
                cap.on_frame("text", payload)
                # بعد از accepted، Play را بزن؛ بعد از ایندکس،
                # استریم‌های مدیا را play کن؛ اگر ایندکس دیر کرد، یک بار لاگ کن.
                # این دنباله هم محافظت شده است (علت اصلی
                # پایان زودهنگام در اجرای mohasebat: استثنایی که از
                # همین‌جا فرار کرد و حلقه را کشت).
                try:
                    _drive_playback()
                except (OSError, WSConnectionError, WSClosed) as e:
                    _rws, _routcome = _reconnect_control_after_close(
                        {"error": redact_text(str(e))})
                    if _rws is None:
                        break
                    ws = _rws
                    segment_states[0]["ws"] = ws
                    continue
                except Exception as e:
                    log(f"  خطا در drive بعد از فریم متنی: "
                        f"{redact_text(str(e))} — ادامه می‌دهم")
                if cap.idle_timeout:
                    log("*** سرور منتظر handshake ماند و timeout داد "
                        "(WSFunc onError / idle Timeout) — یعنی handshake "
                        "ارسال نشده یا اشتباه بوده است. ***")
                if cap.connect_rejected is not None:
                    _cr = cap.connect_rejected
                    log(f"*** connect rejected: {_cr.get('code')} — "
                        f"{_cr.get('description')} — اتصال RTMP بسته شد؛ "
                        f"دیگر @getStats نمی‌فرستم و WS را می‌بندم. ***")
                    break
            elif opcode == 2:
                cap.on_frame("binary", payload)
            if _keepalive_guarded():
                _rws, _routcome = _reconnect_control_after_close(
                    {"error": "keepalive send failed"})
                if _rws is None:
                    break
                ws = _rws
                segment_states[0]["ws"] = ws
                continue
            # به اتصال مدیا هم گوش بده (round-robin با control)
            # و keep-alive آن را بفرست؛ باینری مدیا در Capture جدا
            # (media_cap) ثبت می‌شود. خطای مدیا حلقه را نمی‌کشد.
            _drive_media()
            if (cap.n_binary + cap.n_text) % 50 == 0 and (cap.n_binary + cap.n_text) > 0:
                _prog = (f"  تا اینجا: {cap.n_binary} فریم باینری "
                         f"({cap.bytes_binary} بایت) + {cap.n_text} فریم متنی")
                _mcap2 = media_state["cap"]
                if _mcap2 is not None:
                    _prog += (f" | مدیا: {_mcap2.n_binary} فریم باینری "
                              f"({_mcap2.bytes_binary} بایت) + "
                              f"{_mcap2.n_text} فریم متنی")
                log(_prog)
        if ws is not None:
            cap.getstats_sent = keepalive.sent
            cap.keepalive_first_after_success = keepalive.first_sent_after_success
            cap.keepalive_waited_for_success = keepalive.waited_for_success
    except Exception as e:
        log(f"خطا در ضبط: {redact_text(str(e))}")
    finally:
        # هندلر سیگنال اینجا برداشته نمی‌شود: ساخت MP4 بعد
        # از حلقه ضبط هم باید از terminate در امان باشد تا توقف،
        # فایل جزئی را واقعاً تحویل بدهد. در انتهای main برمی‌گردد.
        # اول reader threadهای سگمنت متوقف می‌شوند (قبل از
        # بستن سوکت/فایل) تا هیچ threadی روی cap بسته‌شده ننویسد.
        for _st in segment_states[1:]:
            try:
                _stop_segment_reader(_st)
            except Exception:
                pass
        try:
            ws.close()
        except Exception:
            pass
        # اتصال مدیا هم بسته می‌شود (اگر باز بود).
        try:
            if media_state["ws"] is not None:
                media_state["ws"].close()
        except Exception:
            pass
        # اتصال‌های سگمنت (به‌جز control که ws است) بسته
        # می‌شوند؛ cap همه سگمنت‌ها و epochها بسته می‌شوند تا
        # فایل‌های frames.bin کامل شوند و مرج بتواند آن‌ها را
        # بخواند. cap سگمنت 0 همان cap اتصال control است.
        for _st in segment_states[1:]:
            try:
                if _st.get("ws") is not None:
                    _st["ws"].close()
            except Exception:
                pass
            # cap جاری سگمنت + capهای epochهای بسته‌شده.
            if _st.get("cap") is not None:
                try:
                    _st["cap"].close()
                except Exception:
                    pass
            for _ec in (_st.get("epoch_caps") or []):
                try:
                    _ec.close()
                except Exception:
                    pass
        cap.close()
        if media_state["cap"] is not None:
            try:
                media_state["cap"].close()
            except Exception:
                pass
        # بستن لاگ سطح فریم.
        try:
            frame_log.close()
        except Exception:
            pass

    # دلیل پایان ضبط (در probe.json زیر capture.end_reason):
    # media_complete (اجرای قبلی، پایان اصلی --full) = مدیا به مدت ایندکس
    # رسید + 60 ثانیه مهلت فریم‌های دیررس؛ all_streams_stopped_idle =
    # همه استریم‌ها Play.Stop + 120 ثانیه بدون باینری (فقط وقتی مدیا
    # دست‌کم به 95٪ مدت کلاس رسیده باشد)؛ all_segments_done  =
    # همه سگمنت‌ها تمام شده‌اند (done یا dead) — پایان اصلی حالت
    # سگمنت وقتی دم کلاس سکوت است؛ duration_cap = رسیدن به
    # سقف مدت ایندکس + 300 ثانیه؛ fixed_seconds = مدت ثابت
    # --capture-seconds (حالت عادی، یا در --full وقتی ایندکس هرگز
    # نیامد)؛ interrupted = Ctrl+C؛ connection_closed = بستن اتصال /
    # تمام شدن اتصال دوباره.
    if full_mode:
        if full_end_reason:
            end_reason = full_end_reason
        elif stop["flag"]:
            end_reason = "interrupted"
        elif ended_by_close:
            end_reason = "connection_closed"
        elif (playback_driver.index_received
                and full_cap_deadline is not None
                and time.time() >= full_cap_deadline):
            end_reason = "duration_cap"
        elif not playback_driver.index_received:
            end_reason = "fixed_seconds"
        else:
            end_reason = "connection_closed"
    else:
        # توقف با Ctrl+C در حالت ثابت هم دلیلش "interrupted"
        # است، نه "fixed_seconds". اگر اتصال دوباره ناموفق
        # بود، دلیل «connection_closed» است (نه پایان عادی)، تا GUI
        # بتواند قطع اتصال را نشان بدهد.
        end_reason = ("connection_closed" if ended_by_close
                      else "interrupted" if stop["flag"]
                      else "fixed_seconds")

    summary = cap.summary()
    summary["end_reason"] = end_reason
    # توقف دستی صریح ثبت می‌شود تا app پیام صادقانه بدهد
    # («خودت متوقفش کردی») و حدس «لینک منقضی شده» نزند.
    summary["interrupted"] = bool(stop["flag"])
    summary["full_capture"] = bool(full_mode)
    # جزئیات تصمیم پایان --full (مدیا کجا بود وقتی تمام شد).
    if full_mode and _full_end_detail:
        summary["full_end_detail"] = dict(_full_end_detail)
    # خطاهای مسیر اتصال دوباره (اگر استثنایی فرار کرد).
    if reconnect_errors:
        summary["reconnect_error"] = list(reconnect_errors)
    # شمارش فریم‌های دریافتی بر اساس opcode (هر دو اتصال) و
    # نام فایل لاگ سطح فریم؛ اگر opcode=2 در هر دو اتصال صفر بود، سرور
    # روی این مسیر باینری نمی‌فرستد (نه اینکه کلاینت آن را گم کند).
    try:
        summary["frame_opcodes"] = frame_log.summary()
    except Exception:
        summary["frame_opcodes"] = {}
    try:
        summary["frame_log_file"] = os.path.basename(frame_log.path)
    except Exception:
        summary["frame_log_file"] = None
    # گزارش اتصال مدیا + شمارش باینری به‌ازای هر اتصال.
    _mcap_fin = media_state["cap"]
    media_summary = _mcap_fin.summary() if _mcap_fin is not None else {}
    if _mcap_fin is not None:
        media_connection_report.update({
            "handshake_accepted": _mcap_fin.handshake_accepted,
            "gateway_accepted": _mcap_fin.gateway_accepted,
            "connect_rejected": _mcap_fin.connect_rejected,
            "close_info": _mcap_fin.close_info,
            "text_frames": _mcap_fin.n_text,
            "binary_frames": _mcap_fin.n_binary,
            "binary_bytes": _mcap_fin.bytes_binary,
            "binary_by_ns": _mcap_fin.binary_by_ns,
            "playback": (media_state["driver"].summary()
                         if media_state["driver"] is not None else {}),
            "keepalive": media_summary.get("keepalive", {}),
        })
    summary["binary_by_connection"] = {
        "control": {"binary_frames": summary["binary_frames"],
                    "binary_bytes": summary["binary_bytes"],
                    "binary_by_ns": summary["binary_by_ns"],
                    "frames_file": summary["frames_file"]},
        "media": {"binary_frames": media_summary.get("binary_frames", 0),
                  "binary_bytes": media_summary.get("binary_bytes", 0),
                  "binary_by_ns": media_summary.get("binary_by_ns", {}),
                  "frames_file": media_summary.get("frames_file")},
    }
    # خلاصه اتصال مدیا و اتصال‌های دوباره هم زیر capture می‌روند
    # (در اجرای قبلی، capture.media_connection برابر null بود و خلاصه مدیا
    # فقط در خروجی ترمینال بود).
    summary["media_connection"] = media_connection_report
    summary["media_attempts"] = media_connection_report["attempts"]
    summary["reconnects"] = reconnects
    report["capture"] = summary
    report["media_connection"] = media_connection_report
    log("\n== خلاصه ضبط ==")
    log(f"دلیل پایان ضبط: {end_reason}"
        + (" (--full: ضبط کامل کلاس)" if full_mode else ""))
    log(f"فایل فریم‌های خام: {summary['frames_file']}")
    log(f"فایل پیام‌های متنی: {summary['text_file']}")
    _pb = summary.get("playback") or {}
    if _pb.get("sent_log_file"):
        log(f"فایل پیام‌های ارسالی playback: {_pb['sent_log_file']} "
            f"({_pb.get('sent_messages', 0)} پیام، JSON کامل هر پیام)")
    log(f"فریم باینری: {summary['binary_frames']} | "
        f"حجم باینری: {summary['binary_bytes']} بایت | "
        f"فریم متنی: {summary['text_frames']}")
    # خلاصه لاگ سطح فریم: اگر opcode=2 صفر بود، سرور باینری
    # نمی‌فرستد؛ اگر غیرصفر بود، فریم باینری به سوکت رسیده است.
    if summary.get("frame_log_file"):
        log(f"لاگ سطح فریم: {summary['frame_log_file']} | شمارش بر اساس "
            f"opcode: {summary.get('frame_opcodes')} (1=text، 2=binary)")
    _ka = summary.get("keepalive") or {}
    log(f"keep-alive: @getStats ارسالی: {_ka.get('getstats_sent', 0)} | "
        f"heartbeat دریافتی: {_ka.get('heartbeats_received', 0)} | "
        f"onResponder موفق: {_ka.get('onresponder_success_received', 0)} | "
        f"اولین @getStats بعد از Success بود؟ "
        f"{_ka.get('first_getstats_after_connect_success')}")
    if summary.get("close_info"):
        ci = summary["close_info"]
        log(f"سرور اتصال را بست بعد از {ci.get('seconds_until_close')} ثانیه: "
            f"code={ci.get('code')} reason={ci.get('reason')}")
        if ci.get("suspect_parser_misalignment"):
            log("  *** بستن مشکوک به گم‌شدن همگام‌سازی parser است (کد "
                "بیرون بازه معتبر یا reason شبیه تکه JSON) — نه بستن "
                "واقعی سرور. ***")
    if summary.get("reconnects"):
        log("اتصال دوباره وسط ضبط: " + "; ".join(
            f"{_r.get('connection')} #{_r.get('reconnect_attempt')}: "
            f"{'موفق' if _r.get('reconnected') else 'ناموفق'} "
            f"({_r.get('outcome')})"
            for _r in summary["reconnects"]))
    for _summ in summary.get("text_frame_summaries") or []:
        log(f"فریم متنی (فقط نام فیلدها): {_summ.get('preview')} | "
            f"اندازه: {_summ.get('size_bytes')} بایت")
    if summary.get("handshake_accepted"):
        log("*** handshake accepted — سرور connect را پذیرفت "
            "(NetConnection.Connect.Success) — پیام‌های بعدی کلاینت "
            "(بعد از connect) هنوز لازم‌اند. ***")
    if summary.get("connect_rejected"):
        _cr = summary["connect_rejected"]
        log(f"*** connect rejected: {_cr.get('code')} — "
            f"{_cr.get('description')} — ضبط همان‌جا متوقف شد "
            f"(بعد از {_cr.get('seconds_after_start')} ثانیه) و دیگر "
            f"@getStats فرستاده نشد. ***")
    if summary.get("gateway_accepted"):
        log("*** gateway accepted — سرور onCommand با command=\"accepted\" "
            "فرستاد؛ یعنی ثبت در جلسه انجام شد و حالا عملیات استریم "
            "پذیرفته می‌شود. ***")
    if summary.get("first_binary_layout"):
        _bl = summary["first_binary_layout"]
        log(f"چیدمان اولین فریم باینری: type={_bl.get('type')} | "
            f"timestamp={_bl.get('timestamp_ms')} ms | "
            f"nsId={_bl.get('ns_id')}")
    if report.get("capture_attempts"):
        log("تلاش‌های اتصال capture: " + ", ".join(
            f"#{a.get('attempt')}:{a.get('outcome')}"
            for a in report["capture_attempts"]))
    _pb = summary.get("playback") or {}
    if _pb:
        log(f"playback: stage={_pb.get('stage')} | "
            f"index_received={_pb.get('index_received')} | "
            f"index_duration={_pb.get('index_duration_seconds')} ثانیه | "
            f"index_streams={_pb.get('index_streams')} | "
            f"media_played={_pb.get('media_played')} | "
            f"unpause={_pb.get('unpause')}")
    # خلاصه اتصال مدیا (اگر باز شد): نتیجه، فریم‌های باینری
    # به‌ازای هر اتصال، و playback روی مدیا.
    _mc = report.get("media_connection") or {}
    if _mc.get("enabled"):
        log(f"اتصال مدیا: attempted={_mc.get('attempted')} | "
            f"outcome={_mc.get('outcome')} | مسیر: "
            f"{_mc.get('ws_via') or '-'} | handshake: "
            f"{_mc.get('handshake_accepted')} | gateway: "
            f"{_mc.get('gateway_accepted')} | ticket: "
            f"{_mc.get('ticket_source') or '-'} | فریم باینری: "
            f"{_mc.get('binary_frames', 0)} "
            f"({_mc.get('binary_bytes', 0)} بایت) | فریم متنی: "
            f"{_mc.get('text_frames', 0)}")
        if _mc.get("attempts"):
            log("تلاش‌های اتصال مدیا: " + ", ".join(
                f"#{_a.get('attempt')}:{_a.get('ticket_strategy') or '?'}:"
                f"{_a.get('outcome')}"
                for _a in _mc["attempts"]))
        _mpb = (_mc.get("playback") or {})
        if _mpb:
            log(f"playback (مدیا): stage={_mpb.get('stage')} | "
                f"media_played={_mpb.get('media_played')} | "
                f"unpause={_mpb.get('unpause')}")
        if _mc.get("binary_by_ns"):
            log(f"فریم باینری مدیا به‌ازای هر nsId: {_mc['binary_by_ns']}")
        if _mc.get("close_info"):
            _mci = _mc["close_info"]
            log(f"سرور اتصال مدیا را بست بعد از "
                f"{_mci.get('seconds_until_close')} ثانیه: "
                f"code={_mci.get('code')} reason={_mci.get('reason')}")
    if summary.get("binary_by_connection"):
        _bbc = summary["binary_by_connection"]
        log(f"فریم باینری به‌ازای هر اتصال: control="
            f"{_bbc['control']['binary_frames']} "
            f"({_bbc['control']['binary_bytes']} بایت) | media="
            f"{_bbc['media']['binary_frames']} "
            f"({_bbc['media']['binary_bytes']} بایت)")
    if summary.get("binary_by_ns"):
        log(f"فریم باینری به‌ازای هر nsId: {summary['binary_by_ns']}")
    if summary.get("binary_types"):
        log(f"فریم باینری به‌ازای هر type: {summary['binary_types']} "
            f"(3=audio، 4=video، 1=fragment)")
    if summary.get("idle_timeout"):
        log("*** سرور منتظر handshake ماند و timeout داد "
            "(WSFunc onError / idle Timeout) — handshake ارسال نشده یا "
            "اشتباه بوده است. ***")
    if summary["first_binary_16_hex"]:
        log(f"۱۶ بایت اول اولین فریم باینری (hex): {summary['first_binary_16_hex']}")

    # خط زمانی اسلایدها همین حالا (قبل از مرج و ساخت MP4)
    # یک بار نوشته می‌شود: اگر فرایند وسط ساخت کشته شود
    # (خاتمه اجباری)، slides.json روی دیسک می‌ماند و بازسازی
    # بعدی (--rebuild) خط زمانی و صفحه‌ها را دارد؛ در اجرای
    # piwwwm3lmxbq هیچ slides.json/probe.jsonای نوشته نشده بود
    # چون هر دو فقط در انتهای main نوشته می‌شدند. نوشتن نهایی در
    # انتها همین فایل را با داده کامل بازنویسی می‌کند.
    try:
        _early_slides = build_slides_data(
            playback_driver,
            data_streams_enabled=not args.no_data_streams)
        with open(stem + ".slides.json", "w", encoding="utf-8") as _f:
            json.dump(_early_slides, _f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    if stop["flag"]:
        log("*** توقف درخواست شد — ضبط تمام است و حالا فایل نهایی "
            "از همان مقداری که دانلود شده ساخته می‌شود؛ این مرحله "
            "ممکن است چند دقیقه طول بکشد و توقف دوباره نادیده "
            "گرفته می‌شود تا فایل کامل ساخته شود. ***")

    # گزارش سگمنت‌ها + مرج (قبل از بازسازی): اگر حالت
    # سگمنت فعال بود و برنامه ساخته شد، فریم‌های همه سگمنت‌ها
    # (همه epochها) بر اساس timestamp مطلق در یک frames.bin
    # ادغام می‌شوند و بازسازی روی همان فایل ادغام‌شده انجام
    # می‌شود — خط لوله موجود (اجرای قبلی → FLV → اجرای قبلی mux) بدون تغییر.
    merged_stream_info = None
    merge_stats = None
    merged_frames_path = None
    if seg_cfg["mode"] and seg_cfg.get("planned"):
        _seg_rows = []
        _all_sources = []
        _tot_frames = 0
        _tot_bytes = 0
        _wall = None
        if capture_t0:
            _wall = max(0.0, time.time() - capture_t0)
        for _st in segment_states:
            _drv = _st.get("driver")
            _caps = ([_st.get("cap")]
                     + list(_st.get("epoch_caps") or []))
            _caps = [_c for _c in _caps if _c is not None]
            _sf = sum(_c.n_binary for _c in _caps)
            _sb = sum(_c.bytes_binary for _c in _caps)
            _tot_frames += _sf
            _tot_bytes += _sb
            _pos, _cov, _ivs = _segment_state_coverage(_st)
            _all_sources.extend(_segment_epochs_sources(_st))
            _seg_rows.append({
                "index": _st["index"],
                "label": _st.get("label"),
                "start_s": _st.get("start_s"),
                "end_s": _st.get("end_s"),
                "attempted": bool(_st.get("attempted")),
                "gateway_accepted": bool(_st.get("gateway_accepted")),
                "done": bool(_st.get("done")),
                "dead": bool(_st.get("dead")),
                # وضعیت سلامت سگمنت (برای عیب‌یابی قفل‌شدن
                # پیشرفت): live = اتصال باز است و می‌خواند؛ retrying =
                # باز نشده و در انتظار تلاش دوباره است؛ done_reason و
                # position_clamps (تعداد بریدگی‌های سقف دیواری).
                "live": bool(_st.get("ws") is not None),
                "retrying": bool(
                    not _st.get("dead") and not _st.get("done")
                    and _st.get("ws") is None
                    and _st.get("attempted")),
                "open_attempts": _st.get("open_attempts", 0),
                "done_reason": _st.get("done_reason"),
                "done_kind": _st.get("done_kind"),
                "position_clamps": _st.get("position_clamps", 0),
                "reconnects": _st.get("reconnects", 0),
                # مرگ خاموش: تعداد، و مدت سکوت آخرین مرگ.
                "stalls": _st.get("stalls", 0),
                "last_stall_silent_s": _st.get("last_stall_silent_s"),
                # اتصال دوباره‌های سکوت مدیا.
                "media_silence_reconnects": _st.get(
                    "media_silence_reconnects", 0),
                "handover_attempts": _st.get(
                    "handover_attempts", []),
                "handover_pending": bool(
                    _st.get("handover_pending")),
                "missing_ranges": _st.get("missing_ranges", []),
                "attempts": _st.get("attempts", 0),
                "binary_frames": _sf,
                "binary_bytes": _sb,
                "covered_seconds": round(_cov, 3),
                "plays": ([m.get("streamName")
                           for m in (_drv.media_played or [])]
                          if _drv is not None else []),
                "start_rejected_streams":
                    sorted(_drv.start_rejected_streams)
                    if _drv is not None else [],
                "tail_probe": (
                    {"names": [_c.get("streamName")
                               for _c in _drv.tail_probe_streams],
                     "results": dict(_drv.tail_probe_results)}
                    if _drv is not None else None),
                "frames_files": [
                    os.path.basename(_c.frames_path) for _c in _caps],
            })
        _agg_ivs = []
        for _st in segment_states:
            _p, _cov, _ivs = _segment_state_coverage(_st)
            _agg_ivs.extend(_ivs)
        _agg_covered = union_covered_seconds(_agg_ivs)
        _agg_speed = (round(_agg_covered / _wall, 3)
                      if _wall and _wall > 0 else None)
        # کامل‌بودن صادقانه: گمشده فقط داخل مدیای واقعی
        # شناخته‌شده شمرده می‌شود، نه دم خالی ایندکس.
        # انتهای مدیای واقعاً دریافت‌شده از پوشش سگمنت‌ها
        # (موقعیت سگمنت خالی دم شروع پنجره‌اش است و نباید
        # انتهای مدیا حساب شود).
        _known_end = None
        for _st in segment_states:
            for _a_k, _b_k in _segment_state_coverage(_st)[2]:
                if _known_end is None or _b_k > _known_end:
                    _known_end = _b_k
        _av_streams = [x for x in (playback_driver.index_streams or [])
                       if _is_av_stream(x or {})]
        _ranges_k = playback_driver.stream_ranges or {}
        _tail_probe_agg = {"names": [], "results": {}}
        for _row in _seg_rows:
            _tp = _row.get("tail_probe") or {}
            for _nm in (_tp.get("names") or []):
                if _nm not in _tail_probe_agg["names"]:
                    _tail_probe_agg["names"].append(_nm)
            _tail_probe_agg["results"].update(
                _tp.get("results") or {})
        segment_report["tail_probe"] = _tail_probe_agg
        _exclude = []
        for _row in _seg_rows:
            if _row.get("done_kind") == "empty_window":
                _exclude.append([_row.get("start_s") or 0.0,
                                 _row.get("end_s") or 0.0])
        if _av_streams:
            try:
                _first_start = min(
                    float(x.get("startTime") or 0) / 1000.0
                    for x in _av_streams)
                if _first_start > 0:
                    _exclude.append([0.0, _first_start])
            except Exception:
                pass
        # بازه‌های صدای cameraVoip از ایندکس، تا سکوت
        # واقعی ضبط «دانلود نشد» حساب نشود.
        _audio_ranges = audio_ranges_with_unknown(
            playback_driver.index_streams, _ranges_k,
            playback_driver.index_duration)
        _completeness = completeness_report(
            _agg_ivs,
            index_duration=playback_driver.index_duration,
            known_media_end=_known_end,
            exclude_ranges=_exclude,
            audio_ranges=_audio_ranges or None,
            tail_probe=(_tail_probe_agg
                        if _tail_probe_agg["names"] else None))
        segment_report["completeness"] = _completeness
        segment_report["handover_attempts"] = [
            {"segment": _row["index"], **_att}
            for _row in _seg_rows
            for _att in (_row.get("handover_attempts") or [])]
        if _completeness.get("line"):
            log("  کامل‌بودن دانلود: " + _completeness["line"])
        if (_completeness.get("genuine_silence_seconds") or 0) > \
                SEGMENT_HANDOVER_TOLERANCE_SECONDS:
            log("  توجه: حدود %.1f دقیقه از کلاس اصلاً استریم صدا "
                "ندارد (سکوت خود ضبط) و دانلودنشده حساب نمی‌شود."
                % (_completeness["genuine_silence_seconds"] / 60.0))
        segment_report.update({
            "segments": _seg_rows,
            "total_binary_frames": _tot_frames,
            "total_binary_bytes": _tot_bytes,
            "aggregate_covered_seconds": round(_agg_covered, 3),
            "aggregate_speed_factor": _agg_speed,
            "capture_wall_seconds": (round(_wall, 3)
                                     if _wall is not None else None),
        })
        if _tot_frames > 0:
            merged_frames_path = stem + ".merged.frames.bin"
            try:
                merged_stream_info, merge_stats = merge_segment_frames(
                    _all_sources, merged_frames_path,
                    index_duration=playback_driver.index_duration)
                segment_report["merge"] = merge_stats
                log("\n== مرج سگمنت‌ها  ==")
                log(f"فریم‌های خوانده‌شده: "
                    f"{merge_stats.get('frames_read')} | یکتا: "
                    f"{merge_stats.get('unique_frames')} | تکراری "
                    f"حذف‌شده: {merge_stats.get('dupes_removed')} | "
                    f"بیرون‌پنجره دورریخته‌شده: "
                    f"{merge_stats.get('frames_out_of_window')} | "
                    f"پرکنندهٔ شکاف: "
                    f"{merge_stats.get('hole_fillers_kept')} | "
                    f"پوشش تایم‌لاین: "
                    f"{merge_stats.get('covered_seconds')} ثانیه | "
                    f"گاف‌های بیش از 200 میلی‌ثانیه: "
                    f"{merge_stats.get('gaps_over_200ms')}")
                log(f"سرعت تجمیعی دانلود: "
                    f"{_agg_speed}x (مدیای یکتا {_agg_covered:.1f} "
                    f"ثانیه در {_wall:.0f} ثانیه دیواری)")
            except Exception as e:
                log(f"*** مرج سگمنت‌ها ناموفق بود: "
                    f"{redact_text(str(e))} — بازسازی روی فریم‌های "
                    f"اتصال control ادامه می‌دهد. ***")
                merged_stream_info = None
                merge_stats = None
                merged_frames_path = None
        summary["segments_n"] = seg_cfg["n"]
        summary["segment_mode"] = True
        summary["segment_report"] = segment_report
        log(f"حالت دانلود: موازی {seg_cfg['n']} سگمنت "
            f"(سرعت تجمیعی {_agg_speed}x)")
        for _row in _seg_rows:
            log(f"  سگمنت {_row['index']}: "
                f"{_row['binary_frames']} فریم باینری / "
                f"{_row['binary_bytes']} بایت / "
                f"پوشش {_row['covered_seconds']} ثانیه"
                + (" | تمام شد" if _row["done"] else "")
                + (" | مرده" if _row["dead"] else "")
                + (f" | شروع ردشده: "
                   f"{','.join(_row['start_rejected_streams'])}"
                   if _row["start_rejected_streams"] else ""))
    else:
        summary["segments_n"] = segments_n
        summary["segment_mode"] = bool(seg_cfg["mode"])
        summary["segment_report"] = segment_report

    # بازسازی به‌ازای هر اتصالی که فریم باینری دارد: control
    # مثل قبل به <stem>.flv/.mp4، مدیا به <stem>.media.flv/.mp4؛
    # نتیجه اصلی در report["reconstruction"] و نتیجه مدیا (اگر بود)
    # در report["reconstruction_media"] می‌رود.
    _recon_sources = []
    if merged_frames_path is not None and merge_stats is not None:
        # بازسازی روی فایل ادغام‌شده (همه سگمنت‌ها) انجام
        # می‌شود؛ stream_info کانونی از مرج می‌آید.
        _recon_sources.append(("control", merged_frames_path,
                               stem + ".flv", stem + ".mp4"))
    elif summary["binary_frames"] > 0:
        _recon_sources.append(("control", summary["frames_file"],
                               stem + ".flv", stem + ".mp4"))
    _mbc = summary.get("binary_by_connection", {}).get("media") or {}
    if _mbc.get("binary_frames", 0) > 0 and _mbc.get("frames_file"):
        _recon_sources.append(("media", _mbc["frames_file"],
                               stem + ".media.flv", stem + ".media.mp4"))
    # دانلود PDFها را تمام کن و خط زمانی محتوای فعال +
    # تصویرهای اسلاید را بساز (قبل از بازسازی MP4).
    _pdf_results = {}
    _pdf_thread = _pdf_dl.get("thread")
    if isinstance(_pdf_thread, PdfDownloadThread):
        _pdf_thread.stop()
        # دانلود سند بزرگ با تلاش دوباره ممکن است از ۱۸۰
        # ثانیه بگذرد؛ سقف انتظار بیشتر است تا فایل سالمِ در راه
        # جا نماند (thread daemon است و ضبط تمام شده).
        _pdf_thread.join(timeout=600)
        if _pdf_thread.is_alive():
            log("  دانلود سندهای share pod هنوز تمام نشده بود و "
                "ساخت فایل بدون نتیجهٔ کامل آن ادامه می‌یابد.")
        _pdf_results = dict(_pdf_thread.results or {})
        _n_ok = sum(1 for _r in _pdf_results.values() if _r.get("ok"))
        log(f"دانلود PDFهای share pod تمام شد: {_n_ok} از "
            f"{len(_pdf_results)} سند دانلود شد.")
    merge_driver_slide_data(
        playback_driver,
        [_st.get("driver") for _st in segment_states[1:]]
        if seg_cfg.get("planned") else [])
    _slides_early = build_slides_data(
        playback_driver,
        data_streams_enabled=not args.no_data_streams)
    _active_timeline, _timeline_notes = build_active_content_timeline(
        _slides_early.get("segments") or [],
        _slides_early.get("slide_changes") or [],
        total_seconds=None,
        activations=_slides_early.get("activations") or [])
    _pdf_by_ctid = {}
    for _k, _r in _pdf_results.items():
        if isinstance(_r, dict) and _r.get("ct_id") is not None:
            _pdf_by_ctid[_r["ct_id"]] = _r
    _image_segments, _slide_render_report = build_slide_image_segments(
        _active_timeline, _pdf_by_ctid, stem + ".slides")
    _slide_render_report["timeline_notes"] = _timeline_notes
    _slide_render_report["pdf_downloads"] = [
        {"name": _r.get("name"), "ct_id": _r.get("ct_id"),
         "bytes": _r.get("bytes", 0), "pages": _r.get("pages", 0),
         "ok": bool(_r.get("ok")), "error": _r.get("error"),
         "via": _r.get("via"),
         "attempts": _r.get("attempts") or [],
         "content_length": _r.get("content_length"),
         "valid": bool(_r.get("valid")),
         "download_url_missing": bool(
             _r.get("download_url_missing")),
         "event_keys": _r.get("event_keys"),
         "document_fields": _r.get("document_fields")}
        for _r in _pdf_results.values()]
    if _image_segments:
        _n_dl_ok = sum(1 for _d in
                       _slide_render_report.get("pdf_downloads", [])
                       if _d.get("ok"))
        log(f"اسلایدها رندر شدند: {len(_image_segments)} بازه تصویری "
            f"از {_n_dl_ok} سند دانلودشده.")
    for _nt in _timeline_notes:
        log(f"  خط زمانی محتوا: {_nt}")
    # فاز دانلود تمام شد: نوار دانلود ۱۰۰٪ (کامل‌بودن در
    # پیام نهایی گفته می‌شود).
    _seg_done_n = sum(1 for _st in segment_states
                      if _st.get("done") or _st.get("dead")) \
        if seg_cfg.get("planned") else None
    emit_download_complete(
        segments_done=_seg_done_n,
        segments_total=(len(segment_states)
                        if seg_cfg.get("planned") else None))
    if not _recon_sources:
        log("هیچ فریم باینری‌ای نرسید؛ یعنی handshake کامل نشده یا سرور "
            "بدون handshake درست، استریم نمی‌فرستد.")
    else:
        log("\n== مرحله ۵: تلاش برای بازسازی MP4 (ابتکاری) ==")
        for _rlabel, _rframes, flv_path, mp4_path in _recon_sources:
            _tag = "" if _rlabel == "control" else " (اتصال مدیا)"
            log(f"بازسازی{_tag}: از {_rframes}")
            # اطلاعات استریم + رویدادهای اسلاید از درایور
            # همان اتصال، تا فایل نهایی muxed (اسلاید + صدا) و با
            # پرکردن سیاه ساخته شود.
            _drv = (playback_driver if _rlabel == "control"
                    else media_state.get("driver"))
            _timeline_total = None
            if summary.get("end_reason") in (
                    "all_segments_done", "media_complete",
                    "all_streams_stopped_idle", "duration_cap"):
                _timeline_total = playback_driver.index_duration
            rec = try_reconstruct(
                _rframes, flv_path, mp4_path,
                stream_info=(merged_stream_info
                             if (_rlabel == "control"
                                 and merged_stream_info is not None)
                             else _ns_stream_info(_drv)),
                slide_event_streams=(
                    sorted(_drv.slide_event_streams) if _drv else []),
                slide_event_count=(
                    _drv.slide_event_count if _drv else 0),
                slide_image_segments=_image_segments,
                timeline_total_seconds=_timeline_total,
                completeness=(segment_report.get("completeness")
                              if _rlabel == "control" else None),
                slide_render_failed=_slide_render_report.get(
                    "failed"),
                page_event_times=[
                    _c.get("time_s") for _c in
                    (_slides_early.get("slide_changes") or [])
                    if isinstance(_c, dict)])
            if _rlabel == "control":
                report["reconstruction"] = rec
            else:
                report["reconstruction_media"] = rec
            log(f"روش بازسازی: {rec.get('method', '-')}")
            log(f"فایل FLV: {flv_path} ({rec.get('flv_bytes', 0)} بایت)")
            for _s in rec.get("streams") or []:
                _stream_outcome = (
                    "MP4: %s (%s بایت)" % (
                        _s.get("mp4_path"), _s.get("mp4_bytes", 0))
                    if _s.get("ok")
                    else "encode تشخیصی جداگانه انجام نشد (فقط "
                         "probe؛ encode نهایی یک بار است)"
                    if _s.get("probe_only")
                    else "MP4 نشد: %s" % (_s.get("reason") or ""))
                log(f"  استریم {_s.get('ns_id')}: {_s.get('frames')} فریم "
                    f"({_s.get('frames_kept')} نگه‌داشته‌شده) -> "
                    f"{_s.get('flv_path')} ({_s.get('flv_bytes', 0)} بایت) -> "
                    f"{_stream_outcome}")
            if rec.get("fragment_note"):
                log(f"  توجه: {rec['fragment_note']}")
            if rec.get("ffprobe"):
                log(f"ffprobe: {rec['ffprobe']}")
            # خط‌های نتیجه‌ی نهایی به زبان ساده (برای لاگ
            # ترمینال و GUI): چه ساخته شد، چه نشد، و فایل‌های جزئی کجا هستند.
            if rec.get("ok"):
                if rec.get("mp4_kind") == "muxed" \
                        and not rec.get("no_slides_video") \
                        and not rec.get("video_undecodable") \
                        and not rec.get("video_no_frames"):
                    log(f"موفق{_tag}: فایل نهایی (اسلاید + صدا) ساخته شد: "
                        f"{mp4_path} ({rec.get('mp4_bytes', 0)} بایت) — "
                        f"ویدیو از {rec.get('video_ns_ids')} + صدا از "
                        f"{rec.get('audio_ns_ids')} — مدت: "
                        f"{rec.get('duration_seconds')} ثانیه")
                elif rec.get("mp4_kind") == "muxed":
                    if rec.get("no_slides_video"):
                        if rec.get("slide_images", {}).get("rendered"):
                            _si = rec["slide_images"]
                            log(f"موفق{_tag}: فایل نهایی ساخته شد: "
                                f"{mp4_path} "
                                f"({rec.get('mp4_bytes', 0)} بایت) — "
                                f"ویدیوی اسکرین‌شیر نیست، ولی "
                                f"{_si.get('count', 0)} بازه اسلاید PDF "
                                f"در ویدیو رندر شد؛ مدت: "
                                f"{rec.get('duration_seconds')} ثانیه")
                        else:
                            log(f"موفق{_tag}: فایل نهایی ساخته شد: {mp4_path} "
                                f"({rec.get('mp4_bytes', 0)} بایت) — ولی "
                                f"{rec.get('slide_message')} ویدیوی آن سراسر "
                                f"سیاه است و فقط صدا دارد؛ مدت: "
                                f"{rec.get('duration_seconds')} ثانیه")
                    elif rec.get("video_undecodable"):
                        log(f"موفق{_tag} (جزئی): فایل نهایی ساخته شد: "
                            f"{mp4_path} ({rec.get('mp4_bytes', 0)} بایت) — "
                            f"ویدیوی اسلاید قابل تبدیل نبود، پس ویدیو سراسر "
                            f"سیاه است و فقط صدا دارد؛ مدت: "
                            f"{rec.get('duration_seconds')} ثانیه")
                    else:
                        log(f"موفق{_tag} (جزئی): فایل نهایی ساخته شد: "
                            f"{mp4_path} ({rec.get('mp4_bytes', 0)} بایت) — "
                            f"استریم اسکرین‌شیر در ایندکس هست ولی هیچ فریم "
                            f"باینری‌ای از آن نرسید؛ ویدیو سراسر سیاه است؛ "
                            f"مدت: {rec.get('duration_seconds')} ثانیه")
                elif rec.get("mp4_kind") == "audio-only":
                    log(f"موفق{_tag} (جزئی): فقط صدا ذخیره شد: {mp4_path} "
                        f"({rec.get('mp4_bytes', 0)} بایت) — ویدیوی اسلاید "
                        f"قابل تبدیل به MP4 نبود؛ مدت صدا: "
                        f"{rec.get('duration_seconds')} ثانیه")
                else:
                    log(f"موفق{_tag} (جزئی): MP4 ساخته شد: {mp4_path} "
                        f"({rec.get('mp4_bytes', 0)} بایت) — نوع: "
                        f"{rec.get('mp4_kind')} — حالت: "
                        f"{rec.get('ffmpeg_mode')}")
                if rec.get("video_codec_note"):
                    log(f"  توجه{_tag}: {rec['video_codec_note']}")
            else:
                log(f"بازسازی MP4 موفق نشد{_tag}: "
                    f"{rec.get('reason', 'نامشخص')}")
                if rec.get("video_codec_note"):
                    log(f"  توجه{_tag}: {rec['video_codec_note']}")
                if rec.get("ffmpeg_copy_stderr"):
                    log(f"خطای ffmpeg (copy): {rec['ffmpeg_copy_stderr']}")
                if rec.get("ffmpeg_reencode_stderr"):
                    log(f"خطای ffmpeg (re-encode): {rec['ffmpeg_reencode_stderr']}")
                log("فایل‌های خام (.frames.bin و .flv) نگه داشته شده‌اند تا "
                    "بعد از مشخص شدن فرمت فریم‌ها دوباره بازسازی شوند.")

    # خط زمانی اسلایدها: همیشه نوشته می‌شود، حتی اگر ضبط
    # اصلاً شروع نشده باشد (در آن صورت slide_changes خالی است و
    # note علت را می‌گوید). درایور control منبع است (استریم‌های
    # داده فقط روی آن play می‌شوند)؛ اتصال مدیا داده اسلاید ندارد.
    # خط زمانی نهایی با مدت واقعی کلاس (از بازسازی) تا بازه
    # آخر هم پایان داشته باشد.
    _rec_total = None
    try:
        _rec_total = (report.get("reconstruction") or {}).get(
            "total_seconds")
    except Exception:
        _rec_total = None
    if _rec_total:
        try:
            _active_timeline, _timeline_notes = \
                build_active_content_timeline(
                    _slides_early.get("segments") or [],
                    _slides_early.get("slide_changes") or [],
                    total_seconds=_rec_total,
                    activations=_slides_early.get("activations")
                    or [])
            _slide_render_report["timeline_notes"] = _timeline_notes
        except Exception:
            pass
    _slides_path, _slides_data = write_slides_file(
        playback_driver, stem,
        data_streams_enabled=not args.no_data_streams,
        pdf_report=_slide_render_report,
        active_timeline={"intervals": _active_timeline,
                         "notes": _timeline_notes})
    _slides_counts = _slides_data.get("counts") or {}
    summary["slides"] = {
        "file": os.path.basename(_slides_path),
        "slide_changes": _slides_counts.get("slide_changes", 0),
        "slide_events_seen": _slides_counts.get("slide_events_seen", 0),
        "data_streams_played":
            _slides_counts.get("data_streams_played", 0),
        "document": _slides_data.get("document"),
        "note": _slides_data.get("note"),
        # گزارش رندر اسلاید برای GUI/CLI.
        "pdf_downloaded": sum(
            1 for _d in _slide_render_report.get("pdf_downloads", [])
            if _d.get("ok")),
        "pdf_total": len(_slide_render_report.get("pdf_downloads", [])),
        "slides_rendered": _slide_render_report.get("image_segments", 0),
        "slide_render_failed": _slide_render_report.get("failed", []),
        "active_timeline_notes": _timeline_notes}
    report["slides"] = summary["slides"]
    if _slides_counts.get("slide_changes", 0) > 0:
        log(f"خط زمانی اسلایدها: {os.path.basename(_slides_path)} — "
            f"{_slides_counts['slide_changes']} تغییر اسلاید "
            f"(صفحه {_slides_data['slide_changes'][0]['page']} تا "
            f"{_slides_data['slide_changes'][-1]['page']}) + "
            f"{len(_slides_data.get('segments') or [])} سگمنت محتوا")
    else:
        log(f"خط زمانی اسلایدها: {os.path.basename(_slides_path)} — "
            f"هیچ تغییر اسلایدی نرسید"
            f" ({_slides_data.get('note') or '—'})")

    if ((report.get("reconstruction") or {}).get("ok")
            or (report.get("reconstruction_media") or {}).get("ok")):
        emit_build_progress(100.0, stage="build", done=True)
    with open(stem + ".probe.json", "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    log(f"\nگزارش کامل ذخیره شد: {stem}.probe.json")
    # رد شدن connect یک نتیجه تشخیصی تمیز است، نه کرش —
    # کد خروج 3 تا در اسکریپت‌ها از «ضبط موفق» (0) و «ticket پیدا
    # نشد» (2) جدا باشد.
    # پاک‌سازی فایل‌های موقت (بعد از نوشتن probe.json؛ قبل
    # از خروج — روی همه مسیرهای خروج: موفق، توقف، خطا). وقتی از
    # app.py اجرا می‌شود، app.py پرچم --keep-intermediates را
    # می‌دهد تا probe.json برای خواندن خلاصه بماند و خودش بعد از
    # خواندن، پاک‌سازی را انجام می‌دهد.
    _final_mp4s = []
    _main_rec = report.get("reconstruction") or {}
    _media_rec = report.get("reconstruction_media") or {}
    if _main_rec.get("ok") and _main_rec.get("mp4_path"):
        _final_mp4s.append(_main_rec["mp4_path"])
    elif _media_rec.get("ok") and _media_rec.get("mp4_path"):
        _final_mp4s.append(_media_rec["mp4_path"])
    _exit_code = 0
    if summary.get("connect_rejected"):
        log("خروج با کد 3: connect رد شد.")
        _exit_code = 3
    # اگر فاز اتصال capture در همه تلاش‌ها موفق نشد (سکوت /
    # بسته شدن / timeout)، ضبطی شروع نشده — این هم کد 3 است، نه 0
    # (در اجرای قبلی چنین اجرایی با 0 برمی‌گشت، در حالی که هیچ فریمی نگرفته بود).
    elif ws is None:
        log(f"خروج با کد 3: اتصال capture در "
            f"{len(capture_attempts)} تلاش برقرار نشد "
            f"({capture_connect_outcome}) — هیچ ضبطی انجام نشد.")
        _exit_code = 3
    # توقف با Ctrl+C (مثلاً دکمه توقف GUI): حلقه با stop flag
    # تمام شده و بازسازی MP4 از فریم‌های گرفته‌شده انجام شده است؛
    # کد خروج 130 (قرارداد SIGINT) تا فراخواننده بداند ضبط ناتمام
    # مانده ولی MP4 جزئی ساخته شده است.
    elif stop["flag"]:
        log("*** ضبط با Ctrl+C متوقف شد — MP4 از همان فریم‌هایی که "
            "تا اینجا گرفته شد بازسازی شد. ***")
        _exit_code = 130
    try:
        cleanup_intermediates(
            stem, final_mp4_paths=_final_mp4s,
            keep=bool(args.keep_intermediates), log_fn=log)
    except Exception:
        pass
    # هندلرهای سیگنال در انتها برمی‌گردند (تا ساخت MP4 از
    # terminate در امان باشد).
    try:
        signal.signal(signal.SIGINT, old_handler)
        signal.signal(signal.SIGTERM, old_term_handler)
    except Exception:
        pass
    return _exit_code


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except BaseException as _e:  # Persian error, never traceback dialog
        try:
            log(f"خطا: {_e} — دانلود کامل نشد؛ لینک تازه بگیر و دوباره تلاش کن.")
        except Exception:
            pass
        sys.exit(1)


