#!/usr/bin/env python3
"""Copy only the LibreOffice subset needed for headless PPTX->PDF.

Conservative denylist approach: keep program/ (soffice + core DLLs +
filter DLLs + .rdb registries) and share/registry, share/config,
share/filter; drop help, gallery, templates, dictionaries, autocorrect,
autotext, other-module extras, debug symbols, SDK/python extras.
Stripping LibreOffice is fragile — the CI smoke test converts a real
PPTX with the stripped tree and fails the build if it breaks.
Usage: strip-libreoffice.py <LibreOffice install dir> <output dir>
"""
import os, shutil, sys

DROP_DIRS = {
    "help", "gallery", "template", "dict", "autocorrect", "autotext",
    "wordbook", "psprint", "xdg", "sdk", "debug", "test", "tests",
    "share\\help", "share\\gallery", "share\\template", "share\\dict",
    "share\\autocorrect", "share\\autotext", "share\\wordbook",
}
DROP_SUFFIX = (".pdb", ".lib", ".exp", ".ilk")
DROP_FILES = {"unopkg.exe", "unopkg.bin", "qstart.exe", "testtool.exe"}

def main(src, dst):
    if os.path.exists(dst):
        shutil.rmtree(dst)
    kept = dropped = 0
    for root, dirs, files in os.walk(src):
        rel = os.path.relpath(root, src)
        dirs[:] = [d for d in dirs
                   if d.lower() not in DROP_DIRS
                   and os.path.join(rel, d).lower() not in DROP_DIRS]
        for f in files:
            low = f.lower()
            if low.endswith(DROP_SUFFIX) or low in DROP_FILES:
                dropped += 1
                continue
            # Non-Impress module UI resource dirs under share/config
            # are kept: removing them has broken headless conversion
            # in the past; size saving is small vs. the risk.
            s = os.path.join(root, f)
            d = os.path.join(dst, rel, f)
            os.makedirs(os.path.dirname(d), exist_ok=True)
            shutil.copy2(s, d)
            kept += 1
    total = sum(os.path.getsize(os.path.join(r, f))
                for r, _, fs in os.walk(dst) for f in fs)
    print(f"kept={kept} dropped={dropped} size_mb={total/1e6:.0f}")
    soffice = os.path.join(dst, "program", "soffice.exe")
    if not os.path.isfile(soffice):
        print("ERROR: soffice.exe missing after strip", file=sys.stderr)
        return 1
    return 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2]))
