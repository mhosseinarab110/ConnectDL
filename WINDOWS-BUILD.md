# ConnectDL Windows build (0.1.0)

Single `ConnectDL-v0.1.0.exe` for an empty Windows: Python, PyQt6, ffmpeg,
ffprobe, PyMuPDF (PDF rendering — replaces poppler). Nothing to
install. LibreOffice is NOT bundled (it dominated size/startup):
CI strips it, publishes `ConnectDL-LibreOffice-v0.1.0.zip` as a separate
release asset, and embeds `lo-bundle.json` (pinned version, SHA256,
size) into the exe. On first PPTX need the app asks, downloads the
zip once, verifies the hash, extracts to
`%LOCALAPPDATA%\ConnectDL\libreoffice` (no install, no admin), and
reuses it across app versions while version/hash match.

## Minimal LibreOffice subset — findings

Headless `soffice --headless --convert-to pdf` needs the whole core:
`program/soffice.exe` + `soffice.bin`, the UNO core DLLs (sal, cppu,
ucb, sfx, svl, svt, vcl, toolkit, comphelper, i18n…), the Impress
import/export filter DLLs, and the registries `program/*.rdb`
(services/types/offapi) plus `share/registry`, `share/config`,
`share/filter`. There is no supported "Impress-only" install; module
DLLs are interdependent, so aggressive pruning breaks conversion in
ways that only show up at runtime.

Safe to strip (done by `strip-libreoffice.py`, denylist): help,
gallery, templates, dictionaries, autocorrect, autotext, wordbooks,
debug symbols (.pdb), SDK/test tools, unopkg/qstart. Kept on purpose:
`share/config` module UI resources and bundled fonts (removing them
has broken headless conversion / slide text rendering before).

Risk: stripping is fragile across LibreOffice versions. Mitigation:
the CI workflow converts a real sample PPTX with the stripped tree
and fails the build if no PDF comes out. That smoke test is the
proof; until a green CI run exists, the stripped subset is unproven.

## Size

Without LibreOffice the exe is PyQt6 + ffmpeg essentials +
Python/PyMuPDF only; CI fails the build if it exceeds 300 MB.
The stripped LibreOffice zip is a separate release asset,
downloaded once on first PPTX class.

## How to build

1. Put this folder in a GitHub repo (files at repo root).
2. Actions tab → "Build ConnectDL-v0.1.0.exe (Windows)" → Run workflow.
3. The workflow publishes `ConnectDL-v0.1.0.exe` and
   `ConnectDL-LibreOffice-v0.1.0.zip` to release v0.1.0 (workflow_dispatch).

The exe cannot be built on Linux; no local build was done here.
