# ConnectDL Windows build (0.1.0)

Single self-contained `ConnectDL.exe` for an empty Windows: Python,
PyQt6, ffmpeg, ffprobe, PyMuPDF (PDF rendering — replaces poppler),
and a stripped LibreOffice subset for PPTX→PDF. Nothing to install.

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

## Size estimate

LibreOffice install ≈1.4–1.7 GB; after stripping ≈0.9–1.2 GB raw,
compressing into the onefile exe. Plus PyQt6 (~80 MB), ffmpeg
essentials (~80 MB), Python+PyMuPDF (~60 MB). Realistic
`ConnectDL.exe`: roughly 450–750 MB. Onefile extraction on each
launch will be slow (tens of seconds) — inherent to bundling
LibreOffice in one file. If that hurts, alternatives later: onedir
zip, or replace LibreOffice with an internal PPTX renderer.

## How to build

1. Put this folder in a GitHub repo (files at repo root).
2. Actions tab → "Build ConnectDL.exe (Windows)" → Run workflow.
3. Download the `ConnectDL-exe` artifact; that single exe is the app.

The exe cannot be built on Linux; no local build was done here.
