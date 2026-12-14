PPTX CONVERTER  (portable, offline, Windows)
=============================================

Converts PowerPoint files to PDF and to JPEG/PNG image folders. No PowerPoint, Python, internet or
installation needed. Copy this whole folder (USB / Drive) to any Windows 10/11 64-bit PC and
double-click  PPTX-Converter.exe.  Keep the folder together: lo\ (the LibreOffice engine) must stay
next to the exe.

QUICK START
1. Drag PPTX files or folders into the window (or "Add files / Add folder").
2. Tick PDF / JPEG / PNG, set the options, press Convert.
3. Results appear next to each source file, or in the folder you chose.

OPTIONS
- Image slides: "all" or a range such as  1-5, 8, 10.  Width in pixels, JPEG quality.
  Each PPTX gets a folder named after it with Slide01.jpg, Slide02.jpg ... (numbers = real slide numbers).
  If both JPEG and PNG are ticked, folders are "Name (JPEG)" and "Name (PNG)".
- PDF: slide range, include hidden slides (off by default, like PowerPoint), layout:
  1 slide per page / handouts of 2, 3, 4, 6, 9 slides per page / slide + speaker notes.
  Orientation, paper (Native = slide size, A4, Letter), optional frame around slides.
- Output: next to each source, or one folder. If a file exists: auto-rename, overwrite or skip.
- Verify: after converting, checks fonts, Vietnamese text, text overflow and (optionally) visual
  similarity, and opens an HTML report.
- Settings are remembered in settings.json next to the exe.

FONTS (important for good results)
- LibreOffice ships with Carlito (= Calibri metrics), Caladea (= Cambria), Liberation (= Arial, Times New
  Roman, Courier New), Noto Sans/Serif and DejaVu - all support Vietnamese.
- Windows fonts (Arial, Calibri, Tahoma ...) are used when the PC has them.
- For a font your templates use that is not on every PC, copy its .ttf/.otf into the  fonts\  folder.
  It is loaded automatically on every run. Missing fonts fall back to Noto Sans / Noto Serif / Liberation.
- To find out which fonts your files need and which are missing:
      pptx-cli.exe scan-fonts  "D:\my decks"
  (no path = the test\ folder).  Add --copy-system to copy standard Windows font files from this PC's
  Windows fonts folder into fonts\ .  Check font licences before sharing the folder with others.

COMMAND LINE  (pptx-cli.exe, run in a terminal)
  pptx-cli.exe convert  file.pptx folder --pdf --jpeg --width 1920 --out D:\out --layout handout6 --paper A4
  pptx-cli.exe verify   [files or folders]   [--reference DIR] [--threshold 0.85] [--strict]
  pptx-cli.exe scan-fonts [files or folders] [--copy-system]
  verify writes reports\verify-report-<time>.html (+ .json) and returns exit code 1 if any file FAILS
  (with --strict also on warnings), so it can be used as an automated test.

WHAT "VERIFY" CHECKS
- Fonts: every font the deck requests (runs + theme) vs fonts available; fonts actually drawn in the PDF per slide;
  substitutions are flagged with slide numbers; fonts installed only in Windows (not portable) are flagged.
- Text: all text (shapes, tables, groups, notes) vs the PDF text, NFC-normalised, per slide; lost Vietnamese
  diacritics, U+FFFD and glyphs the font cannot draw (empty boxes) are failures.
- Layout: text running outside its box (warning) or outside the slide (failure).
- Visual (optional): put PowerPoint-exported PDFs with the same name in reference\ ; pages whose SSIM is below
  the threshold are flagged with side-by-side thumbnails.

KNOWN LIMITS (honest)
- LibreOffice is not PowerPoint: complex SmartArt, some animations/effects, WordArt and exotic fonts can
  render differently. Use Verify + a PowerPoint reference PDF to see how close it is for YOUR templates.
- Handout/notes layouts are rebuilt to look like PowerPoint's, not byte-identical.
- Old .ppt files convert, but Verify can only do the PDF-level checks on them.
- Logs: logs\ ; reports: reports\ .  If the folder is read-only, they go to the temp folder instead.

LICENCES: LibreOffice (MPL 2.0, see lo\license.txt), PyMuPDF (AGPL-3.0 / commercial), python-pptx (MIT),
fontTools (MIT), Pillow (HPND), numpy (BSD), Python (PSF). Bundled fonts carry their own open licences.
