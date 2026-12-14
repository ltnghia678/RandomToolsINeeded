PPTX Converter - how to rebuild (developer notes)
=================================================

The repo holds only the source. Three things are NOT in git and must be recreated to build:
  lo\      the LibreOffice engine (about 760 MB)
  fonts\   optional custom fonts (Windows fonts are not redistributed through git)
  dist\    build output

1. Python 3.11 venv (64-bit Windows), then:
     pip install python-pptx pymupdf pillow numpy fonttools tkinterdnd2 pyinstaller

2. LibreOffice (tested with 26.8.3, x64 MSI):
     https://download.documentfoundation.org/libreoffice/stable/26.8.3/win/x86_64/LibreOffice_26.8.3_Win_x86-64.msi
     SHA-256 0e6918c273eabbdbbd800ee0dacbbf130a14c13c2e4cec861b06dd59e015bf94
   Unpack WITHOUT installing:
     msiexec /a LibreOffice_26.8.3_Win_x86-64.msi /qn TARGETDIR=<project>\pptx-converter\lo
   Then:
     - move the extracted Fonts\ folder to lo\share\fonts\truetype\
     - copy lo\System64\*.dll into lo\program\   (VC++ runtime, so a clean PC needs no redistributable)
     - optional size trim (about 760 MB left): delete lo\help, lo\readmes, lo\share\gallery, lo\share\template,
       lo\share\wizards, lo\share\extensions\*, lo\program\resource\*  (English UI strings are built in)

3. Run from source:   python gui_main.py        |   python cli_main.py verify
   Unit tests:        python -m unittest tests.test_units
4. Build:             python build.py   ->  dist\PPTX-Converter\ and dist\PPTX-Converter-portable.zip

How it works (short)
- One LibreOffice call per file produces a "master" PDF with every slide (hidden ones included); PyMuPDF then builds
  the final PDF (ranges, layouts, paper, border) and the image folders from it.
- preprocess.py replaces embedded Word/Excel objects by their preview picture (rendered with Windows GDI), because
  LibreOffice would otherwise redraw them with overlapping text.
- lo.py gives every batch a private LibreOffice profile, links the custom fonts into it, writes a font fallback
  table only for fonts that are not installed, and kills any leftover soffice processes (job object + sweep).
- verify.py checks fonts, text (Vietnamese diacritics), layout overflow and, with a PDF in reference\, SSIM.
