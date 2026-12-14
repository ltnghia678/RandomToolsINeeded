"""Build the portable folder + zip.   Usage:  <python of the build venv> build.py

Needs (build time only): pyinstaller, python-pptx, pymupdf, pillow, numpy, fonttools, tkinterdnd2 in the Python running this.
Needs the unpacked LibreOffice in ./lo  (see README-dev.txt).  Writes only below this project folder.
"""
import os
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST = ROOT / "dist"
APP = DIST / "PPTX-Converter"
WORK = ROOT / ".build" / "work"
ZIP = DIST / "PPTX-Converter-portable.zip"


def main() -> int:
    if not (ROOT / "lo" / "program" / "soffice.exe").exists():
        print("lo/program/soffice.exe missing - unpack LibreOffice into ./lo first")
        return 1
    for d in (APP, WORK):
        shutil.rmtree(d, ignore_errors=True)
    env = dict(os.environ, PYINSTALLER_CONFIG_DIR=str(ROOT / ".build" / "config"))
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--distpath", str(DIST),
           "--workpath", str(WORK), str(ROOT / "pptxconv.spec")]
    print(" ".join(cmd))
    if subprocess.run(cmd, cwd=ROOT, env=env).returncode != 0:
        return 1

    print("copying LibreOffice (large) ...")
    shutil.copytree(ROOT / "lo", APP / "lo")
    for name in ("fonts", "reference", "test"):
        (APP / name).mkdir(exist_ok=True)
        src = ROOT / name
        if name == "fonts" and src.is_dir():   # user fonts travel with the app; test/reference stay local
            for f in src.rglob("*"):
                if f.is_file() and f.name != "README.txt":
                    (APP / name / f.relative_to(src)).parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(f, APP / name / f.relative_to(src))
    shutil.copy2(ROOT / "README.txt", APP / "README.txt")
    for name, text in (("fonts", "Drop .ttf / .otf font files here (any sub-folders). They are loaded automatically.\n"),
                       ("reference", "Optional: PowerPoint-exported PDFs with the SAME base name as the PPTX, for the visual check.\n"),
                       ("test", "Optional: PPTX files for 'pptx-cli verify' and 'pptx-cli scan-fonts' (their default folder).\n")):
        (APP / name / "README.txt").write_text(text, encoding="utf-8")

    print("zipping ...")
    t = time.time()
    ZIP.unlink(missing_ok=True)
    with zipfile.ZipFile(ZIP, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for f in APP.rglob("*"):
            if f.is_file():
                z.write(f, Path("PPTX-Converter") / f.relative_to(APP))
    print(f"done in {time.time() - t:.0f}s: {ZIP}  ({ZIP.stat().st_size / 1e6:.0f} MB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
