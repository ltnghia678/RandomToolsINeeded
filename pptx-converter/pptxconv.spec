# PyInstaller spec: one folder (onedir) with a windowed GUI exe and a console CLI exe sharing the same runtime.
# Build with build.py (it sets paths so nothing is written outside the project).
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

hidden = collect_submodules("pptx") + ["lxml._elementpath", "PIL._tkinter_finder", "fontTools.ttLib"]
datas = collect_data_files("pptx") + collect_data_files("tkinterdnd2")
excludes = ["matplotlib", "scipy", "pandas", "IPython", "pytest", "notebook", "pymupdf4llm", "pymupdf_layout"]

a1 = Analysis(["gui_main.py"], pathex=["src"], datas=datas, hiddenimports=hidden, excludes=excludes)
a2 = Analysis(["cli_main.py"], pathex=["src"], datas=datas, hiddenimports=hidden, excludes=excludes)
MERGE((a1, "gui_main", "PPTX-Converter"), (a2, "cli_main", "pptx-cli"))

exe1 = EXE(PYZ(a1.pure), a1.scripts, [], exclude_binaries=True, name="PPTX-Converter", console=False)
exe2 = EXE(PYZ(a2.pure), a2.scripts, [], exclude_binaries=True, name="pptx-cli", console=True)
COLLECT(exe1, a1.binaries, a1.datas, exe2, a2.binaries, a2.datas, name="PPTX-Converter")
