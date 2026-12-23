"""Runs the bundled LibreOffice headless. One Session = one private profile dir = no clashes between runs.

Design points
- The source file is copied to an ASCII-named temp file first, so Vietnamese / any Unicode path is safe.
- Every soffice call is placed in a Windows Job Object (KILL_ON_JOB_CLOSE) so cancel / timeout / crash never
  leaves an orphan soffice.bin; Session.close() also sweeps for any process still using this session's profile.
- Fonts from the app's "fonts" folder are copied into LibreOffice's share/fonts/truetype, where LibreOffice finds them.
"""
from __future__ import annotations

import ctypes
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from ctypes import wintypes
from pathlib import Path

from . import paths

CREATE_NO_WINDOW = 0x08000000
_USER_FONT_PREFIX = "pptxconv_user_"

# Replacement table, used ONLY when the requested font is not installed (Always=false).
# Every target is Vietnamese-capable (Carlito/Caladea/Liberation/Noto/DejaVu are bundled).
SUBSTITUTIONS: dict[str, str] = {
    "Calibri": "Carlito", "Calibri Light": "Carlito", "Calibri (Body)": "Carlito", "Calibri (body)": "Carlito", "Cambria": "Caladea",
    "Arial": "Liberation Sans", "Arial Narrow": "Liberation Sans Narrow", "Arial Black": "Liberation Sans",
    "Helvetica": "Liberation Sans", "Helvetica Neue": "Liberation Sans", "Arial Unicode MS": "Noto Sans",
    "Times New Roman": "Liberation Serif", "Times": "Liberation Serif",
    "Courier New": "Liberation Mono", "Consolas": "Liberation Mono", "Lucida Console": "Liberation Mono",
    "Cascadia Code": "Liberation Mono", "Cascadia Mono": "Liberation Mono",
    "Tahoma": "Noto Sans", "Verdana": "Noto Sans", "Segoe UI": "Noto Sans", "Segoe UI Light": "Noto Sans",
    "Segoe UI Semilight": "Noto Sans", "Segoe UI Semibold": "Noto Sans", "Trebuchet MS": "Noto Sans",
    "Century Gothic": "Noto Sans", "Gill Sans MT": "Noto Sans", "Franklin Gothic Book": "Noto Sans",
    "Franklin Gothic Medium": "Noto Sans", "Comic Sans MS": "Noto Sans", "Candara": "Noto Sans",
    "Corbel": "Noto Sans", "Open Sans": "Noto Sans", "Roboto": "Noto Sans", "Montserrat": "Noto Sans",
    "Be Vietnam Pro": "Noto Sans", "Be Vietnam": "Noto Sans", "Quicksand": "Noto Sans", "Nunito": "Noto Sans",
    "Lato": "Noto Sans", "Poppins": "Noto Sans", "Source Sans Pro": "Noto Sans", "Mulish": "Noto Sans",
    "Georgia": "Noto Serif", "Palatino Linotype": "Noto Serif", "Book Antiqua": "Noto Serif",
    "Garamond": "Noto Serif", "Constantia": "Noto Serif", "Bookman Old Style": "Noto Serif",
    "Cambria Math": "Caladea", "Playfair Display": "Noto Serif", "Merriweather": "Noto Serif",
}

_XCU_HEAD = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
    'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
)


def _prop(name: str, value: str) -> str:
    return f'<prop oor:name="{name}" oor:op="fuse"><value>{value}</value></prop>'


def build_registry_xcu(subst: dict[str, str] | None = None) -> str:
    from xml.sax.saxutils import escape
    subst = SUBSTITUTIONS if subst is None else subst
    parts = [_XCU_HEAD]
    parts.append('<item oor:path="/org.openoffice.Office.Common/Font/Substitution">'
                 + _prop("Replacement", "true") + "</item>\n")
    for i, (src, dst) in enumerate(subst.items()):
        parts.append(
            f'<item oor:path="/org.openoffice.Office.Common/Font/Substitution/FontPairs">'
            f'<node oor:name="_{i}" oor:op="replace">'
            # Always=true is what makes a pair apply to PDF export; safe because pairs are only generated
            # for fonts that are NOT available (see Session._init_profile).
            + _prop("Always", "true") + _prop("OnScreenOnly", "false")
            + _prop("ReplaceFont", escape(src)) + _prop("SubstituteFont", escape(dst))
            + "</node></item>\n")
    # quiet, offline-friendly profile
    parts.append('<item oor:path="/org.openoffice.Office.Recovery/AutoSave"><prop oor:name="Enabled" oor:op="fuse">'
                 '<value>false</value></prop></item>\n')
    parts.append('<item oor:path="/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job[\'UpdateCheck\']/Arguments">'
                 '<prop oor:name="AutoCheckEnabled" oor:op="fuse"><value>false</value></prop></item>\n')
    parts.append('<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="FirstRun" oor:op="fuse">'
                 '<value>false</value></prop><prop oor:name="ShowTipOfTheDay" oor:op="fuse"><value>false</value></prop></item>\n')
    parts.append("</oor:items>\n")
    return "".join(parts)


class ConversionError(Exception):
    pass


class Cancelled(Exception):
    pass


# ---------------------------------------------------------------- job object (orphan protection)
class _IO_COUNTERS(ctypes.Structure):
    _fields_ = [(n, ctypes.c_ulonglong) for n in
                ("ReadOperationCount", "WriteOperationCount", "OtherOperationCount",
                 "ReadTransferCount", "WriteTransferCount", "OtherTransferCount")]


class _BASIC_LIMIT(ctypes.Structure):
    _fields_ = [("PerProcessUserTimeLimit", ctypes.c_longlong), ("PerJobUserTimeLimit", ctypes.c_longlong),
                ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
                ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD),
                ("SchedulingClass", wintypes.DWORD)]


class _EXT_LIMIT(ctypes.Structure):
    _fields_ = [("BasicLimitInformation", _BASIC_LIMIT), ("IoInfo", _IO_COUNTERS),
                ("ProcessMemoryLimit", ctypes.c_size_t), ("JobMemoryLimit", ctypes.c_size_t),
                ("PeakProcessMemoryUsed", ctypes.c_size_t), ("PeakJobMemoryUsed", ctypes.c_size_t)]


class _Job:
    """Windows job object that kills every process in it when terminated or when our process dies."""

    def __init__(self):
        self.handle = None
        if sys.platform != "win32":
            return
        k = ctypes.windll.kernel32
        k.CreateJobObjectW.restype = wintypes.HANDLE
        h = k.CreateJobObjectW(None, None)
        if not h:
            return
        info = _EXT_LIMIT()
        info.BasicLimitInformation.LimitFlags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not k.SetInformationJobObject(wintypes.HANDLE(h), 9, ctypes.byref(info), ctypes.sizeof(info)):
            k.CloseHandle(wintypes.HANDLE(h))
            return
        self.handle = h

    def add(self, proc: subprocess.Popen) -> None:
        if self.handle:
            k = ctypes.windll.kernel32
            k.AssignProcessToJobObject(wintypes.HANDLE(self.handle), wintypes.HANDLE(int(proc._handle)))

    def kill(self) -> None:
        if self.handle:
            ctypes.windll.kernel32.TerminateJobObject(wintypes.HANDLE(self.handle), 1)

    def close(self) -> None:
        if self.handle:
            ctypes.windll.kernel32.CloseHandle(wintypes.HANDLE(self.handle))
            self.handle = None


def _taskkill_tree(pid: int) -> None:
    try:
        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"], capture_output=True,
                       creationflags=CREATE_NO_WINDOW, timeout=20)
    except Exception:
        pass


def _file_uri(p: Path) -> str:
    return p.resolve().as_uri()


FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}


class Session:
    """One batch run with its own LibreOffice profile and temp dir."""

    def __init__(self, log=None, user_fonts: Path | None = None, index=None):
        self.log = log or (lambda m: None)
        self.index = index
        self.base = Path(tempfile.mkdtemp(prefix="pptxconv-"))
        self.profile = self.base / "profile"
        self.user_fonts = user_fonts if user_fonts is not None else paths.user_fonts_dir()
        self.n_fonts = 0
        self._n = 0
        self._lock = threading.Lock()
        self._init_profile()

    # ---- profile
    def _init_profile(self) -> None:
        user = self.profile / "user"
        user.mkdir(parents=True, exist_ok=True)
        if self.index is None:
            from .fontinv import FontIndex, default_sources
            srcs = [(l, p) for l, p in default_sources() if l != "fonts folder"]
            srcs.insert(0, ("fonts folder", self.user_fonts))
            self.index = FontIndex(srcs)
        # only substitute fonts that are really not available (fonts folder, bundled or installed in Windows)
        subst = {s: d for s, d in SUBSTITUTIONS.items() if not self.index.has(s) and self.index.has(d)}
        self.substituted = subst
        (user / "registrymodifications.xcu").write_text(build_registry_xcu(subst), encoding="utf-8")
        self.n_fonts = self._install_user_fonts()

    def _install_user_fonts(self) -> int:
        """Copy the app's fonts into LibreOffice's own font folder, the only place headless Windows builds read.

        A profile "user/fonts" folder is ignored there, so fonts put in it never reach the PDF.
        Our copies carry a prefix, so removed fonts can be cleaned up without touching LibreOffice's own.
        """
        dest = paths.soffice_exe().parent.parent / "share" / "fonts" / "truetype"
        wanted: dict[str, Path] = {}
        if self.user_fonts and self.user_fonts.is_dir():
            for f in sorted(self.user_fonts.rglob("*")):
                if f.is_file() and f.suffix.lower() in FONT_EXTS:
                    wanted[_USER_FONT_PREFIX + f.name.lower()] = f
        if not dest.is_dir():
            if wanted:
                self.log(f"fonts not loaded: LibreOffice font folder missing: {dest}")
            return 0
        for old in dest.glob(_USER_FONT_PREFIX + "*"):
            if old.name.lower() not in wanted:
                try:
                    old.unlink()
                except OSError:
                    pass
        n = 0
        for name, f in wanted.items():
            target = dest / name
            try:
                if not target.exists() or target.stat().st_size != f.stat().st_size:
                    shutil.copyfile(f, target)
                n += 1
            except OSError as e:
                self.log(f"font not loaded: {f.name}: {e}")
        return n

    # ---- conversion
    def convert(self, src: Path, kind: str = "slides", cancel: threading.Event | None = None,
                timeout: float = 600) -> Path:
        """kind='slides': every slide (hidden ones included) as one PDF page each.
        kind='notes': PowerPoint-style notes pages (slide image + speaker notes), one per slide."""
        soffice = paths.soffice_exe()
        if not soffice.exists():
            raise ConversionError(f"LibreOffice not found at {soffice}")
        with self._lock:
            self._n += 1
            job_dir = self.base / f"job{self._n}"
        out_dir = job_dir / "out"
        out_dir.mkdir(parents=True)
        suffix = src.suffix.lower() if src.suffix.lower() in (".pptx", ".pptm", ".ppsx", ".potx", ".ppt", ".pps") else ".pptx"
        work_src = job_dir / ("in" + suffix)
        shutil.copyfile(src, work_src)
        if suffix in (".pptx", ".pptm", ".ppsx", ".potx"):
            from .preprocess import ole_to_pictures
            try:
                n_ole = ole_to_pictures(work_src)
                if n_ole:
                    self.log(f"{src.name}: {n_ole} embedded object(s) shown as their preview picture (like PowerPoint)")
            except Exception as e:  # never block a conversion because of the pre-fix
                self.log(f"{src.name}: embedded-object fix skipped ({e})")

        opts = {
            "ExportHiddenSlides": {"type": "boolean", "value": "true"},
            "ReduceImageResolution": {"type": "boolean", "value": "false"},
            "UseLosslessCompression": {"type": "boolean", "value": "false"},
            "Quality": {"type": "long", "value": "95"},
        }
        if kind == "notes":
            opts["ExportNotesPages"] = {"type": "boolean", "value": "true"}
            opts["ExportOnlyNotesPages"] = {"type": "boolean", "value": "true"}
        cmd = [str(soffice), f"-env:UserInstallation={_file_uri(self.profile)}",
               "--headless", "--norestore", "--nologo", "--nodefault", "--nolockcheck", "--nofirststartwizard",
               "--convert-to", "pdf:impress_pdf_Export:" + json.dumps(opts, separators=(",", ":")),
               "--outdir", str(out_dir), str(work_src)]
        env = {k: v for k, v in os.environ.items() if not k.upper().startswith("PYTHON")}
        env["TEMP"] = env["TMP"] = str(job_dir)
        log_path = job_dir / "lo.log"
        job = _Job()
        t0 = time.time()
        with open(log_path, "wb") as logf:
            proc = subprocess.Popen(cmd, stdout=logf, stderr=subprocess.STDOUT, env=env,
                                    cwd=str(job_dir), creationflags=CREATE_NO_WINDOW)
            job.add(proc)
            try:
                while proc.poll() is None:
                    if cancel is not None and cancel.is_set():
                        job.kill(); _taskkill_tree(proc.pid)
                        raise Cancelled()
                    if time.time() - t0 > timeout:
                        job.kill(); _taskkill_tree(proc.pid)
                        raise ConversionError(f"LibreOffice timed out after {int(timeout)} s")
                    time.sleep(0.1)
            finally:
                # whatever happened, nothing from this call may survive
                job.kill()
                job.close()
        pdf = out_dir / (work_src.stem + ".pdf")
        if not pdf.exists() or pdf.stat().st_size == 0:
            tail = ""
            try:
                tail = log_path.read_text(errors="replace")[-600:].strip()
            except OSError:
                pass
            raise ConversionError("LibreOffice produced no PDF (file damaged, password-protected or unsupported?) "
                                  + (f"- {tail}" if tail else ""))
        return pdf

    def release(self, pdf: Path) -> None:
        """Delete the job folder that holds a converted PDF."""
        shutil.rmtree(pdf.parent.parent, ignore_errors=True)

    # ---- cleanup
    def close(self) -> int:
        """Remove temp files; make sure no soffice using this session survives. Returns orphans killed."""
        killed = _sweep(str(self.base))
        for _ in range(5):
            shutil.rmtree(self.base, ignore_errors=True)
            if not self.base.exists():
                break
            time.sleep(0.4)
        return killed


def _soffice_running() -> bool:
    try:
        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq soffice.bin", "/NH"], capture_output=True,
                           text=True, creationflags=CREATE_NO_WINDOW, timeout=20)
        return "soffice.bin" in r.stdout.lower()
    except Exception:
        return True


def _sweep(marker: str) -> int:
    """Kill soffice processes whose command line mentions marker (our private profile path)."""
    if not _soffice_running():
        return 0
    ps = ("$m=$env:PPTXCONV_MARK; $n=0; Get-CimInstance Win32_Process -Filter \"Name like 'soffice%'\" | "
          "Where-Object { $_.CommandLine -and $_.CommandLine.Contains($m) } | "
          "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue; $n++ }; Write-Output $n")
    try:
        env = dict(os.environ, PPTXCONV_MARK=marker)
        r = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, text=True, creationflags=CREATE_NO_WINDOW, timeout=60, env=env)
        return int((r.stdout.strip().splitlines() or ["0"])[-1])
    except Exception:
        return 0
