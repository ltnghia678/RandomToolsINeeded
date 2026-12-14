"""Batch engine: PPTX -> master PDF (LibreOffice) -> final PDF / image folders (PyMuPDF) -> optional verify."""
from __future__ import annotations

import shutil
import threading
import time
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import pymupdf

from . import lo, paths, pdfops
from .ranges import RangeError, parse_range
from .settings import Options

INPUT_EXT = {".pptx", ".pptm", ".ppsx", ".potx", ".ppt", ".pps"}


def collect_files(inputs, recursive: bool = True) -> list[Path]:
    """Files and folders -> sorted list of presentation files (skips Office '~$' lock files)."""
    out: list[Path] = []
    seen: set[str] = set()
    for item in inputs:
        p = Path(item)
        found: list[Path] = []
        if p.is_dir():
            it = p.rglob("*") if recursive else p.glob("*")
            found = [f for f in it if f.is_file()]
        elif p.is_file():
            found = [p]
        for f in sorted(found, key=lambda x: str(x).lower()):
            if f.suffix.lower() in INPUT_EXT and not f.name.startswith("~$"):
                k = str(f.resolve()).lower()
                if k not in seen:
                    seen.add(k)
                    out.append(f)
    return out


@dataclass
class FileResult:
    path: Path
    status: str = "pending"      # pending | ok | warn | fail | skipped | cancelled
    outputs: list = field(default_factory=list)
    messages: list = field(default_factory=list)
    seconds: float = 0.0
    report: object = None        # verify.FileReport when verification ran


class Engine:
    def __init__(self, opts: Options, on_event: Callable[[dict], None] | None = None,
                 cancel: threading.Event | None = None, user_fonts: Path | None = None):
        self.o = opts
        self.emit = on_event or (lambda e: None)
        self.cancel = cancel or threading.Event()
        self.user_fonts = user_fonts
        self.claimed: set[str] = set()
        self.log_path: Path | None = None
        self._log_f = None

    # ------------------------------------------------------------------ logging
    def log(self, msg: str) -> None:
        line = f"{datetime.now():%H:%M:%S} {msg}"
        if self._log_f:
            try:
                self._log_f.write(line + "\n")
                self._log_f.flush()
            except OSError:
                pass
        self.emit({"type": "log", "text": line})

    # ------------------------------------------------------------------ name handling
    def _resolve_target(self, target: Path, notes: list[str]) -> Path | None:
        """Apply the collision policy. None = skip this output."""
        key = str(target).lower()
        policy = self.o.collision
        if key in self.claimed:
            policy = "rename"
            notes.append(f"'{target.name}' is also produced by another file in this batch - renamed")
        elif not target.exists():
            self.claimed.add(key)
            return target
        if policy == "skip":
            return None
        if policy == "overwrite":
            self.claimed.add(key)
            return target
        n = 2
        while True:
            cand = target.with_name(f"{target.stem} ({n}){target.suffix}")
            ck = str(cand).lower()
            if not cand.exists() and ck not in self.claimed:
                self.claimed.add(ck)
                return cand
            n += 1

    def _out_dir(self, src: Path) -> Path:
        if self.o.out_mode == "folder":
            if not self.o.out_dir:
                raise ValueError("output folder is not set")
            d = Path(self.o.out_dir)
            d.mkdir(parents=True, exist_ok=True)
            return d
        return src.parent

    # ------------------------------------------------------------------ run
    def run(self, files: list[Path]) -> list[FileResult]:
        results = [FileResult(Path(f)) for f in files]
        try:
            self.log_path = paths.logs_dir() / f"convert-{datetime.now():%Y%m%d-%H%M%S}.log"
            self._log_f = open(self.log_path, "w", encoding="utf-8")
        except OSError:
            self.log_path = None
        self.log(f"Batch of {len(files)} file(s) - PDF={self.o.fmt_pdf} JPEG={self.o.fmt_jpeg} PNG={self.o.fmt_png} "
                 f"layout={self.o.layout} verify={self.o.verify}")
        session = None
        try:
            if not paths.soffice_exe().exists():
                raise lo.ConversionError(f"Bundled LibreOffice missing: {paths.soffice_exe()}")
            session = lo.Session(log=self.log, user_fonts=self.user_fonts)
            self.log(f"Private LibreOffice profile: {session.profile} ({session.n_fonts} custom font file(s) loaded)")
            if session.substituted:
                self.log("Font fallbacks active for fonts not installed: " +
                         ", ".join(f"{a}->{b}" for a, b in sorted(session.substituted.items())))
            n = len(results)
            for i, res in enumerate(results):
                if self.cancel.is_set():
                    res.status = "cancelled"
                    res.messages.append("not started (cancelled)")
                    self.emit({"type": "file_done", "i": i, "n": n, "result": res})
                    continue
                self.emit({"type": "file_start", "i": i, "n": n, "path": res.path})
                t0 = time.time()
                try:
                    self._one(session, res, i, n)
                except lo.Cancelled:
                    res.status = "cancelled"
                    res.messages.append("cancelled")
                except Exception as e:  # one bad file must never stop the batch
                    res.status = "fail"
                    res.messages.append(f"{type(e).__name__}: {e}")
                    self.log(f"ERROR {res.path.name}: {type(e).__name__}: {e}\n{traceback.format_exc()}")
                res.seconds = time.time() - t0
                self.log(f"{res.status.upper():9} {res.path.name} ({res.seconds:.1f}s)"
                         + ("".join(f"\n          - {m}" for m in res.messages)))
                self.emit({"type": "file_done", "i": i, "n": n, "result": res})
        except Exception as e:
            self.log(f"FATAL: {e}\n{traceback.format_exc()}")
            for res in results:
                if res.status == "pending":
                    res.status = "fail"
                    res.messages.append(str(e))
        finally:
            if session is not None:
                killed = session.close()
                self.log(f"Temp files removed; orphan LibreOffice processes killed: {killed}")
            if self._log_f:
                self._log_f.close()
        return results

    def _step(self, i: int, n: int, frac: float, text: str) -> None:
        self.emit({"type": "progress", "value": (i + frac) / max(n, 1), "text": text})

    def _one(self, session: lo.Session, res: FileResult, i: int, n: int) -> None:
        o, src = self.o, res.path
        if not (o.fmt_pdf or o.fmt_jpeg or o.fmt_png) and not o.verify:
            raise ValueError("no output format ticked")
        out_dir = self._out_dir(src)
        stem = src.stem

        # decide outputs (and honour 'skip') before spending time on LibreOffice
        want: dict[str, Path | None] = {}
        if o.fmt_pdf:
            want["pdf"] = self._resolve_target(out_dir / f"{stem}.pdf", res.messages)
        both = o.fmt_jpeg and o.fmt_png
        if o.fmt_jpeg:
            want["jpeg"] = self._resolve_target(out_dir / (f"{stem} (JPEG)" if both else stem), res.messages)
        if o.fmt_png:
            want["png"] = self._resolve_target(out_dir / (f"{stem} (PNG)" if both else stem), res.messages)
        todo = {k: v for k, v in want.items() if v is not None}
        if want and not todo and not o.verify:
            res.status = "skipped"
            res.messages.append("output already exists (collision policy: skip)")
            return
        for k, v in want.items():
            if v is None:
                res.messages.append(f"{k.upper()} skipped: output already exists")

        from . import pptxinfo
        info = pptxinfo.read_deck(src)
        if src.suffix.lower() in pptxinfo.OOXML_EXT:
            if not info.ok:   # LibreOffice would happily turn a renamed text file into a 1-page PDF
                raise ValueError(f"not a valid PowerPoint file ({info.error})")
        else:
            with open(src, "rb") as fh:
                if fh.read(8) != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
                    raise ValueError("not a valid legacy PowerPoint (.ppt) file")
        self._step(i, n, 0.05, f"{src.name}: converting with LibreOffice")
        master = session.convert(src, "slides", self.cancel)
        notes_pdf = None
        try:
            doc = pymupdf.open(str(master))
            total = doc.page_count
            doc.close()
            if info.ok and info.n_slides and info.n_slides != total:
                res.messages.append(f"warning: deck has {info.n_slides} slides but PDF has {total} pages")
            hidden = set(info.hidden) if info.ok else set()
            if hidden and not o.include_hidden:
                res.messages.append(f"{len(hidden)} hidden slide(s) excluded: {sorted(hidden)}")

            def select(rng: str) -> list[int]:
                sel = parse_range(rng, total)
                if not o.include_hidden:
                    sel = [s for s in sel if s not in hidden]
                if not sel:
                    raise RangeError("range selects only hidden slides (tick 'include hidden slides')")
                return sel

            made_any = False
            if "pdf" in todo:
                sel = select(o.pdf_range)
                if o.layout == "notes":
                    self._step(i, n, 0.55, f"{src.name}: notes pages")
                    notes_pdf = session.convert(src, "notes", self.cancel)
                self._step(i, n, 0.75, f"{src.name}: writing PDF")
                pages = pdfops.build_pdf(master, notes_pdf, sel, o.layout, o.orientation, o.paper, o.border, todo["pdf"])
                res.outputs.append(str(todo["pdf"]))
                res.messages.append(f"PDF: {pages} page(s) [{o.layout}] -> {todo['pdf'].name}")
                made_any = True
            for fmt in ("jpeg", "png"):
                if fmt in todo:
                    sel = select(o.img_range)
                    self._step(i, n, 0.85, f"{src.name}: exporting {fmt.upper()} images")
                    files = pdfops.export_images(master, sel, todo[fmt], fmt, int(o.img_width), int(o.jpeg_quality), total)
                    res.outputs.append(str(todo[fmt]))
                    res.messages.append(f"{fmt.upper()}: {len(files)} image(s) -> {todo[fmt].name}")
                    made_any = True

            if o.verify:
                self._step(i, n, 0.92, f"{src.name}: verifying")
                from . import verify
                if info.ok and info.notes_text and any(t.strip() for t in info.notes_text.values()) and notes_pdf is None:
                    notes_pdf = session.convert(src, "notes", self.cancel)
                res.report = verify.verify_deck(info, master, notes_pdf, threshold=o.ssim_threshold,
                                                user_fonts=self.user_fonts, cancel=self.cancel)
                res.messages.append(f"verify: {res.report.status.upper()} ({len(res.report.findings)} finding(s))")
            res.status = "ok" if (made_any or o.verify) else "skipped"
            if res.report is not None and res.report.status == "fail":
                res.status = "warn"   # conversion fine, content problems found
            elif any(m.startswith("warning") for m in res.messages):
                res.status = "warn"
        finally:
            session.release(master)
            if notes_pdf is not None:
                session.release(notes_pdf)
