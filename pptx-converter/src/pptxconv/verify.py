"""Automated verification of a converted deck: fonts, text, layout, and (optionally) visual similarity.

Everything is judged on the 'master' PDF: one PDF page per slide, same order as the deck.
Levels: info < warn < fail.   Exit-code policy lives in cli.py.
"""
from __future__ import annotations

import re
import threading
import time
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pymupdf

from . import paths
from .fontinv import METRIC_EQUIV, FontIndex, default_sources, norm, strip_subset
from .pptxinfo import DeckInfo

LEVELS = {"ok": 0, "info": 1, "warn": 2, "fail": 3}
# present on every Windows PC (so "installed in Windows" is acceptable for these)
STANDARD_WIN = {norm(n) for n in (
    "Arial", "Arial Black", "Arial Narrow", "Calibri", "Calibri Light", "Cambria", "Cambria Math", "Consolas",
    "Courier New", "Georgia", "Impact", "Lucida Console", "Microsoft Sans Serif", "Palatino Linotype",
    "Segoe UI", "Segoe UI Light", "Segoe UI Semibold", "Segoe UI Symbol", "Tahoma", "Times New Roman",
    "Trebuchet MS", "Verdana", "Comic Sans MS", "Symbol", "Wingdings", "Candara", "Constantia", "Corbel")}
ALWAYS_OK_USED = {"opensymbol", "symbol", "wingdings", "wingdings2", "wingdings3", "webdings"}


@dataclass
class Finding:
    level: str          # info | warn | fail
    kind: str           # font | text | layout | visual | convert
    slide: int | None
    msg: str


@dataclass
class FileReport:
    name: str
    path: str
    n_slides: int = 0
    findings: list = field(default_factory=list)
    thumbs: dict = field(default_factory=dict)       # slide -> {'ours': png bytes, 'ref': png bytes?}
    fonts_requested: dict = field(default_factory=dict)   # font -> availability string
    fonts_used: dict = field(default_factory=dict)        # PDF font -> sorted slide list
    seconds: float = 0.0
    visual_checked: bool = False

    @property
    def status(self) -> str:
        worst = max((LEVELS[f.level] for f in self.findings), default=0)
        return {0: "pass", 1: "pass", 2: "warn", 3: "fail"}[worst]

    def add(self, level: str, kind: str, slide: int | None, msg: str) -> None:
        self.findings.append(Finding(level, kind, slide, msg))


# ----------------------------------------------------------------------------- helpers
def nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s or "")


def _tok(w: str) -> str:
    w = nfc(w).strip()
    i, j = 0, len(w)
    while i < j and unicodedata.category(w[i])[0] in "PSZC":
        i += 1
    while j > i and unicodedata.category(w[j - 1])[0] in "PSZC":
        j -= 1
    return w[i:j].casefold()


def words_of(text: str) -> list[str]:
    return [t for t in (_tok(w) for w in re.split(r"\s+", nfc(text))) if t]


def strip_marks(s: str) -> str:
    s = s.replace("đ", "d").replace("Đ", "D")
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def diff_words(expected: list[str], actual: list[str]):
    ce, ca = Counter(expected), Counter(actual)
    missing = list((ce - ca).elements())
    extra = list((ca - ce).elements())
    changed, still_missing = [], []
    extra_by_plain: dict[str, list[str]] = {}
    for e in extra:
        extra_by_plain.setdefault(strip_marks(e), []).append(e)
    for m in missing:
        cands = extra_by_plain.get(strip_marks(m))
        if cands:
            changed.append((m, cands.pop(0)))
        else:
            still_missing.append(m)
    return still_missing, changed, extra


def _pdf_spans(page):
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            for sp in l["spans"]:
                yield sp


# ----------------------------------------------------------------------------- SSIM
def _box(a: np.ndarray, k: int) -> np.ndarray:
    c = np.pad(a, ((1, 0), (1, 0))).cumsum(0).cumsum(1)
    return (c[k:, k:] - c[:-k, k:] - c[k:, :-k] + c[:-k, :-k]) / (k * k)


def ssim(a: np.ndarray, b: np.ndarray, k: int = 7) -> float:
    a, b = a.astype(np.float64), b.astype(np.float64)
    c1, c2 = (0.01 * 255) ** 2, (0.03 * 255) ** 2
    ma, mb = _box(a, k), _box(b, k)
    va, vb = _box(a * a, k) - ma * ma, _box(b * b, k) - mb * mb
    cov = _box(a * b, k) - ma * mb
    m = ((2 * ma * mb + c1) * (2 * cov + c2)) / ((ma * ma + mb * mb + c1) * (va + vb + c2))
    return float(m.mean())


def _slide_area(ref_page, our_page):
    """Reference PDFs made with 'Print to PDF' put the slide, scaled to fit, on a Letter/A4 sheet with white margins.
    Return the centred rectangle of the reference page that holds the slide (None = page already has the slide's shape)."""
    ra, oa = ref_page.rect.width / ref_page.rect.height, our_page.rect.width / our_page.rect.height
    if abs(ra - oa) / oa < 0.02:
        return None
    r = ref_page.rect
    if ra > oa:   # reference is wider: slide fills the height
        w = r.height * oa
        return pymupdf.Rect(r.x0 + (r.width - w) / 2, r.y0, r.x0 + (r.width + w) / 2, r.y1)
    h = r.width / oa
    return pymupdf.Rect(r.x0, r.y0 + (r.height - h) / 2, r.x1, r.y0 + (r.height + h) / 2)


def _shrink(rect, scale, dx: float = 0.0, dy: float = 0.0):
    """Scale rect about its centre; dx/dy shift it by that fraction of its size."""
    if rect is None:
        return None
    if isinstance(scale, tuple):
        scale, dx, dy = scale
    cx, cy = (rect.x0 + rect.x1) / 2 + dx * rect.width, (rect.y0 + rect.y1) / 2 + dy * rect.height
    w, h = rect.width * scale, rect.height * scale
    return pymupdf.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)


def _fit_gray(a: np.ndarray, b: np.ndarray) -> np.ndarray:
    if b.shape != a.shape:
        from PIL import Image
        b = np.asarray(Image.fromarray(b).resize((a.shape[1], a.shape[0]), Image.LANCZOS))
    return b


def _best_scale(pairs, width: int = 320):
    """'Print to PDF' shrinks the slide inside the sheet's margins and may offset it: find (scale, dx, dy) on a few pages."""
    def score(par):
        tot = 0.0
        for ours, theirs in pairs:
            a = _gray(ours, width)
            b = _fit_gray(a, _gray(theirs, width, _shrink(_slide_area(theirs, ours), par)))
            tot += ssim(a, b, 5)
        return tot
    best = max(((float(sc), 0.0, 0.0) for sc in np.arange(0.84, 1.0001, 0.01)), key=score)
    for step in (0.006, 0.003):          # refine around the best guess
        cands = [(best[0] + ds, best[1] + ddx, best[2] + ddy) for ds in (-step, 0, step)
                 for ddx in (-step, 0, step) for ddy in (-step, 0, step)]
        best = max(cands, key=score)
    return best


def _gray(page, width: int, clip=None) -> np.ndarray:
    z = width / (clip.width if clip is not None else page.rect.width)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), colorspace=pymupdf.csGRAY, alpha=False, clip=clip)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)[:, : pix.width]


def _png(page, width: int, clip=None) -> bytes:
    z = width / (clip.width if clip is not None else page.rect.width)
    return page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False, clip=clip).tobytes("png")


def find_reference(name_stem: str, ref_dir: Path | None) -> Path | None:
    d = ref_dir or paths.reference_dir()
    if not d.is_dir():
        return None
    want = nfc(name_stem).casefold()
    for f in d.rglob("*.pdf"):
        if nfc(f.stem).casefold() == want:
            return f
    return None


# ----------------------------------------------------------------------------- the checks
def verify_deck(info: DeckInfo, master: Path, notes_pdf: Path | None = None, threshold: float = 0.85,
                user_fonts: Path | None = None, reference_dir: Path | None = None,
                cancel: threading.Event | None = None, index: FontIndex | None = None) -> FileReport:
    t0 = time.time()
    rep = FileReport(name=info.path.name, path=str(info.path))
    doc = pymupdf.open(str(master))
    try:
        rep.n_slides = doc.page_count
        if not info.ok:
            rep.add("warn", "convert", None, info.error)
        if index is None:
            srcs = [(l, p) for l, p in default_sources() if l != "fonts folder"]
            srcs.insert(0, ("fonts folder", user_fonts if user_fonts is not None else paths.user_fonts_dir()))
            index = FontIndex(srcs)
        if info.ok and info.n_slides != doc.page_count:
            rep.add("fail", "convert", None, f"PDF has {doc.page_count} pages but the deck has {info.n_slides} slides")
        _check_fonts(info, doc, index, rep)
        if info.ok:
            _check_text(info, doc, rep)
            if notes_pdf is not None:
                _check_notes(info, notes_pdf, rep)
            _check_layout(info, doc, rep)
        _check_visual(info, doc, rep, threshold, reference_dir)
        _thumbs(doc, rep)
    finally:
        doc.close()
    rep.seconds = time.time() - t0
    if not rep.findings:
        rep.add("info", "text", None, "no problems found")
    return rep


def _check_fonts(info: DeckInfo, doc, index: FontIndex, rep: FileReport) -> None:
    # 1. requested fonts vs available files
    requested: set[str] = set()
    for fs in info.slide_fonts.values():
        requested |= fs
    for f in sorted(requested, key=str.lower):
        av = index.availability(f)
        rep.fonts_requested[f] = av
        n = norm(f)
        if av in ("fonts folder", "bundled"):
            continue
        if av == "windows":
            if n in STANDARD_WIN:
                continue
            rep.add("warn", "font", None, f"'{f}' is installed in Windows on this PC only - copy its .ttf into the "
                    f"'fonts' folder or it will be substituted on other PCs")
        elif av.startswith("metric:"):
            rep.add("info", "font", None, f"'{f}' has no font file here; LibreOffice uses the metric-compatible "
                    f"'{av[7:]}' (same widths, Vietnamese OK)")
        else:
            rep.add("warn", "font", None, f"font file for '{f}' is MISSING - add its .ttf/.otf to the 'fonts' folder "
                    f"(fallback is used meanwhile)")

    # 2. fonts really drawn in the PDF, per slide
    embedded = {}
    for i in range(doc.page_count):
        for xref, ext, typ, base, name, enc, *_ in doc[i].get_fonts():
            embedded[strip_subset(base)] = ext not in ("n/a", "")
    used_by_slide: dict[int, dict[str, str]] = {}
    for i in range(doc.page_count):
        n = i + 1
        page = doc[i]
        used: dict[str, str] = {}
        tofu: dict[tuple[str, str], str] = {}
        for sp in _pdf_spans(page):
            txt = sp["text"]
            if not txt.strip():
                continue
            raw = strip_subset(sp["font"])
            used.setdefault(raw, txt.strip()[:30])
            miss = index.missing_glyphs(raw, txt)
            if miss:
                tofu[(raw, "".join(sorted(miss)))] = txt.strip()[:30]
            if "�" in txt:
                rep.add("fail", "text", n, f"replacement character U+FFFD in rendered text: '{txt.strip()[:40]}'")
        used_by_slide[n] = used
        for (raw, chars), sample in tofu.items():
            codes = ", ".join(f"U+{ord(c):04X} '{c}'" for c in chars[:6])
            rep.add("fail", "font", n, f"missing glyph(s) {codes} in '{raw}' - will show as empty boxes (text: '{sample}')")
        for raw in used:
            rep.fonts_used.setdefault(raw, [])
            if n not in rep.fonts_used[raw]:
                rep.fonts_used[raw].append(n)
            if embedded.get(raw) is False and norm(raw) not in ALWAYS_OK_USED:
                rep.add("info", "font", n, f"'{raw}' is not embedded in the PDF (standard font)")

        req = info.slide_fonts.get(n, set()) if info.ok else set()
        req_norm = {norm(r) for r in req}
        equiv = {METRIC_EQUIV.get(r) for r in req_norm if METRIC_EQUIV.get(r)}
        used_norm = {norm(u) for u in used}
        for raw, sample in used.items():
            u = norm(raw)
            if not req or u in req_norm or u in ALWAYS_OK_USED:
                continue
            unrendered = sorted(r for r in req if norm(r) not in used_norm and METRIC_EQUIV.get(norm(r)) not in used_norm)
            if u in equiv:
                continue   # metric-compatible stand-in (Carlito for Calibri ...) - already reported once per deck
            rep.add("warn", "font", n, f"drawn with '{raw}' which the slide does not request"
                    + (f" (requested but not used: {', '.join(unrendered)})" if unrendered else "")
                    + f" - e.g. '{sample}'")
    # collapse identical substitution warnings across many slides
    _collapse(rep, "font")


def _collapse(rep: FileReport, kind: str) -> None:
    """Merge findings that differ only by slide number into one 'slides 2, 5, 9' line."""
    groups: dict[tuple, list[int]] = {}
    keep, order = [], []
    for f in rep.findings:
        if f.kind == kind and f.slide is not None and f.level in ("warn", "info"):
            key = (f.level, re.sub(r" - e\.g\. '.*", "", f.msg))
            if key not in groups:
                groups[key] = []
                order.append((key, f))
            groups[key].append(f.slide)
        else:
            keep.append(f)
    for key, f in order:
        sl = sorted(set(groups[key]))
        keep.append(Finding(f.level, f.kind, sl[0], key[1] + (f"  [slides {_fmt(sl)}]" if len(sl) > 1 else "")))
    rep.findings = keep


def _fmt(nums: list[int]) -> str:
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}-{nums[j]}")
        i = j + 1
    return ", ".join(out)


def _check_text(info: DeckInfo, doc, rep: FileReport) -> None:
    for n in range(1, min(info.n_slides, doc.page_count) + 1):
        exp_txt = info.slide_text.get(n, "")
        got_txt = doc[n - 1].get_text("text")
        if "�" in exp_txt:
            rep.add("warn", "text", n, "the PPTX itself already contains U+FFFD (broken character in the source file)")
        if "�" in got_txt:
            pass  # reported with its font by _check_fonts
        exp, got = words_of(exp_txt), words_of(got_txt)
        if not exp:
            continue
        missing, changed, _extra = diff_words(exp, got)
        if changed:
            ex = "; ".join(f"'{a}' became '{b}'" for a, b in changed[:4])
            rep.add("fail", "text", n, f"{len(changed)} word(s) lost or changed diacritics: {ex}")
        if missing:
            frac = len(missing) / len(exp)
            rep.add("fail" if frac >= 0.2 else "warn", "text", n,
                    f"{len(missing)} of {len(exp)} word(s) not found in the PDF, e.g. {', '.join(missing[:5])}")


def _check_notes(info: DeckInfo, notes_pdf: Path, rep: FileReport) -> None:
    nd = pymupdf.open(str(notes_pdf))
    try:
        for n in range(1, min(info.n_slides, nd.page_count) + 1):
            exp = words_of(info.notes_text.get(n, ""))
            if not exp:
                continue
            got = words_of(nd[n - 1].get_text("text"))
            missing, changed, _ = diff_words(exp, got)
            # the notes page also shows the slide, so extra words are expected - only look for loss
            if changed:
                ex = "; ".join(f"'{a}' became '{b}'" for a, b in changed[:4])
                rep.add("fail", "text", n, f"speaker notes: {len(changed)} word(s) lost diacritics: {ex}")
            if missing:
                rep.add("warn", "text", n, f"speaker notes: {len(missing)} word(s) not found, e.g. {', '.join(missing[:5])}")
    finally:
        nd.close()


def _check_layout(info: DeckInfo, doc, rep: FileReport) -> None:
    if not info.slide_w:
        return
    for n in range(1, min(info.n_slides, doc.page_count) + 1):
        page = doc[n - 1]
        sc = page.rect.width / info.slide_w     # points per EMU
        words = [(pymupdf.Rect(w[:4]), _tok(w[4])) for w in page.get_text("words")]
        words = [(r, t) for r, t in words if t]
        # anything drawn outside the slide
        out_of = [t for r, t in words if r.x0 < -1 or r.y0 < -1 or r.x1 > page.rect.x1 + 1 or r.y1 > page.rect.y1 + 1]
        if out_of:
            rep.add("fail", "layout", n, f"{len(out_of)} word(s) extend beyond the slide edge, e.g. {', '.join(out_of[:4])}")
        toks_all = [t for _, t in words]
        used = [False] * len(words)
        for sh in info.shapes.get(n, []):
            if sh.kind == "table" or abs(sh.rot) > 0.5 or sh.w <= 0 or sh.h <= 0:
                continue
            toks = words_of(sh.text)
            if not toks:
                continue
            seq = toks[: min(3, len(toks))]
            x0, y0, x1, y1 = sh.x * sc, sh.y * sc, (sh.x + sh.w) * sc, (sh.y + sh.h) * sc
            cands = [s for s in range(len(words) - len(seq) + 1) if not used[s] and toks_all[s:s + len(seq)] == seq]
            if not cands:
                continue
            ccx, ccy = (x0 + x1) / 2, (y0 + y1) / 2

            def dist(st):   # the same word can occur many times on a slide: take the occurrence nearest to this shape
                r0 = words[st][0]
                return abs((r0.x0 + r0.x1) / 2 - ccx) + abs((r0.y0 + r0.y1) / 2 - ccy)
            pos = min(cands, key=dist)
            end = min(pos + len(toks), len(words))
            for k in range(pos, end):
                used[k] = True
            ur = pymupdf.Rect(words[pos][0])
            for r, _ in words[pos:end]:
                ur |= r
            tol = 3.0
            probs = []
            if ur.y1 > y1 + tol:
                probs.append(f"{ur.y1 - y1:.0f} pt below the bottom")
            if ur.y0 < y0 - tol:
                probs.append(f"{y0 - ur.y0:.0f} pt above the top")
            if sh.wrap:
                if ur.x1 > x1 + tol:
                    probs.append(f"{ur.x1 - x1:.0f} pt past the right edge")
                if ur.x0 < x0 - tol:
                    probs.append(f"{x0 - ur.x0:.0f} pt past the left edge")
            if probs:
                label = f"'{sh.name}'" if sh.name else "a text box"
                rep.add("warn", "layout", n, f"text overflows {label}: {', '.join(probs)} - e.g. '{sh.text.strip()[:30]}'")


def _check_visual(info: DeckInfo, doc, rep: FileReport, threshold: float, reference_dir: Path | None) -> None:
    ref_path = find_reference(Path(info.path).stem, reference_dir)
    if ref_path is None:
        return
    ref = pymupdf.open(str(ref_path))
    try:
        rep.visual_checked = True
        total = doc.page_count
        visible = [n for n in range(1, total + 1) if n not in info.hidden]
        if ref.page_count == total:
            mapping = {n: n - 1 for n in range(1, total + 1)}
        elif ref.page_count == len(visible):
            mapping = {n: k for k, n in enumerate(visible)}
        else:
            mapping = {n: k for k, n in enumerate(visible[: ref.page_count])}
            rep.add("warn", "visual", None, f"reference '{ref_path.name}' has {ref.page_count} pages, deck has {total} "
                    f"({len(visible)} visible) - compared the first {len(mapping)} visible slides in order")
        scores = []
        scale = (1.0, 0.0, 0.0)
        items = list(mapping.items())
        if items and _slide_area(ref[items[0][1]], doc[items[0][0] - 1]) is not None:
            pick = sorted({0, len(items) // 2, len(items) - 1})
            scale = _best_scale([(doc[items[i][0] - 1], ref[items[i][1]]) for i in pick])
            rep.add("info", "visual", None, f"reference is a printed sheet; slide area inside it auto-detected "
                    f"(scale {scale[0]:.3f}, offset {scale[1]:+.3f}/{scale[2]:+.3f})")
        for n, k in mapping.items():
            ours, theirs = doc[n - 1], ref[k]
            a = _gray(ours, 640)
            area = _shrink(_slide_area(theirs, ours), scale)
            b = _gray(theirs, 640, area)
            if b.shape != a.shape:
                from PIL import Image
                b = np.asarray(Image.fromarray(b).resize((a.shape[1], a.shape[0]), Image.LANCZOS))
            s = ssim(a, b)
            scores.append(s)
            if s < threshold:
                lvl = "fail" if s < 0.5 else "warn"
                rep.add(lvl, "visual", n, f"differs from the PowerPoint reference: SSIM {s:.3f} (threshold {threshold:.2f})")
                rep.thumbs.setdefault(n, {})["ref"] = _png(theirs, 360, area)
        if scores:
            rep.add("info", "visual", None, f"visual check vs reference: {len(scores)} page(s), mean SSIM {np.mean(scores):.3f}, "
                    f"min {min(scores):.3f}")
    finally:
        ref.close()


def _thumbs(doc, rep: FileReport) -> None:
    for f in rep.findings:
        if f.slide and f.level in ("warn", "fail") and f.kind != "convert":
            rep.thumbs.setdefault(f.slide, {})
    for n, d in rep.thumbs.items():
        if "ours" not in d and 1 <= n <= doc.page_count:
            d["ours"] = _png(doc[n - 1], 360)
