"""Inventory of fonts: which family names exist where (app 'fonts' folder / bundled with LibreOffice / Windows).

Names are read with fontTools and cached (path + mtime + size) in <app>/cache/fontindex.json.
"""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

from . import paths

FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}
_STYLE_TAILS = ("regular", "bold", "italic", "oblique", "psmt", "mt", "ps")

# Fonts that LibreOffice replaces with a metric-compatible, Vietnamese-capable bundled font.
METRIC_EQUIV = {
    "calibri": "carlito", "cambria": "caladea", "arial": "liberationsans", "arialnarrow": "liberationsansnarrow",
    "timesnewroman": "liberationserif", "couriernew": "liberationmono", "helvetica": "liberationsans",
    "times": "liberationserif",
}


def norm(name: str) -> str:
    """Normalise a font family / PostScript name so 'Arial-BoldMT', 'Arial' and 'ArialMT' compare equal."""
    name = re.sub(r"^[A-Za-z]{6}\+", "", name or "")
    s = re.sub(r"[^a-z0-9]", "", name.lower())
    changed = True
    while changed and len(s) > 3:
        changed = False
        for t in _STYLE_TAILS:
            if s.endswith(t) and len(s) > len(t) + 2:
                s = s[: -len(t)]
                changed = True
    return s


def strip_subset(name: str) -> str:
    return re.sub(r"^[A-Z]{6}\+", "", name or "")


def _font_names(path: Path) -> list[str]:
    from fontTools.ttLib import TTFont, TTCollection
    names: list[str] = []

    def grab(f):
        try:
            for rec in f["name"].names:
                if rec.nameID in (1, 4, 6, 16, 21):
                    try:
                        s = rec.toUnicode().strip()
                    except Exception:
                        continue
                    if s:
                        names.append(s)
        except Exception:
            pass

    try:
        if path.suffix.lower() in (".ttc", ".otc"):
            coll = TTCollection(str(path), lazy=True)
            for f in coll.fonts:
                grab(f)
            coll.close()
        else:
            f = TTFont(str(path), lazy=True)
            grab(f)
            f.close()
    except Exception:
        pass
    return sorted(set(names))


def default_sources() -> list[tuple[str, Path]]:
    srcs = [("fonts folder", paths.user_fonts_dir()), ("bundled", paths.bundled_fonts_dir()),
            ("windows", paths.system_fonts_dir())]
    la = os.environ.get("LOCALAPPDATA")
    if la:
        srcs.append(("windows (user)", Path(la) / "Microsoft" / "Windows" / "Fonts"))
    return srcs


class FontIndex:
    def __init__(self, sources: list[tuple[str, Path]] | None = None, use_cache: bool = True):
        self.sources = default_sources() if sources is None else sources
        self.by_norm: dict[str, list[tuple[str, Path]]] = {}
        self.files: dict[str, list[str]] = {}
        self._cmaps: dict[str, set[int]] = {}
        self._build(use_cache)

    def _build(self, use_cache: bool) -> None:
        cache_file = paths.cache_dir() / "fontindex.json"
        cache: dict = {}
        if use_cache:
            try:
                cache = json.loads(cache_file.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                cache = {}
        new_cache: dict = {}
        for label, d in self.sources:
            if not d.is_dir():
                continue
            for f in d.rglob("*") if label == "fonts folder" else d.iterdir():
                if not f.is_file() or f.suffix.lower() not in FONT_EXTS:
                    continue
                try:
                    st = f.stat()
                except OSError:
                    continue
                key = str(f)
                hit = cache.get(key)
                if hit and hit[0] == st.st_mtime_ns and hit[1] == st.st_size:
                    names = hit[2]
                else:
                    names = _font_names(f)
                new_cache[key] = [st.st_mtime_ns, st.st_size, names]
                self.files[key] = names
                for n in names:
                    self.by_norm.setdefault(norm(n), []).append((label, f))
        if use_cache:
            try:
                cache_file.write_text(json.dumps(new_cache, ensure_ascii=False), encoding="utf-8")
            except OSError:
                pass

    # ---- queries
    def where(self, family: str) -> list[tuple[str, Path]]:
        return self.by_norm.get(norm(family), [])

    def has(self, family: str) -> bool:
        return bool(self.where(family))

    def availability(self, family: str) -> str:
        """'fonts folder' | 'bundled' | 'windows' | 'metric:<font>' | 'missing'.  First match wins in that order."""
        hits = {lbl for lbl, _ in self.where(family)}
        for lbl in ("fonts folder", "bundled"):
            if lbl in hits:
                return lbl
        if hits & {"windows", "windows (user)"}:
            return "windows"
        eq = METRIC_EQUIV.get(norm(family))
        if eq and eq in self.by_norm:
            return "metric:" + eq
        return "missing"

    def cmap(self, path: Path) -> set[int]:
        key = str(path)
        if key not in self._cmaps:
            from fontTools.ttLib import TTFont, TTCollection
            cps: set[int] = set()
            try:
                if path.suffix.lower() in (".ttc", ".otc"):
                    fonts = TTCollection(str(path), lazy=True).fonts
                else:
                    fonts = [TTFont(str(path), lazy=True)]
                for f in fonts:
                    cps.update((f.getBestCmap() or {}).keys())
            except Exception:
                pass
            self._cmaps[key] = cps
        return self._cmaps[key]

    def missing_glyphs(self, family: str, text: str) -> set[str]:
        """Characters of text that no installed file of that family can draw. Empty set if family unknown."""
        files = [p for _, p in self.where(family)]
        if not files:
            return set()
        have: set[int] = set()
        for p in files:
            have |= self.cmap(p)
        if not have:
            return set()
        return {c for c in set(text) if not c.isspace() and ord(c) not in have and ord(c) > 0x20
                and not (0xE000 <= ord(c) <= 0xF8FF)}
