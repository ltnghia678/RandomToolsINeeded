"""'scan-fonts': list every font the PPTX files request and which .ttf files are missing."""
from __future__ import annotations

import shutil
from pathlib import Path

from . import paths
from .fontinv import FontIndex, default_sources, norm
from .pptxinfo import read_deck
from .verify import STANDARD_WIN


def scan(files: list[Path], user_fonts: Path | None = None) -> tuple[list[dict], FontIndex]:
    """Returns rows: {font, used_in:[files], where:[...], availability, standard_windows, files:[paths in Windows]}"""
    uf = user_fonts if user_fonts is not None else paths.user_fonts_dir()
    srcs = [(l, p) for l, p in default_sources() if l != "fonts folder"]
    srcs.insert(0, ("fonts folder", uf))
    index = FontIndex(srcs)
    rows: dict[str, dict] = {}
    for f in files:
        info = read_deck(f)
        if not info.ok:
            rows.setdefault(f"(unreadable) {f.name}", {"font": f"(unreadable) {f.name}", "used_in": [f.name],
                                                       "where": [info.error], "availability": "n/a", "standard_windows": False,
                                                       "win_files": []})
            continue
        for font, where in info.fonts_all.items():
            r = rows.setdefault(font, {"font": font, "used_in": [], "where": [], "availability": "", "standard_windows": False,
                                       "win_files": []})
            if f.name not in r["used_in"]:
                r["used_in"].append(f.name)
            for w in where:
                if w not in r["where"]:
                    r["where"].append(w)
    for font, r in rows.items():
        if r["availability"] == "n/a":
            continue
        r["availability"] = index.availability(font)
        r["standard_windows"] = norm(font) in STANDARD_WIN
        r["win_files"] = [str(p) for lbl, p in index.where(font) if lbl.startswith("windows")]
    return sorted(rows.values(), key=lambda r: r["font"].lower()), index


def copy_system_fonts(rows: list[dict], dest: Path, only_standard: bool = False) -> list[str]:
    """Copy the Windows font files for fonts that are 'windows'-only into the app's fonts folder."""
    dest.mkdir(parents=True, exist_ok=True)
    copied: list[str] = []
    for r in rows:
        if r["availability"] != "windows" or (only_standard and not r["standard_windows"]):
            continue
        for src in r["win_files"]:
            s = Path(src)
            t = dest / s.name
            if not t.exists():
                shutil.copyfile(s, t)
                copied.append(s.name)
    return copied


def format_table(rows: list[dict]) -> str:
    out = []
    w = max([len(r["font"]) for r in rows] + [10])
    out.append(f"{'FONT'.ljust(w)}  STATUS")
    out.append("-" * (w + 60))
    for r in rows:
        a = r["availability"]
        if a in ("fonts folder", "bundled"):
            status = f"OK - in {a}"
        elif a == "windows":
            status = ("OK - standard Windows font (on every Windows PC)" if r["standard_windows"]
                      else "ONLY in Windows here - copy the .ttf into 'fonts' to make it portable")
        elif a.startswith("metric:"):
            status = f"no file; LibreOffice uses metric-compatible '{a[7:]}'"
        elif a == "n/a":
            status = r["where"][0] if r["where"] else "unreadable"
        else:
            status = "MISSING - drop its .ttf/.otf into the 'fonts' folder"
        used = ", ".join(r["used_in"][:3]) + (f" +{len(r['used_in']) - 3}" if len(r["used_in"]) > 3 else "")
        out.append(f"{r['font'].ljust(w)}  {status}")
        out.append(f"{''.ljust(w)}    used in: {used}; {', '.join(r['where'][:6])}")
    missing = [r["font"] for r in rows if r["availability"] == "missing"]
    out.append("")
    if missing:
        out.append("MISSING font files (put each family's .ttf/.otf, regular + bold + italic, into the 'fonts' folder):")
        out += [f"  - {m}" for m in missing]
    else:
        out.append("No missing font files.")
    return "\n".join(out)
