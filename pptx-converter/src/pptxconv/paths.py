"""Locations of everything the app needs. Works from source and from the PyInstaller folder."""
import os
import sys
import tempfile
from pathlib import Path


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def lo_dir() -> Path:
    return app_dir() / "lo"


def soffice_exe() -> Path:
    return lo_dir() / "program" / "soffice.exe"


def bundled_fonts_dir() -> Path:
    return lo_dir() / "share" / "fonts" / "truetype"


def user_fonts_dir() -> Path:
    return app_dir() / "fonts"


def profile_template_dir() -> Path:
    """Folder holding 'user/registrymodifications.xcu' (font substitutions etc.)."""
    p = app_dir() / "resources" / "profile_template"
    if p.exists():
        return p
    return Path(__file__).resolve().parents[2] / "resources" / "profile_template"


def reference_dir() -> Path:
    return app_dir() / "reference"


def test_dir() -> Path:
    return app_dir() / "test"


def system_fonts_dir() -> Path:
    return Path(os.environ.get("WINDIR") or "C:/Windows") / "Fonts"


def writable_dir(name: str) -> Path:
    """app_dir/<name>, or a temp-dir fallback when the app folder is read-only (e.g. locked USB)."""
    p = app_dir() / name
    try:
        p.mkdir(parents=True, exist_ok=True)
        probe = p / ".write_test"
        probe.write_text("x")
        probe.unlink()
        return p
    except OSError:
        q = Path(tempfile.gettempdir()) / "pptxconv" / name
        q.mkdir(parents=True, exist_ok=True)
        return q


def logs_dir() -> Path:
    return writable_dir("logs")


def reports_dir() -> Path:
    return writable_dir("reports")


def cache_dir() -> Path:
    return writable_dir("cache")


def settings_path() -> Path:
    return writable_dir(".") / "settings.json"
