import json
from dataclasses import dataclass, asdict, fields

from . import paths


@dataclass
class Options:
    # formats
    fmt_pdf: bool = True
    fmt_jpeg: bool = False
    fmt_png: bool = False
    # image options
    img_range: str = "all"
    img_width: int = 1920
    jpeg_quality: int = 90
    # pdf options
    pdf_range: str = "all"
    include_hidden: bool = False
    layout: str = "slides"          # slides | handout2|3|4|6|9 | notes
    orientation: str = "auto"       # auto | landscape | portrait
    paper: str = "native"           # native | A4 | Letter
    border: bool = False
    # output
    out_mode: str = "next_to"       # next_to | folder
    out_dir: str = ""
    collision: str = "rename"       # overwrite | skip | rename
    # input
    recursive: bool = True
    # verify
    verify: bool = False
    ssim_threshold: float = 0.85


def load_options() -> Options:
    o = Options()
    try:
        data = json.loads(paths.settings_path().read_text(encoding="utf-8"))
        known = {f.name for f in fields(Options)}
        for k, v in data.get("options", {}).items():
            if k in known:
                setattr(o, k, v)
    except (OSError, ValueError):
        pass
    return o


def load_extra() -> dict:
    try:
        return json.loads(paths.settings_path().read_text(encoding="utf-8")).get("extra", {})
    except (OSError, ValueError):
        return {}


def save_options(o: Options, extra: dict | None = None) -> None:
    try:
        data = {"options": asdict(o), "extra": extra or {}}
        paths.settings_path().write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass
