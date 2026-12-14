"""Reads a PPTX with python-pptx / raw XML: slide count, hidden slides, requested fonts, text, shape geometry."""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
OOXML_EXT = {".pptx", ".pptm", ".ppsx", ".potx"}


@dataclass
class TextShape:
    text: str
    x: float          # EMU, slide coordinates
    y: float
    w: float
    h: float
    rot: float = 0.0
    wrap: bool = True
    kind: str = "shape"   # shape | table | placeholder
    name: str = ""


@dataclass
class DeckInfo:
    path: Path
    ok: bool = True
    error: str = ""
    n_slides: int = 0
    slide_w: float = 0.0   # EMU
    slide_h: float = 0.0
    hidden: set = field(default_factory=set)            # 1-based slide numbers
    theme_fonts: dict = field(default_factory=dict)      # {'major':{'latin':..}, 'minor':{...}}
    fonts_all: dict = field(default_factory=dict)        # font -> sorted list of where ('slide 3', 'theme', 'layout:..')
    slide_fonts: dict = field(default_factory=dict)      # slide no -> set(font)
    slide_text: dict = field(default_factory=dict)       # slide no -> text
    notes_text: dict = field(default_factory=dict)       # slide no -> text
    shapes: dict = field(default_factory=dict)           # slide no -> [TextShape]
    warnings: list = field(default_factory=list)


def _theme_fonts(zf: zipfile.ZipFile) -> dict:
    out: dict = {}
    names = sorted(n for n in zf.namelist() if re.fullmatch(r"ppt/theme/theme\d+\.xml", n))
    if not names:
        return out
    root = etree.fromstring(zf.read(names[0]))
    for which in ("major", "minor"):
        node = root.find(f".//a:{which}Font", NS)
        d = {}
        if node is not None:
            for k in ("latin", "ea", "cs"):
                e = node.find(f"a:{k}", NS)
                if e is not None and e.get("typeface"):
                    d[k] = e.get("typeface")
            viet = node.xpath("a:font[@script='Viet']", namespaces=NS)
            if viet and viet[0].get("typeface"):
                d["viet"] = viet[0].get("typeface")
        out[which] = d
    return out


def _resolve(face: str, theme: dict) -> str | None:
    if not face:
        return None
    if face.startswith("+"):
        m = re.fullmatch(r"\+(mj|mn)-(lt|ea|cs)", face)
        if not m:
            return None
        return theme.get("major" if m.group(1) == "mj" else "minor", {}).get({"lt": "latin", "ea": "ea", "cs": "cs"}[m.group(2)])
    return face


def fonts_in_xml(xml_bytes: bytes, theme: dict) -> set[str]:
    found: set[str] = set()
    try:
        root = etree.fromstring(xml_bytes)
    except etree.XMLSyntaxError:
        return found
    for tag in ("latin", "ea", "cs", "sym"):
        for e in root.iter(A + tag):
            f = _resolve(e.get("typeface", ""), theme)
            if f:
                found.add(f)
    return found


def _group_xf(grp_el) -> tuple[float, float, float, float, float, float, float, float] | None:
    xfrm = grp_el.find(f"{P}grpSpPr/{A}xfrm")
    if xfrm is None:
        return None
    try:
        off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
        choff, chext = xfrm.find(A + "chOff"), xfrm.find(A + "chExt")
        return (float(off.get("x")), float(off.get("y")), float(ext.get("cx")), float(ext.get("cy")),
                float(choff.get("x")), float(choff.get("y")), float(chext.get("cx")), float(chext.get("cy")))
    except (AttributeError, TypeError, ValueError):
        return None


def _walk(shapes, T, out: list[TextShape]) -> None:
    """T = (ax, bx, ay, by): X = ax*x + bx."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
    ax, bx, ay, by = T
    for sh in shapes:
        try:
            st = sh.shape_type
        except Exception:
            st = None
        if st == MSO_SHAPE_TYPE.GROUP:
            g = _group_xf(sh._element)
            if g:
                ox, oy, ex, ey, cx0, cy0, cex, cey = g
                kx = ex / cex if cex else 1.0
                ky = ey / cey if cey else 1.0
                T2 = (ax * kx, ax * (ox - cx0 * kx) + bx, ay * ky, ay * (oy - cy0 * ky) + by)
            else:
                T2 = T
            _walk(sh.shapes, T2, out)
            continue
        try:
            if sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.DATE):
                continue
        except Exception:
            pass
        try:
            x, y, w, h = sh.left, sh.top, sh.width, sh.height
        except Exception:
            x = y = w = h = None
        geo = None if None in (x, y, w, h) else (ax * x + bx, ay * y + by, ax * w, ay * h)
        try:
            rot = float(sh.rotation)
        except Exception:
            rot = 0.0
        if getattr(sh, "has_table", False) and sh.has_table:
            cells = []
            for row in sh.table.rows:
                for c in row.cells:
                    cells.append(c.text_frame.text)
            txt = "\n".join(cells)
            if txt.strip():
                out.append(TextShape(txt, *(geo or (0, 0, 0, 0)), rot=rot, kind="table", name=sh.name))
        elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            txt = sh.text_frame.text
            if txt.strip():
                body = sh._element.find(f".//{A}bodyPr")
                wrap = not (body is not None and body.get("wrap") == "none")
                out.append(TextShape(txt, *(geo or (0, 0, 0, 0)), rot=rot, wrap=wrap, name=sh.name,
                                     kind="placeholder" if getattr(sh, "is_placeholder", False) else "shape"))
                if geo is None:
                    out[-1].w = out[-1].h = 0


def read_deck(path: Path) -> DeckInfo:
    info = DeckInfo(path=Path(path))
    if info.path.suffix.lower() not in OOXML_EXT:
        info.ok = False
        info.error = "not an OOXML file (.ppt/.pps): PPTX-level checks skipped"
        return info
    try:
        from pptx import Presentation
        prs = Presentation(str(path))
        zf = zipfile.ZipFile(path)
    except Exception as e:  # damaged, password protected ...
        info.ok = False
        info.error = f"cannot read PPTX: {e}"
        return info
    with zf:
        info.theme_fonts = _theme_fonts(zf)
        theme = info.theme_fonts
        info.n_slides = len(prs.slides)
        info.slide_w, info.slide_h = float(prs.slide_width), float(prs.slide_height)
        part_to_no = {}
        for i, sl in enumerate(prs.slides, 1):
            part_to_no[str(sl.part.partname).lstrip("/")] = i
            if sl._element.get("show") == "0":
                info.hidden.add(i)
        where: dict[str, set[str]] = {}

        def note(face: str, loc: str):
            where.setdefault(face, set()).add(loc)

        for which, d in theme.items():
            for k, f in d.items():
                if k in ("latin", "ea", "cs", "viet") and f:
                    note(f, "theme")
        for name in zf.namelist():
            if not (name.startswith("ppt/") and name.endswith(".xml")) or name.startswith("ppt/theme/"):
                continue
            if "/_rels/" in name:
                continue
            fs = fonts_in_xml(zf.read(name), theme)
            if not fs:
                continue
            if name in part_to_no:
                loc = f"slide {part_to_no[name]}"
            elif "slideLayouts/" in name:
                loc = "layout"
            elif "slideMasters/" in name:
                loc = "master"
            elif "notes" in name:
                loc = "notes"
            else:
                loc = "other"
            for f in fs:
                note(f, loc)
        info.fonts_all = {f: sorted(v, key=lambda s: (not s.startswith("slide"), s)) for f, v in where.items()}

        for i, sl in enumerate(prs.slides, 1):
            fonts = fonts_in_xml(etree.tostring(sl._element), theme)
            try:
                fonts |= fonts_in_xml(etree.tostring(sl.slide_layout._element), theme)
                fonts |= fonts_in_xml(etree.tostring(sl.slide_layout.slide_master._element), theme)
            except Exception:
                pass
            for k in ("major", "minor"):  # default fonts apply to any run without an explicit one
                if theme.get(k, {}).get("latin"):
                    fonts.add(theme[k]["latin"])
            info.slide_fonts[i] = fonts
            shapes: list[TextShape] = []
            try:
                _walk(sl.shapes, (1.0, 0.0, 1.0, 0.0), shapes)
            except Exception as e:
                info.warnings.append(f"slide {i}: shapes not fully read ({e})")
            info.shapes[i] = shapes
            info.slide_text[i] = "\n".join(s.text for s in shapes)
            try:
                info.notes_text[i] = sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and \
                    sl.notes_slide.notes_text_frame is not None else ""
            except Exception:
                info.notes_text[i] = ""
    return info
