"""Builds the final PDF (layouts, paper, orientation, border) and image folders from the 'master' PDF
(one page per slide, same order as the deck) using PyMuPDF."""
from __future__ import annotations

from pathlib import Path

import pymupdf

PAPERS = {"A4": (595.276, 841.89), "Letter": (612.0, 792.0)}
HANDOUT_GRID = {  # layout -> (columns, rows)   (PowerPoint: slides fill rows left-to-right)
    "handout2": (1, 2), "handout3": (1, 3), "handout4": (2, 2), "handout6": (2, 3), "handout9": (3, 3),
}
LAYOUTS = ["slides", "handout2", "handout3", "handout4", "handout6", "handout9", "notes"]
MARGIN = 36.0
BORDER_W = 0.75


def _fit(src_w: float, src_h: float, box: pymupdf.Rect) -> pymupdf.Rect:
    s = min(box.width / src_w, box.height / src_h)
    w, h = src_w * s, src_h * s
    cx, cy = (box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2
    return pymupdf.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)


def _page_size(paper: str, orientation: str, default_landscape: bool, native: tuple[float, float]) -> tuple[float, float]:
    if paper in PAPERS:
        w, h = PAPERS[paper]
    else:
        w, h = native
    landscape = {"landscape": True, "portrait": False}.get(orientation, default_landscape)
    if paper in PAPERS:
        w, h = (max(w, h), min(w, h)) if landscape else (min(w, h), max(w, h))
    return w, h


def build_pdf(master: Path, notes_pdf: Path | None, pages: list[int], layout: str, orientation: str,
              paper: str, border: bool, out_path: Path) -> int:
    """pages = 1-based slide numbers to include (already hidden-filtered). Returns page count written."""
    src = pymupdf.open(str(master))
    out = pymupdf.open()
    try:
        idx = [p - 1 for p in pages if 1 <= p <= src.page_count]
        if not idx:
            raise ValueError("no slides selected")
        if layout == "slides":
            _layout_slides(src, out, idx, orientation, paper, border)
        elif layout in HANDOUT_GRID:
            _layout_handout(src, out, idx, layout, orientation, paper, border)
        elif layout == "notes":
            if notes_pdf is None:
                raise ValueError("notes pages were not produced")
            nsrc = pymupdf.open(str(notes_pdf))
            try:
                _layout_notes(nsrc, out, idx, orientation, paper, border)
            finally:
                nsrc.close()
        else:
            raise ValueError(f"unknown layout {layout}")
        out.set_metadata({"producer": "PPTX Converter (LibreOffice + PyMuPDF)", "title": out_path.stem})
        tmp = out_path.with_name(out_path.name + ".part")
        out.save(str(tmp), garbage=3, deflate=True)
        n = out.page_count
    finally:
        out.close()
        src.close()
    tmp.replace(out_path)
    return n


def _layout_slides(src, out, idx, orientation, paper, border):
    first = src[idx[0]].rect
    native = (first.width, first.height)
    for i in idx:
        sp = src[i]
        sw, sh = sp.rect.width, sp.rect.height
        if paper == "native" or paper not in PAPERS:
            if orientation in ("landscape", "portrait") and (sw >= sh) != (orientation == "landscape"):
                # rotate the whole page area to honour the requested orientation
                pw, ph = sh, sw
                page = out.new_page(width=pw, height=ph)
                page.show_pdf_page(_fit(sw, sh, page.rect), src, i)
                box = _fit(sw, sh, page.rect)
            else:
                page = out.new_page(width=sw, height=sh)
                page.show_pdf_page(page.rect, src, i)
                box = page.rect
        else:
            pw, ph = _page_size(paper, orientation, sw >= sh, native)
            page = out.new_page(width=pw, height=ph)
            avail = pymupdf.Rect(MARGIN, MARGIN, pw - MARGIN, ph - MARGIN)
            box = _fit(sw, sh, avail)
            page.show_pdf_page(box, src, i)
        if border:
            r = box + (BORDER_W / 2, BORDER_W / 2, -BORDER_W / 2, -BORDER_W / 2)
            page.draw_rect(r, color=(0, 0, 0), width=BORDER_W)


def _layout_handout(src, out, idx, layout, orientation, paper, border):
    cols, rows = HANDOUT_GRID[layout]
    per = cols * rows
    first = src[idx[0]].rect
    pw, ph = _page_size(paper if paper in PAPERS else "A4", orientation, False, (first.width, first.height))
    gap = 14.0
    # handout3 keeps the right-hand 45% of the page for note lines, like PowerPoint
    usable_w = (pw - 2 * MARGIN) * (0.55 if layout == "handout3" else 1.0)
    cell_w = (usable_w - gap * (cols - 1)) / cols
    cell_h = (ph - 2 * MARGIN - gap * (rows - 1)) / rows
    for start in range(0, len(idx), per):
        page = out.new_page(width=pw, height=ph)
        for k, i in enumerate(idx[start:start + per]):
            r, c = divmod(k, cols)
            cell = pymupdf.Rect(MARGIN + c * (cell_w + gap), MARGIN + r * (cell_h + gap),
                                MARGIN + c * (cell_w + gap) + cell_w, MARGIN + r * (cell_h + gap) + cell_h)
            sp = src[i]
            box = _fit(sp.rect.width, sp.rect.height, cell)
            page.show_pdf_page(box, src, i)
            if border:
                page.draw_rect(box + (BORDER_W / 2, BORDER_W / 2, -BORDER_W / 2, -BORDER_W / 2),
                               color=(0, 0, 0), width=BORDER_W)
            if layout == "handout3":
                x0 = MARGIN + usable_w + 24
                y = box.y0 + box.height * 0.22
                for _ in range(5):
                    page.draw_line((x0, y), (pw - MARGIN, y), color=(0.6, 0.6, 0.6), width=0.5)
                    y += box.height * 0.17


def _layout_notes(nsrc, out, idx, orientation, paper, border):
    for i in idx:
        if i >= nsrc.page_count:
            continue
        sp = nsrc[i]
        sw, sh = sp.rect.width, sp.rect.height
        if paper in PAPERS:
            pw, ph = _page_size(paper, orientation, False, (sw, sh))
            page = out.new_page(width=pw, height=ph)
            box = _fit(sw, sh, pymupdf.Rect(0, 0, pw, ph))
        else:
            if orientation == "landscape":
                page = out.new_page(width=sh, height=sw)
                box = _fit(sw, sh, page.rect)
            else:
                page = out.new_page(width=sw, height=sh)
                box = page.rect
        page.show_pdf_page(box, nsrc, i)
        if border:
            page.draw_rect(box + (BORDER_W / 2, BORDER_W / 2, -BORDER_W / 2, -BORDER_W / 2),
                           color=(0, 0, 0), width=BORDER_W)


def export_images(master: Path, pages: list[int], out_dir: Path, fmt: str, width_px: int,
                  jpeg_quality: int, total: int, collision_overwrite: bool = True) -> list[Path]:
    """fmt 'jpeg' or 'png'. File names Slide01.jpg ... (digits sized to the deck length, at least 2)."""
    digits = max(2, len(str(total)))
    ext = "jpg" if fmt == "jpeg" else "png"
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(master))
    written: list[Path] = []
    try:
        for n in pages:
            page = doc[n - 1]
            z = width_px / page.rect.width
            pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
            target = out_dir / f"Slide{n:0{digits}d}.{ext}"
            tmp = target.with_name(target.name + ".part")
            if fmt == "jpeg":
                pix.save(str(tmp), output="jpeg", jpg_quality=int(jpeg_quality))
            else:
                pix.save(str(tmp), output="png")
            tmp.replace(target)
            written.append(target)
    finally:
        doc.close()
    return written
