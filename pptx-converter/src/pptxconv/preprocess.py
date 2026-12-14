"""Work-copy fixes applied before LibreOffice sees the file (the original is never touched).

ole_to_pictures: PowerPoint shows an embedded Word/Excel object as its cached preview picture; LibreOffice instead
re-opens the embedded document and squeezes it into the frame (overlapping, compressed text). Replacing the
embedded object by its preview picture reproduces what PowerPoint displays.
"""
from __future__ import annotations

import copy
import shutil
import zipfile
from pathlib import Path

from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
P, A, MC = "{%s}" % NS["p"], "{%s}" % NS["a"], "{%s}" % NS["mc"]


def _frame_to_pic(frame, used: list | None = None) -> bool:
    """Turn a p:graphicFrame holding an OLE object into a p:pic using its preview image."""
    if frame.find(".//p:oleObj", NS) is None:
        return False
    # the preview picture sits in the mc:Fallback branch (or directly inside oleObj)
    pic = frame.find(".//p:oleObj//p:pic", NS)
    blip_fill = pic.find("p:blipFill", NS) if pic is not None else None
    if blip_fill is None:
        return False
    cnv = frame.find("p:nvGraphicFramePr/p:cNvPr", NS)
    xfrm = frame.find("p:xfrm", NS)
    if xfrm is None:
        return False
    new = etree.Element(P + "pic", nsmap=frame.nsmap)
    nv = etree.SubElement(new, P + "nvPicPr")
    c = etree.SubElement(nv, P + "cNvPr")
    c.set("id", cnv.get("id", "0") if cnv is not None else "0")
    c.set("name", (cnv.get("name", "Object") if cnv is not None else "Object") + " (preview)")
    etree.SubElement(nv, P + "cNvPicPr")
    etree.SubElement(nv, P + "nvPr")
    new.append(copy.deepcopy(blip_fill))
    blip = blip_fill.find("a:blip", NS)
    if used is not None and blip is not None:
        used.append(blip.get("{%s}embed" % NS["r"]))
    sp = etree.SubElement(new, P + "spPr")
    xf = etree.SubElement(sp, A + "xfrm")
    for child in xfrm:
        xf.append(copy.deepcopy(child))
    geom = etree.SubElement(sp, A + "prstGeom")
    geom.set("prst", "rect")
    etree.SubElement(geom, A + "avLst")
    frame.getparent().replace(frame, new)
    return True


def _fix_part(xml: bytes, used: list | None = None) -> tuple[bytes, int]:
    root = etree.fromstring(xml)
    n = 0
    for frame in list(root.iter(P + "graphicFrame")):
        if frame.find(".//p:oleObj", NS) is not None and _frame_to_pic(frame, used):
            n += 1
    if n:  # the VML legacy drawing re-describes the same OLE shapes and LibreOffice would draw them again
        for ld in root.findall("p:legacyDrawing", NS):
            root.remove(ld)
    return (etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True) if n else xml), n


def _render_vector(data: bytes) -> bytes | None:
    """EMF/WMF -> PNG with Windows' own GDI renderer (the one PowerPoint uses). None if unavailable."""
    try:
        import io
        from PIL import Image
        im = Image.open(io.BytesIO(data))
        if im.format != "WMF":
            return None
        im.load(dpi=300)   # ~2000 px wide for a typical slide-sized object
        buf = io.BytesIO()
        im.convert("RGB").save(buf, "PNG")
        return buf.getvalue()
    except Exception:
        return None


def ole_to_pictures(path: Path) -> int:
    """Rewrite the OOXML file at path in place. Returns the number of objects replaced (0 = file untouched)."""
    import posixpath
    import re
    try:
        zin = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        return 0
    total = 0
    out: dict[str, bytes] = {}
    new_media: dict[str, bytes] = {}
    with zin:
        names = zin.namelist()
        for name in names:
            data = zin.read(name)
            if name.startswith("ppt/slides/slide") and name.endswith(".xml") and b"oleObj" in data:
                used: list = []
                try:
                    data, n = _fix_part(data, used)
                    total += n
                except Exception:
                    n = 0
                if n and used:
                    rels_name = "ppt/slides/_rels/" + posixpath.basename(name) + ".rels"
                    if rels_name in names:
                        rels = zin.read(rels_name).decode("utf8")
                        for rid in set(used):
                            m = re.search(r'<Relationship\b[^>]*\bId="%s"[^>]*>' % re.escape(rid), rels)
                            t = re.search(r'Target="([^"]+\.(?:emf|wmf))"', m.group(0), re.I) if m else None
                            if not t:
                                continue
                            media = posixpath.normpath(posixpath.join("ppt/slides", t.group(1)))
                            png = _render_vector(zin.read(media)) if media in names else None
                            if png:
                                new_name = f"ppt/media/pptxconv_ole_{len(new_media) + 1}.png"
                                new_media[new_name] = png
                                rels = rels.replace(m.group(0), m.group(0).replace(t.group(1), "../media/" + posixpath.basename(new_name)))
                        # drop the now-unused OLE / embedded-package / VML relationships so nothing re-creates the object
                        rels = re.sub(r'<Relationship\b[^>]*\bType="[^"]*/(?:oleObject|package|vmlDrawing)"[^>]*/>', "", rels)
                        out[rels_name] = rels.encode("utf8")
            out.setdefault(name, data)
            if name in out and name.startswith("ppt/slides/slide"):
                out[name] = data
        if new_media:
            ct = out.get("[Content_Types].xml", zin.read("[Content_Types].xml")).decode("utf8")
            if 'Extension="png"' not in ct and "Extension='png'" not in ct:
                ct = ct.replace("<Default ", '<Default Extension="png" ContentType="image/png"/><Default ', 1)
            out["[Content_Types].xml"] = ct.encode("utf8")
        out.update(new_media)
    if total:
        tmp = path.with_name(path.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in out.items():
                zout.writestr(name, data)
        shutil.move(str(tmp), str(path))
    return total
