"""Self-contained HTML (+ JSON) report for a verification batch."""
from __future__ import annotations

import base64
import html
import json
from datetime import datetime
from pathlib import Path

from . import __version__, paths
from .verify import FileReport

CSS = """
body{font:14px/1.45 Segoe UI,Arial,sans-serif;margin:24px;color:#1b1f23;background:#fafbfc}
h1{margin:0 0 4px}h2{margin:28px 0 6px;font-size:18px}.muted{color:#6a737d}
table{border-collapse:collapse;width:100%;margin:8px 0;background:#fff}
th,td{border:1px solid #e1e4e8;padding:5px 9px;text-align:left;vertical-align:top}th{background:#f1f3f5}
.pass{color:#137333;font-weight:600}.warn{color:#b06000;font-weight:600}.fail{color:#c5221f;font-weight:600}
.badge{display:inline-block;padding:1px 9px;border-radius:10px;color:#fff;font-weight:600;font-size:12px}
.b-pass{background:#1e8e3e}.b-warn{background:#e37400}.b-fail{background:#d93025}.b-info{background:#5f6368}
.thumbs{display:flex;flex-wrap:wrap;gap:14px;margin:8px 0}
.thumb{background:#fff;border:1px solid #e1e4e8;padding:6px;border-radius:4px}.thumb img{display:block;max-width:360px}
.thumb .cap{font-size:12px;color:#6a737d;margin-top:3px}.sec{margin-left:0}
"""


def _img(b: bytes) -> str:
    return "data:image/png;base64," + base64.b64encode(b).decode()


def _lvl(level: str) -> str:
    return {"info": "info", "warn": "warn", "fail": "fail"}.get(level, "info")


def render_html(reports: list[FileReport], title: str = "PPTX conversion verification") -> str:
    n_fail = sum(r.status == "fail" for r in reports)
    n_warn = sum(r.status == "warn" for r in reports)
    n_pass = len(reports) - n_fail - n_warn
    h = [f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{html.escape(title)}</title><style>{CSS}</style></head><body>",
         f"<h1>{html.escape(title)}</h1><div class='muted'>{datetime.now():%Y-%m-%d %H:%M} &middot; PPTX Converter {__version__}"
         f" &middot; {len(reports)} file(s): <span class='pass'>{n_pass} pass</span>, <span class='warn'>{n_warn} warn</span>, "
         f"<span class='fail'>{n_fail} fail</span></div>",
         "<h2>Summary</h2><table><tr><th>File</th><th>Result</th><th>Slides</th><th>Fail</th><th>Warn</th><th>Visual vs reference</th></tr>"]
    for i, r in enumerate(reports):
        nf = sum(f.level == "fail" for f in r.findings)
        nw = sum(f.level == "warn" for f in r.findings)
        h.append(f"<tr><td><a href='#f{i}'>{html.escape(r.name)}</a></td><td><span class='badge b-{r.status}'>{r.status.upper()}</span></td>"
                 f"<td>{r.n_slides}</td><td>{nf}</td><td>{nw}</td><td>{'checked' if r.visual_checked else 'no reference PDF'}</td></tr>")
    h.append("</table>")
    for i, r in enumerate(reports):
        h.append(f"<h2 id='f{i}'>{html.escape(r.name)} <span class='badge b-{r.status}'>{r.status.upper()}</span></h2>"
                 f"<div class='muted'>{html.escape(r.path)} &middot; {r.seconds:.1f}s</div>")
        order = {"fail": 0, "warn": 1, "info": 2}
        fs = sorted(r.findings, key=lambda f: (order[f.level], f.slide or 0))
        h.append("<table><tr><th>Level</th><th>Check</th><th>Slide</th><th>Finding</th></tr>")
        for f in fs:
            h.append(f"<tr><td><span class='badge b-{_lvl(f.level)}'>{f.level.upper()}</span></td><td>{f.kind}</td>"
                     f"<td>{f.slide or ''}</td><td>{html.escape(f.msg)}</td></tr>")
        h.append("</table>")
        if r.fonts_requested:
            h.append("<table><tr><th>Font requested by the deck</th><th>Where it comes from</th></tr>")
            for f, av in r.fonts_requested.items():
                cls = "pass" if av in ("fonts folder", "bundled", "windows") or av.startswith("metric") else "fail"
                h.append(f"<tr><td>{html.escape(f)}</td><td class='{cls}'>{html.escape(av)}</td></tr>")
            h.append("</table>")
        if r.fonts_used:
            h.append("<table><tr><th>Font drawn in the PDF</th><th>On slides</th></tr>")
            for f, sl in sorted(r.fonts_used.items()):
                h.append(f"<tr><td>{html.escape(f)}</td><td>{html.escape(', '.join(map(str, sorted(sl))))}</td></tr>")
            h.append("</table>")
        if r.thumbs:
            h.append("<div class='thumbs'>")
            for n in sorted(r.thumbs):
                d = r.thumbs[n]
                if "ours" in d:
                    h.append(f"<div class='thumb'><img src='{_img(d['ours'])}'><div class='cap'>slide {n} - converted</div></div>")
                if "ref" in d:
                    h.append(f"<div class='thumb'><img src='{_img(d['ref'])}'><div class='cap'>slide {n} - PowerPoint reference</div></div>")
            h.append("</div>")
    h.append("</body></html>")
    return "\n".join(h)


def write_report(reports: list[FileReport], out_dir: Path | None = None) -> Path:
    out_dir = Path(out_dir) if out_dir else paths.reports_dir()
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    p = out_dir / f"verify-report-{stamp}.html"
    p.write_text(render_html(reports), encoding="utf-8")
    data = [{"file": r.name, "path": r.path, "status": r.status, "slides": r.n_slides,
             "fonts_requested": r.fonts_requested, "fonts_used": r.fonts_used,
             "findings": [{"level": f.level, "check": f.kind, "slide": f.slide, "message": f.msg} for f in r.findings]}
            for r in reports]
    p.with_suffix(".json").write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    return p
