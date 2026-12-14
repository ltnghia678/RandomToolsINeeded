"""Command line: convert / verify / scan-fonts.   Exit codes: 0 ok, 1 verification failed (or any file failed), 2 usage error."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__, paths
from .engine import Engine, collect_files
from .pdfops import LAYOUTS
from .settings import Options


def _utf8() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _inputs(ns, default_test: bool) -> list[Path]:
    items = list(ns.paths)
    if not items and default_test:
        items = [str(paths.test_dir())]
    files = collect_files(items, recursive=not getattr(ns, "no_recursive", False))
    if not files:
        print(f"No presentation files found in: {', '.join(items) or '(nothing given)'}", file=sys.stderr)
    return files


def _printer(e: dict) -> None:
    if e["type"] == "log":
        print(e["text"], flush=True)


def cmd_convert(ns) -> int:
    files = _inputs(ns, False)
    if not files:
        return 2
    o = Options(fmt_pdf=ns.pdf or not (ns.jpeg or ns.png), fmt_jpeg=ns.jpeg, fmt_png=ns.png, img_range=ns.img_range,
                img_width=ns.width, jpeg_quality=ns.quality, pdf_range=ns.pdf_range, include_hidden=ns.hidden,
                layout=ns.layout, orientation=ns.orientation, paper=ns.paper, border=ns.border,
                out_mode="folder" if ns.out else "next_to", out_dir=ns.out or "", collision=ns.collision,
                verify=ns.verify, ssim_threshold=ns.threshold)
    eng = Engine(o, _printer, user_fonts=Path(ns.fonts_dir) if ns.fonts_dir else None)
    results = eng.run(files)
    if ns.verify:
        _write_reports([r.report for r in results if r.report])
    bad = [r for r in results if r.status == "fail"]
    print(f"\nDone: {sum(r.status in ('ok', 'warn') for r in results)} converted, {len(bad)} failed, "
          f"{sum(r.status == 'skipped' for r in results)} skipped.  Log: {eng.log_path}")
    return 1 if bad else 0


def _write_reports(reports) -> Path | None:
    if not reports:
        return None
    from .report import write_report
    p = write_report(reports, None)
    print(f"Report: {p}")
    return p


def cmd_verify(ns) -> int:
    files = _inputs(ns, True)
    if not files:
        return 2
    o = Options(fmt_pdf=False, verify=True, ssim_threshold=ns.threshold)
    eng = Engine(o, _printer, user_fonts=Path(ns.fonts_dir) if ns.fonts_dir else None)
    results = eng.run(files)
    reports = []
    for r in results:
        if r.report is None:
            from .verify import FileReport
            fr = FileReport(name=r.path.name, path=str(r.path))
            fr.add("fail", "convert", None, "; ".join(r.messages) or "conversion failed")
            r.report = fr
        reports.append(r.report)
    p = _write_reports(reports) if not ns.report_dir else None
    if ns.report_dir:
        from .report import write_report
        p = write_report(reports, Path(ns.report_dir))
        print(f"Report: {p}")
    print()
    worst = 0
    for rep in reports:
        print(f"[{rep.status.upper():4}] {rep.name}   ({sum(f.level == 'fail' for f in rep.findings)} fail, "
              f"{sum(f.level == 'warn' for f in rep.findings)} warn)")
        worst = max(worst, {"pass": 0, "warn": 1, "fail": 2}[rep.status])
    if worst == 2 or (ns.strict and worst == 1):
        return 1
    return 0


def cmd_scan(ns) -> int:
    from . import fontscan
    files = _inputs(ns, True)
    if not files:
        return 2
    uf = Path(ns.fonts_dir) if ns.fonts_dir else None
    rows, _ = fontscan.scan(files, uf)
    print(fontscan.format_table(rows))
    if ns.copy_system:
        copied = fontscan.copy_system_fonts(rows, uf or paths.user_fonts_dir(), only_standard=ns.only_standard)
        print(f"\nCopied {len(copied)} font file(s) from Windows into {uf or paths.user_fonts_dir()}: {', '.join(copied) or '-'}")
        print("(Check the font licences before sharing the folder with other people.)")
    out = paths.reports_dir() / "fonts-scan.txt"
    out.write_text(fontscan.format_table(rows), encoding="utf-8")
    print(f"\nSaved: {out}")
    return 0


def main(argv: list[str] | None = None) -> int:
    _utf8()
    ap = argparse.ArgumentParser(prog="pptx-cli", description=f"PPTX Converter {__version__} - offline PPTX to PDF/images")
    sub = ap.add_subparsers(dest="cmd", required=True)

    c = sub.add_parser("convert", help="convert presentations")
    c.add_argument("paths", nargs="+")
    c.add_argument("--pdf", action="store_true"); c.add_argument("--jpeg", action="store_true"); c.add_argument("--png", action="store_true")
    c.add_argument("--img-range", default="all"); c.add_argument("--width", type=int, default=1920)
    c.add_argument("--quality", type=int, default=90)
    c.add_argument("--pdf-range", default="all"); c.add_argument("--hidden", action="store_true", help="include hidden slides")
    c.add_argument("--layout", choices=LAYOUTS, default="slides")
    c.add_argument("--orientation", choices=["auto", "landscape", "portrait"], default="auto")
    c.add_argument("--paper", choices=["native", "A4", "Letter"], default="native")
    c.add_argument("--border", action="store_true")
    c.add_argument("--out", help="output folder (default: next to each source)")
    c.add_argument("--collision", choices=["overwrite", "skip", "rename"], default="rename")
    c.add_argument("--no-recursive", action="store_true")
    c.add_argument("--verify", action="store_true"); c.add_argument("--threshold", type=float, default=0.85)
    c.add_argument("--fonts-dir")
    c.set_defaults(fn=cmd_convert)

    v = sub.add_parser("verify", help="convert and check fonts / text / layout; HTML report; exit 1 on failure")
    v.add_argument("paths", nargs="*", help="files or folders (default: the 'test' folder next to the app)")
    v.add_argument("--threshold", type=float, default=0.85, help="SSIM threshold for the reference comparison")
    v.add_argument("--strict", action="store_true", help="treat warnings as failures")
    v.add_argument("--report-dir"); v.add_argument("--fonts-dir"); v.add_argument("--no-recursive", action="store_true")
    v.set_defaults(fn=cmd_verify)

    s = sub.add_parser("scan-fonts", help="list fonts the files request and which font files are missing")
    s.add_argument("paths", nargs="*", help="files or folders (default: the 'test' folder next to the app)")
    s.add_argument("--copy-system", action="store_true", help="copy found Windows font files into the 'fonts' folder")
    s.add_argument("--only-standard", action="store_true", help="with --copy-system: only standard Windows fonts")
    s.add_argument("--fonts-dir"); s.add_argument("--no-recursive", action="store_true")
    s.set_defaults(fn=cmd_scan)

    ns = ap.parse_args(argv)
    return ns.fn(ns)


if __name__ == "__main__":
    sys.exit(main())
