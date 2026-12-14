"""tkinter GUI. Worker thread runs the Engine; events come back through a queue polled by the UI thread."""
from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
from dataclasses import asdict
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__, paths
from .engine import Engine, collect_files
from .settings import Options, load_extra, load_options, save_options

try:  # drag & drop is optional: the app works without it
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _Root = TkinterDnD.Tk
except Exception:  # pragma: no cover
    DND_FILES, TkinterDnD, _Root = None, None, tk.Tk

LAYOUT_NAMES = {
    "slides": "1 slide per page", "handout2": "Handout - 2 slides per page", "handout3": "Handout - 3 slides per page (with note lines)",
    "handout4": "Handout - 4 slides per page", "handout6": "Handout - 6 slides per page", "handout9": "Handout - 9 slides per page",
    "notes": "Slide + speaker notes (Notes Pages)",
}
ORIENT = {"auto": "Automatic", "landscape": "Landscape", "portrait": "Portrait"}
PAPER = {"native": "Native (slide size / 16:9)", "A4": "A4", "Letter": "Letter"}
COLL = {"rename": "Auto-rename", "overwrite": "Overwrite", "skip": "Skip"}


def _inv(d: dict, label: str) -> str:
    return next((k for k, v in d.items() if v == label), next(iter(d)))


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title(f"PPTX Converter {__version__}")
        root.geometry("1000x720")
        root.minsize(900, 640)
        self.o = load_options()
        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.worker: threading.Thread | None = None
        self.files: list[Path] = []
        self.rows: dict[str, str] = {}
        self._build()
        self._load_vars()
        root.protocol("WM_DELETE_WINDOW", self._close)
        root.after(100, self._poll)

    # ------------------------------------------------------------------ layout
    def _build(self) -> None:
        r = self.root
        r.columnconfigure(0, weight=1)
        r.rowconfigure(0, weight=3)
        r.rowconfigure(3, weight=2)
        # --- file list
        top = ttk.LabelFrame(r, text=" Presentations (drag files or folders here) ")
        top.grid(row=0, column=0, sticky="nsew", padx=8, pady=(8, 4))
        top.columnconfigure(0, weight=1)
        top.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(top, columns=("status", "info"), selectmode="extended", height=8)
        self.tree.heading("#0", text="File")
        self.tree.heading("status", text="Status")
        self.tree.heading("info", text="Details")
        self.tree.column("#0", width=420)
        self.tree.column("status", width=90, anchor="center")
        self.tree.column("info", width=360)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)
        sb = ttk.Scrollbar(top, command=self.tree.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=sb.set)
        bar = ttk.Frame(top)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", padx=4, pady=(0, 4))
        for text, cmd in (("Add files...", self.add_files), ("Add folder...", self.add_folder),
                          ("Remove selected", self.remove_sel), ("Clear", self.clear)):
            ttk.Button(bar, text=text, command=cmd).pack(side="left", padx=(0, 6))
        self.v_recursive = tk.BooleanVar()
        ttk.Checkbutton(bar, text="Include sub-folders", variable=self.v_recursive).pack(side="left", padx=10)
        if DND_FILES:
            for w in (self.tree, top):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)

        # --- options notebook
        nb = ttk.Notebook(r)
        nb.grid(row=1, column=0, sticky="ew", padx=8, pady=4)
        self.v = {k: tk.StringVar() for k in ("img_range", "img_width", "jpeg_quality", "pdf_range", "layout", "orientation",
                                               "paper", "out_dir", "collision", "ssim")}
        self.b = {k: tk.BooleanVar() for k in ("pdf", "jpeg", "png", "hidden", "border", "verify", "to_folder")}

        f1 = ttk.Frame(nb, padding=8)
        nb.add(f1, text=" Formats & images ")
        ttk.Label(f1, text="Create:").grid(row=0, column=0, sticky="w")
        for i, (k, t) in enumerate((("pdf", "PDF"), ("jpeg", "JPEG images"), ("png", "PNG images"))):
            ttk.Checkbutton(f1, text=t, variable=self.b[k]).grid(row=0, column=1 + i, sticky="w", padx=6)
        ttk.Label(f1, text="Image slides:").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(f1, textvariable=self.v["img_range"], width=22).grid(row=1, column=1, columnspan=2, sticky="w")
        ttk.Label(f1, text='all  or e.g.  1-5, 8, 10   (one folder per file: Slide01.jpg ...)', foreground="#666").grid(row=1, column=3, columnspan=3, sticky="w")
        ttk.Label(f1, text="Width (px):").grid(row=2, column=0, sticky="w")
        ttk.Combobox(f1, textvariable=self.v["img_width"], values=["1280", "1920", "2560", "3840"], width=8).grid(row=2, column=1, sticky="w")
        ttk.Label(f1, text="JPEG quality:").grid(row=2, column=2, sticky="e")
        ttk.Spinbox(f1, from_=10, to=100, textvariable=self.v["jpeg_quality"], width=6).grid(row=2, column=3, sticky="w", padx=6)

        f2 = ttk.Frame(nb, padding=8)
        nb.add(f2, text=" PDF options ")
        ttk.Label(f2, text="Slides:").grid(row=0, column=0, sticky="w")
        ttk.Entry(f2, textvariable=self.v["pdf_range"], width=22).grid(row=0, column=1, sticky="w")
        ttk.Checkbutton(f2, text="Include hidden slides (PDF and images)", variable=self.b["hidden"]).grid(row=0, column=2, columnspan=2, padx=10, sticky="w")
        ttk.Label(f2, text="Layout:").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Combobox(f2, textvariable=self.v["layout"], values=list(LAYOUT_NAMES.values()), state="readonly", width=44).grid(row=1, column=1, columnspan=3, sticky="w")
        ttk.Label(f2, text="Orientation:").grid(row=2, column=0, sticky="w")
        ttk.Combobox(f2, textvariable=self.v["orientation"], values=list(ORIENT.values()), state="readonly", width=14).grid(row=2, column=1, sticky="w")
        ttk.Label(f2, text="Paper:").grid(row=2, column=2, sticky="e")
        ttk.Combobox(f2, textvariable=self.v["paper"], values=list(PAPER.values()), state="readonly", width=26).grid(row=2, column=3, sticky="w", padx=6)
        ttk.Checkbutton(f2, text="Frame (border) around slides", variable=self.b["border"]).grid(row=3, column=1, columnspan=2, sticky="w", pady=4)

        f3 = ttk.Frame(nb, padding=8)
        nb.add(f3, text=" Output ")
        f3.columnconfigure(2, weight=1)
        ttk.Radiobutton(f3, text="Next to each source file", variable=self.b["to_folder"], value=False).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Radiobutton(f3, text="One chosen folder:", variable=self.b["to_folder"], value=True).grid(row=1, column=0, sticky="w")
        ttk.Entry(f3, textvariable=self.v["out_dir"]).grid(row=1, column=1, columnspan=2, sticky="ew", padx=6)
        ttk.Button(f3, text="Browse...", command=self.pick_out).grid(row=1, column=3)
        ttk.Label(f3, text="If a file already exists:").grid(row=2, column=0, sticky="w", pady=6)
        ttk.Combobox(f3, textvariable=self.v["collision"], values=list(COLL.values()), state="readonly", width=16).grid(row=2, column=1, sticky="w", padx=6)

        f4 = ttk.Frame(nb, padding=8)
        nb.add(f4, text=" Verify ")
        ttk.Checkbutton(f4, text="Verify after conversion (fonts, Vietnamese text, layout, optional visual check) and write an HTML report",
                        variable=self.b["verify"]).grid(row=0, column=0, columnspan=4, sticky="w")
        ttk.Label(f4, text="Visual threshold (SSIM):").grid(row=1, column=0, sticky="w", pady=6)
        ttk.Entry(f4, textvariable=self.v["ssim"], width=7).grid(row=1, column=1, sticky="w")
        ttk.Label(f4, text="Visual check runs when a PowerPoint-exported PDF with the same name is in the 'reference' folder.",
                  foreground="#666").grid(row=2, column=0, columnspan=4, sticky="w")
        ttk.Button(f4, text="Open fonts folder", command=lambda: self._open(paths.user_fonts_dir())).grid(row=3, column=0, pady=6, sticky="w")
        ttk.Button(f4, text="Open reports folder", command=lambda: self._open(paths.reports_dir())).grid(row=3, column=1, sticky="w")
        ttk.Button(f4, text="Open logs folder", command=lambda: self._open(paths.logs_dir())).grid(row=3, column=2, sticky="w")

        # --- run bar
        run = ttk.Frame(r)
        run.grid(row=2, column=0, sticky="ew", padx=8, pady=4)
        run.columnconfigure(2, weight=1)
        self.btn_go = ttk.Button(run, text="Convert", command=self.start)
        self.btn_go.grid(row=0, column=0, padx=(0, 6))
        self.btn_cancel = ttk.Button(run, text="Cancel", command=self.do_cancel, state="disabled")
        self.btn_cancel.grid(row=0, column=1, padx=(0, 10))
        self.pb = ttk.Progressbar(run, maximum=1000)
        self.pb.grid(row=0, column=2, sticky="ew")
        self.lbl = ttk.Label(run, text="Ready")
        self.lbl.grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 0))

        # --- log
        lf = ttk.LabelFrame(r, text=" Log ")
        lf.grid(row=3, column=0, sticky="nsew", padx=8, pady=(4, 8))
        lf.columnconfigure(0, weight=1)
        lf.rowconfigure(0, weight=1)
        self.log = tk.Text(lf, height=8, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.grid(row=0, column=0, sticky="nsew")
        s2 = ttk.Scrollbar(lf, command=self.log.yview)
        s2.grid(row=0, column=1, sticky="ns")
        self.log.configure(yscrollcommand=s2.set)

    # ------------------------------------------------------------------ settings <-> widgets
    def _load_vars(self) -> None:
        o = self.o
        self.v_recursive.set(o.recursive)
        self.b["pdf"].set(o.fmt_pdf); self.b["jpeg"].set(o.fmt_jpeg); self.b["png"].set(o.fmt_png)
        self.b["hidden"].set(o.include_hidden); self.b["border"].set(o.border); self.b["verify"].set(o.verify)
        self.b["to_folder"].set(o.out_mode == "folder")
        self.v["img_range"].set(o.img_range); self.v["img_width"].set(str(o.img_width))
        self.v["jpeg_quality"].set(str(o.jpeg_quality)); self.v["pdf_range"].set(o.pdf_range)
        self.v["layout"].set(LAYOUT_NAMES.get(o.layout, LAYOUT_NAMES["slides"]))
        self.v["orientation"].set(ORIENT.get(o.orientation, ORIENT["auto"]))
        self.v["paper"].set(PAPER.get(o.paper, PAPER["native"]))
        self.v["out_dir"].set(o.out_dir); self.v["collision"].set(COLL.get(o.collision, COLL["rename"]))
        self.v["ssim"].set(str(o.ssim_threshold))
        for p in load_extra().get("files", []):
            if Path(p).exists():
                self._add([Path(p)])

    def _read_options(self) -> Options:
        try:
            width = int(self.v["img_width"].get())
            q = int(self.v["jpeg_quality"].get())
            thr = float(self.v["ssim"].get().replace(",", "."))
        except ValueError:
            raise ValueError("Width, JPEG quality and SSIM threshold must be numbers")
        if not 64 <= width <= 16000:
            raise ValueError("Width must be between 64 and 16000 px")
        return Options(
            fmt_pdf=self.b["pdf"].get(), fmt_jpeg=self.b["jpeg"].get(), fmt_png=self.b["png"].get(),
            img_range=self.v["img_range"].get().strip() or "all", img_width=width, jpeg_quality=max(1, min(100, q)),
            pdf_range=self.v["pdf_range"].get().strip() or "all", include_hidden=self.b["hidden"].get(),
            layout=_inv(LAYOUT_NAMES, self.v["layout"].get()), orientation=_inv(ORIENT, self.v["orientation"].get()),
            paper=_inv(PAPER, self.v["paper"].get()), border=self.b["border"].get(),
            out_mode="folder" if self.b["to_folder"].get() else "next_to", out_dir=self.v["out_dir"].get().strip(),
            collision=_inv(COLL, self.v["collision"].get()), recursive=self.v_recursive.get(),
            verify=self.b["verify"].get(), ssim_threshold=thr)

    # ------------------------------------------------------------------ file list
    def _add(self, items) -> None:
        for f in collect_files(items, self.v_recursive.get()):
            if f not in self.files:
                self.files.append(f)
                iid = self.tree.insert("", "end", text=str(f), values=("queued", ""))
                self.rows[str(f)] = iid

    def add_files(self) -> None:
        sel = filedialog.askopenfilenames(title="Choose presentations",
                                          filetypes=[("PowerPoint", "*.pptx *.pptm *.ppsx *.potx *.ppt *.pps"), ("All files", "*.*")])
        self._add(sel)

    def add_folder(self) -> None:
        d = filedialog.askdirectory(title="Choose a folder with presentations")
        if d:
            self._add([d])

    def _on_drop(self, ev) -> None:
        self._add(self.root.tk.splitlist(ev.data))

    def remove_sel(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        for iid in self.tree.selection():
            p = Path(self.tree.item(iid, "text"))
            self.files = [f for f in self.files if f != p]
            self.rows.pop(str(p), None)
            self.tree.delete(iid)

    def clear(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        self.files.clear(); self.rows.clear()
        self.tree.delete(*self.tree.get_children())

    def pick_out(self) -> None:
        d = filedialog.askdirectory(title="Output folder")
        if d:
            self.v["out_dir"].set(d)
            self.b["to_folder"].set(True)

    def _open(self, p: Path) -> None:
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(str(p))

    # ------------------------------------------------------------------ running
    def start(self) -> None:
        if not self.files:
            messagebox.showinfo("Nothing to convert", "Add some presentations first.")
            return
        try:
            self.o = self._read_options()
        except ValueError as e:
            messagebox.showerror("Check the settings", str(e))
            return
        o = self.o
        if not (o.fmt_pdf or o.fmt_jpeg or o.fmt_png or o.verify):
            messagebox.showinfo("No output", "Tick PDF, JPEG or PNG.")
            return
        if o.out_mode == "folder" and not o.out_dir:
            messagebox.showinfo("Output folder", "Choose an output folder or switch to 'Next to each source file'.")
            return
        save_options(o, {"files": [str(f) for f in self.files]})
        self.cancel.clear()
        for iid in self.tree.get_children():
            self.tree.item(iid, values=("queued", ""))
        self.btn_go.configure(state="disabled"); self.btn_cancel.configure(state="normal")
        self._log_line("---- start ----")
        files = list(self.files)
        eng = Engine(o, self.q.put, self.cancel)
        self.engine = eng

        def work():
            try:
                res = eng.run(files)
            except Exception as e:  # never let the thread die silently
                self.q.put({"type": "log", "text": f"FATAL {e}"})
                res = []
            self.q.put({"type": "finished", "results": res, "log": eng.log_path})
        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def do_cancel(self) -> None:
        self.cancel.set()
        self.btn_cancel.configure(state="disabled")
        self.lbl.configure(text="Cancelling - stopping LibreOffice ...")

    def _log_line(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _poll(self) -> None:
        try:
            while True:
                e = self.q.get_nowait()
                t = e["type"]
                if t == "log":
                    self._log_line(e["text"])
                elif t == "progress":
                    self.pb["value"] = e["value"] * 1000
                    self.lbl.configure(text=e["text"])
                elif t == "file_start":
                    iid = self.rows.get(str(e["path"]))
                    if iid:
                        self.tree.item(iid, values=("working...", ""))
                        self.tree.see(iid)
                elif t == "file_done":
                    r = e["result"]
                    iid = self.rows.get(str(r.path))
                    if iid:
                        label = {"ok": "OK", "warn": "OK (check)", "fail": "FAILED", "skipped": "skipped",
                                 "cancelled": "cancelled"}.get(r.status, r.status)
                        self.tree.item(iid, values=(label, "; ".join(r.messages)[:300]))
                    self.pb["value"] = (e["i"] + 1) / e["n"] * 1000
                elif t == "finished":
                    self._finished(e)
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _finished(self, e: dict) -> None:
        self.btn_go.configure(state="normal"); self.btn_cancel.configure(state="disabled")
        res = e["results"]
        ok = sum(r.status in ("ok", "warn") for r in res)
        bad = sum(r.status == "fail" for r in res)
        self.lbl.configure(text=f"Finished: {ok} converted, {bad} failed" + (" (cancelled)" if self.cancel.is_set() else ""))
        self._log_line(f"---- finished: {ok} ok, {bad} failed. Log: {e['log']} ----")
        reports = [r.report for r in res if r.report]
        if reports:
            from .report import write_report
            try:
                p = write_report(reports)
                self._log_line(f"Verification report: {p}")
                os.startfile(str(p))
            except Exception as ex:
                self._log_line(f"report failed: {ex}")

    def _close(self) -> None:
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno("Conversion running", "Stop the conversion and quit?"):
                return
            self.cancel.set()
            self.worker.join(timeout=15)
        try:
            save_options(self._read_options(), {"files": [str(f) for f in self.files]})
        except ValueError:
            pass
        self.root.destroy()


def main(selftest: bool = False) -> int:
    root = _Root()
    app = App(root)
    if selftest:
        root.withdraw()
        root.update()
        print("GUI built OK; drag-and-drop:", "yes" if DND_FILES else "no")
        root.destroy()
        return 0
    root.mainloop()
    return 0
