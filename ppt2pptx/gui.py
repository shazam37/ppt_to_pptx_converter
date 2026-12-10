"""Tkinter GUI for ppt2pptx — no third-party GUI dependencies."""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import APP_NAME, __version__, converter, engine

FILE_CAPTION = "PowerPoint 97-2003 presentations (*.ppt)"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} v{__version__}")
        self.minsize(680, 460)
        self.queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.converting = False

        self._build_menu()
        self._build_widgets()
        self.after(100, self._drain_queue)
        self.after(200, self._check_engine_async)

    # -- UI construction ----------------------------------------------------

    def _build_menu(self):
        m = tk.Menu(self)
        tools = tk.Menu(m, tearoff=0)
        tools.add_command(label="Download / update engine", command=self._menu_update_engine)
        tools.add_command(label="Remove downloaded engine", command=self._menu_reset_engine)
        tools.add_separator()
        tools.add_command(label="About", command=self._about)
        m.add_cascade(label="Tools", menu=tools)
        self.config(menu=m)

    def _build_widgets(self):
        pad = {"padx": 8, "pady": 4}

        top = ttk.Frame(self)
        top.pack(fill="x", **pad)

        ttk.Button(top, text="Add files…", command=self._add_files).pack(side="left")
        ttk.Button(top, text="Add folder…", command=self._add_folder).pack(side="left", padx=(6, 0))
        self.recursive_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(top, text="include subfolders", variable=self.recursive_var).pack(side="left", padx=(6, 0))
        ttk.Button(top, text="Remove selected", command=self._remove_selected).pack(side="right")

        self.file_list = tk.Listbox(self, selectmode="extended", activestyle="none")
        self.file_list.pack(fill="both", expand=True, **pad)

        out_row = ttk.Frame(self)
        out_row.pack(fill="x", **pad)
        ttk.Label(out_row, text="Output folder:").pack(side="left")
        self.out_var = tk.StringVar()
        ttk.Entry(out_row, textvariable=self.out_var).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(out_row, text="Browse…", command=self._pick_outdir).pack(side="left")

        opts = ttk.Frame(self)
        opts.pack(fill="x", **pad)
        ttk.Label(opts, text="Parallel jobs:").pack(side="left")
        self.workers_var = tk.IntVar(value=converter.guess_default_workers())
        ttk.Spinbox(opts, from_=1, to=16, width=4, textvariable=self.workers_var).pack(side="left", padx=(4, 12))
        self.overwrite_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="Overwrite existing .pptx", variable=self.overwrite_var).pack(side="left")

        btns = ttk.Frame(self)
        btns.pack(fill="x", **pad)
        self.convert_btn = ttk.Button(btns, text="Convert", command=self._convert)
        self.convert_btn.pack(side="right")
        self.cancel_btn = ttk.Button(btns, text="Cancel", command=self._cancel, state="disabled")
        self.cancel_btn.pack(side="right", padx=6)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", **pad)

        self.status_var = tk.StringVar(value="Ready.")
        ttk.Label(self, textvariable=self.status_var, anchor="w").pack(fill="x", **pad)

        self.log = tk.Text(self, height=8, state="disabled", wrap="none")
        self.log.pack(fill="both", expand=True, **pad)

    # -- helpers -------------------------------------------------------------

    def _log(self, msg: str):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _files(self) -> list[str]:
        return list(self.file_list.get(0, "end"))

    def _set_status(self, s: str):
        self.status_var.set(s)

    # -- engine management ---------------------------------------------------

    def _engine_thread(self, target, *, on_done):
        def run():
            try:
                result = ("ok", target())
            except Exception as e:
                result = ("err", e)
            self.queue.put(("engine_done", on_done, result))

        threading.Thread(target=run, daemon=True).start()

    def _check_engine_async(self):
        def target():
            eng = engine.get_engine()
            if eng is not None and eng.source == "app":
                # A previously downloaded engine may have been damaged after
                # installation (files exist but content is bad) — verify with
                # a real conversion so a broken engine is never handed over.
                if engine.validate_engine(eng.soffice_path):
                    return eng
                return None  # damaged; caller resets below
            return eng

        def on_done(status, payload):
            if status == "ok":
                eng = payload
                if eng is None:
                    if os.environ.get("PPT2PPTX_SOFFICE"):
                        self._set_status("PPT2PPTX_SOFFICE override set, but the engine failed its conversion check.")
                    else:
                        engine.reset_engine()
                        self._set_status(
                            "The previously downloaded engine is damaged — "
                            "a fresh engine will be downloaded on the next conversion."
                        )
                else:
                    self._set_status(f"Conversion engine ready ({eng.source}): {eng.version()}")
                    self.convert_btn.configure(state="normal")
            else:
                self._set_status(
                    "No LibreOffice engine found yet — it will be downloaded automatically on first conversion."
                )

        self._engine_thread(target, on_done=on_done)

    def _ensure_engine_with_progress(self, on_ready, skip_system: bool = False):
        """Provision the engine, showing a progress window, then call on_ready(engine)."""
        dlg = tk.Toplevel(self)
        dlg.title("Preparing conversion engine")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(
            dlg,
            text="First run: downloading the LibreOffice conversion engine (~200-290 MB).\n"
            "This happens only once; afterwards everything works offline.",
            justify="center",
            wraplength=420,
        ).pack(padx=16, pady=(16, 8))
        bar = ttk.Progressbar(dlg, mode="determinate", length=420)
        bar.pack(padx=16, pady=8)
        lbl = ttk.Label(dlg, text="Connecting…", wraplength=420)
        lbl.pack(padx=16, pady=(0, 8))
        cancel_btn = ttk.Button(dlg, text="Cancel", command=self.cancel_event.set)
        cancel_btn.pack(pady=(0, 16))

        def progress_cb(stage, done, total, detail):
            self.queue.put(("engine_progress", (bar, lbl, dlg), (stage, done, total, detail)))

        def target():
            return engine.ensure_engine(progress_cb=progress_cb, cancel_event=self.cancel_event, skip_system=skip_system)

        def on_done(status, payload):
            dlg.grab_release()
            dlg.destroy()
            if status == "ok":
                eng = payload
                self._set_status(f"Conversion engine ready ({eng.source}): {eng.version()}")
                on_ready(eng)
            else:
                err = payload
                if isinstance(err, downloader_cancelled()):
                    self._set_status("Engine download cancelled.")
                elif isinstance(err, engine.SofficeNotFound):
                    self._set_converting(False)
                    if messagebox.askyesno(
                        "Locate the engine",
                        "The engine files were installed somewhere the app could not find.\n\n"
                        "Browse for soffice.exe?\n"
                        "(usually inside LibreOfficePortable\\App\\LibreOffice\\program)",
                    ):
                        p = filedialog.askopenfilename(
                            title="Locate soffice.exe",
                            filetypes=[("soffice.exe", "soffice.exe"), ("All files", "*")],
                        )
                        if p:
                            try:
                                eng = engine.register_manual_soffice(p)
                                self._set_status(f"Conversion engine ready ({eng.source}): {eng.version()}")
                                on_ready(eng)
                            except Exception as e:
                                messagebox.showerror("Engine setup failed", str(e))
                    return
                else:
                    self._set_status("Engine setup failed.")
                    messagebox.showerror(
                        "Engine setup failed",
                        f"Could not prepare the LibreOffice engine.\n\n{err}\n\n"
                        "You can also install LibreOffice normally and ppt2pptx will use it.",
                    )
                self._set_converting(False)

        self._engine_thread(target, on_done=on_done)

    # -- file selection ------------------------------------------------------

    def _add_files(self):
        chosen = filedialog.askopenfilenames(title="Choose .ppt files", filetypes=[(FILE_CAPTION, "*.ppt")])
        for f in chosen:
            if f not in self._files():
                self.file_list.insert("end", f)
        self._maybe_set_default_outdir()

    def _add_folder(self):
        d = filedialog.askdirectory(title="Choose a folder of .ppt files")
        if not d:
            return
        try:
            files = converter.collect_inputs([d], recursive=self.recursive_var.get())
        except Exception as e:
            messagebox.showerror("Error", str(e))
            return
        for f in files:
            if f not in self._files():
                self.file_list.insert("end", f)
        if not files:
            messagebox.showinfo("No .ppt files", "No .ppt files were found in that folder.")
        self._maybe_set_default_outdir()

    def _maybe_set_default_outdir(self):
        if not self.out_var.get() and self._files():
            self.out_var.set(os.path.dirname(self._files()[0]))

    def _remove_selected(self):
        for idx in reversed(self.file_list.curselection()):
            self.file_list.delete(idx)

    def _pick_outdir(self):
        d = filedialog.askdirectory(title="Choose output folder")
        if d:
            self.out_var.set(d)

    # -- conversion ----------------------------------------------------------

    def _set_converting(self, flag: bool):
        self.converting = flag
        self.convert_btn.configure(state="disabled" if flag else "normal")
        self.cancel_btn.configure(state="normal" if flag else "disabled")

    def _convert(self):
        if self.converting:
            return
        files = self._files()
        if not files:
            messagebox.showwarning("Nothing to convert", "Add at least one .ppt file first.")
            return
        outdir = self.out_var.get().strip()
        if not outdir:
            messagebox.showwarning("Output folder", "Choose an output folder.")
            return
        self._run_batch(files, outdir)

    def _run_batch(self, files: list[str], outdir: str, eng: engine.Engine | None = None):
        self._set_converting(True)
        self.cancel_event.clear()
        self.progress.configure(mode="determinate", maximum=len(files), value=0)
        self._log("=" * 60)
        self._log(f"Converting {len(files)} file(s) → {outdir}")

        def begin(eng: engine.Engine):
            def progress_cb(info):
                self.queue.put(("convert_progress", None, info))

            def target():
                return converter.convert_batch(
                    files,
                    outdir,
                    eng,
                    progress_cb=progress_cb,
                    cancel_event=self.cancel_event,
                    workers=self.workers_var.get(),
                    overwrite=self.overwrite_var.get(),
                )

            def on_done(status, payload):
                self._batch_done(eng, files, outdir, status, payload)

            self._engine_thread(target, on_done=on_done)

        if eng is not None:
            begin(eng)
        else:
            # get_engine may run a real-conversion validation — keep it off the UI thread.
            def acquire():
                return engine.get_engine()

            def on_acquired(status, payload):
                if status == "ok":
                    if payload is None:
                        self._ensure_engine_with_progress(on_ready=begin)
                    else:
                        begin(payload)
                else:
                    messagebox.showerror("Engine error", str(payload))
                    self._set_converting(False)

            self._engine_thread(acquire, on_done=on_acquired)

    def _batch_done(self, eng: engine.Engine, files: list[str], outdir: str, status, payload):
        if status == "ok":
            results = payload
            failed_files = [r["file"] for r in results if r["status"] == "failed"]
            ok = sum(1 for r in results if r["status"] == "done")
            skipped = sum(1 for r in results if r["status"] == "skipped")
            self.progress.configure(value=self.progress["maximum"])
            summary = f"Finished: {ok} converted, {len(failed_files)} failed, {skipped} skipped."
            self._log(summary)
            self._set_status(summary)

            # A broken engine is the most common cause of total failure.
            # System engine: offer the portable one. App engine: re-validate;
            # if it got damaged after install, offer a fresh download.
            if failed_files and eng.source == "system":
                self._set_converting(False)
                if messagebox.askyesno(
                    "Retry with built-in engine",
                    f"{len(failed_files)} file(s) failed while using your installed LibreOffice,\n"
                    "which may be broken or incomplete.\n\n"
                    "Download the built-in portable engine (~200-330 MB, one-time) and retry?",
                ):
                    self._ensure_engine_with_progress(
                        skip_system=True,
                        on_ready=lambda e: self._run_batch(failed_files, outdir, eng=e),
                    )
                return
            if failed_files and eng.source == "app":
                def validate():
                    return engine.validate_engine(eng.soffice_path)

                def on_validated(status, still_ok):
                    if status == "ok" and not still_ok:
                        self._set_converting(False)
                        if messagebox.askyesno(
                            "Damaged engine",
                            "The built-in engine appears damaged after installation\n"
                            "(this is often antivirus interference).\n\n"
                            "Delete it, re-download a fresh engine and retry?",
                        ):
                            engine.reset_engine()
                            self._ensure_engine_with_progress(
                                skip_system=True,
                                on_ready=lambda e: self._run_batch(failed_files, outdir, eng=e),
                            )
                        return
                    self._set_converting(False)

                self._engine_thread(validate, on_done=on_validated)
                return
        else:
            err = payload
            if isinstance(err, converter.Cancelled):
                self._log("Cancelled by user.")
                self._set_status("Cancelled.")
            else:
                self._log(f"Conversion error: {err}")
                self._set_status("Conversion failed.")
                messagebox.showerror("Conversion failed", str(err))
        self._set_converting(False)

    def _cancel(self):
        if self.converting:
            self.cancel_event.set()
            self._set_status("Cancelling…")

    # -- queue pump ----------------------------------------------------------

    def _drain_queue(self):
        try:
            while True:
                kind, widget, payload = self.queue.get_nowait()
                if kind == "convert_progress":
                    self._handle_convert_progress(payload)
                elif kind == "engine_progress":
                    bar, lbl, dlg = widget
                    stage, done, total, detail = payload
                    if stage == "download" and total:
                        if str(bar.cget("mode")) == "indeterminate":
                            bar.stop()
                            bar.configure(mode="determinate")
                        bar.configure(maximum=1.0, value=done / total)
                        lbl.configure(text=f"{detail} {done / (1 << 20):.0f} / {total / (1 << 20):.0f} MB")
                    else:
                        if str(bar.cget("mode")) != "indeterminate":
                            bar.configure(mode="indeterminate", value=0)
                            bar.start(30)
                        lbl.configure(text=detail or "Unpacking…")
                elif kind == "engine_done":
                    on_done, (status, result) = widget, payload
                    on_done(status, result)
        except queue.Empty:
            pass
        self.after(100, self._drain_queue)

    def _handle_convert_progress(self, info: dict):
        f = info["file"]
        name = os.path.basename(f)
        if info["status"] == "done":
            self._log(f"  [{info['index']}/{info['total']}] {name} → OK")
        elif info["status"] == "failed":
            self._log(f"  [{info['index']}/{info['total']}] {name} → FAILED: {info['detail']}")
        elif info["status"] == "skipped":
            self._log(f"  [{info['index']}/{info['total']}] {name} → skipped ({info['detail']})")
        self.progress.configure(value=info["index"] if info["status"] != "converting" else info["index"] - 1)
        self._set_status(f"Converting {name} ({info['index']}/{info['total']})…")

    # -- menu actions ---------------------------------------------------------

    def _menu_update_engine(self):
        self.cancel_event.clear()
        self._set_converting(True)
        self._log("Re-downloading the conversion engine…")

        def on_ready(eng):
            self._set_converting(False)
            self._set_status(f"Engine updated ({eng.source}): {eng.version()}")

        def target():
            engine.reset_engine()

        def on_done(status, payload):
            self._ensure_engine_with_progress(on_ready=on_ready, skip_system=True)

        self._engine_thread(target, on_done=on_done)

    def _menu_reset_engine(self):
        if not messagebox.askyesno(
            "Remove engine",
            "Delete the downloaded LibreOffice engine?\nIt will be re-downloaded on the next conversion.",
        ):
            return
        engine.reset_engine()
        self._set_status("Downloaded engine removed. A system LibreOffice will be used if present.")
        self._check_engine_async()

    def _about(self):
        messagebox.showinfo(
            "About",
            f"{APP_NAME} v{__version__}\n\n"
            "Batch-converts legacy .ppt files to .pptx using a portable,\n"
            "automatically-managed LibreOffice engine.\n"
            "No installation required; after the first download it works offline.",
        )


def downloader_cancelled():
    from . import downloader

    return downloader.DownloadCancelled


def run():
    app = App()
    app.mainloop()
