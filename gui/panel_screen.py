"""Page 2 - Screening: choose the CV folder, run the engine, watch the folder.

Owner: C.
"""

import threading
import time
import tkinter as tk
from collections import Counter
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk

from core import ai_engine
from core.data_gen import evaluate
from core.engine import list_cv_files, merge_results, run_engine
from core.excel_out import write_excel
from core.watcher import WATCHDOG_AVAILABLE, FolderWatcher

from .base import BasePanel, preview
from .theme import C, F, px
from .widgets import (Button, Card, KpiCard, LogBox, OptionTile, PathPicker, ScoreBar, Switch, WrapLabel,
                      call_supported, field_label)

ACCURACY_FIELDS = [("name", "Name"), ("email", "Email"), ("phone", "Phone"),
                   ("education_level", "Education"), ("years_experience", "Experience"),
                   ("skills_exact", "Skill set")]


class ScreenPanel(BasePanel):
    key, title, icon = "screen", "Screening", "▶"
    subtitle = "Read every CV in a folder, score it against the job and rank the candidates."

    def build(self):
        self._stop = threading.Event()
        self._watcher = None
        self._pending_files = []
        self._started = 0.0

        top = tk.Frame(self.body, bg=C["bg"])
        top.pack(fill="x")
        top.columnconfigure(0, weight=1, uniform="top")
        top.columnconfigure(1, weight=1, uniform="top")

        # ---------- input card
        src = Card(top, "CV folder", "Word, PDF and text files. One sub-folder per job is fine; "
                                     "broken files are reported, never skipped silently.")
        src.grid(row=0, column=0, sticky="nsew", padx=(0, px(18)))
        self.dir_var = tk.StringVar(value=self.data.resume_dir)
        PathPicker(src.body, None, self.dir_var, kind="dir", on_change=self._dir_changed).pack(fill="x")
        self.file_info = tk.Label(src.body, text="", font=F["small_bold"], fg=C["muted"], bg=C["surface"],
                                  anchor="w")
        self.file_info.pack(fill="x", pady=(px(10), px(12)))
        self.watch_var = tk.BooleanVar(value=False)
        Switch(src.body, "Watch this folder and screen new CVs automatically", self.watch_var,
               command=self._toggle_watch).pack(anchor="w", side="bottom")

        # ---------- mode card
        mode = Card(top, "Screening mode")
        mode.grid(row=0, column=1, sticky="nsew")
        self.mode_var = tk.StringVar(value="ai" if self.data.settings.get("use_ai") else "rule")
        tiles = tk.Frame(mode.body, bg=C["surface"])
        tiles.pack(fill="x")
        tiles.columnconfigure(0, weight=1, uniform="tile")
        tiles.columnconfigure(1, weight=1, uniform="tile")
        OptionTile(tiles, self.mode_var, "rule", "Rule engine", "Fast, offline and fully explainable.",
                   command=self._mode_changed).grid(row=0, column=0, sticky="nsew", padx=(0, px(6)))
        OptionTile(tiles, self.mode_var, "ai", "AI enhanced", "DeepSeek reads unusual CVs and adds a comment.",
                   command=self._mode_changed).grid(row=0, column=1, sticky="nsew", padx=(px(6), 0))
        self.ai_info = WrapLabel(mode.body, text="", font=F["small"], fg=C["muted"], bg=C["surface"])
        self.ai_info.pack(fill="x", pady=(px(12), 0))

        # ---------- run bar
        run = Card(self.body, padding=14)
        run.pack(fill="x", pady=(px(16), px(16)))
        r = run.body
        self.run_btn = Button(r, "▶   Run screening", self.run, kind="primary")
        self.run_btn.pack(side="left")
        self.stop_btn = Button(r, "Stop", self._stop.set, kind="ghost")
        self.stop_btn.pack(side="left", padx=px(8))
        self.stop_btn.state(["disabled"])
        self.results_btn = Button(r, "View results  →", lambda: self.app.show("results"), kind="soft")
        self.results_btn.pack(side="right")
        self.results_btn.state(["disabled"])
        prog = tk.Frame(r, bg=C["surface"])
        prog.pack(side="left", fill="x", expand=True, padx=(px(14), px(22)))
        self.progress = ttk.Progressbar(prog, style="Accent.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", pady=(px(4), 0))
        self.progress_label = tk.Label(prog, text="Ready when you are.", font=F["small"], fg=C["muted"],
                                       bg=C["surface"], anchor="w")
        self.progress_label.pack(fill="x", pady=(px(6), 0))

        # ---------- KPIs
        kpis = tk.Frame(self.body, bg=C["bg"])
        kpis.pack(fill="x", pady=(0, px(16)))
        self.kpi = {}
        for i, (key, label, color) in enumerate([
            ("total", "Screened", C["text"]), ("Shortlist", "Shortlist", C["shortlist"]),
            ("Review", "Review", C["review"]), ("Reject", "Reject", C["reject"]),
            ("failed", "Unreadable", C["muted"]), ("time", "Seconds", C["accent"]),
        ]):
            card = KpiCard(kpis, label, color)
            card.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else px(14), 0))
            kpis.columnconfigure(i, weight=1, uniform="kpi")
            self.kpi[key] = card

        # ---------- log + run details
        bottom = tk.Frame(self.body, bg=C["bg"])
        bottom.pack(fill="both", expand=True)
        bottom.columnconfigure(0, weight=3, uniform="bottom")
        bottom.columnconfigure(1, weight=2, uniform="bottom")
        bottom.rowconfigure(0, weight=1)
        log_card = Card(bottom, "Activity")
        log_card.grid(row=0, column=0, sticky="nsew", padx=(0, px(18)))
        Button(log_card.header_right, "Clear", lambda: self.logbox.clear(), kind="link", small=True).pack()
        self.logbox = LogBox(log_card.body, height=4)
        self.logbox.pack(fill="both", expand=True)

        details = Card(bottom, "Run details")
        details.grid(row=0, column=1, sticky="nsew")
        d = details.body
        self.details_text = WrapLabel(d, text="Run the screening to see timing and AI usage.", font=F["small"],
                                      fg=C["muted"], bg=C["surface"])
        self.details_text.pack(fill="x")
        self.acc_title = field_label(d, "")
        self.acc_bars = {}
        acc_frame = tk.Frame(d, bg=C["surface"])
        for i, (key, label) in enumerate(ACCURACY_FIELDS):
            bar = ScoreBar(acc_frame, label, width=120)
            bar.grid(row=i // 3, column=i % 3, sticky="ew", padx=(0, px(14)) if i % 3 < 2 else 0, pady=px(1))
            acc_frame.columnconfigure(i % 3, weight=1, uniform="acc")
            self.acc_bars[key] = bar
        self.acc_frame = acc_frame

        self._dir_changed(self.dir_var.get())
        self._refresh_ai_info()

    # ---------------------------------------------------------------- page hooks
    def on_show(self):
        self._refresh_ai_info()

    def primary_action(self):
        if not self.app.busy:
            self.run()

    def on_event(self, name, data):
        if name == "log":
            self.logbox.append(data["msg"], data.get("level", "info"))
        elif name == "resume_dir_changed":
            self.dir_var.set(data["path"])
            self._dir_changed(data["path"])
        elif name in ("settings_changed", "config_changed"):
            if name == "settings_changed":
                self.mode_var.set("ai" if self.data.settings.get("use_ai") else "rule")
            self._refresh_ai_info()

    # ---------------------------------------------------------------- helpers
    def _dir_changed(self, path):
        self.data.resume_dir = path
        files = list_cv_files(path) if path else []
        if not path:
            self.file_info.configure(text="Choose the folder that contains the CVs.", fg=C["muted"])
        elif not Path(path).is_dir():
            self.file_info.configure(text="⚠  Folder not found.", fg=C["reject"])
        elif not files:
            self.file_info.configure(text="⚠  No .docx, .pdf or .txt files in this folder.", fg=C["review"])
        else:
            c = Counter(f.suffix.lower().lstrip(".").upper() for f in files)
            parts = "   ·   ".join(f"{n} {ext}" for ext, n in sorted(c.items()))
            self.file_info.configure(text=f"✓  {len(files)} CVs found   ·   {parts}", fg=C["shortlist"])
        if self._watcher:
            self.watch_var.set(False)
            self._toggle_watch()

    def _mode_changed(self):
        self.data.settings["use_ai"] = self.mode_var.get() == "ai"
        self.app.notify("settings_changed")
        self._refresh_ai_info()

    def _refresh_ai_info(self):
        cfg = self.data.job_config
        job = f"Job: {cfg.job_title} · {len(cfg.skills)} skills" if cfg else "⚠  No job config loaded yet (step 1)."
        if self.mode_var.get() != "ai":
            extra = "Both modes use the same scoring rules."
            color = C["muted"] if cfg else C["review"]
        elif ai_engine.is_configured(self.data.settings.get("ai")):
            extra = f"DeepSeek key set · model {self.data.settings['ai'].get('model')} · rule fallback on errors"
            color = C["muted"] if cfg else C["review"]
        else:
            extra = "⚠  No DeepSeek API key – add it in Settings, or the rule engine is used."
            color = C["review"]
        self.ai_info.configure(text=f"{job}\n{extra}", fg=color)

    def _set_running(self, running):
        self.run_btn.state(["disabled"] if running else ["!disabled"])
        self.stop_btn.state(["!disabled"] if running else ["disabled"])

    # ---------------------------------------------------------------- run
    def run(self, files=None):
        cfg = self.data.job_config
        folder = self.dir_var.get().strip()
        if cfg is None:
            messagebox.showwarning("CVPilot", "Load a job configuration first (step 1, Job).", parent=self)
            self.app.show("job")
            return
        if not folder or not Path(folder).is_dir():
            messagebox.showwarning("CVPilot", "Choose a valid CV folder first.", parent=self)
            return
        use_ai = self.mode_var.get() == "ai"
        ai_settings = dict(self.data.settings.get("ai") or {})
        if use_ai and not ai_engine.is_configured(ai_settings):
            if not messagebox.askyesno("CVPilot", "No DeepSeek API key is set.\n\nRun with the rule engine instead?",
                                       parent=self):
                return
            use_ai = False

        incremental = files is not None
        total = len(files) if incremental else len(list_cv_files(folder))
        if total == 0:
            self.app.log("No CV files to screen.", "warn")
            return
        self._stop.clear()
        self._set_running(True)
        self.progress.configure(value=0, maximum=total)
        mode_name = "AI enhanced" if use_ai else "Rule engine"
        self.app.log(f"Screening {total} CV(s) · {mode_name}…")
        self._started = time.time()

        def on_progress(done, total_, label):
            self.progress.configure(value=done)
            elapsed = time.time() - self._started
            eta = elapsed / done * (total_ - done) if done else 0
            left = f"   ·   about {eta:.0f}s left" if done < total_ and elapsed > 2 else ""
            self.progress_label.configure(text=f"{done} / {total_}   ·   {label}{left}")

        def on_done(result):
            self._finish_run(result, incremental, use_ai, mode_name, total)

        def on_error(exc):
            self._set_running(False)
            self.progress_label.configure(text="Stopped with an error.")
            self.app.log(f"Screening failed: {exc}", "error")
            messagebox.showerror("CVPilot", str(exc), parent=self)

        self.app.run_task(
            lambda progress: run_engine(folder, cfg, use_ai=use_ai, on_progress=progress,
                                        ai_settings=ai_settings, files=files, should_stop=self._stop.is_set),
            on_done=on_done, on_error=on_error, on_progress=on_progress,
            busy_text=f"Screening · {mode_name}…",
        )

    def _finish_run(self, result, incremental, use_ai, mode_name, total):
        df, failed = result
        secs = time.time() - self._started
        self._set_running(False)
        stopped = self._stop.is_set()
        if incremental and self.data.has_results:
            df = merge_results(self.data.df, df)
            self.data.failed = self.data.failed + failed
        else:
            self.data.failed = failed
        self.data.df = df
        self.data.last_run = {"seconds": secs, "mode": mode_name, "files": total}

        for f in failed:
            self.app.log(f"Could not read {f['file']}: {f['error']}", "warn")
        if use_ai:
            fallback = int((df["parse_mode"] == "rule (AI fallback)").sum())
            self.app.log("AI: " + ai_engine.run_summary(), "warn" if fallback else "info")
            if fallback:
                self.app.log(f"{fallback} CV(s) used the rule engine because the AI was unavailable.", "warn")
        dups = int(df["flags"].str.contains("Possible duplicate", na=False).sum())
        if dups:
            self.app.log(f"{dups} candidates look like duplicate applications – see Flags.", "warn")

        self._update_kpis(secs)
        self._update_details(mode_name, total, len(failed), secs, use_ai)
        self._show_accuracy(mode_name)
        self._export(df)
        self.results_btn.state(["!disabled"])
        done_text = "Stopped early" if stopped else "Done"
        self.progress_label.configure(text=f"{done_text}  ·  {len(df)} candidates ranked in {secs:.1f}s")
        self.app.log(f"{done_text}: {len(df)} candidates ranked in {secs:.1f}s", "ok")
        self.app.notify("results_updated")
        counts = df["status"].value_counts()
        self.app.toast_msg(f"{len(df)} candidates ranked · {int(counts.get('Shortlist', 0))} shortlisted",
                           "ok", "View results", lambda: self.app.show("results"))
        if self._pending_files:
            pending, self._pending_files = self._pending_files, []
            self.run(files=pending)

    def _update_kpis(self, secs):
        df = self.data.df
        counts = df["status"].value_counts()
        self.kpi["total"].set(len(df))
        for s in ("Shortlist", "Review", "Reject"):
            n = int(counts.get(s, 0))
            self.kpi[s].set(n, ratio=n / len(df) if len(df) else 0)
        self.kpi["failed"].set(len(self.data.failed))
        self.kpi["time"].set(f"{secs:.1f}")

    def _update_details(self, mode_name, total, failed, secs, use_ai):
        plural = "file" if total == 1 else "files"
        roles = sorted({str(x) for x in self.data.df.get("role", []) if str(x)}) if self.data.has_results else []
        lines = [f"{mode_name}  ·  {total} {plural}, {failed} unreadable  ·  {secs:.1f}s"
                 + (f"  ·  {len(roles)} roles" if len(roles) > 1 else "")]
        if use_ai:
            lines.append("AI: " + ai_engine.run_summary())
        self.details_text.configure(text="\n".join(lines), fg=C["text"])

    def _show_accuracy(self, mode_name):
        """Test data comes with the right answers (ground_truth.xlsx next to the CV folder):
        compare with them. Real CV folders have no such file, so nothing is shown."""
        truth = ""
        if self.data.resume_dir:
            folder = Path(self.data.resume_dir)
            for cand in (folder / "ground_truth.xlsx", folder.parent / "ground_truth.xlsx"):
                if cand.exists():
                    truth = str(cand)
                    break
        acc = {}
        if truth and Path(truth).exists():
            try:
                acc = evaluate(self.data.df, truth)
            except Exception:
                acc = {}
        if not acc or not acc.get("files"):
            self.acc_title.pack_forget()
            self.acc_frame.pack_forget()
            return
        self.acc_title.configure(text=f"ACCURACY VS GROUND TRUTH  ·  {acc['files']} TEST CVS")
        self.acc_title.pack(fill="x", pady=(px(14), px(6)))
        self.acc_frame.pack(fill="x")
        for key, bar in self.acc_bars.items():
            bar.set(acc.get(key))
        summary = " · ".join(f"{label.split()[0].lower()} {acc[key]:.0f}%" for key, label in ACCURACY_FIELDS)
        self.app.log(f"Accuracy ({mode_name}): {summary}", "ok")

    def _export(self, df):
        """Save the Excel master table right after each run (D's write_excel)."""
        out_dir = Path(self.data.settings["output_dir"])
        path = out_dir / f"candidates_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        months = self.data.batch_months
        try:  # batch_month: only when the batch is a single intake month; D detects it otherwise
            call_supported(write_excel, df, path, blind=self.data.settings.get("blind_mode", False),
                           job_title=self.data.job_config.job_title,
                           batch_month=months[0] if len(months) == 1 else "")
        except PermissionError:
            self.app.log(f"Could not save {path.name} – is it open in Excel?", "error")
            return
        except OSError as exc:
            self.app.log(f"Could not save the Excel file: {exc}", "error")
            return
        self.data.excel_path = str(path)
        self.app.log(f"Excel saved: {path.name}  (output folder)", "ok")
        self.app.notify("excel_written", path=str(path))

    # ---------------------------------------------------------------- watcher
    def _toggle_watch(self):
        if self.watch_var.get():
            folder = self.dir_var.get().strip()
            if not WATCHDOG_AVAILABLE:
                self.watch_var.set(False)
                messagebox.showinfo("CVPilot", "Install 'watchdog' to use folder watching.", parent=self)
                return
            if not Path(folder).is_dir() or self.data.job_config is None:
                self.watch_var.set(False)
                messagebox.showwarning("CVPilot", "Load a job config and choose a CV folder first.", parent=self)
                return
            self._watcher = FolderWatcher(folder, self._on_new_files,
                                          debounce=float(self.data.settings.get("watch_debounce", 3)))
            self._watcher.start()
            self.app.log(f"Watching {folder} for new CVs", "ok")
            self.app.toast_msg("Watching the folder – new CVs are screened automatically", "info")
        elif self._watcher:
            self._watcher.stop()
            self._watcher = None
            self.app.log("Stopped watching the folder")

    def _on_new_files(self, files):  # called from the watcher thread
        self.app.call_in_ui(self._handle_new_files, files)

    def _handle_new_files(self, files):
        names = ", ".join(Path(f).name for f in files[:3]) + (" …" if len(files) > 3 else "")
        self.app.log(f"{len(files)} new CV(s) detected: {names}")
        n = len(list_cv_files(self.dir_var.get()))
        self.file_info.configure(text=f"✓  {n} CVs found   ·   watching for new files", fg=C["shortlist"])
        if self.app.busy:
            self._pending_files.extend(files)
        else:
            self.run(files=files)

    def on_close(self):
        if self._watcher:
            self._watcher.stop()


if __name__ == "__main__":
    preview(ScreenPanel)
