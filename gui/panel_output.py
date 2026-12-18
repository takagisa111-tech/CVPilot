"""Page 4 - Letters & Report: generate Word letters (B) and the monthly PPT report (D)
from the Excel file after HR has reviewed it.

Owners: B (letters card), D (report card).
"""

import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk

from core.excel_out import read_candidates
from core.letters import make_letters
from core.report import make_report

from .base import BasePanel, preview
from .theme import C, F, px
from .widgets import (Button, Callout, Card, PathPicker, WrapLabel, call_supported, field_label, file_badge,
                      open_path)

STEPS = [
    ("1", "Open the Excel", "check yellow cells"),
    ("2", "Fill “HR Decision”", "Invite / Reject / Hold"),
    ("3", "Save, then generate", "below"),
]
ALL_MONTHS = "All months in the file"


class OutputPanel(BasePanel):
    key, title, icon = "output", "Letters & Report", "✉"
    subtitle = "HR reviews the Excel, then CVPilot writes every letter and the monthly report."

    def build(self):
        self._letters_dir = ""
        self._report_path = ""

        # ---------- source file + steps
        src = Card(self.body, "Reviewed Excel", "The file saved after screening – edit it in Excel first.")
        file_badge(src, "X", "#4F7A3A")
        src.pack(fill="x")
        self.xlsx_var = tk.StringVar(value=self.data.excel_path)
        row = tk.Frame(src.body, bg=C["surface"])
        row.pack(fill="x")
        self.xlsx_open = Button(row, "Open in Excel", lambda: open_path(self.xlsx_var.get()), kind="ghost")
        self.xlsx_open.pack(side="right", padx=(px(10), 0))
        PathPicker(row, None, self.xlsx_var, kind="file", filetypes=[("Excel", "*.xlsx")],
                   on_change=lambda v: self._preview()).pack(side="left", fill="x", expand=True)

        steps = tk.Frame(src.body, bg=C["surface_alt"], highlightthickness=1, highlightbackground=C["border"])
        steps.pack(fill="x", pady=(px(16), 0))
        for i, (num, head, text) in enumerate(STEPS):
            if i:
                tk.Label(steps, text="›", font=F["h3"], fg=C["border_strong"], bg=C["surface_alt"]).pack(
                    side="left", padx=px(6))
            dot = tk.Canvas(steps, width=px(24), height=px(24), bg=C["surface_alt"], highlightthickness=0)
            dot.create_oval(1, 1, px(23), px(23), fill=C["accent"], outline="")
            dot.create_text(px(12), px(12), text=num, fill="#FFFFFF", font=F["tiny_bold"])
            dot.pack(side="left", padx=(px(14) if i == 0 else 0, px(8)), pady=px(12))
            tk.Label(steps, text=head, font=F["small_bold"], fg=C["text"], bg=C["surface_alt"]).pack(side="left")
            tk.Label(steps, text=f"  {text}", font=F["small"], fg=C["muted"], bg=C["surface_alt"]).pack(side="left")

        # what the letters step will do with this file, read live from the Excel
        prev = tk.Frame(src.body, bg=C["surface"])
        prev.pack(fill="x", pady=(px(16), 0))
        field_label(prev, "In this file").pack(side="left")
        self.preview_text = tk.Label(prev, text="", font=F["small"], fg=C["text2"], bg=C["surface"], anchor="w")
        self.preview_text.pack(side="left", padx=(px(12), 0))
        Button(prev, "Refresh", lambda: self._preview(force=True), kind="link", small=True).pack(side="right")
        self.preview_warn = Callout(src.body, "CHECK BEFORE SENDING", "warn")

        cards = tk.Frame(self.body, bg=C["bg"])
        cards.pack(fill="both", expand=True, pady=(px(18), 0))
        cards.columnconfigure(0, weight=1, uniform="out")
        cards.columnconfigure(1, weight=1, uniform="out")

        # ---------- letters (B)
        lt = Card(cards, "Letters", "One invitation or rejection per candidate, from the templates "
                                             "in the templates/ folder (Word).")
        lt.grid(row=0, column=0, sticky="nsew", padx=(0, px(18)))
        file_badge(lt, "W", "#3D6A86")
        b = lt.body
        self.company_var = tk.StringVar(value=self.data.settings.get("company", ""))
        self.contact_var = tk.StringVar(value=self.data.settings.get("hr_contact", ""))
        form = tk.Frame(b, bg=C["surface"])
        form.pack(fill="x")
        form.columnconfigure(0, weight=1, uniform="f")
        form.columnconfigure(1, weight=1, uniform="f")
        for col, (label, var) in enumerate((("Company", self.company_var), ("Signed by", self.contact_var))):
            field_label(form, label).grid(row=0, column=col, sticky="w", padx=(0 if col == 0 else px(12), 0))
            ttk.Entry(form, textvariable=var).grid(row=1, column=col, sticky="ew", pady=(px(6), px(14)),
                                                   padx=(0 if col == 0 else px(12), 0))
        actions = tk.Frame(b, bg=C["surface"])
        actions.pack(fill="x")
        self.letters_btn = Button(actions, "Generate letters", self.letters, kind="primary")
        self.letters_btn.pack(side="left")
        self.letters_open = Button(actions, "Open folder", lambda: open_path(self._letters_dir), kind="ghost")
        self.letters_open.pack(side="left", padx=px(8))
        self.letters_open.state(["disabled"])
        self.letters_result = self._result_box(b)

        # ---------- report (D)
        rp = Card(cards, "Monthly report", "Key numbers, status split, score distribution, "
                                                          "skill coverage, top candidates and the interview list – 7 slides, native charts.")
        rp.grid(row=0, column=1, sticky="nsew")
        file_badge(rp, "P", C["accent"])
        r = rp.body
        field_label(r, "Intake month").pack(anchor="w")
        self.month_var = tk.StringVar(value=ALL_MONTHS)
        self.month_box = ttk.Combobox(r, textvariable=self.month_var, state="readonly", values=[ALL_MONTHS])
        self.month_box.pack(fill="x", pady=(px(6), px(14)))
        actions = tk.Frame(r, bg=C["surface"])
        actions.pack(fill="x")
        self.report_btn = Button(actions, "Generate report", self.report, kind="primary")
        self.report_btn.pack(side="left")
        self.report_open = Button(actions, "Open report", lambda: open_path(self._report_path), kind="ghost")
        self.report_open.pack(side="left", padx=px(8))
        self.report_open.state(["disabled"])
        self.report_result = self._result_box(r)
        self._refresh_months()

    def _result_box(self, parent):
        box = tk.Frame(parent, bg=C["surface_alt"], highlightthickness=1, highlightbackground=C["border"])
        box.pack(fill="x", pady=(px(16), 0))
        label = WrapLabel(box, text="Nothing generated yet.", font=F["small"], fg=C["muted"], bg=C["surface_alt"])
        label.pack(fill="x", padx=px(14), pady=px(12))
        return label

    # ---------------------------------------------------------------- events
    def on_event(self, name, data):
        if name == "excel_written":
            self.xlsx_var.set(data["path"])
            self._preview()
        elif name == "results_updated":
            self._refresh_months()

    def on_show(self):
        self._refresh_months()
        self._preview()  # HR may have edited the file in Excel meanwhile

    def _preview(self, force=False):
        """Count HR decisions in the reviewed Excel and warn about problems before letters go out.
        The file is only read again when it changed (or on Refresh), so opening the page stays quick."""
        path = self.xlsx_var.get().strip()
        try:
            st = Path(path).stat() if path else None
            stamp = (path, st.st_mtime, st.st_size) if st else (path,)
        except OSError:
            stamp = (path,)
        if not force and stamp == getattr(self, "_preview_stamp", None):
            return
        self._preview_stamp = stamp
        self.preview_warn.pack_forget()
        if not path or not Path(path).exists():
            self.preview_text.configure(text="Run the screening first, or choose the Excel saved after screening.",
                                        fg=C["muted"])
            self._set_ready(False)
            return
        try:
            df = read_candidates(path)
        except Exception as exc:  # open in Excel, wrong file, …
            self.preview_text.configure(text=f"Could not read this file ({type(exc).__name__}).", fg=C["reject"])
            self._set_ready(False)
            return
        self._set_ready(True)
        hr = df["hr_decision"].astype(str).str.strip().str.title()
        filled = int(hr.isin(["Invite", "Reject", "Hold"]).sum())
        auto = df["status"].map({"Shortlist": "Invite", "Reject": "Reject"}).fillna("Hold")
        final = hr.where(hr.isin(["Invite", "Reject", "Hold"]), auto)
        n = final.value_counts()
        self.preview_text.configure(
            fg=C["text2"],
            text=f"{len(df)} candidates  ·  HR decided {filled}  ·  letters: {int(n.get('Invite', 0))} invitations, "
                 f"{int(n.get('Reject', 0))} rejections  ·  {int(n.get('Hold', 0))} on hold")
        warnings = []
        names, emails = df["name"].astype(str), df["email"].astype(str)
        if (names.str.match(r"^(Candidate C\d+|\(hidden\))$").all() and len(df)) or (emails == "[REDACTED]").any():
            warnings.append("This Excel was exported in blind mode, so letters would say “Dear Candidate”. "
                            "Export it again with blind mode off.")
        if filled == 0:
            warnings.append("No HR decision filled in yet: Shortlist gets an invitation, Reject a rejection, "
                            "Review is held.")
        if warnings:
            self.preview_warn.set("\n".join(warnings))
            self.preview_warn.pack(fill="x", pady=(px(12), 0))

    def _set_ready(self, ok):
        """Generate buttons only work once there is a readable candidates Excel."""
        if self.app.busy:
            return
        for btn in (self.letters_btn, self.report_btn, self.xlsx_open):
            btn.state(["!disabled" if ok else "disabled"])

    def _refresh_months(self):
        months = self.data.batch_months
        self.month_box.configure(values=[ALL_MONTHS] + months)
        if len(months) == 1:
            self.month_var.set(months[0])
        elif self.month_var.get() not in [ALL_MONTHS] + months:
            self.month_var.set(ALL_MONTHS)

    # ---------------------------------------------------------------- helpers
    def _source(self):
        path = self.xlsx_var.get().strip()
        if not path or not Path(path).exists():
            messagebox.showwarning("CVPilot", "Choose the reviewed candidates Excel first.", parent=self)
            return None
        return path

    def _job_title(self):
        return self.data.job_config.job_title if self.data.job_config else ""

    def _month(self):
        m = self.month_var.get()
        return "" if m == ALL_MONTHS else m

    def _out_dir(self):
        return Path(self.data.settings["output_dir"])

    # ---------------------------------------------------------------- actions
    def letters(self):
        src = self._source()
        if not src:
            return
        self.data.settings["company"] = self.company_var.get()
        self.data.settings["hr_contact"] = self.contact_var.get()
        out = self._out_dir() / f"letters_{datetime.now():%Y%m%d_%H%M}"
        self.letters_btn.state(["disabled"])
        company, contact, job = self.company_var.get(), self.contact_var.get(), self._job_title()

        def done(res):
            self.letters_btn.state(["!disabled"])
            self._letters_dir = str(out)
            self.letters_open.state(["!disabled"])
            self.letters_result.configure(
                fg=C["shortlist"],
                text=f"✓  {res['invitations']} invitations  ·  {res['rejections']} rejections  ·  "
                     f"{res['skipped']} on hold\n{out.name}")
            self.app.log(f"Letters written to {out}", "ok")
            self.app.toast_msg(f"{res['invitations'] + res['rejections']} letters written", "ok",
                               "Open folder", lambda: open_path(str(out)))

        def fail(exc):
            self.letters_btn.state(["!disabled"])
            self.app._default_error(exc)

        def progress(i, total, _name):
            self.letters_result.configure(fg=C["muted"], text=f"Writing letter {i} of {total}…")

        self.app.run_task(lambda progress: make_letters(src, out, job, company, contact, on_progress=progress),
                          on_done=done, on_error=fail, on_progress=progress, busy_text="Writing letters…")

    def report(self):
        src = self._source()
        if not src:
            return
        month = self._month()
        stamp = month.replace("-", "_") if month else f"{datetime.now():%Y_%m}"
        out = self._out_dir() / f"recruitment_report_{stamp}.pptx"
        self.report_btn.state(["disabled"])
        job = self._job_title()

        def done(path):
            path = path or str(out)
            self.report_btn.state(["!disabled"])
            self._report_path = str(path)
            self.report_open.state(["!disabled"])
            self.report_result.configure(fg=C["shortlist"], text=f"✓  {Path(path).name}")
            self.app.log(f"Report saved: {path}", "ok")
            self.app.toast_msg("Monthly report ready", "ok", "Open", lambda: open_path(self._report_path))

        def fail(exc):
            self.report_btn.state(["!disabled"])
            self.app._default_error(exc)

        resume_dir = self.data.resume_dir  # lets the report show the candidates' photos
        self.app.run_task(lambda: call_supported(make_report, src, out, job_title=job, batch_month=month,
                                                 resume_dir=resume_dir),
                          on_done=done, on_error=fail, busy_text="Building report…")


if __name__ == "__main__":
    preview(OutputPanel)
