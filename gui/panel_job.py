"""Page 1 - Job: load the job configuration and show how candidates will be scored.

Owner: A.
Test data is not part of the app: see test_data/ and tools/generate_test_data.py.
"""

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from core.config import ConfigError, load_job_config
from core.data_gen import make_config_template
from core.schema import EDU_LEVELS

from .base import BasePanel, preview
from .theme import C, F, ellipsize, px, text_width
from .widgets import Button, Card, Chips, PathPicker, WrapLabel, field_label, open_path, round_rect


class JobPanel(BasePanel):
    key, title, icon = "job", "Job", "◆"
    subtitle = "Define what the role needs. HR edits job_config.xlsx – no code changes."

    def build(self):
        self.body.columnconfigure(0, weight=3, uniform="col")
        self.body.columnconfigure(1, weight=2, uniform="col")
        self.body.rowconfigure(0, weight=1)

        # ---------- left: job configuration
        cfg_card = Card(self.body, "Job configuration",
                        "Skills, weights, minimum experience and thresholds are read from this Excel file.")
        cfg_card.grid(row=0, column=0, sticky="nsew", padx=(0, px(18)))
        b = cfg_card.body
        self.cfg_var = tk.StringVar(value=self.data.config_path)
        PathPicker(b, "Config file", self.cfg_var, kind="file", filetypes=[("Excel", "*.xlsx")],
                   on_change=lambda v: self.load_config()).pack(fill="x")
        row = tk.Frame(b, bg=C["surface"])
        row.pack(fill="x", pady=(px(10), px(12)))
        Button(row, "Reload", self.load_config, small=True).pack(side="left")
        Button(row, "Open in Excel", lambda: open_path(self.cfg_var.get()), kind="ghost", small=True).pack(
            side="left", padx=px(6))
        Button(row, "New template…", self.new_template, kind="ghost", small=True).pack(side="left")

        facts = tk.Frame(b, bg=C["surface_alt"], padx=px(16), pady=px(8))
        facts.pack(fill="x", pady=(0, px(12)))
        self.fact_labels = {}
        # thresholds and weights are drawn on the right ("How candidates are scored"), so not repeated here
        items = [("job_title", "Job title"), ("min_years", "Min. experience"), ("min_education", "Min. education")]
        for i, (key, label) in enumerate(items):
            cell = tk.Frame(facts, bg=C["surface_alt"])
            cell.grid(row=i // 3, column=i % 3, sticky="w", padx=(0, px(26)), pady=px(4))
            facts.columnconfigure(i % 3, weight=1)
            field_label(cell, label).pack(anchor="w")
            val = tk.Label(cell, text="–", font=F["body_bold"], fg=C["text"], bg=C["surface_alt"])
            val.pack(anchor="w", pady=(px(2), 0))
            self.fact_labels[key] = val

        tk.Label(b, text="Skills", font=F["small_bold"], fg=C["text2"], bg=C["surface"]).pack(anchor="w",
                                                                                         pady=(0, px(6)))
        cols = ("weight", "required", "synonyms")
        tree_frame = tk.Frame(b, bg=C["border"], padx=1, pady=1)
        tree_frame.pack(fill="both", expand=True)
        self.skills = ttk.Treeview(tree_frame, columns=cols, show="tree headings", height=6,
                                   style="Compact.Treeview")
        self.skills.heading("#0", text="Skill", anchor="w")
        self.skills.column("#0", width=max(px(150), text_width("Machine Learning") + px(40)), stretch=False)
        for col, sample, anchor in (("weight", "●●●●○", "center"), ("required", "✓ Required", "center")):
            self.skills.heading(col, text=col.title())
            self.skills.column(col, width=max(text_width(sample), text_width(col.title(), "tiny_bold")) + px(30),
                               anchor=anchor, stretch=False)
        self.skills.heading("synonyms", text="Synonyms that also count", anchor="w")
        self.skills.column("synonyms", width=px(260), anchor="w", stretch=True)
        self.skills.tag_configure("req", foreground=C["accent_hover"])
        self.skills.tag_configure("odd", background=C["surface_alt"])
        sb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.skills.yview)
        self.skills.configure(yscrollcommand=sb.set)
        self.skills.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._skills_w = 0
        self.skills.bind("<Configure>", self._skills_resized)
        self.skills_empty = tk.Label(tree_frame, text="No job configuration loaded yet.\n"
                                                      "Choose a config file, or create one with New template…",
                                     font=F["small"], fg=C["muted"], bg=C["surface"], justify="center")
        self.skills_empty.place(relx=0.5, rely=0.5, anchor="center")

        # ---------- right: how the score works (same numbers the scorer uses)
        rules = Card(self.body, "How candidates are scored",
                     "Every CV gets the same three-part score, 0–100. The numbers come from the config file.")
        rules.grid(row=0, column=1, sticky="nsew")
        g = rules.body
        field_label(g, "Score weights").pack(anchor="w")
        self.weight_bar = tk.Canvas(g, height=px(54), bg=C["surface"], highlightthickness=0)
        self.weight_bar.pack(fill="x", pady=(px(8), px(10)))
        self.part_text = {}
        for key, color, head in (("skills", C["accent"], "Skills"), ("experience", C["info"], "Experience"),
                                 ("education", C["shortlist"], "Education")):
            row = tk.Frame(g, bg=C["surface"])
            row.pack(fill="x", pady=px(3))
            dot = tk.Canvas(row, width=px(10), height=px(10), bg=C["surface"], highlightthickness=0)
            dot.create_oval(0, 0, px(10), px(10), fill=color, outline="")
            dot.pack(side="left", anchor="n", pady=(px(5), 0))
            txt = tk.Frame(row, bg=C["surface"])
            txt.pack(side="left", fill="x", expand=True, padx=(px(10), 0))
            tk.Label(txt, text=head, font=F["small_bold"], fg=C["text"], bg=C["surface"], anchor="w").pack(fill="x")
            self.part_text[key] = WrapLabel(txt, text="–", font=F["tiny"], fg=C["text2"], bg=C["surface"])
            self.part_text[key].pack(fill="x")

        field_label(g, "Decision").pack(anchor="w", pady=(px(18), 0))
        self.scale = tk.Canvas(g, height=px(64), bg=C["surface"], highlightthickness=0)
        self.scale.pack(fill="x", pady=(px(8), px(4)))
        self.rule_note = WrapLabel(g, text="", font=F["tiny"], fg=C["text2"], bg=C["surface"])
        self.rule_note.pack(fill="x")

        field_label(g, "Required skills").pack(anchor="w", pady=(px(16), px(6)))
        self.required = Chips(g)
        self.required.pack(fill="x")
        for c in (self.weight_bar, self.scale):
            c.bind("<Configure>", lambda e: self._draw_rules())
        self._draw_rules()

        if self.data.config_path and Path(self.data.config_path).exists():
            self.after(100, self.load_config)

    # ---------------------------------------------------------------- actions
    def load_config(self):
        path = self.cfg_var.get().strip()
        if not path:
            return
        try:
            cfg = load_job_config(path)
        except ConfigError as exc:
            self.app.log(f"Config error: {exc}", "error")
            messagebox.showerror("Job configuration", str(exc), parent=self)
            return
        self.data.job_config, self.data.config_path = cfg, path
        self.data.settings["config_path"] = path
        self._show_config(cfg)
        self._update_rules(cfg)
        self.app.log(f"Loaded job config: {cfg.job_title}, {len(cfg.skills)} skills", "ok")
        self.app.notify("config_changed", config=cfg)

    def _show_config(self, cfg):
        f = self.fact_labels
        f["job_title"].configure(text=cfg.job_title)
        f["min_years"].configure(text=f"{cfg.min_years:g} years")
        f["min_education"].configure(text=cfg.min_education)
        self.skills_empty.place_forget()
        self._cfg_shown = cfg
        # show every skill (up to 12) without scrolling – HR should see the whole list at a glance
        self.skills.configure(height=max(4, min(len(cfg.skills), 12)))
        self._fill_skills()

    def _skills_resized(self, event):
        if abs(event.width - self._skills_w) > 4:
            self._skills_w = event.width
            self._fill_skills()

    def _fill_skills(self, _event=None):
        """(Re)fill the skill rows; synonyms are shortened to the column's real width, so they never clip."""
        cfg = getattr(self, "_cfg_shown", None)
        if cfg is None:
            return
        self.skills.delete(*self.skills.get_children())
        used = sum(self.skills.column(c, "width") for c in ("#0", "weight", "required"))
        tree_w = self.skills.winfo_width() if self.skills.winfo_width() > 1 else used + px(260)
        syn_w = max(tree_w - used, px(120)) - px(24)
        top_w = max([int(round(x.weight)) for x in cfg.skills] + [1])
        for i, s in enumerate(cfg.skills):
            tags = (("req",) if s.required else ()) + (("odd",) if i % 2 else ())
            w = int(round(s.weight))
            dots = "●" * w + "○" * max(0, top_w - w) if top_w <= 6 else f"{s.weight:g}"
            self.skills.insert("", "end", text=s.name, values=(dots, "✓ Required" if s.required else "",
                                                               ellipsize(", ".join(s.synonyms), syn_w)), tags=tags)

    def new_template(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="job_config.xlsx",
                                            filetypes=[("Excel", "*.xlsx")], parent=self)
        if path:
            make_config_template(path)
            self.cfg_var.set(path)
            self.load_config()

    # ---------------------------------------------------------------- scoring card
    def _draw_rules(self):
        cfg = self.data.job_config
        wb, sc = self.weight_bar, self.scale
        wb.delete("all")
        sc.delete("all")
        w = max(wb.winfo_width(), 200)
        if cfg is None:
            wb.create_text(0, px(20), text="Load a config file to see the rules.", anchor="w", font=F["small"],
                           fill=C["muted"])
            return
        parts = [(cfg.weight_skills, C["accent"], "Skills"), (cfg.weight_experience, C["info"], "Experience"),
                 (cfg.weight_education, C["shortlist"], "Education")]
        # stacked weight bar with % labels underneath each segment
        x, bh = 0, px(14)
        round_rect(wb, 0, 0, w, bh, bh / 2, fill=C["border"], outline="")
        for share, color, label in parts:
            seg = w * share
            if seg <= 0:
                continue
            wb.create_rectangle(x, 0, x + seg, bh, fill=color, width=0)
            wb.create_text(x + 2, bh + px(16), text=f"{share:.0%}", anchor="w", font=F["body_bold"], fill=color)
            wb.create_text(x + 2, bh + px(32), text=label, anchor="w", font=F["tiny"], fill=C["muted"])
            x += seg
            if x < w - 1:
                wb.create_line(x, 0, x, bh, fill=C["surface"], width=2)

        # decision scale 0-100: Reject | Review | Shortlist
        w = max(sc.winfo_width(), 200)
        y0, h = px(6), px(14)
        X = lambda v: w * v / 100  # noqa: E731
        zones = [(0, cfg.reject_threshold, C["reject"], "Reject"),
                 (cfg.reject_threshold, cfg.shortlist_threshold, C["review"], "Review"),
                 (cfg.shortlist_threshold, 100, C["shortlist"], "Shortlist")]
        for lo, hi, color, label in zones:
            if hi > lo:
                sc.create_rectangle(X(lo), y0, X(hi), y0 + h, fill=color, width=0)
                sc.create_text((X(lo) + X(hi)) / 2, y0 + h + px(14), text=label, font=F["tiny_bold"], fill=color)
        for v in (cfg.reject_threshold, cfg.shortlist_threshold):
            sc.create_line(X(v), y0 - px(4), X(v), y0 + h + px(2), fill=C["text"], width=2)
            sc.create_text(X(v), y0 + h + px(34), text=f"{v:g}", font=F["tiny_bold"], fill=C["text"])
        sc.create_text(1, y0 + h + px(34), text="0", anchor="w", font=F["tiny"], fill=C["muted"])
        sc.create_text(w - 1, y0 + h + px(34), text="100", anchor="e", font=F["tiny"], fill=C["muted"])

    def _update_rules(self, cfg):
        below = [k for k, v in EDU_LEVELS.items() if v == EDU_LEVELS.get(cfg.min_education, 0) - 1]
        self.part_text["skills"].configure(
            text="Weighted share of the listed skills found in the CV (a skill or any of its synonyms).")
        self.part_text["experience"].configure(
            text=f"Years of work ÷ {cfg.min_years:g} required years, capped at 100. Not found = 0 and a flag.")
        self.part_text["education"].configure(
            text=f"{cfg.min_education} or higher = 100" + (f", {below[0]} = 50" if below else "") + ", lower = 0.")
        self.rule_note.configure(
            text=f"Shortlist needs a score of {cfg.shortlist_threshold:g}+ and every required skill. "
                 f"Below {cfg.reject_threshold:g} is a reject; everything else goes to HR review.")
        self.required.set([s.name for s in cfg.skills if s.required], "info", empty="None")
        self._draw_rules()


if __name__ == "__main__":
    preview(JobPanel)
