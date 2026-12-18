"""Page 5 - Settings: AI switch and DeepSeek key, output folder, blind mode.

Owner: E.
Settings are saved in ~/.cvpilot/settings.json on this computer only.
"""

import sys
import tkinter as tk
from tkinter import ttk

from core import ai_engine
from core.settings import SETTINGS_PATH

from .base import BasePanel, preview
from .theme import C, F, px
from .widgets import Button, Callout, Card, PathPicker, Switch, WrapLabel, field_label


def _short(path):
    """~/... instead of the full home path."""
    from pathlib import Path
    try:
        return "~/" + str(Path(path).relative_to(Path.home()))
    except ValueError:
        return str(path)


class SettingsPanel(BasePanel):
    key, title, icon = "settings", "Settings", "⚙"
    nav_group = "system"
    subtitle = "AI is optional – CVPilot is complete without it."

    def build(self):
        s = self.data.settings
        ai = s["ai"]
        grid = tk.Frame(self.body, bg=C["bg"])
        grid.pack(fill="x")
        grid.columnconfigure(0, weight=1, uniform="set")
        grid.columnconfigure(1, weight=1, uniform="set")

        # ---------- AI
        card = Card(grid, "AI enhancement  ·  DeepSeek",
                    "Reads unusual CVs better and adds a one-line comment. The scoring rules stay the same.")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, px(18)))
        b = card.body
        self.use_ai = tk.BooleanVar(value=s.get("use_ai", False))
        Switch(b, "Use AI by default", self.use_ai).pack(anchor="w", pady=(0, px(16)))

        field_label(b, "API key").pack(anchor="w")
        key_row = tk.Frame(b, bg=C["surface"])
        key_row.pack(fill="x", pady=(px(6), px(14)))
        self.key_var = tk.StringVar(value=ai.get("api_key", ""))
        self.key_entry = ttk.Entry(key_row, textvariable=self.key_var, show="•")
        self.key_entry.pack(side="left", fill="x", expand=True)
        self.show_key = tk.BooleanVar(value=False)
        self.show_btn = Button(key_row, "Show", self._toggle_key, kind="ghost", small=True)
        self.show_btn.pack(side="left", padx=(px(8), 0))

        self.url_var = tk.StringVar(value=ai.get("base_url", ""))
        self.model_var = tk.StringVar(value=ai.get("model", ""))
        self.workers_var = tk.IntVar(value=int(ai.get("workers", 4)))
        g = tk.Frame(b, bg=C["surface"])
        g.pack(fill="x")
        g.columnconfigure(0, weight=3)
        g.columnconfigure(1, weight=2)
        g.columnconfigure(2, weight=0)
        for col, (label, widget) in enumerate([
            ("Base URL", ttk.Entry(g, textvariable=self.url_var)),
            ("Model", ttk.Entry(g, textvariable=self.model_var)),
            ("Parallel", ttk.Spinbox(g, from_=1, to=8, textvariable=self.workers_var, width=4)),
        ]):
            pad = (0, px(10)) if col < 2 else (0, 0)
            field_label(g, label).grid(row=0, column=col, sticky="w", padx=pad)
            widget.grid(row=1, column=col, sticky="ew", padx=pad, pady=(px(6), px(16)))

        test_row = tk.Frame(b, bg=C["surface"])
        test_row.pack(fill="x")
        self.test_btn = Button(test_row, "Test connection", self.test, kind="secondary")
        self.test_btn.pack(side="left")
        self.test_result = WrapLabel(test_row, text="", font=F["small"], bg=C["surface"], fg=C["muted"])
        self.test_result.pack(side="left", fill="x", expand=True, padx=px(12))
        fb = Callout(b, "IF THE AI FAILS", "info")
        fb.set("No key, no network or an unreadable answer: that CV is scored by the rule engine and "
               "flagged – the run never stops.")
        fb.pack(fill="x", pady=(px(18), 0))

        # ---------- general
        right = tk.Frame(grid, bg=C["bg"])
        right.grid(row=0, column=1, sticky="nsew")
        gen = Card(right, "General")
        gen.pack(fill="x")
        g2 = gen.body
        self.out_var = tk.StringVar(value=s.get("output_dir", ""))
        field_label(g2, "Output folder  ·  Excel, letters, reports").pack(anchor="w")
        PathPicker(g2, None, self.out_var, kind="dir").pack(fill="x", pady=(px(6), px(14)))
        self.company_var = tk.StringVar(value=s.get("company", ""))
        self.contact_var = tk.StringVar(value=s.get("hr_contact", ""))
        form = tk.Frame(g2, bg=C["surface"])
        form.pack(fill="x")
        form.columnconfigure(0, weight=1, uniform="f")
        form.columnconfigure(1, weight=1, uniform="f")
        for col, (label, var) in enumerate((("Company name", self.company_var), ("HR contact", self.contact_var))):
            pad = (0 if col == 0 else px(12), 0)
            field_label(form, label).grid(row=0, column=col, sticky="w", padx=pad)
            ttk.Entry(form, textvariable=var).grid(row=1, column=col, sticky="ew", padx=pad, pady=(px(6), px(16)))

        tk.Frame(g2, bg=C["border"], height=1).pack(fill="x", pady=(0, px(14)))
        self.blind_var = tk.BooleanVar(value=s.get("blind_mode", False))
        Switch(g2, "Blind mode", self.blind_var).pack(anchor="w")
        WrapLabel(g2, text="Hides names, contact details and file names on screen and in the Excel. "
                           "AI comments are rewritten to say “the candidate”.",
                  font=F["small"], fg=C["muted"], bg=C["surface"]).pack(fill="x", pady=(px(6), px(16)))
        field_label(g2, "Folder watch delay (seconds)").pack(anchor="w")
        self.debounce_var = tk.DoubleVar(value=float(s.get("watch_debounce", 3)))
        ttk.Spinbox(g2, from_=1, to=30, increment=1, textvariable=self.debounce_var, width=6).pack(
            anchor="w", pady=(px(6), 0))

        keys = Card(right, "Keyboard shortcuts")
        keys.pack(fill="both", expand=True, pady=(px(18), 0))
        mod = "⌘" if sys.platform == "darwin" else "Ctrl+"
        kg = keys.body
        kg.columnconfigure(1, weight=1)
        for i, (combo, what) in enumerate(((f"{mod}R", "Run the screening"),
                                           (f"{mod}1 – {mod}5", "Go to a page"),
                                           (f"{mod}F", "Search the results"),
                                           ("Esc", "Clear search and filters"),
                                           ("Double-click / ↵", "Open the original CV"))):
            tk.Label(kg, text=combo, font=F["small_bold"], fg=C["text"], bg=C["surface_alt"], padx=px(8),
                     pady=px(2)).grid(row=i, column=0, sticky="w", pady=px(3))
            tk.Label(kg, text=what, font=F["small"], fg=C["text2"], bg=C["surface"]).grid(
                row=i, column=1, sticky="w", padx=(px(12), 0))

        # ---------- save: in the page header, so it is always visible
        self.saved = tk.Label(self.header_actions, text=f"Stored only on this computer  ·  {_short(SETTINGS_PATH)}",
                              font=F["small"], fg=C["muted"], bg=C["bg"])
        self.saved.pack(side="left", padx=(0, px(14)))
        Button(self.header_actions, "Save settings", self.save, kind="primary").pack(side="left")

    def _toggle_key(self):
        self.show_key.set(not self.show_key.get())
        self.key_entry.configure(show="" if self.show_key.get() else "•")
        self.show_btn.configure(text="Hide" if self.show_key.get() else "Show")

    def on_event(self, name, data):
        if name == "settings_changed":
            s = self.data.settings
            self.use_ai.set(s.get("use_ai", False))
            self.blind_var.set(s.get("blind_mode", False))

    def _collect(self):
        s = self.data.settings
        s["use_ai"] = self.use_ai.get()
        s["blind_mode"] = self.blind_var.get()
        s["output_dir"] = self.out_var.get().strip() or s["output_dir"]
        s["company"] = self.company_var.get()
        s["hr_contact"] = self.contact_var.get()
        try:
            s["watch_debounce"] = float(self.debounce_var.get())
            workers = int(self.workers_var.get())
        except (tk.TclError, ValueError):
            workers = 4
        s["ai"].update({"api_key": self.key_var.get().strip(), "base_url": self.url_var.get().strip(),
                        "model": self.model_var.get().strip(), "workers": max(1, min(workers, 8))})
        return s

    def save(self):
        self._collect()
        self.app.save_settings()
        self.app.notify("settings_changed")
        self.app.log("Settings saved", "ok")
        self.app.toast_msg("Settings saved", "ok")
        self.saved.configure(text="✓  Saved", fg=C["shortlist"])
        self.after(2500, lambda: self.saved.configure(
            text=f"Stored only on this computer  ·  {_short(SETTINGS_PATH)}", fg=C["muted"]))

    def test(self):
        ai_settings = dict(self._collect()["ai"])
        self.test_btn.state(["disabled"])
        self.test_result.configure(text="Testing…", fg=C["muted"])

        def done(result):
            ok, msg = result
            self.test_btn.state(["!disabled"])
            self.test_result.configure(text=("✓  " if ok else "✗  ") + msg, fg=C["shortlist"] if ok else C["reject"])
            self.app.log(f"DeepSeek test: {msg}", "ok" if ok else "warn")

        def fail(exc):
            self.test_btn.state(["!disabled"])
            self.test_result.configure(text=f"✗  {exc}", fg=C["reject"])

        self.app.run_task(ai_engine.test_connection, ai_settings, on_done=done, on_error=fail,
                          busy_text="Testing DeepSeek…")


if __name__ == "__main__":
    preview(SettingsPanel)
