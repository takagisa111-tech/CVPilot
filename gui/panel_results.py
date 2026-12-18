"""Page 3 - Results: ranked candidate table, filters, detail view, Excel export.

Owner: D.
"""

import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

import pandas as pd

from core.excel_out import write_excel
from core.parser import name_from_filename
from core.photos import find_photo
from core.privacy import redact_name
from core.schema import EDU_LEVELS

from .base import BasePanel, preview
from .theme import C, F, STATUS_BG, STATUS_COLORS, px, text_width
from .widgets import (Avatar, Badge, Button, Callout, Card, Chips, ScoreBar, ScoreRing, ScrollFrame, Segmented,
                      Switch, WrapLabel, call_supported, field_label, initials_image, initials_of, open_path,
                      photo_image, status_dot)

# (key, heading, sample text that must fit, anchor). Widths are measured with the real font, so
# 125-200 % screens never cut a header or a value. "name" takes whatever width is left.
COLUMNS = [
    ("candidate_id", "ID", "C000", "center"),
    ("name", "Name", "Candidate C000", "w"),
    ("total_score", "Score", "100.0", "center"),
    ("skills_hit", "Skills", "10 / 10", "center"),
    ("education_level", "Education", "Bachelor", "w"),
    ("role", "Role", "Business Analyst", "w"),
    ("flags", "Flags", "⚠ 2", "center"),
]
DROP_ORDER = ["education_level", "skills_hit", "role"]   # hidden first when the table is narrow
SORT_KEYS = {"#0": "status"}
# what HR can pick in "Sort by": label -> (key, descending)
SORT_CHOICES = {
    "Best match (score)": ("rank", False),
    "Name A → Z": ("name", False),
    "Name Z → A": ("name", True),
    "Most experience": ("years_experience", True),
    "Highest education": ("education_level", True),
    "Most skills matched": ("skills_hit", True),
    "Needs a check first": ("flags", True),
    "Role": ("role", False),
}
STATUS_FILTERS = ["All", "Shortlist", "Review", "Reject"]
DATA_FLAGS = ("Missing name", "Missing email", "Missing phone", "not found")
SEARCH_HINT = "Search name, skill or ID"
MOD = "Command" if sys.platform == "darwin" else "Control"


def display_name(row, blind=False):
    """Name to show: hidden in blind mode; falls back to the file name when the CV had none."""
    if blind:
        return f"Candidate {row['candidate_id']}"
    name = str(row.get("name") or "").strip()
    if name:
        return name
    guess = name_from_filename(str(row.get("file_name") or ""))
    return f"{guess}*" if guess else "(name not found)"


def _split(value):
    return [x.strip() for x in str(value or "").split(";") if x.strip()]


class ResultsPanel(BasePanel):
    key, title, icon = "results", "Results", "▤"
    subtitle = "Ranked candidates. Rows in yellow are missing information – check them before deciding."

    def build(self):
        self._sort = ("rank", False)
        self._rows = {}
        self._photos = {}          # file_name -> Path | None (looked up in the background)
        self._photo_job = False
        self.tree = None

        # ---------- page actions (header, top right)
        Button(self.header_actions, "Open Excel", lambda: open_path(self.data.excel_path), kind="ghost",
               small=True).pack(side="right")
        Button(self.header_actions, "Export Excel…", self.export, kind="secondary", small=True).pack(
            side="right", padx=(0, px(6)))

        # ---------- filters
        bar = tk.Frame(self.body, bg=C["bg"])
        bar.pack(fill="x", pady=(0, px(14)))
        search_box = tk.Frame(bar, bg=C["surface"], highlightthickness=1, highlightbackground=C["border_strong"],
                              highlightcolor=C["accent"])
        search_box.pack(side="left")
        tk.Label(search_box, text="⌕", font=F["body_bold"], fg=C["muted"], bg=C["surface"]).pack(
            side="left", padx=(px(10), 0))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self.refresh())
        self.search = tk.Entry(search_box, textvariable=self.search_var, font=F["body"], relief="flat", bd=0,
                               bg=C["surface"], fg=C["text"], insertbackground=C["text"], width=22)
        self.search.pack(side="left", padx=(px(6), px(10)), pady=px(8))
        _placeholder(self.search, self.search_var, SEARCH_HINT)

        self.status_var = tk.StringVar(value="All")
        Segmented(bar, self.status_var, STATUS_FILTERS, command=self.refresh).pack(side="left", padx=(px(14), 0))
        self.flag_var = tk.BooleanVar(value=False)
        Switch(bar, "Flagged only", self.flag_var, command=self.refresh).pack(side="left", padx=(px(18), 0))
        self.blind_var = tk.BooleanVar(value=self.data.settings.get("blind_mode", False))
        Switch(bar, "Blind mode", self.blind_var, command=self._blind_changed).pack(side="left", padx=(px(16), 0))

        # ---------- table + detail
        split = tk.Frame(self.body, bg=C["bg"])
        split.pack(fill="both", expand=True)
        detail = Card(split, padding=18)
        detail.configure(width=px(360))
        detail.pack(side="right", fill="y")
        detail.pack_propagate(False)
        table_card = Card(split, padding=10)
        table_card.pack(side="left", fill="both", expand=True, padx=(0, px(18)))
        top = tk.Frame(table_card.body, bg=C["surface"])
        top.pack(fill="x", padx=px(10), pady=(px(4), px(8)))
        self.summary = tk.Label(top, text="", font=F["small_bold"], fg=C["text2"], bg=C["surface"], anchor="w")
        self.summary.pack(side="left")
        tk.Label(top, text="Sort by", font=F["small"], fg=C["muted"], bg=C["surface"]).pack(
            side="left", padx=(px(16), px(6)))
        self.sort_var = tk.StringVar(value="Best match (score)")
        self.sort_box = ttk.Combobox(top, textvariable=self.sort_var, state="readonly", values=list(SORT_CHOICES),
                                     width=max(len(k) for k in SORT_CHOICES) - 1, font=F["small"])
        self.sort_box.pack(side="left")
        self.sort_box.bind("<<ComboboxSelected>>", lambda e: self._sort_choice())
        self.mix = tk.Canvas(top, height=px(18), bg=C["surface"], highlightthickness=0)
        self.mix.pack(side="right")

        tb = tk.Frame(table_card.body, bg=C["surface"])
        tb.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tb, columns=[c[0] for c in COLUMNS], show="tree headings", selectmode="browse")
        self.thumb = max(px(24), int(ttk.Style(self).lookup("Treeview", "rowheight") or px(34)) - px(10))
        self._widths = {"#0": text_width("Shortlist") + self.thumb + px(34)}
        self.tree.column("#0", width=self._widths["#0"], minwidth=self._widths["#0"], stretch=False, anchor="w")
        for key, head, sample, anchor in COLUMNS:
            w = max(text_width(sample), text_width(head + "  ▼", "tiny_bold")) + px(22)
            self._widths[key] = w
            self.tree.column(key, width=w, minwidth=w, anchor=anchor, stretch=key == "name")
        self._set_headings()
        self.tree.tag_configure("flag", background=C["flag_bg"])
        self.tree.tag_configure("odd", background=C["surface_alt"])
        self.vsb = ttk.Scrollbar(tb, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=self.vsb.set)
        tb.rowconfigure(0, weight=1)
        tb.columnconfigure(0, weight=1)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._show_detail())
        self.tree.bind("<Double-1>", lambda e: self._open_cv())
        self.tree.bind("<Return>", lambda e: self._open_cv())
        self.tree.bind("<Configure>", lambda e: self._fit_columns())
        right_click = ("<Button-2>", "<Control-Button-1>", "<Button-3>") if sys.platform == "darwin" else ("<Button-3>",)
        for seq in right_click:
            self.tree.bind(seq, self._context_menu)
        self._build_empty(tb)
        self._build_menu()

        self._build_detail(detail.body)

        self.bind_all(f"<{MOD}-f>", self._focus_search, add="+")
        self.search.bind("<Escape>", lambda e: self._clear_filters())
        self.tree.bind("<Escape>", lambda e: self._clear_filters())
        self.refresh()

    # ---------------------------------------------------------------- empty states
    def _build_empty(self, parent):
        self.empty = tk.Frame(parent, bg=C["surface"])
        self.empty_icon = tk.Canvas(self.empty, width=px(56), height=px(56), bg=C["surface"], highlightthickness=0)
        self.empty_icon.create_oval(2, 2, px(54), px(54), fill=C["accent_tint"], outline="")
        self.empty_icon.create_text(px(28), px(28), text="▤", font=F["h2"], fill=C["accent"])
        self.empty_icon.pack()
        self.empty_title = tk.Label(self.empty, text="", font=F["h3"], fg=C["text"], bg=C["surface"])
        self.empty_title.pack(pady=(px(12), px(4)))
        self.empty_text = tk.Label(self.empty, text="", font=F["small"], fg=C["muted"], bg=C["surface"])
        self.empty_text.pack()
        self.empty_btn = Button(self.empty, "", None, kind="soft", small=True)
        self.empty_btn.pack(pady=(px(14), 0))

    def _show_empty(self, title, text, button, command):
        self.empty_title.configure(text=title)
        self.empty_text.configure(text=text)
        self.empty_btn.configure(text=button, command=command)
        self.empty.place(relx=0.5, rely=0.42, anchor="center")
        self.empty.lift()

    # ---------------------------------------------------------------- detail panel
    def _build_detail(self, parent):
        self.d_empty = tk.Frame(parent, bg=C["surface"])
        icon = tk.Canvas(self.d_empty, width=px(48), height=px(48), bg=C["surface"], highlightthickness=0)
        icon.create_oval(2, 2, px(46), px(46), fill=C["surface_alt"], outline=C["border"])
        icon.create_text(px(24), px(24), text="◎", font=F["h3"], fill=C["muted"])
        icon.pack()
        tk.Label(self.d_empty, text="Select a candidate", font=F["body_bold"], fg=C["text2"],
                 bg=C["surface"]).pack(pady=(px(10), px(2)))
        tk.Label(self.d_empty, text="Scores, skills and flags appear here.", font=F["small"], fg=C["muted"],
                 bg=C["surface"]).pack()

        self.d_scroll = ScrollFrame(parent, bg=C["surface"])
        d = self.d_scroll.body
        head = tk.Frame(d, bg=C["surface"])
        head.pack(fill="x")
        self.d_avatar = Avatar(head, size=58)
        self.d_avatar.pack(side="left", anchor="n")
        who = tk.Frame(head, bg=C["surface"])
        who.pack(side="left", fill="x", expand=True, padx=(px(12), 0))
        self.d_name = tk.Label(who, text="", font=F["h2"], fg=C["text"], bg=C["surface"], anchor="w",
                               justify="left", wraplength=px(160))
        self.d_name.pack(fill="x")
        self.d_meta = tk.Label(who, text="", font=F["small"], fg=C["muted"], bg=C["surface"], anchor="w",
                               justify="left", wraplength=px(190))
        self.d_meta.pack(fill="x", pady=(px(2), px(6)))
        self.d_badge = Badge(who)
        self.d_badge.pack(anchor="w")
        self.d_ring = ScoreRing(head, size=84)
        self.d_ring.pack(side="right", anchor="n")

        tk.Frame(d, bg=C["border"], height=1).pack(fill="x", pady=px(14))
        self.bars = {k: ScoreBar(d, label, width=280) for k, label in
                     (("skill_score", "Skills"), ("experience_score", "Experience"),
                      ("education_score", "Education"))}
        for bar in self.bars.values():
            bar.pack(fill="x", pady=px(1))
        self.d_formula = WrapLabel(d, text="", font=F["tiny"], fg=C["muted"], bg=C["surface"])
        self.d_formula.pack(fill="x", pady=(px(6), 0))

        def section(title):
            field_label(d, title).pack(fill="x", pady=(px(16), px(6)))

        section("Matched skills")
        self.d_matched = Chips(d)
        self.d_matched.pack(fill="x")
        section("Missing skills")
        self.d_missing = Chips(d)
        self.d_missing.pack(fill="x")

        section("Profile")
        info = tk.Frame(d, bg=C["surface"])
        info.pack(fill="x")
        info.columnconfigure(1, weight=1)
        self.d_info = {}
        for i, key in enumerate(("Email", "Phone", "Experience", "Education", "Role", "Source")):
            tk.Label(info, text=key, font=F["small"], fg=C["muted"], bg=C["surface"], anchor="w").grid(
                row=i, column=0, sticky="nw", pady=px(3), padx=(0, px(14)))
            val = tk.Label(info, text="", font=F["small"], fg=C["text"], bg=C["surface"], anchor="w",
                           justify="left", wraplength=px(220))
            val.grid(row=i, column=1, sticky="w", pady=px(3))
            self.d_info[key] = val

        self.d_flags = Callout(d, "NEEDS A CHECK", "warn")
        self.d_ai = Callout(d, "AI COMMENT", "ai")
        self.d_actions = tk.Frame(d, bg=C["surface"])
        self.open_cv_btn = Button(self.d_actions, "Open original CV", self._open_cv, kind="secondary", small=True)
        self.open_cv_btn.pack(side="left")
        self.copy_btn = Button(self.d_actions, "Copy email", lambda: self._copy("email"), kind="ghost", small=True)
        self.copy_btn.pack(side="left", padx=px(6))
        self.d_empty.place(relx=0.5, rely=0.45, anchor="center")

    def _build_menu(self):
        self.menu = tk.Menu(self, tearoff=0, bg=C["surface"], fg=C["text"], activebackground=C["accent_soft"],
                            activeforeground=C["text"], bd=0, font=F["small"])
        self.menu.add_command(label="Open original CV", command=self._open_cv)
        self.menu.add_separator()
        self.menu.add_command(label="Copy name", command=lambda: self._copy("name"))
        self.menu.add_command(label="Copy email", command=lambda: self._copy("email"))
        self.menu.add_command(label="Copy phone", command=lambda: self._copy("phone"))

    # ---------------------------------------------------------------- events
    def on_event(self, name, data):
        if name == "results_updated":
            self._photos = {k: v for k, v in self._photos.items() if v is None or Path(v).exists()}
            self.refresh()
        elif name == "resume_dir_changed":
            self._photos = {}
        elif name == "settings_changed":
            self.blind_var.set(self.data.settings.get("blind_mode", False))
            self.refresh()
            self._show_detail()

    def on_show(self):
        # the table is already up to date (results/settings events refresh it); rebuilding it
        # on every visit made switching to this page slow with many candidates
        if getattr(self, "_shown_df", None) is not self.data.df:
            self.refresh()

    def _blind_changed(self):
        self.data.settings["blind_mode"] = self.blind_var.get()
        self.app.refresh_mode()
        self.refresh()
        self._show_detail()

    def _focus_search(self, _=None):
        if self.app.current == self.key:
            self.search.focus_set()
            self.search.select_range(0, "end")
            return "break"

    def _clear_filters(self):
        self.search_var.set("")
        self.status_var.set("All")
        self.flag_var.set(False)
        self.refresh()

    # ---------------------------------------------------------------- table
    def _query(self):
        q = self.search_var.get().strip().lower()
        return "" if q == SEARCH_HINT.lower() else q

    def _filtered(self):
        df = self.data.df
        if df is None or df.empty:
            return None
        q = self._query()
        if q:
            if self.blind_var.get():  # names and file names are hidden: search must not reveal them
                hay = df["matched_skills"].astype(str) + " " + df["candidate_id"].astype(str)
            else:
                hay = (df["name"].astype(str) + " " + df["matched_skills"].astype(str) + " "
                       + df["candidate_id"].astype(str) + " " + df["file_name"].astype(str))
            df = df[hay.str.lower().str.contains(q, regex=False)]
        if self.status_var.get() != "All":
            df = df[df["status"] == self.status_var.get()]
        if self.flag_var.get():
            df = df[df["flags"].astype(str) != ""]
        return self._sorted(df)

    def _sorted(self, df):
        """Sort by the chosen key; ties keep the ranking order (best match first)."""
        key, desc = self._sort
        key = SORT_KEYS.get(key, key)
        df = df.sort_values("rank", kind="stable")
        if key == "name":
            blind = self.blind_var.get()
            order = df.apply(lambda r: display_name(r, blind).lower(), axis=1)
        elif key == "education_level":
            order = df["education_level"].map(EDU_LEVELS).fillna(-1)
        elif key == "skills_hit":
            order = df["matched_skills"].map(lambda v: len(_split(v)))
        elif key == "flags":
            order = df["flags"].map(lambda v: len(_split(v)))
        elif key == "years_experience":
            order = pd.to_numeric(df["years_experience"], errors="coerce").fillna(-1)
        elif key in df.columns:
            order = df[key]
        else:
            return df
        return df.assign(_order=order).sort_values("_order", ascending=not desc, kind="stable").drop(
            columns="_order")

    def _set_headings(self):
        key, desc = self._sort
        arrow = "  ▼" if desc else "  ▲"
        self.tree.heading("#0", text="Status" + (arrow if key == "#0" else ""), anchor="w",
                          command=lambda: self._sort_by("#0"))
        for k, head, _, anchor in COLUMNS:
            self.tree.heading(k, text=head + (arrow if key == k else ""), anchor=anchor,
                              command=lambda c=k: self._sort_by(c))

    def _show_role(self):
        df = self.data.df
        return df is not None and "role" in df.columns and df["role"].astype(str).nunique() > 1

    def _fit_columns(self):
        """Show as many columns as fit; the rest stay in the detail panel (no horizontal scrolling)."""
        avail = self.tree.winfo_width()
        if avail < 50:
            return
        cols = [c[0] for c in COLUMNS if c[0] != "role" or self._show_role()]
        need = lambda cs: self._widths["#0"] + sum(self._widths[c] for c in cs) + px(4)  # noqa: E731
        for col in DROP_ORDER:
            if need(cols) <= avail:
                break
            if col in cols:
                cols.remove(col)
        if list(self.tree["displaycolumns"]) != cols:
            self.tree["displaycolumns"] = cols

    def refresh(self):
        if self.tree is None:  # called while the page is still being built
            return
        self._shown_df = self.data.df
        df = self._filtered()
        prev = self._selected()
        prev_id = prev["candidate_id"] if prev is not None else None
        self.tree.delete(*self.tree.get_children())
        self._rows = {}
        self.empty.place_forget()
        self._set_headings()
        if df is None:
            self.vsb.grid_remove()
            self.summary.configure(text="")
            self.mix.delete("all")
            self._show_empty("No results yet", "Run the screening to rank the candidates.",
                             "Go to Screening  →", lambda: self.app.show("screen"))
            self._clear_detail()
            return
        self.vsb.grid()
        self._fit_columns()
        blind = self.blind_var.get()
        for i, (_, row) in enumerate(df.iterrows()):
            hit, miss = _split(row["matched_skills"]), _split(row["missing_skills"])
            flags = _split(row["flags"])
            values = {
                "candidate_id": row["candidate_id"],
                "name": display_name(row, blind),
                "total_score": f"{float(row['total_score']):.1f}",
                "skills_hit": f"{len(hit)} / {len(hit) + len(miss)}",
                "education_level": row["education_level"],
                "role": row.get("role", ""),
                "flags": f"⚠ {len(flags)}" if flags else "",
            }
            data_flag = any(k in str(row["flags"]) for k in DATA_FLAGS)
            tags = ("flag",) if data_flag else (("odd",) if i % 2 else ())
            iid = self.tree.insert("", "end", text=f"  {row['status']}", values=[values[c[0]] for c in COLUMNS],
                                   tags=tags, image=self._row_image(row, blind))
            self._rows[iid] = row
            if row["candidate_id"] == prev_id:
                self.tree.selection_set(iid)
                self.tree.see(iid)
        full = self.data.df
        self._load_photos()
        self.summary.configure(text=f"{len(df)} of {len(full)} candidates")
        self._draw_mix(full["status"].value_counts())
        if df.empty:
            self._show_empty("No candidates match", "Try another search or filter.",
                             "Clear filters", self._clear_filters)
        if self._selected() is None:
            self._clear_detail()

    # ---------------------------------------------------------------- photos
    def _photo_path(self, row):
        return self._photos.get(str(row["file_name"]))

    def _row_image(self, row, blind):
        """Round CV photo, or the candidate's initials, inside a status-coloured ring.
        Blind mode shows only a status dot (initials would give the name away)."""
        color = STATUS_COLORS.get(row["status"], C["muted"])
        if blind:
            return status_dot(self, color, box=self.thumb)
        photo = self._photo_path(row)
        if photo:
            try:
                return photo_image(self, photo, self.thumb, ring=color, ring_width=max(2, px(2)))
            except Exception:
                pass
        return initials_image(self, initials_of(display_name(row).rstrip("*")), self.thumb, ring=color,
                              fill=STATUS_BG.get(row["status"], C["surface_alt"]), fg=color)

    def _load_photos(self):
        """Look for photos in the CVs in a background thread, then add them to the table."""
        if self._photo_job or not self.data.resume_dir:
            return
        todo = [f for f in self.data.df["file_name"].astype(str) if f not in self._photos]
        if not todo:
            return
        self._photo_job = True
        folder = Path(self.data.resume_dir)

        def done(found):
            self._photo_job = False
            self._photos.update(found)
            self._update_row_images()
            if self._selected() is not None:
                self._show_detail()

        def work():  # quiet background thread: no busy cursor, the table just fills in
            found = {}
            for f in todo:
                found[f] = find_photo(folder / f)
            self.app.call_in_ui(done, found)

        threading.Thread(target=work, daemon=True).start()

    def _update_row_images(self):
        blind = self.blind_var.get()
        for iid, row in self._rows.items():
            self.tree.item(iid, image=self._row_image(row, blind))

    def _draw_mix(self, counts):
        """Status legend, e.g. ● 16 Shortlist ● 13 Review ● 11 Reject (counts for the whole batch)."""
        c = self.mix
        c.delete("all")
        x, cy = 0, px(9)
        for status in ("Shortlist", "Review", "Reject"):
            n = int(counts.get(status, 0))
            c.create_oval(x, cy - px(4), x + px(8), cy + px(4), fill=STATUS_COLORS[status], outline="")
            label = f"{n} {status}"
            c.create_text(x + px(13), cy, text=label, anchor="w", font=F["tiny_bold"], fill=C["text2"])
            x += px(13) + text_width(label, "tiny_bold") + px(14)
        c.configure(width=x)  # legend only: the sort control needs the room

    def _sort_by(self, key):
        """Click on a column heading: sort by it, a second click reverses it."""
        cur, desc = self._sort
        self._sort = (key, not desc if cur == key else key in ("total_score", "skills_hit", "flags",
                                                                  "years_experience"))
        match = [label for label, val in SORT_CHOICES.items() if val == self._sort]
        if self._sort in (("rank", False), ("total_score", True)):
            match = ["Best match (score)"]
        self.sort_var.set(match[0] if match else "Custom order")
        self.refresh()
        self._scroll_top()

    def _sort_choice(self):
        self._sort = SORT_CHOICES.get(self.sort_var.get(), ("rank", False))
        self.refresh()
        self._scroll_top()

    def _scroll_top(self):
        """A new order starts at the top of the list, not where the old one was scrolled to."""
        if self.tree is not None:
            self.tree.yview_moveto(0)

    # ---------------------------------------------------------------- detail
    def _selected(self):
        if self.tree is None:
            return None
        sel = self.tree.selection()
        return self._rows.get(sel[0]) if sel else None

    def _clear_detail(self):
        self.d_scroll.pack_forget()
        self.d_empty.place(relx=0.5, rely=0.45, anchor="center")

    def _show_detail(self):
        row = self._selected()
        if row is None:
            return self._clear_detail()
        self.d_empty.place_forget()
        self.d_scroll.pack(fill="both", expand=True)
        blind = self.blind_var.get()
        real_name = str(row.get("name") or "") or name_from_filename(str(row.get("file_name") or ""))
        status = row["status"]
        self.d_avatar.set("?" if blind else display_name(row).rstrip("*"),
                          color=STATUS_BG.get(status, C["accent_soft"]), fg=STATUS_COLORS.get(status),
                          photo=None if blind else self._photo_path(row))
        self.d_name.configure(text=display_name(row, blind))
        years = row["years_experience"]
        years_txt = "experience unknown" if years is None or years != years or years == "" else \
            f"{float(years):.1f} yrs"
        self.d_meta.configure(text=f"{row['candidate_id']}  ·  Rank #{int(row['rank'])}\n"
                                   f"{row['education_level']}  ·  {years_txt}")
        self.d_badge.set(status, STATUS_COLORS.get(status, C["muted"]), STATUS_BG.get(status, C["surface_alt"]))
        self.d_ring.set(row["total_score"], STATUS_COLORS.get(status))
        for key, bar in self.bars.items():
            bar.set(row[key])
        self.d_formula.configure(text=self._formula(row))
        self.d_matched.set(_split(row["matched_skills"]), "ok")
        self.d_missing.set(_split(row["missing_skills"]), "miss", empty="None")

        hidden = "Hidden in blind mode"
        info = self.d_info
        for key, col in (("Email", "email"), ("Phone", "phone")):
            val = str(row[col] or "")
            info[key].configure(text=hidden if blind else (val or "Not found"),
                                fg=C["muted"] if blind or not val else C["text"])
        info["Experience"].configure(text=years_txt)
        info["Education"].configure(text=str(row["education"] or row["education_level"]))
        month = str(row.get("batch_month", "") or "")
        info["Role"].configure(text=str(row.get("role", "") or "–") + (f"  ·  {month}" if month else ""))
        info["Source"].configure(text=hidden if blind else f"{row['file_name']}  ({row['parse_mode']})",
                                 fg=C["muted"] if blind else C["text"])

        for w in (self.d_flags, self.d_ai, self.d_actions):
            w.pack_forget()
        flags = _split(row["flags"])
        if flags:
            self.d_flags.set("\n".join(f"•  {f}" for f in flags))
            self.d_flags.pack(fill="x", pady=(px(16), 0))
        comment = str(row.get("ai_comment") or "")
        if comment:
            if blind:  # never reveal the name through AI text
                comment = redact_name(comment, real_name)
            self.d_ai.set(comment)
            self.d_ai.pack(fill="x", pady=(px(10), 0))
        self.d_actions.pack(fill="x", pady=(px(16), px(4)))
        self.open_cv_btn.state(["disabled"] if blind else ["!disabled"])
        self.copy_btn.state(["disabled"] if blind or not row["email"] else ["!disabled"])
        self.d_scroll.scroll_top()

    def _formula(self, row):
        """Two lines that explain the score with the same weights the scorer used."""
        cfg = self.data.job_config
        if cfg is None:
            return ""
        parts = [(cfg.weight_skills, row["skill_score"]), (cfg.weight_experience, row["experience_score"]),
                 (cfg.weight_education, row["education_score"])]
        text = (f"Weights  skills {cfg.weight_skills:.0%} · experience {cfg.weight_experience:.0%} · "
                f"education {cfg.weight_education:.0%}\n"
                + " + ".join(f"{w * float(v):.1f}" for w, v in parts) + f"  =  {float(row['total_score']):.1f} points")
        missing_req = [f for f in _split(row["flags"]) if f.startswith("Missing required")]
        if row["status"] == "Review" and float(row["total_score"]) >= cfg.shortlist_threshold and missing_req:
            text += "\nNot shortlisted: a required skill is missing."
        return text

    # ---------------------------------------------------------------- actions
    def _context_menu(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        self.tree.selection_set(iid)
        blind = self.blind_var.get()
        for label in ("Open original CV", "Copy name", "Copy email", "Copy phone"):
            self.menu.entryconfigure(label, state="disabled" if blind else "normal")
        try:
            self.menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.menu.grab_release()

    def _copy(self, field):
        row = self._selected()
        if row is None or self.blind_var.get():
            return
        value = display_name(row).rstrip("*") if field == "name" else str(row[field] or "")
        if value:
            self.clipboard_clear()
            self.clipboard_append(value)
            self.app.toast_msg(f"Copied {field}: {value}", "info")

    def _open_cv(self):
        row = self._selected()
        if row is not None and self.data.resume_dir and not self.blind_var.get():
            open_path(Path(self.data.resume_dir) / row["file_name"])

    def export(self):
        if not self.data.has_results:
            self.app.toast_msg("Nothing to export yet – run the screening first", "warn")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="candidates.xlsx",
                                            initialdir=self.data.settings["output_dir"],
                                            filetypes=[("Excel", "*.xlsx")], parent=self)
        if not path:
            return
        job = self.data.job_config.job_title if self.data.job_config else ""
        months = self.data.batch_months
        try:
            call_supported(write_excel, self.data.df, path, blind=self.blind_var.get(), job_title=job,
                           batch_month=months[0] if len(months) == 1 else "")
        except PermissionError:
            self.app.log("Could not save – close the file in Excel first.", "error")
            return
        self.data.excel_path = path
        self.app.log(f"Excel saved: {Path(path).name}", "ok")
        self.app.toast_msg("Excel exported", "ok", "Open", lambda: open_path(path))
        self.app.notify("excel_written", path=path)


def _placeholder(entry, var, text):
    """Grey hint text inside an empty entry."""
    def show(_=None):
        if not var.get():
            entry.configure(fg=C["muted"])
            var.set(text)

    def hide(_=None):
        if var.get() == text:
            var.set("")
            entry.configure(fg=C["text"])

    entry.bind("<FocusIn>", hide, add="+")
    entry.bind("<FocusOut>", show, add="+")
    # cleared from code while not focused (e.g. "Clear filters"): put the hint back
    var.trace_add("write", lambda *_: entry.after_idle(
        lambda: show() if not var.get() and entry.focus_get() is not entry else None))
    show()


if __name__ == "__main__":
    preview(ResultsPanel)
