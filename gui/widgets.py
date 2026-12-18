"""Reusable widgets. Use these in your page so every page looks the same.

Owner: C (GUI framework).

Layout:  Card, ScrollFrame
Inputs:  Button, Switch, Segmented, OptionTile, PathPicker
Display: KpiCard, ScoreBar, ScoreRing, Avatar, Chips, Callout, Badge, LogBox, Toast
Helpers: open_path, call_supported, status_dot
"""

import datetime
import inspect
import os
import subprocess
import sys
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, ttk

from .theme import C, F, line_height, make_text_widget, px, text_width


# ===================================================================== helpers
def open_path(path):
    """Open a file or folder with the system default app (Excel, Word, Finder...)."""
    path = str(path)
    if not path or not Path(path).exists():
        return False
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])
    return True


def call_supported(fn, *args, **kwargs):
    """Call fn, passing only the keyword arguments it accepts.
    Lets the GUI pass new options (e.g. batch_month) to modules that may not have them yet."""
    try:
        params = inspect.signature(fn).parameters
        if not any(p.kind == p.VAR_KEYWORD for p in params.values()):
            kwargs = {k: v for k, v in kwargs.items() if k in params}
    except (TypeError, ValueError):
        pass
    return fn(*args, **kwargs)


def bg_of(widget):
    """Background colour of any tk or ttk widget."""
    try:
        return widget.cget("background")
    except tk.TclError:
        try:
            style = widget.cget("style") or widget.winfo_class()
            return ttk.Style().lookup(style, "background") or C["bg"]
        except tk.TclError:
            return C["bg"]


def round_rect(canvas, x1, y1, x2, y2, r, **kw):
    """Rounded rectangle on a canvas (smooth polygon)."""
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
           x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return canvas.create_polygon(pts, smooth=True, splinesteps=20, **kw)


_DOTS = {}


def status_dot(root, color, size=None, box=None):
    """Small round image for tables (tk images keep transparent corners).
    box: width of the image, with the dot centred (so rows with and without a photo line up)."""
    size = size or px(10)
    width = box or size + px(6)
    height = box or size
    ox, oy = ((width - size) // 2, (height - size) // 2) if box else (0, 0)
    key = (color, size, box)
    if key not in _DOTS:
        img = tk.PhotoImage(master=root, width=width, height=height)
        r = size / 2
        for y in range(size):
            for x in range(size):
                if (x + 0.5 - r) ** 2 + (y + 0.5 - r) ** 2 <= r * r:
                    img.put(color, (x + ox, y + oy))
        _DOTS[key] = img
    return _DOTS[key]


# ===================================================================== layout
class Card(tk.Frame):
    """White rounded panel with a soft shadow. Optional title row; content goes in card.body."""

    def __init__(self, parent, title=None, subtitle=None, padding=20, radius=14, fill=None, border=None,
                 shadow=True):
        self.outer_bg = bg_of(parent)
        super().__init__(parent, bg=self.outer_bg, bd=0, highlightthickness=0)
        self.fill = fill or C["surface"]
        self.border = border or C["border"]
        self.radius = px(radius)
        self.shadow = shadow
        self._cv = tk.Canvas(self, bg=self.outer_bg, highlightthickness=0, bd=0)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        self._cv.bind("<Configure>", self._redraw)
        pad = px(padding)
        self.inner = tk.Frame(self, bg=self.fill)
        self.inner.pack(fill="both", expand=True, padx=pad, pady=(pad, pad + px(2)))
        self.header_right = None
        if title:
            head = tk.Frame(self.inner, bg=self.fill)
            head.pack(fill="x", pady=(0, px(4) if subtitle else px(12)))
            self.title_label = tk.Label(head, text=title, font=F["h3"], fg=C["text"], bg=self.fill)
            self.title_label.pack(side="left")
            self.header_right = tk.Frame(head, bg=self.fill)
            self.header_right.pack(side="right")
            if subtitle:
                self.subtitle_label = WrapLabel(self.inner, text=subtitle, font=F["small"], fg=C["muted"],
                                                bg=self.fill)
                self.subtitle_label.pack(fill="x", pady=(0, px(12)))
        self.body = tk.Frame(self.inner, bg=self.fill)
        self.body.pack(fill="both", expand=True)

    def _redraw(self, event=None):
        w, h = self._cv.winfo_width(), self._cv.winfo_height()
        self._cv.delete("all")
        if w < 4 or h < 4:
            return
        r = self.radius
        if self.shadow:
            round_rect(self._cv, 1, 3, w - 1, h - 1, r, fill=C["shadow"], outline="")
        round_rect(self._cv, 0, 0, w - 2, h - 4, r, fill=self.fill, outline=self.border)


class WrapLabel(tk.Label):
    """Label that re-wraps its text to its current width."""

    def __init__(self, parent, **kw):
        kw.setdefault("justify", "left")
        kw.setdefault("anchor", "w")
        super().__init__(parent, **kw)
        self.bind("<Configure>", lambda e: self.configure(wraplength=max(50, e.width - 4)))


class ScrollFrame(tk.Frame):
    """Vertically scrollable area. Put content in .body."""

    def __init__(self, parent, bg=None, fill=False):
        """fill=True: the body is at least as tall as the visible area, so expand=True layouts
        still fill the page; a scrollbar only appears when the content does not fit."""
        bg = bg or bg_of(parent)
        super().__init__(parent, bg=bg)
        self.fill = fill
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.bar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.body = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window(0, 0, window=self.body, anchor="nw")
        self.canvas.configure(yscrollcommand=self.bar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.body.bind("<Configure>", self._update)
        self.canvas.bind("<Configure>", self._update)
        for w in (self.canvas, self.body):
            w.bind("<Enter>", lambda e: self._wheel(True))
            w.bind("<Leave>", lambda e: self._wheel(False))

    def _update(self, event=None):
        self.canvas.itemconfigure(self._win, width=self.canvas.winfo_width())
        if self.fill:
            self.canvas.itemconfigure(self._win, height=max(self.canvas.winfo_height(),
                                                            self.body.winfo_reqheight()))
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        need = self.body.winfo_reqheight() > self.canvas.winfo_height() + 2
        if need and not self.bar.winfo_ismapped():
            self.bar.pack(side="right", fill="y")
        elif not need and self.bar.winfo_ismapped():
            self.bar.pack_forget()
            self.canvas.yview_moveto(0)

    def _wheel(self, on):
        if on:
            self.canvas.bind_all("<MouseWheel>", self._on_wheel)
            self.canvas.bind_all("<Button-4>", lambda e: self._lin(-2))
            self.canvas.bind_all("<Button-5>", lambda e: self._lin(2))
        else:
            for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                self.canvas.unbind_all(seq)

    def _on_wheel(self, e):
        if not self.bar.winfo_ismapped():
            return
        step = -e.delta if sys.platform == "darwin" else -e.delta // 120 * 3
        self.canvas.yview_scroll(step, "units")

    def _lin(self, n):
        if self.bar.winfo_ismapped():
            self.canvas.yview_scroll(n, "units")

    def scroll_top(self):
        self.canvas.yview_moveto(0)


# ===================================================================== inputs
class Button(tk.Canvas):
    """Rounded button. kind: primary | secondary | ghost | link | soft. Same .state() API as ttk."""

    STYLES = {
        # fill, hover fill, text, border
        "primary": (C["accent"], C["accent_hover"], "#FFFFFF", None),
        "secondary": (C["surface"], C["surface_alt"], C["text"], C["border_strong"]),
        "ghost": (None, "#EFE8DD", C["text2"], None),
        "soft": (C["accent_soft"], "#F1D5C8", C["accent_hover"], None),
        "link": (None, None, C["accent"], None),
    }

    def __init__(self, parent, text="", command=None, kind="secondary", small=False, width=None):
        self.parent_bg = bg_of(parent)
        super().__init__(parent, bg=self.parent_bg, highlightthickness=0, bd=0, cursor="hand2")
        self._text, self.command, self.kind = text, command, kind
        self._font = F["small_bold"] if small else F["body_bold"]
        self._padx = px(12 if small else 18)
        self._pady = px(6 if small else 9)
        self._fixed_w = width
        self._hover = self._pressed = False
        self._disabled = False
        self._resize()
        self.bind("<Enter>", lambda e: self._set(hover=True))
        self.bind("<Leave>", lambda e: self._set(hover=False, pressed=False))
        self.bind("<ButtonPress-1>", lambda e: self._set(pressed=True))
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Configure>", lambda e: self._draw())

    # -- ttk-like API
    def state(self, spec=None):
        if spec is None:
            return ("disabled",) if self._disabled else ()
        for s in spec:
            if s == "disabled":
                self._disabled = True
            elif s == "!disabled":
                self._disabled = False
        self.configure(cursor="arrow" if self._disabled else "hand2")
        self._draw()
        return ()

    def instate(self, spec):
        return all((s == "disabled") == self._disabled for s in spec)

    def configure(self, cnf=None, **kw):
        if "text" in kw:
            self._text = kw.pop("text")
            self._resize()
        if "command" in kw:
            self.command = kw.pop("command")
        if cnf or kw:
            return super().configure(cnf, **kw)

    config = configure

    def invoke(self):
        if not self._disabled and self.command:
            self.command()

    # -- drawing
    def _resize(self):
        f = tkfont.Font(font=self._font)
        w = self._fixed_w or f.measure(self._text) + 2 * self._padx
        h = f.metrics("linespace") + 2 * self._pady
        super().configure(width=w, height=h)
        self._draw()

    def _set(self, hover=None, pressed=None):
        if hover is not None:
            self._hover = hover
        if pressed is not None:
            self._pressed = pressed
        self._draw()

    def _release(self, e):
        inside = 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height()
        self._set(pressed=False)
        if inside:
            self.invoke()

    def _draw(self):
        self.delete("all")
        w, h = int(self.cget("width")), int(self.cget("height"))
        w, h = max(w, self.winfo_width() if self.winfo_width() > 1 else w), h
        fill, hover_fill, fg, border = self.STYLES[self.kind]
        if self._disabled:
            if self.kind == "primary":
                fill, fg = C["disabled"], "#FFFFFF"
            elif self.kind == "soft":
                # neutral, so a disabled "View results" never looks like an enabled "Next" button
                fill, fg = C["surface_alt"], C["disabled_text"]
                border = C["border"]
            else:
                fg = C["disabled_text"]
                if border:
                    border = C["border"]
            hover_fill = fill
        bg = hover_fill if (self._hover and hover_fill) else fill
        if self._pressed and self.kind == "primary" and not self._disabled:
            bg = C["accent_hover"]
        if bg or border:
            round_rect(self, 1, 1, w - 1, h - 1, px(9), fill=bg or self.parent_bg,
                       outline=(C["accent"] if self._hover and border and not self._disabled else border) or "")
        color = C["accent_hover"] if (self.kind == "link" and self._hover) else fg
        self.create_text(w / 2, h / 2, text=self._text, font=self._font, fill=color)


class Switch(tk.Frame):
    """iOS-style toggle bound to a BooleanVar, with a label."""

    def __init__(self, parent, text, variable, command=None):
        bg = bg_of(parent)
        super().__init__(parent, bg=bg, cursor="hand2")
        self.var, self.command = variable, command
        self.w, self.h = px(34), px(20)
        self.cv = tk.Canvas(self, width=self.w, height=self.h, bg=bg, highlightthickness=0)
        self.cv.pack(side="left")
        self.label = tk.Label(self, text=text, font=F["small"], fg=C["text2"], bg=bg)
        self.label.pack(side="left", padx=(px(8), 0))
        for wdg in (self, self.cv, self.label):
            wdg.bind("<Button-1>", self._toggle)
        variable.trace_add("write", lambda *_: self._draw())
        self._draw()

    def _toggle(self, _=None):
        self.var.set(not self.var.get())
        if self.command:
            self.command()

    def _draw(self):
        on = bool(self.var.get())
        c, w, h = self.cv, self.w, self.h
        c.delete("all")
        round_rect(c, 0, 0, w, h, h / 2, fill=C["accent"] if on else C["border_strong"], outline="")
        d = h - px(4)
        x = w - d - px(2) if on else px(2)
        c.create_oval(x, px(2), x + d, px(2) + d, fill="#FFFFFF", outline="")


class Segmented(tk.Frame):
    """Segmented control (one of several options), bound to a StringVar."""

    def __init__(self, parent, variable, options, command=None):
        bg = bg_of(parent)
        super().__init__(parent, bg=bg)
        self.var, self.command = variable, command
        self.cv = tk.Canvas(self, bg=bg, highlightthickness=0, cursor="hand2")
        self.cv.pack()
        self.options = options
        f = tkfont.Font(font=F["small_bold"])
        self.pad, self.h = px(14), f.metrics("linespace") + px(14)
        self.widths = [f.measure(o) + 2 * self.pad for o in options]
        self.cv.configure(width=sum(self.widths) + px(8), height=self.h + px(8))
        self.cv.bind("<Button-1>", self._click)
        variable.trace_add("write", lambda *_: self._draw())
        self._draw()

    def _click(self, e):
        x = px(4)
        for opt, w in zip(self.options, self.widths):
            if x <= e.x <= x + w:
                self.var.set(opt)
                if self.command:
                    self.command()
                return
            x += w

    def _draw(self):
        c = self.cv
        c.delete("all")
        total = sum(self.widths) + px(8)
        round_rect(c, 0, 0, total, self.h + px(8), px(10), fill="#EEE8DE", outline="")
        x = px(4)
        for opt, w in zip(self.options, self.widths):
            on = self.var.get() == opt
            if on:
                round_rect(c, x, px(4), x + w, px(4) + self.h, px(8), fill=C["surface"], outline=C["border"])
            c.create_text(x + w / 2, px(4) + self.h / 2, text=opt, font=F["small_bold"],
                          fill=C["text"] if on else C["muted"])
            x += w


class OptionTile(tk.Frame):
    """A selectable card (nicer than a radio button). Tiles sharing a variable form a group."""

    def __init__(self, parent, variable, value, title, description, command=None):
        self.outer_bg = bg_of(parent)
        super().__init__(parent, bg=self.outer_bg, cursor="hand2")
        self.var, self.value, self.command = variable, value, command
        self._cv = tk.Canvas(self, bg=self.outer_bg, highlightthickness=0)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        self._cv.bind("<Configure>", lambda e: self._paint())
        self.inner = tk.Frame(self, bg=C["surface"])
        self.inner.pack(fill="both", expand=True, padx=px(14), pady=px(12))
        top = tk.Frame(self.inner, bg=C["surface"])
        top.pack(fill="x")
        self.dot = tk.Canvas(top, width=px(18), height=px(18), bg=C["surface"], highlightthickness=0)
        self.dot.pack(side="left")
        self.title = tk.Label(top, text=title, font=F["body_bold"], fg=C["text"], bg=C["surface"])
        self.title.pack(side="left", padx=(px(8), 0))
        self.desc = WrapLabel(self.inner, text=description, font=F["small"], fg=C["muted"], bg=C["surface"])
        self.desc.pack(fill="x", pady=(px(4), 0))
        self._parts = [self.inner, top, self.dot, self.title, self.desc]
        for w in [self, self._cv] + self._parts:
            w.bind("<Button-1>", self._select)
        variable.trace_add("write", lambda *_: self._paint())
        self._paint()

    def _select(self, _=None):
        self.var.set(self.value)
        if self.command:
            self.command()

    def _paint(self):
        on = self.var.get() == self.value
        fill = C["accent_tint"] if on else C["surface"]
        for w in self._parts:
            w.configure(bg=fill)
        c = self._cv
        c.delete("all")
        w, h = c.winfo_width(), c.winfo_height()
        if w > 4:
            round_rect(c, 1, 1, w - 1, h - 1, px(12), fill=fill, outline=C["accent"] if on else C["border_strong"],
                       width=2 if on else 1)
        d = self.dot
        d.delete("all")
        s = px(18)
        d.create_oval(2, 2, s - 2, s - 2, outline=C["accent"] if on else C["border_strong"], width=2)
        if on:
            d.create_oval(px(6), px(6), s - px(6), s - px(6), fill=C["accent"], width=0)


class PathPicker(tk.Frame):
    """Label + entry + Browse button bound to a StringVar."""

    def __init__(self, parent, label, variable, kind="dir", filetypes=None, on_change=None, width=20, **_):
        bg = bg_of(parent)
        super().__init__(parent, bg=bg)
        self.var, self.kind, self.filetypes, self.on_change = variable, kind, filetypes, on_change
        if label:
            tk.Label(self, text=label, font=F["small_bold"], fg=C["text2"], bg=bg).pack(anchor="w", pady=(0, px(6)))
        row = tk.Frame(self, bg=bg)
        row.pack(fill="x")
        Button(row, "Browse…", self.browse, kind="secondary", small=True).pack(side="right", padx=(px(8), 0))
        self.entry = ttk.Entry(row, textvariable=variable, width=width)
        self.entry.pack(side="left", fill="x", expand=True, ipady=px(1))
        self.entry.bind("<Return>", lambda e: self._changed())
        self.entry.bind("<FocusOut>", lambda e: (self._changed(), self._show_end()))
        self.entry.bind("<Configure>", lambda e: self._show_end())
        variable.trace_add("write", lambda *_: self.after_idle(self._show_end))
        self._last = variable.get()

    def _show_end(self):
        """Long paths: show the end (the folder or file name), not the start."""
        try:
            if self.focus_get() is not self.entry:
                self.entry.icursor("end")
                self.entry.xview_moveto(1.0)
        except (KeyError, tk.TclError):  # focus inside a menu or a closed dialog
            pass

    def browse(self):
        initial = self.var.get() or str(Path.home())
        initial_dir = initial if Path(initial).is_dir() else str(Path(initial).parent)
        if self.kind == "dir":
            path = filedialog.askdirectory(initialdir=initial_dir)
        elif self.kind == "save":
            path = filedialog.asksaveasfilename(initialdir=initial_dir, filetypes=self.filetypes or [],
                                                defaultextension=".xlsx")
        else:
            path = filedialog.askopenfilename(initialdir=initial_dir, filetypes=self.filetypes or [])
        if path:
            self.var.set(path)
            self._changed()

    def _changed(self):
        value = self.var.get()
        if value != self._last:
            self._last = value
            if self.on_change:
                self.on_change(value)


# ===================================================================== display
class KpiCard(Card):
    """Metric tile: small label with a coloured dot, big number, optional caption."""

    def __init__(self, parent, label, color=None, value="–"):
        super().__init__(parent, padding=12, radius=12)
        self.color = color or C["text"]
        top = tk.Frame(self.body, bg=C["surface"])
        top.pack(fill="x")
        dot = tk.Canvas(top, width=px(8), height=px(8), bg=C["surface"], highlightthickness=0)
        dot.create_oval(0, 0, px(8), px(8), fill=self.color, width=0)
        dot.pack(side="left", pady=(px(2), 0))
        tk.Label(top, text=label.upper(), font=F["tiny_bold"], fg=C["muted"], bg=C["surface"]).pack(
            side="left", padx=(px(6), 0))
        row = tk.Frame(self.body, bg=C["surface"])
        row.pack(fill="x", pady=(px(2), 0))
        self.value = tk.Label(row, text=value, font=F["kpi"], fg=C["text"], bg=C["surface"], anchor="w")
        self.value.pack(side="left")
        self.share = tk.Label(row, text="", font=F["small_bold"], fg=C["muted"], bg=C["surface"])
        self.share.pack(side="left", anchor="s", pady=(0, px(8)), padx=(px(6), 0))
        self.bar = tk.Canvas(self.body, height=px(5), bg=C["surface"], highlightthickness=0)
        self.bar.bind("<Configure>", lambda e: self._draw_bar())
        self._ratio = None

    def set(self, value, ratio=None):
        """ratio (0-1) adds a thin proportion bar and a % next to the number."""
        self.value.configure(text=str(value))
        self._ratio = ratio
        if ratio is None:
            self.share.configure(text="")
            self.bar.pack_forget()
        else:
            self.share.configure(text=f"{ratio:.0%}")
            self.bar.pack(fill="x", pady=(px(2), 0))
        self._draw_bar()

    def _draw_bar(self):
        c = self.bar
        c.delete("all")
        if self._ratio is None:
            return
        w, h = max(c.winfo_width(), 20), px(5)
        round_rect(c, 0, 0, w, h, h / 2, fill=C["border"], outline="")
        if self._ratio > 0:
            round_rect(c, 0, 0, max(h, w * self._ratio), h, h / 2, fill=self.color, outline="")


def score_color(value):
    """Green / amber / red by score, matching the status colours."""
    if value is None or value != value:
        return C["border"]
    v = float(value)
    return C["shortlist"] if v >= 70 else C["review"] if v >= 50 else C["reject"]


class ScoreBar(tk.Canvas):
    """Horizontal 0-100 bar with label and value; coloured by value unless a colour is given."""

    def __init__(self, parent, label, color=None, width=260, bg=None):
        super().__init__(parent, width=px(width), height=px(34), bg=bg or bg_of(parent), highlightthickness=0)
        self.label, self.color, self.w = label, color, px(width)
        self._value = None
        self.bind("<Configure>", lambda e: self._redraw(e.width))
        self.set(None)

    def set(self, value):
        self._value = value
        self._redraw(self.w)

    def _redraw(self, width):
        self.w = max(width, 60)
        value = self._value
        self.delete("all")
        self.create_text(0, px(9), text=self.label, anchor="w", font=F["small"], fill=C["text2"])
        txt = "–" if value is None or value != value else f"{float(value):.0f}"
        self.create_text(self.w, px(9), text=txt, anchor="e", font=F["small_bold"], fill=C["text"])
        round_rect(self, 0, px(22), self.w, px(29), px(4), fill=C["border"], outline="")
        if value is not None and value == value and float(value) > 0:
            filled = max(px(8), self.w * max(0, min(float(value), 100)) / 100)
            round_rect(self, 0, px(22), filled, px(29), px(4), fill=self.color or score_color(value), outline="")


class ScoreRing(tk.Canvas):
    """Donut chart for a 0-100 score."""

    def __init__(self, parent, size=86):
        self.size = px(size)
        super().__init__(parent, width=self.size, height=self.size, bg=bg_of(parent), highlightthickness=0)
        self.set(None)

    def set(self, value, color=None):
        self.delete("all")
        s, t = self.size, px(8)
        self.create_oval(t / 2, t / 2, s - t / 2, s - t / 2, outline=C["border"], width=t)
        if value is not None and value == value:
            extent = -359.9 * max(0, min(float(value), 100)) / 100
            self.create_arc(t / 2, t / 2, s - t / 2, s - t / 2, start=90, extent=extent, style="arc",
                            outline=color or score_color(value), width=t)
            self.create_text(s / 2, s / 2 - px(5), text=f"{float(value):.0f}", font=F["h2"], fill=C["text"])
            self.create_text(s / 2, s / 2 + px(14), text="of 100", font=F["tiny"], fill=C["muted"])


_PHOTOS = {}


def photo_image(root, png_path, size, ring=None, ring_width=0, bg=None):
    """Round tk image of a CV photo (cached). ring = status colour drawn around it."""
    key = (str(png_path), size, ring, ring_width, bg)
    if key not in _PHOTOS:
        import base64
        import io

        from core.photos import round_photo

        img = round_photo(png_path, size, ring=ring, ring_width=ring_width, bg=bg)
        buf = io.BytesIO()
        img.save(buf, "PNG")
        _PHOTOS[key] = tk.PhotoImage(master=root, data=base64.b64encode(buf.getvalue()))
    return _PHOTOS[key]


def initials_of(name):
    """'Chloe Tan' -> 'CT'; Chinese names -> the family name character."""
    parts = [p for p in str(name or "").split() if p]
    if parts and all("一" <= ch <= "鿿" for ch in parts[0]):
        return parts[0][:1]
    return "".join(p[0] for p in parts[:2]).upper() or "?"


_INITIALS = {}


def initials_image(root, initials, size, ring, fill, fg):
    """Round initials badge with a coloured ring, same footprint as a table photo (cached).
    Drawn with Pillow at 3x and scaled down, so the circle edge is smooth."""
    key = (initials, size, ring, fill, fg)
    if key not in _INITIALS:
        import base64
        import io

        from PIL import Image, ImageDraw, ImageFont

        k = 3
        big = size * k
        img = Image.new("RGBA", (big, big), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        rw = max(2, px(2)) * k
        d.ellipse((0, 0, big - 1, big - 1), fill=ring)
        d.ellipse((rw, rw, big - 1 - rw, big - 1 - rw), fill=fill)
        font_path = Path(__file__).resolve().parent.parent / "fonts" / "Nunito-Bold.ttf"
        try:
            font = ImageFont.truetype(str(font_path), int(big * 0.36))
        except OSError:
            font = ImageFont.load_default()
        d.text((big / 2, big / 2 + k), initials, font=font, fill=fg, anchor="mm")
        img = img.resize((size, size), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, "PNG")
        _INITIALS[key] = tk.PhotoImage(master=root, data=base64.b64encode(buf.getvalue()))
    return _INITIALS[key]


class Avatar(tk.Canvas):
    """Round avatar: the CV photo when there is one, else initials."""

    def __init__(self, parent, size=48):
        self.size = px(size)
        super().__init__(parent, width=self.size, height=self.size, bg=bg_of(parent), highlightthickness=0)
        self._img = None

    def set(self, name, color=None, photo=None, fg=None):
        self.delete("all")
        if photo:
            try:
                self._img = photo_image(self, photo, self.size, bg=self.cget("bg"))
                self.create_image(self.size / 2, self.size / 2, image=self._img)
                return
            except Exception:
                pass  # unreadable image: fall back to initials
        initials = initials_of(name) if name != "?" else "?"
        self.create_oval(1, 1, self.size - 1, self.size - 1, fill=color or C["accent_soft"], outline="")
        self.create_text(self.size / 2, self.size / 2, text=initials, font=F["body_bold"], fill=fg or C["accent_hover"])


class Chips(tk.Frame):
    """Wrapping row of small tags."""

    KINDS = {"ok": (C["shortlist_bg"], C["shortlist"]), "miss": (C["surface_alt"], C["muted"]),
             "warn": (C["flag_bg"], C["flag_text"]), "info": (C["info_bg"], C["info"])}

    def __init__(self, parent):
        self.bg = bg_of(parent)
        super().__init__(parent, bg=self.bg)
        self.items = []
        self.bind("<Configure>", lambda e: self._layout())

    def set(self, items, kind="ok", empty="—"):
        for w in self.winfo_children():
            w.destroy()
        fill, fg = self.KINDS[kind]
        self.items = [tk.Label(self, text=t, font=F["tiny_bold"], fg=fg, bg=fill, padx=px(8), pady=px(3))
                      for t in items] or [tk.Label(self, text=empty, font=F["small"], fg=C["muted"], bg=self.bg)]
        self._layout()

    def _layout(self):
        width = max(self.winfo_width(), px(200))
        x = y = 0
        row_h = 0
        for lab in self.items:
            w, h = lab.winfo_reqwidth(), lab.winfo_reqheight()
            if x and x + w > width:
                x, y = 0, y + row_h + px(6)
                row_h = 0
            lab.place(x=x, y=y)
            x += w + px(6)
            row_h = max(row_h, h)
        self.configure(height=y + row_h + 2)


class Callout(tk.Frame):
    """Tinted box with a heading and text (flags, AI comments)."""

    def __init__(self, parent, title, kind="warn"):
        fills = {"warn": (C["flag_bg"], C["flag_text"]), "ai": (C["accent_tint"], C["accent_hover"]),
                 "info": (C["info_bg"], C["info"])}
        self.fill, self.fg = fills[kind]
        super().__init__(parent, bg=self.fill, padx=px(12), pady=px(10))
        self.title = tk.Label(self, text=title, font=F["tiny_bold"], fg=self.fg, bg=self.fill, anchor="w")
        self.title.pack(fill="x")
        self.text = WrapLabel(self, text="", font=F["small"], fg=C["text"], bg=self.fill)
        self.text.pack(fill="x", pady=(px(3), 0))

    def set(self, text):
        self.text.configure(text=text)


class Badge(tk.Label):
    """Small coloured pill, e.g. for status."""

    def __init__(self, parent, text="", fg=None, bg=None):
        super().__init__(parent, text=text, font=F["tiny_bold"], fg=fg or C["text"], bg=bg or C["border"],
                         padx=px(10), pady=px(3))

    def set(self, text, fg, bg):
        self.configure(text=text, fg=fg, bg=bg)


class LogBox(tk.Frame):
    """Read-only, timestamped activity log with coloured levels."""

    PLACEHOLDER = "Nothing yet – activity from every page shows up here."

    def __init__(self, parent, height=8):
        bg = bg_of(parent)
        super().__init__(parent, bg=bg)
        self.text = make_text_widget(self, height=height, state="disabled", bg=bg, font=F["small"],
                                     spacing1=px(2), spacing3=px(4))
        sb = ttk.Scrollbar(self, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        self.text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        indent = tkfont.Font(font=F["mono"]).measure("00:00:00   ")
        self.text.tag_configure("time", foreground=C["muted"], font=F["mono"])
        for level, color in (("info", C["text2"]), ("ok", C["shortlist"]), ("warn", C["review"]),
                             ("error", C["reject"])):
            self.text.tag_configure(level, foreground=color, lmargin2=indent)
        self.text.tag_configure("placeholder", foreground=C["muted"])
        self._empty = True
        self._write(self.PLACEHOLDER, "placeholder")

    def _write(self, msg, tag, stamp=False):
        self.text.configure(state="normal")
        if stamp:
            self.text.insert("end", datetime.datetime.now().strftime("%H:%M:%S   "), "time")
        self.text.insert("end", msg + "\n", tag)
        self.text.see("end")
        self.text.configure(state="disabled")

    def append(self, msg, level="info"):
        if self._empty:
            self.clear(placeholder=False)
        self._write(msg, level, stamp=True)

    def clear(self, placeholder=True):
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")
        self._empty = placeholder
        if placeholder:
            self._write(self.PLACEHOLDER, "placeholder")


class Toast(tk.Canvas):
    """Small dark rounded message in the bottom-right corner that disappears by itself."""

    ICONS = {"ok": ("✓", "#9DBF6A"), "warn": ("!", "#E7B860"), "error": ("✕", "#E98A72"), "info": ("i", "#E9A486")}

    def __init__(self, parent):
        self.bg = bg_of(parent)
        super().__init__(parent, bg=self.bg, highlightthickness=0, bd=0)
        self._job = None
        self._action = None
        self.bind("<Button-1>", self._click)

    def show(self, msg, kind="ok", action_text=None, action=None, ms=4500):
        sym, color = self.ICONS.get(kind, self.ICONS["info"])
        body, bold = tkfont.Font(font=F["body"]), tkfont.Font(font=F["body_bold"])
        msg = msg if body.measure(msg) < px(460) else msg[:70] + "…"
        pad, gap = px(18), px(12)
        x_icon = pad + px(8)
        x_text = x_icon + px(16) + gap
        width = x_text + body.measure(msg) + pad
        self._action_x = None
        if action_text and action:
            label = action_text + "  →"
            self._action_x = width + px(4)
            width = self._action_x + bold.measure(label) + pad
        height = body.metrics("linespace") + 2 * px(14)
        self.delete("all")
        self.configure(width=width, height=height, cursor="hand2" if action else "arrow")
        round_rect(self, 1, 1, width - 1, height - 1, px(8), fill=C["sidebar"], outline="")
        self.create_text(x_icon + px(6), height / 2, text=sym, font=F["body_bold"], fill=color)
        self.create_text(x_text, height / 2, text=msg, font=F["body"], fill="#FFFFFF", anchor="w")
        if self._action_x:
            self.create_text(self._action_x, height / 2, text=label, font=F["body_bold"], fill="#F0A585",
                             anchor="w")
        self._action = action
        self.place(relx=1.0, rely=1.0, x=-px(28), y=-px(56), anchor="se")
        self.tk.call("raise", self._w)  # Canvas.lift() would raise a canvas item, not the widget
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(ms, self.hide)

    def _click(self, _=None):
        action = self._action
        self.hide()
        if action:
            action()

    def hide(self):
        self.place_forget()


def file_badge(card, letter, color):
    """Small coloured file-type tile (W, P, X) in front of a Card's title."""
    head = card.title_label.master
    size = px(26)
    cv = tk.Canvas(head, width=size, height=size, bg=bg_of(head), highlightthickness=0)
    round_rect(cv, 0, 0, size, size, px(6), fill=color, outline="")
    cv.create_text(size / 2, size / 2, text=letter, font=F["small_bold"], fill="#FFFFFF")
    cv.pack(side="left", padx=(0, px(10)), before=card.title_label)
    return cv


def field_label(parent, text):
    """Small uppercase label used above values in forms and detail views."""
    return tk.Label(parent, text=text.upper(), font=F["tiny_bold"], fg=C["muted"], bg=bg_of(parent), anchor="w")


__all__ = ["Avatar", "Badge", "Button", "Callout", "Card", "Chips", "KpiCard", "LogBox", "OptionTile",
           "PathPicker", "ScoreBar", "ScoreRing", "ScrollFrame", "Segmented", "Switch", "Toast", "WrapLabel",
           "bg_of", "call_supported", "field_label", "line_height", "open_path", "round_rect", "score_color",
           "status_dot", "photo_image", "text_width"]
