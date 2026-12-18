"""Design system: colours, fonts, sizes and ttk styles. Change the look of the whole app here.

Owner: C (GUI framework).

Sizes: always wrap pixel numbers in px(...). It scales them with the screen's DPI
setting (Windows 125% / 150% / 200%), so tables and cards never clip text.
"""

import sys
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk

C = {
    # surfaces
    "bg": "#F5F1EA",           # page background (warm sand, same family as the slides)
    "surface": "#FFFFFF",      # cards
    "surface_alt": "#FAF7F2",  # quiet fills, table headers, zebra rows
    "shadow": "#E9E2D6",       # soft card shadow
    "border": "#ECE5DA",
    "border_strong": "#DCD3C4",
    # text
    "text": "#1C1B18",
    "text2": "#4A4640",
    "muted": "#8A8378",
    # sidebar
    "sidebar": "#1E1C19",
    "sidebar_raise": "#2B2925",
    "sidebar_text": "#B9B2A6",
    "sidebar_muted": "#77716A",
    # brand
    "accent": "#C2603D",       # terracotta
    "accent_hover": "#A8502F",
    "accent_soft": "#F6E4DB",
    "accent_tint": "#FCF4F0",
    "disabled": "#E2D9CC",
    "disabled_text": "#B3AB9F",
    # status
    "shortlist": "#5B7A2E", "shortlist_bg": "#EAF0DC",
    "review": "#B57A1E", "review_bg": "#FBF0D9",
    "reject": "#B4472F", "reject_bg": "#F8E2DA",
    "info": "#3D6A86", "info_bg": "#E3EDF4",
    "flag_bg": "#FFF5CC", "flag_text": "#7A5A00",
}
STATUS_COLORS = {"Shortlist": C["shortlist"], "Review": C["review"], "Reject": C["reject"]}
STATUS_BG = {"Shortlist": C["shortlist_bg"], "Review": C["review_bg"], "Reject": C["reject_bg"]}

F = {}            # fonts, filled by init_fonts()
_SCALE = [1.0]    # UI scale factor, set by init_fonts()


def px(n):
    """Scale a pixel size with the screen DPI (1.0 on a Mac or at 100%)."""
    return int(round(n * _SCALE[0]))


def scale():
    return _SCALE[0]


def _families(root):
    return set(tkfont.families(root))


def init_fonts(root):
    available = _families(root)
    if sys.platform == "darwin":
        _SCALE[0] = 1.0  # macOS already handles Retina scaling
    else:
        # tk scaling = pixels per point; 96 dpi (100%) = 1.333
        _SCALE[0] = max(1.0, float(root.tk.call("tk", "scaling")) / 1.3333)

    body_pref = ["Nunito", ".AppleSystemUIFont", "SF Pro Text", "Segoe UI", "Helvetica Neue", "Inter",
                 "Helvetica", "Arial"]
    fam = next((f for f in body_pref if f in available), "TkDefaultFont")
    heavy = "Nunito ExtraBold" if fam == "Nunito" and "Nunito ExtraBold" in available else fam
    heavy_weight = "normal" if heavy != fam else "bold"
    mono = next((m for m in ("SF Mono", "Menlo", "Cascadia Mono", "Consolas", "DejaVu Sans Mono", "Courier New")
                 if m in available), "TkFixedFont")
    k = 1.0 if sys.platform == "darwin" else 0.82  # tk points render larger off macOS
    s = lambda n: max(8, int(round(n * k)))  # noqa: E731

    F.update({
        "display": (heavy, s(30), heavy_weight),
        "h1": (heavy, s(26), heavy_weight),
        "h2": (heavy, s(17), heavy_weight),
        "h3": (fam, s(14), "bold"),
        "body": (fam, s(13)),
        "body_bold": (fam, s(13), "bold"),
        "small": (fam, s(12)),
        "small_bold": (fam, s(12), "bold"),
        "tiny": (fam, s(11)),
        "tiny_bold": (fam, s(11), "bold"),
        "kpi": (heavy, s(28), heavy_weight),
        "logo": (heavy, s(20), heavy_weight),
        "nav": (fam, s(13)),
        "nav_active": (fam, s(13), "bold"),
        "badge": (fam, s(10), "bold"),
        "mono": (mono, s(11)),
        "family": fam,
    })


def line_height(font_key="body"):
    """Pixel height of one line in the given font (already DPI-scaled by Tk)."""
    return tkfont.Font(font=F[font_key]).metrics("linespace")


def text_width(text, font_key="body"):
    return tkfont.Font(font=F[font_key]).measure(text)


def ellipsize(text, width, font_key="body"):
    """Shorten text with '…' so it fits in width pixels (table cells never cut words in half)."""
    font = tkfont.Font(font=F[font_key])
    if width <= 0 or font.measure(text) <= width:
        return text
    while text and font.measure(text + "…") > width:
        text = text[:-1]
    return text.rstrip(" ,;") + "…"


def apply_theme(root):
    init_fonts(root)
    root.configure(bg=C["bg"])
    st = ttk.Style(root)
    st.theme_use("clam")

    st.configure(".", background=C["bg"], foreground=C["text"], font=F["body"],
                 bordercolor=C["border"], focuscolor=C["accent"])
    st.configure("TFrame", background=C["bg"])
    st.configure("Card.TFrame", background=C["surface"])

    for name, bg in (("", C["bg"]), ("Card.", C["surface"])):
        st.configure(f"{name}TLabel", background=bg, foreground=C["text"], font=F["body"])
        st.configure(f"{name}Muted.TLabel", background=bg, foreground=C["muted"], font=F["small"])
        st.configure(f"{name}H1.TLabel", background=bg, font=F["h1"])
        st.configure(f"{name}H2.TLabel", background=bg, font=F["h2"])
        st.configure(f"{name}H3.TLabel", background=bg, font=F["h3"])
        st.configure(f"{name}Bold.TLabel", background=bg, font=F["body_bold"])
        for w in ("TCheckbutton", "TRadiobutton"):
            st.configure(f"{name}{w}", background=bg, font=F["body"], indicatorbackground=C["surface"],
                         indicatorforeground="#FFFFFF", upperbordercolor=C["border_strong"],
                         lowerbordercolor=C["border_strong"], indicatormargin=(0, 0, px(8), 0))
            st.map(f"{name}{w}", background=[("active", bg)],
                   indicatorbackground=[("selected", C["accent"]), ("active", C["surface_alt"])],
                   upperbordercolor=[("selected", C["accent"])], lowerbordercolor=[("selected", C["accent"])])

    # classic ttk buttons stay available for teammates' pages
    st.configure("TButton", background=C["surface"], foreground=C["text"], bordercolor=C["border_strong"],
                 lightcolor=C["surface"], darkcolor=C["surface"], relief="solid", borderwidth=1,
                 padding=(px(14), px(7)), font=F["body"], focusthickness=0)
    st.map("TButton", background=[("disabled", C["surface_alt"]), ("active", C["surface_alt"])],
           foreground=[("disabled", C["muted"])], bordercolor=[("active", C["accent"])])
    st.configure("Accent.TButton", background=C["accent"], foreground="#FFFFFF", bordercolor=C["accent"],
                 lightcolor=C["accent"], darkcolor=C["accent"], padding=(px(18), px(9)), font=F["body_bold"])
    st.map("Accent.TButton", background=[("disabled", C["disabled"]), ("active", C["accent_hover"])],
           bordercolor=[("active", C["accent_hover"])], foreground=[("disabled", "#FFFFFF")])

    # inputs
    pad = px(8)
    for w in ("TEntry", "TCombobox", "TSpinbox"):
        st.configure(w, fieldbackground=C["surface"], background=C["surface"], bordercolor=C["border_strong"],
                     lightcolor=C["surface"], darkcolor=C["surface"], padding=(pad, px(6)), arrowcolor=C["muted"],
                     foreground=C["text"], insertcolor=C["text"], selectbackground=C["accent_soft"],
                     selectforeground=C["text"], arrowsize=px(12))
        st.map(w, bordercolor=[("focus", C["accent"])],
               lightcolor=[("focus", C["accent_tint"])], darkcolor=[("focus", C["accent_tint"])],
               fieldbackground=[("readonly", C["surface"]), ("disabled", C["surface_alt"])],
               background=[("readonly", C["surface"]), ("active", C["surface"])],
               selectbackground=[("readonly", C["surface"])], selectforeground=[("readonly", C["text"])],
               arrowcolor=[("active", C["accent"])])

    st.configure("Accent.Horizontal.TProgressbar", troughcolor=C["border"], background=C["accent"],
                 bordercolor=C["border"], lightcolor=C["accent"], darkcolor=C["accent"], thickness=px(6))

    # tables: row height from the real font size, so DPI scaling never clips text
    row_h = max(px(34), int(line_height("body") * 2.0))
    st.configure("Treeview", background=C["surface"], fieldbackground=C["surface"], foreground=C["text"],
                 rowheight=row_h, borderwidth=0, font=F["body"], bordercolor=C["surface"],
                 lightcolor=C["surface"], darkcolor=C["surface"])
    st.map("Treeview", background=[("selected", C["accent_soft"])], foreground=[("selected", C["text"])])
    st.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])  # no outer border
    # compact variant for small reference tables (the Job page's skill list)
    st.configure("Compact.Treeview", rowheight=max(px(30), int(line_height("body") * 1.55)))
    st.layout("Compact.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    st.configure("Treeview.Heading", background=C["surface"], foreground=C["muted"], relief="flat",
                 font=F["tiny_bold"], padding=(px(10), px(9)), bordercolor=C["border"],
                 lightcolor=C["surface"], darkcolor=C["border"])
    st.map("Treeview.Heading", background=[("active", C["surface_alt"])], foreground=[("active", C["text"])])

    for orient in ("Vertical", "Horizontal"):
        st.configure(f"{orient}.TScrollbar", background=C["border"], troughcolor=C["surface"],
                     bordercolor=C["surface"], arrowcolor=C["muted"], lightcolor=C["border"],
                     darkcolor=C["border"], gripcount=0, arrowsize=px(11))
        st.map(f"{orient}.TScrollbar", background=[("active", C["border_strong"])])
    st.configure("TSeparator", background=C["border"])
    st.configure("Sash", sashthickness=px(8), gripcount=0)
    st.configure("TPanedwindow", background=C["bg"])
    root.option_add("*TCombobox*Listbox.font", F["body"])
    root.option_add("*TCombobox*Listbox.selectBackground", C["accent_soft"])
    root.option_add("*TCombobox*Listbox.selectForeground", C["text"])
    root.option_add("*TCombobox*Listbox.background", C["surface"])
    return st


def make_text_widget(parent, **kw):
    """A tk.Text styled to match the theme (ttk has no Text widget)."""
    opts = dict(bg=C["surface"], fg=C["text"], relief="flat", bd=0, highlightthickness=0,
                font=F["mono"], wrap="word", padx=px(4), pady=px(4), insertbackground=C["text"])
    opts.update(kw)
    return tk.Text(parent, **opts)
