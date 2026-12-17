"""Load the bundled Nunito font (fonts/ folder) for this process only.

Owner: C (GUI framework).
Nothing is installed on the computer. Without this, a teammate's laptop without Nunito
falls back to a wider system font and toolbars can overflow.
macOS: CoreText · Windows: GDI private fonts · Linux: fontconfig.
"""

import ctypes
import ctypes.util
import sys
from pathlib import Path

FONT_DIR = Path(__file__).resolve().parent.parent / "fonts"
FILES = ["Nunito-Regular.ttf", "Nunito-SemiBold.ttf", "Nunito-Bold.ttf", "Nunito-ExtraBold.ttf"]


def register_bundled_fonts(font_dir=FONT_DIR):
    """Make the fonts usable by Tk. Returns the number of files registered (0 if not possible)."""
    paths = [Path(font_dir) / f for f in FILES if (Path(font_dir) / f).exists()]
    if not paths:
        return 0
    try:
        if sys.platform == "darwin":
            return _register_mac(paths)
        if sys.platform.startswith("win"):
            return _register_windows(paths)
        return _register_fontconfig(Path(font_dir))
    except Exception:  # fonts are cosmetic: never stop the app because of them
        return 0


def _register_mac(paths):
    cf = ctypes.cdll.LoadLibrary("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation")
    ct = ctypes.cdll.LoadLibrary("/System/Library/Frameworks/CoreText.framework/CoreText")
    cf.CFURLCreateFromFileSystemRepresentation.restype = ctypes.c_void_p
    cf.CFURLCreateFromFileSystemRepresentation.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_long,
                                                           ctypes.c_bool]
    cf.CFRelease.argtypes = [ctypes.c_void_p]
    ct.CTFontManagerRegisterFontsForURL.restype = ctypes.c_bool
    ct.CTFontManagerRegisterFontsForURL.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_void_p]
    count = 0
    for p in paths:
        raw = str(p).encode("utf-8")
        url = cf.CFURLCreateFromFileSystemRepresentation(None, raw, len(raw), False)
        if url:
            # scope 1 = this process only; False also when the font is already installed (fine)
            ct.CTFontManagerRegisterFontsForURL(url, 1, None)
            cf.CFRelease(url)
            count += 1
    return count


def _register_windows(paths):
    fr_private = 0x10
    gdi = ctypes.windll.gdi32
    return sum(1 for p in paths if gdi.AddFontResourceExW(str(p), fr_private, 0) > 0)


def _register_fontconfig(font_dir):
    name = ctypes.util.find_library("fontconfig") or "libfontconfig.so.1"
    fc = ctypes.CDLL(name)
    fc.FcConfigGetCurrent.restype = ctypes.c_void_p
    fc.FcConfigAppFontAddDir.argtypes = [ctypes.c_void_p, ctypes.c_char_p]
    ok = fc.FcConfigAppFontAddDir(fc.FcConfigGetCurrent(), str(font_dir).encode("utf-8"))
    return len(FILES) if ok else 0
