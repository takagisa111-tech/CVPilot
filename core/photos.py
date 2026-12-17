"""Find the candidate's photo inside a CV (Word or PDF), if there is one.

Owner: C.
    find_photo(cv_path) -> Path | None     square PNG (256 px) in a cache folder, or None

How: the CV's embedded pictures are checked and the most photo-like one is kept – roughly
square or portrait, not tiny (logos and icons are wide or small). Portraits are cropped from the
top, where the face is. Results are cached per file (path + size + modified time), so the GUI and
the report can ask again for free. Text CVs and scans without separate pictures return None.

Photos are only ever shown when blind mode is off – blind mode hides them everywhere.
"""

import hashlib
import io
import zipfile
from pathlib import Path

CACHE_DIR = Path.home() / ".cvpilot" / "photos"
SIZE = 256
MIN_PX = 80            # smaller images are icons
ASPECT = (0.55, 1.6)   # width / height of a headshot


def _key(path: Path) -> str:
    st = path.stat()
    raw = f"{path.resolve()}|{st.st_size}|{int(st.st_mtime)}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:20]


def find_photo(cv_path, cache_dir=None):
    """Return the path of a square PNG of the candidate's photo, or None."""
    try:
        path = Path(cv_path)
        if not path.is_file() or path.suffix.lower() not in (".docx", ".pdf"):
            return None
        cache = Path(cache_dir) if cache_dir else CACHE_DIR
        key = _key(path)
        png, none = cache / f"{key}.png", cache / f"{key}.none"
        if png.exists():
            return png
        if none.exists():
            return None
        img = _from_docx(path) if path.suffix.lower() == ".docx" else _from_pdf(path)
        cache.mkdir(parents=True, exist_ok=True)
        if img is None:
            none.touch()
            return None
        _square(img).save(png, "PNG")
        return png
    except Exception:  # a photo is a nice-to-have: never break screening or the report
        return None


def _photo_like(w, h):
    return w >= MIN_PX and h >= MIN_PX and ASPECT[0] <= w / h <= ASPECT[1]


def _from_docx(path):
    from PIL import Image

    best, best_area = None, 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith("word/media/"):
                continue
            try:
                img = Image.open(io.BytesIO(z.read(name)))
                img.load()
            except Exception:
                continue  # e.g. EMF/WMF drawings
            w, h = img.size
            if _photo_like(w, h) and w * h > best_area:
                best, best_area = img, w * h
    return best


def _from_pdf(path):
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(str(path))
    try:
        page = doc[0]
        _, page_h = page.get_size()
        image_type = pdfium.raw.FPDF_PAGEOBJ_IMAGE
        boxes = []
        for obj in page.get_objects(filter=(image_type,)):
            bounds = getattr(obj, "get_bounds", None) or getattr(obj, "get_pos")  # pypdfium2 5.x / 4.x
            left, bottom, right, top = bounds()
            w, h = right - left, top - bottom
            if w >= 40 and h >= 40 and ASPECT[0] <= w / h <= ASPECT[1]:  # points, not pixels
                boxes.append((w * h, left, bottom, right, top))
        if not boxes:
            return None
        _, left, bottom, right, top = max(boxes)
        scale = 4
        bitmap = page.render(scale=scale).to_pil()
        return bitmap.crop((int(left * scale), int((page_h - top) * scale),
                            int(right * scale), int((page_h - bottom) * scale)))
    finally:
        doc.close()


def _square(img):
    """Centre square; for portraits keep the top part, where the face is."""
    from PIL import Image

    img = img.convert("RGB")
    w, h = img.size
    side = min(w, h)
    x = (w - side) // 2
    y = int((h - side) * 0.3) if h > w * 1.08 else (h - side) // 2  # portrait: head and shoulders
    return img.crop((x, y, x + side, y + side)).resize((SIZE, SIZE), Image.LANCZOS)


def round_photo(png_path, size, ring=None, ring_width=0, bg=None):
    """Circular version of a cached photo (PIL image, RGBA). Optional coloured ring.
    bg fills the corners instead of transparency (Tk draws alpha poorly on some systems)."""
    from PIL import Image, ImageDraw

    scale = 4
    big = size * scale
    photo = Image.open(png_path).convert("RGB").resize((big, big), Image.LANCZOS)
    out = Image.new("RGBA", (big, big), bg or (0, 0, 0, 0))
    mask = Image.new("L", (big, big), 0)
    inset = ring_width * scale if ring else 0
    ImageDraw.Draw(mask).ellipse((inset, inset, big - 1 - inset, big - 1 - inset), fill=255)
    if ring:
        ImageDraw.Draw(out).ellipse((0, 0, big - 1, big - 1), fill=ring)
    out.paste(photo, (0, 0), mask)
    return out.resize((size, size), Image.LANCZOS)
