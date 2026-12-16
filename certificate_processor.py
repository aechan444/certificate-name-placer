"""
certificate_processor.py
------------------------
Everything that touches pixels and files, independent of the GUI:

* ``load_template``  - open a PNG / JPG / PDF certificate template.
* ``TextStyle``      - all settings of the name (font, size, colour, position...).
* ``render_name``    - draw one name as a transparent layer, positioned in
                       template pixel coordinates. The live preview and the
                       exported files use this same function, so what you see
                       is exactly what you get.
* ``BatchGenerator`` - create one certificate per name (PDF / PNG), plus an
                       optional combined PDF and ZIP file.

Coordinate system
    All positions and sizes are measured in pixels of the *working image* of
    the template: the image itself for PNG/JPG templates, or the PDF page
    rendered at 300 DPI for PDF templates.

Output quality
    * PNG output keeps the template's full resolution; the name is drawn
      directly at that resolution.
    * PDF output keeps the original template untouched (a PDF template stays
      vector, an image template is embedded byte-for-byte when possible) and
      places the name on top as a transparent layer rendered at twice the
      working resolution (600 DPI for PDF templates), which prints sharply.
"""

from __future__ import annotations

import io
import math
import os
import re
import threading
import unicodedata
import zipfile
from dataclasses import asdict, dataclass, field, fields, replace
from functools import lru_cache
from typing import Callable

from PIL import Image, ImageColor, ImageDraw, ImageFilter, ImageFont, ImageOps

try:                                  # PyMuPDF >= 1.24 prefers "pymupdf"
    import pymupdf as fitz
except ImportError:                   # older releases only provide "fitz"
    import fitz  # type: ignore

Image.MAX_IMAGE_PIXELS = 300_000_000   # allow very large, high-resolution templates

IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
PDF_EXTENSIONS = (".pdf",)
TEMPLATE_EXTENSIONS = IMAGE_EXTENSIONS + PDF_EXTENSIONS

PDF_RENDER_DPI = 300          # resolution used to show / export PDF templates as images
MAX_WORKING_SIDE = 7200       # cap for huge PDF pages (pixels on the long side)
A4_LONG_SIDE_PT = 841.89      # an image template becomes an A4-sized PDF page (long side)
PDF_TEXT_SUPERSAMPLE = 2.0    # name layer resolution multiplier inside PDFs
MIN_AUTO_FONT_SIZE = 6        # auto-shrink never goes below this size (pixels)

H_ALIGNS = ("left", "center", "right")
V_ALIGNS = ("top", "middle", "baseline", "bottom")
TEXT_CASES = ("original", "upper", "title")


class TemplateError(Exception):
    """A problem with the certificate template, worded for the user."""


# ==========================================================================
# Template
# ==========================================================================
@dataclass
class Template:
    path: str
    kind: str                       # "image" or "pdf"
    image: Image.Image              # working image (RGB or RGBA)
    sx: float                       # PDF points per pixel (horizontal)
    sy: float                       # PDF points per pixel (vertical)
    dpi: float                      # pixels per inch, stored in PNG files
    page_index: int = 0
    page_count: int = 1
    pdf_bytes: bytes | None = None          # one-page PDF of the bare template
    background_bytes: bytes | None = None   # image file to embed in PDFs (image templates)
    _lock: threading.Lock = field(default_factory=threading.Lock, repr=False, compare=False)

    def base_pdf_bytes(self) -> bytes:
        """One-page PDF of the bare template.

        For image templates it is built once (embedding the image is the slow
        part) and then reused for every certificate.
        """
        with self._lock:
            if self.pdf_bytes is None:
                doc = fitz.open()
                try:
                    w_pt, h_pt = self.page_size_pt
                    page = doc.new_page(width=w_pt, height=h_pt)
                    page.insert_image(page.rect, stream=self.background_bytes, keep_proportion=False)
                    self.pdf_bytes = doc.tobytes(garbage=3, deflate=True)
                finally:
                    doc.close()
            return self.pdf_bytes

    @property
    def width(self) -> int:
        return self.image.width

    @property
    def height(self) -> int:
        return self.image.height

    @property
    def has_alpha(self) -> bool:
        return self.image.mode == "RGBA"

    @property
    def file_name(self) -> str:
        return os.path.basename(self.path)

    @property
    def page_size_pt(self) -> tuple[float, float]:
        return self.width * self.sx, self.height * self.sy


def load_template(path: str, page_index: int = 0) -> Template:
    """Open a certificate template. Raises TemplateError with a friendly message."""
    if not path or not os.path.isfile(path):
        raise TemplateError("The selected template file could not be found.")
    ext = os.path.splitext(path)[1].lower()
    if ext in PDF_EXTENSIONS:
        return _load_pdf_template(path, page_index)
    if ext in IMAGE_EXTENSIONS:
        return _load_image_template(path)
    raise TemplateError(
        "This file type is not supported as a certificate template.\n\n"
        "Please choose a PNG, JPG or PDF file."
    )


def _load_image_template(path: str) -> Template:
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
        img = Image.open(io.BytesIO(raw))
        img.load()
    except PermissionError:
        raise TemplateError("The template is open in another program. Close it and try again.") from None
    except Exception as exc:
        raise TemplateError(
            "This file could not be opened as an image. It may be damaged or not a real "
            f"PNG/JPG file.\n\nDetails: {exc}"
        ) from None

    fmt = (img.format or "").upper()
    original_mode = img.mode
    try:
        orientation = img.getexif().get(0x0112, 1)
    except Exception:
        orientation = 1
    dpi_info = img.info.get("dpi")

    img = ImageOps.exif_transpose(img) or img
    if img.mode in ("I", "I;16", "I;16B", "I;16L", "F"):
        img = img.point(lambda v: v / 256).convert("L")
    has_alpha = img.mode in ("RGBA", "LA", "PA") or (img.mode == "P" and "transparency" in img.info)
    work = img.convert("RGBA" if has_alpha else "RGB")
    if work.width < 50 or work.height < 50:
        raise TemplateError("The template image is too small. Please use a larger, high-resolution image.")

    # Embed the original file in PDFs when it is safe (keeps it byte-for-byte identical).
    can_embed = orientation in (None, 1) and (
        (fmt == "JPEG" and original_mode in ("RGB", "L"))
        or (fmt == "PNG" and original_mode in ("RGB", "RGBA", "L", "LA", "P"))
    )
    background = raw if can_embed else _encode_png(work)

    pt_per_px = A4_LONG_SIDE_PT / max(work.width, work.height)
    dpi = 72.0 / pt_per_px
    if dpi_info:
        try:
            d = float(dpi_info[0])
            if 72 <= d <= 2400:
                dpi = d
        except Exception:
            pass
    return Template(path=path, kind="image", image=work, sx=pt_per_px, sy=pt_per_px, dpi=dpi,
                    background_bytes=background)


def _load_pdf_template(path: str, page_index: int) -> Template:
    try:
        src = fitz.open(path)
    except Exception as exc:
        raise TemplateError(f"This PDF could not be opened. It may be damaged.\n\nDetails: {exc}") from None
    try:
        if src.needs_pass:
            raise TemplateError("This PDF is password-protected. Please use an unlocked copy.")
        if src.page_count < 1:
            raise TemplateError("This PDF has no pages.")
        page_index = max(0, min(page_index, src.page_count - 1))
        single = fitz.open()
        single.insert_pdf(src, from_page=page_index, to_page=page_index)
        page = single[0]
        if page.rotation:
            # Bake the rotation into the page so pixel and PDF coordinates agree.
            page.remove_rotation()
        pdf_bytes = single.tobytes(garbage=3, deflate=True)
        single.close()

        single = fitz.open("pdf", pdf_bytes)
        page = single[0]
        rect = page.rect
        dpi = min(PDF_RENDER_DPI, MAX_WORKING_SIDE * 72.0 / max(rect.width, rect.height))
        zoom = dpi / 72.0
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        tpl = Template(
            path=path, kind="pdf", image=img,
            sx=rect.width / pix.width, sy=rect.height / pix.height, dpi=dpi,
            page_index=page_index, page_count=src.page_count, pdf_bytes=pdf_bytes,
        )
        single.close()
        return tpl
    except TemplateError:
        raise
    except Exception as exc:
        raise TemplateError(f"This PDF page could not be prepared.\n\nDetails: {exc}") from None
    finally:
        src.close()


# ==========================================================================
# Text style
# ==========================================================================
@dataclass
class TextStyle:
    # font
    font_family: str = "Times New Roman"
    font_style: str = "Bold"
    font_path: str = ""
    font_index: int = 0
    faux_bold: bool = False
    font_size: float = 120.0
    color: str = "#1F2937"
    letter_spacing: float = 0.0
    text_case: str = "original"          # original | upper | title
    # position (template pixels)
    h_align: str = "center"              # what X refers to: left | center | right edge
    v_align: str = "middle"              # what Y refers to: top | middle | baseline | bottom
    x: float = 0.0
    y: float = 0.0
    # long names
    area_enabled: bool = True
    auto_shrink: bool = True
    max_width: float = 0.0
    # effects
    outline_enabled: bool = False
    outline_width: float = 3.0
    outline_color: str = "#FFFFFF"
    shadow_enabled: bool = False
    shadow_color: str = "#000000"
    shadow_offset: float = 4.0
    shadow_blur: float = 4.0
    shadow_opacity: float = 0.35

    def copy(self) -> "TextStyle":
        return replace(self)

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict | None) -> "TextStyle":
        style = cls()
        if not isinstance(data, dict):
            return style
        for f in fields(cls):
            if f.name not in data:
                continue
            default = getattr(style, f.name)
            value = data[f.name]
            try:
                if isinstance(default, bool):
                    value = bool(value)
                elif isinstance(default, int):
                    value = int(value)
                elif isinstance(default, float):
                    value = float(value)
                elif isinstance(default, str):
                    value = str(value)
            except (TypeError, ValueError):
                continue
            setattr(style, f.name, value)
        if style.h_align not in H_ALIGNS:
            style.h_align = "center"
        if style.v_align not in V_ALIGNS:
            style.v_align = "middle"
        if style.text_case not in TEXT_CASES:
            style.text_case = "original"
        return style

    def rescaled(self, fx: float, fy: float) -> "TextStyle":
        """Return a copy adapted to a template of a different size."""
        s = self.copy()
        s.x *= fx
        s.y *= fy
        for name in ("font_size", "letter_spacing", "max_width", "outline_width",
                     "shadow_offset", "shadow_blur"):
            setattr(s, name, getattr(s, name) * fx)
        s.font_size = max(1.0, round(s.font_size))
        return s


def parse_color(value: str, fallback=(0, 0, 0)) -> tuple[int, int, int]:
    try:
        rgb = ImageColor.getrgb(value)
        return tuple(rgb[:3])  # type: ignore[return-value]
    except Exception:
        return fallback


# ==========================================================================
# Text rendering
# ==========================================================================
@dataclass
class RenderedText:
    image: Image.Image            # RGBA layer containing only the name
    left: float                   # template-pixel position of the layer's top-left
    top: float
    scale: float                  # layer pixels per template pixel
    text: str                     # the text actually drawn (after case change)
    font_size: int                # font size used (template pixels, after auto-shrink)
    shrunk: bool                  # True if auto-shrink reduced the size
    overflow: bool                # True if the name is wider than the area
    anchor_x: float               # X / Y the layer was rendered for
    anchor_y: float
    ink: tuple[float, float, float, float]    # visible text box (template pixels)
    baseline: float
    ascent: float
    descent: float
    advance: float                # typographic width of the text


@lru_cache(maxsize=128)
def load_font(path: str, index: int, size: int, thread_id: int = 0) -> ImageFont.FreeTypeFont:
    """Load (and cache) a font. Falls back to Pillow's built-in font.

    ``thread_id`` keeps a separate font object per thread: the preview (main
    thread) and the batch generator (worker thread) never share one, because
    a FreeType font must not be used by two threads at the same time.
    """
    size = max(1, min(int(size), 6000))
    if path:
        try:
            return ImageFont.truetype(path, size=size, index=index)
        except Exception:
            pass
    try:
        return ImageFont.load_default(size=size)   # Pillow >= 10.1
    except TypeError:                               # pragma: no cover - very old Pillow
        return ImageFont.load_default()


_ROMAN = {"ii", "iii", "iv", "vi", "vii", "viii", "ix", "xi", "xii"}


def apply_text_case(text: str, mode: str) -> str:
    if mode == "upper":
        return text.upper()
    if mode == "title":
        def fix(m: re.Match) -> str:
            word = m.group(0)
            if word.lower() in _ROMAN:
                return word.upper()
            return word[0].upper() + word[1:].lower()
        return re.sub(r"[^\W\d_]+", fix, text)
    return text


def prepare_text(name: str, mode: str) -> str:
    text = unicodedata.normalize("NFC", str(name or ""))
    text = re.sub(r"\s+", " ", text).strip()
    return apply_text_case(text, mode)


def _font_for(style: TextStyle, size: int) -> ImageFont.FreeTypeFont:
    return load_font(style.font_path or "", int(style.font_index or 0), int(size), threading.get_ident())


def _faux_bold_width(size_px: int) -> int:
    return max(1, int(round(size_px * 0.022)))


def _measure(font: ImageFont.FreeTypeFont, text: str, spacing: float) -> float:
    width = font.getlength(text)
    if spacing and len(text) > 1:
        width += spacing * (len(text) - 1)
    return width


def _runs(font: ImageFont.FreeTypeFont, text: str, spacing: float) -> list[tuple[str, float]]:
    """Split the text into pieces with their x offsets (letter spacing support)."""
    if not spacing or len(text) < 2:
        return [(text, 0.0)]
    # Measuring each prefix keeps the font's kerning between letters.
    return [(ch, font.getlength(text[:i]) + spacing * i) for i, ch in enumerate(text)]


def text_width(text: str, style: TextStyle, size: int) -> float:
    """Total width of the text (template pixels) including outline / bold."""
    font = _font_for(style, size)
    extra = 0
    if style.faux_bold:
        extra += _faux_bold_width(size)
    if style.outline_enabled and style.outline_width > 0:
        extra += style.outline_width
    return _measure(font, text, style.letter_spacing) + 2 * extra


def fitted_font_size(text: str, style: TextStyle) -> tuple[int, bool, bool]:
    """Font size to use for ``text``: (size, shrunk, still_overflows)."""
    size = max(1, int(round(style.font_size)))
    if not style.area_enabled or style.max_width <= 0 or not text:
        return size, False, False
    limit = style.max_width + 0.5
    width = text_width(text, style, size)
    if width <= limit:
        return size, False, False
    if not style.auto_shrink:
        return size, False, True
    new = max(MIN_AUTO_FONT_SIZE, int(size * style.max_width / max(width, 1)))
    while new > MIN_AUTO_FONT_SIZE and text_width(text, style, new) > limit:
        new -= 1
    return new, True, text_width(text, style, new) > limit


def render_name(name: str, style: TextStyle, scale: float = 1.0) -> RenderedText | None:
    """Draw ``name`` with ``style`` on a transparent layer.

    ``scale`` > 1 renders a sharper layer (used for PDFs); its position and
    size in template pixels stay the same.
    Returns None when there is nothing to draw (empty name).
    """
    text = prepare_text(name, style.text_case)
    if not text:
        return None
    size, shrunk, overflow = fitted_font_size(text, style)
    s = float(scale)
    size_s = max(1, int(round(size * s)))
    font = _font_for(style, size_s)
    spacing = style.letter_spacing * s

    bold_w = _faux_bold_width(size_s) if style.faux_bold else 0
    outline_w = int(round(style.outline_width * s)) if style.outline_enabled and style.outline_width > 0 else 0
    outer = bold_w + outline_w

    runs = _runs(font, text, spacing)
    advance = _measure(font, text, spacing)
    ax, ay = style.x * s, style.y * s
    x_start = ax - {"left": 0.0, "center": advance / 2.0, "right": advance}.get(style.h_align, advance / 2.0)

    ascent, descent = font.getmetrics()
    baseline = {
        "top": ay + ascent,
        "middle": ay + (ascent - descent) / 2.0,
        "baseline": ay,
        "bottom": ay - descent,
    }.get(style.v_align, ay + (ascent - descent) / 2.0)

    # Visible ("ink") box of the whole text, including outline / bold stroke.
    l = t = math.inf
    r = b = -math.inf
    for seg, dx in runs:
        if not seg.strip():
            continue
        bl, bt, br, bb = font.getbbox(seg, anchor="ls", stroke_width=outer)
        l, t = min(l, x_start + dx + bl), min(t, baseline + bt)
        r, b = max(r, x_start + dx + br), max(b, baseline + bb)
    if l is math.inf:
        return None
    box = [l, t, r, b]

    sh_off = sh_blur = 0.0
    if style.shadow_enabled:
        sh_off = style.shadow_offset * s
        sh_blur = max(0.0, style.shadow_blur * s)
        pad = sh_blur * 2 + 2
        box = [min(box[0], l + sh_off - pad), min(box[1], t + sh_off - pad),
               max(box[2], r + sh_off + pad), max(box[3], b + sh_off + pad)]

    L, T = int(math.floor(box[0])) - 2, int(math.floor(box[1])) - 2
    R, B = int(math.ceil(box[2])) + 2, int(math.ceil(box[3])) + 2
    W, H = max(1, R - L), max(1, B - T)

    def mask(stroke: int, dx: float = 0.0, dy: float = 0.0) -> Image.Image:
        m = Image.new("L", (W, H), 0)
        d = ImageDraw.Draw(m)
        for seg, rx in runs:
            if not seg.strip():
                continue
            d.text((x_start + rx - L + dx, baseline - T + dy), seg, font=font, fill=255,
                   anchor="ls", stroke_width=stroke, stroke_fill=255)
        return m

    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    fill_mask = mask(bold_w)
    shape_mask = mask(outer) if outer != bold_w else fill_mask

    if style.shadow_enabled:
        sm = mask(outer, sh_off, sh_off)
        if sh_blur > 0:
            sm = sm.filter(ImageFilter.GaussianBlur(sh_blur))
        opacity = max(0.0, min(1.0, style.shadow_opacity))
        if opacity < 1.0:
            sm = sm.point(lambda v: int(v * opacity + 0.5))
        layer.alpha_composite(_solid(parse_color(style.shadow_color), sm))
    if outline_w:
        layer.alpha_composite(_solid(parse_color(style.outline_color, (255, 255, 255)), shape_mask))
    layer.alpha_composite(_solid(parse_color(style.color), fill_mask))

    return RenderedText(
        image=layer, left=L / s, top=T / s, scale=s, text=text, font_size=size,
        shrunk=shrunk, overflow=overflow, anchor_x=style.x, anchor_y=style.y,
        ink=(l / s, t / s, r / s, b / s), baseline=baseline / s,
        ascent=ascent / s, descent=descent / s, advance=advance / s,
    )


def _solid(rgb: tuple[int, int, int], alpha: Image.Image) -> Image.Image:
    img = Image.new("RGBA", alpha.size, tuple(rgb) + (0,))
    img.putalpha(alpha)
    return img


# ==========================================================================
# Composing certificates
# ==========================================================================
def compose_image(template: Template, rendered: RenderedText | None) -> Image.Image:
    """Return a full-resolution certificate image (template + name)."""
    base = template.image.copy()
    if rendered is not None:
        paste_layer(base, rendered)
    return base


def paste_layer(base: Image.Image, rendered: RenderedText) -> None:
    """Alpha-composite a scale-1 name layer onto ``base`` (clipped to its bounds)."""
    layer = rendered.image
    ox, oy = int(round(rendered.left)), int(round(rendered.top))
    x0, y0 = max(0, ox), max(0, oy)
    x1, y1 = min(base.width, ox + layer.width), min(base.height, oy + layer.height)
    if x1 <= x0 or y1 <= y0:
        return
    piece = layer.crop((x0 - ox, y0 - oy, x1 - ox, y1 - oy))
    region = base.crop((x0, y0, x1, y1)).convert("RGBA")
    region.alpha_composite(piece)
    base.paste(region if base.mode == "RGBA" else region.convert(base.mode), (x0, y0))


def _overlay_rect(page, template: Template, rendered: RenderedText):
    """Where the name layer goes on a PDF page (template pixels -> page points)."""
    pr = page.rect
    fx, fy = pr.width / template.width, pr.height / template.height
    return fitz.Rect(
        pr.x0 + rendered.left * fx,
        pr.y0 + rendered.top * fy,
        pr.x0 + (rendered.left + rendered.image.width / rendered.scale) * fx,
        pr.y0 + (rendered.top + rendered.image.height / rendered.scale) * fy,
    )


def build_pdf(template: Template, rendered: RenderedText | None, base_doc=None,
              overlay_png: bytes | None = None) -> bytes:
    """Return a one-page certificate PDF: the original template page + the name layer.

    ``base_doc`` (an open PDF of the bare template) can be passed in to avoid
    re-opening it for every certificate.
    """
    own_base = base_doc is None
    if own_base:
        base_doc = fitz.open("pdf", template.base_pdf_bytes())
    doc = fitz.open()
    try:
        doc.insert_pdf(base_doc, from_page=0, to_page=0)
        page = doc[0]
        if rendered is not None:
            png = overlay_png or _encode_png(rendered.image)
            page.insert_image(_overlay_rect(page, template, rendered), stream=png,
                              keep_proportion=False, overlay=True)
        return doc.tobytes(garbage=3, deflate=True)
    finally:
        doc.close()
        if own_base:
            base_doc.close()


def add_pdf_page(doc, template: Template, base_doc, rendered: RenderedText | None,
                 overlay_png: bytes | None = None) -> None:
    """Append a certificate page to ``doc`` (used for the combined PDF).

    The template is shown as a shared page object, so the background is stored
    only once no matter how many pages the combined file has.
    """
    src_rect = base_doc[0].rect
    page = doc.new_page(width=src_rect.width, height=src_rect.height)
    page.show_pdf_page(page.rect, base_doc, 0)
    if rendered is not None:
        png = overlay_png or _encode_png(rendered.image)
        page.insert_image(_overlay_rect(page, template, rendered), stream=png,
                          keep_proportion=False, overlay=True)


def _encode_png(img: Image.Image, compress_level: int = 6, dpi: float | None = None) -> bytes:
    buf = io.BytesIO()
    kwargs = {"compress_level": compress_level}
    if dpi:
        kwargs["dpi"] = (dpi, dpi)
    img.save(buf, "PNG", **kwargs)
    return buf.getvalue()


# ==========================================================================
# File names
# ==========================================================================
_INVALID_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def safe_filename(name: str, max_length: int = 120) -> str:
    """'Juan Dela Cruz' -> 'Juan_Dela_Cruz' (valid on Windows, keeps accents like ñ)."""
    s = unicodedata.normalize("NFC", str(name))
    s = _INVALID_CHARS.sub("", s)
    s = re.sub(r"\s+", "_", s.strip())
    s = re.sub(r"_+", "_", s).strip("._ ")
    s = s[:max_length].rstrip("._ ") or "Certificate"
    if s.split(".")[0].upper() in _RESERVED:
        s = "_" + s
    return s


@dataclass
class ExportOptions:
    output_dir: str
    save_pdf: bool = True
    save_png: bool = False
    combined_pdf: bool = False
    make_zip: bool = False
    number_prefix: bool = False
    combined_name: str = "All_Certificates"
    zip_name: str = "Certificates"

    @property
    def individual_extensions(self) -> list[str]:
        exts = []
        if self.save_pdf:
            exts.append(".pdf")
        if self.save_png:
            exts.append(".png")
        return exts

    @property
    def has_output(self) -> bool:
        return self.save_pdf or self.save_png or self.combined_pdf


@dataclass
class OutputPlan:
    items: list[tuple[str, str]]          # (name, file stem)
    combined_path: str | None = None
    zip_path: str | None = None

    def all_paths(self, options: ExportOptions) -> list[str]:
        paths = [os.path.join(options.output_dir, stem + ext)
                 for _, stem in self.items for ext in options.individual_extensions]
        if self.combined_path:
            paths.append(self.combined_path)
        if self.zip_path:
            paths.append(self.zip_path)
        return paths


def plan_outputs(names: list[str], options: ExportOptions, avoid_existing: bool = False) -> OutputPlan:
    """Decide every output file name.

    Duplicate names get _2, _3 ... ; with ``avoid_existing`` files that are
    already in the folder are also left alone (numbers are added instead).
    """
    folder = options.output_dir
    exts = options.individual_extensions

    def taken_on_disk(stem: str, extensions: list[str]) -> bool:
        return avoid_existing and any(os.path.exists(os.path.join(folder, stem + e)) for e in extensions)

    used: set[str] = set()
    digits = max(3, len(str(len(names))))
    items: list[tuple[str, str]] = []
    for i, name in enumerate(names, start=1):
        base = safe_filename(name)
        if options.number_prefix:
            base = f"{i:0{digits}d}_{base}"
        stem, n = base, 2
        while stem.lower() in used or taken_on_disk(stem, exts):
            stem, n = f"{base}_{n}", n + 1
        used.add(stem.lower())
        items.append((name, stem))

    def unique_single(base: str, ext: str) -> str:
        stem, n = base, 2
        while (stem.lower() in used and ext in exts) or taken_on_disk(stem, [ext]):
            stem, n = f"{base}_{n}", n + 1
        used.add(stem.lower())
        return os.path.join(folder, stem + ext)

    plan = OutputPlan(items=items)
    if options.combined_pdf:
        plan.combined_path = unique_single(options.combined_name, ".pdf")
    if options.make_zip:
        plan.zip_path = unique_single(options.zip_name, ".zip")
    return plan


def find_conflicts(plan: OutputPlan, options: ExportOptions) -> list[str]:
    """Files of the plan that already exist (and would be replaced)."""
    return [p for p in plan.all_paths(options) if os.path.exists(p)]


# ==========================================================================
# Batch generation
# ==========================================================================
@dataclass
class GenerationResult:
    output_dir: str
    total: int = 0
    succeeded: list[str] = field(default_factory=list)
    failed: list[tuple[str, str]] = field(default_factory=list)   # (name, reason)
    shrunk: list[str] = field(default_factory=list)
    overflow: list[str] = field(default_factory=list)
    files: list[str] = field(default_factory=list)
    combined_path: str | None = None
    zip_path: str | None = None
    cancelled: bool = False
    extra_errors: list[str] = field(default_factory=list)


ProgressCallback = Callable[[int, int, str, bool, str], None]


class BatchGenerator:
    """Creates all certificates. Safe to run in a background thread."""

    def __init__(self, template: Template, style: TextStyle, plan: OutputPlan, options: ExportOptions,
                 progress: ProgressCallback | None = None, cancel_event: threading.Event | None = None):
        self.template = template
        self.style = style.copy()
        self.plan = plan
        self.options = options
        self.progress = progress or (lambda *a: None)
        self.cancel_event = cancel_event or threading.Event()

    def run(self) -> GenerationResult:
        opt = self.options
        result = GenerationResult(output_dir=opt.output_dir, total=len(self.plan.items))
        os.makedirs(opt.output_dir, exist_ok=True)
        need_pdf = opt.save_pdf or opt.combined_pdf
        base_doc = fitz.open("pdf", self.template.base_pdf_bytes()) if need_pdf else None
        combined = fitz.open() if opt.combined_pdf else None

        for i, (name, stem) in enumerate(self.plan.items, start=1):
            if self.cancel_event.is_set():
                result.cancelled = True
                break
            ok, reason = True, ""
            try:
                info = None
                if opt.save_png:
                    rendered = render_name(name, self.style, 1.0)
                    info = rendered
                    image = compose_image(self.template, rendered)
                    path = os.path.join(opt.output_dir, stem + ".png")
                    _write_file(path, _encode_png(image, dpi=self.template.dpi))
                    result.files.append(path)
                if need_pdf:
                    rendered = render_name(name, self.style, PDF_TEXT_SUPERSAMPLE)
                    info = info or rendered
                    png = _encode_png(rendered.image) if rendered is not None else None
                    if opt.save_pdf:
                        path = os.path.join(opt.output_dir, stem + ".pdf")
                        _write_file(path, build_pdf(self.template, rendered, base_doc, png))
                        result.files.append(path)
                    if combined is not None:
                        add_pdf_page(combined, self.template, base_doc, rendered, png)
                result.succeeded.append(name)
                if info is not None and info.shrunk:
                    result.shrunk.append(name)
                if info is not None and info.overflow:
                    result.overflow.append(name)
            except Exception as exc:
                ok, reason = False, friendly_error(exc)
                result.failed.append((name, reason))
            self.progress(i, len(self.plan.items), name, ok, reason)

        if combined is not None:
            try:
                if combined.page_count and self.plan.combined_path:
                    data = combined.tobytes(garbage=3, deflate=True)
                    _write_file(self.plan.combined_path, data)
                    result.combined_path = self.plan.combined_path
            except Exception as exc:
                result.extra_errors.append(f"The combined PDF could not be saved: {friendly_error(exc)}")
            finally:
                combined.close()
        if base_doc is not None:
            base_doc.close()

        if opt.make_zip and self.plan.zip_path and not result.cancelled:
            to_zip = list(result.files)
            if result.combined_path:
                to_zip.append(result.combined_path)
            if to_zip:
                try:
                    tmp = self.plan.zip_path + ".part"
                    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                        for p in to_zip:
                            zf.write(p, arcname=os.path.basename(p))
                    os.replace(tmp, self.plan.zip_path)
                    result.zip_path = self.plan.zip_path
                except Exception as exc:
                    result.extra_errors.append(f"The ZIP file could not be created: {friendly_error(exc)}")
        return result


def _write_file(path: str, data: bytes) -> None:
    """Write via a temporary file so a crash never leaves a half-written certificate."""
    tmp = path + ".part"
    with open(tmp, "wb") as fh:
        fh.write(data)
    os.replace(tmp, path)


def friendly_error(exc: BaseException) -> str:
    if isinstance(exc, PermissionError):
        return "The file is open in another program, or the folder is read-only."
    if isinstance(exc, OSError) and getattr(exc, "errno", None) == 28:
        return "The disk is full."
    if isinstance(exc, MemoryError):
        return "Not enough memory to create this certificate."
    text = str(exc) or exc.__class__.__name__
    return text if len(text) < 300 else text[:300] + "..."
