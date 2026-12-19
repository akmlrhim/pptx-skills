"""Drawing in PowerPoint points on a 960 x 540 canvas."""

import re
from functools import lru_cache
from math import isfinite
from pathlib import Path

from PIL import Image, ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt


STYLES = {
    "poster": ("191816", "FFF1D5", "FF6035", "condensed"),
    "essay": ("093C40", "FFF5DC", "FFBE53", "serif"),
    "studio": ("172447", "F5F4EE", "C0ED53", "bold"),
}
FONTS = {
    "condensed": ["impact.ttf", "Arial Narrow Bold.ttf", "LiberationSansNarrow-Bold.ttf",
                  "DejaVuSansCondensed-Bold.ttf"],
    "serif": ["georgia.ttf", "Georgia.ttf", "LiberationSerif-Regular.ttf", "DejaVuSerif.ttf"],
    "italic": ["georgiai.ttf", "Georgia Italic.ttf", "LiberationSerif-Italic.ttf", "DejaVuSerif-Italic.ttf"],
    "bold": ["arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"],
    "body": ["arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"],
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def string(value, key):
    require(isinstance(value, str) and value.strip(), f"{key} must be a nonempty string.")
    return value.strip()


def number(n):
    return type(n) in (float, int) and isfinite(n)


def fields(obj, required, optional=""):
    require(isinstance(obj, dict), "Expected a JSON object.")
    missing = set(required.split()) - obj.keys()
    extra = obj.keys() - set((required + " " + optional).split())
    require(not missing, "Missing required fields: " + ", ".join(sorted(missing)))
    require(not extra, "Unknown fields: " + ", ".join(sorted(extra)))


def box(coords):
    require(isinstance(coords, (list, tuple)) and len(coords) == 4 and all(map(number, coords)),
            "box must contain [x, y, width, height].")
    x, y, w, h = coords
    require(x >= 0 and y >= 0 and w > 0 and h > 0 and x + w <= 960.001 and y + h <= 540.001,
            f"Box outside the slide: {coords}.")
    return tuple(Pt(v) for v in coords)


def rgb(value):
    require(isinstance(value, str) and re.fullmatch("[0-9a-fA-F]{6}", value),
            f"Invalid color: {value}. Use six hexadecimal digits.")
    return RGBColor.from_string(value.upper())


def mix(a, b, ratio):
    return RGBColor(*(round(i + (j - i) * ratio) for i, j in zip(a, b)))


def contrast(a, b):
    def luminance(color):
        values = [v / 255 for v in color]
        linear = [v / 12.92 if v <= .04045 else ((v + .055) / 1.055) ** 2.4 for v in values]
        return sum(c * weight for c, weight in zip(linear, (.2126, .7152, .0722)))
    low, high = sorted((luminance(a), luminance(b)))
    return (high + .05) / (low + .05)


@lru_cache(maxsize=None)
def typeface(role):
    require(role in FONTS, f"Unknown font: {role}.")
    for name in FONTS[role]:
        try:
            return ImageFont.truetype(name, 1000)
        except OSError:
            continue
    if role == "condensed":
        return typeface("bold")
    raise ValueError(f"No font available for {role}. Install Arial and Georgia or Liberation Fonts.")


def set_font(font, role, size, color):
    family, variant = typeface(role).getname()
    font.name = family
    font.bold = "Bold" in variant
    font.italic = "Italic" in variant
    font.size = Pt(size)
    font.color.rgb = color


def fit(text, role, w, h, size, minimum, leading):
    face = typeface(role)
    # Measure once at 1000 px; keep a little width for Office kerning differences.
    widths = {word: face.getlength(word) / 1000 for word in text.split() + [" "]}
    for pt in range(size, minimum - 1, -1):
        limit = w * .964 / pt
        if max(widths.values()) > limit:
            continue
        lines = []
        for paragraph in text.splitlines():
            current, length = [], 0
            for word in paragraph.split():
                if current and length + widths[word] > limit:
                    lines.append(" ".join(current))
                    current, length = [], 0
                current.append(word)
                length += widths[word] + widths[" "]
            lines.append(" ".join(current))
        if pt * (1.14 + (len(lines) - 1) * leading) <= h:
            return pt, lines
    raise ValueError(f'Text does not fit at {minimum} pt: "{text[:62]}". Shorten it or enlarge the box.')


class Page:
    def __init__(self, slide, style, palette, bg, folder):
        self.slide = slide
        self.folder = folder
        ink, paper, accent, self.display = STYLES[style]
        self.colors = {k: rgb(palette.get(k, v)) for k, v in
                       (("ink", ink), ("paper", paper), ("accent", accent))}
        self.ink, self.paper, self.accent = self.colors.values()
        self.bg = self.color(bg)
        self.fg = max((self.ink, self.paper), key=lambda c: contrast(self.bg, c))
        self.emphasis = self.accent if contrast(self.accent, self.bg) >= 3 else self.fg
        self.text_boxes = []
        self.solid(slide.background.fill, self.bg)

    def color(self, name):
        if isinstance(name, RGBColor):
            return name
        require(isinstance(name, str), "Color must be a string.")
        return self.colors[name] if name in self.colors else rgb(name)

    @staticmethod
    def solid(fill, color):
        fill.solid()
        fill.fore_color.rgb = color

    def text(self, content, coords, size, role="body", *, minimum=None, color=None,
             align="left", anchor="middle", background=None, name="Text"):
        content = string(content, name)
        require(type(size) is int and 12 <= size <= 370, "Text size must be an integer from 12 to 370 pt.")
        require(align in ("left", "center", "right"), "align must be left, center, or right.")
        role = self.display if role == "display" else role
        location = box(coords)
        x, y, w, h = coords
        leading = {"condensed": 1.01, "bold": 1.04, "body": 1.23}.get(role, 1.12)
        pt, lines = fit(content, role, w, h, size, minimum or size, leading)
        bg = self.bg if background is None else self.color(background)
        fg = self.fg if color is None else self.color(color)
        require(contrast(fg, bg) >= (3 if pt >= 18 else 4.5),
                f'Contrast is too low for "{content[:42]}".')
        for left, top, right, bottom, other in self.text_boxes:
            require(x + w <= left or x >= right or y + h <= top or y >= bottom,
                    f'Text boxes overlap: "{content[:32]}" and "{other}".')
        self.text_boxes.append((x, y, x + w, y + h, content[:32]))
        shape = self.slide.shapes.add_textbox(*location)
        shape.name = f"{name}: {content.splitlines()[0][:38]}"
        frame = shape.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.word_wrap = False
        frame.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                                 "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        para = frame.paragraphs[0]
        para.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        para.space_before = para.space_after = Pt(0)
        para.line_spacing = Pt(pt * leading)
        para.text = "\v".join(lines)
        set_font(para.font, role, pt, fg)

    def paint(self, shape, fill, stroke, width):
        shape.shadow.inherit = False
        if fill is None:
            shape.fill.background()
        else:
            self.solid(shape.fill, self.color(fill))
        if stroke is None:
            shape.line.fill.background()
        else:
            require(number(width) and .1 <= width <= 32, "Line width must be between 0.1 and 32 pt.")
            shape.line.color.rgb = self.color(stroke)
            shape.line.width = Pt(width)

    def shape(self, kind, coords, fill=None, stroke=None, width=1):
        preset = {"rect": MSO_SHAPE.RECTANGLE, "ellipse": MSO_SHAPE.OVAL}[kind]
        shape = self.slide.shapes.add_shape(preset, *box(coords))
        self.paint(shape, fill, stroke, width)

    def path(self, points, fill=None, stroke=None, width=1):
        require(isinstance(points, list) and len(points) >= (3 if fill else 2), "Too few points for this path.")
        require(all(isinstance(p, (list, tuple)) and len(p) == 2 and all(map(number, p))
                    and 0 <= p[0] <= 960.001 and 0 <= p[1] <= 540.001 for p in points),
                "Each path point must be an [x, y] pair inside the slide.")
        start, *rest = [(Pt(x), Pt(y)) for x, y in points]
        builder = self.slide.shapes.build_freeform(*start)
        builder.add_line_segments(rest, close=fill is not None)
        self.paint(builder.convert_to_shape(), fill, stroke, width)

    def image(self, spec, coords):
        fields(spec, "file alt", "fit")
        relative = Path(string(spec["file"], "file"))
        require(not relative.anchor and ".." not in relative.parts, "Use a relative image path inside the JSON folder.")
        path = (self.folder / relative).resolve()
        require(path.is_relative_to(self.folder) and path.suffix.lower() in (".jpg", ".jpeg", ".png"),
                "Use a PNG or JPEG in the JSON folder or one of its subfolders.")
        mode = spec.get("fit", "cover")
        require(mode in ("cover", "contain"), "fit must be cover or contain.")
        with Image.open(path) as im:
            require(im.format in ("PNG", "JPEG"), "Image format must be PNG or JPEG.")
            ratio = im.width / im.height
        x, y, w, h = coords
        if mode == "contain":
            w2, h2 = min(w, h * ratio), min(h, w / ratio)
            coords = (x + (w - w2) / 2, y + (h - h2) / 2, w2, h2)
        pic = self.slide.shapes.add_picture(str(path), *box(coords))
        if mode == "cover":
            pic.crop_left = pic.crop_right = max(0, (1 - w / h / ratio) / 2)
            pic.crop_top = pic.crop_bottom = max(0, (1 - h * ratio / w) / 2)
        pic._element.nvPicPr.cNvPr.set("descr", string(spec["alt"], "alt"))
