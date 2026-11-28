from __future__ import annotations

from dataclasses import replace
from io import BytesIO

from PIL import Image, ImageDraw, ImageFilter, ImageOps, ImageStat
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

from .providers import StudioError
from .tools.ppt_score import _lum


LIGHT = (255, 249, 240)
DARK = (32, 23, 25)
PHOTO_AREAS = {
    "left": ((0.075, 0.30, 0.48, 0.26), (0.08, 0.60, 0.43, 0.28), "left"),
    "right": ((0.35, 0.21, 0.55, 0.23), (0.375, 0.49, 0.50, 0.39), "left"),
    "center": ((0.18, 0.29, 0.64, 0.25), (0.22, 0.58, 0.56, 0.29), "center"),
}


def bounds(rect, size):
    left, top, width, height = rect
    return tuple(round(value * dimension) for value, dimension in
                 zip((left, top, left + width, top + height), (*size, *size)))


def readability(area, color):
    foreground = _lum(color)
    ratios = []
    rgb_data = area.tobytes()
    for pixel in zip(rgb_data[::3], rgb_data[1::3], rgb_data[2::3]):
        background = _lum(pixel)
        ratios.append((max(foreground, background) + 0.05) / (min(foreground, background) + 0.05))
    return sorted(ratios)[int(len(ratios) * 0.10)]


def region(image, rect):
    return image.crop(bounds(rect, image.size)).resize((36, 24), Image.Resampling.BOX)


def score(image, boxes, color):
    return min(readability(region(image, box), color) for box in boxes)


class Backdrop:
    def __init__(self, data, canvas):
        width, height = canvas
        scale = 1600 / max(canvas)
        self.size = (max(1, round(width * scale)), max(1, round(height * scale)))
        with Image.open(BytesIO(data)) as source:
            fitted = ImageOps.fit(source.convert("RGBA"), self.size, Image.Resampling.LANCZOS)
        base = Image.new("RGBA", self.size, (*LIGHT, 255))
        self.image = Image.alpha_composite(base, fitted).convert("RGB")

    def choose_layout(self, layout, tone):
        if layout.image:
            return layout
        preferred = {"cover": "left", "content": "right", "closing": "center"}[tone]

        def rank(candidate):
            name, (title, body, _) = candidate
            crops = [region(self.image, area) for area in (title, body)]
            contrast = max(min(readability(area, color) for area in crops) for color in (LIGHT, DARK))
            texture = sum(ImageStat.Stat(area.convert("L")).stddev[0] for area in crops) / len(crops)
            return min(contrast, 10) - texture * 0.17 + (0.75 if name == preferred else 0)

        _, (title, body, alignment) = max(PHOTO_AREAS.items(), key=rank)
        return replace(layout, title=title, body=body, alignment=alignment, body_alignment=alignment)

    def enhance(self, boxes, colors):
        if all(readability(region(self.image, box), color) >= 4.5 for box, color in zip(boxes, colors)):
            return self.image, colors
        foreground = max((LIGHT, DARK, (255, 255, 255), (0, 0, 0)),
                         key=lambda color: score(self.image, boxes, color))
        if score(self.image, boxes, foreground) >= 4.5:
            return self.image, (foreground,) * len(boxes)
        shade = (10, 7, 9) if _lum(foreground) > 0.5 else (255, 251, 245)
        overlay = Image.new("RGB", self.size, shade)
        mask = Image.new("L", self.size)
        pen = ImageDraw.Draw(mask)
        padding = max(6, round(self.size[1] * 0.045))
        for box in boxes:
            left, top, right, bottom = bounds(box, self.size)
            pen.rounded_rectangle((left - padding, top - padding, right + padding, bottom + padding),
                                  radius=padding, fill=255)
        mask = mask.filter(ImageFilter.GaussianBlur(padding * 0.72))
        for opacity in (0.57, 0.76, 0.94, 1.0):
            rendered = Image.composite(overlay, self.image, mask.point(lambda value: round(value * opacity)))
            if score(rendered, boxes, foreground) >= 4.5:
                return rendered, (foreground,) * len(boxes)
        raise StudioError("背景过于复杂，文字区域对比度未达到 4.5:1，请调整版式或换图")


def embed_background(slide, image):
    buffer = BytesIO()
    image.save(buffer, "JPEG", quality=91, subsampling=0, optimize=True)
    _, rid = slide.part.get_or_add_image_part(buffer)
    background = slide._element.cSld.get_or_add_bgPr()
    background._remove_eg_fillProperties()
    fill = OxmlElement("a:blipFill")
    blip = OxmlElement("a:blip")
    blip.set(qn("r:embed"), rid)
    fill.append(blip)
    stretch = OxmlElement("a:stretch")
    stretch.append(OxmlElement("a:fillRect"))
    fill.append(stretch)
    background.insert(0, fill)
