from __future__ import annotations

import re
from copy import deepcopy
from dataclasses import asdict, dataclass

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

from .providers import StudioError
from .tools.ppt_score import contrast_ratio, run_rgb, solid_rgb


TITLE = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE)
BODY = (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE)
DEFAULT_TITLE = (0.07, 0.08, 0.86, 0.2)
DEFAULT_BODY = (0.07, 0.34, 0.79, 0.51)
DEFAULT_ART = (0.57, 0.32, 0.36, 0.53)
SPLIT_BODY = (0.07, 0.34, 0.46, 0.51)
KEEP_PREFIXES = ("sottovoce:keep", "pptx-lint:keep")
RELATIONSHIP_ATTRIBUTES = tuple(qn(f"r:{name}") for name in ("id", "embed", "link", "dm", "lo", "qs", "cs"))
SOURCE_ALIGNMENT = {PP_ALIGN.LEFT: "left", PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right"}


@dataclass(frozen=True)
class Layout:
    name: str
    sample: int
    title: tuple
    body: tuple
    image: tuple | None = None
    alignment: str = "left"
    foreground: str | None = None
    background: str | None = None
    role: str = "content"
    title_font: str | None = None
    body_font: str | None = None
    title_size: int = 40
    body_size: int = 22
    title_bold: bool = True
    body_alignment: str | None = None
    body_gap: int = 10

    def to_dict(self):
        return asdict(self)


def overlaps(first, second):
    return all(min(first[axis] + first[axis + 2], second[axis] + second[axis + 2])
               - max(first[axis], second[axis]) > 0.00001 for axis in (0, 1))


def rect(value, label):
    if not isinstance(value, (list, tuple)) or len(value) != 4 or any(
        type(number) not in (int, float) or not 0 <= number <= 1 for number in value
    ):
        raise StudioError(f"{label} 需要四个 0–1 的数字 [左, 上, 宽, 高]")
    left, top, width, height = value
    if left + width > 1.000001 or top + height > 1.000001 or width < 0.12 or height < 0.08:
        raise StudioError(f"{label} 区域太小或超出画布")
    return tuple(value)


def rgb(hex_color):
    return tuple(bytes.fromhex(hex_color))


def hex_rgb(color):
    return ''.join(f'{channel:02X}' for channel in color)


def get_color(value, label):
    if value is None:
        return None
    if not isinstance(value, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}", value):
        raise StudioError(f"{label} 需要六位 RGB 色值")
    return value.lstrip("#").upper()


def layout_typography(entry, name):
    values = {}
    for key in ("title_font", "body_font"):
        value = entry.get(key)
        if value is not None and (not isinstance(value, str) or not value.strip() or len(value) > 80
                                  or any(ord(char) < 32 for char in value)):
            raise StudioError(f"{name}.{key} 需要有效的字体名")
        values[key] = value.strip() if value else None
    for key, default, low, high in (("title_size", 40, 26, 84), ("body_size", 22, 16, 36), ("body_gap", 10, 0, 32)):
        value = entry.get(key, default)
        if type(value) is not int or not low <= value <= high:
            raise StudioError(f"{name}.{key} 需要 {low}–{high} 的整数")
        values[key] = value
    values["title_bold"] = entry.get("title_bold", True)
    if type(values["title_bold"]) is not bool:
        raise StudioError(f"{name}.title_bold 需要 true 或 false")
    values["body_alignment"] = entry.get("body_alignment")
    if values["body_alignment"] not in (None, "left", "center", "right"):
        raise StudioError(f"{name}.body_alignment 需要 left、center 或 right")
    values["role"] = entry.get("role", "content")
    if values["role"] not in ("cover", "content", "closing"):
        raise StudioError(f"{name}.role 需要 cover、content 或 closing")
    return values


def parse_layouts(data, sample_count, with_images=True):
    entries = data.get("layouts")
    if not isinstance(entries, list) or not 1 <= len(entries) <= 60:
        raise StudioError("layouts 必须包含 1–60 个版式")
    layouts = {}
    for entry in entries:
        if not isinstance(entry, dict):
            raise StudioError("版式必须是对象")
        name, sample = entry.get("name"), entry.get("sample")
        if not isinstance(name, str) or not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", name) or name in layouts:
            raise StudioError("版式 name 需要唯一的 1–40 位字母、数字、下划线或连字符")
        if type(sample) is not int or not 1 <= sample <= sample_count:
            raise StudioError(f"{name} 引用了不存在的模板样页 {sample}")
        title = rect(entry.get("title"), f"{name}.title")
        body = rect(entry.get("body"), f"{name}.body")
        image = rect(entry["image"], f"{name}.image") if entry.get("image") is not None else None
        regions = [title, body] + ([image] if image else [])
        if any(overlaps(first, second) for index, first in enumerate(regions) for second in regions[index + 1:]):
            raise StudioError(f"{name} 的标题、正文和配图区域不能重叠")
        alignment = entry.get("alignment", "left")
        if alignment not in ("left", "center", "right"):
            raise StudioError(f"{name}.alignment 需要 left、center 或 right")
        foreground = get_color(entry.get("foreground"), f"{name}.foreground")
        background = get_color(entry.get("background"), f"{name}.background")
        if foreground and background and contrast_ratio(rgb(foreground), rgb(background)) < 4.5:
            raise StudioError(f"{name} 的文字背景对比度小于 4.5:1")
        typography = layout_typography(entry, name)
        if with_images or image is None:
            layouts[name] = Layout(name, sample, title, body, image, alignment, foreground, background, **typography)
    if not layouts:
        raise StudioError("版式中没有可用于无图模式的选项")
    return layouts


def solid_background(source):
    for item in (source, getattr(source, "slide_layout", None)):
        if item is not None and item._element.cSld.bg is not None:
            return solid_rgb(item.background)
    layout = getattr(source, "slide_layout", source)
    return solid_rgb(layout.slide_master.background)


def text_style(shape):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            color = run_rgb(run)
            font = run.font.name
            if font or color is not None:
                return font, color
    return None, None


def display_style(shape, default_size, minimum, maximum):
    if shape is not None:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.text.strip() and run.font.size:
                    size = max(minimum, min(maximum, round(run.font.size.pt)))
                    return size, SOURCE_ALIGNMENT.get(paragraph.alignment), run.font.bold
    return default_size, None, None


def copy_element(element, source_part, target_part):
    copy = deepcopy(element)
    for node in copy.iter():
        for attribute in RELATIONSHIP_ATTRIBUTES:
            rid = node.get(attribute)
            if rid is None:
                continue
            rel = source_part.rels[rid]
            target = rel.target_ref if rel.is_external else rel.target_part
            node.set(attribute, target_part.relate_to(target, rel.reltype, rel.is_external))
    return copy


class Template:
    def __init__(self, path):
        self.deck = Presentation(path)
        self.samples = list(self.deck.slides) or [
            layout for master in self.deck.slide_masters for layout in master.slide_layouts
        ]
        self.width = int(self.deck.slide_width)
        self.height = int(self.deck.slide_height)
        self.originals = len(self.deck.slides)
        if not self.samples or self.width <= 0 or self.height <= 0:
            raise StudioError("模板需要有效画布和至少一个样页或母版版式")

    def _box(self, shape):
        values = (shape.left, shape.top, shape.width, shape.height)
        if any(value is None for value in values):
            return None
        return tuple(round(value / (self.width if index % 2 == 0 else self.height), 5)
                     for index, value in enumerate(values))

    def _source(self, index):
        return self.samples[index - 1]

    def _layout(self, index):
        source = self._source(index)
        return getattr(source, "slide_layout", source)

    def _elements(self, index):
        source = self._source(index)
        preferred_title = next((shape for shape in source.placeholders
                                if shape.placeholder_format.type in TITLE), None)
        text_shapes = [shape for shape in source.shapes
                       if not shape.name.startswith(KEEP_PREFIXES) and shape.has_text_frame and shape.text.strip()]
        text_shapes.sort(key=lambda shape: max((run.font.size.pt for paragraph in shape.text_frame.paragraphs
                                                for run in paragraph.runs if run.font.size), default=0), reverse=True)
        title = preferred_title if preferred_title is not None else next(iter(text_shapes), None)
        body = next((shape for shape in source.placeholders if shape.placeholder_format.type in BODY), None)
        if body is None:
            body = next((shape for shape in text_shapes if shape.shape_id != title.shape_id), None)
        picture = next((shape for shape in source.shapes if not shape.name.startswith(KEEP_PREFIXES) and (
            shape.shape_type == MSO_SHAPE_TYPE.PICTURE
            or (shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.PICTURE)
        )), None)
        return title, body, picture

    def info(self, limit=None):
        samples = []
        for index, source in enumerate(self.samples[:limit], 1):
            title, body, picture = self._elements(index)
            background = solid_background(source)
            font, foreground = text_style(title) if title is not None else (None, None)
            samples.append({
                "sample": index, "layout_name": self._layout(index).name,
                "title": self._box(title) if title is not None else None,
                "body": self._box(body) if body is not None else None,
                "image": self._box(picture) if picture is not None else None,
                "font": font, "background": hex_rgb(background) if background is not None else None,
                "foreground": hex_rgb(foreground) if foreground is not None else None,
            })
        return {"size_pt": [self.width / 12700, self.height / 12700],
                "sample_kind": "slide" if self.originals else "master_layout", "samples": samples}

    def default_layouts(self, with_images):
        layouts = {}
        for detail in self.info(30)["samples"]:
            index = detail["sample"]
            prefix = f"page-{index}"
            title = detail["title"]
            body = detail["body"]
            if title and title[2] >= 0.26 and title[3] >= 0.09:
                try:
                    title = rect(title, prefix)
                except StudioError:
                    title = DEFAULT_TITLE
            else:
                title = DEFAULT_TITLE
            if not body or body[2] < 0.25 or body[3] < 0.09:
                body = DEFAULT_BODY
            else:
                try:
                    body = rect(body, prefix)
                except StudioError:
                    body = DEFAULT_BODY
            if overlaps(title, body):
                title, body = DEFAULT_TITLE, DEFAULT_BODY
            source_title, source_body, _ = self._elements(index)
            title_size, alignment, bold = display_style(source_title, 40, 26, 84)
            body_size, body_alignment, _ = display_style(source_body, 22, 16, 36)
            style = dict(title_size=title_size, body_size=body_size, alignment=alignment or "left",
                         body_alignment=body_alignment, title_bold=bold if bold is not None else True)
            layouts[prefix] = Layout(prefix, index, title, body, **style)
            if with_images:
                image_name = prefix + "-image"
                image_box = detail["image"]
                if image_box:
                    try:
                        image_box = rect(image_box, image_name)
                    except StudioError:
                        image_box = None
                if image_box and not overlaps(image_box, title) and not overlaps(image_box, body):
                    layouts[image_name] = Layout(image_name, index, title, body, image_box, **style)
                else:
                    layouts[image_name] = Layout(image_name, index, DEFAULT_TITLE, SPLIT_BODY, DEFAULT_ART)
        return layouts

    def font_and_color(self, layout):
        source = self._source(layout.sample)
        title, body, _ = self._elements(layout.sample)
        title_font, title_color = text_style(title) if title is not None else (None, None)
        body_font, body_color = text_style(body) if body is not None else (None, None)
        background = rgb(layout.background) if layout.background else solid_background(source)
        requested = rgb(layout.foreground) if layout.foreground else None

        def readable(candidate):
            chosen = requested if requested is not None else candidate
            if background is None:
                return chosen if chosen is not None else (18, 25, 39)
            if chosen is not None and contrast_ratio(chosen, background) >= 4.5:
                return chosen
            return max(((0, 0, 0), (255, 255, 255)), key=lambda color: contrast_ratio(color, background))

        return (layout.title_font or title_font, layout.body_font or body_font or title_font,
                readable(title_color), readable(body_color))

    def photo_background(self, index):
        source = self._source(index)
        layout = self._layout(index)
        for item in (source, layout, layout.slide_master):
            background = item._element.cSld.bg
            if background is None:
                continue
            blip = background.find(f".//{qn('a:blip')}")
            if blip is None:
                return None
            rid = blip.get(qn("r:embed"))
            return item.part.related_part(rid).blob if rid else None
        return None

    def add_slide(self, layout):
        source = self._source(layout.sample)
        slide = self.deck.slides.add_slide(self._layout(layout.sample))
        for placeholder in list(slide.placeholders):
            element = placeholder._element
            element.getparent().remove(element)
        if self.originals:
            flag = source._element.get("showMasterSp")
            if flag is not None:
                slide._element.set("showMasterSp", flag)
            if not layout.background and not source.follow_master_background:
                slide._element.cSld.insert(0, copy_element(source._element.cSld.bg, source.part, slide.part))
            for shape in source.shapes:
                if shape.name.startswith(KEEP_PREFIXES) and shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    element = copy_element(shape._element, source.part, slide.part)
                    slide.shapes._spTree.insert_element_before(element, "p:extLst")
        return slide

    def remove_originals(self):
        slide_ids = self.deck.slides._sldIdLst
        for slide_id in list(slide_ids)[:self.originals]:
            self.deck.part.drop_rel(slide_id.rId)
            slide_ids.remove(slide_id)
