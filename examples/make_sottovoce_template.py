from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

from pptx_lint.backgrounds import Backdrop, embed_background
from pptx_lint.providers import image_bytes, load_object
from pptx_lint.studio import add_text
from pptx_lint.template import parse_layouts, rgb


EXAMPLES = Path(__file__).resolve().parent
ASSETS = EXAMPLES.parent / "assets"


def make_template(output):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13 + 1 / 3), Inches(7.5)
    canvas = (deck.slide_width, deck.slide_height)
    layouts = parse_layouts(load_object(EXAMPLES / "sottovoce-demo.json"), 3)

    def position(rect):
        return tuple(round(value * canvas[index % 2]) for index, value in enumerate(rect))

    for layout, artwork, (title, subtitle) in zip(
        layouts.values(), ("cover", "paper", "finale"),
        (("演示主题", "副标题"), ("本页的主要发现", "支撑信息"), ("需要决定的事", "负责人或下一步")),
    ):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        backdrop = Backdrop(image_bytes(ASSETS / f"sottovoce-{artwork}.jpg")[0], canvas)
        embed_background(slide, backdrop.image)
        foreground = rgb(layout.foreground)
        add_text(slide, position(layout.title), [title], layout.title_size, layout.title_font, foreground,
                 layout.alignment, heading=True, bold=layout.title_bold)
        add_text(slide, position(layout.body), [subtitle], layout.body_size, layout.body_font, foreground,
                 layout.body_alignment or layout.alignment)
    deck.save(output)


if __name__ == "__main__":
    make_template(EXAMPLES / "sottovoce-template.pptx")
