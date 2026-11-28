from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt


def make_template(output):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    for background, foreground, accent in (("101A30", "F3F6FC", "4A87FF"),
                                            ("F3F6FC", "101A30", "2563EB"),
                                            ("101A30", "F3F6FC", "4A87FF")):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(background)
        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.93), Inches(0.56), Inches(0.64), Inches(0.052))
        rule.name = "pptx-lint:keep accent"
        rule.fill.solid()
        rule.fill.fore_color.rgb = RGBColor.from_string(accent)
        rule.line.fill.background()
        for top, height, size, text in [(0.86, 1.55, 40, "演示文稿主题"), (2.84, 3.6, 22, "本页论点的支撑信息")]:
            shape = slide.shapes.add_textbox(Inches(0.93), Inches(top), Inches(10.8), Inches(height))
            run = shape.text_frame.paragraphs[0].add_run()
            run.text = text
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(size)
            run.font.color.rgb = RGBColor.from_string(foreground)
    deck.save(output)


if __name__ == "__main__":
    make_template(Path(__file__).with_name("studio-template.pptx"))
