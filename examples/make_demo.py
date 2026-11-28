# -*- coding: utf-8 -*-
"""生成一个 12 页的演示稿，故意带上常见硬伤，用来试跑检查工具。"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

OUT = os.path.join(os.path.dirname(__file__), 'demo.pptx')
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

TITLES = ['项目介绍', '研究背景', '研究方法', '实验设置', '数据集说明',
          '实验结果', '消融实验', '对比分析', '结论', '下一步工作',
          '致谢', '附录']

for i, t in enumerate(TITLES, 1):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(0.9), Inches(0.5), Inches(11.5), Inches(0.8))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run(); r.text = t
    r.font.size = Pt(28); r.font.bold = True
    r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    body = s.shapes.add_textbox(Inches(0.9), Inches(1.6), Inches(11.5), Inches(4.5))
    tf = body.text_frame; tf.word_wrap = True
    for k in range(3):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.text = f'第 {i} 页占位正文第 {k+1} 条，用来测试字数、字号、留白与对齐检查。'
        for r in p.runs:
            r.font.size = Pt(16)

prs.save(OUT)
print('saved', OUT)
