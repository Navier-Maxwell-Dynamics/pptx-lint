# pptx-lint

一套面向中文汇报 PPT 的**质量检查与自动排布**工具，来自实际做汇报被反复打回后沉淀下来的规则与脚本。

> 名字叫 lint，实际不只查错：也能按页型排布（`ppt_plan.py` / `ppt_fill.py`）。

解决的不是"怎么做出好看的 PPT"（这靠审美），而是**做出来的 PPT 有哪些硬伤能被自动查出来**：字号层级、留白率、对比度、文字溢出、图片被遮挡、空洞页、标题是否写成结论、页脚层级、隐私信息。

## 能查什么

| 工具 | 查什么 | 判据 |
|---|---|---|
| `ppt_score.py` | 综合评分 | 字号级差 ≥2 倍、颜色 ≤5、单页字数 ≤120、留白 ≥30%、对比度 ≥4.5:1、图文分布、对齐偏差、页脚层级 |
| `ppt_qc.py` | 体检：溢出、越界、图片被遮挡、空文本框 | 无溢出无越界 |
| `ppt_audit.py` | 叙事结构：标题是否结论、信息过载、缺"下一步"、字体数量 | 通过 |
| `ppt_contrast.py` | 文字/背景对比度 | 最差 10% ≥ 4.5:1 |
| `ppt_variety.py` | 版面多样性、空洞页 | 空洞页 0 |
| `ppt_titles.py` | 标题模式检查（名词标题 → 结论标题） | 违规 0 |
| `pptx_footer.py` | 页脚与页码一致性 | 内容页 ≥80% |

## 能做什么

| 工具 | 作用 |
|---|---|
| `ppt_plan.py` | 按页型把大纲转成版式计划（图文/表格/看板/流程/章节） |
| `ppt_fill.py` | 按计划填充文字与图片（支持模板 8 全量、模板 3 部分） |
| `ppt_retitle.py` | 批量把栏目式标题改成结论式标题 |

## 安装

```bash
pip install python-pptx pillow
git clone https://github.com/<owner>/pptx-lint.git
cd pptx-lint
```

需要 Python 3.10+。不依赖 Office 或 PowerShell；纯 python-pptx 解析。

## 用法

```bash
python pptx_lint/tools/ppt_score.py 你的.pptx
python pptx_lint/tools/ppt_qc.py 你的.pptx
python pptx_lint/tools/pt_audit.py 你的.pptx      # 实际文件名 ppt_audit.py
python pptx_lint/tools/ppt_contrast.py 你的.pptx
python pptx_lint/tools/ppt_variety.py 你的.pptx
```

一次跑全部（依次执行并汇总）：

```bash
python pptx_lint/tools/test_ppt_tools.py
```

## 示例

```bash
python examples/make_demo.py        # 生成 examples/demo.pptx（12 页，含常见硬伤）
python pptx_lint/tools/ppt_qc.py examples/demo.pptx
```

## 文档

`docs/` 下是配套的方法论文档，按需读：

- `ppt-generation.md` 从零到成稿的流程
- `ppt-design.md` 版式与视觉规则
- `ppt-narrative.md` 叙事结构（标题即结论）
- `PPT五条铁律_最高命令.md` 五条硬要求
- `PPT高级感_手法库与关键词.md` 手法清单
- `PPT动画转场_实测能力与铁律.md` 转场与动画实测参数
- `ppt-title-patterns.md` 标题句式
- `ppt-suep-pipeline.md` 学校模板的六步流水线
- `ppt-template-suep2026.md`、`模板版式索引.md` 模板结构说明

> 文档里提到的具体模板**不在本仓库**：那批模板是购买的商用素材，不随仓库分发。仓库只提供方法、参数与脚本。

## 适用范围与限制

- 解析基于 python-pptx，**不做渲染**。文字是否真的溢出、图片是否真的挡住字，最终仍要导图目视。
- 组合形状（group）内部的元素不逐个检查。
- 中文字体名以你本机安装为准；文档里出现"思源宋体 CN Heavy"这类未安装字体时，脚本不会报错，但渲染会回退。

## 许可

全仓库 MIT：随便用、随便改、商用也行，保留版权声明即可（详见 `NOTICE.md`）。

## 来源

规则来自真实的汇报返工记录：被评委打回、被用户打回的每一处硬伤，都写成了检查项。工具的第一目标是**在交付前把能自动判定的错误拦住**，而不是替人做审美判断。
