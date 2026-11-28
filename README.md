# pptx-lint

[![ci](https://github.com/sea341/pptx-lint/actions/workflows/ci.yml/badge.svg)](https://github.com/sea341/pptx-lint/actions/workflows/ci.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![python](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/)

中文汇报 PPT 的质检工具：一条命令查出字号、留白、对比度、文字溢出、图片遮挡、空洞页、标题写法、页脚缺失这些问题，并给出具体页码与位置。

> 名字叫 lint，实际不只查错：也能按页型排布（`ppt_plan.py` / `ppt_fill.py`）。

## 为什么会有这个仓库

做汇报的人常遇到同一种返工：内容写完了，交上去被打回，理由是"这页太空""标题不像结论""字挤在一起了""页码呢"。这些意见都对，但做的人当场看不出来——因为写的时候注意力在内容上，不在版面上。

评审看的是另一套东西：这一页想让评委记住什么、字够不够大、图和字有没有打架、翻到第 9 页还知不知道自己在第几章。这些判断里，有一半是可以量化的，不该靠人一遍遍目视。

这个仓库把可量化的那半做成脚本。跑完输出一份清单：哪一页留白超标、哪一页字数超了、哪一页标题是栏目名而不是结论、哪一页图片挡住了文字、全篇对比度最差的 10% 是多少。拿到清单后，人只需要处理真正需要判断的部分：叙事顺序、版式气质、内容取舍。

规则不是拍脑袋写的。每一条都对应一次真实的返工：被评委打回的、被合作方打回的、自己回头看觉得丢人的。写进检查项之后，同样的错不会犯第二次。

## 和"生成式"工具的分工

市面上多数工具解决"从大纲直接出稿"，效果取决于模板质量；出了问题只知道不好看，不知道哪一页、哪一处出了错。

这里的思路反过来：先假定稿子已经做出来了，把能测的问题逐条指出来，人再决定改哪里。两者可以连起来用——先用生成式工具出初稿，再用这套脚本兜底，最后人改叙事和气质。

## 适合谁

- 学生：课程汇报、课程设计、答辩、党团材料
- 单位内：项目汇报、评审材料、年中总结
- 团队：把检查挂进 CI 或 pre-commit，每次提交自动跑一遍，挡住"这页空了""页码漏了"这类低级错误

## 退出码

除 `ppt_score.py` 外，其余脚本在发现问题时返回非 0，可直接用于 CI：

```bash
python pptx_lint/tools/ppt_qc.py deck.pptx || echo "有硬伤，别交"
```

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
- `PPT自动填充.md` 用槽位表把内容填进模板

> 文档里提到的具体模板**不在本仓库**：那批模板是购买的商用素材，不随仓库分发。仓库只提供方法、参数与脚本。

## 适用范围与限制

- 解析基于 python-pptx，**不做渲染**。文字是否真的溢出、图片是否真的挡住字，最终仍要导图目视。
- 组合形状（group）内部的元素不逐个检查。
- `ppt_contrast.py` 需要 **Windows + 已安装 PowerPoint**：它调用 COM 把每页导出 PNG，再按文字框坐标取样算对比度。Linux/macOS 上没有替代实现，CI 里不跑它。

- 中文字体名以你本机安装为准；文档里出现"思源宋体 CN Heavy"这类未安装字体时，脚本不会报错，但渲染会回退。

## 许可

全仓库 MIT：随便用、随便改、商用也行，保留版权声明即可（详见 `NOTICE.md`）。

## 来源

规则来自真实的汇报返工记录：被评委打回、被用户打回的每一处硬伤，都写成了检查项。工具的第一目标是**在交付前把能自动判定的错误拦住**，而不是替人做审美判断。
