# pptx-lint

[![CI](https://github.com/Navier-Maxwell-Dynamics/pptx-lint/actions/workflows/ci.yml/badge.svg)](https://github.com/Navier-Maxwell-Dynamics/pptx-lint/actions/workflows/ci.yml)
[![MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/)

用自己的模板和提示词生成可编辑的 PowerPoint，交付前自动检查版面。传入 `.pptx` 样页或截图，由视觉模型规划图文区域、文字模型按受众和目标撰稿、图像模型按页面构图配图。文案、识图和生图可以分别选模型，也可以完全离线使用已有文稿和图片。

![示例成稿封面，左侧是可编辑的校招试点提案标题，右侧为生成的配图](assets/studio-preview.png)

[示例模板](examples/studio-template.pptx) · [可编辑成稿](examples/studio-output.pptx) · [接入与模板说明](docs/studio.md)

## 一分钟试跑

需要 Python 3.10+。下面的离线示例使用仓库自带的模板、文案和配图，无需 API 密钥或 PowerPoint。

```bash
git clone https://github.com/Navier-Maxwell-Dynamics/pptx-lint.git
cd pptx-lint
python -m pip install .
pptx-lint build --template examples/studio-template.pptx --plan examples/studio-plan.json --image 1=assets/studio-cover.jpg --slides 3 --output my-deck.pptx
pptx-lint check my-deck.pptx
```

把同一模板用于[宿舍用电试点](examples/studio-alternate.json)时，改用该方案并省略 `--image`，可生成主题、正文和行动建议都不同的成稿。

## 用提示词生成

在环境变量 `PPTX_API_KEY` 中设置服务密钥，用 `--base-url` 指定 OpenAI 兼容端点，并把 `--model` 的值替换为服务商提供的模型名。只配置文案模型时，软件直接读取 PPTX 的尺寸、样页和候选区域。

```bash
pptx-lint build --template examples/studio-template.pptx --prompt "为招聘团队写一份三页校招流程试点提案，说明要记录什么、为什么先选一条岗位线、谁负责复盘。不要虚构数据。" --model YOUR_TEXT_MODEL --slides 3 --save-plan review.json --output proposal.pptx
```

| 需要 | 怎么做 |
|---|---|
| 看图规划版式 | 用 `--template reference.png --vision-model YOUR_VISION_MODEL`。PPTX 可以搭配 `--reference` 提供渲染图，Windows 也可自动渲染。 |
| 按页面生成插图 | 加 `--image-model YOUR_IMAGE_MODEL`。图片单独嵌入，标题和正文可编辑。 |
| 接其他接口或本地模型 | 用 `--writer-command` 提供命令适配器，约定见[接入说明](docs/studio.md#自定义文案适配器)。 |
| 人审后复用 | 用 `--save-plan` 保存文字与版式，修改后用 `--plan` 重跑。配图可以用 `--image 页码=图片路径` 替换。 |

文案规则来自本仓库的[叙事规范](docs/ppt-narrative.md)和[设计规范](docs/ppt-design.md)。模型按提示词写作。程序校验页数、长度、版式、重复内容和占位词，草稿未通过时会带着问题请模型重写。上线前仍需核对事实和最终渲染。

## 检查现有 PPTX

`pptx-lint check deck.pptx` 运行静态体检。检查通过返回 `0`，发现问题返回 `1`，输入或生成失败返回 `2`。生成时若发现静态问题，仍会保存可供修改的 PPTX 并返回 `1`。

| 工具 | 用途 |
|---|---|
| `ppt_qc.py` | 估算溢出，检查越界、图片遮挡和占位文字 |
| `ppt_score.py` | 评分，包括字号层级、留白、颜色、对齐和页脚 |
| `ppt_audit.py` / `ppt_titles.py` | 检查信息密度、叙事结构与结论标题 |
| `ppt_variety.py` / `pptx_footer.py` | 检查重复或空洞页，处理页脚与页码 |
| `ppt_contrast.py` | 渲染后检查文字对比度，需要 Windows PowerPoint |
| `ppt_retitle.py` | 批量改写已有演示文稿的标题 |

原脚本位于 `pptx_lint/tools/`。历史槽位工具 `ppt_plan.py` 和 `ppt_fill.py` 依赖未随仓库分发的辅助文件和模板，可阅读[槽位填充说明](docs/PPT自动填充.md)了解原方法。常规生成使用本页的 `pptx-lint build`。

## 本地测试

```bash
python -m unittest discover -s tests -v
python pptx_lint/tools/test_ppt_tools.py
```

相关资料见[标题句式](docs/ppt-title-patterns.md)、[五条铁律](docs/PPT五条铁律_最高命令.md)、[视觉手法库](docs/PPT高级感_手法库与关键词.md)、[转场与动画参数](docs/PPT动画转场_实测能力与铁律.md)和[历史制作流程](docs/ppt-generation.md)。许可见 [MIT](LICENSE)，素材来源见 [NOTICE](NOTICE.md)。
