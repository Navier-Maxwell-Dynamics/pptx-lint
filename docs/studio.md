# 模板与模型接入

## 把模板交给工具

- **PPTX 样页。** `pptx-lint inspect template.pptx` 显示画布、样页编号、候选图片区域以及可读取的字体和颜色。生成时可复用样页，继承母版及适用的版式和背景。放在单页上的装饰性自选图形可在 PowerPoint 选择窗格中改名为 `pptx-lint:keep 名称`，生成时会复制。原页上的其余文字、图片、图表和动画按参考处理，输出使用新编排的内容。原模板文件保持原样。
- **PPTX 和截图。** 给 `--vision-model` 时，跨平台可用一个或多个 `--reference slide.png`，依次对应 PPTX 的前几张样页。Windows 安装 PowerPoint 后，可用 `python -m pip install '.[powerpoint]'` 安装导出支持。此时省略 `--reference` 会自动渲染前四张样页供模型分析。
- **纯截图模板。** 重复 `--template screenshot.png` 可传多张同画布比例的截图，并用 `--vision-model` 读取构图、颜色和对齐。只根据布局规范重建可编辑对象。样图中的文字、标志和图表不会自动转录。可用 `--layout-map` 传入人工标注过的版式，无需视觉服务。

自动取样不合适时，可移动区域或调整颜色。导出的方案 JSON 内同时包含 `layouts` 和 `slides`，可参考[示例方案](../examples/studio-plan.json)。每个版式使用唯一 `name`、从 `1` 开始的 `sample`，以及 `title`、`body` 和可选 `image` 四元组，单位为画布比例 `[左, 上, 宽, 高]`。还可给出 `alignment`（`left`、`center`、`right`）和六位色值 `foreground`、`background`。文字与图片区域需要彼此分开。

## 用不同提示词控制内容

写清受众、目的、事实材料、希望采取的行动和语言，例如招聘试点要写候选人流失与负责人，用电试点要写设备功率与时段。长材料可以保存为 UTF-8 文件，并用 `--prompt-file` 输入。每页建议一条主张，配 1–4 条支撑文字。未提供事实时，提示模型以建议或待验证的假设撰写。程序会检查可量化的格式问题，模型生成的事实和措辞需要人工复核。

## 选模型

| 环节 | 配置 | 接口 |
|---|---|---|
| 文案 | `--model` 或 `PPTX_TEXT_MODEL` | OpenAI 兼容 `POST /chat/completions`，返回 JSON 文本 |
| 识图 | `--vision-model` 或 `PPTX_VISION_MODEL` | 同端点，模型需接收内嵌图片 `image_url` |
| 生图 | `--image-model` 或 `PPTX_IMAGE_MODEL` | OpenAI 兼容 `POST /images/generations`，返回 `b64_json` 或 HTTP(S) 图片地址 |

文本、视觉的端点由 `--base-url` 或 `PPTX_BASE_URL` 指定，默认 `https://api.openai.com/v1`。密钥从 `PPTX_API_KEY` 或 `OPENAI_API_KEY` 读取，本地免密服务可留空。图像服务可另用 `--image-base-url` 或 `PPTX_IMAGE_BASE_URL`，并设置 `PPTX_IMAGE_API_KEY`。使用独立生图端点时，配置该端点自己的密钥。尺寸参数为 `1024x1024`、`1536x1024` 或 `1024x1536`，由页面配图区的形状决定。模型名称与参数支持以实际服务为准。

在线运行会向所选服务发送相关的写作要求、截图或配图提示。纯离线模式用 `--plan`、模板和本地配图，可在仓库示例中直接验证。若环境变量预设了模型，也可以传 `--vision-model "" --image-model ""` 关闭对应步骤。`--save-plan` 记录文案、版式和配图提示。使用 `--image` 提供原图可离线复用，使用生图模型重跑时可能得到不同图片。

### 自定义文案适配器

`--writer-command` 接收 JSON 字符串数组，例如 `'["python", "my_writer.py"]'`。这里的单引号是 Bash 的参数引号，命令本身由程序按数组启动。

适配器通过 UTF-8 标准输入接收 `{"messages": [...]}`。把消息交给任意可调用的模型或工作流，然后在标准输出返回 `{"slides": [...]}`。每个页面含 `layout`、`title`、`bullets`，有生成图时另加 `image_prompt`。校验失败时追加带错误原因的重试消息，最多请求三次。诊断信息写到标准错误。适配器只在你显式指定时执行。

## 输出检查

生成后会运行仓库的静态体检，包括潜在文字溢出、越界、遮挡和占位词。多数母版对象保留在原母版中，复杂背景、字体替换和图形定位仍以 PowerPoint 的实际渲染为准。发布前可用 PowerPoint 打开并检查各页面，Windows 上也可用 `ppt_qc.py --png` 导图。详细评审规则见[字号与留白](ppt-design.md)和[叙事结构](ppt-narrative.md)。
