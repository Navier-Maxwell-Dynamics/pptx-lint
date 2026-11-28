# 第三方与来源说明

## 代码

本仓库 `pptx_lint/tools/` 下的脚本为原创，基于 `python-pptx`（MIT）与 `Pillow`（HPND）。
本仓库不包含 Office 宏。离线生成与静态检查在本机完成。在线生成会向所选服务发送写作要求、配图提示或参考截图。自动导出 PPTX 样页及部分渲染检查可使用 Windows PowerPoint COM。

## 方法与参数

- 转场/动画的 EntryEffect 数值（Fade 1793、Morph 3954、Wipe 21、Zoom 22、Ken Burns 23）为本机 PowerPoint 实测所得，写在 `docs/PPT动画转场_实测能力与铁律.md`。
- 商用模板的**版式语汇与参数**（页型分类、字号区间、留白比例）是观察总结，模板文件本身未随仓库分发，也不分发其图片、字体与母版素材。
- 若你在自己项目里使用受版权保护的模板，请遵守该模板的授权条款。

## 数据

仓库不含任何真实汇报文件、企业或学校内部资料、个人照片与姓名。
`examples/demo.pptx` 由 `examples/make_demo.py` 现场生成，内容为占位文字。
`examples/studio-template.pptx` 由 `examples/make_studio_template.py` 生成，示例方案为虚构场景。`assets/studio-cover.jpg` 由图像生成模型创作，`assets/studio-preview.png` 由示例成稿渲染得到。
`assets/sottovoce-*.jpg` 为生成式背景图，`assets/sottovoce-preview.png` 由 `examples/sottovoce-demo.pptx` 在 PowerPoint 渲染得到。示例引用本机的 Noto Serif SC 和等线字体，仓库只分发背景图与演示文件。

## 引用

如果这些检查项对你有帮助，引用本仓库即可；文档采用 CC BY 4.0，转载保留出处。

## 许可说明（给人看的版本）

本仓库代码与文档统一采用 **MIT**：

- 可以随便用、随便改、商用也行；
- 只有一个条件：保留版权声明（LICENSE 里的那段）；
- 不提供担保——用坏了不负责。

之所以不用 GPL：GPL 要求你把改动也开源，很多人会因此不敢用。MIT 对使用者最省事。
