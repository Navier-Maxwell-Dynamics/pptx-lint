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

## 许可证与署名

- 当前 Sottovoce 软件按 [GNU Affero General Public License v3.0 only（AGPL-3.0-only）](LICENSE) 发布。
- 此前按 MIT 发布的版本继续沿用原授权。复制或分发其中的 MIT 代码时，保留 [原版权与许可声明](LICENSES/legacy-MIT.txt)。
- 仓库文档继续以 [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) 提供，转载或改编时保留署名并标明改动。
