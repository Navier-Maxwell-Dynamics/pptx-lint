# PPT 自动填充：写 deck.json → 一键出可编辑 PPT

> 目标：内容与版面分离。你只写"每页放什么"，版式、配色、字体由你选定的模板保证。
> 产出是真·可编辑 .pptx，不是图片拼贴。

## 一、三步用法

```bash
python pptx_lint/tools/ppt_plan.py --pages 15 --need 目录页,章节页,谢谢页   # 1. 出骨架
# 2. 编辑 deck.json（填标题/条目/图片）
python pptx_lint/tools/ppt_fill.py deck.json                              # 3. 生成
```

生成时做四件事：填字换图 → 清模板占位文字 → 删掉没用到的模板页 → 清文档属性并复验包结构。

## 二、deck.json 字段

| 字段 | 类型 | 说明 |
|---|---|---|
| `template` / `output` | 路径 | 模板文件、成品路径 |
| `slides[].use` | int | 用模板第几页（1 基） |
| `slides[].role` | str | `cover` / `toc` / `section` / `content` / `thanks` |
| `title` `subtitle` `meta` `part` `body` `lead` `caption` | str | 标量槽位 |
| `note` | obj | `{heading, body}` 说明卡 |
| `items[]` | list | 每条可以是 `{label, heading, body, title, part}` |
| `pics[]` | 路径数组 | 替换该页的图片位 |
| `pic_boxes[]` | `[[L,T,W,H]]` 英寸 | 精确指定图片位置（不写则用原位） |
| `slots` | obj | 覆盖槽位表（一般不需要） |

最小示例：

```json
{"use": 4, "role": "content", "title": "项目背景与规模",
 "items": [{"label":"01","heading":"研究对象","body":"某商业综合体"}],
 "note": {"heading":"条件说明","body":"冬季仅需生活热水"},
 "caption": "图：三类负荷年总量对比",
 "pics": ["load_total.png"],
 "pic_boxes": [[5.85, 1.95, 2.75, 2.9]]}
```

## 三、支持范围

自动填充依赖"槽位表"：每个模板的每一页，要有人标出哪个形状是标题、哪个是正文、哪个是图片位。

- 有槽位表的模板：整页可用。
- 没有的：脚本跳过该页并告警，不会瞎填。
- 新增一套模板，标注约 10 分钟/页。

## 四、为什么需要槽位表

模板里的文本框不是线性的。同一页可能同时有：32pt 标题、20pt 小标题、14pt 正文、序号、说明卡、图注、图片位。

只靠"按字号排序"猜，会把说明卡认成第二个条目（实测踩过）。所以：

- `template_slots.json` 存每页每槽位的叶子索引；
- 索引来自 `shapes_flat.py`：递归展开组合 + 坐标变换（组合内子形状的 left/top 是相对坐标，要换算成画布绝对坐标）。

## 五、给新模板加标注

```bash
python pptx_lint/tools/annotate.py "your-template.pptx" --page 4 --out inv.txt
# 按清单把槽位写进 template_slots.json
python pptx_lint/tools/ppt_fill.py deck.json --dry-run   # 看映射日志，确认后再正式生成
```

也可以先跑 `auto_slots.py` 自动推断（实测约六成命中），再人工校正。

## 六、已知限制

| 限制 | 影响 | 现状 |
|---|---|---|
| 槽位表需人工标注 | 新模板不能开箱即用 | auto_slots 可给初稿 |
| 图片位多时需 `pic_boxes` 校准 | 图可能被说明卡压住 | 已支持精确指定 |
| 文字过长会换行/溢出 | 标题太长会折行 | 控制字数，或改 `pic_boxes` 让位 |
| 模板缺字体时会变宋体 | 换机/投影失真 | `checks` 会报 `font-missing` |
| 组合池化仅支持文本与图片替换 | 不支持改组合内布局 | 需要时用 PowerPoint 手工调 |
