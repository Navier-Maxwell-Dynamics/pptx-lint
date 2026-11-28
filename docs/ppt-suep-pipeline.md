# PPT 流水线：用上电官方模板做成品（实测可用）

> 适用场景：**用户要求“照学校模板做 PPT”**（答辩、课程汇报、社团展示）。
> 核心原则：**不重画、不改母版，只换文字和图片**——模板的配色、字体、装饰形状全部沿用。
> 首次验证：2026-11-08，分布式能源课设答辩 PPT（15 页），一次成型。

---

## 一、开工前先定三件事

| 要素 | 怎么定 | 依据 |
|---|---|---|
| **选哪套模板** | 按题材查 [ppt-template-suep2026.md](ppt-template-suep2026.md) 第九节的对照表 | 答辩优先模板8（紫）；课程汇报模板3（青） |
| **页数** | 课程汇报 12–16 页；每部分 2–5 页正文 | 少于 10 页讲不清，多于 20 页超时 |
| **每页版式** | 用模板**已有**版式，禁止自创 | 自创必然破坏“复刻” |

## 二、六步流程

### 第 1 步：复制模板，得到工作副本（绝不改原文件）

```powershell
Copy-Item 'D:\BaiduNetdiskDownload\2026ppt\上海电力大学2026PPT模板8.pptx' $work -Force
```

### 第 2 步：用 PowerPoint COM 复制/重排页面

**不要用 python-pptx 复制幻灯片**（见坑 2）。COM 的 `Slide.Duplicate()` 最可靠。

```powershell
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($work, $false, $false, $false)
$orig = @(); for($i=1; $i -le 12; $i++){ $orig += $pres.Slides.Item($i).SlideID }
# Duplicate() 把副本插在【原页之后】，不是末尾！
$pres.Slides.Item(3).Duplicate() | Out-Null; $d3a = $pres.Slides.Item(4).SlideID
# 按目标顺序做选择排序（SlideID 是稳定标识）
$target = @($orig[0],$orig[1],$orig[2],$d3a,...)
for($pos=0; $pos -lt $target.Count; $pos++){
  $cur = 0
  for($j=1; $j -le $pres.Slides.Count; $j++){ if($pres.Slides.Item($j).SlideID -eq $target[$pos]){ $cur=$j; break } }
  if($cur -ne ($pos+1)){ $pres.Slides.Item($cur).MoveTo($pos+1) }
}
$pres.Save(); $pres.Close(); $app.Quit()
```

> 只复制**无图片**的页（章节页、纯文字内容页）。有图片的页复制后 rId 会错。

### 第 3 步：python-pptx 填字换图

```python
def setp(shp, text, idx=0):          # 保留原格式，只换文字
    p = shp.text_frame.paragraphs[idx]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)

def rep_pic(slide, shp, img, box=None):   # 等比缩放居中替换
    from PIL import Image
    iw, ih = Image.open(img).size
    L, T, bw, bh = box or (shp.left, shp.top, shp.width, shp.height)
    s = min(bw/iw, bh/ih)
    w, h = int(iw*s), int(ih*s)
    old = shp._element
    new = slide.shapes.add_picture(img, L+(bw-w)//2, T+(bh-h)//2, w, h)
    old.getparent().replace(old, new._element)

def delsh(slide, i):                 # 删形状（删署名栏等）
    el = list(slide.shapes)[i]._element
    el.getparent().remove(el)
```

**注意**：删除形状会让后面索引前移 —— **先删大索引，且把删除放到该页所有 setp 之后**（本次就踩过 `IndexError`）。

### 第 4 步：matplotlib 出图，配色取模板主色

| 模板 | 主色 | 辅色 |
|---|---|---|
| 模板 8（紫） | `#7E36B6`（旧记 `#6E2A9C`，已实测更正） | `#7030A0` / `#A76DD3` / `#8B3FB8` |
| 模板 1（深红） | `#9B0000` | — |
| 模板 2（砖红） | `#AB3D31` | `#A23324` / `#A83C3C` |
| 模板 3（青） | `#006E6D`（待精确复核） | `#4E9E9C` / `#A8CFCD` |

> 以上数值来自 `skills\template_index.json`（对 8 套模板的形状填充色做统计），
> 比"从渲染图取色"更稳；需要时用 `tools\template_index.py` 重新生成。

**取色方法**：导出该模板封面 PNG → `PIL` 缩到 120×120 → `Counter` 取众数色。
⚠️ **别按文件名序号猜**（曾把覆盖图存成 `cover8.png`，实际是"PPT模板3"，导致 7 张图返工）——**按全名取，或用 template_index.json**。

尺寸：**图尺寸 = 目标框尺寸**（3.89×3.32 in → `figsize=(3.89,3.32)`），这样插入是 1:1，字号所见即所得。
饼图/环图用 `subplots_adjust(bottom=0.26)` 给图例留白，否则图例会压在环上。

### 第 5 步：导出 PNG 逐页核对（必做）

```powershell
$pres = $app.Presentations.Open($pptx, $true, $false, $false)
$i=1; foreach($s in $pres.Slides){ $s.Export("...\p$i.png",'PNG',1600,900); $i++ }
```

**逐页看四样**：文字是否溢出、图片是否被装饰形状遮挡、图表配色是否统一、有没有残留占位文字（“您的正文已经简明扼要…”）。

### 第 6 步：清文档属性（对外交付必做）

PPT 的「最后修改者」字段常残留 **作者邮箱/QQ/账号**，右键属性就能看到。

```python
prs.core_properties.author = ''
prs.core_properties.last_modified_by = 'S'
prs.core_properties.title = '<标题>'
prs.core_properties.comments = ''
# 再解包 ZIP 删掉 docProps/thumbnail.jpeg 与 docProps/custom.xml，重写 core.xml
```

脚本可直接复用：`作业\分布式能源课设\scrub_metadata.py`

---

## 三、三个坑（都会让人白干一版）

| # | 坑 | 现象 | 正解 |
|---|---|---|---|
| 1 | `Slide.Duplicate()` 插在原页**之后** | 重排后页序全乱 | 用 `SlideID` 记身份，做选择排序 |
| 2 | python-pptx 手工 `deepcopy` 幻灯片 | 保存成功但 **PowerPoint 打不开**（图片 rId 断裂） | 复制页只用 COM；python-pptx 只改内容 |
| 3 | 主色取错文件 | 7 张图表颜色与模板冲突，全部返工 | 按**文件名全名**取封面，或直接看渲染图取色 |

附加坑：
- 目标框被模板的装饰形状（自由曲线卡片）遮挡 → 图片要按**可见区域**给 box，不能按原 shape 宽度
- 删除 4 个形状时要删 **6 个**（标签+值+空胶囊底板），否则留下空色块

## 三点五、交付前必跑官方校验（能抓出致命错）

`powershell
$env:PYTHONUTF8='1'
python docs\pptx-official\scripts\office\validate.py 成品.pptx
`

**实测价值**：本次清元数据时删了 docProps/custom.xml 却漏删 _rels/.rels 里的引用，PowerPoint 能打开、肉眼无异常，
但校验器报 **「Broken reference … will cause the document to appear corrupt」**。
→ 交付前必须让它输出 All validations PASSED!；不合格用 skills\fix_broken_rels.py 修。

## 四、交付前自查

- [ ] 页数与目录的 PART 数量一致
- [ ] 每个 PART 都有章节页
- [ ] 所有占位文字已替换（搜「您的正文」「单击添加」「请添加」）
- [ ] 图表颜色 = 模板主色系
- [ ] 无文字溢出、无遮挡
- [ ] 文档属性已清（作者/最后修改者/缩略图）
- [ ] 预览 PNG 已导出并亲眼看过

## 五、可复用产物

| 文件 | 作用 |
|---|---|
| `作业\分布式能源课设\make_charts.py` | matplotlib 出图模板（配色/尺寸/图例留白） |
| `作业\分布式能源课设\fill_ppt.py` | 填字换图/删形状的主脚本（按 slide+shape 索引映射） |
| `作业\分布式能源课设\scrub_metadata.py` | 清文档属性 + 缩略图 |

---

## 六、一句话记法

> **复制模板 → COM 复制重排页 → python-pptx 只换字图 → matplotlib 对齐主色 → 导出逐页看 → 清属性。**

