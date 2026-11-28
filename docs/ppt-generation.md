# 技能：用 PowerPoint COM 生成 PPT

> 实测环境：PowerPoint 2016+ / Office16，本机验证通过
> 配套脚本：`.\接单作品集\make_samples_v4.ps1`（可跑，产出 2 份 6 页成品）

---

## 一、准备工作

```powershell
Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 2
Invoke-Expression ([System.IO.File]::ReadAllText('.\接单作品集\make_samples_v4.ps1'))
```

**必须先清理残留 POWERPNT 进程**，否则 COM 连接会挂。

---

## 二、核心坑位（全部实测踩过）

### 1. 画布尺寸：**780 × 540 pt**，不是 960 × 540

| 项目 | 实测值 |
|---|---|
| `SlideSize = 3`（16:9）后的实际尺寸 | **780 × 540 pt** |
| 错误假设 960 的后果 | 右侧内容全部溢出画面 |
| 正确做法 | **写死 780×540**，或设完 SlideSize 后读 `PageSetup.SlideWidth` |

```powershell
$deckW = 780.0
$deckH = 540.0
```

### 2. 对齐枚举从 1 开始

```powershell
# 错误：$tr.ParagraphFormat.Alignment = 0   → 报"指定的值超出了范围"
# 正确：
#   1 = 左对齐  2 = 居中  3 = 右对齐
if ($align -ge 1) { $tr.ParagraphFormat.Alignment = $align }
```

**这是调试了很久才找到的根因。**

### 3. COM 布尔值必须用 -1

```powershell
$ppt.Visible = -1          # 不能用 $true，会报类型转换失败
$ppt.DisplayAlerts = 1     # ppAlertsNone（0 不是合法值）
$tr.Font.Bold = -1         # 加粗
```

### 4. 变量名雷区

PowerShell 变量名**不区分大小写**，且部分短名与内置变量冲突：

| 禁用 | 原因 |
|---|---|
| `$W` / `$H` | `-f` 格式化的隐藏变量，赋值后取出是 COM 对象 |
| `$SW` / `$SH` | 疑似与 switch 相关内置变量冲突 |
| `$sb` | 冲突 |
| `$bg` | 冲突 |
| `$n` 与 `$N` | **同一个变量**，计数器会覆盖数组长度 |

**统一用长名**：`$deckW`、`$deckH`、`$accentBar`、`$coverBg`、`$cnt`。

### 5. 算术表达式要加括号

```powershell
# 错误：$t = $s.Shapes.AddTextbox(1, 70, 150, $W-140, 90)
# 正确：
$t = $s.Shapes.AddTextbox(1, 70, 150, ($W-140), 90)
```

---

## 三、可复用骨架

```powershell
param()
$ErrorActionPreference = 'Stop'
$outDir = '<输出目录>'
$deckW = 780.0
$deckH = 540.0

function Bgr([int]$r,[int]$g,[int]$b) { return ($b*65536 + $g*256 + $r) }

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = -1
$ppt.DisplayAlerts = 1

function Add-Text($slide, [double]$x, [double]$y, [double]$w, [double]$h, [string]$text,
                  [int]$size, [int]$color, [bool]$bold, [int]$align, [string]$font) {
  $box = $slide.Shapes.AddTextbox(1, $x, $y, $w, $h)   # 1 = msoTextOrientationHorizontal
  $tr = $box.TextFrame.TextRange
  $tr.Text = $text
  $tr.Font.Size = $size
  $tr.Font.Color.RGB = $color
  $tr.Font.Name = $font
  $tr.Font.NameFarEast = $font        # 中文字体必须同时设 NameFarEast
  if ($bold) { $tr.Font.Bold = -1 }
  if ($align -ge 1) { $tr.ParagraphFormat.Alignment = $align }
  return $box
}

# 新建演示文稿
$pres = $ppt.Presentations.Add(0)
$pres.PageSetup.SlideSize = 3          # ppSlideSizeOnScreen16x9

# 封面页
$s = $pres.Slides.Add(1, 12)           # 12 = ppLayoutBlank
$coverBg = $s.Shapes.AddShape(1, 0, 0, $deckW, $deckH)   # 1 = msoShapeRectangle
$coverBg.Fill.ForeColor.RGB = (Bgr 22 30 48)
$coverBg.Line.Visible = 0
Add-Text $s 56 168 668 80 '标题' 44 (Bgr 255 255 255) $true 1 '微软雅黑' | Out-Null

# 保存
$pres.SaveAs('<路径>.pptx', 24)        # 24 = ppSaveAsOpenXMLPresentation
$pres.Close()
$ppt.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
```

---

## 四、版式要点

### 卡片三栏（自动高度）
```powershell
$cnt = 3; $gap = 16.0
$cardW = ($deckW - 92 - $gap*($cnt-1)) / $cnt    # 左右边距 46
$cardTop = 142.0
$cardH = 88.0 + ($文本.Split("`r`n").Count) * 22.0   # 按行数算高
```

### 数字看板（四宫格）
```powershell
$boxW = ($deckW - 92 - 14*3) / 4
# 大数字 34pt 居中，标签 14pt 居中
```

### 常用形状 ID
| ID | 形状 |
|---|---|
| 1 | 矩形 |
| 5 | 圆角矩形 |

### 常用颜色（Bgr 函数，参数是 R G B）
| 用途 | 值 |
|---|---|
| 深蓝底 | `Bgr 22 30 48` |
| 卡片浅灰 | `Bgr 246 248 251` |
| 分隔线 | `Bgr 222 226 232` |
| 正文深灰 | `Bgr 58 68 84` |
| 蓝 / 绿 / 紫 / 金 / 青 | `Bgr 47 111 237` / `31 157 98` / `124 58 237` / `200 148 42` / `26 143 168` |

---

## 五、验证方法（成品必验）

```powershell
# 导出 PNG 检查版式
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = -1; $ppt.DisplayAlerts = 1
$pres = $ppt.Presentations.Open('<路径>.pptx', -1, 0, 0)
foreach ($s in $pres.Slides) { ... }
# 检查溢出：所有形状的 Left+Width 是否 > 780，Top+Height 是否 > 540
```

**导出尺寸用 780×540**，用 960×540 会把画面拉伸变形。

---

## 六、成品参考

已产出的可复用样板（`.\接单作品集\`）：

| 文件 | 页数 | 风格 |
|---|---|---|
| `样板1_毕业答辩PPT.pptx` | 6 | 蓝 |
| `样板2_工作汇报PPT.pptx` | 6 | 绿 |
| `样板3_简历展示PPT.pptx` | 6 | 紫 |
| `样板4_年终总结PPT.pptx` | 6 | 金（含数字看板） |
| `样板5_职称评审PPT.pptx` | 6 | 青 |

**另有《爱我国防》主题 PPT** 12 页：`.\爱我国防_强国有我.pptx`
（用 `build_com.ps1` 生成，960×540 pt 画布——**注意那份是另一个画布尺寸，不要混用参数**）
