# 本机 PowerPoint 制作和验收

在有交互桌面的 Windows 上执行。脚本随技能存放，输入输出放在本次项目下。需要 Microsoft PowerPoint 桌面版支持 SVGEdit、Python 3.10+、pywin32、Pillow、numpy、lxml。先检查本机解释器。脚本打开模板的未命名副本，使用 PowerPoint 自己的功能区命令，退出时仅关闭脚本打开的演示文稿。不改原文件，不退出应用。避免在验证期间切换演示文稿。测试用路径每轮取新的目录名，脚本不会覆盖已有工作目录。不要把未验证输出当成成品。

## 1. 读取实际尺寸

PowerShell 示例，按实际技能和项目路径设置变量。若另给模板，所有 inspect、test、build 使用相同的 --template 参数。inspect 的 --pages 只传允许的模板页，不限制时可省略。

```powershell
$skill = Join-Path $HOME '.codex/skills/reading-group'
$tools = Join-Path $skill 'scripts'
$template = Join-Path $skill 'assets/default.pptx'
$job = Join-Path (Get-Location) 'tmp/current-paper'
python -X utf8 "$tools/powerpoint.py" inspect --template "$template" --work "$job/template"
```

查看导出模板原页和 report.json 中的 PageSetup 宽 W、高 H（pt）。全页插入框为 (0, 0, W, H)，viewBox 为 (0, 0, Vw, Vh)，点坐标为 (x × W/Vw, y × H/Vh)。报告实际比例。新建 SVG 优先用 Vw = W / 0.75，Vh = H / 0.75。随附模板实测为 960 × 540 pt，对应 1280 × 720 单位，HTML 若为 1600 × 900 则其坐标和像素字号同乘 0.8。720 × 405 pt 需另测，不能复用校准结果。

## 2. 生成独立 SVG

- 每页独立，按顺序用 01.svg、02.svg 等纯数字命名，放入专用文件夹。根节点使用数值宽高和等比 viewBox，所有坐标相对于页面，避免依赖 CSS、外部字体、网络、变换矩阵、滤镜和裁剪。背景、边框、色带、分隔线用少量原生几何元素，保持模板视觉框架。
- 每个标题、标签、正文视觉行各用一个可编辑 text。为每个 text 显式设置 x、y（基线）、font-family、font-size、font-weight、fill、text-anchor。坐标和字号用单个数值。优先 Microsoft YaHei、Arial、Cambria Math 等本机可用字体。局部颜色或字重才用 tspan 并核对转形是否拆框。禁止逐字坐标列表、逐字对象、转曲、文字位图或整页截图。保留多行归属，不能声称 SVG 自动将一段合成一个原生 TextFrame。
- 默认将“设计一｜”等分类与标题主体写在同一行。如双色 tspan 导致转形拆框，先用单色完整标题重新测试，通过后在 PowerPoint 原生文本框内单独给前缀着色。复查标题文字、编号和断行，避免重复编号。
- 每幅原图使用一个 image，以 xlink:href 内嵌完整 PNG 或 JPEG 的 base64，保持原图比例。不得外链、切片或平铺。不同位置复用同一原图要分别核对实际显示数量。

## 3. 配对测试和制作

仅交 SVG 选 test，测试结束关闭未保存的临时演示文稿。需要 PPTX 时直接用 build，它包含相同双态测试，保留转形页到临时草稿。两者择一执行。--notes 是可选的每页讲稿字符串数组文件。

```powershell
python -X utf8 "$tools/powerpoint.py" test --svg "$job/svg" --template "$template" --work "$job/paired"
# 或在完整制作时运行下一条
python -X utf8 "$tools/powerpoint.py" build --svg "$job/svg" --template "$template" --work "$job/paired" --notes "$job/notes.json" --output "$job/draft.pptx"
python -X utf8 "$tools/measure.py" "$job/paired"
```

脚本将每幅 SVG 复制到测试目录，实际以 AddPicture 插入，复制幻灯片，在副本中执行 CommandBars.ExecuteMso("SVGEdit")。两个状态都取消选中，保留同分辨率导出 I、T 和编辑画布 I-canvas、T-canvas。检查 report.json 的源文件、实际尺寸、比例、文字、字号、行数、图像和对象边界，counts 顺序为文本框、图片、其他形状。issues 列出可见边界或链接等风险；frame_warnings 单列含默认边距的形状框交叠，必须结合可见文字判读。存在逐字成框、整页图片、图像碎片、内容或样式损失时修正重试。特殊构造若导致脚本误报，读取实际转换对象核实，不通过关闭检查绕过异常。

逐页查看两组渲染及 HTML。measure.py 按原生文字边界取样，用像素前景宽高与行投影偏移筛查，metrics.json 中保存两态的可见宽高、起点、垂直位移估计和复看标识。行投影位移只是基线偏移的估计。深色底、编号圆、相邻线条、图例或采样触边会造成误判；逐项检查标识，必要时调整取样区、单独测量基线和字距。未标记项仍需逐页查看。目标为同一行宽度和可见字高变化各不超过 5%，起点和基线偏移各不超过对应页尺寸 1%。检查字号、行距、换行、右界、相邻栏和原图位置。锚点不变也可能发生扩字。任何可见越界和遮挡都要修复。

如果换模板后位置基本不动却出现系统性的字号差异，先检查整页单位。对于无 transform 和路径的简单 SVG，可同步换算所有坐标、字号和尺寸到新目录，再以该目录重跑双态测试。仅改根尺寸、改 pt 或缩放整组不能证明修复。非等比模板要重新适配布局。

```powershell
python -X utf8 "$tools/normalize_svg.py" "$job/paired/report.json" "$job/svg" "$job/svg-next"
```

其他偏差针对行或字体修改 SVG 生成源，更新交付 SVG 并用新工作目录复测。只交 SVG 时到此停止，逐页列出实际转形数量和残留差异。

## 4. 原生段落、字号和排版微调

双态验收通过后再处理 PPTX。可用 refine.py 对 build 的未改动草稿做原生文本框合并、去默认内边距和对齐。先根据 report.json、HTML 段落归属和实际渲染，人工制定本篇规则。只合并相邻、同一语义段的视觉行，不跨栏、不合并无关标签。保留富文本和非空白字符。不同图表、页数和公式不得套用旧论文的行号或偏移量。

rules.json 使用“实际输出页序号.该页第几个文本框”作键，均从 1 开始，仅计 kind=text，按原生对象顺序。示例结构如下，需替换为本次真实内容。

```json
{
  "3.4": {"count": 2, "lines": ["第一行原文", "第二行原文"], "size": 16, "spacing": 1.23},
  "3.6": {"size": 22, "x": 480, "cy": 340, "align": "center"}
}
```

count 指从该框起连续合并几个框，lines 指调整后的视觉行；size 和 x、cy 单位为 pt，cy 为整框中心纵坐标。align 可选 left、center、right，后两者必须给 x 锚点。spacing 是行距倍数。不写 size 时保留原始混排字号。空对象 {} 只处理默认边距和框定位。脚本适用于每个视觉行一框的未分组原生转形结果，其他情况按实际原生结构处理。操作后复查页脚、右栏、长句、公式、上下标、数据与单位，尤其避免末行仅剩一两个字。

```powershell
python -B -X utf8 "$tools/refine.py" "$job/draft.pptx" "$job/paired/report.json" "$job/rules.json" "$job/candidate.pptx"
python -X utf8 "$tools/powerpoint.py" verify --deck "$job/candidate.pptx" --work "$job/final-check"
```

## 5. 交付检查

verify 会重新打开文件并保留每页编辑画布、导出、对象和备注。比较原始转形与成稿中按序拼接的非空白正文、页面数、图像对象数、内嵌图像的二进制内容和位置、公式及讲稿。发现差异就核实。检查所有最终渲染，特别是文字间界限、空白、图轴、图例和小字号。不得误将脚本正常退出当成通过。复验后复制同一文件到交付目录并核对哈希。验收表按页记录原始和调整后的三类对象数量、双态差异、修复内容和未消除的问题。说明公式是可编辑文字还是原生公式，图片内的标签保留原图。工作目录中的测试模板、草稿和缓存不作为成品交付。
