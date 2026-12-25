# reading-group

用 Codex 把指定论文做成中文组会汇报。提供论文 PDF，或提供已确认的执行稿、HTML、SVG，再告诉 Codex 需要交付到哪一步。

> $reading-group 把这篇论文做成 16 页组会 PPT，重点讲设计思路和实验结果。

默认交付可编辑的 PowerPoint 文稿和检查结果。Codex 负责阅读论文、组织讲稿和生成页面。仓库中的 Python 脚本负责调用 Windows 桌面版 Microsoft PowerPoint，完成 SVG 转形、文字测量、段落调整与复查。

## 安装

需要支持本地 Skill 的 Codex、Git 和 Python 3.10 或更高版本。制作和验收 PPTX 还需要 Windows 交互桌面和支持 SVG“转换为形状”的 Microsoft PowerPoint。请在 PowerShell 中运行以下命令。

```powershell
$homeDir = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
$skill = Join-Path $homeDir 'skills/reading-group'
git clone https://github.com/zicer00/reading-group.git "$skill"
python -m pip install -r "$skill/requirements.txt"
```

重新打开 Codex 会话，附上论文，输入 `$reading-group` 和你的要求。如果已有同名本地技能，请先备份自定义模板和修改，避免覆盖。

## 调用示例

| 场景 | 发给 Codex 的话 |
| --- | --- |
| 全流程 | `$reading-group 把这篇论文做成中文组会 PPT，汇报 20 分钟。` |
| 先审内容 | `$reading-group 只写逐页执行稿，标出每幅图的 PDF 页码和图号，等我确认。` |
| 使用自己的模板 | `$reading-group 使用我上传的 PPTX，只参考第 2、5、8 页版式。` |
| 从 HTML 继续 | `$reading-group 保留已确认的 HTML 内容，只交付逐页 SVG 和 PowerPoint 双态检查结果。` |
| 从 SVG 继续 | `$reading-group 把这个文件夹里的 SVG 逐页转成可编辑 PPTX，检查公式、断行和栏间距。` |

## 默认模板

随附 [简约学术模板](assets/default.pptx)，画布为 960 × 540 pt。白底、深色正文，深紫色突出分类和关键结论。默认使用陈述式标题或主题短语，保留论文原题。

方法和实验分别编号。例如，“设计一｜索引更新”和“设计一｜故障恢复”可以分两页讲同一项设计。“实验设置”之后，从“实验一｜读写吞吐量”开始为不同实验编号。

![封面、研究概览、图文说明、分步说明、实验结果和结论六种版式](assets/preview.png)

可以在调用时指定自己的 PPTX。脚本从 PowerPoint 读取实际尺寸，换模板后需要重新核对文字大小和换行。请把私人论文、模板和生成结果保存在仓库之外。

## 验收方式与限制

- 优先使用指定论文的原图和数据，保留实验条件、图例和文献定位。缺少依据时标明待核对。
- 在同一模板中比较 SVG 插入态和转形态。检查文字宽高、基线、换行、图片位置与文本框边界。自动测量会受颜色与相邻图形影响，需要结合画布和导出图复核。
- 在转形后整理原生文本框，保留可编辑正文和演讲者备注。论文图片中的标签仍属于原图。公式默认以可编辑文字呈现。不同设备的字体替换可能影响排版。
- 测试过程中会打开 Microsoft PowerPoint，请保持桌面可用，避免切换文稿。WPS 无法替代此项验收。

## 详细说明

- [Skill 入口和阶段选择](SKILL.md)
- [论文证据、执行稿与 HTML](references/content.md)
- [PowerPoint 操作、调试和验收](references/powerpoint.md)
