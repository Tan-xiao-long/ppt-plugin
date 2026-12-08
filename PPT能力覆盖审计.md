# PPT 能力覆盖审计

> 对照"做一份真 PPT"的完整流程，逐项标注：已实现 / 能加但没加 / COM 硬限制。
> 实测环境：Windows + PowerPoint 16.0.16529（2016/2019/365 内核），Python 3.10 + pywin32。
> 当前工具数：**65**。

---

## 一、已经能做的（按制作流程）

| 阶段 | 能力 | 工具 |
|---|---|---|
| 起稿 | 6 套风格 × 15 种版式整页生成 | `apply_style_slide` `list_styles` |
| 分页 | 新建（空白/带标题占位符）、复制、删除、移动、改画布尺寸 | `add_slide` `duplicate_slide` `delete_slide` `move_slide` `set_slide_size` |
| 套模板 | 列母版版式、套用版式、整体套外部模板、加节、隐藏页 | `list_layouts` `set_layout` `apply_template` `add_section` `set_slide_hidden` |
| 文字 | 中西文字体分离、字号、粗斜体、下划线（样式+色）、颜色、字距、基线、上下标、大小写、字偶距、删除线、行距、段距、缩进、大纲级别、项目符号/编号、内边距、自动缩放 | `add_textbox` `set_text` `set_font` `set_character_format` `set_paragraph` `set_indent` `set_text_frame` |
| 形状 | 20+ 几何形状、圆角半径、图片、直线、连接符（直/肘/曲线+吸附）、表格、图表、SmartArt、公式 | `add_shape` `add_picture` `add_line` `add_connector` `add_table` `add_chart` `add_smartart` `add_equation` `add_omml_equation` |
| 样式 | 纯色/渐变/图片/无填充、透明度、线宽/虚线/箭头、阴影/发光/倒影、层级、旋转、对齐、分布、编组 | `set_fill` `set_line` `set_effects` `set_zorder` `set_rotation` `align_shapes` `distribute_shapes` `group_shapes` |
| 表格 | 表头配色、斑马纹、单元格文字/底色、合并、行高列宽 | `add_table` `set_table_cell` `merge_table_cells` `set_table_layout` |
| 公式 | LaTeX → 原生 OMML（真分式/积分限，可编辑）或富文本近似 | `add_omml_equation` `add_equation` |
| 动效 | 进入/退出动画、切换效果 | `add_animation` `set_transition` |
| 校验 | 渲染 PNG、整册拼图、越界/溢出/重叠/对比度体检 | `render_slide` `render_deck` `lint_deck` |
| 交付 | 导 PDF、另存为、备注 | `export_pdf` `save_as` `set_notes` |

---

## 二、还没实现的

> **本轮已补齐**（原先列在下面的条目）：
> 图表数据编辑与样式（`update_chart_data` / `set_chart_style`）、占位符语义填充（`fill_placeholder`）、
> 母版背景与全册换字体（`set_master_background` / `replace_fonts`）、快照回滚（`snapshot` 系）、
> 放映控制（`start_slideshow` 等）、视频音频（`add_media`）、逆向版式提取（`extract_style`）、
> 联网搜索与生图接口（`web_search` / `generate_image`）。
> 工具总数 65 → **82**。

### A 档｜接口就绪，随时能加（工作量小、价值高）

| 缺口 | 接口 | 为什么值得加 |
|---|---|---|
| **图表编辑** | `Chart.ChartData` / `ChartType` / `Legend.Position` / `SeriesCollection` | 现在只能创建图表，**改不了数据**；而"把第三根柱子改成红色"是高频需求 |
| **表格样式库** | `Table.ApplyStyle("{GUID}")` | 现在靠手刷单元格底色，套不上 PowerPoint 内置样式 |
| **视频/音频** | `Shapes.AddMediaObject2` | 汇报里插演示视频很常见 |
| **放映控制** | `SlideShowSettings.Run` / `SlideShowWindow.View.GotoSlide` | "帮我从第 5 页开始放" |
| **强调动画** | `EffectType` 里的 emphasis 组 | 只是效果 id 的映射，成本极低 |
| **符号库** | `TextRange2.InsertSymbol` | 箭头、数学符号、对勾 |
| **批量导出图片** | `Slide.Export` 循环 | 现在有 `render_deck`，但导出的是拼图 |
| **自定义放映** | `CustomShows.Add` | 同一套片子给不同受众放不同页 |
| **Alt 文字 / 图片替换** | `Shape.AlternativeText` / `PictureFormat` | 无障碍与后期换图 |

### B 档｜能做但有坑，要先设计

| 缺口 | 坑 |
|---|---|
| **母版直接编辑**（改母版背景/占位符） | `SlideMaster.Shapes` 可写，但一处改动影响所有页，出错代价大；需要"改前快照 + 可回滚" |
| **占位符语义填充**（把正文塞进 Content Placeholder） | 现在 `set_layout` 只换版式，不会把内容映射进占位符；要做需要遍历 `Shapes.Placeholders` 按类型匹配 |
| **图片圆角 / 透明度** | 没有直接属性；圆角要靠形状遮罩或调整形状调整柄，透明度要改 XML |
| **文字内超链接**（不是整个形状） | 需要选中文字区间，`TextRange2.ActionSettings` 在行内不稳定 |
| **图表改类型** | `ChartType` 可改，但系列配色、数据标签会重置 |
| **PPT 97-2003 (.ppt)** | `SaveAs(1)` 可以存，但 TextFrame2、SmartArt、节全部退化，等于功能降级 |

### C 档｜COM 根本做不到（别在这上面花时间）

| 缺口 | 原因 |
|---|---|
| **3D 模型 / 屏幕录制 / 在线视频** | 2019+ 的新对象，COM 没有对应接口 |
| **智能参考线吸附** | PowerPoint UI 行为，不暴露 API |
| **比较 / 合并演示文稿** | 无 API（只能靠外部 diff 工具） |
| **直接创建 OMML 公式** | `MathZones.Add` 对自动化隐藏，只能走"临时 pptx + 拷贝"（已实现） |
| **macOS / Web 版** | 没有 COM，必须换 AppleScript 或 Office.js 重写 |
| **从参考 PPT 逆向出版式**（学一套模板的排版规律） | 无 API，只能解析 OOXML + 视觉分析自己推断 |

---

## 三、多版本兼容

### 3.1 版本差异从哪来

| API | 2007 | 2010 | 2013 | 2016/2019/365 | WPS |
|---|:--:|:--:|:--:|:--:|:--:|
| `TextFrame2` / `Font2`（高级文字格式） | ✗ | ✓ | ✓ | ✓ | 部分 |
| `Shapes.AddChart2`（原生图表） | ✗ | ✗ | ✓ | ✓ | ✗ |
| `Chart` 对象模型 | ✗ | ✗ | ✓ | ✓ | ✗ |
| `Presentation.SectionProperties`（节） | ✗ | ✓ | ✓ | ✓ | ✗ |
| `Shapes.AddSmartArt` | ✓ | ✓ | ✓ | ✓ | ✗ |
| `Shapes.AddMediaObject2` | ✗ | ✓ | ✓ | ✓ | 部分 |
| `Shape.Glow / Reflection`（效果） | ✗ | ✓ | ✓ | ✓ | 部分 |
| `Slide.CustomLayout`（版式） | ✓ | ✓ | ✓ | ✓ | 部分 |
| `Presentation.ApplyTemplate` | ✓ | ✓ | ✓ | ✓ | 部分 |
| `SaveAs(..., 32)` 导出 PDF | ✓* | ✓ | ✓ | ✓ | ✓ |
| `Shape.PictureFormat.Crop*` | ✓ | ✓ | ✓ | ✓ | 部分 |

\* 2007 需要单独装"另存为 PDF"加载项。表格里的 ✓/✗ 依据官方对象模型文档，**本机只在 16.0 上实测过**。

### 3.2 已经做的降级

`ppt_agent/caps.py` 启动时探一次，产出功能开关：

```python
{"version": "16.0", "major": 16, "edition": "2016 / 2019 / 365", "is_wps": False,
 "features": {"textframe2": true, "sections": true, "chart_native": true, "smartart": true, ...},
 "learned": {}}
```

- 每个工具入口先 `ctx.require("sections")`，不支持就返回**人话错误**，而不是 `0x80020011` 这种。
- WPS 识别到就把 `textframe2` / `chart_native` / `sections` 直接关掉（WPS 实现了大半但行为不一致）。
- 运行中真失败了会记进 `learned`，下次直接跳过。
- 模型可以先调 `get_capabilities`，按能力决定用哪条路。

### 3.3 还有两条兼容轴没管

1. **文件格式**：`.ppt`（97-2003）下高级格式会丢，建议强制 `.pptx`。
2. **位数**：32/64 位 Office 的 COM 注册表位置不同，打包分发时要同时注册 `Wow6432Node`。

---

## 四、如果继续做，建议顺序

1. **图表编辑**（A 档里最痛）——能改数据、改类型、调图例，PPT 才算"能改"。
2. **占位符语义填充**——套企业模板才真正可用；现在套了版式但内容还是自己画的形状。
3. **母版编辑 + 快照回滚**——配合第 2 条，形成"套模板 → 填内容"的完整链路。
4. **放映控制 + 视频**——演示场景闭环。
5. **从参考 PPT 逆向版式**——这是"AI 做 PPT"目前最大的能力缺口，但工作量也最大。

---

## 五、一句话总结

**"做一份 PPT"的主干已经通了**（起稿、排版、套模板、公式、图表、SmartArt、导出），
真正缺的是**编辑既有内容**这类能力：改图表数据、改母版、按占位符填内容。
版本兼容上，2010 及以上都能跑，2013 以下要关掉原生图表，WPS 要关掉 TextFrame2 与节。
