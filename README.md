# PPT Agent · 侧边栏原型

在 PowerPoint 里用自然语言改 PPT：侧边栏接大模型，模型通过 **82 个工具**直接操作你正在编辑的文稿，
改完自动**渲染成图 + 版面体检**回传，另有 **6 套风格 / 15 种版式**可按模板直接绘制。

> 当前形态：**本地 Python 服务 + 浏览器侧边栏**（原型）。核心能力已在你本机的 PowerPoint 16 上跑通，
> 剩下一步是把它塞进 VSTO 的 `CustomTaskPane`（见文末「下一步」）。

---

## 1. 跑起来

```bat
pip install pywin32 fastapi uvicorn httpx pillow
copy config.example.json config.json
notepad config.json          :: 填 api_key
run.bat
```

打开 <http://127.0.0.1:8765>，左边聊天、右边预览。

- **在 PowerPoint 里**：点功能区「PPT Agent → 打开侧边栏」，加载项会**按需拉起本地服务**（约 0.8 秒），
  关掉面板服务自动退出，不留后台进程；另有 30 分钟空闲兜底退出。
- **在浏览器里**：`run.bat` 手动起服务，用法同上。

- **不填 Key 也能跑**：会自动进入演示模式，跑一段脚本化的工具链，用来验证环境。
- 先手动打开 PowerPoint 和任意演示文稿；没开的话它会自己新建一份。
- 换模型只改 `config.json` 的 `base_url` / `model`，任何 OpenAI 兼容端点都行
  （DeepSeek / Qwen / Kimi / 豆包 / OpenRouter / Ollama / 自建网关）。
- `vision: true` 且模型支持多模态时，会把渲染出的 PNG 一并回传，让模型**看着图**校准布局；
  不开也能用——版面体检的结构化结果足够模型自我修正。

---

## 2. 它到底能改什么

### 工具（82 个，按用途分组）

| 组 | 工具 | 说明 |
|---|---|---|
| 读取 | `get_deck_info` `list_slides` `get_slide` `get_shape` `get_notes` | 先读结构再动手；`get_slide` 返回每个形状的 id/坐标/文字/字体/填充/线条 |
| 页面 | `add_slide` `delete_slide` `duplicate_slide` `move_slide` `set_slide_size` `set_background` `set_notes` `go_to_slide` `set_transition` | 含背景纯色/渐变、切换效果 |
| 模板母版 | `list_layouts` `set_layout` `apply_template` `add_section` `set_slide_hidden` | 套用企业模板/版式、分节、隐藏页 |
| 绘制 | `add_textbox` `add_shape` `add_picture` `add_line` `add_table` `add_chart` | 20+ 几何形状、图片支持路径或 base64、原生图表 |
| 图元 | `add_smartart` `add_connector` `crop_picture` | SmartArt 134 种版式、连接符可吸附形状、图片按比例裁剪 |
| 形状 | `delete_shape` `duplicate_shape` `set_position` `set_size` `set_rotation` `set_zorder` `align_shapes` `distribute_shapes` `group_shapes` `set_shape_name` `set_hyperlink` | 对齐/分布/层级/编组 |
| 文字 | `set_text` `set_font` `set_character_format` `set_paragraph` `set_indent` `add_paragraph` `set_text_frame` | **中西文字体分开**（`NameFarEast` / `NameAscii`）、字号、粗斜体、下划线（样式+颜色）、颜色、**字距、基线偏移、上/下标、全部大写、小型大写、字偶距、删除线**、行距、段距、**左/首行/右缩进、大纲级别**、项目符号、内边距、自动缩放 |
| 标题 | `add_slide(layout=title_only)` `set_title` `get_title` | **真标题占位符**（`Shapes.Title`），大纲视图与朗读功能能识别 |
| 公式 | `add_omml_equation` `add_equation` | 两条路：**原生 OMML**（真分式、真积分上下限、双击可编辑）／**富文本**（快、不占剪贴板、真上下标） |
| 颜色线条 | `set_fill` `set_line` `set_effects` | 纯色/渐变/图片/无填充；线宽、虚线、箭头、透明度；阴影/发光/倒影 |
| 表格 | `add_table` `set_table_cell` `merge_table_cells` `set_table_layout` | 表头与斑马纹自动套色、行高列宽 |
| 动效 | `add_animation` | 20+ 进入动画，点击/同时/上一动画之后 |
| 模板 | `apply_style_slide` `list_styles` | **按风格+版式整页生成**，几何由渲染器算 |
| 校验 | `render_slide` `render_deck` `lint_deck` | 导出 PNG、拼总览图、越界/溢出/重叠/对比度检测 |
| 交付 | `export_pdf` `save_as` | 不影响当前文件的 PDF 导出、另存为 |
| 环境 | `get_capabilities` | 探测 PowerPoint 版本与可用功能，多版本自动降级 |

### 风格（6 套）

`midnight-executive` 午夜商务 · `swiss-paper` 瑞士纸感 · `apple-keynote` 发布会黑 ·
`consulting-navy` 咨询藏蓝 · `warm-editorial` 暖调杂志 · `tech-grid` 科技青

### 版式（15 种）

`cover` 封面 · `section` 章节页 · `agenda` 目录 · `bullets` 要点 · `cards` 卡片墙 ·
`kpi` 数据卡 · `two_col` 双栏 · `image_text` 图文 · `quote` 引言 · `timeline` 时间轴 ·
`table` 表格 · `chart` 柱状图 · `process` 流程 · `formula` 公式 · `closing` 结束页

每种版式要哪些字段，模型可以调 `list_styles` 自己查回来。

---

### 第二批（编辑与交付）

| 组 | 工具 | 说明 |
|---|---|---|
| 图表 | `update_chart_data` `set_chart_style` | 改数据、换类型、图例、数据标签、系列配色 |
| 占位符 | `list_placeholders` `fill_placeholder` | 往模板标题/正文占位符里填内容 |
| 母版 | `set_master_background` `replace_fonts` | 改母版背景、全册换字体 |
| 快照 | `snapshot` `list_snapshots` `open_snapshot` `restore_snapshot` | 大改前拍照、回滚（需 confirm） |
| 放映 | `start_slideshow` `goto_show_slide` `end_slideshow` | 放映控制 |
| 媒体 | `add_media` | 视频/音频，可自动播放与循环 |
| 逆向版式 | `extract_style` | 从参考 PPT 提取配色/字体/字号，注册成新风格 |
| 外部能力 | `web_search` `generate_image` | 联网搜索、AI 生图（provider 可配，默认 mock） |

---

## 3. 侧边栏

- **历史会话**：每轮自动落盘到 `history/`，左侧抽屉可切换、删除、新建。
- **长上下文**：超过 `context.max_chars` 自动把早期对话压成摘要（有 Key 时用模型总结，否则规则截断），保留最近 8 条。
- **图片输入**：输入框旁「图」按钮上传，随消息发给多模态模型；也可开 `vision` 让每次渲染结果自动回传。
- **上下文指示**：右上角显示占用百分比与压缩次数。

```json
{
  "context": { "max_chars": 48000, "keep_recent": 8, "summarize": true },
  "search": { "provider": "mock", "api_key": "" },
  "image":  { "provider": "mock", "api_key": "", "model": "gpt-image-1" }
}
```

`search.provider` 支持 `tavily` / `serper` / `mock` / `none`；
`image.provider` 支持 `openai` / `stability` / `mock` / `none`。默认 mock，不联网也能跑通链路。

---

## 4. 三条设计原则
**① 模型只管内容，几何交给渲染器。**
大模型算不准坐标。所以主路径是 `apply_style_slide(style, layout, content)`：
模型输出「风格 + 版式 + 内容」，版式函数按 13.333×7.5 英寸算好每一块的位置。
稳定性来自确定性代码，而不是提示词。

**② 每次写操作都自动回传。**
调度层在工具执行后自动 `render_slide`，把 **PNG 路径 + 版面体检**塞进返回的 JSON：

```json
{"ok": true, "slide": 5,
 "preview": "C:\\...\\演示文稿1-5.png",
 "lint": {"issue_count": 1, "has_error": true,
          "issues": [{"kind": "text_overflow", "severity": "error",
                      "shape_id": 12, "message": "文字可能溢出：约 4 行、需要 158pt 高，形状只有 137pt"}]}}
```

模型看到 error 就会自己改——这比让它「想象」效果好一个数量级。

**③ 视觉可选，体检必开。**
`vision: true` 时把图发给多模态模型；关掉时纯文本模型也能靠 `lint` 的数值修正。

---

## 5. 目录结构

```
ppt_agent/
  com.py      STA 工作线程 + COM 重试 + 常量表（形状/动画/切换/图表）
  colors.py   #RRGGBB ⇄ BGR（PowerPoint 的 Color.RGB 是 BGR 字节序）
  mathfmt.py  LaTeX → 富文本公式（上下标走 Font2）
  omml.py     LaTeX → OMML → 临时 pptx → 拷进当前文稿
  caps.py     版本探测与功能降级（2010/2013/2016/WPS）
  extract.py  逆向版式：从参考 PPT 提取配色/字体/字号
  integrations.py 联网搜索与 AI 生图（可配 provider）
  sessions.py 会话历史持久化
  units.py    英寸/厘米/磅换算
  render.py   导出 PNG、拼图、版面体检
  styles.py   6 套风格 + 14 种版式 + 绘图原语
  tools.py    82 个工具的 schema 与实现
  llm.py      OpenAI 兼容流式 + 工具循环 + 视觉回传 + 演示模式
  server.py   FastAPI（SSE 流式 + 预览图）
  web/index.html  侧边栏 UI
tests/        冒烟测试与调试脚本
```

---

## 6. 已知限制

> 完整的缺口清单与多版本兼容矩阵见 [PPT能力覆盖审计.md](PPT能力覆盖审计.md)。

- **仅 Windows + 桌面版 PowerPoint**。macOS 需要改走 Apple Events 或 Office.js。
- **WPS 未测**。COM 加载项在 WPS 里要额外注册白名单，`PPT-Addin` 那份 README 有细节。
- **公式是两条路**：
  - `add_omml_equation` 出**原生 OMML 公式**。COM 本身不暴露公式创建（`MathZones.Add` 对自动化隐藏、
    OLE `Equation.3` 只是空壳），所以做法是：用 python-pptx 生成一页只含 OMML 的临时 pptx →
    `Presentations.Open` 静默打开 → `Shape.Copy()` → 粘到目标页 → 关掉临时文件。
    一段公式的 OMML 约 **0.7–2.7 KB**，临时文件约 28 KB，开销可忽略；代价是每次 **0.3–0.7 秒**
    磁盘往返，且**会占用系统剪贴板**（会覆盖你复制的东西）。
  - `add_equation` 是富文本近似：分式显示成 `(a)/(b)`、上下限并排，不是堆叠排版；
    但它是纯文本，改字方便、不碰剪贴板、不落盘。
- `add_chart` 走 `AddChart2` + Excel 写数据，**本机没装 Excel 会失败**；模板里的 `chart` 版式是形状画的柱状图，不依赖 Excel。
- **图表操作会牵动 Excel 进程**：如果 Excel 有残留实例或弹窗，`ChartData` 可能把 PowerPoint 一起拖死（报 `0x800706BA`）。遇到就关掉所有 `EXCEL.EXE` 再试。
- 原生图表的中文字体、图例位置目前没做定制。
- 侧边栏现在是浏览器窗口，还不是 PowerPoint 内的 TaskPane。
- **放映控制依赖交互式桌面**：自动化会话里 `SlideShowWindows.Count` 可能一直是 0，工具会返回 `windows=0` 的警告而不是假装成功。
- 任务窗格标题被截成「PPT Ag...」，是 CTP 默认宽度所致。
- **PptAgent 标签在功能区最右边**（「帮助」之后）。**PowerPoint 停在开始页时根本没有功能区**
  （只有「最近/已固定」），要先打开一份文稿才看得到。
- VSTO 模板默认 `[assembly: ComVisible(false)]`，自定义 Ribbon 类必须显式加 `[ComVisible(true)]`，
  否则 Office 拿不到 ribbon 对象，`GetCustomUI` 不会被调用，标签页会**静默消失**。
- 未做撤销栈：大范围改写前建议先 `snapshot`，或另存一份。

---

## 7. 装进 PowerPoint（VSTO 版）

正式版是 VSTO 加载项：**功能区「PPT Agent」标签 + 右侧任务窗格**（真正停靠，画布会缩窄）。

```powershell
cd vsto
powershell -ExecutionPolicy Bypass -File .\build-vsto.ps1     # 需要 VS 的 Office 开发工作负载
powershell -ExecutionPolicy Bypass -File .\install-vsto.ps1   # 只写 HKCU
# 重启 PowerPoint，点功能区「打开/关闭侧边栏」
```

- 构建要求：VS 2022 + `Microsoft.VisualStudio.Workload.Office --includeRecommended`；
  清单签名用自签名证书（`cert-thumb.txt` 里是它的指纹）。
- 卸载：`vsto\uninstall-vsto.ps1`。
- 早期那个"浮动窗口"版（`addin\`）仍在注册表里但 `LoadBehavior=0`，不会加载；
  要彻底清掉运行 `addin\uninstall.ps1`。

**默认行为**：点功能区按钮才开面板；`HKCU\Software\PPTAgent\AutoOpen=1` 可改成启动即打开（验收测试用）。

## 8. 下一步
1. **包成真侧边栏**：新建 VSTO 工程，`CustomTaskPane` 里放 WebView2，指向 `http://127.0.0.1:8765`；
   COM 仍在 Python 侧（省得重写 82 个工具），VSTO 只做宿主与进程守护。
2. **加撤销**：每次写操作前 `Presentation.SaveCopyAs` 快照，或记录 shape 级反向操作。
3. **补图表**：原生图表的中文字体、系列配色跟风格打通。
4. **多轮记忆**：把每页的「设计意图」记进 slide tag，跨会话保持风格一致。
5. **公式缓存**：同一 latex 复用临时 pptx，省掉重复的磁盘往返。
