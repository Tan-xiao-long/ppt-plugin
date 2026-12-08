# PPT 侧边栏 AI 插件 · 开源项目调研报告

> 调研日期：2026-12-08　｜　数据来源：GitHub API + 各仓库 README（star 数为当日快照）
> 目标：在 PowerPoint 里做一个侧边栏，直接接大模型 API，用自然语言驱动当前打开的 PPT，覆盖"几乎所有逻辑"。

---

## 0. 先纠正一个说法

你说的"com 端口"应该是 **COM 接口 / COM 加载项（COM Add-in，`IDTExtensibility2`）**，不是串口。这条路线本身没错：

- **COM 加载项**（VSTO / C# / VB.NET，或 Python `pywin32` 进程外控制）能拿到 PowerPoint **几乎完整的对象模型**：`Application / Presentation / Slide / Shape / TextFrame / Animation / Transition / SlideMaster / NotesPage / Tags / Section …`，VBA 能做的它都能做。
- 代价是：**仅 Windows 桌面版**、必须装 Office、进程外调用要处理 STA 单线程与 `RPC_E_CALL_REJECTED`、加载项可能被企业策略禁用、WPS 兼容要单独适配。

所以真正要先定的是**三条技术路线选哪条**，而不是"要不要用 COM"。

---

## 1. 三条路线对比（这是全局最重要的决策）

| | **COM / VSTO 加载项** | **Office.js Web 加载项** | **WPS JS 加载项** |
|---|---|---|---|
| 覆盖范围 | Windows + Office 桌面（+WPS 桌面可兼容） | Win / macOS / Web / iPad 全平台 | WPS 全平台（含 Linux 国产系统） |
| 能操作的对象 | **几乎全部**（含动画、切换、母版、节、备注、Tag） | 形/文/图/表/图表/节选，**动画与切换基本不行**；可用 OOXML 整页级兜底 | 接近 Office.js，另有一套 WPS JSAPI |
| 侧边栏 UI | 自建 `UserControl` + **WebView2** 承载 React | 官方任务窗格（TaskPane，本身就是网页） | WPS 任务窗格（网页） |
| 开发语言 | C# / VB.NET（VSTO）；或 Python/Node 外挂进程 | TypeScript / 任意前端 | JavaScript |
| 分发 | MSI / 注册表写 COM 项 / 需代码签名 | `manifest.xml` 上传或 AppSource，**零安装** | 加载项包 + 安装器 |
| 安装门槛 | 高（管理员、.NET、VSTO Runtime、WebView2） | 低（上传清单即可） | 中 |
| 适合场景 | 私有化、深度改 PPT、企业内部工具 | 跨平台、SaaS、轻量编辑 | 国产化 / WPS 用户群 |

**结论**：要"几乎所有的 PPT 逻辑 + 侧边栏 + 大模型"，**COM/VSTO 是唯一能全都要的路线**；Office.js 只能用 OOXML 打补丁，动画/切换这类做不到。如果必须跨 macOS，就得走 Office.js 或"双实现"。

---

## 2. 项目清单

### A 类｜直接对标：PPT 里嵌侧边栏 + 大模型 + 实时操作当前文档

| 项目 | ⭐ | 语言 | License | 机制 | 为什么值得看 |
|---|---:|---|---|---|---|
| **[it235/office-ai-agent](https://github.com/it235/office-ai-agent)** | 269 | VB.NET | Apache-2.0 | VSTO + WebView2，**PowerPoint COM 对象模型** | **最贴近你的目标**：聊天任务窗格 + 读当前 PPT 上下文 + Agent Loop（plan→act→observe→repair）+ MCP Client + 多模型（DeepSeek/豆包）+ 兼容 WPS + MSI 分发。VB.NET 是缺点，但架构可整体搬到 C# |
| **[hewliyang/office-agents](https://github.com/hewliyang/office-agents)** | 603 | TypeScript (Svelte) | 未见标准许可文件（自用需确认） | **Office.js** 加载项 + 内嵌 Agent Runtime | 工程化最漂亮的一版：BYOK 接任意模型；一组工具（`list_slide_shapes` / `read_slide_text` / `edit_slide_xml` / `edit_slide_chart` / `duplicate_slide` / `screenshot_slide` / `bash` …）；**沙箱 bash + 虚拟文件系统**；用 OOXML 补 Office.js 的能力缺口 |
| **[lewis-hui1202/WPS-AI](https://github.com/lewis-hui1202/WPS-AI)** | 106 | JavaScript | MIT | WPS JS 加载项，多宿主共用一个 TaskPane | WPS 全家桶（文字/表格/演示/PDF）；OpenAI 兼容 + Anthropic + Gemini + Ollama 多路切换；**工具调用直接读写文档**；"预览确认 / AI 直接写入"两档安全模式；Win/mac/Linux |
| **[CoderZzxy/PowerPointCopilot](https://github.com/CoderZzxy/PowerPointCopilot)** | 8 | C# | MIT | WebView2 界面 + 本地多模型 | 小而全的同题作业：大纲生成、自动排版、模板管理、Markdown 预览、全本地不留数据。适合当**起步骨架**读 |
| **[yuwenhui2020/PPT-Addin](https://github.com/yuwenhui2020/PPT-Addin)** | 43 | C# | MIT | VSTO + WebView2 覆盖层 | **不是 AI 项目，但是 COM 工程化最好的一份教材**：COM 调用重试、STA 封送、放映期键盘接管、WPS 注册白名单、WebView2 固定版部署、A/B 双槽热更新、自签名证书。做产品级插件必读 |

> 注：gitcode 上的 `yuwenhui2020/ppt-addin` 是上面这个仓库的镜像，不用重复看。

### B 类｜COM / MCP 实时控制：AI 工具层的最佳参考

| 项目 | ⭐ | 语言 | License | 机制 | 价值 |
|---|---:|---|---|---|---|
| **[ykuwai/ppt-mcp](https://github.com/ykuwai/ppt-mcp)** | 144 | Python | MIT | **Windows COM / macOS Apple Events，控制已打开的 PowerPoint** | **156 个工具**，是目前覆盖最全的 PowerPoint 工具清单；可直接抄"工具名 + 参数 + 返回结构"的设计 |
| **[sbroenne/mcp-server-powerpoint](https://github.com/sbroenne/mcp-server-powerpoint)** | 53 | C# | MIT | COM | 141 个操作，**export-to-verify**（导出图片回看确认效果）的思路很值得抄；C# 代码可直接并入 VSTO 项目 |
| **[Ayushmaniar/powerpoint-mcp](https://github.com/Ayushmaniar/powerpoint-mcp)** | 132 | Python | — | `pywin32` COM | 代码短，适合花半小时通读 COM 自动化骨架 |
| **[GongRzhe/Office-PowerPoint-MCP-Server](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server)** | 1863 | Python | MIT | `python-pptx`（**离线改文件，不驱动打开的窗口**） | 32 个工具、11 个模块，适合"生成/批量改文件"场景，不适合实时交互 |

### C 类｜生成型（离线产 pptx）：抄 prompt 与排版，不抄架构

| 项目 | ⭐ | 说明 |
|---|---:|---|
| **[icip-cas/PPTAgent](https://github.com/icip-cas/PPTAgent)** | 5306 | 中科院出品，两阶段"编辑式"生成：先分析参考 PPT 的版式与内容 schema，再逐页生成编辑动作。**思路最适合"让 AI 改现有模板"** |
| **[allweonedev/presentation-ai](https://github.com/allweonedev/presentation-ai)** | 3089 | Gamma 的开源替代，Web 端生成 + 主题系统，MIT |
| **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)** | 51948 | 文档/主题 → 原生可编辑 PPTX，目前 star 最高的同类项目 |
| **[iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)** | 33844 | C#，Apache-2.0，**单文件、不依赖安装 Office**，直接读写 docx/xlsx/pptx。可当作"没有 Office 的兜底引擎" |
| **[brycewang-stanford/many-ppt-skills](https://github.com/brycewang-stanford/many-ppt-skills)** | — | 227 个 AI 幻灯片项目的横向对比库（含路线决策树），选型时当索引查 |

### D 类｜DSH 生态里已跑通的（架构参考，非 PPT 插件本体）

| 项目 | 说明 |
|---|---|
| **[Mikuzjc/dsh-office-for-mso](https://github.com/Mikuzjc/dsh-office-for-mso)** | 通过 Office 加载项操控已打开的 Word/Excel/PPT，33 个动作 |
| **[svkoh/dsh-ms-office](https://github.com/svkoh/dsh-ms-office)** | 同类，**92 个动作**，`docs/CAPABILITIES.md` 的动作清单可直接当需求表 |
| **[@copylee/dsh-office](https://www.npmjs.com/package/@copylee/dsh-office)** | 走 Office COM 自动化，"改动实时出现在窗口里"，和你要的体验一致 |

---

## 3. 从这些项目里提炼的关键结论

### 3.1 架构上，几乎所有人最后都收敛到同一套

```
┌─────────────── PowerPoint 进程 ───────────────┐
│  COM Add-in (VSTO/C#)                          │
│   ├─ Ribbon 按钮                               │
│   ├─ CustomTaskPane                           │
│   │    └─ WebView2  ← React/Vue 侧边栏         │
│   └─ Bridge：JS ⇄ C#（postMessage / JSON-RPC） │
└───────────────────┬───────────────────────────┘
                    │ 工具调用（tool calling）
        ┌───────────▼───────────┐
        │  Agent Loop（C# 或独立  │
        │  Node/Python 进程）     │
        │  plan→act→observe→fix  │
        └───────────┬───────────┘
                    │ HTTPS + 流式
        ┌───────────▼───────────┐
        │ 大模型 API（OpenAI 兼容）│
        └───────────────────────┘
```

- **UI 一定在 WebView2 里**（React/Svelte），不要用 WinForms 画聊天框。
- **模型不放在 COM 进程里跑**：要么 C# 里异步 HTTP，要么独立本地进程（Node/Python）走 localhost，好处是崩溃不拖死 PowerPoint、调试方便、Python 生态（python-pptx、图像处理）可用。
- **工具层要薄且多**：不要给模型一个 `do_everything()`，而是 `list_slides / read_slide / set_text / add_shape / set_position / duplicate_slide / set_transition …`，每个工具做一件事、返回结构化 JSON。

### 3.2 "读上下文"是体验分水岭

大模型不知道你的 PPT 长什么样。成熟项目的做法一致：

1. **按需读，不整份塞**：先给模型目录级摘要（页数、每页标题、每页形状数与类型），模型再按 slide index 拉详情。
2. **读回来的是结构不是像素**：`list_slide_shapes` 返回 `{id, name, type, left, top, width, height, text}`。
3. **视觉校验**：`hewliyang/office-agents` 的 `screenshot_slide`、`sbroenne` 的 export-to-verify —— 改完导出 PNG 再喂给多模态模型自查。**这是让"几乎所有的逻辑"真的可靠的关键一步**，强烈建议第一版就做。

### 3.3 必须处理 COM 的脏活（这几个坑一定会踩）

| 坑 | 表现 | 做法（来自 PPT-Addin） |
|---|---|---|
| STA 线程 | 后台线程调 COM 崩 | 所有 COM 调用封送到 UI 线程（`Control.Invoke`） |
| PowerPoint 忙 | `RPC_E_CALL_REJECTED` / `RPC_E_SERVERCALL_RETRYLATER` | 包一层 `ComRetry`，指数退避重试约 10 秒 |
| 放映时焦点 | 侧边栏抢了方向键，翻页失灵 | 只放行字符键，方向键/ESC 交回 PowerPoint；必要时直接调 COM 翻页 |
| 修改未保存 | 用户误操作无法回退 | 提供 `Undo`（COM `Application.ActivePresentation.Application.CommandBars` 或先存快照副本） |
| WPS | 加载项不出现 | 需在 WPS 信任中心启用第三方 COM 加载项，并写 WPS 的注册表白名单 |
| 分发 | 用户装不上 | MSI + 代码签名 + VSTO Runtime 检测；可参考 A/B 双槽热更新 |

### 3.4 大模型侧的工程要点

- **BYOK + OpenAI 兼容协议**：一套 `baseURL + apiKey + model` 打通 DeepSeek / Qwen / Kimi / 豆包 / OpenRouter / Ollama，比给每家写适配器划算得多（`WPS-AI`、`office-agents` 都是这么做的）。
- **流式 + tool_calls 循环**：一轮里可能连续多次工具调用，要有最大轮数上限和"中途取消"。
- **写操作分级**：`WPS-AI` 的"预览确认 / 直接写入"两档、`it235` 的 Preview-First，本质都是**写前给 diff、写后可撤销**。这是敢让 AI 改生产 PPT 的前提。
- **Token 预算**：PPT 结构 JSON 很容易爆，工具返回要做截断（每页最多 N 个形状、文本截断 200 字）。
- **中文排版**：字号单位是 `pt`，PPT 里 `Font.Size` 直接就是磅；颜色是 BGR 不是 RGB（COM 里 `RGB()` 的顺序），这是新手第一晚就会踩的坑。

### 3.5 一个容易被忽略的取舍

**"在 PPT 里改"还是"改文件"？**

- 在 PPT 里改（COM）：用户能看见实时变化、能撤销、体验最好，但只能 Windows。
- 改文件（python-pptx / OOXML）：跨平台、可批量、可后台，但用户在编辑中会冲突。

`hewliyang/office-agents` 的折中是 **Office.js 拿结构 + OOXML 打补丁**；`GongRzhe` 一派是纯改文件；`ykuwai/ppt-mcp`、`sbroenne` 是纯驱动窗口。**你的"侧边栏交互"场景，选驱动窗口。**

---

## 4. 推荐落地方案

### 方案 A（推荐，覆盖最全）：C# VSTO + WebView2 + React + COM 工具层

```
PPT → VSTO Add-in (C#)
      ├─ Ribbon：打开/关闭 AI 侧边栏
      ├─ CustomTaskPane → WebView2 → React 聊天界面（流式渲染 tool 调用卡片）
      ├─ Bridge：WebView2 postMessage ⇄ C#（JSON-RPC）
      └─ ToolRegistry（C#）：40~60 个 COM 工具
             list_deck / read_slide / set_text / add_textbox / add_picture
             set_position / set_size / duplicate_slide / delete_slide / reorder
             set_transition / add_animation / apply_layout / set_notes
             screenshot_slide / undo
```

- 起步骨架直接读 **CoderZzxy/PowerPointCopilot** + **yuwenhui2020/PPT-Addin**（前者给你 AI 界面，后者给你 COM 与部署）。
- 工具清单照抄 **ykuwai/ppt-mcp**（156 个）挑前 50 个，参数结构照 **sbroenne** 的 C# 实现。
- Agent Loop 逻辑抄 **it235/office-ai-agent** 的 plan→act→observe→repair。
- 多模型适配抄 **hewliyang/office-agents** 的 BYOK 抽象。

### 方案 B（要跨 macOS / 零安装）：Office.js 加载项

- 直接 fork **hewliyang/office-agents**，把它的 `@office-agents/powerpoint` 包拿来改。
- 接受代价：动画、切换、部分母版操作做不到；靠 `edit_slide_xml` 这类 OOXML 工具补。
- 好处：`manifest.xml` 上传即用，SaaS 化最顺。

### 方案 C（最快验证，2 天出原型）：Python + pywin32 + 本地 Web

- `pywin32` 驱动 COM + FastAPI 后端 + 浏览器/WebView2 前端。
- 优点：不用碰 VSTO 签名和 MSI，迭代飞快，python-pptx 生态现成。
- 缺点：产品化时要换成 C# 壳（或保留 Python 作为本地 sidecar 进程）。

**建议路径**：先用方案 C 验证 3~5 个核心工具和 prompt 效果 → 再落到方案 A 做产品化。不要一上来就写 VSTO。

---

## 5. 选型速查

| 你的约束 | 选谁 |
|---|---|
| 必须 Windows + 深度改 PPT（动画/切换/母版） | **方案 A**：VSTO + COM |
| 必须支持 macOS | 方案 B：Office.js（能力打折） |
| 必须支持 WPS / 国产 Linux | WPS JS 加载项，参考 **WPS-AI** |
| 只想先验证想法 | 方案 C：pywin32 |
| 想接入 Claude/Cursor 而不是自己写侧边栏 | 做 MCP Server，抄 **ykuwai/ppt-mcp** |
| 只做"从文档生成新 PPT" | **PPTAgent** / **ppt-master** / **OfficeCLI**，与插件路线无关 |

---

## 6. 建议的下一步

1. **跑通一个最小闭环**（1~2 天）：Python + `pywin32`，实现 `read_deck` + `set_text` + `screenshot_slide` 三个工具，接 DeepSeek，看模型能不能改对一页。
2. **定工具清单**（半天）：从 `ykuwai/ppt-mcp` 的 156 个里砍到 40 个，按"读 / 写 / 布局 / 放映 / 校验"分组。
3. **定 UI 形态**（半天）：侧边栏是"聊天 + 工具卡片"，还是"聊天 + 幻灯片缩略图导航"——后者体验好很多。
4. **再决定壳**：验证通过后上 VSTO，此时只是把工具层从 Python 翻成 C#，逻辑不变。

---

## 附：一句话记住每个项目的作用

- **it235/office-ai-agent** — 和我目标最像的成品，抄 Agent Loop 和上下文读取。
- **hewliyang/office-agents** — 抄 BYOK 抽象、工具定义、截图自校验。
- **ykuwai/ppt-mcp** — 抄"PPT 到底能被拆成多少个工具"。
- **sbroenne/mcp-server-powerpoint** — 抄 C# COM 工具实现与 export-to-verify。
- **yuwenhui2020/PPT-Addin** — 抄 WebView2 侧边栏、COM 重试、WPS 适配、安装更新。
- **CoderZzxy/PowerPointCopilot** — 抄最小可行的 C# + WebView2 + 多模型骨架。
- **lewis-hui1202/WPS-AI** — 抄多模型路由、工具调用、写操作确认机制。
- **icip-cas/PPTAgent** — 抄"基于参考模板的编辑式生成"。
