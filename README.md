# software-tutorial-ppt

> 面向零基础读者的「软件操作教学 PPT」生成器：每个动作前后各一张真实截图，黄色框标出本步要点的位置，红色框标出操作后的变化，每个场景再补一张真实结果页，最后输出可在 PowerPoint 里二次编辑的 `.pptx` 课件。
>
> An [Agent Skills](https://agentskills.io/specification)-compatible skill (and a set of standalone Python scripts) that turns a real software session into a step-by-step tutorial deck with before/after screenshots, editable highlight shapes, and verified scenario results. Works with WorkBuddy, Claude Code, ChatGPT/Codex, Cursor, GitHub Copilot, VS Code and other compatible agents.

## 它解决什么问题

做软件教程最费力的不是写文字，而是**把每一步操作讲明白**：在哪点、点完变成什么样、做完之后拿到什么结果。这个 skill 把这些变成一条可复用的流水线：

1. **实时采集**：由Agent边操作软件边自动截图，用户不参与截图过程、不提供任何截图。
2. **一步一页**：每个可观察动作独占一页，包含操作前 / 操作后两张真实截图和明确的动作说明。
3. **前黄后红**：`before` 图用黄色粗框标出**本步第一个动作**的目标控件；`after` 图用红色框标出发生变化的位置。两种框都是 **PowerPoint 原生形状**，不是烧进图片的像素，可以直接在 PowerPoint 里拖动改框。
4. **场景结果页**：每个业务场景结束后插入一页真实结果截图 + 交付物与核对要点，不让教程停在「已提交 / 准备中」。
5. **演示数据自给**：需要表格、文档、批量文件做演示时，自动随机生成结构真实的样例文件（含重复行、缺失值、异常值），不向用户索取数据。
6. **配置驱动适配任意软件**：写一份 `target.json` 即可换目标，桌面软件走 Win32 像素坐标，网页走 Playwright DOM 定位并自动按元素边界画黄框。

## 仓库结构

```
software-tutorial-ppt/
├── SKILL.md                     # skill 入口：硬性规则 + 完整工作流（Agent Skills 读取此文件）
├── README.md                    # 本文件
├── LICENSE                      # MIT
├── requirements.txt             # 最小依赖
├── .gitignore
├── assets/
│   ├── steps_template.json      # steps.json 模板
│   ├── target_template.json     # target.json 模板（配置驱动）
│   ├── demo_page.html           # 本地静态演示网页（浏览器模式练手用）
│   └── targets/
│       ├── workbuddy.json       # 桌面软件示例：WorkBuddy
│       ├── browser_demo.json    # 浏览器示例：本地演示页
│       └── diagrams_net.json    # 浏览器示例：draw.io 流程图（完整 10 步实战配置）
├── references/
│   ├── workflow.md              # 实时采集协议、等待任务真正完成、验收清单、异常处理
│   ├── step-schema.md           # steps.json 字段规范
│   ├── target-schema.md         # target.json 字段规范
│   └── slide-design.md          # 版式与页面设计规范
├── scripts/
│   ├── capture_session.py       # 统一编排：before → ops → after → 校验 → 生成 PPT
│   ├── win32_capture.py         # Windows 截图 / 鼠标键盘（JSON 行协议）
│   ├── browser_capture.py       # Playwright 浏览器会话（JSON 行协议）
│   ├── generate_demo_data.py    # 随机演示数据（research / agriculture / generic）
│   ├── annotate_screenshots.py  # 双色框坐标解析与差异检测
│   ├── build_tutorial_ppt.py    # 生成 .pptx（原生形状标注）
│   └── validate_steps.py        # 步骤 / 截图 / 占位符校验
└── examples/
    ├── drawio-flowchart-tutorial.pptx   # 完整示例成品（15 页）
    └── showcase/                        # README 用示例截图
```

## 安装

### 作为 Agent skill（推荐）

仓库根目录本身就是一个合法的 skill 目录（符合 [Agent Skills 规范](https://agentskills.io/specification)：`name` 与目录名一致、只依赖 `name` + `description` 两个必需字段、`SKILL.md` 正文 <500 行），克隆到对应产品的用户级 skills 目录即可：

| 产品 | 用户级 / 项目目录 | 调用方式 |
| --- | --- | --- |
| WorkBuddy | `~/.workbuddy/skills/software-tutorial-ppt` | `@skill:software-tutorial-ppt` |
| Claude Code / Claude | `~/.claude/skills/`、`.claude/skills/` | `/software-tutorial-ppt` |
| ChatGPT / Codex | `~/.agents/skills/`、`<repo>/.agents/skills/` | `$software-tutorial-ppt`、`/skills` |
| Cursor | `~/.cursor/skills/`、`~/.agents/skills/` | `/` 或 `@` 选技能 |
| GitHub Copilot / VS Code | `~/.copilot/skills/`、`~/.agents/skills/`、`.github/skills/` | `gh skill` |
| Gemini CLI / Kiro / Windsurf 等 | `~/.gemini/skills/`、`~/.kiro/skills/`、`.windsurf/skills/` | 各自语法 |

以 WorkBuddy 为例：

```bash
git clone https://github.com/<your-name>/software-tutorial-ppt.git \
  ~/.workbuddy/skills/software-tutorial-ppt
```

Windows 上对应 `%USERPROFILE%\.workbuddy\skills\software-tutorial-ppt`。`.agents/skills/` 正成为跨厂商公共位置，但各产品的发现目录并不统一，以各自官方文档为准。装入后直接说出需求（例如「做一个面向小白的软件教学 PPT，每一步都要有截图」）即可由 `description` 自动触发；`@skill:` 是 WorkBuddy 特有语法。

**不实现该规范的产品**（自研 agent、只支持规则文件的框架）：把 `SKILL.md` 正文连同需要的 `references/*.md` 放进 system prompt 或 `AGENTS.md`，或用 `npx openskills` / `npx skills` 这类加载器转换；代价是失去按需加载与自动触发。

### 作为独立脚本使用

```bash
git clone https://github.com/Jariama/software-tutorial-ppt.git
cd software-tutorial-ppt
python -m pip install -r requirements.txt
```

依赖很少：

| 依赖 | 用途 | 是否必需 |
| --- | --- | --- |
| `python-pptx` | 生成 `.pptx` | 必需 |
| `Pillow` | 截图、前后差异检测、标注 | 必需 |
| `playwright` | 浏览器 / 网页模式 | 仅浏览器模式 |

平台：Python 3.10+。桌面采集模式依赖 Windows（Win32 API、DPI 感知截图）；浏览器模式跨平台，可用本机已安装的 Edge / Chrome（`channel: "msedge"`），无需额外下载浏览器内核。

## 快速开始

### 路径 A：在 WorkBuddy 会话里

### 路径 A：在兼容 Agent Skills 的宿主里

WorkBuddy 用 `@skill:software-tutorial-ppt`，Claude Code 用 `/software-tutorial-ppt`，Codex 用 `$software-tutorial-ppt`，Cursor 用 `/` 或 `@` 选技能：

```
@skill:software-tutorial-ppt 用这个 skill 做一个 PPT，
我需要用 https://app.diagrams.net/?src=about 生成一个流程图
```

任何宿主都走同一套流程：判断目标类型 → 生成演示数据（如需要）→ 逐步实时采集与截图 → 校验 → 生成 PPT。
### 路径 B：配置驱动，适配新软件 / 新网页

复制 `assets/target_template.json`，填好目标信息后用一条命令跑完全流程：

```bash
# 只生成 steps.json 检查配置，不做真实采集
python scripts/capture_session.py --target assets/targets/diagrams_net.json --dry-run

# 真实采集 + 校验 + 生成 PPT
python scripts/capture_session.py --target assets/targets/diagrams_net.json --build

# 断点续跑 / 限定步数
python scripts/capture_session.py --target assets/targets/diagrams_net.json \
  --start-step 6 --max-step 8 --build
```

浏览器模式建议先自检环境：

```bash
python scripts/browser_capture.py check
```

### 路径 C：手动调用底层命令

`win32_capture.py` 每条命令输出一行 JSON，便于被上层 agent 解析：

```bash
python scripts/win32_capture.py windows
python scripts/win32_capture.py focus --window "软件窗口标题"
python scripts/win32_capture.py before --step 1 --dir screenshots --window "软件窗口标题"
python scripts/win32_capture.py click 320 180
python scripts/win32_capture.py type "要输入的文字"
python scripts/win32_capture.py hotkey "ctrl+s"
python scripts/win32_capture.py wait 0.5
python scripts/win32_capture.py after --step 1 --dir screenshots --window "软件窗口标题"
```

采集完成后独立校验与生成：

```bash
python scripts/validate_steps.py steps.json
python scripts/build_tutorial_ppt.py steps.json --output 教程.pptx
# 可选：把标注烧进位图副本（默认是可编辑的原生形状）
python scripts/build_tutorial_ppt.py steps.json --raster-annotation
```

## `target.json` 关键字段

完整规范见 [`references/target-schema.md`](references/target-schema.md)。

| 字段 | 说明 |
| --- | --- |
| `mode` | `desktop`（Win32 坐标）或 `browser`（Playwright DOM 定位） |
| `coords` / `anchors` | 桌面模式的屏幕坐标与锚点校准 |
| `locators` | 浏览器模式的元素定位：`selector` / `role` / `text` / `label`，支持 `first: true` 规避 strict mode |
| `ready_selector` / `ready_timeout` | 等待目标页面真正加载完成 |
| `steps` | 步骤剧本，含 `before_action_point(s)`、`before_highlight`、`ops`、`after_highlight` |
| `completion` | 可靠完成判据：`min_wait` / `poll` / `stable_checks` / `max_wait`，避免把「执行中」当结果 |
| `results` | 场景结果页内容，支持 `{PLACEHOLDER}` 模板变量 |
| `demo_data` | 自动生成演示文件的 domain / scenario / seed |
| `download_dir` / `accept_downloads` | 浏览器模式下捕获下载产物 |

`steps.json` 的字段（编号、成对截图、双色框坐标、结果页插入位置等）见 [`references/step-schema.md`](references/step-schema.md)，版式约定见 [`references/slide-design.md`](references/slide-design.md)。

## 不可妥协的规则

这些约束写死在 `SKILL.md`，也在 `validate_steps.py` 里做自动校验：

- 截图只允许「实时采集」，不向用户索取截图，也不用文字、示意图或 AI 生成的假界面图替代真实截图。
- 每一步必须有成对的 `before` / `after`，且两张图不能是同一张。
- 黄框只标**本步在 before 画面中实际执行的第一个动作**的位置；不能标到「下一个页面才出现」的目标上。
- 红框只出现在 `after` 图，标出真实变化；框默认是可编辑的 PowerPoint 原生形状。
- 结果页必须等任务**真正完成**后采集，用完成判据轮询确认，禁止固定死等。
- 任何未替换的 `{UPPERCASE}` 模板占位符（如 `{PPT_SUMMARY}`）都会导致校验失败，避免占位符出现在成品里。
- 演示数据在文案中会注明是模拟样例，避免被误认为真实业务数据。

## 示例成品

`examples/drawio-flowchart-tutorial.pptx`：以 [draw.io](https://app.diagrams.net/?src=about) 为例的完整教学课件，10 个步骤 / 20 张 1600×1100 截图 / 2 张场景结果页，覆盖 DOM 定位、Alt+单击插入并自动连接节点、中文输入、另存为 PNG 下载捕获与结果展示。对应的采集配置就是 [`assets/targets/diagrams_net.json`](assets/targets/diagrams_net.json)，可以直接照着改成别的目标。

## 已知限制

- 桌面模式是 Windows 专属；macOS / Linux 请用浏览器模式或自行实现截图后端。
- 桌面坐标与分辨率、缩放、窗口位置相关，换环境需要重新校准 `coords` / `anchors`（配置里提供锚点校准）。
- 网页模式对动态渲染的页面需要合理设置 `ready_selector` 与稳定等待；`first: true` 用于重复 `aria-label` 的场景。
- 目标软件本身若有额度限制、登录态或网络依赖，可能影响采集；skill 要求如实标注降级情况，不伪装成正常完成画面。

## 致谢
- [Agent Skills 规范](https://agentskills.io/specification)（现由 Linux Foundation 旗下 AAIF 托管）：SKILL.md 格式与渐进式披露约定。
- [anthropics/skills](https://github.com/anthropics/skills) 的 `skill-creator`：skill 结构与初始化 / 校验约定。
- 开源标注实践（如 `screen-manual`）中用 **PowerPoint 原生形状**做标注、便于二次编辑的思路。
- [python-pptx](https://github.com/scanny/python-pptx)、[Pillow](https://python-pillow.org/)、[Playwright](https://playwright.dev/)、[draw.io](https://github.com/jgraph/drawio)。

## License

[MIT](LICENSE) — 见 LICENSE 文件。
