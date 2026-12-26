---
name: software-tutorial-ppt
description: 用于制作面向小白的软件操作教学 PPT。全程由 Agent 实时操作软件并自动在每个动作前后各截一张图，用户不参与截图过程；演示所需数据与样例文件由本技能自动随机生成，不向用户索取；每一步都必须配有操作前截图、操作后截图和明确的操作说明，并用黄色粗框标出本步首个操作目标、用红色框标出操作后的变化结果（均为可在 PowerPoint 中二次编辑的原生形状），每个业务场景结束后还展示真实任务结果页，按步骤推进直至任务结束，生成带步骤编号、前后对比、双色标注与场景结果展示的 .pptx 文件。支持用一份 target.json 配置适配任意桌面软件或网页，桌面走 Win32 像素坐标、网页走 Playwright DOM 定位并自动按元素边界画黄框。当用户需要制作每一步操作讲明白的教学 PPT、每步操作都要有截图清晰明了的教程、或制作面向新手的软件教学课件时使用本技能。
compatibility: Requires Python 3.10+, python-pptx and Pillow; Playwright optional for browser mode; Windows only for desktop capture mode.
metadata:
  author: software-tutorial-ppt contributors
  origin: WorkBuddy
---

# 软件操作教学 PPT 生成器

## Overview

将一次软件操作任务拆解为连续、可观察的单步动作，由 Agent 实时操作软件并在每个动作前后自动采集「操作前 / 操作后」真实截图，标明具体进行了什么操作，直至任务完成，最后输出一份面向零基础读者的 `.pptx` 教学课件。

## 不可妥协的硬性要求

- **唯一采集模式**：截图一律采用「实时采集模式」——由Agent边操作软件边自动截图，用户不参与任何截图动作；不向用户索取截图，也不要求用户按步骤自行操作供截图。
- **自动执行优先**：实时操作与截图优先使用宿主提供的会话级计算机控制 / 桌面控制能力；若未启用，直接使用 `scripts/win32_capture.py` 调用本机 Windows 截图与输入接口（已内置，无需用户参与）。
- **演示数据自给**：演示任务需要表格、文档、图片或批量文件时，先运行 `scripts/generate_demo_data.py` 随机生成结构真实的演示文件（含刻意植入的重复行、缺失值、异常值），用生成的真实路径继续操作；**不向用户索取数据或文件，也不中断流程询问「有没有样例文件」**。在步骤文案与 README 中注明数据为模拟演示样例，避免误认为真实业务数据。
- **一步一页**：每个步骤独占一页，一次只讲一个可观察动作，禁止把多个动作合并到一页。
- **截图成对**：每一步必须同时具备 `before`（操作前）与 `after`（操作后）两张真实截图，缺一不可。
- **双色标注（强制）**：`before`（操作前）截图用**黄色粗框**标出本步即将操作的位置（要点击的按钮、菜单、输入框等），`after`（操作后）截图用**红色框**标出发生变化 / 出现结果的位置。操作前黄框遵循**第一动作锚定**：默认只框本步在 `before` 画面中实际执行的**第一个动作**的位置，由 `before_highlight`（归一化 `[x, y, w, h]`，可多个）、`before_action_point` 或 `before_action_points`（归一化点击中心 `[x, y]`，自动扩展成控件框）指定；多动作步骤不得把黄框放到「下一个页面才会出现」的目标上。操作后红框默认由 `scripts/annotate_screenshots.py` 对比前后截图自动定位，也可用 `after_highlight` 指定坐标。黄框 / 红框默认作为**可编辑的 PowerPoint 原生形状**叠加在未改动截图上，禁止交付缺框的步骤页。
- **说明明确**：每一步必须写明「进行了什么操作」（动作 + 目标位置 + 预期结果），并写清「完成后你应该看到什么」。
- **直到结束**：步骤列表必须覆盖从起点到「本次任务结束」的全部关键动作，包含最后的保存 / 确认 / 结果验证；不得中途截断。多场景 / 多任务教学还须为每个场景补一张**场景结果页**（真实结果截图 + 交付物与核对要点），让学员看到真实产出，而不是只看到「已提交 / 准备中」。
- **结果可核验**：场景结果截图必须等任务真正完成后再采集，用可靠完成判据轮询确认（详见 `references/workflow.md` §4.3），禁止固定死等或把「执行中 / 待确认」当结果；若遇额度限制等异常导致对话收尾中断但交付文件已真实生成，可用交付文件预览降级并如实标注，不得伪装成正常完成画面。
- **禁止伪造**：缺少真实截图时，不得用文字描述、示意图或 AI 生成的假界面图替代；不得把同一张图片同时当作 before 和 after。自动操作与截图均不可用时，中止执行并告知原因，不得转嫁截图工作给用户。

## 工作流决策树

1. 用户给出任务目标（无论是否已有步骤草稿）→ 从「步骤 1」开始，全程采用实时采集模式。
2. 任务涉及具体数据或文件，且用户未提供 → 立即运行 `scripts/generate_demo_data.py` 生成随机演示数据，不向用户索取。
3. 会话级计算机控制能力未启用 → 使用 `scripts/win32_capture.py` 通过本机 Win32 接口自动操作与截图。
4. 目标为网页 / Web 应用 → 优先使用 `scripts/browser_capture.py`（Playwright DOM 定位）配合 `scripts/capture_session.py --target <target.json>`，按元素边界自动画黄框，不受窗口缩放影响。
5. 换一个软件或网页时 → 复制 `assets/target_template.json` 写一份目标配置（坐标或选择器、步骤剧本、完成判据、演示数据），用 `--dry-run` 检查后一键采集，不重写内核脚本。
6. 会话级能力与本机脚本均不可用 → 立即停止并说明原因，不改用用户截图，不伪造截图。
7. 用户要求修改已有教学 PPT 的某一步 → 重新实时操作该步并采集新的前后截图，再回到「步骤 5」。

## 步骤 1：锁定任务边界与采集环境

- 确认软件名称与版本、操作系统、具体要完成的任务，以及「本次任务结束」的判定标志（例如文件已保存、设置已生效、结果已导出）。
- 判断演示是否需要输入数据或样例文件；需要时直接运行 `python scripts/generate_demo_data.py --domain <research|agriculture|generic> --out <demo_data目录>`，把输出目录与 `manifest.json` 中的真实文件路径写进步骤指令，不向用户要数据或文件。
- 确认实时采集环境就绪：目标软件可启动；优先检查会话级计算机控制 / 桌面控制 / 浏览器操作能力，未启用则改用 `scripts/win32_capture.py`（Windows 本机 DPI 感知截图 + 鼠标键盘输入）。用户不参与截图过程。
- 用 `python scripts/win32_capture.py windows` 列出可见窗口，确认目标软件窗口标题与屏幕坐标范围。
- 输出一份「步骤清单草案」（编号 + 每步一句话动作），让用户确认任务范围后即开始自动执行；用户只确认目标与范围，不参与截图过程。

## 步骤 2：拆解步骤

- 按「一次只做一个可观察动作」拆分，例如「点击左上角『文件』菜单」与「选择『新建项目』」应拆为两步（除非用户要求精简）。
- 每一步都要能明确回答三件事：操作前界面处于什么状态、执行了什么动作、操作后界面发生了什么变化。
- 保证状态连续性：第 N 步的 `after` 画面应当与第 N+1 步的 `before` 画面一致或自然衔接。
- 步骤数量较多时，按阶段分组（如「准备 → 核心操作 → 保存与验证」），但编号仍连续递增。

## 步骤 3：实时采集并配对截图（用户不参与）

对每一步严格按以下时序执行，不得跳过或颠倒：

1. **动作前截图**：在执行本步动作之前立即截屏，保存为 `screenshots/stepXX_before.png`。
2. **执行动作**：通过计算机控制能力或本机输入接口完成该步唯一动作。
3. **动作后截图**：待界面变化稳定后立即截屏，保存为 `screenshots/stepXX_after.png`。
4. **即时核对**：确认两张图确有可见差异、画面未跑偏、未出现意外弹窗；若动作未生效或截图异常，重做该步并覆盖这两张图，再进入下一步。
5. **连续推进**：保持第 N 步的 `after` 与第 N+1 步的 `before` 状态连续，直接将当前界面作为下一步起点。

使用 `scripts/win32_capture.py` 时的典型命令序列（每条命令输出一行 JSON）：

```bash
python scripts/win32_capture.py focus --window "软件窗口标题"
python scripts/win32_capture.py before --step 1 --dir screenshots --window "软件窗口标题"
python scripts/win32_capture.py click 320 180
python scripts/win32_capture.py type "要输入的文字"
python scripts/win32_capture.py hotkey "ctrl+s"
python scripts/win32_capture.py after --step 1 --dir screenshots --window "软件窗口标题"
```

- 省略 `--window` 时截取全屏；指定 `--window` 时按标题子串匹配并截取该窗口矩形，适合聚焦单个软件。
- `click` 坐标来自 `windows` 返回的窗口矩形与截图中的实际位置；`type` 支持中文；`hotkey` 支持 `ctrl+s`、`alt+f4`、`enter` 等组合。
- 动作后若有加载或动画，先用 `wait 0.5` 等待稳定再截 `after` 图。

**配置驱动的通用采集（推荐用于适配新软件 / 网页）**：把目标软件写成一份 `target.json`（字段见 `references/target-schema.md`），由 `scripts/capture_session.py` 按同一时序自动完成全部步骤：

```bash
python scripts/capture_session.py --target <target.json> --dry-run   # 只生成 steps.json 检查配置
python scripts/capture_session.py --target <target.json> --build     # 真实采集 + 校验 + 生成 PPT
python scripts/capture_session.py --target <target.json> --start-step 5 --max-step 7 --build
```

- `mode: "desktop"` 走 `win32_capture.py` 的像素坐标（`coords` / `anchors`）；`mode: "browser"` 走 `browser_capture.py` 的 Playwright DOM 定位器（`locators`），并用元素 bounding box 自动生成黄框。
- 两种模式共用 `completion` 完成判据（像素圆钮消失 / 选择器出现或消失 / 状态文本），结果步骤不会把「执行中」当结果。
- 配置内所有文本统一填充占位符，结果页文案同样参与，`validate_steps.py` 会拦截未替换的 `{UPPER_CASE}` 残留。

命名与质量要求：

- 统一命名 `screenshots/step01_before.png`、`screenshots/step01_after.png`，编号补零至两位，与步骤 `id` 一一对应。
- 截图保持同一窗口范围与相近分辨率，包含执行动作所需的菜单、按钮、状态栏或结果提示；必要时聚焦裁剪到关键区域，但不得裁掉定位信息。
- 双色标注：操作前用黄色粗框标出「即将点击 / 输入的位置」，操作后用红色框标出「变化 / 结果」。黄框坐标来自采集时记录的操作点 `before_action_point` 或 `before_highlight`（默认尺寸 `[0.17, 0.072]`，可用 `before_box_size` 调整）；红框由 `scripts/annotate_screenshots.py` 自动检测前后差异绘制（每图最多 3 个，优先框选操作后新增的可见内容，自动过滤闪烁状态点与消失的提示卡），也可用 `after_highlight` 覆盖。
- 逐张核对：图片能正常打开、不是空白或全黑、before 与 after 确实存在可见差异；生成 PPT 后抽查红框是否准确落在强调区域，必要时补写坐标重生成。

## 步骤 4：编写步骤数据

- 复制 `assets/steps_template.json` 到工作目录，按 `references/step-schema.md` 的字段规范填写封面信息、全部步骤与场景结果页。步骤含 `title`、`action`、`before`、`after`、`after_note`，可选的 `before_note`、`tip`、`before_highlight` / `before_action_point` / `before_action_points`、`before_highlight_policy`、`after_highlight`、`highlight_label`）。`after_highlight` 留空或写 `"auto"` 即自动在操作后截图标红框；写 `"none"` 表示不画框。
- 多场景教学在顶层 `results` 数组中逐场景填写结果页（`scene`、`title`、`after_step`、`screenshot`、`summary`、`outputs`、`checks`）：`after_step` 指向该场景最后一步编号，结果页会紧跟该步骤插入；`screenshot` 必须是**任务执行完成后的真实界面截图**（如生成的文件、汇总结果、任务已完成状态），不能复用「准备中 / 待确认」的截图。可直接写 `before` 配合 `after_highlight: "auto"` 自动框选结果区域，或用 `after_highlight` 指定坐标。
- 图片路径相对 JSON 文件所在目录解析，也支持绝对路径。
- 步骤文案与 `results` 的 `summary` / `outputs` / `checks` 若用占位符编写，必须统一用场景配置 `.format(**values)` 填充，避免 `{PPT_SUMMARY}` 之类字面占位符出现在成品页上；校验器会检查这一类残留。
- 运行完整性校验：

```bash
python scripts/validate_steps.py <steps.json>
```

- 校验未通过时逐项修复，直到报告「全部检查通过」；严禁绕过校验直接生成 PPT。

## 步骤 5：生成 PPT

- 运行生成脚本：

```bash
python scripts/build_tutorial_ppt.py <steps.json> [--output <result.pptx>]
```

- 脚本依赖 `python-pptx` 与 `Pillow`（用于自动检测前后差异定位红框）；缺失时按脚本提示执行 `python -m pip install python-pptx Pillow`。
- 默认以**可编辑的 PowerPoint 原生形状**叠加黄框 / 红框（原截图不改动，学员可在 PPT 中直接移动、缩放、改色或删除）；如需把框烧录进 PNG 副本，可加 `--raster-annotation`；只需关闭自动红框时用 `--no-auto-highlight`。
- 若需单独导出带双色框的截图，可运行 `python scripts/annotate_screenshots.py <steps.json>`，默认输出到 `screenshots_annotated/`；`build_tutorial_ppt.py` 已内置定位逻辑，无需预先标注。
- 版式、字号、配色与面向小白的文案规则遵循 `references/slide-design.md`：16:9、封面、目录、每步一页（左「操作前」右「操作后」，前黄后红双色标注 + 底部操作说明）、按 `after_step` 插入的场景结果页、任务完成页。
- 生成后自检页数与内容：页数应为 `3 + 步骤数 + 结果页数`（封面 + 目录 + 步骤页 + 场景结果页 + 完成页），并抽查渲染效果确认图片未变形、未溢出、中文正常显示、黄框落在操作目标上、红框落在变化结果上。

## 步骤 6：交付与迭代

- 交付 `.pptx` 文件，并附上步骤总数、场景结果页数、截图总数、以及「任务结束」达成情况。
- 用户反馈某步不清楚时，只重新实时操作该步、替换对应截图与数据，重新校验并生成，不必重做全篇。
- 若发现黄框偏移，先核对是否为多动作步骤：黄框应锚定 `before` 画面中的第一个动作（`before_action_points` 默认只取首点），不要为特定步骤编号写死跳过逻辑；若发现结果页缺失，检查 `results` 的 `screenshot` 与 `after_step` 是否已填写并指向真实完成画面。
- 局部返工用采集脚本的 `--start-step` / `--max-step` 只重采受影响区间并合并步骤数据，不重跑全篇；任务完成判据、浮动按钮定位与额度降级规则见 `references/workflow.md` §4.3。

## Resources

### scripts/
- `generate_demo_data.py`：按领域（科研 / 农业管理 / 通用）随机生成结构真实的演示文件（XLSX、CSV、DOCX、PDF、Markdown、PNG），刻意植入重复行、缺失值、异常值与格式不一致，附 `manifest.json` 与 `README_演示数据说明.txt`；仅依赖标准库（PNG 可选 Pillow），可指定 `--seed` 复现。
- `win32_capture.py`：Windows 本机实时采集与操作接口，支持窗口枚举、DPI 感知全屏/窗口截图、步骤前后自动命名、窗口激活、鼠标点击、中文输入与快捷键；全部输出 JSON 行。
- `validate_steps.py`：纯标准库，校验步骤编号连续性、操作说明非空、前后截图成对存在且不相同、双色标注字段合法性、场景结果页截图与 `after_step` 有效性、未替换的模板占位符、覆盖到任务结束；发现缺失时逐条列出。
- `annotate_screenshots.py`：在操作前截图绘制黄色粗框标出操作位置（支持 `before_highlight`、`before_action_point` / `before_action_points`、`before_box_sizes`、`before_highlight_policy`，默认只框第一个动作点），对比前后截图定位变化并在操作后截图绘制红色圆角框；支持多框、可选标签，可独立运行或由生成脚本调用。
- `build_tutorial_ppt.py`：读取步骤 JSON 生成封面、目录、逐步对比页、按 `after_step` 插入的场景结果页与完成页；默认以原生可编辑 PPT 形状叠加黄框 / 红框（`--raster-annotation` 可切换位图烧录），自动等比适配图片。
- `browser_capture.py`：可选依赖 Playwright 的浏览器采集后端。提供 DOM 定位器（支持 `first` 去重）、元素 bounding box 转归一化坐标、前后截图、点击（支持 `modifiers` 修饰键如 Alt）/ 输入 / 等待、`ready_selector` 就绪判定与完成判据轮询；自动捕获下载到 `download_dir` 供结果页引用，`downloads` 命令可列出；`check` 自检依赖，`serve --target` 以 JSON 行协议维持长驻会话。本机 Edge/Chrome 用 `channel` 启动，无需下载浏览器。
- `capture_session.py`：配置驱动的通用编排器。读取 `target.json`（`desktop` 或 `browser` 模式），自动执行 before → 动作 → after → 差异自检，统一填充占位符、生成 `steps.json` 与 `results[]`，支持 `--dry-run`、`--start-step` / `--max-step`、`--build`。

### references/
- `workflow.md`：步骤拆解粒度、实时采集时序与命令、双色标注与场景结果页规范、等待任务完成的可靠判据与额度降级（§4.3）、完整性验收清单、坐标校准实战经验与常见异常处理。
- `slide-design.md`：面向小白的版式、字号、配色、高亮标注与文案规范。
- `step-schema.md`：步骤 JSON 字段说明与完整示例。
- `target-schema.md`：目标配置（适配任意软件 / 网页）的字段、两种模式、完成判据、动作类型与运行流程。

### assets/
- `steps_template.json`：可直接复制填写的步骤数据模板。
- `target_template.json`：可直接复制填写的目标配置模板。
- `targets/workbuddy.json`、`targets/browser_demo.json`、`targets/diagrams_net.json`：桌面、浏览器入门与真实网页（draw.io 流程图 + PNG 导出）的完整示例配置。
- `demo_page.html`：浏览器示例用的本地演示页面（输入框、按钮、处理中提示与结果区）。
