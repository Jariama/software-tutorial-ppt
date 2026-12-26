# 目标配置（target.json）字段规范

配置驱动是适配任意软件 / 网页的推荐方式：**一份 `target.json` 描述一个被教学的目标**，通用编排器 `scripts/capture_session.py` 负责实时采集时序、占位符填充、步骤数据生成与 PPT 构建。桌面软件与网页共用同一份 schema，仅 `mode` 与定位方式不同。

模板：`assets/target_template.json`；可直接参考的示例：`assets/targets/workbuddy.json`（桌面）、`assets/targets/browser_demo.json`（浏览器入门）、`assets/targets/diagrams_net.json`（真实网页 draw.io 流程图 + PNG 导出，见 `workflow.md` §3.2）。

## 1. 两种模式

| `mode` | 后端 | 定位方式 | 适用场景 |
| --- | --- | --- | --- |
| `desktop`（默认） | `scripts/win32_capture.py` | `window` 标题子串 + `coords` 像素坐标 + `anchors` 归一化控件框 | 任意 Windows 桌面软件（含 Electron 应用） |
| `browser` | `scripts/browser_capture.py serve`（Playwright） | `locators` DOM 选择器 / role / text / label | 网页应用、Web 后台、在线工具 |

浏览器模式优先：按 DOM 元素取 bounding box 生成黄框，**不受窗口缩放、DPI、像素偏移影响**；桌面模式只能靠像素坐标，分辨率或窗口状态变化需重新校准（见 `workflow.md` §6）。

浏览器依赖为**可选**：`python -m pip install playwright`，本机已装 Edge / Chrome 时用 `channel` 启动，无需执行 `playwright install` 下载浏览器；也可用 `executable_path` 指定浏览器可执行文件。`python scripts/browser_capture.py check` 可自检。

## 2. 顶层字段

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `name` | 否 | 目标标识，便于区分多份配置 |
| `mode` | 否 | `desktop` / `browser`，默认 `desktop` |
| `software` / `version` / `os` | 推荐 | 写在封面「适用环境」；同时注入占位符 `SOFTWARE` / `VERSION` / `OS` |
| `title` / `subtitle` / `goal` / `output` | 推荐 | 封面标题、副标题、任务结束标志、输出 PPT 文件名（也注入 `GOAL`） |
| `window` | desktop 推荐 | 窗口标题子串，用于 `focus` 与 `--window` 截图 |
| `screen` | 否 | 屏幕 / 视口尺寸 `[w, h]`，归一化坐标基准；browser 缺省时取 `browser.viewport` |
| `browser` | browser 必填 | 见 §3 |
| `demo_data` | 否 | `{domain, scenario, seed, out}`，采集前自动调用 `generate_demo_data.py`，不向用户索取数据 |
| `values` | 否 | 自定义占位符字典，键不区分大小写地注入大写形式 |
| `coords` | desktop | 命名像素坐标 `{"new_task": [160, 222]}` |
| `anchors` | desktop | 命名归一化控件框 `{"new_task": [x, y, w, h]}`，黄框优先取它 |
| `locators` | browser | 命名 DOM 定位器，见 §3 |
| `before_box_size` | 否 | 无 anchors 时由坐标扩展的默认框 `[w, h]`，默认 `[0.17, 0.072]` |
| `completion` | 结果步必填 | 完成判据，见 §4 |
| `steps` | 是 | 步骤剧本数组，见 §5 |

自动注入的占位符：`DEMO_DIR`（演示数据目录绝对路径）、`SOFTWARE`、`VERSION`、`OS`、`GOAL`，加上 `values` 中的键。**步骤文案、动作文本与 `results` 的 `summary` / `outputs` / `checks` 统一走 `.format(**values)`**，`validate_steps.py` 会拦截未替换的 `{UPPER_CASE}` 残留。

## 3. 浏览器配置与定位器

```json
"browser": {
  "channel": "msedge",
  "start_url": "demo_page.html",
  "viewport": [1440, 900],
  "headless": false,
  "settle": 600,
  "ready_selector": "#q",
  "ready_timeout": 60000,
  "timeout": 10000,
  "download_dir": "downloads"
},
"locators": {
  "input": {"selector": "#q"},
  "submit": {"role": "button", "name": "开始整理"},
  "result": {"text": "整理完成", "exact": false},
  "shape": {"selector": "a.geItem[aria-label=\"Process\"]", "first": true}
}
```

- `channel`：`msedge` / `chrome` / `chromium`；也可用 `executable_path` 直接指定浏览器。
- `start_url`：支持 `https://`、`file://`、`data:` 与**相对本地 HTML 路径**（自动解析为 `file://`，依次在配置所在目录、其 `assets/`、`skill 根/assets/` 查找），因此示例配置可直接运行。
- `locators` 支持 `selector`、`role` + `name`、`text` + `exact`、`label`；`at` 字段写裸选择器字符串也可以。任一形式都可加 `"first": true` 取首个匹配（应对侧栏「最近使用」等重复 DOM 导致的 strict mode 报错）。
- `ready_selector` + `ready_timeout`：等真实控件出现再开始采集，比固定 `settle` 更适合异步渲染的大型 Web 应用；`settle` 仍会在就绪后再等一小段稳定时间。
- `download_dir`：相对路径按配置所在目录解析。浏览器上下文已开启 `accept_downloads`，导出的文件自动保存到此目录，`downloads` 命令可列出，结果页可引用真实交付文件。
- `headless` 默认 `false`（真实可见窗口，符合「实时操作软件」的语义）；若本机窗口策略导致启动失败，改 `true` 仍是真实浏览器会话与真实页面截图。`full_page` 可开整页截图。
- 截图尺寸即 `viewport`，DOM bounding box 除以 viewport 得到归一化坐标，直接用于黄框。

## 4. 完成判据 `completion`

结果步骤必须等任务真正跑完再截图，禁止固定死等混过。`{"do": "wait_result"}` 会按此配置轮询。

| `type` | 后端 | 判据 | 关键字段 |
| --- | --- | --- | --- |
| `fixed` | 两者 | 固定等待 | `wait`（秒） |
| `pixel` | desktop（browser 亦可） | 检测带内黑色圆钮 / 青绿指示器消失 | `box`（像素带）、`threshold`、`dark` |
| `selector_gone` | browser | 选择器元素不可见或不存在 | `selector` |
| `selector_present` | browser | 选择器元素出现且可见 | `selector` |
| `text` | browser | 状态文本等于 / 包含期望值 | `selector`、`equals` 或 `contains` |

通用轮询参数：`min_wait`（避免任务未启动就误判）、`max_wait`、`poll`、`stable_checks`（连续稳定次数）。超时返回失败，编排器会中止而不是把执行中画面当结果。

`pixel` 采用与实战验证一致的滑窗检测：检测带缩放到 `(288, 70)`，按 12×12 窗口统计近黑像素，最大值 ≤ `threshold`（默认 60）视为按钮消失。例如 WorkBuddy 底部黑色「停止生成」圆钮：

```json
"completion": {
  "type": "pixel", "box": [1400, 1420, 2550, 1700], "threshold": 60,
  "min_wait": 25, "max_wait": 540, "poll": 3, "stable_checks": 3
}
```

## 5. `steps[]` 与动作 `ops[]`

每一步对应一页（左 before / 右 after + 底部说明），字段与 `step-schema.md` 一致：`title`、`action`、`before_note`、`after_note`、`tip`、`scene`、`before_highlight`、`after_highlight`、`before_highlight_policy`、`result`。

`before_highlight` 可写：

- `"auto"`（默认）：**首动作锚定**——取本步第一个 `click` 的目标；若本步没有 `click`（例如直接在输入框 `type`），则取第一个带 `at` 的 `type` / `clear` 目标，避免黄框落到页面中间。browser 用 DOM bounding box，desktop 用 `anchors` 或坐标扩展框；
- `anchors` 中的键名（如 `"new_task"`）：编排器自动替换为归一化坐标框；
- 归一化 `[x, y, w, h]` 或其数组、`"none"`。

`ops[]` 是实际执行的动作，按顺序执行，每项 `{"do": ..., ...}`：

| `do` | 字段 | desktop | browser |
| --- | --- | --- | --- |
| `click` | `at`、`wait`、`double`、`modifiers` | 按 `coords` 像素点击 | 按 `locators` DOM 点击；`modifiers` 如 `["Alt"]` 传给 Playwright，可实现「Alt + 单击插入并连接」 |
| `type` | `text`、`at`(可选)、`clear`(可选)、`wait` | 合成键盘输入 | `at` 存在时 `fill`，否则 `keyboard.type` |
| `clear` | `wait` | Ctrl+A + Backspace | ControlOrMeta+A + Backspace |
| `hotkey` | `keys` | `ctrl+s` 等 | Playwright 按键名如 `Control+S` |
| `wait` | `seconds` | 休眠 | 休眠 |
| `wait_result` | 无 | 按 `completion` 轮询 | 按 `completion` 轮询 |
| `goto` | `url`、`wait` | 忽略 | 打开新地址 |
| `focus` | 无 | 激活窗口 | `bring_to_front` |

`click` 可加 `"sync_highlight": true`，在执行时用当前 DOM / 坐标覆盖黄框（应对浮动按钮）。

`result` 对象使该步成为场景结果步，除 `summary` / `outputs` / `checks` 外还可写 `after_highlight`、`highlight_label`、`footer`；编排器会自动生成顶层 `results[]` 中的一项（`after_step` 指向本步）。

## 6. 运行方式

```bash
# 先只生成 steps.json 检查配置，不碰任何窗口
python scripts/capture_session.py --target assets/targets/browser_demo.json --dry-run

# 真实实时采集（浏览器模式会自动起 Playwright 会话）
python scripts/capture_session.py --target <target.json> --out-dir <输出目录> --build

# 局部返工：只重采第 5～7 步，合并已有步骤与结果
python scripts/capture_session.py --target <target.json> --start-step 5 --max-step 7 --build
```

编排器固定执行：`before` 截图 → 计算首动作黄框 → 依次执行 `ops` → `after` 截图 → 前后差异自检（`LOW_DIFF` 提示）→ 写 `steps.json` → （`--build`）`validate_steps.py` + `build_tutorial_ppt.py`。全过程用户不参与截图，与 `SKILL.md` 的硬性要求一致。`--dry-run` 产物不含截图，此时跑 `validate_steps.py` 会因截图缺失报错，属预期；它的用途是检查配置字段与占位符是否填充完整。

## 7. 适配新软件的推荐流程

1. 确认软件 / 版本 / 操作系统与「本次任务结束」标志，写入 `software` / `goal`。
2. desktop：`python scripts/win32_capture.py windows` 取窗口标题；按 `workflow.md` §6 用 1:1 裁图校准 `coords` 与 `anchors`。browser：用开发者工具确认稳定选择器，写进 `locators`。
3. 确定完成信号（结果出现 / 状态变化 / 圆钮消失），写 `completion`；不要退回固定等待。
4. 需要样例数据时配 `demo_data`；把 `{DEMO_DIR}` 等占位符写进指令，并在文案中注明为模拟演示数据。
5. 写 `steps[]`（一页一动作，首动作锚定），结果步配 `result`。
6. `--dry-run` → 检查 `steps.json` 无占位符残留 → 真实采集 → `--build` → 抽检黄框 / 红框位置；网页教程另需确认 `download_dir` 中有真实导出文件、结果页摘要与实际产出一致（经验见 `workflow.md` §3.2）。

工作区 `run_practical.py` 仍是 WorkBuddy 科研 / 农业完整 21 步剧本的实例，可作为编写大型配置的参考；新软件建议直接用配置驱动，不必复制该脚本。
