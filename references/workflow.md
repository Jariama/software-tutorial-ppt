# 详细工作流与实时截图采集规范

## 1. 任务边界与采集环境确认

开始前确认以下四项，缺一不可：

| 项目 | 说明 | 示例 |
| --- | --- | --- |
| 软件与版本 | 界面会随版本变化，须写明 | Excel 2021 / Photoshop 2025 / Chrome 130 |
| 操作系统 | 快捷键与菜单位置不同 | Windows 11 |
| 任务目标 | 要达成的结果 | 把原始销售表做成按月份汇总的图表 |
| 结束标志 | 判定「本次任务结束」的依据 | 汇总表已生成并保存为 `月报.xlsx`，图表显示正确 |

将结束标志写入步骤数据的 `goal` 字段，并在最后一步安排「保存 / 确认 / 验证结果」动作，确保教程闭环。

同时确认实时采集环境：目标软件可启动。**用户不参与任何截图过程**，因此不向用户索取截图、不要求用户按步骤自行操作供截图。

采集实现按优先级选择：

1. 会话级计算机控制 / 桌面控制 / 浏览器操作能力（若已启用）；
2. `scripts/win32_capture.py` 调用 Windows 本机 DPI 感知截图与输入接口（默认可用，无需插件与用户参与）；
3. 目标为网页 / Web 应用时，`scripts/browser_capture.py`（Playwright DOM 定位）+ `scripts/capture_session.py --target` 配置驱动采集。

三者均不可用时立即停止并告知用户原因，不得伪造截图或转嫁截图工作。

### 演示数据自给（强制，不问用户要数据）

演示任务只要需要表格、文档、图片或一批文件，就在开始采集前直接生成随机演示数据，不暂停、不询问用户「有没有样例文件 / 请提供数据」。

```bash
python scripts/generate_demo_data.py --domain research     --out demo_data
python scripts/generate_demo_data.py --domain agriculture  --out demo_data --seed 7
python scripts/generate_demo_data.py --domain generic --scenario excel --out demo_data
```

| 参数 | 取值 | 说明 |
| --- | --- | --- |
| `--domain` | `research` / `agriculture` / `generic` | 决定列名、数值范围、文档主题与文件命名风格 |
| `--scenario` | `all` / `excel` / `docs` / `batch` | 只生成所需类别，避免无关文件 |
| `--out` | 目录路径 | 演示数据目录，建议放在工作区的 `demo_data/` |
| `--seed` | 整数 | 固定随机种子后可复现同一批数据 |

生成内容：
- XLSX / CSV 台账：含重复行、缺失值、超范围异常值、日期格式不一致，专门供「数据清洗」演示；
- DOCX / MD 文档：带结构化段落的演示公文与提纲，供「写作 / 文档处理」演示；
- PDF / DOCX / CSV / MD / TXT / PNG 混合文件：供「批量重命名 / 归档 / 汇总」演示；
- `README_演示数据说明.txt` 与 `manifest.json`：记录文件用途与可直接使用的提问范例。

使用规则：
1. 把 `manifest.json` 中的真实绝对路径写进演示提问（例如「请读取 `demo_data/实验数据台账_演示.xlsx`」），让操作与截图完全真实。
2. 在步骤 `action` / `tip` 中注明「本例使用随机生成的模拟演示数据」，避免学员误以为是真实科研或生产数据。
3. 演示数据只用于教程，不修改用户已有的个人文件；生成目录独立，便于事后清理或复用。

## 2. 步骤拆解粒度

- **单动作原则**：一页只描述一次可观察的界面变化。判断标准：能否用一张操作前截图和一张操作后截图说清「点了哪里 → 变成什么样」。
- **合理合并**：连续键盘输入（如输入一段文字）可算一步；连续无界面反馈的等待不单独成步。
- **合理拆分**：「打开菜单 → 选择子菜单 → 在弹窗中填参数 → 点确定」应拆为 3～4 步，每步都有独立的前后截图。
- **状态连续性**：第 N 步的 `after` 与第 N+1 步的 `before` 应处于同一界面状态（可以是同一张图分别保存两份，但同一步内部的 before 与 after 必须不同）。
- **编号连续**：从 1 开始递增，不允许跳号或重复。

## 3. 实时采集协议（唯一模式，用户不参与）

所有教学 PPT 的截图一律由 WorkBuddy 在实时操作软件的过程中自动完成，用户不参与截图。对每一步按固定时序执行：

1. **动作前截图**：执行动作前立即截屏，保存为 `screenshots/stepXX_before.png`（XX 为补零至两位的步骤编号）。
2. **执行动作**：通过计算机控制能力或本机输入接口完成该步唯一动作，动作与 `action` 字段描述严格一致。
3. **动作后截图**：待界面稳定后立即截屏，保存为 `screenshots/stepXX_after.png`。
4. **即时核对**：检查两张图确有可见差异、目标控件或结果清晰可见、无意外弹窗遮挡；若动作未生效，重做该步并覆盖同编号的两张截图。
5. **连续推进**：以本步 `after` 的界面状态直接进入下一步的 `before` 截图与动作，不中断、不等待用户操作。

执行期间只向用户同步进度或报告环境阻塞，不要求用户上传、确认或补拍任何截图。

### 本机采集脚本命令参考

`scripts/win32_capture.py` 每条命令输出一行 JSON（`ok`、路径、尺寸、窗口等），便于自动解析。

```bash
# 列出可见窗口，获取窗口标题与矩形坐标
python scripts/win32_capture.py windows

# 激活目标窗口
python scripts/win32_capture.py focus --window "软件窗口标题"

# 第 N 步操作前 / 操作后截图（可加 --window 只截该窗口，省略则截全屏）
python scripts/win32_capture.py before --step 1 --dir screenshots --window "软件窗口标题"
python scripts/win32_capture.py after  --step 1 --dir screenshots --window "软件窗口标题"

# 执行动作
python scripts/win32_capture.py click 320 180
python scripts/win32_capture.py click 320 180 --double
python scripts/win32_capture.py type "要输入的文字"
python scripts/win32_capture.py hotkey "ctrl+s"
python scripts/win32_capture.py wait 0.5

# 任意路径截图
python scripts/win32_capture.py capture --out screenshots/custom.png
```

脚本已启用 per-monitor DPI 感知，`windows` 返回的坐标与截图像素坐标一致；`--window` 按标题子串匹配，匹配多个时取第一个。

### 3.1 配置驱动采集（适配新软件 / 网页）

换软件或做网页教程时，不改内核脚本，只写一份 `target.json`（字段规范见 `references/target-schema.md`，模板 `assets/target_template.json`）：

```bash
python scripts/capture_session.py --target <target.json> --dry-run   # 不碰窗口，先检查配置
python scripts/capture_session.py --target <target.json> --build     # 实时采集 + 校验 + 生成 PPT
python scripts/capture_session.py --target <target.json> --start-step 5 --max-step 7 --build
```

- `mode: "desktop"` 用 `window` + `coords`（像素）+ `anchors`（归一化控件框）；`mode: "browser"` 用 `browser` + `locators`（DOM 选择器），截图与黄框坐标均来自元素 bounding box，**不受窗口缩放与 DPI 影响**，比像素坐标更稳。
- `browser_capture.py` 是可选依赖：`python -m pip install playwright`，本机 Edge/Chrome 用 `channel` 启动即可，`check` 命令自检；启动失败会明确报错，不会伪造截图。
- 编排器对两种模式执行同一时序：before 截图 → 首动作锚定黄框 → 依次执行 `ops` → after 截图 → 差异自检 → 写 `steps.json`，占位符在步骤与结果页文案中统一填充。
- 完成判据写在 `completion`（`pixel` / `selector_gone` / `selector_present` / `text` / `fixed`），规则与 §4.3 一致；结果步用 `{"do": "wait_result"}` 触发轮询。

### 3.2 浏览器模式实战经验（draw.io 流程图案例）

以 `app.diagrams.net` 制作流程图并导出 PNG 的真实教程为例，以下为已验证有效的做法（`assets/targets/diagrams_net.json` 是可复用配置）：

- **可靠就绪判定**：大型 Web 应用首屏靠 JS 异步渲染，固定 `settle` 不够；用 `browser.ready_selector`（如 `a.geItem[data-sidebar-item="1"]`）+ `ready_timeout` 等真实控件出现再开始采集。网络波动导致超时时直接重跑，不要退回用户手动截图。
- **重复 DOM 用 `first`**：侧栏「最近使用」会复制一份与「通用」库相同的形状项，同一选择器可能命中 2 个元素并触发 Playwright strict mode 报错。定位器写 `"first": true` 明确取第一个，黄框 bounding box 也随之稳定。
- **修饰键动作**：`ops` 的 `click` 支持 `"modifiers": ["Alt"]`。draw.io 的「Alt + 单击形状 = 插入并自动连接」能自动画出连接箭头，比手动拖线稳定；`capture_session.py` 会把 `modifiers` 透传给 `browser_capture.py`。
- **选中状态会影响结果**：Alt + 单击只在有选中形状时才生成连接箭头。插入后仅按一次 `Esc`（结束文字编辑、保持选中），下一节点才有箭头；若按两次 `Esc` 取消选中，Alt + 单击会退化为「普通插入」，节点仍在但**没有连线**，流程图不成立。收尾干净画面时再取消选中。
- **视口与截图可读性**：画布向下生长时，Web 应用常把新节点滚到视口底缘，导致中间步骤的新节点被裁。适度加高 `viewport`（如 `[1600, 1100]`）可让更多节点同屏；`Ctrl+Shift+H`（适应窗口）虽能全图可见但缩到 48%–71%、文字与箭头过淡，不适合教学截图；`mouse.wheel` 在 draw.io 是**缩放而非滚动**，不要用滚轮去找节点。
- **导出真实交付物**：`Ctrl+S` / 顶部「未保存 · 保存」打开「另存为」对话框；`input[title="文件名"]` 填名、`button[title="可编辑位图文件"]` 选 .png、位置选「下载」后，主按钮文字由「保存」变为「下载」。`browser_capture.py` 已开启 `accept_downloads` 并自动把下载文件存到 `browser.download_dir`（默认 `downloads/`），`downloads` 命令可列出，结果页可据此引用真实交付文件。
- **有头模式兜底**：`headless: false` 若因本机已有浏览器实例或窗口策略启动失败，改 `headless: true` 仍是真实 Edge/Chrome 会话与真实页面截图，不影响黄框 DOM 定位与下载捕获，并在交付说明中如实写明。

## 4. 截图质量要求

- **一致性**：同一步的前后截图保持相同窗口范围、相同缩放比例与相近分辨率，便于左右对比。
- **完整性**：包含定位所需的菜单、工具栏、按钮、状态栏或结果提示；裁剪聚焦时不得裁掉关键参照物。
- **可读性**：文字清晰可辨，避免模糊、遮挡、弹窗盖住目标控件；过暗或过亮时先做适度增强。
- **真实性**：必须是实时操作产生的最新界面截图，不得用绘图、代码渲染或 AI 生成的模拟界面代替。
- **成对差异**：同一步的 before 与 after 必须体现该动作带来的变化，不得使用同一张图充数。

## 4.1 双色重点框标注（强制）

- **操作前黄框（第一动作锚定）**：`before` 截图用 `#FFD600` 亮黄色粗框（线宽约为短边 1.2%）标出本步即将点击 / 输入的位置。**默认只框本步在 `before` 画面中实际执行的第一个动作**：采集时按执行顺序记录 `before_action_points: [[x, y], ...]`，脚本按 `before_highlight_policy: "first"`（默认）只取首点，用 `before_box_sizes` / `before_box_size`（默认 `[0.17, 0.072]`）扩展成控件框；需要标出多步连续点击时设 `before_highlight_policy: "all"`（带数字序号）。也可用 `before_highlight: [x, y, w, h]`（可多个）精确指定，填 `"none"` 则不画框。
  - **常见错误**：多动作步骤形如「回到新建任务页 → 点快捷模式 → 输入指令 → 点发送」，其 `before` 画面仍是上一任务的对话页，黄框必须落在「新建任务」侧栏入口；若把黄框写到「输入框」或按步骤编号硬编码跳过某个点击，就会让黄框落到下一个页面才出现的控件上。正确做法是让 `before_action_points` 与操作脚本的动作顺序一一对应，由首点锚定规则自动取第一个。
- **操作后红框**：`after` 截图用 `#E60012` 红色圆角框标出本步的不同 / 结果区域。默认由 `scripts/annotate_screenshots.py` 对比前后截图，优先框选操作后新增的可见内容（输入的文字、弹出的菜单、选中态、结果卡片），自动过滤闪烁的状态点、光标及消失的提示卡；最多 3 个红框。自动框选不准时用 `after_highlight` 指定 `[x, y, w, h]`（可多个）覆盖，填 `"none"` 关闭。
- **默认原生可编辑形状**：`build_tutorial_ppt.py` 默认把黄框 / 红框作为**无填充的 PowerPoint 原生形状**叠加在未经改动的原始截图上，学员可直接选中、移动、缩放或改色；`--raster-annotation` 可切换为把框烧录进临时 PNG 副本，`--no-auto-highlight` 关闭自动红框检测。
- **独立导出复核**：`python scripts/annotate_screenshots.py <steps.json>` 可单独导出 `screenshots_annotated/stepXX_before.png`（黄框）与 `stepXX_after.png`（红框）供复核。
- **生成后抽检**：打开若干步骤页确认黄框准确套住操作目标、红框准确套住变化结果，若偏移则补写坐标重新生成。

## 4.2 场景结果页（多场景 / 多任务教学强制）

为了让学员看到「真实产出」而非只看到「已提交 / 准备中」，每个业务场景在步骤结束后都要单独采集一张**结果截图**并生成一页场景结果页：

1. 等待任务真正执行完成，界面出现最终答复、生成的文件、汇总表或「已完成」状态后再截屏，保存为 `screenshots/result_<scene>.png`；不要复用「准备中」「待确认」的过渡画面。
2. 在顶层 `results` 数组中填写一项：`scene`（场景名）、`title`（可选）、`after_step`（该场景最后一步编号，结果页会紧跟该步插入）、`screenshot`（真实结果截图路径）、`summary`（结果摘要）、`outputs`（交付物清单）、`checks`（核对要点）、可选 `before`、`after_highlight`、`highlight_label`、`tip`、`footer`。
3. 结果页左侧大图展示真实结果（红框可用 `after_highlight` 指定或由 `before` + `"auto"` 自动检测），右侧列出交付成果与核对要点；封面、目录与完成页会同步汇总各场景成果。
4. 页数公式相应变为 `3 + 步骤数 + 结果页数`。

## 4.3 等待任务真正完成（结果页可信度保障，实战经验）

结果页最常见的错误不是排版，而是把「正在执行 / 待确认」当成结果。**禁止用固定 `wait 16` 之类的死等**：实测同类任务耗时从 90 秒到 4 分钟以上不等，且随模型负载波动。

**推荐完成判据（与界面布局无关，实测最稳）**：底部输入框区域在任务执行时显示黑色圆形「停止生成」按钮，任务完成后变回灰色发送按钮。轮询检测该黑色按钮是否消失即可判定完成。

- 检测带 `(1400, 1420, 2550, 1700)`（2880×1800 全屏），缩放到 `(288, 70)` 后按 12×12 窗口统计近黑像素，最大值 ≤ 60 视为「按钮已消失」。
- 轮询参数：`min_wait=25s`（避免任务尚未启动就误判完成）、`poll=3s`、`stable_checks=3`（连续 3 次判定完成才收尾）、`max_wait=540s`（超时如实标注为未完成，不假装成功）。
- 该判据不依赖侧栏列表是否加载、对话是否滚动、提示文字是否变化。

**已验证失效的替代方案（不要退回使用）**：

| 方案 | 失效原因 |
| --- | --- |
| 固定等待 16 秒 | 直接截到执行中画面 |
| 侧栏「最近」首项青绿色旋转图标消失 | 列表处于空 / 加载状态时图标本就不存在，会误判为已完成 |
| 「已处理 XXs」计时文字模板匹配 | 对话滚动、渲染字号变化导致模板漂移，匹配不稳定 |
| 「待确认」黑色胶囊检测 | 出现时机与位置不固定，且与完成态无必然关系 |

**浮动控件坐标**：发送按钮会随输入框高度上下移动（实测同一界面偏移约 40 px）。不要写死坐标：从当前 `before` 截图自动检测黑色圆形按钮中心再点击，并同步写回该步的 `before_action_points` / `before_highlight`，保证点击位置与黄框位置一致。

**局部重采**：修正个别步骤时用 `--start-step N --max-step M` 只重采区间并合并 `steps.json`，避免整篇 20+ 步重跑；合并时保留区间外已采步骤的元数据（标注坐标、结果项），必要时从采集脚本重新生成完整步骤数据再构建。

**额度 / 频率限制下的诚实降级**：连续执行大量真实任务可能触发模型额度或频率限制，导致对话收尾中断。若任务**已经实际生成交付文件**，可打开该交付文件截取真实预览作为结果截图，并显式指定 `after_highlight`、更新 `after_note` 与 `results` 的 `summary` / `outputs` / `footer`，明确告知用户「该页为真实交付文件预览，非对话收尾画面」；剩余步骤待额度重置后再补采。禁止用执行中画面、旧对话或伪造界面充数，也不把降级页伪装成正常完成画面。

## 5. 完整性验收清单

生成 PPT 前逐项核对：

- [ ] 软件、版本、任务目标、`goal`（结束标志）已明确
- [ ] 需要数据/文件时已用 `generate_demo_data.py` 自动生成演示数据，未向用户索取，且文案注明为模拟样例
- [ ] 全部截图均由 WorkBuddy 实时采集（会话级控制能力或本机脚本），无任何用户提供的截图
- [ ] 步骤编号从 1 连续递增，无跳号、无重复
- [ ] 每一步都有非空的 `title` 与 `action`，且 `action` 写清了动作与目标位置
- [ ] 每一步都有真实存在的 `before` 与 `after` 图片文件，且两者不是同一文件
- [ ] 每一步都有 `after_note`，说明「完成后你应该看到什么」
- [ ] 最后一步对应保存 / 确认 / 结果验证，达成 `goal`
- [ ] `python scripts/validate_steps.py <steps.json>` 输出「全部检查通过」（校验器会拦截未替换的 `{UPPER_CASE}` 模板占位符）
- [ ] 步骤文案与 `results` 的 `summary` / `outputs` / `checks` 都已用场景配置 `.format(**values)` 填充，PPT 中不出现 `{PPT_SUMMARY}` 之类字面占位符
- [ ] 每一步 `before` 用黄色粗框标出操作目标、`after` 用红色框标出变化结果（自动或显式坐标），多动作步骤的黄框锚定 `before` 画面中的第一动作，抽检两色框位置准确
- [ ] 多场景 / 多任务教学的 `results` 已逐场景填写，`screenshot` 是任务完成后的真实结果截图、`after_step` 指向对应场景最后一步
- [ ] 结果截图经「完成判据」轮询确认（底部黑色「停止生成」圆钮消失且连续稳定），不是固定等待或执行中画面
- [ ] 浮动控件（发送按钮等）从当前截图动态定位，点击坐标与黄框坐标一致；额度受限等降级情形已在文案 / `footer` 中如实标注
- [ ] 生成后页数等于 `3 + 步骤数 + 结果页数`，抽查图片未变形、未溢出、中文显示正常、黄框 / 红框为原生可编辑形状且位置准确

## 6. 坐标校准与输入降级（实战经验）

- **1:1 像素校准**：预览图常被缩放显示，切勿按缩放后的目测坐标乘系数直接点击。用 Pillow 把关键区域按原尺寸裁出（例如侧栏 `(0,0,460,750)`、设置菜单区），以 1:1 图像读取按钮中心的物理坐标，再执行 `click`。
- **点击差异自检**：每步采集完成后计算 before/after 的像素平均差异；差异过小（缩放比对均值 < 1.0）时复核是否命中目标或页面尚未加载完成，必要时补等 `wait` 或重采该步，不得把无变化的画面当作有效操作前后图。
- **输入前必须校准输入框坐标**：合成键盘（SendInput / 剪贴板粘贴）在 Windows 与 Electron 应用中均可用，不要在未点中真实输入框时就判定「键盘注入不可用」。点击后先截一张图确认光标已落在输入框内，或先输入简短 ASCII 字符（如 `abc`）验证可见，再清空并输入正式内容。聊天区与欢迎页的输入框位置不同，必须分别校准（例如 WorkBuddy 5.13.2 最大化 2880×1800 下，对话页输入框约 `(1500,1450)`，新建任务欢迎页约 `(1500,650)`）。
- **输入能力自检顺序**：先用系统级对话框（如 `Win+R` 运行框）确认合成键盘生效；再点击目标输入框用 `abc` 验证；若仍无反应，优先怀疑点击坐标偏移或窗口未聚焦，而不是权限不足。同一完整性级别（Medium）下不存在 UIPI 拦截。
- **窗口几何注意**：`focus` 仅对最小化窗口执行 `SW_RESTORE`，避免把最大化窗口还原而改变截图坐标；录制前先最大化目标窗口并确认无其他窗口遮挡。
- **实用功能类教程的编排**：若用户要的是「应用能力」而非「系统功能展示」，按业务场景组织步骤，每个场景至少拆成「输入完整可执行指令（真实打字，截图可见）→ 点击发送并观察执行状态」两步；跨场景复用能力（如 @ 引用上下文、/ 调用技能、定时任务）单独成步。提示词须写明数据来源、处理规则、输出物与校验要求，并在涉及文件改动时加上「先预览、不直接改动原文件」的安全约束。
- **避免黄框偏移**：多动作步骤的操作点与 `before_action_points` 必须按真实执行顺序一一对应（含页面切换动作），由默认的「第一动作锚定」自动取首点；不要按步骤编号硬编码跳过某个点击，也不要把黄框手动写到只在 `after` 画面才出现的控件上。
- **避免结果页缺失**：任务提交后必须等待执行完成、取得真实结果截图再加入 `results`；仅展示「已提交 / 准备中 / 待确认」的步骤页不算场景闭环。

## 7. 常见问题处理

| 问题 | 处理方式 |
| --- | --- |
| 会话级计算机控制能力未启用 | 直接使用 `scripts/win32_capture.py` 本机采集，无需用户参与 |
| 本机脚本与会话级能力均不可用 | 停止并告知原因，不要求用户截图，不伪造截图 |
| 动作执行后界面无变化 | 重做该步并覆盖 `stepXX_before.png` 与 `stepXX_after.png`，确认变化后再推进 |
| 意外弹窗或窗口焦点跑偏 | 先用 `focus` 恢复目标窗口与预期状态，再重新采集该步的前后截图 |
| 两张截图窗口大小不一致 | 统一使用 `--window` 固定同一窗口，或裁剪到共同关键区域，不拉伸变形 |
| 步骤超过 20 步 | 按阶段分组，目录页自动压缩排版；仍保持一步一页，不合并 |
| 黄框 / 红框没有框住重点 | 多动作步骤先核对 `before_action_points` 首点是否为 `before` 画面中的第一个动作；再用 `before_highlight` / `after_highlight` 指定 `[x, y, w, h]` 归一化坐标覆盖，重新生成 PPT |
| 黄框落到下一个页面的输入框上 | 说明漏记了页面切换动作（如「新建任务」点击），把该点击补进 `before_action_points` 首位，或显式设置 `before_highlight` 为该入口坐标 |
| 场景只有提交步骤、没有结果展示 | 等任务完成后采集真实结果截图，在 `results` 中补写 `after_step`、`screenshot`、`summary`、`outputs`、`checks` |
| 结果页截到「正在执行 / 待确认」 | 用底部黑色「停止生成」圆钮消失轮询判定完成（`min_wait=25s` / `poll=3s` / 连续 3 次 / `max_wait=540s`）；不要退回侧栏旋转图标或文字模板 |
| 发送按钮 / 黄框位置飘移 | 发送按钮随输入框高度浮动，从当前截图自动定位黑色圆盘中心并同步 `before_action_points` 与 `before_highlight` |
| 模型触发额度 / 频率限制 | 如实告知用户重置时间；已生成交付文件的，用真实文件预览截图 + 显式 `after_highlight` 降级并标注，未完成部分待额度恢复后补采 |
| 只需修正中间几步 | `--start-step` / `--max-step` 局部重采并合并，保留其余步骤元数据 |
| 要适配另一个软件 / 网页 | 复制 `assets/target_template.json` 写配置（坐标或 DOM 选择器、剧本、`completion`、`demo_data`），`--dry-run` 检查后 `--build`；桌面需按 §6 重新校准坐标，网页优先走 `browser` 模式 |
| Playwright 未安装 / 浏览器起不来 | `python scripts/browser_capture.py check` 自检；`pip install playwright` 后用 `channel: "msedge"` / `"chrome"` 指向本机浏览器，或用 `executable_path` 指定路径 |
| DOM 选择器定位不到元素 | 用 `role` + `name` / `text` / `label` 定位器替代脆弱的 CSS 路径；`box` 命令返回空说明元素在 before 画面不可见，改用显式 `before_highlight` 坐标 |
| 配置里还有 `{XXX}` 没替换 | `--dry-run` 生成的 `steps.json` 可用 `validate_steps.py` 检查；确认占位符键已在 `values` 中定义 |
| 结果页出现 `{PPT_SUMMARY}` / `{EXCEL_OUT1}` 等花括号占位符 | 结果页的 `summary` / `outputs` / `checks` 也是模板，漏做 `.format(**values)`；用场景配置回填后重新校验并生成，`validate_steps.py` 会拦截此类残留 |
| 需要在 PPT 里直接改框的位置或颜色 | 默认即为原生可编辑 PPT 形状，无需改脚本；仅当需要位图副本时使用 `--raster-annotation` |
| 关键按钮太小看不清 | 在 `before_highlight` 中精确框出按钮，或补充局部放大截图 |
| 用户要求精简页数 | 先确认是否允许放宽「每步前后截图」要求；不允许则保留全部步骤，仅调整版式密度 |
| 中途改了某一步操作 | 重新实时操作该步及受影响后续步骤并覆盖截图，重跑校验与生成 |
