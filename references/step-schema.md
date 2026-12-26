# 步骤数据格式规范

步骤数据采用 UTF-8 编码的 JSON 文件。图片路径相对 JSON 文件所在目录解析，也支持绝对路径；推荐使用 `/` 作为分隔符以兼容 Windows 与 macOS。

## 顶层字段

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `title` | 是 | 封面主标题，建议「软件名 + 版本：任务名」 |
| `subtitle` | 否 | 封面副标题，默认「面向新手的逐步操作指南」 |
| `software` | 否 | 软件与版本、操作系统，如「Excel 2021 / Windows 11」 |
| `goal` | 是 | 本次任务结束的判定标志，用于封面和结束页 |
| `output` | 否 | 默认输出文件名，如 `软件教学.pptx`；命令行 `--output` 优先级更高 |
| `steps` | 是 | 步骤数组，至少一步，编号从 1 连续递增 |
| `results` | 否 | 场景结果页数组，每项对应一张真实结果展示页；多场景 / 多任务教学应填写 |

## 单步字段

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `id` | 是 | 步骤编号，从 1 开始连续整数 |
| `title` | 是 | 步骤标题，简短概括本步动作 |
| `action` | 是 | 进行了什么操作：动作 + 目标位置 + 必要参数 |
| `before` | 是 | 操作前截图路径，必须是真实存在的图片文件 |
| `after` | 是 | 操作后截图路径，必须是真实存在的图片文件，且与 `before` 不同 |
| `before_note` | 否 | 操作前图注，说明起始状态或要点位置 |
| `after_note` | 是 | 操作后图注，即「完成后你应该看到……」 |
| `tip` | 否 | 易错提示或补充说明 |
| `before_highlight` | 否 | 操作前黄色重点框，归一化坐标 `[x, y, w, h]`，取值 0～1；可传数组表示多个框；省略时按 `before_action_point(s)` 自动扩展 |
| `before_action_point` | 否 | 操作前点击 / 输入中心的归一化坐标 `[x, y]`，自动扩展为黄色控件框，适合采集时直接记录点击点 |
| `before_action_points` | 否 | 按实际执行顺序排列的多个操作点 `[[x, y], ...]`；默认只框首点（第一动作锚定），配合 `before_highlight_policy: "all"` 可给每个点编号画框 |
| `before_box_size` / `before_box_sizes` | 否 | 由操作点扩展黄框时的尺寸 `[w, h]`（或每个点一组尺寸的数组），默认 `[0.17, 0.072]` |
| `before_highlight_policy` | 否 | `"first"`（默认，只框第一个动作点）或 `"all"`（框出全部动作点并编号） |
| `before_highlight_label` | 否 | 可选的操作前黄框标签文字 |
| `after_highlight` | 否 | 操作后红色重点框，归一化坐标 `[x, y, w, h]`，取值 0～1；可传数组表示多个框；省略或 `"auto"` 时自动检测 |
| `highlight_label` | 否 | 可选的操作后红框标签文字（如「重点」「结果」），显示在第一个红框上方 |

### 场景结果页字段（`results[]`）

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `scene` | 是* | 场景名称（如「场景一：Excel 数据清洗」）；`title` 可替代，二者至少填一个 |
| `title` | 是* | 结果页标题；缺省时用 `scene + " · 任务结果"` |
| `after_step` | 是* | 该场景最后一步的编号（1～步骤数），结果页紧跟该步插入；省略则排在全部步骤页之后 |
| `screenshot` | 是 | 真实执行结果截图路径，必须是任务完成后的画面，不得为「准备中 / 待确认」 |
| `before` | 否 | 结果前的对照截图；提供后可与 `after_highlight: "auto"` 配合自动框选结果区域 |
| `after_highlight` | 否 | 结果红框坐标（单框或多框）、`"auto"` 或 `"none"` |
| `highlight_label` | 否 | 结果红框标签文字 |
| `summary` | 否 | 结果摘要（一句话说清产出了什么） |
| `outputs` | 否 | 交付物清单（字符串数组） |
| `checks` | 否 | 学员核对要点（字符串数组） |
| `tip` / `footer` | 否 | 补充提示 / 页脚说明 |

### 双色标注规则

- **操作前黄框（第一动作锚定）**：标出本步在 `before` 画面中即将执行的**第一个动作**的目标（按钮、菜单、输入框等）。采集时按真实动作顺序记录 `before_action_points: [[x, y], ...]`，默认 `before_highlight_policy: "first"` 只框首点；这样多动作步骤（如「回新建任务页 → 点快捷模式 → 输入指令」）的黄框会准确落在侧栏「新建任务」上，而不会误落到下一页才出现的输入框。需要标出全部动作点时设 `"all"`；需要精确控制范围时用 `before_highlight: [x, y, w, h]`（可多个），填 `"none"` 则不画框。
- **操作后红框**：`after_highlight` 省略、为 `null` 或 `"auto"` 时，`annotate_screenshots.py` 会对比前后截图，优先框选操作后新增的可见内容（输入文字、新菜单、结果区域等），自动忽略闪烁状态点与消失的提示卡；最多 3 个红框。可手动指定坐标覆盖，填 `"none"` 关闭。
- **坐标写法**：以图片左上角为原点，按「占图片宽度 / 高度的比例」填写 `[x, y, w, h]`。例如 `[0.12, 0.08, 0.20, 0.06]` 表示从图片左侧 12%、顶部 8% 处起，框选宽 20%、高 6% 的区域。多个框写成 `[[x,y,w,h], [x,y,w,h]]`。
- **样式与可编辑性**：操作前 `#FFD600` 黄色粗框（线宽约短边 1.2%、近直角）、操作后 `#E60012` 红色圆角框（线宽约 0.6%），均无填充；`build_tutorial_ppt.py` 默认将其作为原生 PowerPoint 形状叠加在未改动的截图上，可在 PPT 中直接编辑；加 `--raster-annotation` 时改为烧录进临时 PNG 副本。

## 完整示例

```json
{
  "title": "Excel 2021 入门：制作月份销售汇总表",
  "subtitle": "面向新手的逐步操作指南",
  "software": "Excel 2021 / Windows 11",
  "goal": "生成按月份汇总的销售额表格与柱状图，并保存为 月报.xlsx",
  "output": "excel_monthly_report_tutorial.pptx",
  "steps": [
    {
      "id": 1,
      "title": "打开销售明细文件",
      "action": "双击桌面上的「销售明细.xlsx」文件图标，等待表格加载完成。",
      "before": "screenshots/step01_before.png",
      "after": "screenshots/step01_after.png",
      "before_note": "桌面上尚未打开 Excel 窗口",
      "after_note": "Excel 已打开并显示销售明细工作表",
      "before_highlight": [0.08, 0.22, 0.14, 0.10],
      "after_highlight": [0.30, 0.22, 0.42, 0.40],
      "highlight_label": "变化结果",
      "tip": "如果文件没有出现在桌面，可在文件资源管理器中搜索文件名。"
    },
    {
      "id": 2,
      "title": "插入数据透视表",
      "action": "选中数据区域 A1:C100，点击顶部「插入」选项卡中的「数据透视表」按钮。",
      "before": "screenshots/step02_before.png",
      "after": "screenshots/step02_after.png",
      "before_note": "已选中 A1:C100 数据区域",
      "after_note": "右侧弹出「创建数据透视表」对话框",
      "before_action_points": [[0.14, 0.06], [0.32, 0.09]],
      "after_highlight": [0.62, 0.18, 0.34, 0.42]
    }
  ],
  "results": [
    {
      "scene": "月份销售汇总",
      "after_step": 2,
      "screenshot": "screenshots/result_summary.png",
      "summary": "生成按月份汇总的销售额表与柱状图，并保存为 月报.xlsx",
      "outputs": ["月报.xlsx", "月份销售额柱状图"],
      "checks": ["各月份合计与原始明细一致", "图表横轴为月份、纵轴为销售额"]
    }
  ]
}
```

实际使用时把 `steps` 补全到「本次任务结束」的全部步骤，并确保每个 `before` / `after` 以及 `results[].screenshot` 都指向真实截图。
