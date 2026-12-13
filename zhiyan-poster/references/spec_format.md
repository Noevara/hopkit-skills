# 海报内容 JSON 格式

`海报内容.json` 放在输出目录（「海报_文件夹名」）里，用 `poster.py build 海报内容.json` 生成海报。

- 文件用 UTF-8 编码；字符串用英文双引号；最后一项后面不加逗号。
- 文中的路径（数据、图片、依据文件）都写**相对材料文件夹**的路径，如 `数据/batch3_results.csv`。
- 文字里用 `**加粗**` 标出重点数字或关键词（加粗部分显示为主题色）。
- 完整示例见 `assets/example_poster.json`。

---

## 顶层字段

| 字段 | 必填 | 说明 |
|------|------|------|
| `size` | 否 | 海报尺寸，默认 `A0`。可写预置名称（`A0`、`A1`、`A2`、`36x48in`、`48x36in`、`42x42in`、`90x120cm`、`60x90cm`），或自定义 `{"width_cm": 宽, "height_cm": 高}`（也可写 `width_in` / `height_in`，单位英寸）。全部预置尺寸见 `references/sizes.md` 或运行 `poster.py sizes` |
| `orientation` | 否 | `竖版` / `横版`（也认 `portrait` / `landscape`），默认竖版。自定义尺寸按宽高自动判断 |
| `print_scale` | 否 | 打印放大倍数。海报最长边超过 142.24 cm（PowerPoint 上限）时用，如 `2` 表示页面按 1/2 设计、打印时放大 200%。字号和印刷检查都按放大后的尺寸计算 |
| `title` | 是 | 海报标题，两行以内（太长会自动缩小字号，仍超过两行会提醒） |
| `authors` | 否 | 作者列表，见下文 |
| `affiliations` | 否 | 单位列表，按顺序对应作者的上标数字 1、2、3… |
| `contact` | 否 | 联系方式，如通讯作者邮箱 |
| `logos` | 否 | 校徽、实验室 logo 图片（最多 3 个）。第一个放标题左边，其余放右边 |
| `theme` | 否 | 配色：`深蓝`（默认）/ `墨绿` / `绛紫`，或自定义 `{"primary": "1F3A5F", "accent": "D9822B"}` |
| `columns` | 否 | 栏数 2～4。默认竖版 3 栏、横版 4 栏 |
| `font` | 否 | 中文字体，默认 `Microsoft YaHei`（微软雅黑） |
| `font_latin` | 否 | 英文和数字字体，默认 `Arial` |
| `materials` | 是 | 材料文件夹路径（可写多个，用列表）。相对路径以 JSON 所在目录为起点。数字核对要用它 |
| `sections` | 是 | 海报的各个区块，按阅读顺序排列，见下文 |
| `footer` | 否 | 页脚：参考文献、致谢、二维码，见下文 |
| `notes` | 否 | 讲解要点（列表），写进 PPT 的备注 |
| `date` | 否 | 日期 `YYYY-MM-DD`，用于文件名，不写用当天 |
| `output` | 否 | 文件名，默认 `海报_尺寸_日期.pptx` |

### 作者写法

```json
"authors": [
  {"name": "王雨萌", "aff": [1], "corresponding": true},
  {"name": "李四", "aff": [1, 2]},
  "张三"
],
"affiliations": ["示例大学 材料科学与工程学院", "示例研究所"]
```

- `aff` 是单位序号，显示为上标；`corresponding: true` 会在上标后加 `*`。
- 只有一个单位时可以不写 `aff`。
- 作者、单位、联系方式、参考文献、致谢里的数字不做数字核对。

---

## 区块（sections）

```json
{
  "title": "结果一：PEAI 浓度与效率",
  "column": 2,
  "span": 1,
  "blocks": [ ... ]
}
```

| 字段 | 说明 |
|------|------|
| `title` | 区块标题，显示在主题色标题条上。一行放得下最好（A0 三栏约 12～15 个字） |
| `column` | 放在第几栏（1 起）。不写时见下文「分栏规则」 |
| `span` | 横跨几栏，默认 1。比如 `"column": 1, "span": 3` 是一个通栏区块 |
| `source` | 整个区块的依据文件（可选），写进备注 |
| `blocks` | 区块内容，按从上到下排列 |

### 分栏规则

- **全部区块都不写 `column`、也没有 `span`**：自动分栏。区块保持原有顺序，按高度均匀分到各栏，让最高的一栏尽量矮。
- **有任何区块写了 `column` 或 `span`**：按写的放。没写 `column` 的区块跟在前一个区块所在的栏里；跨栏区块放在它所覆盖各栏的最下方之后。
- 某一栏放不下时，这一栏的正文自动缩小字号（每次缩一档），最小缩到可读下限（A0 正文 24 pt，其他尺寸按面积换算）。缩到下限还放不下，会在命令输出和核对清单「排版提醒」里写明**第几栏超出多少 cm**，不会悄悄溢出。
- 某一栏下面空着很多（用了不到 70%），也会提醒，可以把图放大或调整区块分布。

---

## 内容块（blocks）

每个内容块都有 `type`。

### text：一段文字

```json
{"type": "text", "text": "B3-08、B3-14 两片为 9/24 手套箱水氧超标当天制备，按实验记录剔除。", "source": "数据/batch3_results.csv"}
```

`text` 也可以是列表，每项一段。

### bullets：要点

```json
{"type": "bullets", "items": [
  {"text": "**Zhang 2025**：2 mg/mL 处理组 PCE 从 22.1% 提至 23.4%", "source": "阅读笔记/笔记-Zhang2025-钝化策略.md",
   "sub": ["直接决定了本批的浓度梯度"]},
  "一句话的要点也可以直接写成字符串"
]}
```

- `items`（也认 `points`）里每一项可以是一句话，或 `{"text": ..., "source": ..., "sub": [...]}`。
- `source` 可以是一个文件，也可以是列表；写进备注，被问到时能马上找到材料。
- 海报上每条一两行，一个区块 3～5 条为宜。

### highlight：结论框

```json
{"type": "highlight", "text": "2 mg/mL 组平均 PCE 22.99%，比对照高 2.39 个百分点", "source": "计算记录.md"}
```

浅色底、左侧色条、字号放大加粗。用来放一个区块最重要的一句结论，一个区块最多一个。

### chart：数据图表

```json
{"type": "chart", "caption": "不同 PEAI 浓度下器件的 PCE", "height_ratio": 0.75,
 "chart": {"data": "数据/batch3_results.csv", "type": "bar", "x": "组别", "y": "PCE(%)",
           "error": "sd", "y_min": 18, "baseline": "对照"}}
```

| 字段 | 说明 |
|------|------|
| `caption` | 图注，自动编号「图 1」「图 2」…（`"number": false` 不编号） |
| `height_ratio` | 图高 ÷ 图宽，默认 0.68。栏下方空着时可以调大 |
| `chart.data` | CSV 或 Excel 文件 |
| `chart.sheet` | Excel 工作表名，默认第一个 |
| `chart.type` | `bar` 柱状图（默认）/ `line` 折线图 / `scatter` 散点图 |
| `chart.x` | 横轴列。柱状图、折线图里是分组列；散点图里是数值列 |
| `chart.y` | 数值列，可以是列表（画多个系列） |
| `chart.agg` | `mean`：按 x 分组算均值（柱状图默认）；`none`：每行一个点（折线图、散点图默认） |
| `chart.error` | 误差线：`sd` 标准差（默认）/ `se` 标准误 / `none` |
| `chart.labels` | 是否显示数值标签，默认柱状图和折线图显示 |
| `chart.y_min` / `chart.y_max` | 纵轴范围。柱状图纵轴不从 0 开始时，核对清单会提醒讲解时说明 |
| `chart.x_title` / `chart.y_title` | 坐标轴标题，带上单位 |
| `chart.baseline` | 基准组，计算记录里会多出与它的差值和相对变化 |
| `chart.keep_all` | `true` 时不按备注剔除（只在确实需要时使用） |

- 图表由脚本直接读取数据文件生成，是 PowerPoint 原生图表，可以双击修改。
- 图下方自动写一行小字：数据文件、统计方式、n、剔除了哪些样品。
- 按组算均值时，统计过程写进 `计算记录.md`。

### image：图片

```json
{"type": "image", "image": "器件结构示意图.png", "caption": "反式器件结构与 PEAI 钝化层位置", "schematic": true}
```

| 字段 | 说明 |
|------|------|
| `image` | 图片路径，PNG / JPG。SVG、PDF、EPS 请先导出成 300 dpi 的 PNG |
| `caption` | 图注，自动编号 |
| `width` | 占栏宽的比例，0.2～1，默认 1。按原比例缩放，不会拉伸变形 |
| `schematic` | `true`：示意图（原理图、结构图、流程图，包括「Hopkit 画图」生成的图）。图注会自动加上「（示意图）」 |

- 实验数据图尽量用 `chart` 从原始数据生成；只有表征图、实验照片等没有原始数据表的图才用 `image`。
- AI 生成的图只能当示意图用，必须写 `"schematic": true`。
- 图片的实际打印分辨率会在核对清单里列出：低于 150 dpi 建议换图，低于 100 dpi 必须换图或缩小。

### table：表格

直接读数据文件：

```json
{"type": "table", "data": "数据/batch3_results.csv", "columns": ["device_id", "组别", "PCE(%)"], "max_rows": 8, "caption": "原始数据（节选）"}
```

或者手写（比如把 stats 的结果整理成「均值 ± 标准差」）：

```json
{"type": "table", "caption": "各组光伏参数（均值 ± 标准差）",
 "columns": ["组别", "n", "PCE (%)", "Voc (V)"],
 "rows": [["对照", "6", "20.61 ± 0.55", "1.138 ± 0.012"],
          ["PEAI-2mg", "5", "22.99 ± 0.22", "1.165 ± 0.010"]],
 "source": "计算记录.md"}
```

手写表格里的统计数字必须来自 stats 的结果。海报上的表格建议不超过 8 行、6 列。

---

## 页脚（footer）

```json
"footer": {
  "references": [
    "Zhang Y. et al. Ammonium halide surface passivation for stable perovskite solar cells. 2025."
  ],
  "acknowledgments": "感谢课题组老师和同学在器件制备与测试中的帮助。",
  "qr": {"image": "二维码.png", "caption": "扫码阅读全文"}
}
```

| 字段 | 说明 |
|------|------|
| `references` | 参考文献，自动编号 [1] [2]…。海报上 3～5 条即可 |
| `acknowledgments` | 致谢（基金号照原文写） |
| `qr` | 二维码图片，可写成路径字符串，或 `{"image": ..., "caption": ...}` |

页脚放不下时会自动缩小字号，仍然太多会提醒精简。
