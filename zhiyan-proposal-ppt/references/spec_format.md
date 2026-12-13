# 开题内容 JSON 格式

写在输出目录里，文件名 `开题内容.json`。字符串用英文双引号，最后一项后面不能有逗号。完整示例见 `assets/example_proposal.json`。

## 顶层字段

| 字段 | 必填 | 说明 |
|------|------|------|
| `title` | 是 | 开题题目 |
| `subtitle` | 否 | 副标题，如「硕士学位论文开题报告」 |
| `author` | 否 | 汇报人 |
| `advisor` | 否 | 导师 |
| `group` | 否 | 学院、专业或课题组 |
| `date` | 否 | 日期，如 `2026-11` |
| `materials` | 是 | 材料文件夹，相对本 JSON 所在目录 |
| `slides` | 是 | 页面列表，见下 |
| `minutes` | 否 | 汇报时长（分钟）。写了就按它检查页数（约 max(6, 分钟×0.7) 到 分钟×1.5+2 页）和讲稿字数（按每分钟 240 字估算）；不写时一般 12～24 页 |
| `qa` | 否 | 评委问答预演，见下 |
| `colors` | 否 | `{"primary": "0E4D4A", "accent": "C9A227"}`，6 位十六进制 |
| `font` | 否 | 字体名，学校有要求时写 |
| `template` | 否 | 套学校模板，见 `template.md` |
| `cover` | 否 | `{"notes": "封面讲稿"}` |
| `ending` | 否 | 写 `false` 表示不要结束页 |
| `show_sources` | 否 | 页面上是否显示出处 |
| `output` | 否 | 输出文件名，不写时是 `开题报告_日期.pptx`，重名自动加 `_2` |
| `label`、`author_label`、`advisor_label` | 否 | 封面上「汇报人」「导师」这类字样，学校另有叫法时改 |

## 每页通用字段

| 字段 | 说明 |
|------|------|
| `type` | 页面类型，见下表 |
| `title` | 标题，20 字以内 |
| `key` | 一句话结论，30 字以内，显示在标题下 |
| `notes` | 讲稿，写进备注；程序在末尾自动加「依据：……」 |
| `source` | 依据文件，写相对材料文件夹的路径；每条进展、每个数字都要有 |

## 页面类型

| type | 字段 | 说明 |
|------|------|------|
| `toc` | `items`（可选） | 汇报提纲。不写 `items` 时自动取各 `section` 页的标题 |
| `section` | `title`、`subtitle` | 过渡页 |
| `bullets` | `points` | 每项是字符串，或 `{"text": "…", "source": "…", "sub": ["…"]}` |
| `table` | `columns` + `rows`，或 `data`、`max_rows` | 手写表格，或直接读数据文件；可带 `points`、`source` |
| `chart` | `chart{data, sheet, type, x, y, agg, error, labels, y_min, y_max, x_title, y_title, baseline, keep_all}` | 原生图表，`type` 为 bar / line / scatter；可带 `points`。用于前期基础、预实验数据 |
| `image` | `image`、`caption`、`points` | 放一张图，路径相对材料文件夹 |
| `cards` | `items{title, text, points, source}`、`numbered` | 并列的几块内容，如研究内容、创新点；建议不超过 4 张，`numbered` 默认 true |
| `flow` | `stages{title, items, source}`、`output` | 技术路线，至少 2 个阶段、最多约 6 个 |
| `timeline` | `items{task, start, end, output, milestone, source}`、`future_only` | 进度甘特图，日期写 `2026-09` 这样；开题默认 `future_only` 开启，只画尚未开始的安排 |
| `quote` | `quotes{text, from, note, source}` | 史料、访谈、原文引文，每页 1～2 段，程序会核对引文能否在材料里找到 |
| `formula` | `formulas{latex, label, note}` | 公式，也可以直接写成 LaTeX 字符串；不用装 LaTeX |
| `references` | `items` | 主要参考文献，每项是字符串或 `{"text": "…", "source": "…"}` |
| `discussion` | `questions` 或 `points` | 请老师指导的问题 |
| `ending` | `title`、`points` | 结束页 |

不支持 `plan_review`、`next`、`issues`（这是组会、中期汇报的页型），写了会报错并提示改用别的类型。

## qa（评委问答预演）

```json
"qa": [
  {"q": "为什么选这个方法而不选另一个？", "a": "……", "from": "文献笔记/方法比较.md", "quote": "材料里的原话"},
  {"q": "样本量够吗？", "gap": "材料里没有样本量的论证，请自己补"}
]
```

- 材料里有依据的，写 `a` 和 `from`（依据文件），可以附 `quote`；
- 材料里没有答案的，写 `gap` 说明缺什么，不要替学生编答案；
- 生成时写入 `开题问答预演.md`。

## 数字和引文怎么写

- 数字只能来自材料原文或 `stats` 的结果，不自己算；
- 文献里的数字照笔记原样写，并注明是哪篇文献；
- 开题讲「打算怎么做」：研究内容、方法、计划写「拟」「预计」，已经做完的前期工作单独放在「前期基础」页，别把计划写成结果；
- 「首次」「填补空白」「显著提升」这类词，没有文献依据就不要写，程序会提醒。
