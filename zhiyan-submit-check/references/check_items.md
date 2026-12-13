# 检查项定义

本文件列出 `submit_check.py` 的全部检查项。分两类：

- **可自动检测**：程序从稿件文字里统计或匹配得出结果；
- **需人工确认**：程序无法从文字判断，或只能给出线索，需要作者自己核对。

所有自动结果都是近似值，以期刊官方作者指南为准。

---

## 一、可自动检测

### 1. 字数类

| 检查项 | 怎么统计 | 通用标准（无作者指南时） |
|---|---|---|
| 正文词数 | 从关键词（没有关键词就从摘要）之后到「References / 参考文献」之前的段落，含小节标题、致谢和声明，不含 Word 表格、文末图注；英文按空格分词计数，中文按汉字逐字计数，两者相加。.tex 先去掉注释、命令和数学公式再统计 | 不设限，标「需对照作者指南」 |
| 摘要词数 | 找到标题为 Abstract / 摘要 的段落（或 .tex 的 `\begin{abstract}`），统计其后到下一个章节标题（通常是 Keywords）之间的内容；标题和正文写在同一段（「Abstract: ……」）也能识别 | 英文 ≤ 250 词；中文稿 ≤ 300 字 |
| 关键词数量 | 找以 Keywords / Key words / 关键词 开头的行（或 .tex 的 `\keywords{}`），按 `;` `,` `；` `，` `、` 拆分计数 | 4–8 个 |

### 2. 结构类

按章节标题匹配（大小写不敏感，允许前面带编号，如「1. INTRODUCTION」「一、引言」；.tex 匹配 `\section{}` 和 `abstract` 环境）。

| 检查项 | 匹配关键词 |
|---|---|
| 标题 | .docx 第一段非空文字 / Title 样式；.tex 的 `\title{}` |
| 摘要 | Abstract / 摘要 |
| 关键词 | Keywords / Key words / Index Terms / 关键词 |
| 引言 | Introduction / Background / 引言 / 绪论 / 前言 |
| 方法、结果、讨论 | Methods / Experimental / 方法；Results / 结果；Discussion / Results and Discussion / 讨论（通用标准下为「建议」，作者指南里列出时为「必需」） |
| 结论 | Conclusion(s) / Concluding Remarks / 结论 / 结语 |
| 致谢 | Acknowledg(e)ment(s) / 致谢（建议有） |
| 参考文献 | References / Bibliography / Literature Cited / 参考文献；.tex 的 `\bibliography{}` 或 `thebibliography` 环境 |

### 3. 必需声明

在全文段落里搜关键词（出现在标题或正文中都算存在；参考文献条目不搜）。致谢在「结构类」里检查。

| 声明 | 匹配关键词 | 通用要求 |
|---|---|---|
| 利益冲突声明 | conflict(s) of interest / competing interest(s) / declaration of interest / 利益冲突 | 必需 |
| 数据可用性声明 | data availability / availability of data / data access statement / 数据可用性 / 数据可获得性 | 必需 |
| AI 使用声明 | generative AI / AI-assisted / AI-generated / use of AI / large language model / ChatGPT / AI 辅助 / 人工智能辅助 / 生成式人工智能 | 多数出版社要求用过 AI 时声明；未找到标「⚠ 用过 AI 须补充」 |
| 伦理声明 | ethics / ethical approval / informed consent / institutional review board / IRB / 伦理 / 知情同意 | 涉及人或动物时必需，否则标「需人工确认是否适用」 |
| 作者贡献 | author contributions / CRediT / 作者贡献 | 建议有 |
| 基金资助 | funding / financial support / 基金 / 资助 | 建议有 |

### 4. 图表类

| 检查项 | 怎么统计 |
|---|---|
| 图数量 | 全文匹配 `Figure 1` `Fig. 1` `Figs. 1` `图 1` 等，取出现过的**最大编号**；同时报告唯一编号个数，两者不一致（编号跳号）会提醒。附图 `Figure S1` 不计入 |
| 表数量 | 同上，匹配 `Table 1` `表 1`；.docx 里实际嵌入的 Word 表格数也一并报告 |
| 图表引用顺序 | 检查首次引用顺序是否从 1 开始依次出现（如先引 Figure 3 再引 Figure 1 会提醒） |

### 5. 参考文献格式（抽样）

取参考文献节后的前 5 条，逐条判断：

| 字段 | 判断方法 |
|---|---|
| 类型 | 有卷/期/页码或期刊缩写 → 期刊文章；含 Proceedings / Conference / 会议 → 会议论文；含 Press / Publisher / 出版社 / ISBN → 图书；含 http / arXiv → 网页或预印本；其余 → 未识别 |
| 年份 | 是否含 19xx / 20xx |
| 作者 | 是否含「姓, 名缩写」「名缩写 姓」「et al.」或中文姓名 |
| 来源 | 是否含期刊名 / 出版社 / DOI / URL 等来源信息 |
| 编号样式 | `[1]` / `1.` / `(1)` / 作者-年份（无编号） |

**格式一致性**：5 条的编号样式和「年份位置」（紧跟作者 / 在末尾）不一致时提示「格式可能不统一」。条目内容是占位符（如 `...`）或缺年份、缺作者时逐条列出。

### 6. 正文引用与参考文献列表对应

| 稿件 | 检查项 | 判断 |
|---|---|---|
| .docx，编号制参考文献 | 引用编号超出列表 | 正文出现的编号在列表里没有 → ✗ |
| | 列表条目未被引用 | 列表里的编号正文没出现过 → ⚠ |
| | 首次引用顺序 | 各编号第一次出现的顺序不是 1、2、3… → ⚠（顺序编号制期刊要求按首次引用排序） |
| .tex，`thebibliography` | `\cite` 的键在 `\bibitem` 里没有 | ✗（编译后显示 [?]） |
| | `\bibitem` 没有被 `\cite` | ⚠ |
| .tex，BibTeX / biblatex | 列表由 .bib 生成 | 需人工确认：编译后检查有没有 [?] |
| 作者-年份制 | — | 需人工确认 |

.docx 能识别的引用写法：`[1]`、`[2,3]`、`[4-6]`、`[4–6]`、`Ref. 7`、`Refs. 8-11`、`文献[3]`。Word 里的上标数字引用识别不了，标「需人工确认」。图注和表格里的引用也算。

### 7. 对照作者指南

提供 `--guidelines` 时，从 .txt 中用正则提取：

| 限制 | 能识别的写法（举例） |
|---|---|
| 正文字数上限 | word limit: 8000 / main text should not exceed 8,000 words / up to 8000 words / 正文不超过 8000 字 |
| 摘要字数上限 | abstract: 250 words / abstract of no more than 250 words / 摘要不超过 300 字 |
| 关键词数量 | 4-6 keywords / keywords: 4–6 / between 3 and 6 keywords / 关键词 3～5 个 |
| 图数量上限 | up to 6 figures / maximum of 8 figures / figures ≤ 8 / 图不超过 6 幅 |
| 表数量上限 | up to 4 tables / tables ≤ 6 / 表不超过 4 个 |
| 参考文献数量上限 | references: up to 50 / no more than 60 references / unlimited（视为不限） |
| 必需章节/声明 | 指南里出现 Conflict of Interest Statement、Data Availability Statement 等字样即视为期刊要求 |

提取不到的项退回通用标准。

---

## 二、需人工确认

| 检查项 | 原因 |
|---|---|
| 图分辨率 | 无法从 .docx/.tex 的文字部分得知原始图片 dpi，请检查投稿用的原图（通用：线条图 ≥ 600 dpi，照片/彩图 ≥ 300 dpi） |
| 图片文件格式 | TIFF / EPS / PDF 等要求以期刊为准 |
| 参考文献是否符合期刊样式 | 程序只抽样看是否大致一致，具体样式（APA / ACS / Vancouver 等）需对照指南 |
| 参考文献真实性 | 不在本技能范围，可用 zhiyan-ref-check 核验 |
| 伦理声明是否适用 | 研究是否涉及人或动物由作者判断 |
| 页面版式 | 行号、行距、字体、页边距等以期刊模板为准 |
| 投稿信与补充材料 | Cover letter、Highlights、Graphical abstract、Supporting Information 不在稿件文字里 |
| 作者信息与 ORCID | 匿名评审要求、通讯作者信息等 |

---

## 三、通用标准（无作者指南时）

| 项目 | 标准 |
|---|---|
| 摘要 | 英文 ≤ 250 词；中文稿 ≤ 300 字 |
| 关键词 | 4–8 个 |
| 参考文献 | 格式一致（编号样式、年份位置统一） |
| 必需声明 | 利益冲突、数据可用性；AI 使用声明建议提供 |
| 图分辨率 | ≥ 300 dpi（需人工确认） |
| 正文字数 / 图表数 | 不设通用上限，标「需对照作者指南」 |
