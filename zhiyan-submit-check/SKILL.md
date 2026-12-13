---
name: zhiyan-submit-check
description: 投稿前格式自查：对照期刊作者指南，检查稿件的字数、摘要长度、关键词、图表数量和编号、章节结构、必需声明、正文引用与参考文献列表是否对应、参考文献格式，输出检查清单。触发词包括投稿前检查、格式自查、投稿前格式、作者指南、author guidelines、submission checklist、pre-submission check、journal format check。
allowed-tools: Bash, Read, Write
---

## 触发词

投稿前检查 / 格式自查 / 投稿前格式 / 作者指南 / author guidelines / submission checklist / pre-submission check / journal format check

**不触发**：核验参考文献真假请用 zhiyan-ref-check；逐条回复审稿意见请用 zhiyan-review-response。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 字数统计 | 正文字数（英文按空格分词、中文逐字）、摘要字数、关键词个数 |
| 结构检查 | 标题、摘要、关键词、引言、方法、结果、讨论、结论、致谢、参考文献是否都有 |
| 图表 | 按正文引用编号统计图、表数量，检查编号是否连续、是否按顺序首次引用 |
| 必需声明 | 利益冲突、数据可用性、AI 使用、伦理、作者贡献、基金资助 |
| 引用对应 | 正文引用的编号在列表里有没有、列表条目有没有被引用、首次引用顺序；.tex 检查 `\cite` 和 `\bibitem` 是否对应 |
| 参考文献格式 | 抽查前 5 条：作者、年份、来源是否齐全，编号样式和年份位置是否一致 |
| 对照作者指南 | 提供作者指南 .txt 后，自动提取字数、图表数、关键词个数、必需章节和声明等要求逐项对比 |

**不支持**：PDF 稿件（请用 .docx 或 .tex）；图片分辨率、版式、投稿系统里的其他材料只能列为「需人工确认」。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-submit-check`（Claude Code 是 `~/.claude/skills/zhiyan-submit-check`，OpenCode 是 `~/.config/opencode/skills/zhiyan-submit-check`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-submit-check`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-submit-check`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-submit-check`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-submit-check`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-submit-check`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-submit-check`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-submit-check`

所有命令的形式都是：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/submit_check.py <子命令> ...
```

下文简写为 `submit_check.py <子命令> ...`。

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。不需要自己装 Python，首次运行会自动准备（约 1～2 分钟，只需一次）。
2. 检查程序在本机运行，不联网。但你在对话里让 AI 助手读稿件时，内容会发送给所用的模型服务，**未发表的稿件是否可以这样处理，请自己判断**。

---

## 涉密拦截

运行 `check` 时，脚本会先在本机检查文件里有没有「秘密★」「机密」「内部资料」等密级标志（稿件里作者的邮箱、电话不拦）。查到了就**停下，不处理、不扣费**，退出码 4，终端里是 ⛔ 开头的提示：

- 涉密文件不能用 AI 处理，如实告诉用户；
- 只有用户明确说某个文件是误报（比如标题里正好有「秘密」二字），才加 `--not-classified <文件名>`，每个文件写一次，不能替用户决定。

---

## 完整工作流

### 1. 准备材料

先确认（用户已经说过的不再问）：

- **稿件**：.docx 或 .tex。只有 PDF 时，请用户提供投稿用的 Word 或 LaTeX 源文件；旧版 .doc 先在 Word 里另存为 .docx；
- **作者指南**（建议提供）：请用户打开目标期刊的 Guide for Authors 页面，把文字复制粘贴进一个 .txt 文件。没有就按通用标准检查，字数、图表数量等只能标「需对照作者指南」。格式参考 `assets/example_guidelines.txt`。

不要替用户选期刊，也不要凭印象补写某个期刊的要求。

### 2. 运行检查

```
submit_check.py check "稿件.docx" --guidelines "作者指南.txt"
```

没有作者指南时去掉 `--guidelines`。结果默认写到稿件旁边的「投稿检查_稿件名/投稿前检查清单.md」，`--out 目录` 可改位置。

终端最后一行是统计摘要：正文字数、摘要字数、关键词、图、表、参考文献条数，以及通过 / 未通过 / 需确认各几项。

### 3. 读清单，向用户说明

用 Read 打开 `投稿前检查清单.md`，按下面顺序告诉用户：

1. **✗ 未通过**：逐条说明问题在哪、怎么改（如「缺数据可用性声明，指南要求放在参考文献之前」）；
2. **⚠ 提醒**：编号不连续、引用顺序不一致、参考文献未被引用、格式不统一等，请用户确认是否需要改；
3. **需对照作者指南 / 需人工确认**：列出来让用户自己核对，比如图片分辨率要看原图。

清单里每项的判断方法见 `references/check_items.md`。用户追问某项为什么这样判，就查这个文件回答。

### 4. 修改后复查

用户改完稿件后，重新运行同一条命令，确认 ✗ 都消失。

---

## 规矩

| 规矩 | 怎么做 |
|------|--------|
| 不改原文件 | 稿件和作者指南只读不改；需要补的声明、改的内容由用户自己写进稿件 |
| 不编要求 | 期刊要求以用户提供的作者指南为准，指南里没写的不替期刊下结论 |
| 不编内容 | 缺的声明可以给出常见写法供用户参考，但资助编号、伦理批件号、数据存放位置等具体信息必须由用户提供 |
| 结果是近似值 | 字数口径、图表按引用编号推算、参考文献只抽查 5 条，都以期刊官方要求为准 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 「不支持 PDF」 | 用投稿用的 .docx 或 .tex 源文件 |
| 摘要字数为 0 | 稿件里没有单独的 Abstract / 摘要 标题段，或标题拼写不同；确认后在稿件里加上标题 |
| 图数量比实际少 | 程序按正文引用的最大编号计，正文没引用的图不算；请检查是否每张图都在正文里引用了 |
| 引用对应显示「需人工确认」 | 稿件用的是上标数字引用或作者-年份制，程序识别不了，请人工核对 |
| 作者指南的数字没提取到 | 程序按常见英文 / 中文写法提取，写法特殊时会漏；清单末尾会列出没提取到的项，请手动核对 |
| 想检查运行环境 | 运行 `node <技能目录>/scripts/zhiyan_env.mjs doctor`，会列出各项检查结果和处理办法 |
