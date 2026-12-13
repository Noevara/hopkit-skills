---
name: zhiyan-results-check
description: 结果与统计自查：读取稿件结果部分，按检验值和自由度复算 t、F、χ²、r、z 的 p 值，检查 p 值写法、显著性措辞、自由度与样本量、偏 η²、百分比、正文与表格数字是否一致、效应量和多重比较校正是否报告；带上原始数据时还会核对均值和标准差。输出要改 / 提醒清单。触发词包括结果与统计自查、统计自查、结果自查、p值核对、复算p值、检查统计结果、显著性检查、results check、statistics check、p-value check、statcheck。
allowed-tools: Bash, Read, Write
---

## 触发词

结果与统计自查 / 统计自查 / 结果自查 / p 值核对 / 复算 p 值 / 检查统计结果 / 显著性检查 / results check / statistics check / p-value check / statcheck

**不触发**：投稿格式（字数、声明、参考文献对应）请用 zhiyan-submit-check；参考文献真假请用 zhiyan-ref-check；帮用户做统计分析、选检验方法不在本技能范围。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 复算 p 值 | 正文和表格里的 t、F、χ²、r、z，按检验值和自由度复算双侧 p，考虑四舍五入后和报告值对比 |
| 单侧 p | 报告 p 正好是双侧 p 的一半、文中又没写「单侧」时指出来 |
| 写法和数值 | p = .000、r 大于 1、F 为负、自由度超出样本量、偏 η² 和 F 对不上、n（%）算错 |
| 措辞 | 「显著」配 p ≥ .05、「不显著」配 p < .05、「边缘显著」「趋势显著」 |
| 报告完整性 | 没写自由度、同一句没有效应量、做了事后比较却没写校正方法、「±」没说明是 SD 还是 SE |
| 正文对表格 | 正文提到「表 n」时，句中的 M、SD 在表 n 里找不到 |
| 原始数据（可选） | 带 .csv / .xlsx 原始数据时，按分组算每个数值列的 M、SD，看稿件里有没有 |

每项的判断方法见 `references/check_items.md`。

**不支持**：PDF 稿件；Word 公式编辑器里的统计量、图片形式的表格；回归表里 B / β / SE 本身（只核对 t 和 p 两列）。**不判断**统计方法用得对不对。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-results-check`（Claude Code 是 `~/.claude/skills/zhiyan-results-check`，OpenCode 是 `~/.config/opencode/skills/zhiyan-results-check`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-results-check`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-results-check`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-results-check`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-results-check`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-results-check`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-results-check`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-results-check`（Codex 在 Windows 上用 PowerShell 执行命令，PowerShell 不认 `%USERPROFILE%`，命令里请写 `$env:USERPROFILE\.codex\skills\zhiyan-results-check` 或完整路径，如 `C:\Users\你的用户名\.codex\skills\zhiyan-results-check`；路径里有空格时整段加英文双引号）

所有命令的形式都是：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/results_check.py <子命令> ...
```

下文简写为 `results_check.py <子命令> ...`。

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。不需要自己装 Python，首次运行会自动准备（约 1～2 分钟，只需一次）。
2. 检查程序在本机运行，不联网。但你在对话里让 AI 助手读稿件和数据时，内容会发送给所用的模型服务，**未发表的稿件和数据是否可以这样处理，请自己判断**。

---

## 敏感信息拦截

运行 `check` 时，脚本会先在本机检查：稿件只查「秘密★」「内部资料」等密级标志（作者的邮箱、电话不拦）；`--data` 给的原始数据还会查手机号、身份证号、邮箱、学号等个人信息。查到了就**停下，不处理、不扣费**，退出码 4：

- **原始数据里有个人信息（⚠ 开头）**：把终端里的类别和数量告诉用户，让用户选：
  1. 先用「敏感信息检查」技能（zhiyan-privacy-check）生成脱敏副本，`--data` 改用「脱敏_…」文件夹里的副本；
  2. 用户明确说这些内容可以发给 AI，原命令加 `--privacy-ok` 重新运行。

  用户答复之前不要加 `--privacy-ok`，也不要自己打开数据文件查看。
- **有密级标志（⛔ 开头）**：涉密文件不能用 AI 处理，如实告诉用户。只有用户明确说某个文件是误报，才加 `--not-classified <文件名>`，每个文件写一次，不能替用户决定。

---

## 完整工作流

### 1. 准备材料

先确认（用户已经说过的不再问）：

- **稿件**：.docx 或 .tex。只有 PDF 时，请用户提供 Word / LaTeX 源文件，或把结果部分复制进一个 .txt；旧版 .doc 先另存为 .docx；
- **原始数据**（可选）：.csv 或 .xlsx，一行一个被试，有一列分组（如「组别」）。SPSS 的 .sav 先另存为 .csv。没有也能查，只是少了均值、标准差核对。

可以先用 `assets/example_manuscript.docx` 和 `assets/example_data.csv` 跑一遍看效果。

### 2. 运行检查

```
results_check.py check "稿件.docx" --data "原始数据.csv"
```

没有原始数据时去掉 `--data`。报告默认写到稿件旁边的「结果自查_稿件名/结果与统计自查.md」，`--out 目录` 可改位置。

终端最后一行是统计摘要：复算了几处检验、几处一致、要改几处、提醒几处。

### 3. 读报告，向用户说明

用 Read 打开 `结果与统计自查.md`，按下面顺序告诉用户：

1. **要改**：逐条说明哪一段、哪个数对不上、复算结果是多少。不要替用户判断是检验值、自由度还是 p 抄错了，请用户回到统计软件输出里核对；
2. **提醒**：边缘显著、没写自由度、没报效应量、没写校正方法等，说明审稿人为什么常问，请用户决定改不改；
3. **复算明细**：用户问某处为什么判一致 / 不一致时再展开；
4. **需人工确认**：原样列出。

用户追问某项怎么判的，查 `references/check_items.md` 回答。

### 4. 修改后复查

用户改完稿件后，重新运行同一条命令，确认「要改」都消失。

---

## 规矩

| 规矩 | 怎么做 |
|------|--------|
| 不改原文件 | 稿件和数据只读不改，报告写在新文件夹里；改稿由用户自己做 |
| 不编数字 | 复算只能说明数字之间对不上，正确的值必须由用户从统计软件输出里核对后填写；不要替用户「改成」复算的 p |
| 不评判方法 | 不判断该用 t 检验还是非参数检验、模型设得对不对；用户问到时建议咨询导师或统计专业人员 |
| 不帮凑显著 | 不建议换单侧、删数据、换方法让结果变显著；p ≥ .05 就按不显著报告 |
| 结果是辅助 | 识别靠常见写法，漏识别和误报都可能有；报告末尾的免责说明照原样保留 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 识别到 0 处检验 | 统计量可能在公式编辑器或图片里；或者写法特殊（如「t值为2.31」）。改成 `t(58) = 2.31, p = .025` 这种写法再跑 |
| 很多「没写自由度」 | 中文期刊常写 `t = 2.31, P < 0.05`。多数 SCI / SSCI 期刊要求写自由度，按 APA 格式补上即可 |
| 单侧检验被判成要改 | 在结果或方法部分写明「单侧检验」或「one-tailed」并说明理由，重跑后会判为一致 |
| 表格没复算 | 表头要有 `t` / `F` / `r(58)` 这类统计量列；df 写在单独一列或表头括号里，p 写在单独一列或用星号标注 |
| 原始数据的均值显示 ⚠ | 可能是稿件抄错，也可能是保留位数不同、分组列选错、或变量没报告，逐条确认即可 |
| 想检查运行环境 | 运行 `node <技能目录>/scripts/zhiyan_env.mjs doctor`，会列出各项检查结果和处理办法 |
