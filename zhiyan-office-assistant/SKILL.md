---
name: zhiyan-office-assistant
description: 办公助手·办公自动化·办公文档（Word、PDF）：办公文档的总入口：在本机合并、拆分 PDF，取 PDF 文字，合并 Word，合并多张 Excel 和 CSV 并标明来源，Word 和 Markdown 互转，xlsx 和 csv 互转；扫描件识别、会议纪要、周报、汇报 PPT、公文排版、发票整理、脱敏等用对应的技能。写出来的都是新文件，原文件不动、不覆盖。自带的功能在本机运行，不用注册、不用 Key。触发词包括 办公助手、办公自动化、办公文档、PDF合并、PDF拆分、PDF转文字、Word合并、Excel合并、表格合并、Markdown转Word、Word转Markdown、csv转excel。
allowed-tools: Bash, Read, Write
---

## 触发词

办公助手 / 办公自动化 / 办公文档 / PDF合并 / PDF拆分 / PDF转文字 / Word合并 / Excel合并 / 表格合并 / Markdown转Word / Word转Markdown / csv转excel

先用本技能自带的功能，再按需要用别的 Hopkit 技能。自带的功能在本机运行，不联网、不用注册、不用 Key。

---

## 命令

下文用 `OF` 代表这一长串（执行时写全；`<技能目录>` 是本文件所在的文件夹，路径有空格时加英文双引号）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/office.py
```

首次运行会自动准备 Python 环境（约 1～2 分钟，只需一次）。

| 命令 | 作用 |
|---|---|
| `OF info "文件"` | 看概况：页数、行列数、是不是扫描件 |
| `OF pdf-merge a.pdf b.pdf` | 按给的顺序合并 |
| `OF pdf-split a.pdf --pages 1-3,5` | 取指定的页；不写 `--pages` 就按 `--every N` 拆，默认一页一个 |
| `OF pdf-text a.pdf` | 取出文字，按页分开 |
| `OF docx-merge a.docx b.docx` | 合并 Word，每个从新的一页开始 |
| `OF docx-md a.docx` | Word 转 Markdown，只有文字、标题和表格 |
| `OF md-docx a.md --kind letter` | Markdown 转 Word，`--kind` 可选 letter（仿宋四号）、essay（宋体小四）、resume（五号紧凑） |
| `OF xlsx-merge a.xlsx b.csv` | 按表头名合并，第一列写来源 |
| `OF xlsx-csv a.xlsx` | 每张表一个 csv |
| `OF csv-xlsx a.csv` | 0 开头的编号、身份证号留成文字 |
| `OF find "用户的原话"` | 找该用哪个技能，写明免费还是要 Key、装没装 |
| `OF list` | 列出全部能做的事和对应的技能 |
| `OF doctor` | 检查运行环境 |

---

## 怎么用

1. 先跑 `info` 看清楚文件是什么，再决定用哪个命令。合并时和用户确认**顺序**。
2. 除 `pdf-split` 和 `xlsx-csv` 外都可以加 `--out 路径` 指定写到哪。重名时自动在文件名后加 _2，不覆盖。
3. 做完告诉用户：写到哪、几页或几行、有哪些提醒。`xlsx-merge` 打印的 ⚠ 要原样告诉用户，列名不一样的先问是不是同一列。
4. 不在上面的活，用 `find` 找技能。

**做不了的照实说**：

- 有图片、脚注、超链接、自动编号的 Word，`docx-merge` 会拒绝，直接拼会丢内容，按提示请用户在 Word 里插入。
- 旧格式 .doc、.xls 请用户先在 Office 或 WPS 里另存为 .docx、.xlsx。
- 有打开密码的 PDF 不破解。
- 合并表格、转 csv 取的是公式算好的值；文件从没在 Excel 或 WPS 里保存过的，公式格会是空的，命令会打印 ⚠ 列出是哪些格，要告诉用户。

## 规矩

- 不删、不改、不覆盖原文件，不要用别的命令去动。
- 表里的数字不改、不补；看不清的地方告诉用户，不猜。
- 文件里有身份证号、手机号的，回复里不要整段念出来。

## 转到别的技能

1. `find` 会列出最对得上的几个技能。只挑一个最合适的告诉用户，不要一口气全推荐。
2. 显示「已装」的：先读同一个上级文件夹里那个技能的 SKILL.md，按它的说明做，不要凭印象。
3. 显示「没装」的：告诉用户在 SkillHub 里搜技能名装上，装好新开一个对话。**不要自己下载安装，也不要假装已经做了。** 用户不想装，就用本技能和你自己的能力尽量做，并说清楚少了什么。
4. 显示「要 Key」的：把注册链接和费用说明告诉用户，先报价、本人同意才做。免费能做的先做，不要一上来就让用户注册。
