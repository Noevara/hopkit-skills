---
name: zhiyan-lit-search
description: 文献检索·找文献（文献检索、找文献、查文献、搜论文、文献搜索、英文文献、检索式、BibTeX、开题找文献、综述文献）：按关键词在 OpenAlex 里找文献，标题和摘要里出现这些词才算，按年份、开放获取、论文／综述／预印本筛选，按相关度或被引排，自动去重；出 Excel 和 BibTeX；给 DOI 查单篇的作者、期刊、摘要、被引和全文链接。不用注册、不用 Key。触发词包括 文献检索、找文献、查文献、搜论文、文献搜索、英文文献、检索式、BibTeX、开题找文献、综述文献。
allowed-tools: Bash, Read, Write
---

## 触发词

文献检索 / 找文献 / 查文献 / 搜论文 / 文献搜索 / 英文文献 / 检索式 / BibTeX / 开题找文献 / 综述文献

检索和排版都在本机做，免费、不用 Key。只把检索词发给 OpenAlex（免费公开接口），不上传稿件和个人信息。中文摘要要调模型，转到 hopkit-lit-daily（收费，先报价）。

---

## 命令

下文用 `LIT` 代表这一长串（执行时写全；`<技能目录>` 是本文件所在的文件夹，路径有空格时加英文双引号）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/lit.py
```

| 命令 | 作用 |
|---|---|
| `LIT search "short video" attention --year 2021-2025 --limit 20` | 找文献，终端列出来，出 `文献检索_….xlsx` 和同名 json：标题、作者、年份、期刊、类型、被引、是否开放获取；`--oa` 只要能直接看全文的；`--type 综述`；`--sort cited` 按被引、`--sort date` 按时间 |
| `LIT detail 10.3389/fnhum.2024.1383913` | 查单篇：全部作者、发表日期、期刊、摘要、被引、全文链接；也可以给 OpenAlex 编号 `W…` |
| `LIT bib 文献检索_….json` | 从检索结果出 BibTeX，直接粘进 Zotero、EndNote、LaTeX |
| `LIT sample` | 出一份示例 json（不联网） |
| `LIT doctor` | 检查环境、OpenAlex 通不通 |

## 怎么用

1. 先问清楚：找什么主题、要哪几年、要不要只看能免费看全文的、只要综述还是都要、要多少篇。
2. 中文关键词必须换成英文再查（OpenAlex 对中文文献收录少、检索支持差）。给用户几个英文说法让他选，或者按中文翻成 2～3 组英文同义词分别查。
3. 看结果时先看标题和期刊，再把「被引高、年份新、开放获取」的挑出来；不要替用户下「这篇重要」的结论，把指标摆出来。
4. 用户要综述或开题：先出一批候选，再让用户挑；挑完转 hopkit-lit-table 做文献表，转 hopkit-lit-daily 出中文摘要卡片。
5. 检索词太窄查不到：去掉一两个词、放宽年份、去掉 `--oa`。

## 转到别的技能

- 中文摘要卡片、每天跟踪新文献 → hopkit-lit-daily（收费，先报价）
- 把选中的 PDF 做成对比文献表 → hopkit-lit-table
- 参考文献格式核对、改成学校要求的格式 → hopkit-cite-format、hopkit-ref-check
- 期刊选择、投稿 → hopkit-journal-select

## 规矩

- 只把检索词发给 OpenAlex，不发稿件、不上传个人信息；OpenAlex 免费额度按网络共用，额度用完要等明天。
- 不编造文献、DOI、被引次数；查不到就说查不到，不给「应该是这篇」。
- 不替用户判断论文质量，只列被引、年份、期刊、是否开放获取这些客观信息。
- Excel 和 json 不覆盖已有文件，重名自动加 _2。
