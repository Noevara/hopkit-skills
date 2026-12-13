---
name: zhiyan-excel-formula
description: Excel函数·Excel公式（说人话出公式，放进你的表里先算一遍）：用户说要算什么，先看清表里有哪些列和数据类型，再写公式（VLOOKUP、XLOOKUP、INDEX MATCH、SUMIFS、COUNTIFS、IF、DATEDIF、TEXT、身份证取生日性别等），放进用户自己的表里本机逐行算一遍，报错的、和现有值对不上的标出来，确认没问题再另存一份填好公式的表；解释看不懂的公式；核对表里已有公式的 #N/A、#DIV/0!、整列写法不一致、VLOOKUP 漏写 FALSE、文本型数字。表格不上传，免费，不用注册、不用 Key。触发词包括 Excel函数、Excel公式、写公式、VLOOKUP、XLOOKUP、SUMIFS、COUNTIF、IF函数、公式报错、#N/A、公式怎么写、WPS公式。
allowed-tools: Bash, Read, Write
---

## 触发词

Excel函数 / Excel公式 / 写公式 / VLOOKUP / XLOOKUP / SUMIFS / COUNTIF / IF函数 / 公式报错 / #N/A / 公式怎么写 / WPS公式

全部在本机算，表格不上传，免费、不用 Key。

---

## 命令

下文用 `XF` 代表这一长串（执行时写全；`<技能目录>` 是本文件所在的文件夹，路径有空格时加英文双引号）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/xf.py
```

| 命令 | 作用 |
|---|---|
| `XF look 表.xlsx` | 看表：每张表的列、类型、例子、文本型数字、前后空格、已有公式 |
| `XF try 表.xlsx --cell G2 --formula "=…"` | 把公式放在 G2 往下拉，抽查 12 行算出结果 |
| `XF try … --expect F` | 和 F 列现有值逐行比（换公式、验证旧公式时用） |
| `XF write 表.xlsx --cell G2 --formula "=…" --header 合计` | 另存「表_公式.xlsx」，G 列填好公式；原文件不动 |
| `XF explain "=VLOOKUP(…)"` | 解释公式：用到的函数、$ 的意思、常见错误、版本要求 |
| `XF check 表.xlsx` | 核对已有公式：报错、整列写法不一致、近似匹配、公式存成文本、文本型数字 |
| `XF funcs [关键词]` | 常用函数速查 |
| `XF doctor` | 检查运行环境 |

- `--sheet` 选表（默认第一张）；`try` 的 `--all` 每行都算，`--n` 抽查行数，`--to` 拉到第几行。
- 支持 .xlsx、.xlsm、.csv（csv 只能 try，不能 write）；.xls、WPS 的 .et 先另存为 .xlsx。

## 怎么用

1. 先 `XF look`，看清列名、数据在哪一行开始、数字是不是存成了文本、有没有前后空格；问清楚用户的 Excel / WPS 版本（老版本没有 XLOOKUP、FILTER、IFS、TEXTJOIN）。
2. 按用户的话写公式：引用用真实列，查找区域加 `$`，VLOOKUP 第 4 个参数写 FALSE；版本不确定时优先写老版本也能用的（INDEX + MATCH、IF 套 IF）。
3. `XF try` 算一遍：结果不对、有 #N/A 就看提示改（多半是空格、文本型数字、查找列不在第一列），改到对为止；有现成结果列的用 `--expect` 对一遍。
4. 回复用户：公式本身（可以直接复制）、放在哪一格、往下拉、抽查的几行结果、每一段是什么意思。用户要文件就 `XF write`。
5. 用户贴来报错的公式：`XF explain`；整张表的公式有问题：`XF check`。

## 转到别的技能

- 多个表合并、清洗、去重、按学号跨表匹配、拆成多个文件（不写公式直接出结果）→ hopkit-excel-batch。
- t 检验、方差分析、回归 → hopkit-spss；画图表 → hopkit-data-figure；PDF 里的表 → hopkit-pdf-tools；对账 → hopkit-bill-check。

## 规矩

- 本机按 Excel 的规则算，个别函数（INDIRECT、OFFSET、宏、外部链接、数组溢出）可能算不了或和 Excel 有细微差别；结论里说「本机抽查过」，最终以用户 Excel 里的结果为准。
- 公式不编结果：没 try 过的公式要说明没验证；用户不给表，就按用户说的列名写，并说清楚要把列字母换成实际的。
- 原文件不改；write 只另存，原表有图表、透视表时提醒可能丢，建议复制公式到原表。
- 表里有身份证号、手机号、工资时，回复里只举必要的一两行，不整列贴出来。
