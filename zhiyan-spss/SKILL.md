---
name: zhiyan-spss
description: SPSS数据分析·t检验·方差分析（卡方、相关、回归、三线表）：读 Excel、CSV 数据，做描述统计、频数、正态性检验、独立样本 / 配对 / 单样本 t 检验、单因素方差分析（方差齐性检验、Welch 校正、Tukey HSD / Games-Howell 事后比较、η² 和 ω²）、卡方检验（连续性校正、Fisher 精确检验、Cramér's V）、Pearson / Spearman 相关、线性回归（β、VIF、哑变量）、二元 Logistic 回归（OR 和置信区间、Nagelkerke R²、Hosmer-Lemeshow）、Mann-Whitney U、Kruskal-Wallis（Dunn 两两比较）、Wilcoxon 符号秩检验。口径和 SPSS 一致，结果写成三线表 Word（表号自动接着编）和结果段落草稿，可选 APA 写法。全部在本机做，免费、不联网、不用 Key，数据不上传。触发词包括 SPSS、SPSS数据分析、SPSS统计、t检验、方差分析、卡方检验、相关分析、线性回归、Logistic回归、非参数检验、正态性检验、描述统计、三线表、论文数据分析、数据统计。
allowed-tools: Bash, Read, Write
---

## 触发词

SPSS / SPSS数据分析 / SPSS统计 / t检验 / 方差分析 / 卡方检验 / 相关分析 / 线性回归 / Logistic回归 / 非参数检验 / 正态性检验 / 描述统计 / 三线表 / 论文数据分析 / 数据统计

全部在本机算，免费、不联网、不用 Key，数据不上传。

---

## 命令

下文用 `SP` 代表这一长串（执行时写全；`<技能目录>` 是本文件所在的文件夹，路径有空格时加英文双引号）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/spss.py
```

| 命令 | 作用 |
|---|---|
| `SP vars 数据.xlsx` | 列出变量：类型（数值 / 分类 / 分类或等级）、缺失几个、取值范围或类别。**每份数据先跑这个** |
| `SP describe 数据.xlsx --vars 成绩 压力` | 描述统计（N、最小最大、M、SD、中位数、偏度、峰度） |
| `SP freq 数据.xlsx --vars 性别 年级` | 频数、百分比、累计百分比 |
| `SP normal 数据.xlsx --vars 成绩 --by 性别` | 正态性检验（Shapiro-Wilk），`--by` 分组看 |
| `SP ttest 数据.xlsx --y 成绩 --by 性别` | 独立样本 t 检验（自动看 Levene，方差不齐用 Welch），Cohen's d；分组超过两类时 `--groups 大一 大三` 挑两类 |
| `SP paired 数据.xlsx --a 前测 --b 后测` | 配对样本 t 检验（dz、差值置信区间、两次的相关） |
| `SP ttest1 数据.xlsx --y 成绩 --mu 70` | 单样本 t 检验（和某个值比） |
| `SP anova 数据.xlsx --y 成绩 --by 年级` | 单因素方差分析：Levene、Welch F（方差不齐时）、η²、ω²、事后比较（齐用 Tukey HSD，不齐用 Games-Howell） |
| `SP chisq 数据.xlsx --a 性别 --b 吸烟` | 卡方检验：交叉表（行百分比）、Cramér's V；2×2 加连续性校正、Fisher 精确检验和 OR；期望频数小于 5 的格子会提醒 |
| `SP corr 数据.xlsx --vars 压力 睡眠 成绩` | 相关矩阵（带 M、SD，论文常用格式）；`--spearman` 等级相关 |
| `SP reg 数据.xlsx --y 成绩 --x 压力 睡眠 --cat 年级` | 线性回归：B、SE、β、t、p、置信区间、VIF、R²、调整 R²、F、Durbin-Watson；`--cat` 分类自变量自动做哑变量（第一类做参照） |
| `SP logit 数据.xlsx --y 是否焦虑 --x 压力 --cat 性别 --event 是` | 二元 Logistic 回归：B、Wald、OR 和 95% CI、Nagelkerke R²、Hosmer-Lemeshow、预测正确率；`--event` 写算作 1 的那类 |
| `SP mw 数据.xlsx --y 成绩 --by 性别` | Mann-Whitney U（两组，不正态时用），r 效应量 |
| `SP kw 数据.xlsx --y 成绩 --by 年级` | Kruskal-Wallis H（多组，不正态时用），Dunn 两两比较（Bonferroni 校正） |
| `SP wilcoxon 数据.xlsx --a 前测 --b 后测` | Wilcoxon 符号秩检验（配对，不正态时用） |
| `SP doctor` | 检查运行环境 |

通用选项：列名可以写全名、`#序号`（`#3`）或能唯一对上的一部分；`--sheet 工作表名`；`--apa` 用 APA 写法（p = .023）；`--out 文件夹`；`--new` 另起一份 Word。

结果每次都**追加**到数据旁边的 `统计结果_<文件名>/统计结果.docx`：三线表，表号接着往下编，表下有注（显著性星号、用了哪一行结果），后面跟【结果段落草稿】。屏幕上同时打印纯文本表。

## 怎么用

1. 先 `SP vars` 看清变量。用 1、2 编码的分类变量（性别 1=男 2=女）会显示「分类或等级」：做 t 检验、方差分析时放在 `--by`，回归里放 `--cat`，别放 `--x`。问用户编码含义，写结论时换成文字。
2. 问清研究问题再选方法，不要把所有检验都跑一遍：
   - 两组比均值 → `ttest`；三组及以上 → `anova`；同一批人前后测 → `paired`；
   - 两个分类变量有没有关系 → `chisq`；两个连续变量 → `corr`；
   - 预测连续结果 → `reg`；预测是 / 否 → `logit`；
   - 小样本（每组 < 30）且不正态 → 对应的非参数 `mw`、`kw`、`wilcoxon`（程序会提醒）。
3. 报结果照表里来，**不改数字**；段落草稿交给用户前读一遍，「显著高于」这类方向和表里的均值核对一致。
4. 缺失值按「列表删除」（该分析用到的变量有一个缺就整行不算），程序会说删了几条；缺失多时提醒用户说明处理方法。
5. 问卷类数据（信度、效度、因子分析、中介调节）转到 hopkit-survey-stats；心理学实验试次数据、重复测量方差分析转到 hopkit-psych-exp；算样本量转到 hopkit-sample-size；画图转到 hopkit-data-figure。

## 规矩

- 只按用户给的真实数据算。**不编数据、不改数据凑显著**，不删「不听话」的样本让 p 变小；用户要求这样做时拒绝，并说明只能按事先定好的规则剔除（例如作答时间过短），且要在论文里写明。
- 不显著就如实写不显著，可以建议报告效应量和置信区间，不帮着换方法「找显著」。
- p 值写法：小于 0.001 写「p < 0.001」，其余写三位小数；带 * 的是显著性标记，表注已说明。
- 结果段落是草稿，提醒用户按学校或期刊格式核对后再用。
