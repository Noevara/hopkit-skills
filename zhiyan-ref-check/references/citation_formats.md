# 参考文献格式规则

本技能排版时采用的规则。学校或期刊有自己的细则时，以学校或期刊要求为准。

## GB/T 7714-2015（顺序编码制）

### 通用规则

| 项目 | 规则 | 示例 |
|------|------|------|
| 作者 | 姓在前、名缩写在后，缩写不加点；中文作者写全名 | `He K, Zhang X`、`王小明` |
| 作者数量 | 最多列 3 位，之后加「, et al」或「, 等」 | `Vaswani A, Shazeer N, Parmar N, et al` |
| 文献类型标识 | 期刊 [J]、会议论文 [C]、专著 [M]、学位论文 [D]、报告 [R]、标准 [S]、专利 [P]、电子资源 [EB/OL] | |
| 出版地、出版者缺失 | 用 [S.l.]、[s.n.] 占位 | `[S.l.]: [s.n.], 2020` |
| DOI | 有 DOI 的附在末尾 | `DOI: 10.1038/nature14539.` |
| 编号 | 按正文中首次出现的顺序编号 | |

### 各类型格式

期刊论文：

```
作者. 题名[J]. 刊名, 年, 卷(期): 起-止页. DOI: xxx.
LeCun Y, Bengio Y, Hinton G. Deep learning[J]. Nature, 2015, 521(7553): 436-444. DOI: 10.1038/nature14539.
```

会议论文：

```
作者. 题名[C]//会议录名. 出版地: 出版者, 年: 起-止页. DOI: xxx.
Devlin J, Chang M W, Lee K, et al. BERT: Pre-training of deep bidirectional transformers for language understanding[C]//Proceedings of NAACL-HLT 2019. Stroudsburg: Association for Computational Linguistics, 2019: 4171-4186.
```

专著：

```
作者. 书名[M]. 出版地: 出版者, 年.
Swales J M. Genre analysis: English in academic and research settings[M]. Cambridge: Cambridge University Press, 1990.
```

预印本（arXiv 等）：

```
作者. 题名[EB/OL]. (发布年)[引用日期]. 网址.
Zhao W X, Zhou K, Li J, et al. A survey of large language models[EB/OL]. (2023)[2026-10-08]. https://arxiv.org/abs/2303.18223.
```

引用日期默认填核验当天，可改成实际查阅的日期。

## APA 7

### 通用规则

| 项目 | 规则 | 示例 |
|------|------|------|
| 作者 | 姓, 名缩写（带点）；最后一位前加 & | `He, K., Zhang, X., & Sun, J.` |
| 作者数量 | 最多列 20 位；超过时列前 19 位，加「. . .」再列最后一位 | |
| 年份 | 紧跟作者，括号括起 | `(2015).` |
| 斜体 | 期刊名和卷号斜体；专著书名、预印本题名斜体 | |
| 页码 | 用短横线（–） | `436–444` |
| 文章编号 | 没有页码、只有文章编号时写 Article N | `6(1), Article 75` |
| DOI | 写成链接形式 | `https://doi.org/10.1038/nature14539` |
| 排序 | 按第一作者姓氏字母排序 | |

### 各类型格式

期刊论文：

```
LeCun, Y., Bengio, Y., & Hinton, G. (2015). Deep learning. Nature, 521(7553), 436–444. https://doi.org/10.1038/nature14539
```

会议论文：

```
Bender, E. M., Gebru, T., McMillan-Major, A., & Shmitchell, S. (2021). On the dangers of stochastic parrots: Can language models be too big? In Proceedings of the 2021 ACM Conference on Fairness, Accountability, and Transparency (pp. 610–623). ACM. https://doi.org/10.1145/3442188.3445922
```

预印本：

```
Hinton, G., Vinyals, O., & Dean, J. (2015). Distilling the knowledge in a neural network (arXiv:1503.02531). arXiv. https://doi.org/10.48550/arXiv.1503.02531
```

### 题名大小写

APA 要求文章题名、书名只有首字母和专有名词大写（sentence case）。数据库记录的大小写不统一，本工具保留数据库原样，请按需手动调整。

## 本工具的排版依据

- 能在数据库里找到并核实的条目，按数据库记录重新排版；「信息不符」的条目也按数据库记录排版，相当于已经改正。
- 查不到、中文文献、只找到预印本版本的条目，保留原文并在 Word 中标黄，Excel「格式化结果」一栏会列出原文的格式问题（缺年份、缺文献类型标识、英文条目混用中文标点等）。
