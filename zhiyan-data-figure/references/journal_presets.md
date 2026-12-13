# 期刊规格说明

预设里的数值取自各期刊或出版社公开的作者指南，**核对时间：2026 年 10 月**。期刊会更新要求，同一出版社的不同期刊也可能有差别，**投稿前请再看一眼目标期刊最新的作者指南**。标「未确认」的项目，在官方页面上没有找到明确写法，是按该刊已发表文章的版式或惯例设置的。

运行 `data_figure.py presets` 可以看到当前的全部预设。

---

## 总表

| 预设（journal） | 适用 | 栏宽（mm） | 最大高度（mm） | 字体 | 默认 / 最小字号（磅） | 分辨率 | 子图编号 |
|------|------|------|------|------|------|------|------|
| `nature` | Nature 及子刊（Nat. Commun.、Nat. Energy 等） | 89 / 120 / 183 | 247 | Arial | 7 / 5 | 600 dpi | **a**（小写加粗） |
| `science` | Science、Science Advances | 55 / 120 / 184 | 230（未确认） | Arial | 7 / 5 | 600 dpi | **A**（大写加粗） |
| `cell` | Cell 及 Cell Press（Joule、Chem、Matter 等） | 85 / 114 / 174 | 225（未确认） | Arial | 7 / 6 | 1000 dpi | **A** |
| `acs` | ACS 期刊（JACS、ACS Nano、ACS Energy Lett. 等） | 84.7 / 177.8 | 232 | Arial | 7 / 4.5 | 600 dpi | (a) |
| `elsevier` | Elsevier 期刊（Nano Energy、CEJ 等） | 90 / 140 / 190 | 240 | Arial | 7 / 6 | 1000 dpi | (a) |
| `wiley` | Wiley 期刊（Adv. Mater.、AFM、Angew. Chem. 等） | 85 / 175 | 230（未确认） | Arial | 7 / 6 | 600 dpi | a（未确认） |
| `rsc` | RSC 期刊（EES、J. Mater. Chem. A 等） | 83 / 171（未确认） | 233（未确认） | Arial | 7 / 6 | 600 dpi | (a) |
| `ieee` | IEEE 期刊 | 88.9 / 182 | 220 | Times New Roman | 9 / 8 | 600 dpi | (a) |
| `中文期刊` | 中文核心期刊（栏宽参照《化学学报》） | 84 / 176 | 240 | Times New Roman + 宋体 | 7.5（六号）/ 6.5（小六） | 600 dpi | (a) |
| `学位论文` | 硕士、博士学位论文（Word 版心 15.5 cm） | 75 / 110 / 155 | 220 | Times New Roman + 宋体 | 9（小五）/ 7.5（六号） | 600 dpi | (a) |
| `汇报PPT` | 组会、答辩幻灯片（16:9） | 150 / 300 | 165 | Arial + 微软雅黑 | 14 / 12 | 200 dpi | **a** |

栏宽按 单栏 / 1.5 栏 / 双栏 的顺序；只有两个数的没有 1.5 栏。作图方案里的 `width` 写 `single`、`onehalf`、`double`（或 `单栏`、`1.5栏`、`双栏`），也可以直接写毫米数。

---

## 各期刊要点

### Nature 及子刊

- 栏宽：单栏 89 mm，1.5 栏 120～136 mm，双栏 183 mm；整页可用高度 247 mm。图注也占版面，图本身一般不超过 170 mm 高比较稳妥。
- 字体 Arial 或 Helvetica，字号 5～7 磅；子图编号 8 磅加粗小写 **a**、**b**。
- 线宽 0.25～1 磅。数据图优先交矢量格式（PDF / EPS / AI），位图 300～600 dpi。
- 出处：
    - https://www.nature.com/nature/for-authors/final-submission
    - https://www.nature.com/nature/for-authors/formatting-guide
    - https://research-figure-guide.nature.com/figures/preparing-figures-our-specifications/

### Science 系列（未确认项较多）

- 栏宽：单栏 5.5 cm，1.5 栏 12 cm，双栏 18.3 cm（未确认，预设取 184 mm）。
- 字体 Helvetica / Arial；子图编号大写加粗 **A**、**B**，约 9 磅；线宽不小于 0.5 磅（未确认）。
- 出处：https://www.science.org/do/10.5555/page.2385610/full/author_figure_prep_guide_2022-1708116021087.pdf

### Cell 及 Cell Press（未确认项较多）

- 栏宽：单栏 85 mm，1.5 栏 114 mm，双栏 174 mm（未确认）。
- 字体 Arial，字号不小于 6～7 磅；子图编号大写 **A**；线宽不小于 0.5 磅。
- 出处：https://www.cell.com/figure-guidelines

### ACS 期刊

- 单栏不超过 84.7 mm（3.33 英寸），双栏 105.8～177.8 mm（4.167～7 英寸）；最大高度 232.8 mm，**包含图注**。
- 字号不小于 4.5 磅；线宽不小于 0.5 磅。
- 分辨率：线条图 1200 dpi，灰度图 600 dpi，彩色照片 300 dpi。预设是 600 dpi；纯线条的黑白图可以在作图方案里写 `"dpi": 1200`。
- 出处：
    - https://researcher-resources.acs.org/publish/author_guidelines?coden=jacsat
    - https://researcher-resources.acs.org/publish/author_guidelines?coden=aelccp

### Elsevier 期刊

- 栏宽：单栏 90 mm，1.5 栏 140 mm，双栏 190 mm。
- 字号 7 磅（下标不小于 6 磅）；推荐线宽 0.25 磅以上。
- 分辨率：线条图 1000 dpi，线条和照片混合 500 dpi，照片 300 dpi；格式 EPS、PDF、TIFF。
- 出处：
    - https://www.elsevier.com/about/policies-and-standards/author/artwork-and-media-instructions/artwork-sizing
    - https://www.elsevier.com/about/policies-and-standards/author/artwork-and-media-instructions/artwork-types

### Wiley 期刊

- 图宽 80～180 mm，预设取单栏 85 mm、双栏 175 mm。
- 分辨率：线条图 600 dpi，照片 300 dpi。
- Advanced Materials 等刊已发表文章的子图编号是 a)、b)（未确认），预设用 a。需要时在作图方案里写 `"label_style": "(a)"` 等。
- 出处：
    - https://authorservices.wiley.com/author-resources/Journal-Authors/Prepare/manuscript-preparation-guidelines.html/figure-preparation.html
    - https://onlinelibrary.wiley.com/page/journal/15214095/homepage/author-guidelines

### RSC 期刊（未确认项较多）

- 栏宽：单栏 8.3 cm，双栏 17.1 cm（未确认）；分辨率 600 dpi。
- 出处：https://www.rsc.org/journals-books-databases/author-and-reviewer-hub/authors-information/prepare-and-format/figures-graphics-images/

### IEEE 期刊

- 单栏 88.9 mm（3.5 英寸），双栏 182 mm；图最大 182 × 220 mm。
- 字号约 9～10 磅，字体 Times New Roman。
- 分辨率：线条图 600 dpi 以上，彩色和灰度图 300 dpi 以上。
- 出处：
    - https://journals.ieeeauthorcenter.ieee.org/create-your-ieee-journal-article/create-graphics-for-your-article/resolution-and-size/
    - https://journals.ieeeauthorcenter.ieee.org/create-your-ieee-journal-article/create-graphics-for-your-article/file-formatting/

### 中文核心期刊（参照《化学学报》）

- 单栏 8.4 cm，双栏 17.6 cm；最大高度 24 cm；分辨率不低于 600 dpi。
- 图中文字用六号（7.5 磅）左右，中文宋体、英文和数字 Times New Roman。
- 曲线要用不同的标记（实心 / 空心圆、方块、三角）区分，保证黑白印刷也能看清，需要时把 `palette` 改成 `gray`。
- 图题、图注一般要求中英文双语。
- 中文期刊之间差别较大，请以目标期刊的「投稿须知」为准，按要求改 `width`（直接写毫米数）和 `font.size`。
- 出处：https://sioc-journal.cn/Jwk_hxxb/CN/column/column58.shtml

### 学位论文

- 按 A4、页边距左右各 2.5～3 cm，Word 版心约 15.5 cm 宽设置：单栏（半宽）75 mm，1.5 栏 110 mm，整宽 155 mm。
- 图中文字小五（9 磅），最小六号；中文宋体，英文和数字 Times New Roman。
- 默认输出 PNG（直接插入 Word）、SVG 和 PDF。
- 各学校的论文格式要求不同，以本校研究生院的撰写规范为准。

### 组会 / 答辩 PPT

- 按 16:9 幻灯片（33.9 × 19.1 cm）设置：单栏 150 mm 约占半页，双栏 300 mm 约占整页宽。
- 字号 14 磅，线宽和点都相应加粗，投影时后排也能看清。
- 默认输出 PNG 和 SVG（较新的 PowerPoint 和 WPS 都能插入 SVG，放大不模糊）。

---

## 中文字号对照

| 中文字号 | 磅 | 中文字号 | 磅 |
|------|------|------|------|
| 四号 | 14 | 小五 | 9 |
| 小四 | 12 | 六号 | 7.5 |
| 五号 | 10.5 | 小六 | 6.5 |
| | | 七号 | 5.5 |

作图方案里 `font.size` 可以直接写「五号」「小五」。

---

## 期刊不在列表里

1. 选同一出版社的预设（如 Joule 选 `cell`、Small 选 `wiley`、Nano Energy 选 `elsevier`）；
2. 在目标期刊作者指南里找栏宽、最小字号和分辨率，用作图方案的 `width`（毫米数）、`font.size`、`dpi` 覆盖；
3. 出图检查会按所选预设的最小字号和最大高度检查，栏宽不在预设里时只做提醒。
