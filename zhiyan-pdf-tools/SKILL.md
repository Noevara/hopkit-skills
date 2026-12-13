---
name: zhiyan-pdf-tools
description: PDF合并·PDF转Word·PDF编辑（拆分、压缩、水印、页码、转图片）：多个 PDF 和图片合并成一个（按文件加书签），按页数、按段、按书签拆分，取页、删页、调顺序、旋转，压缩体积，每页转成图片或拼长图，照片合成 PDF（可放进 A4），加文字水印（居中或铺满），加页码（第几页共几页、奇右偶左、封面不编号），放签名和印章图片，加打开密码、去掉自己知道的密码，取文字、转 Word。原文件不动，本机运行，文件不上传，免费，不用注册、不用 Key。触发词包括 PDF合并、PDF转Word、PDF编辑、PDF拆分、PDF压缩、PDF水印、PDF加页码、PDF转图片、图片转PDF、PDF删页、PDF旋转、PDF加密、PDF签名盖章。
allowed-tools: Bash, Read, Write
---

## 触发词

PDF合并 / PDF转Word / PDF编辑 / PDF拆分 / PDF压缩 / PDF水印 / PDF加页码 / PDF转图片 / 图片转PDF / PDF删页 / PDF旋转 / PDF加密 / PDF签名盖章

全部在本机做，免费、不联网、不用 Key，文件不上传；每次都另存新文件，原文件不动。

---

## 命令

下文用 `PT` 代表这一长串（执行时写全；`<技能目录>` 是本文件所在的文件夹，路径有空格时加英文双引号）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/pdftools.py
```

| 命令 | 作用 |
|---|---|
| `PT info a.pdf b.pdf` | 页数、大小、纸张、有没有书签、是不是扫描件、有没有旋转页 |
| `PT merge a.pdf b.pdf 照片.jpg` | 合并（PDF 和图片都行，给文件夹就按文件名顺序），每个文件加一个书签；`--no-bookmarks` 不加 |
| `PT split a.pdf --every 1` | 每 N 页拆一个；`--at "1-3;4-10;11-end"` 按段拆；`--bookmarks` 按书签（章节）拆 |
| `PT pick a.pdf --pages "3,1-2,last"` | 按写的顺序取页，也用来调顺序、复制页 |
| `PT delete a.pdf --pages 2,5-6` | 删页 |
| `PT reverse a.pdf` | 整份倒序（扫描时顺序反了） |
| `PT rotate a.pdf --pages 2 --angle 90` | 顺时针转 90、180、270 度；不写 --pages 转全部 |
| `PT compress a.pdf` | 压缩（图片重压，默认质量 60、最长边 2000 像素）；`--quality 40 --max-px 1400` 更小，`--gray` 转黑白，`--limit 2048` 提醒是否超过 2 MB |
| `PT images a.pdf --dpi 150` | 每页转成图片（`--fmt jpg`），`--long` 另外拼一张长图 |
| `PT from-images 1.jpg 2.jpg` | 图片合成 PDF；`--a4` 每张放进 A4 页面（横图自动横放），`--center` 上下居中 |
| `PT watermark a.pdf --text "仅供办理入职使用"` | 文字水印；`--tile` 铺满整页，`--opacity 0.15 --angle 35 --size 40 --color 灰/红/蓝/#888888` |
| `PT number a.pdf --style 第n页共N页` | 加页码；`--style` 可写 n、第n页、n/N、第n页共N页、-n-，或带 {n} {N} 的格式；`--pos center/right/left/outside`（outside 奇右偶左），`--top` 放页眉，`--pages 3-end --start 1` 封面目录不编号 |
| `PT stamp a.pdf --image 章.png` | 放签名、印章图片（默认最后一页右下角，宽 4 厘米）；`--pos tl…br`、`--xy 横 竖`（厘米，从左上角量）、`--width`、`--white` 白底变透明、`--pages` |
| `PT lock a.pdf --password 密码` | 加打开密码（AES-256）；`--no-print` 不许打印 |
| `PT unlock a.pdf --password 密码` | 去掉密码（必须知道密码） |
| `PT text a.pdf` | 取文字成 txt（断行合成段落，去掉页码行）；`--mark` 标出每页，`--raw` 原样 |
| `PT word a.pdf` | 转 Word（文字和段落，章节标题变标题）；`--images` 带上图片，`--page-break` 每页另起一页 |
| `PT doctor` | 检查运行环境（有没有中文字体） |

通用选项：`--pages` 写法 `1-3,5,8-end`，`last` 是最后一页，`odd`、`even` 是奇数页、偶数页；原文件有密码加 `--password`；`-o` 指定输出文件或文件夹（默认放在原文件旁边，名字加「_合并」「_水印」这类后缀，重名自动加 _2）。

## 怎么用

1. 先 `PT info` 看清楚页数、是不是扫描件，再按用户要的做；一次只做一步，做完告诉用户新文件在哪。
2. 合并、拆分前把顺序念给用户确认；文件名带数字的按数字顺序排（2 在 10 前面）。
3. 压缩：先默认压一次，还不够小再 `--quality 40 --max-px 1400` 或 `--gray`；提醒用户打开看字还清不清楚。
4. 转 Word、取文字：只对有文字层的 PDF 有用。`info` 说是扫描件的，转到 hopkit-ocr-word（要识别，收费，先报价）。转完提醒：表格、分栏、字号不保留，排版复杂的要对照原文整理。
5. 证件复印件加水印：水印写清用途和日期（「仅供某某单位办理某事使用，2026-12-01」），加完建议 `images` 转成图片再发，别人不容易去掉。
6. 签名、盖章：用户提供图片（白底照片加 `--white`），先放一页让用户看位置，满意了再按 `--pages` 放到其他页。

## 规矩

- 只处理用户有权处理的文件。**不破解密码**：不知道密码的 PDF 不处理，也不教绕过办法。
- 签名、印章图片只用用户本人或其单位授权的；提醒这只是把图片放到页面上，不是电子签名，没有防篡改效力，正式签署走电子签章平台或纸质签字。
- 不改合同、证明、发票、成绩单等文件里的内容（金额、日期、姓名、分数），这类要求一律拒绝。
- 水印、密码都不是绝对安全，敏感文件发给谁要用户自己把关。

## 转到别的技能

1. `PT find "用户的原话"` 会列出对得上的技能，只挑一个最合适的告诉用户。
2. 显示「已装」的：先读同一个上级文件夹里那个技能的 SKILL.md，按它的说明做。
3. 显示「没装」的：告诉用户在 SkillHub 里搜技能名装上，装好新开一个对话。**不要自己下载安装，也不要假装已经做了。**
4. 显示「要 Key」的：先报价、本人同意才做。
