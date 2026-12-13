---
name: zhiyan-ref-check
description: 核验论文参考文献是否真实存在、信息是否准确，并排成 GB/T 7714-2015 或 APA 7 格式，同时检查正文引注与文献表是否对应；也能直接核对本机 Zotero 某个分类的题录，或把论文的参考文献和 Zotero 分类对照（只读，不改 Zotero）。触发词包括核验参考文献、检查参考文献、文献是不是真的、AI 编的文献、参考文献格式、GB/T 7714、国标格式、APA 格式、漏引、多引、引注对应、Zotero 题录核对、Zotero 和论文对照、reference check、citation check。
allowed-tools: Bash, Read
---

## 触发词

核验参考文献 / 检查参考文献 / 这些文献是不是真的 / AI 编的文献 / 参考文献格式 / GB/T 7714 / 国标格式 / APA 格式 / 漏引 / 多引 / 引注对应 / Zotero 题录核对 / reference check / citation check

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 逐条核验 | 到 Crossref、DataCite（arXiv）、Semantic Scholar、OpenAlex 查每条文献，判断是否存在、题名/作者/年份/卷/页是否写对 |
| 揪出编造 | DOI 或 arXiv 号不存在、对应的是另一篇文章的，单独标出 |
| 格式化 | 按数据库记录重新排版，输出 GB/T 7714-2015 和 APA 7 两份 Word |
| 引注对应 | 正文里引了但文献表没有（漏列）、文献表有但正文没引（多列）、顺序编码制编号是否按首次出现排序 |
| 其他提示 | 预印本已正式发表、文献表重复条目、没写题名的化学类写法（自动补全题名） |

**支持的输入**：Word 论文（.docx）、Markdown / 纯文本（.md .txt）、BibTeX（.bib）、Zotero / EndNote 导出的 RIS（.ris）。

**不支持**：.doc 旧格式（请在 Word 里另存为 .docx）、PDF（请提供 Word 原稿，或把文献列表复制到 .txt）。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-ref-check`（Claude Code 是 `~/.claude/skills/zhiyan-ref-check`，OpenCode 是 `~/.config/opencode/skills/zhiyan-ref-check`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-ref-check`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-ref-check`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-ref-check`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-ref-check`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-ref-check`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-ref-check`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-ref-check`

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。不需要自己装 Python，首次运行会自动准备。
2. 网络已启用（Codex 在 `config.toml` 中 `sandbox_mode = "workspace-write"` + `network_access = true`），或在 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness 弹出联网请求时选择允许。
3. 首次运行会在 `~/.codex/zhiyan-env/`（用 Claude Code 时是 `~/.claude/zhiyan-env/`，OpenCode 是 `~/.config/opencode/zhiyan-env/`）下准备运行环境（约 2～3 分钟，只需一次），需要允许写入该目录。

---

## 涉密拦截

运行 `ref_check.py` 时，脚本会先在本机检查文件里有没有「秘密★」「机密」「内部资料」等密级标志（文献里作者的邮箱、电话不拦）。查到了就**停下，不处理、不扣费**，退出码 4，终端里是 ⛔ 开头的提示：

- 涉密文件不能用 AI 处理，如实告诉用户；
- 只有用户明确说某个文件是误报（比如标题里正好有「秘密」二字），才加 `--not-classified <文件名>`，每个文件写一次，不能替用户决定。

---

## 完整工作流

### 1. 运行核验

整篇论文（推荐，能同时检查引注对应）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/ref_check.py 论文.docx
```

只有文献列表（每条一行或一段）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/ref_check.py 文献列表.txt
```

正文和文献表分开放（如正文 + Zotero 导出的 .bib）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/ref_check.py 正文.docx --refs 文献.bib
```

**文献在 Zotero 里**（用户说「核对一下我 Zotero 里某个分类的题录」「论文引的和 Zotero 对一下」）：不要让用户导出 .bib，也不要自己去 Zotero 数据目录里找、不要用 sqlite3 打开 Zotero 的数据库，直接写分类名：

```
# 只核对 Zotero 这个分类的题录，排成国标 / APA
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/ref_check.py --zotero "农户生计与能源"
# 论文的参考文献和 Zotero 这个分类对照：论文引了、分类里没有的；分类里有、论文没引的
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/ref_check.py 论文.docx --zotero "农户生计与能源"
```

- 只要带某个标签的加 `--zotero-tag 标签`；群组文库加 `--zotero-library 群组名`；不含子分类加 `--zotero-no-sub`。分类名对上好几个时，把程序列出的候选给用户选，用「父分类/子分类」写全再跑。
- 找不到 Zotero 数据目录时，把提示原样转告，请用户在 Zotero「设置 → 高级 → 文件和文件夹」里看「数据存储位置」，加 `--zotero-dir "路径"`。
- 结果目录里多一个 `和Zotero对照.md`：只核对题录时，列出建议在 Zotero 里补的 DOI、改的年份等（Zotero 里现在写的、数据库里查到的、怎么改）；和论文对照时，列出两边对不上的。**本技能只列出来，不改用户的 Zotero**，照「怎么改」告诉用户在 Zotero 里怎么点；用户想直接改的，用「Zotero 文献库」技能的 `plan --ref-check 结果文件夹` 出改动清单，用户确认后再写回。
- 只核对 Zotero 题录时不用涉密检查（没有读文件），结果目录默认建在当前目录「文献核验结果_Zotero_分类名」。
- Zotero 不在这台电脑上：请用户在 Zotero 里右键这个分类 →「导出分类…」，格式选「Zotero RDF」，把导出的文件夹（或压成的 zip）交过来，用 `--zotero-export "导出文件夹"` 代替本机 Zotero（只核对题录用不着勾「导出文件」）；导出包里只有一个分类时不用再写分类名。

可选参数：

| 参数 | 说明 |
|------|------|
| `--style gbt` / `--style apa` | 只输出一种格式，默认两种都出 |
| `--upper-surname` | GB/T 7714 中外文作者姓氏全大写（部分学校要求） |
| `--out 目录` | 指定结果目录，默认在原文件旁边新建「文献核验结果_文件名」 |
| `--no-cache` | 不用上次的查询结果，全部重新查询 |

40 条左右的文献表一般 1～3 分钟查完。同一份文件再次运行会复用上次的查询结果，速度很快。

### 2. 查看结果

运行结束后读取结果目录里的 `核验摘要.md`，向用户说明：

- 各类结论的条数；
- 每条有问题的文献：结论 + 说明里的具体问题（年份、页码、题名等原文与数据库的差异）；
- 正文引注与文献表的对应问题；
- 结果文件的位置。

说明时遵守：

- 「查不到」只能说「数据库里没找到，需要人工检索」，**不要说成是假的**；
- 只有「DOI/arXiv 号有误」才可以提示「可能写错或是编造的」；
- 修改建议以「说明」一栏为准，不要自行补充数据库里没有的信息；
- 不要修改用户的原文件。用户想直接用格式化后的文献表，请让用户从结果目录的 Word 里复制。

---

## 核验结论的含义

| 结论 | 含义 | 怎么处理 |
|------|------|----------|
| 已核实 | 数据库里找到了，题名、作者、年份都对得上 | 可放心使用；注意「说明」里的提示（如预印本已正式发表） |
| 信息不符 | 找到了，但年份、作者、卷号、页码或题名有出入 | 按「说明」一栏逐项改正，或直接用格式化后的条目 |
| 查不到 | 几个数据库都没找到 | 点「核对链接」人工检索。**查不到不等于是假的**，不少书籍、报告、会议论文没有被收录；人工也查不到的，不要引用 |
| 需人工核对 | 中文文献 | 国际数据库收录有限，请到知网、万方检索确认 |
| DOI/arXiv 号有误 | 写的编号不存在，或对应的是另一篇文章 | 可能写错或是编造的，务必核对原文 |
| 未完成核验 | 网络问题导致没查完 | 重新运行一次即可 |

---

## 输出文件

结果目录（默认在原文件旁边的「文献核验结果_文件名」）里有：

| 文件 | 内容 |
|------|------|
| `核验报告.xlsx` | 逐条核验结果（按结论着色、带核对链接、留有「人工核对结果」一栏）、引注对应、格式化结果、使用说明 |
| `参考文献_GBT7714.docx` | GB/T 7714-2015 格式的文献表，悬挂缩进，可直接复制进论文 |
| `参考文献_APA7.docx` | APA 7 格式的文献表，按作者字母排序 |
| `核验摘要.md` | 一页纸摘要：要处理的条目、引注对应问题 |
| `核验数据.json` | 完整核验数据（数据库原始记录），便于追溯 |
| `和Zotero对照.md`、`Zotero对照.json` | 用了 `--zotero` 才有：建议在 Zotero 里改的地方，或论文和 Zotero 分类两边对不上的条目 |
| `Zotero题录.bib` | 只核对 Zotero 题录时才有：从 Zotero 取出的题录原样 |

Word 里**标黄的条目**没能用数据库记录排版（查不到、中文文献、只找到预印本等），保留了原文，请人工调整格式。

---

## 核心约束

| 约束 | 说明 |
|------|------|
| 不改原文件 | 所有结果都写在新目录里，原论文一个字都不动 |
| 中文文献 | 知网没有公开接口，中文文献只做格式检查，标为「需人工核对」 |
| 查不到不等于假 | 书籍、学位论文、技术报告、部分会议论文常常查不到，请人工核对后再下结论 |
| APA 题名大小写 | APA 要求文章题名只首字母大写，本工具保留数据库原有大小写，请按需调整 |
| 预印本引用日期 | GB/T 7714 中 [EB/OL] 条目的引用日期默认填核验当天，可改成实际查阅日期 |
| 隐私 | 只把参考文献条目发给学术数据库查询，正文内容不会外传 |

格式规则细节见 `references/citation_formats.md`。

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 提示「连不上学术数据库」 | 检查网络；用 Codex 的确认 `~/.codex/config.toml` 中 `sandbox_mode = "workspace-write"`，且 `[sandbox_workspace_write]` 下 `network_access = true`；或在 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness 弹出联网请求时选择允许 |
| 首次运行停在「正在准备独立的 Python 环境」 | 正常，首次需下载约 50 MB，一般 2～3 分钟；之后秒开，也不影响电脑上已有的 Python |
| 想检查运行环境 | 运行 `node <技能目录>/scripts/zhiyan_env.mjs doctor`，会列出各项检查结果和处理办法 |
| 提示「暂不支持 .doc」 | 在 Word 里「文件 → 另存为」选 .docx |
| 只有 PDF | 提供 Word 原稿；或把文献列表复制到 .txt（每条一行）再运行 |
| 「没有识别到参考文献条目」 | 确认文档里有单独一行的「参考文献」或「References」标题；或把文献列表单独存成 .txt |
| 提示「部分备用数据库暂时限流」 | 过十几分钟再运行一次，已查过的条目有缓存，只会补查没查到的 |
| 很多条「查不到」 | 先看条目本身是否完整（作者、题名、年份）；书籍和中文文献查不到较常见 |
