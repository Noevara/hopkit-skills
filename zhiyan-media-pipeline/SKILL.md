---
name: zhiyan-media-pipeline
description: 内容流水线：把选题库或选题雷达、风格写稿、一稿多发、封面卡片四个技能串成一条线，从找选题一路做到待发布包。每一步用对应技能自己的命令，交接都靠同一个内容包文件夹；在本人该拍板的地方停下来（选哪个选题、讲哪一件事、主稿行不行、要不要花钱做 AI 背景）。程序能看出一个内容包走到了哪一步、哪一步改过后下游要重做、下一步该用哪个技能；想发视频号、抖音的，可以接着用图文转视频做成配音视频（可选）。发之前用发布前检查查一遍个人信息、密钥、未发表成果、广告法和 AI 声明。最后生成发布清单：各平台复制什么、按什么顺序传图、AI 生成内容怎么声明、发之前本人要核对什么。不自动发布。触发词包括 从选题到发布、一条龙、走一遍流水线、内容流水线、选题写稿配图一起做、这篇做到哪一步了、接着做上次那篇、生成发布清单、待发布包。
allowed-tools: Bash, Read, Write
---

## 触发词

从选题到发布 / 一条龙 / 走一遍流水线 / 内容流水线 / 选题写稿配图一起做 / 这篇做到哪一步了 / 接着做上次那篇 / 生成发布清单 / 待发布包

**不触发**：只要其中一步的（只找选题、只写稿、只改平台版本、只做封面），直接用那一步的技能；还没有 IP 档案的，先用 zhiyan-ip-profile。

---

## 这条流水线

| 步 | 用哪个技能 | 本人要拍板的 | 写进内容包的 |
|----|-----------|-------------|-------------|
| 1 选题 | 选题库里有存货的用 zhiyan-topic-bank（`list` → 挑 → `pick 编号`）；找新选题用 zhiyan-topic-radar（`fetch` → 挑候选 → `pick`）；本人自己有选题的，用 zhiyan-style-writer 的 `new` | **选哪条** | brief.md、素材/ |
| 2 定方向 | zhiyan-style-writer（读档案和素材，和本人商量） | **想讲清楚的一件事、用哪段经历、结构** | brief.md 填好、素材/本人口述.md |
| 3 主稿 | zhiyan-style-writer（写 → `check`） | **主稿行不行** | draft.md、draft-check.md |
| 4 各平台 | zhiyan-multi-platform（`new` → 改写 → `check`） | 发哪几个平台 | platforms/ |
| 5 封面卡片 | zhiyan-cover-card（`new` → 写 cards.md → `render`） | 要不要 AI 背景（**花钱，先报价**） | images/ |
| 6 视频（可选） | zhiyan-slides-video（`plan` → 对分镜 → `tts` → `render` → `checklist`） | 要不要做、选哪个音色、背景音乐（**配音花钱，先报价**） | video/ |
| 7 发布前检查 | zhiyan-publish-check（`check`，不花钱） | ✗ 的改法、「发之前本人确认」逐项看 | check.md |
| 8 发布清单 | 本技能 `release` | 发之前逐项确认，**本人自己发** | 发布清单.md |

各平台在封面卡片之前：卡片的标题和文字从小红书版本里取，小红书版本定了再做卡片。

内容包在 `自媒体/内容库/日期-选题/`，各技能只改自己那几个文件。哪一步出了问题，从那一步重做，前面的不用动。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（这几个技能都装在同一个 skills 文件夹里）：

- macOS / Linux：`~/.codex/skills/zhiyan-media-pipeline`（Claude Code 是 `~/.claude/skills/zhiyan-media-pipeline`，OpenCode 是 `~/.config/opencode/skills/zhiyan-media-pipeline`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-media-pipeline`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-media-pipeline`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-media-pipeline`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-media-pipeline`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-media-pipeline`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-media-pipeline`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-media-pipeline`

下文用 `PL` 代表这一长串（实际执行时请写全）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/pipeline.py
```

| 命令 | 作用 |
|------|------|
| `PL doctor` | 检查各步的技能装了没有、IP 档案在不在 |
| `PL status` | 列出内容库里的内容包，每个走到第几步 |
| `PL status "内容包文件夹"` | 这个包每一步的状态、哪一步改过后下游要重做、下一步用哪个技能的哪条命令 |
| `PL release "内容包文件夹"` | 主稿和平台版本都核对过后，生成 `发布清单.md` |

内容包可以写文件夹的完整路径，也可以只写名字里的几个字（在内容库里找）。`PL` 的命令都只读写本机文件，不联网、不花钱，在沙箱里就能运行。

---

## 前置检查

1. 运行 `PL doctor`。缺哪个技能就请本人到 Skill 库装上，装好后重开 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness；没有 IP 档案的先用 zhiyan-ip-profile 建档。
2. **每一步开始前，先读那一步技能的 SKILL.md**（`<skills 文件夹>/zhiyan-style-writer/SKILL.md` 等），照它的工作流、命令、规矩做。本技能只管顺序、交接和停在哪里，不重复各技能的细节。
3. 要联网或出图的命令照各技能的说明申请在沙箱外运行：选题雷达的 `fetch`、`pick`，封面卡片的 `render`，图文转视频的 `tts`、`bgm`、`hook`。

## 费用

`PL` 本身不花钱。整条线的模型费用是各步加起来，从 Hopkit 余额扣。实测在同一个对话里从找选题做到发布清单，只发小红书、6 张卡片、不用 AI 背景，**一共约 ¥0.63**：

| 步 | 实测 |
|----|----|
| 找选题（读各技能说明 + fetch + 挑候选） | ¥0.14（第一次配信源再加约 ¥0.2） |
| 建内容包（pick）+ 定方向 | ¥0.07 |
| 写主稿 + 核对 | ¥0.07 |
| 小红书版本 + 卡片 + 出图 + 发布清单 | ¥0.34 |
| 每多一个平台版本 | 约 ¥0.05–0.1 |
| AI 背景图（可选） | 每张 ¥0.2–0.5，先报价 |
| 视频配音（可选） | 一分钟视频约 ¥0.05–0.09（看音色），先报价；合成本机做，不花钱 |

最后一段最贵，是因为一口气做下来上下文越来越长，每一步都要带着前面的内容。主稿定了以后停一下、新开对话用 `PL status` 接着做，会便宜一些。做完可以运行 `node <技能目录>/scripts/zhiyan_cost.mjs spent` 看实际花费（开始前先运行一次 `estimate "内容包或自媒体文件夹"` 记下起点）。

---

## 完整工作流

### 0. 看从哪一步开始

- 本人说「接着做」「做到哪了」：运行 `PL status`（或 `PL status "包"`），从它说的下一步接着做。
- 新的一篇：本人有选题就从第 1 步的 `new` 开始；建过选题库的从选题库挑；都没有就从选题雷达开始。

### 1. 选题 —— 停下来等本人选

有选题库（`自媒体/选题库/选题库.xlsx`）的，照 zhiyan-topic-bank 列出优先级高、还没写的几条交给本人挑，**本人选了才 `pick 编号`**（建好的 brief.md 带着这条的讲法和依据）。没有选题库、或本人想找新的，照 zhiyan-topic-radar 做到「挑 3–5 条、每条给角度」，交给本人挑，**本人选了才 `pick`**，`--title` 用本人的说法。本人自己有选题的，照 zhiyan-style-writer 第 1 步 `new`。

### 2. 定方向 —— 停下来等本人定

照 zhiyan-style-writer 第 2–3 步：读档案和素材（`pick` 抓到的原文在 素材/ 里），**一次问完**：想讲清楚的一件事（给两三个候选）、用哪段经历、结构。brief.md「还要本人补的」（原文没抓到、要看 PDF 的）一起问。本人的原话记进 `素材/本人口述.md`。

### 3. 主稿 —— 停下来等本人看

照 zhiyan-style-writer 第 4–6 步写 draft.md、`check` 到没有 ✗。把稿子交给本人看：**本人说可以了，再往下做平台版本和图**。本人要改的，改完再 check。

主稿用的是别人的文章（选题雷达的原文）时：用自己的话讲，数字以原文为准，正文里用文字注明出处。

### 4. 各平台

问本人发哪几个平台（brief.md 里的平台一定要做；本人没说别的就只做这一个）。照 zhiyan-multi-platform 第 1–4 步：`new --to 平台` → 改写 → `check` 到没有 ✗。

本人要**自己出镜念**的（视频号、抖音口播）：口播版本用 zhiyan-talk-script 写（按时长写、给 3 个备选开头、`check`），再 `prompter` / `serve` 做成提词器给本人念；录好的视频用 zhiyan-video-subs 的口播模式（`scan 视频 --script talk-script.md`，再 `points`）剪停顿和说错重说、加字幕。

### 5. 封面卡片

照 zhiyan-cover-card 第 1–3 步：`new` → 按小红书版本写 cards.md → `render`（沙箱外）→ 用看图工具看一眼封面和一两张卡片。只发知乎、口播的可以不做。

**AI 背景只在本人要的时候做**：先报价，本人同意才 `--confirm`，先出 1 张样张。

### 6. 视频（可选）—— 本人要才做

本人要发视频号、抖音，或者想在小红书发视频的，照 zhiyan-slides-video 做：要先有口播版本（第 4 步 `--to 口播`）和卡片图。`plan` → 照卡片调分镜、`check` → 音色**由本人选**（试听也要先报价）→ `tts` 报价、本人同意再 `--confirm` → `render` → `checklist`。本人没提视频就不做，`status` 里这一步显示「—」不影响发布清单。

### 7. 发布前检查

照 zhiyan-publish-check 的工作流：

```
PC check "内容包文件夹"
```

- 有 ✗（手机号、密钥、素材里找不到的数字、承诺、【待填写】……）：改法先给本人看，同意后改对应的文件，再回到那一步的 `check` / `render`，最后再 `PC check`；
- ⚠ 挑要紧的讲给本人，本人说不改就不改；
- 「发之前本人确认」只能本人勾。

没装 zhiyan-publish-check 的也能生成发布清单，清单第一节会提醒「还没查」。

### 8. 发布清单

```
PL release "内容包文件夹"
```

还有没做完的步骤时它会列出来、不生成，回到那一步做完。生成后把 `发布清单.md` 交给本人，说清楚：

- 发之前要本人确认的几项（清单第一节）：发布前检查的结论、数字和经历、本人口述的依据、档案里不写的内容、引用出处、**AI 生成内容声明**；
- 各平台复制哪个文件、图按什么顺序传；
- 花了多少钱（`spent` 报的，或各步加起来）；
- **程序和 AI 助手都不替本人发布**，本人照清单手动发。
- 发出去一周左右，从平台后台下载「导出数据」，用 zhiyan-ip-review 复盘：看这条和本人平时比怎么样，下周试什么。

---

## 中途改了怎么办

改了哪一步，下游就要跟着过一遍。不用记，运行 `PL status "包"`，它按文件的修改时间看：

| 改了 | 要重做 |
|------|--------|
| draft.md | 主稿 `check`；平台版本对照新主稿改（不用改的也重新 `check` 一次）；卡片看要不要改，再 `render` |
| platforms/ 里的文件 | 平台 `check`；改的是 xhs.md 的，卡片看要不要改，再 `render` |
| images/cards.md | `render` |
| 口播稿、卡片图、video/storyboard.md | 视频：分镜跟着改，`tts`（只配改过的句子）→ `render` |
| 上面任何一个 | 发布前检查重新 `PC check`，最后重新 `release` |

---

## 规矩

| 规矩 | 说明 |
|------|------|
| 本人拍板的地方停下来 | 选题、一件事和结构、主稿、AI 背景花钱：都等本人说了再往下；不替本人选 |
| 不跳过核对 | 每一步的 `check` / `render` 没有 ✗ 才往下走 |
| 只用档案和素材 | 经历和数字只从档案、素材、本人口述里来；各平台版本、卡片不加新事实 |
| 不自动发布 | 只生成发布清单；不登录平台、不用自动发布工具 |
| 标注 AI 生成 | 发布清单里提醒按平台规定声明；用了 AI 背景的图上保留标注 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 「还缺 zhiyan-xxx」 | 请本人到 Skill 库装上，重开 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness |
| 「主稿改过，平台版本可能是旧的」 | 对照新主稿改 platforms/ 里的文件，看过不用改的也重新 `check` 一次 |
| 「卡片里的字可能对不上」 | 对照新的 xhs.md 看 cards.md，不用改的也重新 `render` 一次 |
| 「还不能生成发布清单」 | 按它列的下一步做完再 `release` |
| 「发布前检查：还没查」或「check.md 是旧的」 | `PC check "包"`；没装的请本人到 Skill 库装 zhiyan-publish-check |
| 只想发一个平台 | `MP new --to 小红书` 只建一个；清单只列做了的平台 |
| 某个平台核对没过，别的平台想先发 | `release` 照样生成，没过的列在「还没准备好的」 |
| 找不到内容包 | 写完整路径；或者 `PL status` 看内容库里有哪些 |
