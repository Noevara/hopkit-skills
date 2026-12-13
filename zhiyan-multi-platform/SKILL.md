---
name: zhiyan-multi-platform
description: 一稿多发：把一篇写好的文章（内容包里的主稿，或任意一篇 Markdown、Word、文本）改成小红书笔记、公众号文章、知乎回答、口播稿，各守平台的字数、结构和规矩。改写只调长短和语气，不加新的事实和数字；程序逐个平台核对字数、标签、摘要、口播时长、导流用语、承诺和绝对化用语、AI 腔，并检查每个数字都来自主稿和素材。公众号版本自动排版成可以直接粘贴进公众号编辑器的网页，配色和署名按 IP 档案。触发词包括 一稿多发、改成小红书、改成公众号、改成知乎、改成口播稿、多平台分发、各平台版本、同步到各平台、公众号排版。
allowed-tools: Bash, Read, Write
---

## 触发词

一稿多发 / 改成小红书 / 改成公众号 / 改成知乎回答 / 改成口播稿 / 多平台版本 / 同步到各平台 / 公众号排版

**不触发**：还没写主稿、要从选题和素材写起的，用 zhiyan-style-writer；只要一条口播稿（要 30 秒 / 3 分钟版本、备选开头、提词器），用 zhiyan-talk-script；做封面和卡片图，用 zhiyan-cover-card；建 IP 档案，用 zhiyan-ip-profile。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 建骨架 | 在内容包的 `platforms/` 建 xhs.md、wechat.md、zhihu.md、talk-script.md，已有的不覆盖；给的是单篇文章就先建内容包，原件只读 |
| 改写 | 按 `references/platforms.md` 和 IP 档案的风格改；事实、数字只用主稿和素材里的 |
| 核对 | 每个平台单独核对：标题和正文字数（小红书标题、公众号标题和摘要超长是 ✗）、数字出处（✗）、承诺（✗）、小红书标签和导流用语、口播时长和念不出来的符号、绝对化用语、AI 腔、本人不用的说法 |
| 公众号排版 | check 通过后生成 `platforms/wechat.html`，浏览器打开点「复制正文」粘进公众号编辑器；配色按 IP 档案的 visual.json，账号名按 profile.md |
| 报告 | `platforms/platforms-check.md` |

**不做**：不自动发布、不登录任何平台；不出图（用 zhiyan-cover-card）。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-multi-platform`（Claude Code 是 `~/.claude/skills/zhiyan-multi-platform`，OpenCode 是 `~/.config/opencode/skills/zhiyan-multi-platform`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-multi-platform`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-multi-platform`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-multi-platform`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-multi-platform`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-multi-platform`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-multi-platform`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-multi-platform`

下文用 `MP` 代表这一长串（实际执行时请写全）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/multi_platform.py
```

| 命令 | 作用 |
|------|------|
| `MP doctor` | 检查运行环境和 IP 档案 |
| `MP new "内容包文件夹"` | 建全部四个平台的骨架；只要部分平台加 `--to 小红书 公众号` |
| `MP new "文章.md"` | 给的是一篇文章：先在内容库建内容包（主稿复制一份），再建骨架 |
| `MP check "内容包文件夹"` | 核对所有平台版本，公众号通过后生成 wechat.html |

IP 档案建在别处的，第一次加 `--workspace "自媒体文件夹"`。

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。不需要自己装 Python，首次运行会自动准备（约 1～2 分钟，只需一次）。
2. 运行 `MP doctor`。没有 IP 档案也能改写，但不能查本人不用的说法，公众号用默认的青色排版。
3. 程序只在本机读写文件，不联网、不上传。改写时要读主稿和档案，**这些内容会发送给你的 AI 助手所用的模型服务**。

## 费用

程序本身不花钱。一篇两三千字的主稿改成四个平台版本，模型费用一般在 ¥0.3 以内，从 Hopkit 余额扣。一次改很多篇（比如一个文件夹十几篇）时，先运行：

```
node <技能目录>/scripts/zhiyan_cost.mjs estimate "文章文件夹"
```

预计不超过 ¥10 直接开始；超过的先告诉用户预估范围。做完运行 `node <技能目录>/scripts/zhiyan_cost.mjs spent` 报实际花费。

---

## 完整工作流

### 1. 确认主稿和平台

- 主稿在内容包里（zhiyan-style-writer 写的）：用内容包文件夹；
- 本人给的是一篇文章：用文章文件，程序会建内容包。

问本人要哪几个平台（没说就四个都做），然后：

```
MP new "内容包或文章" --to 小红书 公众号
```

### 2. 读主稿和档案

读：内容包的 `draft.md`（主稿）、`素材/`、`IP档案/style.md`（风格规则、禁用表达、正例）、`IP档案/profile.md` 的「平台」和「合规边界」，以及 `references/platforms.md`。

### 3. 逐个平台改写

把骨架里的【待填写】换成内容，每个平台一个文件：

| 平台 | 怎么从主稿改 |
|------|--------------|
| 小红书 | 挑主稿里最有用的一件事，压到 300–800 字；第一句是钩子；分点；最后一行标签 |
| 公众号 | 基本保留主稿；补小标题和摘要；主稿短的不硬凑 |
| 知乎 | 第一段直接给结论，然后讲依据和经历 |
| 口播 | 一句一行、每句 30 字以内；去掉括号和表格；按时长控字数 |

小红书和公众号的标题：骨架里有「标题备选」注释，按 `references/platforms.md`「标题写法」每种写一个（本人 style.md 写了标题写法的按本人的），先放一个进第一行，交稿时把备选列给本人挑。

规矩：**不加主稿里没有的事实和数字**（包括自己算出来的百分比）；保持本人的人称和语气；不用禁用表达。主稿里有【待填写】的，各平台版本也留着【待填写】，不要替本人补。

### 4. 核对

```
MP check "内容包文件夹"
```

- **✗ 必须改**：改完再 check，直到没有 ✗。
- **待 本人补**：交给本人时说清楚。
- **⚠ 建议改**：导流用语、AI 腔、口播长句要改；公众号字数偏少可以不管。

### 5. 交给本人

说明：
- 每个平台的文件在 `platforms/` 里，各多少字、口播大约多长；
- 公众号：浏览器打开 `platforms/wechat.html`，点「复制正文」粘进公众号编辑器，标题和摘要另填，**本地图片要重新插入**；
- 小红书：标题、正文、标签分别复制；配图用 zhiyan-cover-card 做；
- 小红书、公众号的标题备选（在文件开头的注释里）列出来，请本人挑一个或自己改；
- 发布前本人再看一遍，尤其是数字和经历。

---

## 改写的规矩

| 规矩 | 说明 |
|------|------|
| 不加事实 | 只改长短、结构、语气；主稿没有的经历、数字、引用一律不加 |
| 不承诺 | 涨粉、收入、录用、毕业、上岸都不保证 |
| 不导流 | 小红书不放链接、微信号、二维码、「私信领」 |
| 守合规边界 | 档案里「不写」「不能公开」的，各平台都不碰 |
| 原件只读 | 给的文章只读不改，主稿复制进内容包 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 「数字 xx 在主稿、素材、档案里都没有」 | 改写时加了新数字或自己算了百分比，照主稿改回来 |
| 「标题 xx 字，小红书要求 4–20 字」 | 小红书标题超过 20 字发不出去，必须改短 |
| 「摘要 xx 字，公众号摘要最多 120 字」 | 改短 |
| 「导流」 | 删掉链接、微信号、「私信领」「加我」 |
| 「口语：有念不出来的符号」 | 括号里的话改成直接说，或删掉 |
| 「时长」 | 目标时长和字数对不上：每分钟约 250 字，删减或补充 |
| 粘到公众号样式丢了 | 要从 wechat.html 里点「复制正文」，不要复制 wechat.md |
| 公众号里图片没了 | 本地图片粘贴不过去，在公众号编辑器里重新插入 |
| 主稿还没写完 | 先用 zhiyan-style-writer 写完主稿 |
