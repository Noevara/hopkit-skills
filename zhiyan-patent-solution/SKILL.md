---
name: zhiyan-patent-solution
description: 创新方案探索（TRIZ）：研发遇到技术难题、想找新的解决方案或绕开现有专利的思路时用。把技术问题发给 Hopkit 的专利服务，结合专利数据库和 TRIZ 发明原理，给出推荐的解决思路、约 3 个技术方向和每个方向 2～3 个具体方案（新提出的写明要解决的矛盾和做法，参考已有专利的附参考专利），出方案报告 Word 和 md。每次约 ¥15、约 5 分钟，先在对话里报费用、用户同意才运行；服务报错、没出方案不扣费，从 Hopkit 余额扣。触发词包括 TRIZ、创新方案、技术难题怎么解决、找解决方案、技术矛盾、发明原理、头脑风暴技术方案。
allowed-tools: Bash, Read, Write
---

## 触发词

TRIZ / 用 TRIZ 找方案 / 寻找创新方案 / 这个技术难题怎么解决 / 帮我想几个技术方案 / 技术矛盾怎么破 / 发明原理 / 研发卡住了找找思路

**不触发**：降低产品或工艺成本（用 zhiyan-patent-cost 研发降本，同一个服务但按降本要求出方案）；查自己的方案有没有人做过（用 zhiyan-patent-idea 或 zhiyan-patent-check）；产品会不会侵权（用 zhiyan-patent-fto）；写交底书（用 zhiyan-patent-disclosure）。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 解决思路 | 先给出几条推荐的解决思路 |
| 技术方向 | 选出约 3 个技术方向，每个写要达到的目标和大致做法 |
| 具体方案 | 每个方向 2～3 个方案：新提出的写要解决的矛盾、具体做法和还可以怎么改进；参考已有专利的附参考专利（公开号、申请人、要点） |
| 报告 | Word 方案报告 + md（同样内容）+ 原始结果 json |
| 费用把关 | 每次约 ¥15：程序先停下报费用，用户同意后加 `--confirm` 才开始；做完报实际花费 |

**限制**：方案是 AI 结合专利数据库和 TRIZ 方法给出的**思路参考**，没有经过实验验证，性能、成本、安全性要用户自己核算和测试；参考专利可能还在保护期，照着做之前要先做防侵权检索；问题描述最多 500 字。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-patent-solution`（Claude Code 是 `~/.claude/skills/zhiyan-patent-solution`，OpenCode 是 `~/.config/opencode/skills/zhiyan-patent-solution`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-patent-solution`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-patent-solution`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-patent-solution`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-patent-solution`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-patent-solution`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-patent-solution`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-patent-solution`

下文用 `PS` 代表这一长串（实际执行时请写全）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/patent_solution.py
```

| 命令 | 作用 |
|------|------|
| `PS doctor` | 检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费） |
| `PS check --text "技术问题"` | 报字数和费用后**停下**，不扣费 |
| `PS check --text "技术问题" --confirm` | 用户同意费用后开始。也可以用 `--file 问题.docx`；`--lang en` 英文结果；`--title` 结果文件名用的标题；`--out` 结果文件夹 |

退出码：0 正常（包括停下等用户同意）；2 参数、密钥、余额或服务问题（按提示处理）；3 被中断。

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。不需要自己装 Python，首次运行会自动准备（约 1～2 分钟，只需一次）。
2. 要用 Hopkit 的密钥：Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness 接入 Hopkit 后会自动读取，不用另外设置；也可以设置环境变量 `ZHIYAN_API_KEY`。一次约 ¥15，余额要够。
3. **问题描述会发给 Hopkit 的专利服务处理**。还没公开的核心细节，请用户自己权衡要不要写进去。

---

## 完整工作流

### 1. 先问清楚

开始前向用户确认（已经说过的不要重复问）：

- **技术问题**：要解决什么、现在的做法是什么、卡在哪里（比如想提高 A 却会让 B 变差），有什么限制条件，15～500 字。在文件里（.txt .md .docx）还是直接说给你听；
- 结果放哪里（不说就放在文件旁边，给文字的放当前文件夹）。

用户说得太笼统的（如「怎么让电池更好」），问清楚具体指标和卡点再整理成一段问题，**只用用户说过的内容**，整理好的给用户看过、同意后再提交。问题越具体，方案越有针对性；超过 500 字的帮用户压缩成核心问题。

### 2. 停下报费用，等用户同意

```
PS check --text "技术问题"
```

程序列出字数和费用后停下，**还没开始、没扣费**。把这几点告诉用户：

- 每次约 ¥15（是预估，实际以 Hopkit 扣费为准；服务报错、没出方案不扣费）；
- 约 5 分钟；
- 问题描述会发给专利服务。

用户同意后原命令加 `--confirm` 再运行。余额不够的先请用户充值。

### 3. 出方案

```
PS check --text "技术问题" --confirm
```

一次跑完，中间不要打断、不要重复运行（重跑会再扣一次）。结果文件：

| 文件 | 内容 |
|------|------|
| `<标题>-创新方案.docx` | 方案报告：问题、解决思路、技术方向、方案一览、每个方案的详细内容和参考专利 |
| `<标题>-创新方案.md` | 同样内容的 md |
| `<标题>-方案结果.json` | 原始结果，留档用 |

### 4. 交给用户

读一下方案 md，向用户说明：

- 生成了哪几个文件、在哪里；本次实际花费（程序最后会报）；
- 有哪几个技术方向，每个方向下的方案标题，哪些是新提出的、哪些参考了已有专利；
- 挑 2～3 个和用户条件最贴合的方案，简要说做法和要解决的矛盾（照报告原文，不自己加参数）；
- 提醒：方案没经过实验验证；参考已有专利的方案，照着做之前用 zhiyan-patent-fto 做防侵权检索；觉得某个新方案值得申请专利的，可以用 zhiyan-patent-idea 先查查有没有人做过，再用 zhiyan-patent-disclosure 写交底书。

---

## 规矩

| 规矩 | 说明 |
|------|------|
| 要用户同意 | 每次约 ¥15。用户没同意前不要加 `--confirm`；不要为了省事一开始就加 |
| 不重复跑 | 跑过了就用已有结果；超时或中断的，先请用户到控制台「使用日志」看有没有扣费，扣了的找客服，不要直接重跑 |
| 不编问题 | 整理问题只用用户说过的内容，不编指标和参数 |
| 不夸大 | 不说「这个方案一定可行」「能申请专利」「不侵权」；方案是思路参考 |
| 照原文 | 方案标题、公开号、申请人照结果原样写，不改 |
| 不泄露密钥 | 不要把密钥打印出来或写进任何文件 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 「没有找到 Hopkit 密钥」 | 先让 Codex / Claude Code / OpenCode / WorkBuddy / DeepSeek Harness 接入 Hopkit；或者设置环境变量 ZHIYAN_API_KEY |
| 「密钥无效（401）」 | 接入的可能不是 Hopkit 的密钥。运行 `PS doctor` 看密钥来自哪里 |
| 「余额不足」 | 到 Hopkit 控制台充值后再试 |
| 「用不了创新方案探索」 | 联系 Hopkit 客服开通 |
| 「问题太短 / 太长」 | 按提示补充或压缩（15～500 字） |
| 「没能给这个问题找到技术方向」 | 没扣费。换个更具体的说法再试 |
| 「方案生成没有成功」「方案生成超时」「专利服务繁忙」「暂时不可用」 | 没扣费，过几分钟再试 |
| 「Word 没有生成」 | 方案都在 md 里，可以直接看；Word 排版的问题请联系客服 |
| 「连不上 Hopkit」 | 请求没送到，一般不扣费。检查网络或代理后再试 |
| 「等结果时连接断开了」 | 可能已扣费，先看控制台「使用日志」，扣了的联系客服，不要直接重跑 |
