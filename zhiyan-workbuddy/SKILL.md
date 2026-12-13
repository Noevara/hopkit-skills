---
name: zhiyan-workbuddy
description: 把 Hopkit 的对话模型（GPT、Claude、Gemini、DeepSeek、Kimi、GLM、Qwen、MiniMax、Grok、MiMo，共 50 个左右）加进 WorkBuddy 的模型列表（改 WorkBuddy 配置目录下的 models.json），也能只加某几个、删除、换 Key 后更新。Key 自动从本机接入 Hopkit 的 Codex、Claude Code、OpenCode、WorkBuddy 里读，都没有再请用户提供；写入前核验 Key、备份原文件，只动名称以「Hopkit ·」开头的条目，用户自己加的模型不受影响。macOS 和 Windows 都能用。触发词包括 WorkBuddy 接入 Hopkit、WorkBuddy 添加模型、WorkBuddy 用 Claude、WorkBuddy 用 GPT、WorkBuddy 加模型、WorkBuddy 删除模型、WorkBuddy 模型状态、WorkBuddy 换 Key、WorkBuddy 更新模型、models.json。
allowed-tools: Bash, Read
---

## 触发词

WorkBuddy 接入 Hopkit / WorkBuddy 添加模型 / WorkBuddy 用 Claude、GPT、DeepSeek / WorkBuddy 删除模型 / WorkBuddy 模型状态 / WorkBuddy 换了 Key / WorkBuddy 更新模型

**不触发**：在 Codex、Claude Code、OpenCode 里切换模型，不归本技能。

---

## 命令

`<技能目录>` 是本 SKILL.md 所在的文件夹（WorkBuddy 里一般是 `~/.workbuddy/skills/zhiyan-workbuddy`，Windows 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-workbuddy`）。

```
node "<技能目录>/scripts/workbuddy_models.mjs" <命令> [模型 id 或系列名 …] [--key sk-…] [--replace] [--dry-run]
```

需要 Node.js 18 以上。先试 `node`；提示找不到时用 WorkBuddy 自带的（版本目录名先列一下目录再填）：

- macOS：`~/.workbuddy/binaries/node/versions/<版本>/bin/node`
- Windows：`%USERPROFILE%\.workbuddy\binaries\node\versions\<版本>\node.exe`

| 命令 | 作用 |
|------|------|
| `status` | 看哪些已加、哪些没加、Key 从哪读到（只读，不核验） |
| `add` | 把还没有的模型全部加上；已有的不动 |
| `add claude deepseek` | 只加这几个系列（系列名：gpt、claude、gemini、kimi、deepseek、glm、qwen、minimax、grok、mimo） |
| `add claude-opus-5-5 gpt-6.1-sol` | 只加这几个模型（写模型 id） |
| `sync` | 加上缺的，把已有的地址、Key、能力更新成当前的，删掉已下线的 |
| `remove grok mimo` / `remove kimi-k3` | 删除这些系列或模型 |
| `uninstall` | 删除全部 Hopkit 模型 |
| 加 `--key sk-…` | 用这把 Key（本机读不到，或用户换了 Key） |
| 加 `--replace` | 和 `add` 一起用：已有同 id、但不是本技能加的条目，换成 Hopkit 的配置（**先问用户**） |
| 加 `--dry-run` | 只显示会做什么，不写文件 |

模型清单每次从 Hopkit 取最新的，取不到时用技能自带的清单。每个模型的「思考档位」都按实测填好（例如 Kimi K3、GLM 5.3 没有 medium 档），不用用户操心。

这些命令要读写工作目录以外的文件（`~/.workbuddy`、`~/.codex`、`~/.claude` 等）并联网核验 Key，**沙箱模式下请申请越过沙箱 / 读取用户目录和联网的权限再运行**。

**读取被拒绝 ≠ 没有 Key**：输出里有「读取被拒绝」「沙箱 / 权限限制」或退出码是 3，是权限问题，不是用户没有 Key。这时**不要**让用户去复制 Key，申请权限后重新运行同一条命令。

---

## 工作流程

1. 先运行 `status`，告诉用户：一共有多少个模型、已经加了几个、Key 从哪里读到的（输出里的 Key 已打码，不要设法显示完整 Key）。
2. 按用户的意思：
   - 「接入 / 全部加上」→ `add`。模型有 50 个左右，用户嫌多可以只加常用的，例如 `add claude gpt deepseek`
   - 只要某几个 → `add <系列名或模型 id …>`；用户说的是名称（如「Claude Opus 5.5」），对照 `status` 的列表换成 id
   - 「删掉某几个」→ `remove <系列名或 id …>`；「全部删掉 / 不用了」→ 先确认，再 `uninstall`
   - 「换了 Key」→ `sync --key <新 Key>`；「更新一下 / 有新模型吗」→ `sync`
3. 转告结果：新增、更新、删除了哪些，备份文件在哪。
4. **最后教用户怎么用**（脚本输出末尾有，原样转告）：
   1. 在 WorkBuddy 选模型的地方，找名字以「Hopkit ·」开头的，例如「Hopkit · Claude Sonnet 5」，选中即可。WorkBuddy 一般几秒内就会自动读到，不用重启
   2. 列表里还没出现，就完全退出 WorkBuddy 再打开：macOS 按 ⌘Q 或菜单栏「WorkBuddy → 退出」；Windows 在右下角托盘图标上右键「退出」。只关窗口不够
   3. 发一句话试试；报 401 说明 Key 失效了，回来说「WorkBuddy 换了 Key 更新一下」
   4. 不同模型价格差别很大，选之前到 https://hopkit.ai/pricing 看一眼单价

## 第一次用（刚装好这个技能）

用户只是装好了技能、还没说要做什么（例如说「装好了」「这个怎么用」）时，不要直接改配置，先简单介绍：

> 这个技能可以把 Hopkit 的模型（GPT、Claude、Gemini、DeepSeek、Kimi 等 50 个左右）加进 WorkBuddy。你可以这样跟我说：
> - 「把 Hopkit 的模型都加到 WorkBuddy」——全部加上
> - 「WorkBuddy 只加 Claude 和 DeepSeek」——只加某几个系列
> - 「WorkBuddy 模型状态」——看看加了哪些
> - 「删掉 WorkBuddy 里的 Grok」——删除
>
> Key 会自动从你接入 Hopkit 的 Codex、Claude Code 等工具里读；都没有的话，我会请你到网站上复制一个。

然后运行一次 `status`，告诉用户当前状态，问要加全部还是只加常用的。

### 没找到 Key

脚本只用**接到 Hopkit 地址上**的 Key（Codex、Claude Code、OpenCode 的接入配置，或 WorkBuddy 里已经接了 Hopkit 的模型），别家服务的 Key 不会读、也不会发出去。

都没有时（退出码 2），请用户登录 https://hopkit.ai/keys 复制一个 Key（以 `sk-` 开头），然后运行 `add --key <Key>`。**不要**把用户的 Key 写进 models.json 以外的任何文件，也不要在回复里完整显示。

### Key 无效、连不上

`add` / `sync` 写入前会联网核验 Key。脚本说 Key 无效、已过期或已被删除时，什么都没改，请用户到 https://hopkit.ai/keys 确认或新建 Key，再用 `--key` 重新运行。说连不上时，请用户检查网络；在沙箱里运行的，申请联网权限后重试。

---

## 不做的事

- 不改、不删名称不以「Hopkit ·」开头的条目（即使 id 相同），除非用户同意并用 `--replace`；`remove` 遇到这种条目只提示，让用户自己在 WorkBuddy 的模型设置里删
- 不改 WorkBuddy 的其他配置文件、数据库和设置
- 不替用户关闭或重启 WorkBuddy

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 模型列表里没有 | 完全退出 WorkBuddy 再打开（见上）；再运行 `status` 看是否已添加 |
| 选了模型报 401 | Key 失效：`sync --key <新 Key>` |
| 选了模型报 400 / 不支持某个思考档位 | 运行 `sync` 更新到实测的档位；还不行就换一个档位，并告诉用户可以反馈给 Hopkit |
| 报「不是合法的 JSON」 | models.json 被别的程序写坏了，脚本没有改动它；请用户在 WorkBuddy 的模型设置里重新保存一次，或用最近的 `models.json.bak-…` 恢复 |
| 想恢复改之前的样子 | WorkBuddy 配置目录（`~/.workbuddy`，Windows 是 `%USERPROFILE%\.workbuddy`）下有最近 5 份 `models.json.bak-时间` 备份，退出 WorkBuddy 后用它覆盖 `models.json` |
| 没找到 WorkBuddy 配置目录 | 先安装并打开一次 WorkBuddy |
