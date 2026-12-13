---
name: zhiyan-models
description: 让 Codex 的 /model 能选 Hopkit 的全部模型（Claude、Gemini、DeepSeek、GLM、Qwen、MiniMax 等）。触发词包括多模型、切换模型、换模型、哪个模型稳定、模型成功率、哪个模型快、国产模型、国内模型、用 Claude、用 Gemini、用 DeepSeek、/model 只有 GPT、看不到其他模型、更新模型清单、有没有新模型、检查更新、自动同步、自动更新模型、有哪些模型可选、哪个模型便宜、配音多少钱、视频多少钱、画图多少钱、媒体模型价格、恢复只有 GPT。
allowed-tools: Bash, Read
---

## 触发词

多模型 / 切换模型 / 换模型 / 哪个模型稳定 / 模型成功率 / 哪个模型快 / 国产模型 / 国内模型 / 在 Codex 里用 Claude、Gemini、DeepSeek / `/model` 只有 GPT / 看不到其他模型 / 更新模型清单 / 有没有新模型 / 检查更新 / 有哪些模型 / 哪个模型便宜 / 配音多少钱 / 视频多少钱 / 画图多少钱 / 媒体模型价格 / 恢复只有 GPT

---

## 命令位置

本技能的脚本目录就是本文件所在目录。下文命令里的 `<技能目录>` 请替换为实际路径：

- macOS / Linux：`~/.codex/skills/zhiyan-models`
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-models`

| 命令 | 作用 |
|------|------|
| `node <技能目录>/scripts/zhiyan_models.mjs install` | 下载模型清单，修改 `config.toml`，开启自动同步（重复运行是安全的） |
| `node <技能目录>/scripts/zhiyan_models.mjs update` | 马上下载最新清单，列出新增和下线的模型（已是最新就不下载） |
| `node <技能目录>/scripts/zhiyan_models.mjs check` | 只检查服务器上有没有新模型，不改任何文件 |
| `node <技能目录>/scripts/zhiyan_models.mjs status` | 检查配置和自动同步，排查 `/model` 里只有 GPT 的原因（顺带检查新模型） |
| `node <技能目录>/scripts/zhiyan_models.mjs list` | 列出清单里的模型和各模型的国外 / 国产、价格、速度、近 24 小时成功率（顺带检查新模型） |
| `node <技能目录>/scripts/zhiyan_models.mjs prices` | 查图片、视频、语音、音乐模型现在的价格（只读公开价格，不用接入、不改文件、不花钱） |
| `node <技能目录>/scripts/zhiyan_models.mjs uninstall` | 恢复成只有 GPT，并关闭自动同步 |
| `node <技能目录>/scripts/zhiyan_models.mjs sync` | 定时任务调用的命令，一般不用手动运行 |

脚本会读写 `~/.codex/config.toml` 和 `~/.codex/zhiyan-models.json`；install / uninstall 还会添加或删除一个定时任务（macOS 在 `~/Library/LaunchAgents`，Windows 在「任务计划程序」，Linux 在 crontab）。这些都在工作目录之外，并且 install / update 要联网下载，check / status / list 也会联网查一个很小的版本文件，运行时请申请相应权限（用户选「允许」即可）。联网检查失败只会提示一句「没能连上服务器」，不影响其他结果。

### 自动同步是怎么工作的

install 会开启自动同步，每 30 分钟运行一次 `sync`：

1. 服务器上的清单有变化时下载新清单，**校验完整后才替换**；下载失败、超时或内容不对，就保留原来的清单，`/model` 不会变空。
2. 清单或配置改过、后台服务还在用旧的，并且**没有任何 Codex 在运行、后台服务里也没有会话**（任务跑完、窗口关掉约 30 分钟后才会这样），才自动重启后台服务。正在用 Codex 时绝不重启，所以不会打断任务。
3. 所以本站增减模型后，用户一般在下次打开 Codex 时就能看到新列表，不需要做任何事。运行记录在 `~/.codex/zhiyan-models-sync.log`。

---

## 工作流

### 用户想用其他模型 / 首次安装

1. 运行 `install`。
2. 脚本报「还没有接入 Hopkit」时，停下来，请用户先按使用指南接入：<https://hopkit.ai/guide/#codex>。不要自己去改 `model_provider` 或密钥。
3. 成功后，把脚本输出的「下一步」三步原样转告用户，并强调：**当前这个 Codex 窗口看不到新模型**。Codex 的后台服务只在启动时读配置，光退出重开 `codex` 不够，**必须退出所有 Codex 后在终端执行 `codex app-server daemon restart`**，再运行 `codex`。
4. **不要在当前会话里替用户执行 `codex app-server daemon restart`**：当前会话就跑在这个后台服务里，会被打断。让用户退出后自己在终端执行。
5. 有 ⚠ 提示（例如默认模型不在清单里）要转告用户，问清楚后再改，不要擅自改 `model`。
6. 输出里有「⚠ 自动同步没开启成功」：告诉用户不影响使用，只是以后要手动「更新模型清单」；多半是没给权限，可以在允许权限后再运行一次 `install`。

### 用户说 `/model` 只有 GPT / 看不到其他模型

1. 运行 `status`，按输出里的「需要处理」逐条告诉用户。
2. 配置或清单有问题：运行 `install` 修复，再按「下一步」重启。
3. 配置都正确：几乎都是没重启后台服务。请用户**先退出所有 Codex**，在终端执行 `codex app-server daemon restart`，然后重新运行 `codex`（同样不要在当前会话里替用户执行）。
4. 判断方法：`/model` 里出现 `GPT-6-Luna` 或 `GPT-5.6-Luna`，说明 Codex 没读到本站清单（这两个模型本站没有）。
5. 用户在 Windows 上：`codex app-server daemon restart` 必须在**普通权限**的终端里执行，「以管理员身份运行」的 PowerShell 会报 `non-elevated terminal` 错误，后台服务其实没重启。重启后还是只有 GPT，请用户用 `codex --no-daemon` 启动再看 `/model`：这时能看到新模型，就说明是后台服务没重启成功（可以先这样用着）。
6. 用户用的是 Codex 桌面版（Codex App）：桌面版目前会把非 GPT 模型过滤掉，这是官方已知问题，配置没法解决，请用户改用终端版 `codex`。

### 有新模型时

开启了自动同步（`status` 里显示「✔ 自动同步：已开启」）的用户什么都不用做，本站增减模型后会自动更新，一般下次打开 Codex 就能看到。

- `check`、`status`、`list` 的输出里出现「⚠ 服务器上有新版模型清单」：说明自动同步还没来得及跑，或者没开启。把新增 / 下线的模型告诉用户；想马上用就问要不要现在更新，用户同意再运行 `update`。
- 「已下线」的模型选了会报错，如果用户正在用其中某个，提醒换一个。
- 用户问「有没有新模型」「检查更新」：运行 `check`。
- 自动同步没开启：运行 `install` 开启。

### 更新模型清单

运行 `update`，把新增 / 下线的模型告诉用户，提醒按「下一步」重启（退出 Codex → `codex app-server daemon restart` → 重新运行）。`config.toml` 不需要再改。不想手动重启的话，关掉 Codex 一小时左右，自动同步会替用户重启。

### 恢复成只有 GPT

运行 `uninstall`（会同时关闭自动同步），同样提醒退出 Codex、执行 `codex app-server daemon restart` 后再运行。

---

## 选模型建议（用户问「用哪个」时参考）

先运行 `list`：每个模型后面依次写着 国外 / 国产 · 价格（便宜 / 中等 / 较贵）· 速度 · 近 24 小时成功率（服务器每半小时更新，不算余额不足、内容审核这类用户自己的原因）。

- 写着「近期不稳定，建议换用 xxx」的，正在用就提醒换成建议的那个；用户没指定模型时不要推荐它。
- 「最近用的人少」只是用的人少、没有足够数据算成功率，不代表不好用。
- 用户在意数据出境、要求用国内模型的，只推荐标「国产」的。
- `/model` 里每个模型下面的说明也是这些数据，但每天只更新一次，以 `list` 为准。

| 需求 | 推荐 | 说明 |
|------|------|------|
| 拿不准、改文件、跑代码 | `gpt-6.1-sol` | Codex 原生适配，最稳，日常首选 |
| 写综述、润色论文、换个"文笔" | `claude-sonnet-5` | 长文写作强；Claude Opus / Fable 最贵 |
| 一次读很多材料 | `gemini-3.8-flash` | 速度快，上下文很长 |
| 批量归类、格式整理等简单重复的活 | `deepseek-v4-flash`、`qwen3.6-flash` | 便宜，中文好 |

- 问图片、视频、配音、音乐多少钱，或者选哪个便宜：运行 `prices`，按它的输出回答，不要凭记忆报价。
- 价格差别很大，换模型前先看单价：<https://hopkit.ai/pricing>。同一个任务用 Claude Opus 可能是 `gpt-6.1-sol` 的好几倍。
- 重要结论建议换两个模型各跑一遍对照。
- 切换方法：会话里输入 `/model` 选择（只对本次会话有效）；改默认就改 `config.toml` 里的 `model = "..."`；临时用一次可以 `codex -m deepseek-v4-flash`。模型名必须和 `list` 输出一字不差。

---

## 核心约束

| 约束 | 说明 |
|------|------|
| 必须先接入 Hopkit | 清单里的模型只有 Hopkit 提供，脚本检测到没接入会直接停止 |
| 只有终端版支持 | Codex 桌面版会过滤掉非 GPT 模型 |
| 改完必须重启后台服务 | Codex 后台服务只在启动时读配置；当前会话不会变，光重开 `codex` 也不会变，要执行 `codex app-server daemon restart` |
| 没有网页搜索 | `web_search = "disabled"` 是 Claude 能用的前提，所有模型都不能用 Codex 自带的网页搜索。只用 GPT 又很需要网页搜索的，可以 `uninstall` |
| 不在清单里的模型 | 图片、视频、语音等不是对话的模型，不能在 `/model` 里选，由对应的技能调用；价格用 `prices` 查 |
| Grok 用不了 MCP / 插件工具 | Grok 不认 Codex 打包 MCP / 插件工具的格式，本站转发时会去掉这些工具；读写文件、跑命令都正常。要用 MCP 工具就换别的模型 |
| 非 GPT 模型偶尔"手艺"差 | 可能说要改文件却没改、命令格式出错；提醒它"请实际创建/修改文件"，或换回 `gpt-6.1-sol` |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 打开 Codex 报 `No such file or directory` | 清单文件丢了，运行 `install` |
| 报 `failed to parse model_catalog_json` | 清单损坏，运行 `install`；含 `unknown variant` 说明 Codex 太旧，先升级：`npm install -g @openai/codex --registry=https://registry.npmmirror.com` |
| 用 Claude 报 400，含 `web_search` 或 `tool type ... is not supported` | 运行 `status` 检查 `web_search`；有 `[tools]` 段旧设置的提示就按提示删掉那一行 |
| `No available channel for model xxx`（503） | 模型名写错或用了不在清单里的模型，用 `list` 核对 |
| 报 `422 unknown variant namespace` | 这个模型不认 Codex 的工具格式，先换回 `gpt-6.1-sol`，再把模型名和报错截图发给客服 |
| 某个模型回答到一半断掉 / 反复 Reconnecting | 运行 `list` 看它是不是「近期不稳定」，按建议换模型；拿不准就换回 `gpt-6.1-sol` |
| 下载清单失败 | 检查网络；确认 Codex 允许联网后重试 |
| 想还原改动前的配置 | 脚本每次修改前都会备份为 `config.toml.bak-zhiyan-<时间>`，可以拿它覆盖回去 |
| 本站增减了模型，但 `/model` 一直没变 | 运行 `status` 看「自动同步」那一行和最近一次记录；没开启就运行 `install`；记录里写「Codex 正在使用」说明在等用户关掉 Codex，想马上生效就手动重启后台服务 |
