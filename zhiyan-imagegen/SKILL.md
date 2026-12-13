---
name: zhiyan-imagegen
description: 用 Hopkit 生成或编辑图片，触发词包括画图、生成图片、graphical abstract、配图、图示、封面图、示意图、论文插图、修改图片、edit image。注意：需要精确文字标注的技术路线图、流程框图优先用 Mermaid，不要用本技能。
allowed-tools: Bash, Read, Write
---

## 触发词

画图 / 生成图片 / graphical abstract / 配图 / 图示 / 封面图 / 示意图 / 论文插图 / 修改图片 / edit image

**不触发（用 Mermaid 替代）**：流程框图、技术路线图、带箭头的逻辑图、需要精确文字标签的结构图。

---

## 命令位置

本技能的脚本目录就是本文件所在目录。下文命令里的 `<技能目录>` 请替换为实际路径：

- macOS / Linux：`~/.codex/skills/zhiyan-imagegen`（Claude Code 是 `~/.claude/skills/zhiyan-imagegen`，OpenCode 是 `~/.config/opencode/skills/zhiyan-imagegen`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-imagegen`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-imagegen`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-imagegen`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-imagegen`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-imagegen`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-imagegen`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-imagegen`

例如完整命令：

```
node <技能目录>/scripts/zhiyan_imagegen.mjs models
```

---

## 前置检查

1. 密钥已通过 `codex login` 配置，或设置了 `ZHIYAN_API_KEY` / `OPENAI_API_KEY` 环境变量。
2. Node ≥ 18（终端运行 `node -v` 检查）。
3. 网络已启用（Codex 在 `config.toml` 中 `sandbox_mode = "workspace-write"` + `network_access = true`）。

---

## 能力一览

| 命令 | 说明 | 典型用途 |
|------|------|----------|
| `generate` | 文字生图 | graphical abstract、封面配图、示意图 |
| `edit` | 基于现有图修改 | 调整构图、替换元素（仅 gpt-image-2-count） |
| `models` | 列出可用模型及价格 | 选型参考 |

---

## 完整工作流

### 生成图片

```
node <技能目录>/scripts/zhiyan_imagegen.mjs generate \
  --prompt "A schematic of a perovskite solar cell cross-section, clean white background, scientific illustration style" \
  --model nano-banana-2 \
  --size 1024x1024 \
  --output graphical_abstract.png
```

省略 `--model` 默认用 `nano-banana-2`（性价比首选）；省略 `--size` 时 `seedream-5.0` 用 2048x2048，其余模型用 1024x1024；省略 `--output` 自动以「模型名-尺寸-时间戳」命名（扩展名按实际图片格式），保存在当前目录。

### 编辑已有图片

```
node <技能目录>/scripts/zhiyan_imagegen.mjs edit \
  --image original.png \
  --prompt "Remove the background, keep only the molecular structure" \
  --output edited.png
```

### 查看模型列表

```
node <技能目录>/scripts/zhiyan_imagegen.mjs models
```

---

## 选模型指南

| 需求 | 推荐模型 | 理由 |
|------|----------|------|
| 通用插图、graphical abstract | `nano-banana-2` | ¥0.4/张，约 40 秒出图 |
| 精细科学插图、实验示意图 | `nano-banana-pro` | ¥0.5/张，细节更丰富 |
| 2K 高清大图、中文提示词 | `seedream-5.0` | ¥0.4/张，默认 2048×2048，约 30 秒 |
| 写实风格、论文封面 | `gpt-image-2-count` | ¥0.2/张；生成约 2 分钟，偶发超时属正常 |

---

## 核心约束

| 约束 | 说明 |
|------|------|
| gpt-image-2-count 耗时 | 实测约 2 分钟，偶发 504 或超时会自动重试一次；脚本超时上限 5 分钟 |
| 尺寸不完全可控 | gpt-image-2-count 实际返回 1254×1254，不严格等于 `--size` 指定的值 |
| seedream-5.0 尺寸下限 | 总像素不能少于 1920×1920（如 2048x2048、2560x1440），1024x1024 会报 400 |
| 版权与学术规范 | 生成图用于论文须说明"AI 辅助生成"，核查期刊政策 |
| 数据隐私 | 勿将含受试者信息、未脱敏数据的图片作为 `edit` 输入 |
| 批量出图先问 | 一次要出很多张（张数 × 单价超过 ¥10，例如 25 张以上）时，先把张数和预估费用告诉用户（讲明是预估，实际以扣费为准），同意后再出；做完说明一共出了几张、约花多少 |
| 不替代 Mermaid | 带精确文字标签的逻辑图/流程图用 Mermaid，不用本技能 |

---

## 输出格式规范

- 图片默认保存在**执行命令时的当前目录**，文件名打印在标准输出。
- 生成后告知用户图片路径，并简述图片内容、建议的后续修改方向（如需要）。
- 如果生成结果与预期有较大偏差，建议用户补充更详细的 `--prompt`，或换模型重试。

---

## 常见问题

| 现象 | 处理 |
|------|------|
| 401 / Invalid token | 检查密钥是否完整；运行 `codex login status` 确认已登录 |
| 超时 / 504 | 脚本自动重试一次（总上限 5 分钟）；仍失败换 `nano-banana-2` 或稍后再试 |
| 503 该模型不可用 | 模型名拼写错误，运行 `models` 命令确认名称 |
| 400 image size must be at least … | seedream-5.0 尺寸太小，改用 2048x2048 或省略 `--size` |
| 图保存在哪 | 默认在当前目录；输出路径已打印到屏幕 |
