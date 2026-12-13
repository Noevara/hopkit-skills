---
name: zhiyan-roadmap
description: 为开题报告、基金申请书、学术 PPT 画技术路线图、研究框架图、实验流程图。写 Mermaid 或 draw.io 源码，程序检查常见写法错误（中文没加引号、ID 拼错、subgraph 没有 end、样式没定义等），再用本机 Chrome / Edge 渲染出 SVG 和 3 倍高清 PNG，不需要另装软件。触发词包括技术路线图、研究路线图、流程图、研究框架图、研究思路图、开题路线图、roadmap、flowchart、research diagram。
allowed-tools: Bash, Read, Write
---

## 触发词

技术路线图 / 研究路线图 / 流程图 / 研究框架图 / 研究思路图 / 开题路线图 / roadmap / flowchart / research diagram

**不触发**：需要画实物、分子结构、器件示意的配图，请用 zhiyan-imagegen。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 写路线图源码 | Mermaid（默认，改字即改图）或 draw.io（之后要手动拖拽精修） |
| 写法检查 | 能不能渲染、节点 ID 拼错、同一节点写了两种文字、样式没定义、一行字太长、节点太多、孤立节点。有问题时指出第几行、怎么改 |
| 渲染出图 | 用本机 Chrome / Edge 在后台渲染，输出 SVG（矢量）和 3 倍 PNG，中文正常显示，Word / PPT 能直接插入 |
| 离线预览 | 电脑上没有 Chrome / Edge 时，生成一个预览网页，用 Safari、Firefox 打开就能下载 SVG / PNG |
| 五类骨架 | 实验研究、调查研究、文献综述、计算研究、混合研究 |

**不做**：替用户编研究内容。路线图里每个节点的内容都要来自用户的研究方案。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-roadmap`（Claude Code 是 `~/.claude/skills/zhiyan-roadmap`，OpenCode 是 `~/.config/opencode/skills/zhiyan-roadmap`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-roadmap`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-roadmap`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-roadmap`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-roadmap`，OpenCode 是 `%USERPROFILE%\.config\opencode\skills\zhiyan-roadmap`，WorkBuddy 是 `%USERPROFILE%\.workbuddy\skills\zhiyan-roadmap`，DeepSeek Harness 是 `%USERPROFILE%\.dsh\skills\zhiyan-roadmap`

所有命令的形式都是：

```
node <技能目录>/scripts/roadmap.mjs <子命令> ...
```

下文简写为 `roadmap.mjs <子命令> ...`。

| 子命令 | 作用 |
|------|------|
| `roadmap.mjs check 路线图.mmd` | 检查写法；有「要改」时返回码 2。也可以检查 `.drawio` 文件 |
| `roadmap.mjs render 路线图.mmd` | 先检查，通过后在同一目录生成 `路线图.svg`、`路线图.png` |
| `roadmap.mjs presets [类型]` | 列出 / 输出五类研究的骨架 |
| `roadmap.mjs doctor` | 检查 Node、浏览器和渲染是否正常 |

render 的可选参数：`--out 目录`（输出到别处）、`--scale 4`（PNG 倍数，默认 3）、`--transparent`（透明背景，适合 PPT）、`--preview`（同时生成离线预览网页）、`--browser 路径`（浏览器不在默认位置时指定）。

---

## 前置检查

1. Node ≥ 18（终端运行 `node -v` 检查）。
2. 电脑上装有 Chrome 或 Edge（Windows 10/11 自带 Edge）。不需要装 Python，也不需要装 Mermaid CLI。
3. 第一次使用先运行 `roadmap.mjs doctor`，四项都是 ✓ 即可。

---

## 完整工作流

### 1. 了解需求

先问清楚（用户已经说过的不再问）：

- **用途**：开题报告 / 基金申请书（竖版整页，`flowchart TD`）还是 PPT（横版，`flowchart LR`，节点 ≤ 12 个）；
- **研究类型**：实验 / 调查 / 文献综述 / 计算 / 混合；
- **研究内容**：题目、分几个部分、每部分用什么方法、有没有「不达标就回去优化」的环节。用户有开题报告或申请书草稿，就从里面提取；没有就问，**不要凭空编研究内容**；
- **格式**：Mermaid（默认）还是 draw.io（之后要自己拖拽调整，或导师要求可编辑源文件）。

### 2. 写源码

- 先读 `references/mermaid_guide.md`（draw.io 读 `references/drawio_guide.md`）；
- 可以从骨架开始：`roadmap.mjs presets 实验研究` 输出骨架，再把节点换成用户的内容。完整的分阶段示例见 `assets/example_roadmap.mmd`；
- 保存为用户课题文件夹里的 `路线图.mmd`（或 `路线图.drawio`），用 Write 工具直接写文件。

要点：ID 用英文字母数字，文字放英文双引号里，换行用 `<br>`，每行 ≤ 18 字，全图 ≤ 30 个节点。

### 3. 检查

```
roadmap.mjs check 路线图.mmd
```

| 级别 | 检查项 |
|------|------|
| 要改 | 语法错误画不出来（指出第几行，括号没加引号、中文没加引号等给出具体改法）；文件里有 ``` 标记；箭头用了中文破折号；中文引号、中文方括号；用 `end` 作 ID；subgraph 和 end 不配对；同一 ID 写了两种文字；节点没写文字（多半是 ID 拼错）；`class` 用了没定义的样式；`class` 里的 ID 不存在 |
| 提醒 | 节点 ID 含中文；一行超过 18 字；节点超过 30 个；没有箭头连着的孤立节点；空的分组 |

有「要改」就改源码再 check，直到通过。「提醒」逐条看一眼，确实没问题可以保留。

### 4. 渲染

```
roadmap.mjs render 路线图.mmd
```

- 生成 `路线图.svg`（矢量，放大不糊）和 `路线图.png`（3 倍，白底）；
- 做 PPT 要透明背景：加 `--transparent`；
- 没找到 Chrome / Edge 时，会生成 `路线图_预览.html`，用任意浏览器打开后点按钮下载；
- draw.io 文件不走 render：用 draw.io 桌面版或 https://app.diagrams.net 打开，「文件 → 导出为」PNG（缩放 300%）/ SVG / PDF。

渲染完用 Read 工具打开 PNG 看一遍：文字有没有挤在一起、箭头是否交叉太多、阶段顺序对不对。不满意就调整源码重新 render。

### 5. 向用户说明

- 文件位置：源码 `.mmd` / `.drawio`、图片 `.svg` / `.png`；
- 怎么改：改 `.mmd` 里引号中的文字，重新运行 render；
- 想手动拖拽排版：draw.io 菜单「调整图形 → 插入 → 高级 → Mermaid」，粘贴 `.mmd` 的内容即可转成可拖拽的图；
- 节点内容来自用户的方案，交给导师前请自己核对每一步是否和开题报告正文一致。

---

## 规矩

| 规矩 | 怎么做 |
|------|--------|
| 内容来自用户 | 研究内容、方法、指标都以用户材料为准，缺信息就问，不编造实验方案或预期结果 |
| 先检查再出图 | 每次改完都 check，通过后再 render |
| 交付源文件 | 图片只是导出结果，`.mmd` / `.drawio` 必须一起交给用户，以后才能改 |
| 本地处理 | 渲染在本机浏览器里完成，不上传任何内容 |

---

## 常见问题

| 现象 | 处理 |
|------|------|
| doctor 显示「浏览器：未找到」 | 装 Chrome 或 Edge；装在非默认位置时，render 加 `--browser "浏览器路径"`，或设置环境变量 `ZHIYAN_BROWSER` |
| 报「语法错误，图画不出来」 | 看提示的那一行：文字里有括号、冒号、斜杠时必须放进英文双引号 |
| 节点显示成 C05 这样的编号 | 这个 ID 没定义过文字，多半是拼错了，check 会指出来 |
| 中文被拆成奇怪的两行 | 不会自动折行，换行完全由 `<br>` 决定；一行太长时自己加 `<br>` |
| subgraph 里写了 `direction TB` 没效果 | 分组里的节点和外部节点直接连线时，Mermaid 会忽略分组内的方向，见 mermaid_guide 第 1 节 |
| 渲染超过 2 分钟没结束 | 关掉多余的浏览器窗口再试；图太大就拆成总图 + 分图 |
| 想在 mermaid.live 上看 | 可以，`.mmd` 内容直接粘贴进去即可，写法通用 |
