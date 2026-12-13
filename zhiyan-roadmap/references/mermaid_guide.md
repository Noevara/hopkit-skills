# Mermaid 科研路线图写法指南

写完先跑 `roadmap.mjs check`，通过后再 `render`。本指南里的写法都经过本技能内置的 Mermaid 12 实际渲染。

---

## 1. 方向怎么选

| 场景 | 写法 | 理由 |
|------|------|------|
| 开题报告、基金申请书整页大图 | `flowchart TD` + 分阶段 `subgraph` | 竖版 A4，从上往下读 |
| PPT 横版 | `flowchart LR`，节点 ≤ 12 个 | 宽屏，字要大 |
| 实验 / 数据处理流程 | `flowchart TD` | 先做什么后做什么 |

`subgraph` 里可以单独写 `direction TB` 或 `direction LR`。**注意**：只要这个分组里有节点和分组外的节点直接连线，分组内的 direction 就会被忽略，跟随整张图的方向。想让分组内部排列可控，就让箭头连到分组本身（`P1 --> P2`），或者接受整图方向。

---

## 2. 节点写法（最容易出错的地方）

```
A1["研究背景"]
```

- **ID**（括号前面）只用英文字母和数字：`A1`、`B2`、`D1`。不要用中文，不要用 `end`（它是关键字）。
- **文字**一律放进英文双引号 `"..."`。文字里有 `( ) [ ] { }`、冒号、斜杠时，不加引号一定报错。
- 不要用中文引号 `“ ”`、中文方括号 `【】`，箭头不要用中文破折号 `——>`。
- **换行**用 `<br>`：`A1["界面修饰<br>旋涂退火"]`。每行不超过 18 个字。
- 同一个节点第二次出现时只写 ID，不要再写一遍文字。两处写了不同的文字，图上只显示后一个。
- 引用一个 ID 之前，确认它前面定义过文字。拼错的 ID（`C5` 写成 `C05`）会变成一个只显示「C05」的空节点。

### 形状速查

| 写法 | 形状 | 科研图里的用途 |
|------|------|----------------|
| `A["文字"]` | 矩形 | 具体步骤 |
| `A(["文字"])` | 胶囊形 | 起点、终点、阶段名 |
| `A{"文字"}` | 菱形 | 判断：结果达标？信效度达标？ |
| `A[/"文字"/]` | 平行四边形 | 数据或样本的输入输出 |
| `A[["文字"]]` | 双边矩形 | 子流程（另有分图展开） |
| `A(("文字"))` | 圆形 | 汇合点，少用 |

### 箭头速查

| 写法 | 含义 |
|------|------|
| `A --> B` | 普通流向 |
| `A -.-> B` | 虚线：反馈、迭代、可选路径 |
| `A ==> B` | 粗线：关键路径 |
| `A -- "否" --> B` | 带文字的箭头（判断分支） |
| `A -->|"否"| B` | 同上，另一种写法 |
| `A --> B --> C` | 连写 |
| `A & B --> C` | 两个节点都指向 C |

---

## 3. 分阶段：subgraph

```
subgraph P1["第一阶段：问题提出"]
    direction TB
    A1["研究背景"] --> A2["科学问题"]
end
```

- 每个 `subgraph` 必须有一行单独的 `end`。
- 分组 ID（`P1`）同样只用英文字母和数字，标题写在引号里。

---

## 4. 配色：classDef + class

把下面五行放在图的末尾，再用 `class` 给节点分组上色：

```
classDef stage    fill:#E8F1FB,stroke:#2B6CB0,stroke-width:1.5px,color:#1A365D
classDef step     fill:#FFFFFF,stroke:#4A90D9,stroke-width:1px,color:#1A202C
classDef decision fill:#FFF4E5,stroke:#DD6B20,stroke-width:1.5px,color:#7B341E
classDef output   fill:#E6F4EA,stroke:#2F855A,stroke-width:1.5px,color:#1C4532
classDef loop     fill:#FFF8F0,stroke:#DD6B20,stroke-width:1px,stroke-dasharray:4 3,color:#7B341E

class A1,A2,A3 step
class D1 decision
class F1,F2 output
class P1,P2 stage
```

| 样式 | 用于 |
|------|------|
| stage（蓝底） | 阶段分组、起止节点 |
| step（白底蓝边） | 具体步骤 |
| decision（橙） | 判断菱形 |
| output（绿） | 成果：模型、工艺、论文 |
| loop（橙色虚线） | 优化、迭代节点 |

- `class` 里写的样式名必须有对应的 `classDef`，否则不会生效。
- 一个节点只放进一个 `class`，同时写两个时以后一个为准，容易看不出效果。
- 也可以在节点后面直接写 `:::output`，如 `F1["论文"]:::output`。

---

## 5. 规模

- 一张图 ≤ 30 个节点。放进 A4 页面后，字号要能看清。
- 内容多时拆成「总图 + 分图」：总图每个阶段一个节点，分图展开某一阶段。
- 细节（具体参数、表征手段）放括号或图注，不要全塞进节点。

---

## 6. 写完之后

```
roadmap.mjs check 路线图.mmd      # 有「要改」先改
roadmap.mjs render 路线图.mmd     # 得到 路线图.svg 和 3 倍 路线图.png
```

- Word 论文、开题报告：插入 SVG（Word 2016 及以上）或 PNG；
- PPT：插入 PNG，或加 `--transparent` 得到透明背景；
- 想手动拖拽调整：把 `.mmd` 内容导入 draw.io，见 `drawio_guide.md`。

---

## 7. 完整示例

完整的分阶段路线图见 `assets/example_roadmap.mmd`（钙钛矿太阳能电池界面修饰，五个阶段、两个判断、一个优化回路）。五类研究的骨架：

```
roadmap.mjs presets              # 列出：实验研究、调查研究、文献综述、计算研究、混合研究
roadmap.mjs presets 调查研究      # 输出骨架代码
```

骨架只是结构参考，节点文字必须换成用户自己的研究内容。
