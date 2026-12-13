# 教学内容文件格式（教学内容.json）

一个 JSON 文件，写了哪部分就生成哪部分：`syllabus` → 教学大纲，`lessons` → 每讲的教案和课件，`exercises` → 习题和答案解析。完整样例见 `assets/example_spec.json`。

**JSON 注意**：字符串用英文双引号；最后一项后面不加逗号；公式里的反斜杠写两个（`"$\\frac{1}{2}$"`）；换行写 `\n`。

---

## 最外层

| 字段 | 必填 | 说明 |
|------|------|------|
| `course` | ✓ | 课程名称 |
| `teacher` | | 授课教师，出现在封面、页脚、教案 |
| `school` | | 学校 / 学院 |
| `audience` | | 授课对象，如「理工科一年级本科生」 |
| `semester` | | 学期，如「2026—2027 学年第一学期」 |
| `lesson_minutes` | | 每节课分钟数，默认 45 |
| `theme` | | 课件配色：`蓝`（默认）`绿` `紫` `红` |
| `syllabus` | | 教学大纲，见下 |
| `lessons` | | 各讲，见下 |
| `exercises` | | 习题，见下 |

---

## syllabus（教学大纲）

| 字段 | 说明 |
|------|------|
| `code` `credits` `type` `prereq` | 课程代码、学分、课程性质、先修课程 |
| `hours` | 总学时，如 `64`；或 `{"total": 64, "理论": 48, "实验": 16}` |
| `description` | 课程简介（多段用列表或 `\n`） |
| `objectives` | 课程目标：`[{"id": "CO1", "text": "……", "supports": "毕业要求 1.1"}]`，`supports` 可不写 |
| `schedule` | 教学安排，每行 `{"week": "1–2", "topic": "质点运动学", "content": ["……"], "hours": 8, "objectives": ["CO1"], "method": "讲授"}`。`week`、`method` 可不写 |
| `assessment` | 考核方式，每项 `{"item": "期末考试", "weight": 70, "content": "……", "objectives": ["CO1", "CO2"]}` |
| `textbooks` | 教材与参考资料，列表 |
| `sections` | 其他章节：`[{"title": "实验教学要求", "text": "……"}]` |

核对：`schedule` 的学时加起来 = `hours`；`assessment` 的 weight 加起来 = 100；每个课程目标既有教学内容又有考核项。

---

## lessons（每一讲）

| 字段 | 必填 | 说明 |
|------|------|------|
| `id` | | 默认 L1、L2…… 习题用它指明属于哪一讲 |
| `title` | ✓ | 这一讲的题目 |
| `periods` | ✓ | 几节课（学时） |
| `type` | | 课型，默认「新授课」；还可写习题课、复习课、实验课 |
| `analysis` | | 学情分析 |
| `objectives` | ✓ | 教学目标：`[{"id": "O1", "text": "能……"}]`，也可以直接写一句话（自动编号 O1、O2……） |
| `key_points` / `difficult_points` | | 教学重点 / 难点，列表 |
| `methods` / `resources` | | 教学方法 / 教学资源，列表。课件会自动加进教学资源 |
| `process` | ✓ | 教学环节，见下 |
| `homework` | | 作业，列表。写习题编号（如 `"E4"`）会自动显示成「习题 E4」，课件小结页会带上题目开头 |
| `board` | | 板书设计，每行一条 |
| `reflection` | | 教学反思，一般空着，教案里留空白让老师课后写 |

### process（教学环节）

```json
{"stage": "例题精讲", "minutes": 28, "objectives": ["O2", "O3"],
 "teacher": "教师活动", "students": "学生活动", "design": "设计意图（可不写）",
 "slides": [ …这个环节用的课件页… ]}
```

核对：所有环节 `minutes` 加起来 = `periods` × `lesson_minutes`；每条教学目标至少有一个环节标了它。

教案里「课件」一栏会自动写出这个环节对应课件的第几页。

---

## slides（课件页）

每页都可以写：

| 字段 | 说明 |
|------|------|
| `type` | 页面类型，见下表 |
| `title` | 页标题，一行写完（20 字以内） |
| `key` | 页顶的一句话要点（板书要点），30 字以内，可不写 |
| `notes` | 讲稿，写进这一页的备注。可以是一段或列表 |

封面自动生成，不用写。

| type | 用途 | 专有字段 |
|------|------|----------|
| `objectives` | 本节目标 | `points` 可不写，默认用这一讲的 objectives |
| `bullets` | 要点 | `points`：列表，每条一句；要二级要点写成 `{"text": "……", "sub": ["……"]}`；整条是 `$$...$$` 的显示成公式图片。`numbered: true` 改成 1. 2. 3. 编号。`image`、`caption`：右边放一张图 |
| `formula` | 重要公式 | `formula`：一个或几个公式（每个写成 `"$$...$$"`）；`where`：式中各符号的含义；`points`：补充说明 |
| `example` | 例题 | `problem`：题目；`figure`：题图；`steps`：解题步骤（列表，整条 `$$...$$` 显示成公式图片）；`answer`：答案；`check`：复算算式；`reveal: true`：出题、解答分两页 |
| `exercise` | 课堂练习 | `exercises`：习题编号列表，如 `["E1", "E2"]`，一页 1～2 道；默认后面跟一页答案，`reveal: false` 不出答案页；`tip`：提示 |
| `table` | 表格 | `columns`：表头；`rows`：每行一个列表；`first_bold: true` 第一列加粗；`points`：表下说明 |
| `image` | 图片 | `image`：图片文件名；`caption`：图题；`points`：右侧说明（3 条以内） |
| `two_column` | 左右对比 | `left`、`right`：各写 `{"title": "……", "points": [...]}` |
| `section` | 章节过渡页 | `title`、`subtitle`；序号自动编，也可以写 `no` |
| `summary` | 课堂小结 | `points`：小结要点（自动编号）。默认带上这一讲的 `homework`；`homework: false` 不带，或单独写一个列表 |

文字里可以用 `**加粗**`；【待补充：……】会标红（课件）或黄色高亮（Word），提醒老师补。

---

## exercises（习题）

```json
{"id": "E4", "type": "计算", "score": 10, "difficulty": "中", "objectives": ["O2", "O3"],
 "stem": "题干", "answer": "$s = 5.0\\,\\mathrm{m}$",
 "solution": "解题过程，可多行\n$$v_0^2 = 2as$$",
 "check": "10**2/(2*10*(0.6+0.5*0.8))"}
```

| 字段 | 说明 |
|------|------|
| `id` | 题号，如 E1、E2，课件和作业用它引用 |
| `type` | 选择（单选）、多选、判断、填空、简答、计算、证明、分析、综合、论述、实验、编程 |
| `stem` | 题干。填空题用 `____`（至少三个下划线）表示空 |
| `options` | 选择题选项，只写内容，不写「A.」 |
| `answer` | 选择题写字母（多选写 `BD`）；判断题写「对 / 错」；填空题按空的顺序写成列表 `["9.8", "竖直向下"]` |
| `solution` | 解析 / 解题过程。计算、证明题一定要写 |
| `check` | 复算算式（见下）。可写一个或几个：`["算式1", "算式2"]` |
| `objectives` | 检验哪条教学目标，如 `["O2"]`；有好几讲时写 `"L2.O1"` 或另写 `lesson` |
| `lesson` | 属于哪一讲（只有一讲时不用写） |
| `score` / `difficulty` | 分值 / 难度（易、中、难）。分值要么都写，要么都不写 |
| `figure` | 题图文件名 |

生成两份：`习题.docx`（按题型分组、编号、注明分值，计算题留答题空白）和 `习题_答案与解析.docx`（每题后附答案、解析、难度、对应目标，最后附题目与教学目标对应表）。

### check（复算算式）

只写**纯数字算式**，程序算出结果，再到 `answer`（例题看 `answer` 和 `steps`）里找有没有这个数，按答案写出来的小数位数比较：答案写 3.20，算出 3.2026 算对；算出 3.25 就报「答案算错了」。

可以用：`+ - * / ** ^`、括号、`pi`、`e`，以及 `sin cos tan asin acos atan sqrt log（自然对数） log10 exp radians degrees abs round`。**三角函数用弧度**，角度要写 `sin(radians(30))`。

例：`9.8*(sin(radians(30))-0.2*cos(radians(30)))` → 3.2026。

---

## 公式写法

| 写法 | 显示 |
|------|------|
| `$...$` 夹在文字中间 | 行内公式，变成可编辑文字（变量斜体、上下标） |
| 整条只有 `$$...$$` | 单独一行的公式，变成高清图片，居中 |

常用写法（JSON 里每个 `\` 写成 `\\`）：

| 要显示 | 写法 |
|--------|------|
| 上标、下标 | `x^{2}` `v_{0}` `a_{x}^{2}` |
| 分数 | `\frac{a}{b}`（行内显示成 a/b） |
| 根号 | `\sqrt{x}` `\sqrt[3]{x}` |
| 希腊字母 | `\alpha \beta \theta \mu \omega \Delta \Omega` |
| 矢量 | `\vec{F}`（行内按教材习惯印成黑体） |
| 单位、正体 | `\mathrm{m/s^2}`，数和单位之间加 `\,`：`9.8\,\mathrm{m/s^2}` |
| 度 | `30^\circ` |
| 函数 | `\sin\theta` `\cos` `\ln` `\lim` `\max` |
| 运算符 | `\times \cdot \pm \approx \neq \leq \geq \to \infty \propto` |
| 微分、偏导 | `\mathrm{d}t` `\partial` |
| 求和、积分 | `\sum_{i=1}^{n}` `\int_{0}^{t}`（复杂的写成单独一行） |
| 公式里的中文 | 行内可以写 `\text{合}`；单独一行的公式里不要写中文，放到公式外面说明 |

**不支持**：`\begin{...}` 环境（cases、align、matrix）和 `\\` 换行。多行推导拆成几条，每条一个 `$$...$$`；方程组写成两条并列的公式。

公式写错时核对会报「公式写法」，有 ✗ 不会生成文件。
