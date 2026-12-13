---
name: zhiyan-academic-email
description: 撰写英文学术邮件：投稿 cover letter、询问审稿进度、回复编辑、会议注册、合作邀请、套磁信、推荐信请求等场景，用中文说明要点后生成正式得体的英文邮件，附写作要点和注意事项。也帮硕博生和导师沟通：按导师的风格（放养型、高压型、资源型、甩手型）写中文邮件、微信消息，约谈前列谈话要点（汇报坏消息、要经费、谈署名、请推荐信、拒绝额外的活、谈延毕），谈完给一条确认要点的消息。触发词包括给导师写邮件、给导师发微信、和导师谈、约导师谈话、谈话要点、汇报进度、谈署名、谈延毕、推迟答辩怎么跟导师说、拒绝导师派的活、学术邮件、投稿邮件、套磁信、英文邮件、给编辑写信、问审稿进度、写推荐信请求、会议注册邮件、cover letter、email to editor、follow-up email。
allowed-tools: Read, Write
---

## 触发词

学术邮件 / 投稿邮件 / 套磁信 / 英文邮件 / 给导师写邮件 / 给导师发微信 / 和导师谈 / 约导师谈话 / 谈话要点 / 汇报进度 / 谈署名 / 谈延毕 / 拒绝导师派的活 / 给编辑写信 / 问审稿进度 / 写推荐信请求 / 会议注册邮件 / 回复编辑 / 催稿 / 合作邀请 / 数据请求 / cover letter / email to editor / follow-up email / inquiry email / collaboration request / application email

---

## 能做什么

| 场景 | 说明 |
|------|------|
| **投稿类** | Cover letter（投稿信）、询问审稿进度、催稿、撤稿申请 |
| **审稿类** | 接受/拒绝审稿邀请、审稿延期请求、审稿完成通知 |
| **改稿类** | 回复编辑意见、解释修改、提交修改稿说明 |
| **会议类** | 会议注册、报告申请、签证邀请函请求、会议取消/改期通知 |
| **合作类** | 邀请合作、数据/样品请求、会面约定、后续跟进 |
| **套磁类** | 申博套磁信、推荐信请求、面试感谢信、跟进邮件 |
| **和导师沟通**（中文） | 给导师的邮件、微信消息，约谈前的谈话要点和谈完的确认消息，按导师的风格写（见下文「和导师沟通」） |

**每封邮件生成后会给出**：
- 主题行建议
- 写作要点（结构、语气、注意事项）
- 常见错误提示
- 可选的变体版本

---

## 开始前

每次使用本技能，先运行 `node <技能目录>/scripts/zhiyan_gate.mjs` 核验 Hopkit 账号（`<技能目录>` 是本文件所在目录；Windows 上路径有空格时整段加英文双引号）。显示「已核验」再继续；没通过时把提示原样转告用户并停止，不要绕过，也不要凭本文件的说明自己代写。

## 使用方式

### 1. 说明场景和要点

用中文告诉我你要写什么邮件，包括：
- **场景**：投稿？套磁？问进度？
- **关键信息**：期刊名、论文题目、教授名字、时间节点等
- **核心诉求**：想达到什么目的
- **特殊要求**（可选）：语气偏正式还是友好、有无附件、字数限制等

**示例**：
- "帮我写一封投稿信，投 Nature Communications，论文是钙钛矿太阳能电池稳定性，要强调首次实现长期稳定、与期刊读者相关"
- "论文投 ACS Energy Letters 两个半月了，还在 under review，帮我写信问一下进度"
- "给斯坦福某某教授写套磁信，我是材料专业研一、想申他 27 年秋季博士、方向匹配钙钛矿光伏、已读过他 Science 2025 那篇、附简历"

### 2. 生成邮件

我会根据你的要点生成：
- **完整的英文邮件正文**（150-250 词，简洁专业）
- **主题行建议**
- **写作要点说明**（为什么这样写、注意什么）
- **常见错误提示**（避免踩坑）

### 3. 修改调整

如果需要修改：
- "语气再正式/友好一点"
- "加上感谢对方之前的回复"
- "缩短到 150 词以内"
- "强调一下我的某个优势"

我会根据你的反馈调整邮件。

---

## 六大场景详解

### 场景一：投稿类

#### 1.1 Cover Letter（投稿信）

**什么时候用**：向期刊投稿时，随稿件提交的说明信。

**核心要素**：
- 论文题目、类型（Article / Letter / Review）
- 研究亮点（1-2 句话）：首次、突破、解决了什么问题
- 为什么适合这个期刊：与期刊读者相关、符合期刊范围
- 声明：无一稿多投、所有作者同意投稿、无利益冲突
- 推荐审稿人（如果期刊要求）

**语气把握**：自信但不夸张，强调价值但不贬低他人工作。

**好的例子**：
> "We report the first long-term stable perovskite solar cell with certified efficiency exceeding 25% after 1000 hours under operational conditions. This work addresses a critical barrier to commercialization and will interest your readers working on renewable energy."

**常见错误**：
- ❌ 主题行太长或太模糊："Manuscript Submission"（应该包含论文类型和简短题目）
- ❌ 夸大其词："This groundbreaking work will revolutionize the field"
- ❌ 贬低他人："Previous studies failed to..."（应该说"Previous studies have not yet addressed..."）
- ❌ 忘记声明无一稿多投和作者同意

#### 1.2 询问审稿进度

**什么时候用**：投稿后超过期刊正常审稿周期（通常 6-8 周），还在 under review 状态。

**核心要素**：
- 稿件号和题目
- 投稿日期
- 礼貌询问当前状态
- 表达理解（审稿需要时间）

**语气把握**：礼貌、耐心，不要显得急躁或抱怨。

**好的例子**：
> "I am writing to kindly inquire about the status of our manuscript (ID: ABC123) submitted on March 15, 2026. We understand that the review process requires time and appreciate the editors' and reviewers' efforts. If possible, could you provide an update on the current status? Thank you for your consideration."

**常见错误**：
- ❌ 语气过于急迫："We urgently need to know..."
- ❌ 抱怨："It has been too long..."
- ❌ 过早询问（投稿后 2-3 周就催）
- ❌ 忘记写稿件号

#### 1.3 催稿

**什么时候用**：审稿周期明显超过期刊正常时间（如 3-4 个月），或者有时间压力（如毕业、项目结题）。

**核心要素**：
- 稿件信息
- 上次联系的时间（如果有）
- 说明时间压力的原因（如果有）
- 询问是否可以撤稿改投（如果确实考虑）

**语气把握**：礼貌但坚定，说明合理的时间压力，不卑不亢。

**好的例子**：
> "I am following up on our manuscript (ID: ABC123) submitted on January 10, 2026. It has now been four months, and we have not yet received reviewers' comments. We understand the challenges in finding reviewers and greatly appreciate your efforts. However, as this work is part of my PhD dissertation with a defense scheduled in August, I would be grateful for an update or, if necessary, guidance on whether we should consider submitting elsewhere. Thank you for your understanding."

**常见错误**：
- ❌ 威胁语气："If we don't hear back soon, we will withdraw"
- ❌ 过度强调自己的压力而没有体谅编辑
- ❌ 没有给编辑台阶下（如"我们理解找审稿人很难"）

---

### 场景二：审稿类

#### 2.1 接受审稿邀请

**核心要素**：
- 感谢邀请
- 确认接受
- 说明预计完成时间（如果能更早完成可以提）

**好的例子**：
> "Thank you for inviting me to review the manuscript titled '...' for [Journal Name]. I am happy to accept this invitation. I will aim to complete the review by [date], or earlier if possible. Please let me know if you need any additional information."

#### 2.2 拒绝审稿邀请

**核心要素**：
- 感谢邀请
- 礼貌拒绝并说明原因（忙、利益冲突、不在专业领域）
- 推荐其他审稿人（可选但加分）

**好的例子**：
> "Thank you for the invitation to review the manuscript '...' for [Journal Name]. Unfortunately, I must decline due to my current workload and upcoming travel commitments. I recommend Dr. [Name] at [Institution], whose expertise in [specific area] would be well-suited for this manuscript. Thank you for your understanding."

#### 2.3 审稿延期请求

**核心要素**：
- 说明原因（简短）
- 请求延期到具体日期
- 表示歉意

**好的例子**：
> "I am writing regarding the manuscript (ID: ABC123) that I agreed to review by [original date]. Due to an unexpected urgent matter, I need to request an extension until [new date]. I apologize for any inconvenience this may cause and appreciate your understanding."

**常见错误**：
- ❌ 延期太久（超过 2 周）
- ❌ 不给具体日期
- ❌ 没有表示歉意

---

### 场景三：改稿类

#### 3.1 回复编辑意见、提交修改稿

**核心要素**：
- 感谢编辑和审稿人
- 说明已按意见修改
- 附上 response letter 和修改稿
- 说明修改的主要内容（简要）

**好的例子**：
> "Thank you for the opportunity to revise our manuscript (ID: ABC123) titled '...'. We have carefully addressed all comments from the reviewers and editor. The major revisions include: (1) additional experiments on [topic], (2) expanded discussion of [aspect], and (3) improved figures for clarity. A detailed point-by-point response is attached. We believe the manuscript is now significantly strengthened and hope it meets the standards for publication in [Journal Name]."

**常见错误**：
- ❌ 只说"我们改了"，不说改了什么
- ❌ 语气防御性："We disagree with Reviewer 2..."（应该在 response letter 里详细说明，这里保持积极）
- ❌ 没有感谢审稿人的意见

---

### 场景四：会议类

#### 4.1 会议注册

**核心要素**：
- 说明要注册的会议
- 询问注册流程或确认收到注册费
- 询问其他信息（如发票、签证邀请函）

**好的例子**：
> "I have registered for [Conference Name] (June 10-15, 2027) and completed the payment of [amount] via [payment method] on [date]. Could you please confirm receipt of my registration and provide information on obtaining an invitation letter for visa application? Thank you."

#### 4.2 签证邀请函请求

**核心要素**：
- 说明已注册
- 说明需要签证邀请函
- 提供个人信息（如护照号、地址）
- 询问何时能收到

**好的例子**：
> "I am writing to request an official invitation letter for visa application to attend [Conference Name] in [City, Country] from [dates]. I have completed registration (confirmation number: [number]) and paid the registration fee. My passport details are: [Name as on passport], Passport No.: [number], Nationality: [country]. Could you please send the invitation letter to my email address? I would appreciate receiving it by [date] to allow sufficient time for visa processing. Thank you for your assistance."

**常见错误**：
- ❌ 没有说明已注册
- ❌ 没有提供必要的个人信息
- ❌ 请求时间太晚（签证处理需要时间）

#### 4.3 报告申请

**核心要素**：
- 说明想申请 oral presentation 或 poster
- 简要介绍研究（1-2 句）
- 说明为什么适合这个会议
- 询问提交摘要的流程

**好的例子**：
> "I am interested in presenting our recent work on [topic] at [Conference Name]. Our study reports [key finding], which aligns well with the conference theme of [theme]. I would like to apply for an oral presentation. Could you please provide guidance on the abstract submission process and deadline? Thank you."

---

### 场景五：合作类

#### 5.1 邀请合作

**核心要素**：
- 自我介绍（简短）
- 说明为什么联系对方（读过对方的工作、方向互补）
- 提出合作想法（具体）
- 询问对方是否有兴趣

**语气把握**：真诚、具体、尊重对方的时间。

**好的例子**：
> "My name is [Name], a PhD student at [Institution] working on [topic]. I recently read your paper in [Journal] on [specific topic] and was impressed by [specific aspect]. I am writing to explore the possibility of collaboration. Our lab has expertise in [your expertise], which could complement your work on [their expertise]. Specifically, I am interested in [specific collaboration idea]. Would you be open to discussing this further? I would be happy to share more details about our ongoing work. Thank you for considering this, and I look forward to hearing from you."

**常见错误**：
- ❌ 群发痕迹明显（没有提对方具体工作）
- ❌ 太泛泛："I think we could collaborate"（应该提出具体想法）
- ❌ 要求太多（"希望能用你的设备、数据、经费..."）
- ❌ 没有说明自己能贡献什么

#### 5.2 数据/样品请求

**核心要素**：
- 说明为什么需要（用于什么研究）
- 具体请求什么数据/样品
- 说明如何致谢（authorship / acknowledgment）
- 尊重对方的决定

**好的例子**：
> "I am currently working on [research topic] and would like to request access to [specific data/samples] from your study published in [Journal, Year]. These data would allow us to [specific purpose]. We would be happy to acknowledge your contribution in our publication and discuss authorship if the contribution is substantial. Of course, we fully respect your decision and any conditions you may have. Thank you for considering this request."

**常见错误**：
- ❌ 没有说明用途
- ❌ 没有提如何致谢
- ❌ 语气像"理所当然应该给我"

#### 5.3 会面约定

**核心要素**：
- 说明想见面的目的
- 提出时间地点的建议（给几个选项）
- 表示灵活（"如果这些时间都不方便，请告诉我您的可行时间"）

**好的例子**：
> "I will be attending [Conference Name] in [City] from [dates] and would love to meet with you to discuss [topic]. Would you be available for a brief meeting? I am flexible and can adjust to your schedule. Possible times for me are [time 1] or [time 2] on [date], but I am happy to work around your availability. Please let me know what works best for you. Looking forward to meeting you."

---

### 场景六：套磁类

#### 6.1 申博套磁信

**核心要素**：
- 简短自我介绍（背景、现在在哪）
- 说明为什么对对方的研究感兴趣（具体到某篇论文、某个方向）
- 说明自己的相关经验和技能
- 说明申请计划（哪一年入学）
- 询问是否招生、是否可以进一步沟通
- 附简历

**语气把握**：真诚、谦虚但展现实力、具体而非泛泛。

**好的例子**：
> Subject: Prospective PhD Applicant - Perovskite Solar Cells
>
> Dear Professor [Name],
>
> My name is [Your Name], and I am a first-year master's student in Materials Science at [Your University]. I am writing to express my strong interest in pursuing PhD studies in your group starting in Fall 2027.
>
> I have been following your work on [specific topic], particularly your recent Science paper (2025) on [specific finding]. Your approach to [specific method] is highly innovative, and it aligns closely with my research interests in [your interest]. During my undergraduate and master's studies, I have gained hands-on experience in [your skills], including [specific techniques]. I have also co-authored one paper (first author) on [your topic], which is currently under review at [Journal].
>
> I am very excited about the possibility of contributing to your research on [specific project or direction]. I have attached my CV for your review. If you are accepting PhD students for Fall 2027, I would greatly appreciate the opportunity to discuss my background and potential fit with your group.
>
> Thank you for your time and consideration. I look forward to hearing from you.
>
> Best regards,
> [Your Full Name]
> [Your Email]
> [Your Institution]

**常见错误**：
- ❌ 群发痕迹："Dear Professor"没有具体名字
- ❌ 没有提对方的具体工作（"I am interested in your research"太泛）
- ❌ 过度谦虚或过度自信
- ❌ 太长（超过 250 词）
- ❌ 没有附简历
- ❌ 忘记写自己申请哪一年入学

#### 6.2 推荐信请求

**核心要素**：
- 说明申请什么项目
- 说明为什么请对方写（你们的关系、对方了解你的什么方面）
- 说明截止日期，给对方足够时间（至少 3-4 周）
- 提供材料（简历、申请材料、项目信息）
- 表示感谢和理解（对方可以拒绝）

**好的例子**：
> Subject: Request for Letter of Recommendation
>
> Dear Professor [Name],
>
> I hope this email finds you well. I am writing to ask if you would be willing to write a letter of recommendation for my PhD application to [University/Program].
>
> I have been working in your lab for the past two years on [project], and you have supervised my [thesis/research]. I believe you are well-positioned to speak to my research abilities, particularly in [specific skills or qualities]. The application deadline is [date], and the letter would need to be submitted by [date] (approximately [X weeks] from now).
>
> I have attached my CV, a draft of my statement of purpose, and information about the program. If you need any additional materials or information, please let me know. I completely understand if your schedule does not allow you to write this letter, and I would appreciate your letting me know as soon as possible so I can make other arrangements.
>
> Thank you very much for considering this request. I truly appreciate your mentorship and support.
>
> Best regards,
> [Your Name]

**常见错误**：
- ❌ 时间太紧（"下周就要交了"）
- ❌ 没有说明你们的关系（对方可能带很多学生，需要提醒）
- ❌ 没有提供材料
- ❌ 没有给对方拒绝的余地
- ❌ 忘记说明截止日期

#### 6.3 面试感谢信

**核心要素**：
- 感谢对方的时间
- 提到面试中讨论的具体内容（显示你认真听了）
- 重申你的兴趣
- 简短（不要长篇大论）

**好的例子**：
> Subject: Thank You - Interview on [Date]
>
> Dear Professor [Name],
>
> Thank you for taking the time to speak with me on [date] about the PhD position in your group. I greatly enjoyed our discussion about [specific topic you discussed], and I am even more excited about the possibility of working on [specific project].
>
> Your insights on [specific point] were particularly valuable, and I appreciate your sharing your vision for [future direction]. I remain very interested in joining your group and contributing to [specific aspect].
>
> Please let me know if you need any additional information from me. Thank you again for your time and consideration.
>
> Best regards,
> [Your Name]

**常见错误**：
- ❌ 发得太晚（应该在面试后 24 小时内发）
- ❌ 太泛泛（没有提具体讨论的内容）
- ❌ 太长（不应该超过 100 词）

#### 6.4 跟进邮件

**什么时候用**：套磁信或申请后一段时间没有回复（2-3 周）。

**核心要素**：
- 礼貌提醒之前的邮件
- 表示理解对方很忙
- 简短重申兴趣
- 询问是否需要更多信息

**好的例子**：
> Subject: Following Up - PhD Application Inquiry
>
> Dear Professor [Name],
>
> I hope this email finds you well. I am writing to follow up on my email from [date] regarding PhD opportunities in your group for Fall 2027.
>
> I understand you have a busy schedule, and I do not wish to be intrusive. However, I remain very interested in your research on [topic] and would greatly appreciate any update you could provide. If you need any additional information or materials from me, please let me know.
>
> Thank you for your time and consideration.
>
> Best regards,
> [Your Name]

**常见错误**：
- ❌ 跟进太频繁（不要一周一封）
- ❌ 语气急躁或抱怨
- ❌ 没有提之前的邮件发送日期

---

## 和导师沟通（中文邮件、微信、谈话要点）

用户要给自己的导师（或同门、师兄师姐）写中文邮件、微信消息，或者约谈前想列好要说的话时，先读 `references/导师沟通.md`，照里面的做法：先一次问清和谁谈（四类导师选一个）、谈什么、背景、想要的结果和底线；再按用户要的写谈话要点、中文邮件或微信消息。

- 下面「写作通用原则」「常见错误汇总」是给英文邮件的，这一类不套用，用 `导师沟通.md` 里的写法。
- 用户没说的事实一律不编，写成「【这里填……】」；学校的规定不知道就说以研究生院的规定为准。
- 涉及骚扰、霸凌、造假、署名交易、克扣劳务费的，照 `导师沟通.md`「七、碰到这些情况」说正式渠道；流露想轻生的，只回那一句求助的话。
- 想让 AI 扮演导师来回对练的，告诉用户网页版 AI 工作台「找人聊聊 → 沟通演练」可以练。

---

## 写作通用原则

### 主题行（Subject Line）

**好的主题行**：
- 简洁（不超过 10 个词）
- 包含关键词（让收件人一眼看出是什么事）
- 具体（不要太泛）

**示例**：
- ✅ "Manuscript Submission - Article on Perovskite Stability"
- ✅ "Inquiry on Review Status - Manuscript ID ABC123"
- ✅ "PhD Application Inquiry - Fall 2027 - Perovskite Solar Cells"
- ❌ "Question"
- ❌ "Hello"
- ❌ "Manuscript Submission to Your Journal Regarding Our Recent Work on..."

### 开头（Greeting）

**学术邮件标准**：
- Dear Professor [Last Name], （最常用）
- Dear Dr. [Last Name], （对方有博士学位）
- Dear Editor, （不知道编辑名字时）
- Dear [First Name], （对方之前用名字签名，且你们有一定交流）

**不推荐**：
- ❌ Hi / Hello （太随意，除非对方先这样用）
- ❌ Dear Sir/Madam （太老式）
- ❌ To Whom It May Concern （太正式，显得群发）

### 正文结构

**标准三段式**：
1. **开头段**（1-2 句）：说明写信目的
   - "I am writing to..."
   - "I hope this email finds you well. I am writing to..."

2. **主体段**（2-4 句）：展开说明
   - 投稿：研究亮点、为什么适合期刊
   - 套磁：自己的背景和兴趣、为什么对对方的研究感兴趣
   - 询问：具体问题、相关信息

3. **结尾段**（1-2 句）：请求和感谢
   - "I would appreciate..."
   - "Thank you for your time and consideration."
   - "I look forward to hearing from you."

### 结尾（Closing）

**学术邮件标准**：
- Best regards, （最常用，正式但友好）
- Sincerely, （正式）
- Best wishes, （稍微友好一些）
- Thank you, （强调感谢）

**署名**：
- [Your Full Name]
- [Your Title/Position] （如 PhD Student, Postdoc）
- [Your Institution]
- [Your Email]

### 语气把握

| 目的 | 语气 | 示例 |
|------|------|------|
| 投稿 | 自信但不夸张 | "We report..." / "This work addresses..." |
| 询问进度 | 礼貌耐心 | "I am writing to kindly inquire..." / "We understand that..." |
| 催稿 | 礼貌但坚定 | "I would be grateful for an update..." / "Due to [reason], I..." |
| 套磁 | 真诚具体 | "I was impressed by..." / "I am very interested in..." |
| 请求 | 尊重对方 | "Would you be willing to..." / "I would appreciate..." |
| 拒绝 | 委婉解释 | "Unfortunately, I must decline..." / "Thank you, but..." |

### 常见表达

| 场景 | 推荐表达 | 避免表达 |
|------|----------|----------|
| 说明亮点 | "This work is the first to..." / "We demonstrate that..." | "This groundbreaking work will revolutionize..." |
| 承认局限 | "A limitation of this study is..." / "Future work will address..." | "We admit that our work is incomplete..." |
| 不同意审稿人 | "We respectfully disagree..." / "With all due respect, we believe..." | "The reviewer is wrong..." / "Clearly, the reviewer misunderstood..." |
| 请求 | "Would you be willing to..." / "Could you please..." | "I need you to..." / "You should..." |
| 表示理解 | "We understand that..." / "We appreciate that..." | "I know you are busy, but..." |
| 跟进 | "I am writing to follow up on..." | "I still haven't heard from you..." |

---

## 常见错误汇总

### 格式和结构

| 错误 | 说明 | 改正 |
|------|------|------|
| 主题行太长或太模糊 | "Submission"、"Question about manuscript" | "Manuscript Submission - Article on [Topic]"、"Inquiry on Review Status - MS ID ABC123" |
| 忘记写主题行 | 看起来不专业 | 永远写清楚的主题行 |
| 正文太长 | 超过 300 词，对方没时间读完 | 控制在 150-250 词，分段清晰 |
| 没有分段 | 一大段文字，难以阅读 | 3-4 段，每段 2-4 句 |
| 忘记附件 | 提到"附上简历"但没有附 | 发送前检查附件 |

### 语气和表达

| 错误 | 说明 | 改正 |
|------|------|------|
| 过于急迫 | "We urgently need..." / "Please reply ASAP" | "We would appreciate..." / "At your convenience" |
| 抱怨语气 | "It has been too long..." / "Why haven't you..." | "We understand that... Could you please provide an update?" |
| 过度谦虚 | "I am just a student..." / "My work may not be good enough..." | 自信但谦虚："I have gained experience in..." |
| 过度自信 | "My groundbreaking work..." / "I am the best candidate..." | "Our work demonstrates..." / "I believe I am a strong fit..." |
| 命令语气 | "You should..." / "You must..." | "Could you please..." / "Would it be possible to..." |

### 内容和信息

| 错误 | 说明 | 改正 |
|------|------|------|
| 群发痕迹 | 套磁信没有提对方具体工作 | 提到对方某篇论文或研究方向 |
| 太泛泛 | "I am interested in your research" | "I was particularly impressed by your Science 2025 paper on..." |
| 信息不全 | 忘记写稿件号、投稿日期 | 检查是否提供所有必要信息 |
| 时间太紧 | 推荐信"下周就要"、签证邀请函"后天要" | 至少提前 3-4 周请求 |
| 没有给对方台阶 | 套磁、请求合作，没有说"如果您不方便也没关系" | "I understand if your schedule does not allow..." |

### 套磁类特有错误

| 错误 | 说明 | 改正 |
|------|------|------|
| 没有附简历 | 提到"我有经验"但不附材料 | 附上简历 |
| 忘记说申请哪一年 | 对方不知道是明年还是后年 | "Fall 2027" |
| 只说自己的需求 | "我想读博"，不说能贡献什么 | "I have experience in... which could contribute to..." |
| 太长 | 超过 300 词的套磁信 | 控制在 200-250 词 |
| 群发多个教授 | 每封都一样 | 每封都个性化 |

---

## 使用前提

- **无需额外软件**：直接在 AI 助手里对话即可
- **适用场景**：所有英文学术邮件；给导师的中文邮件、微信和谈话要点
- **语言**：中文输入要点，英文邮件输出；和导师沟通的那一类输出中文
- **保密性**：邮件内容会发送给你使用的模型服务，请自行判断是否适合处理敏感信息

---

## 示例对话

### 示例 1：投稿 cover letter

**你说**：
"帮我写一封投稿信，投 Nature Energy，论文是 'High-efficiency perovskite solar cells with improved stability through interface engineering'，亮点是效率 26.1%、稳定性超过 2000 小时、首次把某种材料用在界面层。"

**我生成**：
```
Subject: Article Submission - High-efficiency Perovskite Solar Cells

Dear Editor,

We are pleased to submit our manuscript entitled "High-efficiency perovskite solar cells with improved stability through interface engineering" for consideration as an Article in Nature Energy.

We report perovskite solar cells with a certified efficiency of 26.1% and operational stability exceeding 2000 hours under standard conditions. This work introduces [material name] as an interfacial layer for the first time, effectively addressing the long-standing stability challenge that has hindered commercialization. Our findings demonstrate a practical pathway toward durable and high-performance perovskite photovoltaics, which we believe will be of significant interest to the renewable energy community and your readership.

All authors have approved the manuscript for submission. This work has not been published previously and is not under consideration elsewhere. We have no conflicts of interest to declare. We suggest the following potential reviewers: [names if required].

Thank you for your consideration. We look forward to your response.

Sincerely,
[Your Full Name]
[Your Institution]
```

**写作要点**：
- 主题行简洁：Article Submission + 论文简短题目或主题
- 开头直接说明投稿
- 第二段说亮点：数字、首次、解决什么问题、为什么重要
- 强调"of significant interest"与期刊读者相关
- 第三段声明：无一稿多投、作者同意、无利益冲突
- 语气自信但不夸张：用"demonstrate"、"practical pathway"，不用"revolutionary"
- 长度约 150 词

**常见错误提示**：
- ❌ 不要写"This groundbreaking work will change the field"
- ❌ 不要贬低他人："Previous studies failed..."
- ❌ 不要忘记声明无一稿多投

---

### 示例 2：套磁信

**你说**：
"给 MIT 的 Prof. John Smith 写套磁信，我现在是清华材料研一，想申他 27 年秋季博士。他是做钙钛矿光电的，我读过他 2025 年 Science 那篇关于钙钛矿发光的。我本科做过钙钛矿太阳能电池，有一篇一作文章在 ACS Energy Letters 审稿中，会 XRD、SEM、光谱测试。附简历。"

**我生成**：
```
Subject: Prospective PhD Applicant - Perovskite Optoelectronics (Fall 2027)

Dear Professor Smith,

My name is [Your Name], and I am a first-year master's student in Materials Science at Tsinghua University. I am writing to express my strong interest in pursuing PhD studies in your group starting in Fall 2027.

I have been following your research on perovskite optoelectronics, particularly your recent Science paper (2025) on efficient perovskite light-emitting diodes. Your approach to interface engineering for suppressing non-radiative recombination is highly innovative and aligns closely with my research interests. During my undergraduate studies, I worked on perovskite solar cells and gained hands-on experience in material synthesis, XRD, SEM, and optical spectroscopy. I have also co-authored a first-author paper on perovskite stability, currently under review at ACS Energy Letters.

I am very excited about the possibility of contributing to your work on perovskite optoelectronics, particularly in extending device stability and efficiency. I have attached my CV for your review. If you are accepting PhD students for Fall 2027, I would greatly appreciate the opportunity to discuss my background and potential fit with your group.

Thank you for your time and consideration. I look forward to hearing from you.

Best regards,
[Your Full Name]
[Your Email]
Tsinghua University
```

**写作要点**：
- 主题行包含：目的（PhD申请）+ 方向 + 入学时间
- 第一段：自我介绍（哪里的学生）+ 申请目标（哪一年）
- 第二段：
  - 提到对方具体工作（Science 2025）
  - 说明为什么对这个方向感兴趣
  - 说明自己的相关经验（具体技能）
  - 提到自己的论文
- 第三段：表达兴趣 + 询问是否招生 + 提到附了简历
- 语气真诚、具体、谦虚但展现实力
- 长度约 200 词

**常见错误提示**：
- ❌ 不要群发："Dear Professor"（要写具体名字）
- ❌ 不要泛泛："I am interested in your research"（要提具体论文）
- ❌ 不要太长（超过 250 词）
- ❌ 不要忘记说申请哪一年
- ❌ 不要忘记附简历

---

### 示例 3：询问审稿进度

**你说**：
"论文投 Energy & Environmental Science 三个月了，状态还是 under review，稿件号 EE-2026-00123，3 月 10 号投的，帮我问一下进度。"

**我生成**：
```
Subject: Inquiry on Review Status - Manuscript EE-2026-00123

Dear Editor,

I am writing to kindly inquire about the status of our manuscript entitled "[Your Title]" (Manuscript ID: EE-2026-00123), which was submitted to Energy & Environmental Science on March 10, 2026.

We understand that the review process requires time, and we greatly appreciate the efforts of the editors and reviewers. However, as it has now been three months and the status remains "under review," we would be grateful if you could provide an update on the current status or an estimated timeline for a decision.

Thank you very much for your time and consideration. We look forward to hearing from you.

Best regards,
[Your Full Name]
[Your Institution]
```

**写作要点**：
- 主题行：Inquiry + 稿件号
- 第一段：说明稿件信息（题目、稿件号、投稿日期）
- 第二段：
  - 先表示理解（"review requires time"）
  - 再说明已经多久了
  - 礼貌询问（"would be grateful"）
- 语气礼貌、耐心，不急躁
- 长度约 80-100 词（这类邮件可以短一些）

**常见错误提示**：
- ❌ 不要语气急躁："We urgently need..."
- ❌ 不要抱怨："It has been too long..."
- ❌ 不要忘记写稿件号和投稿日期
- ❌ 不要过早询问（投稿后 2-3 周就催）

---

## 技能限制

**本技能不能做**：
- 翻译整篇论文（请用其他翻译工具）
- 查找期刊编辑或教授的邮箱（请自行在期刊网站或学校网站查找）
- 代替你发送邮件（生成后请自行检查、修改并发送）
- 保证邮件一定成功（写得好只是第一步，对方是否回复取决于很多因素）

**使用建议**：
- 生成邮件后，一定要自己检查：人名、日期、数字、附件
- 根据你和对方的关系、沟通习惯，适当调整语气
- 第一次给某人写信，偏正式；已经有过交流，可以稍微友好
- 重要邮件（如套磁、推荐信请求）建议请导师或同学再看一遍

---

## 更新记录

- **v1.0**（2026-10）：初始版本，支持六大场景，附模板库和详细说明
- **v1.1**（2026-11）：加上和导师沟通：按导师风格写中文邮件、微信消息和谈话要点
