---
name: zhiyan-wechat-publish
description: 公众号发布：把写好的文章推到微信公众号草稿箱，确认后用官方接口发布。需要公众号的 AppID 和 AppSecret（后台「设置与开发 → 基本配置」），第一次要把当前出口 IP 加进白名单；认证的订阅号、服务号都能用。程序读内容包（一稿多发产出的 platforms/wechat.md / wechat.html）或任意 Markdown、HTML，自动找封面和正文图、上传换成微信地址、组装草稿；推之前核对标题 64 字、摘要 120 字、作者 8 字、正文 2 万字、图片 1MB、外链、【待补充】。默认只建草稿；发布（freepublish，不占群发次数、粉丝不收到推送）必须本人确认；群发一律不做。报 40164 时给出当前出口 IP 和白名单设置步骤。触发词包括 发公众号、推到公众号草稿箱、公众号发布、发布到公众号、自动发公众号、公众号草稿、草稿箱。
allowed-tools: Bash, Read, Write
---

## 触发词

发公众号 / 推到公众号草稿箱 / 公众号发布 / 发布到公众号 / 自动发公众号 / 公众号草稿 / 草稿箱 / 把这篇文章发出去

**不触发**：只是把文章改成公众号版本、排版成网页，用 zhiyan-multi-platform；发之前查个人信息、广告法，用 zhiyan-publish-check；做封面图用 zhiyan-cover-card；写稿用 zhiyan-style-writer。

---

## 开始前

每次使用本技能，先运行 `node <技能目录>/scripts/zhiyan_gate.mjs` 核验 Hopkit 账号（`<技能目录>` 是本文件所在目录；Windows 上路径有空格时整段加英文双引号）。显示「已核验」再继续；没通过时把提示原样转告用户并停止，不要绕过，也不要凭本文件的说明自己代写。

---

## 能做什么

| 功能 | 说明 |
|------|------|
| 检查 | 只在本机跑：标题、摘要、作者长度，正文 2 万字，图片 1MB，外链，`【待补充】`，脚本标签，封面在不在。不联网、不花钱 |
| 推草稿 | 自动找封面、上传正文图换成微信地址、传封面拿 media_id、组装文章、`draft/add` 进草稿箱。同一篇推过会提醒，不重复建 |
| 更新草稿 | `--update` 覆盖已经建过的草稿（后台改过的封面、原创设置会被冲掉，只在没改过时用） |
| 发布 | `freepublish/submit`：文章出现在公众号主页和发文历史，**粉丝不会收到推送**，不占群发次数。必须加 `--yes` |
| 查状态 | 发布后 `freepublish/get` 轮询：成功 / 发布中 / 原创声明失败 / 审核不通过 / 已撤回 |
| 多账号 | 一台机器可以存多个号，`--account` 指定；凭据分文件存 |
| 报错翻译 | 40164 给出口 IP 和白名单步骤；48001 说明需要认证；45002/45003/45004 告诉超了什么 |

**不做**：不群发（`message/mass/*` 一个都不调）；不模拟登录后台、不点按钮、不填 Cookie；不声明原创（接口没开放，只能后台手勾）；不生成封面和排版（先用 zhiyan-cover-card、zhiyan-multi-platform）。

---

## 第一次用：三件事

1. **拿 AppID 和 AppSecret**：mp.weixin.qq.com → 左侧「设置与开发」→「基本配置」。AppSecret 只显示一次，重置会让旧的立刻失效。
2. **加 IP 白名单**：同一页「IP 白名单」→ 修改，把**发起请求那台机器**的出口 IP 加进去（最多 20 个，不支持网段和通配符）。
   - 在创作台里用：加服务器的出口 IP，加一次就行。
   - 自己电脑上用：家宽 IP 会变，变了就报 40164，按提示加新 IP 即可。
   - 不知道 IP 多少：运行 `ip` 子命令，它直接把当前出口 IP 打出来。
3. **账号要认证**：草稿箱和发布接口只对认证的订阅号、服务号开放。个人认证号、企业号都可以（已实测）。

---

## 命令位置

下文命令里的 `<技能目录>` 请替换为实际路径（就是本 SKILL.md 所在的文件夹）：

- macOS / Linux：`~/.codex/skills/zhiyan-wechat-publish`（Claude Code 是 `~/.claude/skills/zhiyan-wechat-publish`，WorkBuddy 是 `~/.workbuddy/skills/zhiyan-wechat-publish`，DeepSeek Harness 是 `~/.dsh/skills/zhiyan-wechat-publish`）
- Windows：`%USERPROFILE%\.codex\skills\zhiyan-wechat-publish`；Claude Code 是 `%USERPROFILE%\.claude\skills\zhiyan-wechat-publish`

下文用 `WP` 代表这一长串（实际执行时请写全）：

```
node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt <技能目录>/scripts/wechat_publish.py
```

创作台里不用管路径，直接说「把这篇推到公众号草稿箱」。

---

## 怎么用

### 1. 配一次账号

```
WP config --account 我的号 --appid wx1234… --secret 填在配置里 --author 你的署名
WP doctor
```

`doctor` 会告诉你：AppID 对不对、能不能取到 access_token、当前出口 IP 在不在白名单。**先跑 doctor，别直接推。**

AppSecret 不要写进对话、稿子、作品说明里；配置文件权限是 600，只在配置时输入一次。

### 2. 只检查，不推

```
WP check <内容包文件夹>
```

列出必须改（✗）和建议确认（⚠）的项。有 ✗ 就不推。

### 3. 推草稿（默认动作）

```
WP draft <内容包文件夹>
```

- 内容包：一稿多发的产出目录（`platforms/wechat.md` + `platforms/wechat.html` + 图片 + 封面），或任意 `.md` / `.html`
- 标题：优先 `标题.txt` 的第 N 条（`--title 2`），否则正文第一个大标题
- 摘要：优先 `摘要.txt`，否则正文前 100 字
- 封面：`封面.png` / `cover.png` / `wechat-cover.png`，建议 900×383
- 正文图：`<img src="images/…">` 的本地图自动上传换成微信地址；图片相对路径先按稿件所在目录找，再按内容包根目录找

推完告诉你：到后台 → 内容管理 → 草稿箱，预览、声明原创、调封面。

### 4. 发布（要本人确认）

先跑 `draft`，拿到稿件编号（`--key` 后面那串），然后：

```
WP publish --account 我的号 --key <编号> --yes
```

**规则**：第一次不带 `--yes`，程序只打印「这次会做什么」并退出，把文章标题、账号、发布和群发的区别念给本人听；本人明确说「发」，再加 `--yes` 跑一次。本人没确认，绝不带 `--yes`。

发布成功后可以用 `--wait 30` 等状态。

### 5. 看推过什么

```
WP status
```

---

## 发布 ≠ 群发

| | 发布（本技能做的） | 群发（本技能不做） |
|---|---|---|
| 接口 | `freepublish/submit` | `message/mass/send` |
| 粉丝 | **不会收到推送通知** | 全部粉丝收到 |
| 次数 | 不占群发次数 | 订阅号 1 天 1 次，服务号 1 月 4 次 |
| 撤回 | 发布后只能删 | 发出去了撤不回 |

要群发：到公众号后台手动点。这是本技能的设计边界，不用问能不能开。

---

## 常见报错

| errcode | 意思 | 怎么办 |
|---|---|---|
| 40164 | 出口 IP 不在白名单 | 按提示把当前 IP 加进「基本配置 → IP 白名单」，立刻生效 |
| 40125 / 40001 | AppSecret 不对 | 后台重置并重新 `config` 一次 |
| 40013 | AppID 不对 | 复制时别带空格 |
| 48001 | 接口没权限 | 号没认证，或这个接口没开通；先跑 doctor |
| 45002 / 45003 / 45004 | 正文 / 标题 / 摘要超长 | 按提示删减 |
| 40009 / 40012 | 图片太大或尺寸不对 | 正文图压到 1MB 以内 |
| 40007 | media_id 失效 | 重新推一次草稿 |
| 53404 | 发得太频繁 | 隔几分钟再试 |
| 53002 | 审核没过 | 看后台提示，常见是图片版权、诱导分享 |

---

## 文件放哪

- 凭据：`~/.config/wechat-publish/<账号>.env`（600）；创作台里由创作台加密保存、运行时写临时文件指过来
- token 缓存：同目录 `.<账号>.token.json`
- 推过的记录：同目录 `state/<账号>.json`（标题、草稿 media_id、发布 publish_id）
- 上传缓存：同目录 `.<账号>.uploads.json`（同一张图只传一次）

这些都不会写进内容包、作品和日志。
