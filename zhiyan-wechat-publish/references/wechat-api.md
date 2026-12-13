# 公众号接口备忘（写给自己看的，不用背）

## 用到的接口

| 用途 | 接口 | 说明 |
|---|---|---|
| 取 token | `POST /cgi-bin/stable_token` | 比 `/token` 稳：不会把别处正在用的 token 顶掉，支持 `force_refresh` |
| 正文图 | `POST /cgi-bin/media/uploadimg` | 返回微信 CDN 的 URL，正文里直接用；不占素材库 |
| 封面 | `POST /cgi-bin/material/add_material?type=image` | 返回 `media_id`，草稿的 `thumb_media_id` 用它 |
| 建草稿 | `POST /cgi-bin/draft/add` | `{articles:[...]}` → `media_id` |
| 改草稿 | `POST /cgi-bin/draft/update` | `{media_id, index:0, articles:[...]}` |
| 发布 | `POST /cgi-bin/freepublish/submit` | `{media_id}` → `publish_id`；不占群发次数、粉丝不收推送 |
| 查发布状态 | `POST /cgi-bin/freepublish/get` | `publish_status`：0 成功、1 发布中、2 原创失败、3 常规失败、4 审核不通过、5 用户撤回、6 系统撤回 |

不会调用的：`message/mass/*`（群发）、`draft/count`、`freepublish/delete`（删文章）——这些留给人在后台做。

## 文章字段的上限

| 字段 | 上限 | 备注 |
|---|---|---|
| title | 64 字 | 超过直接报错 |
| digest | 120 字 | 不填时微信自动截正文前 54 字 |
| author | 8 字 | 不是公众号名，是文章署名 |
| content | 2 万字 | HTML，支持内联样式 |
| 正文图 | 1MB/张 | jpg / png / gif |
| 封面 | 建议 900×383（2.35:1） | `pic_crop_235_1`、`pic_crop_1_1` 控制后台裁剪框 |

## 认证与权限

草稿箱、发布接口在接口权限表里只对**认证的订阅号、认证服务号**开放。个人认证号和企业号都实测可用。没认证的号取 token 可能成功，但调 draft/add 会返回 48001。

## IP 白名单

- 位置：mp.weixin.qq.com → 设置与开发 → 基本配置 → IP 白名单。
- 规则：最多 20 个 IPv4，不支持网段、通配符；改完立刻生效，token 不用重取。
- 40164 就是没加对：报错里会带当前请求的 IP，把它加进去即可。
- 在创作台用：加服务器出口 IP；自己电脑用：家宽 IP 变了要重新加。

## 安全

- AppSecret 等同于公众号的钥匙：能发文章、能改草稿。只存在本机 600 权限的文件里，或创作台的加密配置里。
- 程序任何输出都不打印 secret，只打 `appid=wx1***90` 这种掩码。
- 发布不可撤回，所以 `publish` 必须带 `--yes`；SKILL.md 要求模型先向本人复述标题、账号、发布和群发的区别，本人明确同意才带。
- 群发不做：一天一次、撤不回、后果最大，永远留给人在后台点。
