#!/usr/bin/env python3
"""公众号发布：把一篇写好的文章推到微信公众号草稿箱，确认后再发布。

设计要点：
  · 只走公众号官方接口（stable_token / draft / freepublish），不模拟登录后台、不点按钮。
  · 默认只建草稿；发布（freepublish/submit，不占群发次数）必须显式确认，群发一律不做。
  · 凭据放 ~/.config/wechat-publish/<账号>.env（chmod 600），也可以用 WECHAT_PUBLISH_CONFIG 指一个文件；
    创作台把用户配置写成文件后指过来，程序不打印 secret。
  · IP 白名单是最常见的坑：报 40164 时告诉用户当前出口 IP 和去哪儿加。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
import uuid
from pathlib import Path

API = "https://api.weixin.qq.com/cgi-bin"
IP_ECHO = "https://api.ipify.org"
CFG_HOME = Path(os.environ.get("WECHAT_PUBLISH_HOME") or (Path.home() / ".config" / "wechat-publish"))
MAX_TITLE, MAX_DIGEST, MAX_AUTHOR = 64, 120, 8
MAX_IMG = 1 << 20            # 正文图 1MB 上限
TOKEN_INVALID = {40001, 40014, 42001}
STATE_OK, STATE_PENDING, STATE_FAIL = 0, 1, -1

# errcode → (一句话, 怎么办)。只说人话，不贴文档链接。
HINTS = {
    40001: ("AppSecret 不对，或 access_token 已经失效",
            "到公众号后台「设置与开发 → 基本配置」核对 AppSecret；重置过 secret 的要重新配置一次。"),
    40002: ("缺少参数", "检查 AppID / AppSecret 是不是都填了。"),
    40013: ("AppID 不对", "到「设置与开发 → 基本配置」复制 AppID，注意不要带空格。"),
    40125: ("AppSecret 不对", "到「设置与开发 → 基本配置」重置并复制新的 AppSecret。"),
    40164: ("这台机器的出口 IP 不在公众号的 IP 白名单里",
            "打开 mp.weixin.qq.com → 设置与开发 → 基本配置 → IP 白名单，把上面这个 IP 加进去"
            "（最多 20 个，不支持网段和通配符）。加完立刻生效，不用重新拿 token。"),
    41002: ("缺少 AppID", "重新配置一次公众号凭据。"),
    42001: ("access_token 过期", "程序会自动重新获取；反复出现说明 Secret 被重置过，重新配置。"),
    45001: ("接口调用超时", "稍等一会儿重试。"),
    45002: ("内容太长", "正文超过 2 万字或图片太多，删减后再推。"),
    45003: ("标题太长", f"公众号标题最多 {MAX_TITLE} 个字。"),
    45004: ("摘要太长", f"摘要最多 {MAX_DIGEST} 个字。"),
    45009: ("今天的接口调用次数用完了", "access_token 每天额度有限，明天再试；也看看是不是别的地方在重复刷。"),
    40007: ("media_id 无效或已过期", "重新推一次草稿；如果是隔了很久的草稿，后台可能已经删了。"),
    40009: ("图片太大或格式不对", "正文图不超过 1MB，只支持 jpg / png / gif。"),
    40012: ("图片尺寸不对", "封面建议 900×383（2.35:1），正文图宽度不超过 1920。"),
    48001: ("这个接口没有权限", "公众号的草稿箱 / 发布接口只对已认证的订阅号、服务号开放；"
                               "也可能是这个号还没开通对应接口。用「doctor」看能不能取 token。"),
    48004: ("账号已被限制", "公众号后台会有违规通知，先处理。"),
    53002: ("发布失败：内容审核没过", "按后台提示改，常见是图片版权、外链、诱导分享。"),
    53404: ("发布得太频繁", "同一个号发布有频率限制，隔几分钟再试。"),
    61024: ("没有开放转载", "这篇文章是转载别人的，不能直接发布。"),
    89503: ("账号被冻结", "先到公众号后台解除限制。"),
}


class WxError(RuntimeError):
    def __init__(self, code, msg, api=""):
        self.code, self.msg, self.api = code, msg, api
        one, how = HINTS.get(code, ("接口返回错误", "把这个错误码和提示发给技术支持。"))
        super().__init__(f"{one}（errcode={code} {msg}）\n  怎么办：{how}")


def mask(s, keep=3):
    s = s or ""
    if len(s) <= keep * 2:
        return s[:1] + "***" if s else ""
    return f"{s[:keep]}***{s[-2:]}"


def egress_ip(timeout=5):
    """当前出口 IP，用于 40164 的提示；拿不到就返回空"""
    try:
        with urllib.request.urlopen(IP_ECHO, timeout=timeout) as r:
            return r.read(64).decode().strip()
    except Exception:  # noqa: BLE001  只是提示用，拿不到不影响主流程
        return ""


# ---------- 凭据 ----------

class Account:
    def __init__(self, name, kv, path=None):
        self.name = name
        self.path = path
        self.appid = (kv.get("WECHAT_APPID") or kv.get("APPID") or "").strip()
        self.secret = (kv.get("WECHAT_APPSECRET") or kv.get("APPSECRET") or "").strip()
        self.author = (kv.get("WECHAT_AUTHOR") or "").strip()
        self.comment = (kv.get("WECHAT_COMMENT") or "1").strip() != "0"
        self.cache = CFG_HOME / f".{name}.token.json"

    def __repr__(self):  # 绝不打 secret
        return f"<账号 {self.name} appid={mask(self.appid)}>"


def load_account(name=None):
    """优先 WECHAT_PUBLISH_CONFIG（创作台注入），其次 WECHAT_PUBLISH_HOME/<账号>.env"""
    envf = os.environ.get("WECHAT_PUBLISH_CONFIG")
    if envf:
        p = Path(envf).expanduser()
        if not p.exists():
            sys.exit(f"找不到凭据文件 {p}")
        kv = _read_env(p)
        return Account(name or kv.get("WECHAT_ACCOUNT") or "wechat", kv, p)
    if not name:
        files = sorted(p for p in CFG_HOME.glob("*.env") if not p.name.startswith("."))
        if len(files) == 1:
            name = files[0].stem
        elif not files:
            sys.exit(f"还没有配置公众号：先运行 config，或在 {CFG_HOME}/ 下建 <账号>.env")
        else:
            sys.exit(f"有多个账号（{'、'.join(f.stem for f in files)}），用 --account 指定一个")
    p = CFG_HOME / f"{name}.env"
    if not p.exists():
        sys.exit(f"找不到凭据文件 {p}\n先运行：config --account {name} --appid … --secret …")
    return Account(name, _read_env(p), p)


def _read_env(p):
    kv = {}
    for ln in p.read_text(encoding="utf-8").splitlines():
        ln = ln.strip()
        if not ln or ln.startswith("#") or "=" not in ln:
            continue
        k, v = ln.split("=", 1)
        kv[k.strip()] = v.strip().strip('"').strip("'")
    return kv


def save_account(name, appid, secret, author="", comment=True):
    CFG_HOME.mkdir(parents=True, exist_ok=True)
    p = CFG_HOME / f"{name}.env"
    body = [f"WECHAT_APPID={appid}", f"WECHAT_APPSECRET={secret}"]
    if author:
        body.append(f"WECHAT_AUTHOR={author}")
    body.append(f"WECHAT_COMMENT={1 if comment else 0}")
    p.write_text("\n".join(body) + "\n", encoding="utf-8")
    p.chmod(0o600)
    return p


# ---------- 接口 ----------

class Wx:
    def __init__(self, acc: Account):
        self.acc = acc

    def token(self, refresh=False):
        if not refresh and self.acc.cache.exists():
            try:
                t = json.loads(self.acc.cache.read_text())
                if t.get("appid") == self.acc.appid and t["expires_at"] > time.time():
                    return t["access_token"]
            except (ValueError, KeyError):
                pass
        body = {"grant_type": "client_credential", "appid": self.acc.appid,
                "secret": self.acc.secret, "force_refresh": bool(refresh)}
        j = _post_json(f"{API}/stable_token", body)
        if j.get("errcode"):
            raise WxError(j["errcode"], j.get("errmsg", ""), "stable_token")
        self.acc.cache.parent.mkdir(parents=True, exist_ok=True)
        self.acc.cache.write_text(json.dumps({
            "appid": self.acc.appid, "access_token": j["access_token"],
            "expires_at": time.time() + int(j.get("expires_in") or 7200) - 300}))
        self.acc.cache.chmod(0o600)
        return j["access_token"]

    def call(self, path, body=None, file=None, params=""):
        for attempt in (0, 1):
            url = f"{API}/{path}?access_token={self.token(attempt == 1)}{params}"
            try:
                j = _post_raw(url, file) if file else _post_json(url, body or {})
            except urllib.error.URLError as e:
                raise WxError(-1, f"连不上微信接口：{e}", path) from e
            if not j.get("errcode"):
                return j
            if j["errcode"] in TOKEN_INVALID and attempt == 0:
                continue
            raise WxError(j["errcode"], j.get("errmsg", ""), path)


def _post_json(url, body):
    req = urllib.request.Request(url, data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
                                 headers={"Content-Type": "application/json; charset=utf-8"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.loads(r.read().decode("utf-8"))


def _post_raw(url, f: Path):
    b = uuid.uuid4().hex
    ext = f.suffix.lower().lstrip(".")
    ctype = {"jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif"}.get(ext, "image/png")
    data = (f'--{b}\r\nContent-Disposition: form-data; name="media"; filename="{f.name}"\r\n'
            f"Content-Type: {ctype}\r\n\r\n").encode() + f.read_bytes() + f"\r\n--{b}--\r\n".encode()
    req = urllib.request.Request(url, data=data, headers={"Content-Type": f"multipart/form-data; boundary={b}"})
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode("utf-8"))


# ---------- 读稿 ----------

HTML_CANDIDATES = ("platforms/wechat.html", "wechat.html", "正文.html", "文章.html")
MD_CANDIDATES = ("platforms/wechat.md", "wechat.md", "draft.md", "正文.md")
IMG_DIRS = ("platforms/images", "images", "图", "illustrations")
COVER_NAMES = ("封面.png", "封面.jpg", "cover.png", "cover.jpg", "wechat-cover.png", "wechat-cover.jpg")


def _first(d: Path, names):
    for n in names:
        p = d / n
        if p.exists():
            return p
    return None


def _md_to_html(md: str) -> str:
    """够用就行的转换：标题、段落、加粗、列表、引用、图片、分隔线。复杂排版请用一稿多发的 wechat.html"""
    out, buf, in_ul = [], [], False

    def flush():
        if buf:
            out.append("<p>" + "<br>".join(buf) + "</p>")
            buf.clear()

    def close_ul():
        nonlocal in_ul
        if in_ul:
            out.append("</ul>")
            in_ul = False

    for raw in md.splitlines():
        ln = raw.rstrip()
        if not ln.strip():
            flush(); close_ul(); continue
        m = re.match(r"^(#{1,6})\s+(.*)$", ln)
        if m:
            flush(); close_ul()
            lv = min(len(m.group(1)) + 1, 6) if len(m.group(1)) > 1 else 2
            out.append(f"<h{lv}>{_inline(m.group(2))}</h{lv}>")
            continue
        if re.match(r"^[-*+]\s+", ln):
            flush()
            if not in_ul:
                out.append("<ul>"); in_ul = True
            out.append("<li>" + _inline(re.sub(r"^[-*+]\s+", "", ln)) + "</li>")
            continue
        if ln.startswith(">"):
            flush(); close_ul()
            out.append("<blockquote>" + _inline(ln.lstrip("> ")) + "</blockquote>")
            continue
        if re.match(r"^(-{3,}|\*{3,})$", ln.strip()):
            flush(); close_ul(); out.append("<hr>"); continue
        close_ul(); buf.append(_inline(ln))
    flush(); close_ul()
    return "\n".join(out)


def _inline(s):
    s = re.sub(r"!\[([^\]]*)\]\(([^)]+)\)",
               lambda m: f'<img src="{m.group(2)}" alt="{m.group(1)}">', s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<em>\1</em>", s)
    s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
    return s


def load_content(src: Path, title_idx=1, set_title=None, set_digest=None, set_author=None, cover=None):
    src = src.expanduser().resolve()
    d = src if src.is_dir() else src.parent
    html_p = md_p = None
    if src.is_dir():
        html_p, md_p = _first(d, HTML_CANDIDATES), _first(d, MD_CANDIDATES)
    elif src.suffix.lower() in (".html", ".htm"):
        html_p = src
    elif src.suffix.lower() in (".md", ".markdown", ".txt"):
        md_p = src
    else:
        sys.exit(f"不认识的稿件格式：{src.name}（支持 .md / .html / 内容包文件夹）")

    if html_p:
        html = html_p.read_text(encoding="utf-8")
        html = re.sub(r"(?is)<!doctype[^>]*>|<html[^>]*>|</html>|<head>.*?</head>|</?body[^>]*>", "", html)
    elif md_p:
        html = _md_to_html(md_p.read_text(encoding="utf-8"))
    else:
        sys.exit(f"在 {d} 里没找到稿件：依次找 {'、'.join(HTML_CANDIDATES + MD_CANDIDATES)}")

    # 标题：--set-title > 标题.txt 第 N 条 > 正文第一个 h1/h2 > 文件名
    titles = []
    tf = d / "标题.txt"
    if tf.exists():
        titles = [t.strip() for t in tf.read_text(encoding="utf-8").splitlines() if t.strip()]
    if set_title:
        title = set_title
    elif titles:
        if title_idx < 1 or title_idx > len(titles):
            sys.exit(f"--title 只能 1～{len(titles)}，标题.txt 里一共 {len(titles)} 条")
        title = titles[title_idx - 1]
    else:
        m = re.search(r"(?is)<h[12][^>]*>(.*?)</h[12]>", html)
        title = re.sub(r"<[^>]+>", "", m.group(1)).strip() if m else (d.name if src.is_dir() else src.stem)

    # 摘要：--set-digest > 摘要.txt > 正文前 100 字
    dig = set_digest
    if dig is None:
        sf = d / "摘要.txt"
        dig = sf.read_text(encoding="utf-8").strip() if sf.exists() else ""
    if not dig:
        text = re.sub(r"<[^>]+>", "", re.sub(r"(?is)<(script|style).*?</\1>", "", html))
        dig = re.sub(r"\s+", " ", text).strip()[:100]

    author = set_author or ""

    if cover:
        cover_p = Path(cover).expanduser().resolve()
    else:
        cover_p = None
        for base in (d, d / "platforms", d / "images", d / "图"):
            if not base.is_dir():
                continue
            c = _first(base, COVER_NAMES)
            if c:
                cover_p = c
                break
        if cover_p is None:
            for base in (d, d / "platforms"):
                if base.is_dir():
                    hit = sorted(p for p in base.glob("*.png") if "封面" in p.name or "cover" in p.name.lower()
                                 or "wechat" in p.name.lower())
                    if hit:
                        cover_p = hit[0]
                        break

    source_url = ""
    uf = d / "原文链接.txt"
    if uf.exists():
        source_url = uf.read_text(encoding="utf-8").strip()

    base = (html_p or md_p or d).parent      # 图片相对路径先按稿件所在目录找，再按内容包根目录
    return {"dir": d, "html": html.strip(), "title": title.strip(), "digest": dig.strip(),
            "author": author.strip(), "cover": cover_p, "source_url": source_url,
            "images": _local_images(html, d, base)}


def _local_images(html, d: Path, base: Path = None):
    """正文里引用的本地图片：返回 [(原 src, 绝对路径或 None)]"""
    out, seen = [], set()
    for m in re.finditer(r'(?i)<img[^>]+src=["\']([^"\']+)["\']', html):
        src = m.group(1).strip()
        if re.match(r"^(https?:)?//|^data:", src) or src in seen:
            continue
        seen.add(src)
        if Path(src).is_absolute():
            cands = [Path(src)]
        else:
            cands = [(b / src) for b in (base, d) if b is not None and b.is_dir()]
        hit = next((c.resolve() for c in cands if c.exists()), None)
        out.append((src, hit))
    return out


# ---------- 检查 ----------

def check_content(c, wx_comment=True):
    """返回 [{"level": "✗"/"⚠", "text": …}]；✗ 必须改，⚠ 发之前本人确认"""
    out = []
    t, g, a, html = c["title"], c["digest"], c["author"], c["html"]
    if not t.strip():
        out.append(_lv("✗", "标题是空的"))
    if len(t) > MAX_TITLE:
        out.append(_lv("✗", f"标题 {len(t)} 字，公众号最多 {MAX_TITLE} 字"))
    if len(g) > MAX_DIGEST:
        out.append(_lv("✗", f"摘要 {len(g)} 字，最多 {MAX_DIGEST} 字"))
    if len(a) > MAX_AUTHOR:
        out.append(_lv("✗", f"作者 {len(a)} 字，最多 {MAX_AUTHOR} 字"))
    if re.search(r"【待(补|实跑|填写)[^】]*】", html):
        out.append(_lv("✗", "正文里还有【待补充】/【待实跑】，先处理掉"))
    plain = re.sub(r"<[^>]+>|\s", "", html)
    if not plain:
        out.append(_lv("✗", "正文是空的"))
    elif len(plain) > 20000:
        out.append(_lv("✗", f"正文约 {len(plain)} 字，公众号正文上限 2 万字"))
    if re.search(r"(?is)<(script|iframe|form)\b", html):
        out.append(_lv("✗", "正文里有 <script>/<iframe>/<form>，公众号不会执行，删掉"))
    ext = re.findall(r'(?i)<a[^>]+href=["\'](https?://[^"\']+)["\']', html)
    ext = [u for u in ext if "mp.weixin.qq.com" not in u]
    if ext:
        out.append(_lv("⚠", f"正文里有 {len(ext)} 个外部链接（{ext[0][:50]}…），公众号正文不能放外链，"
                             "会被去掉；建议改成文末「阅读原文」或删掉"))
    if c["cover"] is None:
        out.append(_lv("✗", "没找到封面图（封面.png / cover.png，建议 900×383）"))
    elif c["cover"].stat().st_size >= MAX_IMG:
        out.append(_lv("✗", f"封面 {c['cover'].name} 超过 1MB，压一下"))
    missing = [s for s, p in c["images"] if p is None]
    for s in missing:
        out.append(_lv("✗", f"正文图片找不到：{s}"))
    big = [p.name for _, p in c["images"] if p and p.stat().st_size >= MAX_IMG]
    for n in big:
        out.append(_lv("✗", f"正文图 {n} 超过 1MB，公众号传不上"))
    if not wx_comment:
        out.append(_lv("⚠", "这个号关掉了留言（WECHAT_COMMENT=0）；不确定就保持默认"))
    return out


def _lv(level, text):
    return {"level": level or "✗", "text": text} if level else {"level": "ok", "text": text}


def fatal(items):
    return [x for x in items if x["level"] == "✗"]


# ---------- 组装 ----------

def build_article(c, thumb_media_id, html=None):
    return {
        "article_type": "news",
        "title": c["title"][:MAX_TITLE],
        "author": c["author"][:MAX_AUTHOR],
        "digest": c["digest"][:MAX_DIGEST],
        "content": html if html is not None else c["html"],
        "content_source_url": c["source_url"],
        "thumb_media_id": thumb_media_id,
        "need_open_comment": 1 if c.get("comment", True) else 0,
        "only_fans_can_comment": 0,
        "pic_crop_235_1": "0_0_1_1",
        "pic_crop_1_1": "0_0_0.425556_1",
    }


def inline_images(c, wx: Wx, cache: dict, log=print):
    """把正文里的本地图片上传换成微信的 URL；同名同内容只传一次（cache 记 sha1）"""
    html = c["html"]
    for src, p in c["images"]:
        if p is None:
            continue
        key = "img:" + hashlib.sha1(p.read_bytes()).hexdigest()
        if key not in cache:
            cache[key] = wx.call("media/uploadimg", file=p)["url"]
            log(f"  上传正文图 {p.name}")
        html = html.replace(f'src="{src}"', f'src="{cache[key]}"').replace(f"src='{src}'", f"src='{cache[key]}'")
    return html


def upload_cover(c, wx: Wx, cache: dict, log=print):
    key = "cover:" + hashlib.sha1(c["cover"].read_bytes()).hexdigest()
    if key not in cache:
        cache[key] = wx.call("material/add_material", file=c["cover"], params="&type=image")["media_id"]
        log(f"  上传封面 {c['cover'].name}")
    return cache[key]


# ---------- 本地状态 ----------

def state_path(acc: Account):
    return CFG_HOME / "state" / f"{acc.name}.json"


def load_state(acc):
    p = state_path(acc)
    try:
        return json.loads(p.read_text()) if p.exists() else {}
    except ValueError:
        return {}


def save_state(acc, st):
    p = state_path(acc)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(st, ensure_ascii=False, indent=1))
    p.chmod(0o600)


def content_key(c):
    return hashlib.sha1((c["title"] + c["html"]).encode("utf-8")).hexdigest()[:16]


# ---------- 子命令 ----------

def cmd_doctor(args):
    acc = load_account(args.account)
    print(f"账号       {acc.name}（AppID {mask(acc.appid)}，Secret {mask(acc.secret, 2)}）")
    print(f"凭据文件   {acc.path}")
    ip = egress_ip()
    print(f"出口 IP    {ip or '（拿不到，不影响）'}")
    try:
        Wx(acc).token()
        print("接口       ✓ 能取到 access_token，公众号接口可用")
        print(f"IP 白名单  ✓ 当前出口 IP {ip or ''} 在名单里")
    except WxError as e:
        print(f"接口       ✗ {e}")
        if e.code == 40164 and ip:
            print(f"\n把 {ip} 加进白名单的步骤：\n"
                  "  1. 电脑打开 mp.weixin.qq.com，用公众号管理员微信扫码登录\n"
                  "  2. 左侧「设置与开发」→「基本配置」\n"
                  "  3. 找到「IP 白名单」→ 修改 → 添加一行，填上面的 IP → 保存\n"
                  "  4. 回来重新运行 doctor")
        return 1
    return 0


def cmd_config(args):
    appid, secret = args.appid, args.secret
    if not appid:
        appid = input("AppID（公众号后台 → 设置与开发 → 基本配置）：").strip()
    if not secret:
        import getpass
        secret = getpass.getpass("AppSecret（不会显示）：").strip()
    if not appid or not secret:
        sys.exit("AppID 和 AppSecret 都要填")
    p = save_account(args.account or "wechat", appid, secret, args.author or "", not args.no_comment)
    print(f"已保存到 {p}（权限 600，只有本机这个用户能读）")
    print("下一步：doctor 测一下能不能取到 token")
    return 0


def cmd_check(args):
    c = load_content(Path(args.path), args.title, args.set_title, args.digest, args.author, getattr(args, "cover", None))
    items = check_content(c, True)
    print(f"稿件    {c['dir']}")
    print(f"标题    {c['title']}（{len(c['title'])} 字）")
    print(f"摘要    {c['digest'][:60]}{'…' if len(c['digest']) > 60 else ''}（{len(c['digest'])} 字）")
    print(f"封面    {c['cover'].name if c['cover'] else '（没有）'}")
    print(f"正文    约 {len(re.sub(r'<[^>]+>', '', c['html']))} 字，{len(c['images'])} 张本地图")
    for x in items:
        if x["level"] != "ok":
            print(f"  {x['level']} {x['text']}")
    if fatal(items):
        print(f"\n有 {len(fatal(items))} 项必须改，改完再推")
        return 1
    print("\n检查通过，可以推草稿")
    return 0


def _prepare(args):
    acc = load_account(args.account)
    c = load_content(Path(args.path), args.title, args.set_title, args.digest, args.author, getattr(args, "cover", None))
    c["comment"] = acc.comment
    if args.author is None:
        c["author"] = acc.author
    items = check_content(c, acc.comment)
    if fatal(items):
        print("先处理这几项：")
        for x in fatal(items):
            print(f"  ✗ {x['text']}")
        sys.exit(1)
    warn = [x for x in items if x["level"] == "⚠"]
    for x in warn:
        print(f"⚠ {x['text']}")
    return acc, c


def cmd_draft(args):
    if not args.path:
        sys.exit("draft 要给稿件路径（文件夹或 .md / .html）")
    acc, c = _prepare(args)
    wx = Wx(acc)
    st = load_state(acc)
    key = content_key(c)
    prev = st.get(key)
    if prev and prev.get("draft_media_id") and not args.update:
        print(f"{prev.get('updated_at', '')} 已经推过这篇（标题「{prev.get('title')}」）。"
              f"后台改过就别再推，会被覆盖；确定要覆盖加 --update")
        return 0
    cache = load_state_file(acc)
    print(f"推到 {acc.name}（AppID {mask(acc.appid)}）")
    html = inline_images(c, wx, cache)
    thumb = upload_cover(c, wx, cache)
    art = build_article(c, thumb, html)
    if prev and prev.get("draft_media_id"):
        wx.call("draft/update", {"media_id": prev["draft_media_id"], "index": 0, "articles": [art]})
        mid = prev["draft_media_id"]
        verb = "更新"
    else:
        mid = wx.call("draft/add", {"articles": [art]})["media_id"]
        verb = "建好"
    st[key] = {"title": c["title"], "draft_media_id": mid, "updated_at": _now(),
               "published": (prev or {}).get("published", False), "publish_id": (prev or {}).get("publish_id")}
    save_state(acc, st)
    save_state_file(acc, cache)
    print(f"草稿已{verb}：{c['title']}")
    print("到公众号后台 → 内容管理 → 草稿箱：预览、声明原创、调封面，再群发。")
    print(f"想直接用接口发布（不占群发次数、粉丝不收到推送）：publish --account {acc.name} --key {key} --yes")
    return 0


def cmd_publish(args):
    acc = load_account(args.account)
    st = load_state(acc)
    key = args.key
    if not key and getattr(args, "latest", False):
        cands = [(k, r) for k, r in st.items() if r.get("draft_media_id") and not r.get("published")]
        if not cands:
            sys.exit("没有可以发布的草稿。先运行 draft 推一次。")
        key = max(cands, key=lambda kv: kv[1].get("updated_at", ""))[0]
    if not key and not args.path:
        sys.exit("publish 要给 --key（draft 后显示的那个）、--latest 或稿件路径")
    if not key:
        c = load_content(Path(args.path), args.title, args.set_title, args.digest, args.author, getattr(args, "cover", None))
        key = content_key(c)
    rec = st.get(key)
    if not rec or not rec.get("draft_media_id"):
        sys.exit("这篇还没有草稿。先运行 draft 推一次，再发布。")
    if rec.get("published"):
        print(f"已经发布过了（publish_id {rec.get('publish_id')}），不用再发")
        return 0
    if not args.yes:
        print("这次会做什么：")
        print(f"  账号    {acc.name}（AppID {mask(acc.appid)}）")
        print(f"  文章    {rec['title']}")
        print("  动作    调用「发布」接口：文章出现在公众号主页和发文历史，粉丝不会收到推送通知")
        print("          群发（推送给全部粉丝）程序不支持，要群发请到后台手动点")
        print("          发布后不能撤回，只能删；标题、封面、原创声明请在后台先确认好")
        print("\n确认无误加 --yes 再运行一次")
        return 2
    wx = Wx(acc)
    r = wx.call("freepublish/submit", {"media_id": rec["draft_media_id"]})
    pid = r.get("publish_id")
    rec.update(published=True, publish_id=pid, published_at=_now())
    save_state(acc, st)
    print(f"已提交发布：{rec['title']}（publish_id {pid}）")
    if args.wait:
        status = _wait_publish(wx, pid, args.wait)
        print(f"状态：{status}")
    return 0


def _wait_publish(wx, pid, secs):
    names = {STATE_OK: "发布成功", STATE_PENDING: "发布中", 2: "原创声明失败（文章已发，但没有原创标）",
             3: "发布失败", 4: "审核不通过", 5: "已撤回", 6: "系统撤回"}
    end = time.time() + secs
    while time.time() < end:
        try:
            j = wx.call("freepublish/get", {"publish_id": pid})
        except WxError as e:
            return str(e)
        st = j.get("publish_status")
        if st != STATE_PENDING:
            return names.get(st, f"未知状态 {st}")
        time.sleep(3)
    return "还在发布中，过几分钟到后台看"


def cmd_status(args):
    acc = load_account(args.account)
    st = load_state(acc)
    if not st:
        print("还没有推过文章")
        return 0
    for key, r in sorted(st.items(), key=lambda kv: kv[1].get("updated_at", ""), reverse=True):
        flag = "已发布" if r.get("published") else "草稿"
        print(f"{r.get('updated_at', '')}  {flag}  {r.get('title')}  {key}")
    return 0


def cmd_ip(args):
    ip = egress_ip()
    if not ip:
        print("没拿到出口 IP，可以打开 https://www.ip138.com 自己看")
        return 1
    print(ip)
    print("把上面这个 IP 加到：公众号后台 → 设置与开发 → 基本配置 → IP 白名单（最多 20 个，不支持网段）")
    return 0


def _now():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def load_state_file(acc):
    p = CFG_HOME / f".{acc.name}.uploads.json"
    try:
        return json.loads(p.read_text()) if p.exists() else {}
    except ValueError:
        return {}


def save_state_file(acc, cache):
    p = CFG_HOME / f".{acc.name}.uploads.json"
    p.write_text(json.dumps(cache, indent=1))
    p.chmod(0o600)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="wechat_publish", description="把文章推到公众号草稿箱，确认后发布")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("doctor", help="检查凭据、能不能取 token、IP 在不在白名单")
    p.add_argument("--account")
    p.set_defaults(func=cmd_doctor)

    p = sub.add_parser("config", help="保存 AppID / AppSecret")
    p.add_argument("--account")
    p.add_argument("--appid")
    p.add_argument("--secret")
    p.add_argument("--author")
    p.add_argument("--no-comment", action="store_true")
    p.set_defaults(func=cmd_config)

    p = sub.add_parser("ip", help="看当前出口 IP，以及加到哪儿")
    p.set_defaults(func=cmd_ip)

    for name, func, hlp in (("check", cmd_check, "只做本地检查，不联网"),
                            ("draft", cmd_draft, "推草稿（默认）"),
                            ("publish", cmd_publish, "发布草稿（要 --yes 确认）")):
        p = sub.add_parser(name, help=hlp)
        p.add_argument("path", nargs="?", help="稿件文件夹或 .md / .html")
        p.add_argument("--account")
        p.add_argument("--title", type=int, default=1, help="标题.txt 的第几个（默认 1）")
        p.add_argument("--set-title")
        p.add_argument("--digest")
        p.add_argument("--author")
        p.add_argument("--cover")
        p.add_argument("--update", action="store_true", help="覆盖已经建过的草稿")
        p.add_argument("--key", help="publish 用：draft 之后给出的稿件编号")
        p.add_argument("--latest", action="store_true", help="publish 用：发布最近一次推的、还没发布的草稿")
        p.add_argument("--yes", action="store_true", help="publish 用：确认发布")
        p.add_argument("--wait", type=int, default=0, help="publish 用：等几秒看发布状态")
        p.set_defaults(func=func)

    p = sub.add_parser("status", help="看推过的文章")
    p.add_argument("--account")
    p.set_defaults(func=cmd_status)

    a = ap.parse_args(argv)
    try:
        return a.func(a) or 0
    except WxError as e:
        print(f"✗ {e}")
        if e.code == 40164:
            ip = egress_ip()
            if ip:
                print(f"  当前出口 IP：{ip}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
