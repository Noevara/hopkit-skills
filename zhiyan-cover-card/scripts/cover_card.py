#!/usr/bin/env python3
"""zhiyan-cover-card：封面和文字卡片（纯标准库，出图用本机 Chrome / Edge）。

子命令：
  doctor                     检查浏览器、IP 档案、密钥
  new    内容包              在 images/ 建 cards.md（封面文字和卡片内容），标题先按小红书版本或主稿填好
  render 内容包              按 cards.md 出图：公众号封面 2.35:1 和 1:1、小红书封面和卡片 3:4；不调模型、不花钱
  bg     内容包 --prompt …   用 AI 生成封面背景图（收费）：先报价，加 --confirm 才生成；第一次只出 1 张样张
  profile-bg --text …        账号主页背景图（小红书、视频号、B 站），每个平台另出一张遮挡示意；不花钱
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

SKILL = "zhiyan-cover-card"
THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))
TEMPLATE = HERE.parent / "assets" / "cards.html"
PROFILE_TPL = HERE.parent / "assets" / "profile-bg.html"
# 主页背景图：平台都没公布官方尺寸，取第三方资料里最常见的值（2026-11 核对）；safe 是字要放的区域（左、上、右、下，占宽高的比例）
PROFILE_BG = {
    "小红书": {"px": (1000, 800), "safe": (0.42, 0.18, 0.94, 0.60), "align": "left", "font": (40, 24, 16),
             "guide": "左边是头像和名字，下半部分盖着简介和数据；上传后会变暗、边缘虚化"},
    "视频号": {"px": (1080, 1080), "safe": (0.12, 0.20, 0.88, 0.55), "align": "center", "font": (44, 26, 18),
             "guide": "下半部分盖着头像、名字和简介；有的版本没有背景图入口"},
    "B站": {"px": (2560, 400), "safe": (0.28, 0.12, 0.72, 0.72), "align": "center", "font": (36, 20, 14), "lines": 1,
            "guide": "窄屏和手机只露中间一段，左下角是头像和名字；自定义头图要大会员"},
}
_LEAD = re.compile(r"微信号?|威信|薇信|v信|vx|weixin|加\s*[vV微薇]|私\s*[vV]|扣扣|qq|手机号?|电话|(?<!\d)1[3-9]\d{9}(?!\d)|二维码|进群|加群", re.I)
IMG = "images"
SPEC = "cards.md"
SANS = "'PingFang SC','Hiragino Sans GB','Microsoft YaHei','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
SERIF = "'Songti SC','STSong','SimSun','Noto Serif CJK SC','Source Han Serif SC',serif"
MODELS = {  # 背景图可用的模型：尺寸、大概耗时
    "seedream-5.0": ("2048x2048", "约 30 秒"),
    "nano-banana-2": ("1024x1024", "约 20 秒"),
    "nano-banana-pro": ("1024x1024", "约 40 秒"),
    "gpt-image-2-count": ("1024x1024", "约 2 分钟，偶尔超时"),
}
DEFAULT_MODEL = "seedream-5.0"
WITH_ME = "。画面里的人物就是参考图里的卡通形象：长相、发型、眼镜、衣服、画风都和参考图一致，只画这一个人，不要写实"
BG_RULE = "，纯背景插画，画面里不要出现任何文字、字母、数字、logo、水印，主体放在右侧或下方，左上方留出大片干净的空白给标题"
SPEC_HEAD = """# 封面与卡片

<!--
封面：公众号封面（2.35:1，另裁 1:1 分享图）和小红书封面（3:4）共用下面「封面」里的文字。
  标题 必填，想在哪里换行就插一个「|」；重点 是标题里要换颜色的那几个字（要和标题里一字不差，不能跨「|」）；角标、副标题、要点、背景 都可以不写。
  要点 最多 4 条，每条一行、12 字以内最好；背景 写 images/ 里的图片文件名（用 bg 生成，或本人自己的图）。
卡片：每个「## 卡片：标题」是小红书的一张内页，内容太多会自动续到下一张。
  空行分段；「- 」开头是圆点列表；「1. 」开头是编号列表；「> 」开头是重点框；**两个星号**包住的字显示成主色。
  数字只用主稿和素材里有的；render 会核对。
-->
"""


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def split_title(md: str) -> tuple[str, str]:
    lines = zm.strip_comments(md).strip().splitlines()
    if lines and lines[0].startswith("# "):
        return lines[0][2:].strip(), "\n".join(lines[1:]).strip()
    return "", "\n".join(lines).strip()


def node_exe() -> str:
    exe = os.environ.get("ZHIYAN_NODE") or shutil.which("node")
    if not exe:
        raise zm.UserError("找不到 node。出图要用 Node 18 以上，装好后重开终端")
    return exe


def run_render(job: dict, tmp: Path) -> dict:
    jf = tmp / "_render-job.json"
    jf.write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8")
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "render", str(jf)],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
    finally:
        jf.unlink(missing_ok=True)
    if r.returncode != 0:
        raise zm.UserError((r.stderr or r.stdout).strip().removeprefix("错误：") or "出图失败")
    return json.loads(r.stdout)


# ---------------------------------------------------------------- 档案和配色

def load_visual(ws: Path | None) -> dict:
    vis = {}
    pd = zm.profile_dir(ws) if ws else None
    if pd and (pd / "visual.json").exists():
        try:
            vis = json.loads((pd / "visual.json").read_text(encoding="utf-8"))
        except ValueError:
            vis = {}
    name = vis.get("theme") if vis.get("theme") in THEMES["themes"] else "teal"
    t = dict(THEMES["themes"][name])
    if re.fullmatch(r"#[0-9A-Fa-f]{6}", vis.get("primary") or ""):
        t["primary"] = vis["primary"]
        if t["hero_accent"].upper() == THEMES["themes"][name]["primary"].upper():
            t["hero_accent"] = vis["primary"]
    avatar = ""
    if vis.get("avatar"):
        p = Path(vis["avatar"]).expanduser()
        if not p.is_absolute() and pd:
            p = pd / p
        avatar = str(p.resolve())
    return {
        "name": name, "t": t, "font": SERIF if vis.get("font") == "serif" else SANS,
        "account": vis.get("account") or platform_account(ws, "小红书"),
        "wechat": platform_account(ws, "公众号") or vis.get("account") or "",
        "avatar": avatar, "ai_label": vis.get("ai_label", True) is not False,
    }


def platform_account(ws: Path | None, platform: str) -> str:
    f = zm.profile_dir(ws) / "profile.md" if ws else None
    if not f or not f.exists():
        return ""
    sec = zm.find_section(zm.sections(zm.strip_comments(f.read_text(encoding="utf-8"))), "平台") or ""
    for ln in sec.splitlines():
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[0] == platform and cells[1] and "待填写" not in cells[1]:
            return cells[1]
    return ""


def theme_css(vis: dict) -> tuple[str, bool, bool]:
    t = vis["t"]
    light = t["hero_fg"].upper() not in ("#FFF", "#FFFFFF")
    v = {
        "font": vis["font"], "ink": t["ink"], "ink2": t["ink_2"], "ink3": t["ink_3"],
        "primary": t["primary"], "primary2": t["primary_2"], "soft": t["primary_soft"], "bg": t["bg"], "line": t["line"],
        "hero-bg": t["hero_bg"], "hero-fg": t["hero_fg"],
        "hero-fg2": t["ink_2"] if light else "rgba(255,255,255,.82)",
        "hero-line": t["line"] if light else "rgba(255,255,255,.25)",
        "accent": t["hero_accent"], "mark": t["primary_2"] + "55", "grid": t["hero_grid"],
        "pill-bg": t["primary"] if light else t["hero_accent"], "pill-fg": "#FFFFFF" if light else t["ink"],
        "veil": "rgba(255,255,255,.88)" if light else "rgba(10,14,24,.72)",
        "veil0": "rgba(255,255,255,0)" if light else "rgba(10,14,24,0)",
    }
    return " ".join(f"--{k}: {val};" for k, val in v.items()), light, t.get("cover") == "grid"


# ---------------------------------------------------------------- cards.md

def parse_spec(md: str) -> tuple[dict, list[dict]]:
    secs, cur = [], None
    for ln in zm.strip_comments(md).splitlines():
        m = re.match(r"^##\s+(.+?)\s*$", ln)
        if m:
            cur = [m.group(1), []]
            secs.append(cur)
        elif cur:
            cur[1].append(ln)
    cover = {"title": "", "hl": "", "tag": "", "sub": "", "points": [], "bg": "", "junk": []}
    keys = {"标题": "title", "重点": "hl", "角标": "tag", "副标题": "sub", "背景": "bg"}
    cards = []
    for head, lines in secs:
        if head.strip() == "封面":
            for ln in lines:
                m = re.match(r"^\s*[-*+]\s*([^：:]+)[：:]\s*(.*)$", ln)
                if not m or m.group(1).strip() not in (*keys, "要点"):
                    if ln.strip():
                        cover["junk"].append(ln.strip())
                    continue
                k, val = m.group(1).strip(), m.group(2).strip()
                if k == "要点":
                    if val:
                        cover["points"].append(val)
                elif k in keys:
                    cover[keys[k]] = val
            continue
        m = re.match(r"^卡片\s*\d*\s*[：:]\s*(.*)$", head)
        if m:
            cards.append({"title": m.group(1).strip(), "blocks": parse_blocks(lines)})
    return cover, cards


def parse_blocks(lines: list[str]) -> list[dict]:
    out, para = [], []

    def flush():
        if para:
            # 同一段里的换行：中文直接接上，英文和数字之间留个空格
            text = para[0]
            for t in para[1:]:
                text += (" " if re.search(r"[A-Za-z0-9]$", text) and re.match(r"[A-Za-z0-9]", t) else "") + t
            out.append({"type": "p", "text": text})
            para.clear()

    for ln in lines:
        t = ln.strip()
        if not t:
            flush()
            continue
        m = re.match(r"^(\d+)[.)、]\s+(.+)$", t)
        if m:
            flush()
            out.append({"type": "li", "mark": m.group(1), "text": m.group(2)})
            continue
        m = re.match(r"^[-*+]\s+(.+)$", t)
        if m:
            flush()
            out.append({"type": "li", "mark": "", "text": m.group(1)})
            continue
        if t.startswith(">"):
            flush()
            out.append({"type": "quote", "text": t.lstrip("> ").strip()})
            continue
        para.append(t)
    flush()
    return out


def spec_text(cover: dict, cards: list[dict]) -> str:
    parts = [re.sub(r"\s*[|｜]\s*", "", cover["title"]), cover["tag"], cover["sub"], *cover["points"]]
    for c in cards:
        parts.append(c["title"])
        parts += [b["text"] for b in c["blocks"]]
    return "\n".join(p for p in parts if p)


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=30)
        b = json.loads(r.stdout or "{}").get("browser")
    except (zm.UserError, ValueError, subprocess.TimeoutExpired) as e:
        b = None
        print(f"  ✗ {e}")
    if b:
        print(f"  ✓ 出图用的浏览器：{b}")
        if os.environ.get("CODEX_SANDBOX"):
            print("  · 现在在 Codex 沙箱里：render 要打开浏览器，得在沙箱外运行（对 render 命令申请提权，本人同意即可）")
    else:
        ok = False
        print("  ✗ 没找到 Chrome 或 Edge：Windows 自带 Edge；Mac 请安装 Chrome 或 Edge；"
              "装在别处的，用环境变量 ZHIYAN_BROWSER 写浏览器程序的完整路径")
    try:
        ws = zm.find_workspace(a.workspace)
        vis = load_visual(ws)
        print(f"  ✓ IP 档案：{zm.profile_dir(ws)}（配色 {vis['name']} {THEMES['themes'][vis['name']]['label']}，"
              f"小红书署名「{vis['account'] or '没写'}」，公众号「{vis['wechat'] or '没写'}」）")
        if vis["avatar"] and not Path(vis["avatar"]).is_file():
            print(f"  ⚠ visual.json 里的头像找不到：{vis['avatar']}（不放头像也能出图）")
    except zm.UserError as e:
        print(f"  · {e}")
        print("  没有 IP 档案也能出图，用默认的青色配色、不带署名。")
    import zy_spend as sp
    print("  ✓ Hopkit 密钥已配置（只有 AI 背景图要用）" if sp.resolve_key() else
          "  · 没找到 Hopkit 密钥：文字卡片照常出；要 AI 背景图得先配置密钥")
    print("文字卡片在本机出图，不联网、不花钱；只有 bg（AI 背景图）会调用 Hopkit 并收费。")
    print("结论：" + ("可以出图。" if ok else "先装好浏览器再出图。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    pack = zm.resolve_pack(a.target)
    src = next((f for f in (pack / "platforms" / "xhs.md", pack / "draft.md") if f.is_file()), None)
    if not src:
        raise zm.UserError(f"{pack} 里没有 draft.md，也没有 platforms/xhs.md。先写主稿（zhiyan-style-writer）")
    ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    out = pack / IMG
    out.mkdir(exist_ok=True)
    f = out / SPEC
    title, _ = split_title(src.read_text(encoding="utf-8"))
    if f.exists():
        print(f"已有，没动：{f}")
    else:
        title_line = title if title and "待填写" not in title else "【待填写：封面标题，20 字以内】"
        f.write_text(SPEC_HEAD + f"""
## 封面

- 标题：{title_line}
- 重点：
- 角标：
- 副标题：
- 要点：【待填写：3 条以内，每条 12 字以内；不要可以删掉这一行】
- 背景：

## 卡片：【待填写：第一张卡片的标题】

【待填写：卡片内容】
""", encoding="utf-8")
        print(f"新建：{f}（标题取自 {src.relative_to(pack)}）")
    if ws:
        zm.remember_workspace(ws)
    print(f"内容包：{pack}")
    print("下一步：按 references/cards.md 填好封面和卡片，再运行 render。")
    return 0


# ---------------------------------------------------------------- render

def check_spec(pack: Path, cover: dict, cards: list[dict], ws: Path | None, only: str) -> list[tuple[str, str, str]]:
    items = []
    add = lambda *it: items.append(it)  # noqa: E731
    md = (pack / IMG / SPEC).read_text(encoding="utf-8")
    ph = zm.placeholders(zm.strip_comments(md))
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(ph)))
    if not cover["title"]:
        add("✗", "封面", "没写标题（「- 标题：……」）")
    elif zm.char_count(re.sub(r"[|｜]", "", cover["title"])) > 30:
        add("⚠", "封面", f"标题 {zm.char_count(re.sub(r'[|｜]', '', cover['title']))} 字，封面上太挤，20 字以内最好")
    if cover["junk"]:
        add("✗", "封面", f"有 {len(cover['junk'])} 行没认出来（「{cover['junk'][0][:20]}」…）：封面每项一行，"
            "写成「- 标题：……」「- 要点：……」，多条要点就写多行「- 要点：」")
    if cover["hl"] and not any(cover["hl"] in seg for seg in re.split(r"\s*[|｜]\s*", cover["title"])):
        if cover["hl"] in re.sub(r"\s*[|｜]\s*", "", cover["title"]):
            add("✗", "封面", f"重点「{cover['hl']}」跨了换行符「|」：只能在同一行里，改短一点或挪一下「|」")
        else:
            add("✗", "封面", f"重点「{cover['hl']}」在标题里找不到，要和标题里的字一模一样")
    if len(cover["points"]) > 4:
        add("⚠", "封面", f"要点 {len(cover['points'])} 条，封面只放前 4 条")
    if cover["bg"] and not (pack / IMG / cover["bg"]).is_file():
        add("✗", "背景", f"images/{cover['bg']} 不存在")
    if only != "公众号" and not cards:
        add("⚠", "卡片", "没有写卡片（「## 卡片：标题」），小红书只出封面")
    if only != "公众号" and len(cards) > 6:
        add("⚠", "卡片", f"写了 {len(cards)} 张，3–6 张最常见；内容少的几张可以合并")
    for c in cards:
        if not c["blocks"]:
            add("✗", "卡片", f"「{c['title']}」没有内容")
            continue
        body = "".join(b["text"] for b in c["blocks"])
        n = zm.char_count(body.replace("**", ""))
        if only != "公众号" and n < 60 and "待填写" not in body:
            add("⚠", "卡片", f"「{c['title']}」只有 {n} 字，一张显得空：先考虑和相邻的卡片合并；补内容只从主稿里取，不要为了凑字数自己加话")
    pd = zm.profile_dir(ws) if ws else None
    style_md = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    extra = [(f"主稿 {f.name}" if f.name == "draft.md" else f"平台 {f.name}", f.read_text(encoding="utf-8"))
             for f in [pack / "draft.md", *sorted((pack / "platforms").glob("*.md"))] if f.is_file()]
    text = spec_text(cover, cards)
    _, bad = ck.number_check(text, ck.source_units(pack, pd, extra))
    for s in bad:
        add("✗", "数字", f"{s} 在主稿、素材、档案里都没有。卡片不能加新数字")
    items += [i for i in ck.wording_items(text, style_md) if i[1] != "AI 腔"]
    return items


def cmd_render(a) -> int:
    pack = zm.resolve_pack(a.target)
    out = pack / IMG
    if not (out / SPEC).is_file():
        raise zm.UserError(f"{out / SPEC} 还没有，先运行 new")
    ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    cover, cards = parse_spec((out / SPEC).read_text(encoding="utf-8"))
    only = ck.norm_platform(a.only) if a.only else ""
    if only and only not in ("公众号", "小红书"):
        raise zm.UserError("--only 只能写 公众号 或 小红书")
    items = check_spec(pack, cover, cards, ws, only)
    order = {"✗": 0, "待": 1, "⚠": 2}
    items.sort(key=lambda i: order[i[0]])
    print(f"内容包：{pack}")
    for lv, wh, msg in items:
        print(f"  {lv} {wh}：{msg}")
    if any(i[0] in ("✗", "待") for i in items):
        print("结论：先把上面的 ✗ 和【待填写】改好，这次没有出图。")
        return 2

    vis = load_visual(ws)
    css, light, grid = theme_css(vis)
    tpl = TEMPLATE.read_text(encoding="utf-8")
    cv = dict(cover, bg=(out / cover["bg"]).resolve().as_uri() if cover["bg"] else "")
    base = {
        "light": light, "grid": grid, "crop": vis["t"].get("crop", "left"), "aiLabel": vis["ai_label"],
        "avatar": Path(vis["avatar"]).as_uri() if vis["avatar"] and Path(vis["avatar"]).is_file() else "",
        "account": vis["account"], "wechatAccount": vis["wechat"], "cover": cv,
    }
    pages = []
    if only != "小红书":
        pages.append(("wechat", 900, 383, dict(base, mode="wechat", out={
            "cover": str(out / "cover.png"), "square": str(out / "cover-1x1.png")})))
    if only != "公众号":
        for old in out.glob("xhs-[0-9][0-9].png"):
            old.unlink()
        pages.append(("xhs", 540, 720, dict(base, mode="xhs", withCover=not a.no_cover, cards=cards,
                                            out={"xhs": str(out / "xhs-NN.png")})))
    htmls = []
    for name, w, h, data in pages:
        html = tpl.replace("/*THEME*/", css).replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
        f = out / f"_{name}.html"
        f.write_text(html, encoding="utf-8")
        htmls.append({"html": str(f), "width": w, "height": h, "scale": 2})
    try:
        res = run_render({"pages": htmls}, out)
    finally:
        if not a.keep_html:
            for p in htmls:
                Path(p["html"]).unlink(missing_ok=True)

    x = 0
    files = []
    for pg in res["pages"]:
        if pg.get("error"):
            x += 1
            print(f"  ✗ 出图失败：{pg['error']}")
        for lv, msg in pg.get("warn", []):
            x += lv == "✗"
            print(f"  {lv} {msg}")
        files += pg["files"]
    print(f"出图（浏览器：{res['browser']}）：")
    for f in files:
        print(f"  {Path(f).relative_to(pack)}")
    if files:
        print("说明：cover.png 是公众号封面（2.35:1），cover-1x1.png 是转发到朋友圈和聊天时显示的 1:1；"
              "xhs-01.png 起是小红书，按顺序上传。")
    if cover["bg"] and vis["ai_label"]:
        print("背景是 AI 生成的，图上已标「AI 生成配图」；发布时平台如有「AI 生成内容」声明也请勾选。")
    w = sum(i[0] == "⚠" for i in items)
    print("结论：" + (f"有 {x} 处必须改（字被挡住或图片打不开），改完重新 render。" if x else
                     f"图都出好了；上面有 {w} 处 ⚠ 建议改完再 render 一次，然后请本人看一遍再发。" if w else
                     "图都出好了，请本人看一遍再发。"))
    return 2 if x else 0


# ---------------------------------------------------------------- profile-bg

def cmd_profile_bg(a) -> int:
    text, sub = a.text.strip(), (a.sub or "").strip()
    if not text:
        raise zm.UserError("--text 写背景图上的主文字，比如账号定位的一句话")
    plats = []
    for s in re.split(r"[,，、\s]+", a.platform or "小红书,视频号,B站"):
        if not s:
            continue
        k = {"b站": "B站", "bilibili": "B站", "哔哩哔哩": "B站", "微信视频号": "视频号", "xhs": "小红书", "红书": "小红书"}.get(s.lower(), s)
        if k not in PROFILE_BG:
            raise zm.UserError(f"主页背景图只做：{'、'.join(PROFILE_BG)}（抖音、公众号等不在这里做）")
        plats.append(k)
    ws = None
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError:
        pass
    pd = zm.profile_dir(ws) if ws else None
    out = pd / "背景图" if pd and pd.is_dir() else Path.cwd() / "主页背景图"
    bg = ""
    if a.bg:
        f = Path(a.bg).expanduser()
        if not f.is_absolute() and pd:
            f = next((x for x in (Path.cwd() / f, pd / f, out / f) if x.is_file()), f)
        if not f.is_file():
            raise zm.UserError(f"背景图片找不到：{a.bg}")
        bg = f.resolve().as_uri()

    items = []
    words = f"{text}\n{sub}"
    for m in dict.fromkeys(x.group(0) for x in _LEAD.finditer(words)):
        items.append(("✗", "导流", f"有「{m}」：主页不能留微信、手机号、二维码，会被清空资料或限流；想让人找到你，写「公众号同名」"))
    style_md = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    items += [i for i in ck.wording_items(words, style_md) if i[1] != "AI 腔"]
    if zm.char_count(text) > 20:
        items.append(("⚠", "主文字", f"{zm.char_count(text)} 字，背景图上一眼看不完，16 字以内最好"))
    print(f"放在：{out}")
    for lv, wh, msg in items:
        print(f"  {lv} {wh}：{msg}")
    if any(i[0] == "✗" for i in items):
        print("结论：先把上面的 ✗ 改好，这次没有出图。")
        return 2

    out.mkdir(parents=True, exist_ok=True)
    vis = load_visual(ws)
    css, light, grid = theme_css(vis)
    data = {"text": text, "sub": sub, "bg": bg, "grid": grid and not bg, "aiLabel": vis["ai_label"] and a.ai, "items": []}
    for k in plats:
        P = PROFILE_BG[k]
        w, h = P["px"]
        data["items"].append({"name": k, "w": w / 2, "h": h / 2, "safe": P["safe"], "align": P["align"], "font": P["font"], "lines": P.get("lines", 2),
                              "guide": "灰色区域可能被挡（示意，不是官方数据）", "out": str(out / f"{k}.png"),
                              "out_guide": str(out / f"{k}-遮挡示意.png")})
    html = PROFILE_TPL.read_text(encoding="utf-8").replace("/*THEME*/", css).replace(
        "/*DATA*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
    f = out / "_profile-bg.html"
    f.write_text(html, encoding="utf-8")
    try:
        res = run_render({"pages": [{"html": str(f), "width": max(PROFILE_BG[k]["px"][0] // 2 for k in plats), "height": 600, "scale": 2}]}, out)
    finally:
        f.unlink(missing_ok=True)
    x = 0
    for pg in res["pages"]:
        if pg.get("error"):
            x += 1
            print(f"  ✗ 出图失败：{pg['error']}")
        for lv, msg in pg.get("warn", []):
            x += lv == "✗"
            print(f"  {lv} {msg}")
    for k in plats:
        P = PROFILE_BG[k]
        print(f"  {k}：{k}.png（{P['px'][0]}×{P['px'][1]}）和 {k}-遮挡示意.png。{P['guide']}")
    print("尺寸：三个平台都没有公布官方尺寸，用的是第三方资料里最常见的值。上传时 App 会让你裁剪，"
          "传上去以后在手机上看一眼字有没有被挡，被挡了告诉我往哪边挪。")
    print("结论：" + (f"有 {x} 处必须改，改完再运行一次。" if x else "图都出好了，请本人看过再上传。"))
    return 2 if x else 0


# ---------------------------------------------------------------- bg（收费）

def cmd_bg(a) -> int:
    import zy_spend as sp
    pack = zm.resolve_pack(a.target)
    out = pack / IMG
    out.mkdir(exist_ok=True)
    model = a.model or DEFAULT_MODEL
    if model not in MODELS:
        raise zm.UserError(f"背景图可以用：{'、'.join(MODELS)}")
    size, eta = MODELS[model]
    prompt = a.prompt.strip()
    if len(prompt) < 6:
        raise zm.UserError("--prompt 写具体一点：画面里有什么、什么风格、什么色调")
    refs, ref_fp = [], []
    if a.with_me:
        if model != "seedream-5.0":
            raise zm.UserError("--with-me 只能用 seedream-5.0（带参考图只验证过它），去掉 --model 就行")
        ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
        ref, h = zm.character_ref(ws)
        refs, ref_fp, eta = [sp.file_data_uri(ref)], [h], "约 1 分钟"
    full = prompt + (WITH_ME if a.with_me else "") + BG_RULE
    if a.n > sp.MAX_PER_RUN:
        raise zm.UserError(f"一次最多 {sp.MAX_PER_RUN} 张；要更多先看看这几张")
    led = sp.Ledger(pack, SKILL)
    fps = [sp.fingerprint(model, full, size, *ref_fp, str(i)) for i in range(1, a.n + 1)]
    have = {i: led.done_files(fp, pack) for i, fp in enumerate(fps, 1)}
    sample = not have[1]
    want = [1] if sample else [i for i in range(1, a.n + 1) if not have[i]]
    print(f"内容包：{pack}")
    print(f"模型 {model}，{size}，每张{eta}")
    if a.with_me:
        print(f"带上 IP 形象：{ref.name}（作参考图发给模型服务）")
    for i, fs in have.items():
        if fs:
            print(f"  第 {i} 张已有：{fs[-1].relative_to(pack)}（不再生成、不再扣费）")
    for i in want:
        last = led.last(fps[i - 1])
        if last and last["状态"] == sp.TIMEOUT and not a.retry:
            print(f"✗ 第 {i} 张上次{last['状态']}（{last['时间']}）。上游可能已经扣费，不会自动重来。")
            print("请本人到 Hopkit 控制台的「使用日志」看那次有没有扣费；确认要重新生成，原命令加 --retry。")
            return 3
    if not want:
        print("要的几张都已经有了，没有调用、没有扣费。")
        return 0
    if sample and a.n > 1:
        print(f"这个提示词还没出过图：先出 1 张样张，本人看过满意，再用 --n {a.n} 出剩下的。")
    unit, src = sp.unit_price(model)
    if unit is None:
        raise zm.UserError(f"查不到 {model} 的价格，换一个模型")
    hi = unit * len(want)
    print(f"报价：{len(want)} 张 × {sp.money(unit)}（{src}）= {sp.money(hi)}")
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：在 Hopkit 控制台建一个，按技能说明配置好再来")
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  {where}约 {sp.money(info['balance'])}")
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    made, extra = [], []
    for i in want:
        fp = fps[i - 1]
        print(f"生成第 {i} 张…", flush=True)
        try:
            data, *more = sp.generate_images(model, full, size, key, refs=refs)
        except sp.SpendError as e:
            led.add("背景图", model, 1, unit, e.status, "", fp, str(e))
            print(f"✗ 第 {i} 张{e.status}：{e}")
            if e.status == sp.TIMEOUT:
                print("上游可能已经扣费，不自动重来。请本人到 Hopkit 控制台「使用日志」看看；要重来加 --retry。")
            break

        def bg_file(ext: str) -> Path:
            k = 1
            while any((out / f"bg-{k:02d}{e}").exists() for e in (ext, ".png", ".jpg", ".webp")):
                k += 1
            return out / f"bg-{k:02d}{ext}"

        f = bg_file(sp.image_ext(data))
        f.write_bytes(data)
        rel = f.relative_to(pack).as_posix()
        note = ("带形象｜" if a.with_me else "") + prompt[:60]
        led.add("背景图", model, 1, unit, sp.OK, rel, fp, note)
        made.append(f)
        print(f"  ✓ {rel}")
        extra += sp.keep_extras(more, lambda k, ext: bg_file(ext), led, "背景图", model, unit, fp, pack, note)
    used = sp.spent(sp.BASE_URL, key, info, expect=bool(made))
    ok, to = led.total()
    if used is not None:
        mine = unit * (len(made) + len(extra))
        note = "" if used - mine < 0.005 else (
            f"；这期间同一个密钥上的其他用量（比如 Codex 本身的对话）也算在里面，出图本身按标价是 {sp.money(mine)}")
        print(f"这次实际扣费 {sp.money(used)}（按平台记账{note}）。")
    print(f"这个内容包累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path.name}。")
    if made:
        print(f"用法：在 images/{SPEC} 的封面里写「- 背景：{made[0].name}」，再运行 render。")
        if sample:
            print("这是样张。本人满意就用它；想多几张备选，原命令加 --n 2～4 --confirm。")
    return 0 if made else 1


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="cover_card.py", description="封面和文字卡片")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查浏览器和档案")
    s.add_argument("--workspace")
    s = sub.add_parser("new", help="建 images/cards.md")
    s.add_argument("target", help="内容包文件夹")
    s.add_argument("--workspace")
    s = sub.add_parser("render", help="按 cards.md 出图")
    s.add_argument("target", help="内容包文件夹")
    s.add_argument("--only", help="只出 公众号 或 小红书")
    s.add_argument("--no-cover", action="store_true", help="小红书不出封面，只出卡片")
    s.add_argument("--keep-html", action="store_true", help=argparse.SUPPRESS)
    s.add_argument("--workspace")
    s = sub.add_parser("bg", help="AI 生成封面背景图（收费）")
    s.add_argument("target", help="内容包文件夹")
    s.add_argument("--prompt", required=True, help="画面描述")
    s.add_argument("--model", help=f"{' / '.join(MODELS)}，默认 {DEFAULT_MODEL}")
    s.add_argument("--n", type=int, default=1, help="要几张（第一次只出 1 张样张）")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="上次超时、本人看过使用日志后，确认要重新生成")
    s.add_argument("--with-me", action="store_true", help="画上 IP 形象（zhiyan-ip-avatar 定稿），只用 seedream-5.0")
    s.add_argument("--workspace", help="放 IP档案 的文件夹（--with-me 时用）")
    s = sub.add_parser("profile-bg", help="账号主页背景图（小红书、视频号、B 站）")
    s.add_argument("--text", required=True, help="主文字，16 字以内最好")
    s.add_argument("--sub", help="小字，比如「公众号同名」")
    s.add_argument("--platform", help="小红书、视频号、B站，逗号隔开；默认三个都出")
    s.add_argument("--bg", help="底图（本人的照片，或 bg 生成的图）；不写就用配色的纯色底")
    s.add_argument("--ai", action="store_true", help="底图是 AI 生成的：图上标「AI 生成配图」")
    s.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "new": cmd_new, "render": cmd_render, "bg": cmd_bg, "profile-bg": cmd_profile_bg}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
