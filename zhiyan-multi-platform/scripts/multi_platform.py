#!/usr/bin/env python3
"""zhiyan-multi-platform：一稿多发的程序部分（纯标准库）。

子命令：
  doctor                                检查运行环境和 IP 档案
  new  内容包或文章 [--to 平台...]        在内容包的 platforms/ 建各平台骨架；给的是单篇文章就先建内容包
  check 内容包                           核对各平台版本：字数、用语、数字是否都来自主稿和素材、平台规矩；
                                        公众号版本另外生成可以直接粘贴进公众号编辑器的 wechat.html
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from html import escape
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))
OUT = "platforms"
REPORT = "platforms-check.md"
FILES = {"小红书": "xhs.md", "公众号": "wechat.md", "知乎": "zhihu.md", "口播": "talk-script.md"}
TALK_CPM = 250  # 口播每分钟大约念多少字
XHS_TAGS = (3, 10)
DIGEST_MAX = 120
SERIF = "'Songti SC','STSong','SimSun','Noto Serif CJK SC',serif"
XHS_RISK = re.compile(r"https?://|www\.|\.com\b|\.cn\b|微信号?|[vV][xX]|wx号|加我|私信(我)?领|扫码|二维码|公众号[:：「]")
SKELETON = {
    "小红书": "# 【待填写：标题，4–20 字】\n\n<!-- 标题备选：按 references/platforms.md「标题写法」每种写一个，本人挑一个放进第一行。\n结论先行：\n数字：\n反差：\n提问：\n点名人群：\n-->\n\n【待填写：正文，300–800 字，第一句就是钩子】\n\n#【待填写：标签】\n",
    "公众号": "# 【待填写：标题】\n\n<!-- 标题备选：按 references/platforms.md「标题写法」每种写一个，本人挑一个放进第一行。\n结论先行：\n数字：\n反差：\n提问：\n点名人群：\n-->\n\n摘要：【待填写：转发时显示的一句话，120 字以内】\n\n【待填写：正文，用 ## 分小标题】\n",
    "知乎": "# 【待填写：问题或标题】\n\n【待填写：第一段直接回答】\n",
    "口播": "# 【待填写：标题】\n\n时长：【待填写：如 1 分钟】\n\n【待填写：口播稿，一句一行】\n",
}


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


def draft_text(pack: Path) -> str:
    md = (pack / "draft.md").read_text(encoding="utf-8")
    return re.split(r"^##\s*写作依据\s*$", md, maxsplit=1, flags=re.M)[0]


def load_visual(ws: Path | None) -> dict:
    vis = {}
    if ws and (zm.profile_dir(ws) / "visual.json").exists():
        try:
            vis = json.loads((zm.profile_dir(ws) / "visual.json").read_text(encoding="utf-8"))
        except ValueError:
            vis = {}
    theme = THEMES["themes"].get(vis.get("theme") or "teal") or THEMES["themes"]["teal"]
    color = dict(theme)
    if re.fullmatch(r"#[0-9A-Fa-f]{6}", vis.get("primary") or ""):
        color["primary"] = vis["primary"]
    return {"color": color, "font": vis.get("font") or "sans", "author": vis.get("author") or "",
            "account": platform_account(ws, "公众号") or vis.get("account") or "", "footer": vis.get("footer") or ""}


def platform_account(ws: Path | None, platform: str) -> str:
    """profile.md「平台」表里这个平台的账号名。"""
    f = zm.profile_dir(ws) / "profile.md" if ws else None
    if not f or not f.exists():
        return ""
    sec = zm.find_section(zm.sections(zm.strip_comments(f.read_text(encoding="utf-8"))), "平台") or ""
    for ln in sec.splitlines():
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[0] == platform and cells[1] and "待填写" not in cells[1]:
            return cells[1]
    return ""


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        ws = zm.find_workspace(a.workspace)
        print(f"  ✓ IP 档案：{zm.profile_dir(ws)}")
    except zm.UserError as e:
        print(f"  · {e}")
        print("  没有 IP 档案也能改写，但不能查本人不用的说法，公众号排版用默认配色。")
    print("程序只在本机读写文件，不联网、不上传。")
    print("结论：可以改写。")
    return 0


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    p = Path(a.target).expanduser().resolve()
    if p.is_file() and p.name != "draft.md":
        ws = zm.find_workspace(a.workspace)
        text = zm.read_doc(p).strip()
        if zm.char_count(text) < 50:
            raise zm.UserError(f"{p.name} 只读到 {zm.char_count(text)} 字，不像一篇文章")
        lib = ws / zm.LIBRARY_DIR
        lib.mkdir(exist_ok=True)
        pack = zm.unique(lib / f"{dt.date.today().isoformat()}-{zm.safe_name(p.stem, 20)}")
        (pack / ck.SRC_DIR).mkdir(parents=True)
        if not text.startswith("# "):
            text = f"# {p.stem}\n\n{text}"
        (pack / "draft.md").write_text(text + "\n", encoding="utf-8")
        (pack / "brief.md").write_text(f"# {p.stem}\n\n- 主稿：从 {p} 复制，原件没改\n", encoding="utf-8")
        print(f"已建内容包：{pack}（主稿复制自 {p.name}）")
    else:
        pack = zm.resolve_pack(str(p))
        if not (pack / "draft.md").is_file():
            raise zm.UserError(f"{pack} 里没有 draft.md。先用 zhiyan-style-writer 写主稿，或直接给一篇文章文件")
        ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    title, body = split_title(draft_text(pack))
    if zm.placeholders(body) and zm.char_count(body) < 50:
        raise zm.UserError("主稿 draft.md 还没写完，先写完再改成各平台版本")
    targets = [ck.norm_platform(t) for t in (a.to or list(FILES))]
    bad = [t for t in targets if t not in FILES]
    if bad:
        raise zm.UserError(f"一稿多发支持：{'、'.join(FILES)}；「{'、'.join(bad)}」不用改写")
    out = pack / OUT
    out.mkdir(exist_ok=True)
    made, kept = [], []
    for t in dict.fromkeys(targets):
        f = out / FILES[t]
        if f.exists():
            kept.append(f.name)
        else:
            f.write_text(SKELETON[t], encoding="utf-8")
            made.append(f.name)
    if ws:
        zm.remember_workspace(ws)
    print(f"内容包：{pack}")
    print(f"主稿：{title or '（没有标题）'}，正文 {zm.char_count(body)} 字")
    if made:
        print(f"新建：{OUT}/" + f"、{OUT}/".join(made))
    if kept:
        print(f"已有，没动：{'、'.join(kept)}")
    print("下一步：按 references/platforms.md 把主稿改写进各平台文件，再运行 check。")
    return 0


# ---------------------------------------------------------------- 公众号排版

def _inline(s: str, c: dict) -> str:
    s = escape(s)
    s = re.sub(r"\*\*(.+?)\*\*", rf'<strong style="color:{c["primary"]};font-weight:bold;">\1</strong>', s)
    s = re.sub(r"`([^`]+)`", r'<code style="padding:0 4px;background:#F2F3F5;border-radius:3px;font-size:14px;">\1</code>', s)
    return re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1（\2）", s)


def wechat_html(body: str, vis: dict, images: Path) -> str:
    c = vis["color"]
    family = SERIF if vis["font"] == "serif" else ""
    S = {
        "wrap": f"font-size:15px;line-height:1.85;color:{c['ink']};letter-spacing:0.5px;" + (f"font-family:{family};" if family else ""),
        "p": "margin:0 0 16px;text-align:justify;",
        "h2": f"margin:32px 0 14px;padding-left:10px;border-left:4px solid {c['primary']};font-size:18px;font-weight:bold;color:{c['ink']};line-height:1.5;",
        "h3": f"margin:24px 0 10px;font-size:16px;font-weight:bold;color:{c['primary']};",
        "quote": f"margin:0 0 16px;padding:12px 16px;background:{c['primary_soft']};border-radius:6px;color:{c['ink_2']};font-size:14px;",
        "li": "margin:0 0 8px;",
        "ul": "margin:0 0 16px;padding-left:22px;",
        "img": "display:block;width:100%;height:auto;margin:0 0 16px;border-radius:6px;",
        "hr": f"margin:28px 0;border:0;border-top:1px solid {c['line']};",
        "foot": f"margin:36px 0 0;padding-top:14px;border-top:1px solid {c['line']};font-size:13px;color:{c['ink_3']};line-height:1.8;",
    }
    out = [f'<section style="{S["wrap"]}">']
    para: list[str] = []
    lst: tuple[str, list[str]] | None = None

    def flush():
        nonlocal para, lst
        if para:
            out.append(f'<p style="{S["p"]}">{_inline("".join(para), c)}</p>')
            para = []
        if lst:
            tag, its = lst
            out.append(f'<{tag} style="{S["ul"]}">' + "".join(f'<li style="{S["li"]}">{_inline(i, c)}</li>' for i in its) + f"</{tag}>")
            lst = None

    for ln in body.splitlines():
        t = ln.strip()
        if not t:
            flush()
            continue
        m = re.match(r"^(#{2,4})\s+(.+)$", t)
        if m:
            flush()
            out.append(f'<h{len(m.group(1))} style="{S["h2" if len(m.group(1)) == 2 else "h3"]}">{_inline(m.group(2), c)}</h{len(m.group(1))}>')
            continue
        m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", t)
        if m:
            flush()
            src = m.group(2)
            if not re.match(r"https?://", src):
                src = (images / src).resolve().as_uri() if (images / src).exists() else src
            out.append(f'<img src="{escape(src)}" alt="{escape(m.group(1))}" style="{S["img"]}"/>')
            continue
        if re.fullmatch(r"-{3,}|\*{3,}", t):
            flush()
            out.append(f'<hr style="{S["hr"]}"/>')
            continue
        if t.startswith(">"):
            flush()
            out.append(f'<p style="{S["quote"]}">{_inline(t.lstrip("> "), c)}</p>')
            continue
        m = re.match(r"^([-*+]|\d+[.)、])\s+(.+)$", t)
        if m:
            if para:
                flush()
            tag = "ol" if m.group(1)[0].isdigit() else "ul"
            if lst and lst[0] != tag:
                flush()
            lst = lst or (tag, [])
            lst[1].append(m.group(2))
            continue
        if lst:
            flush()
        para.append(t)
    flush()
    if vis["footer"] or vis["account"]:
        foot = escape(vis["footer"] or f"关注「{vis['account']}」")
        out.append(f'<p style="{S["foot"]}">{foot}</p>')
    out.append("</section>")
    return "\n".join(out)


def wechat_page(title: str, digest: str, article: str, vis: dict) -> str:
    by = " · ".join(x for x in (vis["author"], vis["account"]) if x)
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>{escape(title)}</title></head>
<body style="margin:0;background:#EDEDED;font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif">
<div style="max-width:460px;margin:0 auto;padding:14px 16px;background:#FFF8E6;font-size:13px;line-height:1.7;color:#664D03">
用法：点下面的按钮复制正文，到公众号后台「新的创作 → 文章」的正文里粘贴。标题和摘要另外填：<br>
标题：{escape(title)}<br>摘要：{escape(digest) or "（没写）"}<br>
本地图片不会跟着粘贴过去，要在编辑器里重新插入。
<br><button onclick="copyIt()" style="margin-top:8px;padding:6px 16px;font-size:14px">复制正文</button> <span id="ok"></span>
</div>
<div style="max-width:460px;margin:0 auto;background:#fff;padding:20px 16px 40px">
<h1 style="font-size:21px;line-height:1.4;margin:0 0 6px">{escape(title)}</h1>
<p style="color:#576B95;font-size:14px;margin:0 0 20px">{escape(by)}</p>
<div id="article">
{article}
</div></div>
<script>
function copyIt() {{
  var r = document.createRange(); r.selectNodeContents(document.getElementById('article'));
  var s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
  var ok = document.execCommand('copy'); s.removeAllRanges();
  document.getElementById('ok').textContent = ok ? '已复制' : '没复制成功，请手动全选正文复制';
}}
</script></body></html>
"""


# ---------------------------------------------------------------- check

def check_one(platform: str, f: Path, units: list, style_md: str) -> tuple[list, dict]:
    md = f.read_text(encoding="utf-8")
    title, body = split_title(md)
    items: list[tuple[str, str, str]] = []
    info: dict = {"标题": title}
    add = lambda *it: items.append(it)  # noqa: E731

    if platform == "小红书":
        tag_lines = [ln for ln in body.splitlines() if re.fullmatch(r"\s*(#[^\s#]+\s*)+", ln)]
        tags = [t for ln in tag_lines for t in re.findall(r"#([^\s#]+)", ln)]
        info["标签"] = tags
        if not zm.placeholders(" ".join(tags)) and not XHS_TAGS[0] <= len(tags) <= XHS_TAGS[1]:
            add("⚠", "标签", f"{len(tags)} 个，建议 {XHS_TAGS[0]}–{XHS_TAGS[1]} 个，单独一行写在最后，如「#读博 #科研工具」")
        hits = list(dict.fromkeys(m.group(0) for m in XHS_RISK.finditer(body)))
        if hits:
            add("⚠", "导流", f"出现了「{'」「'.join(hits)}」：小红书正文里放链接、微信号、引导私信领资料会被限流")
    if platform == "公众号":
        m = re.search(r"^摘要[：:]\s*(.*)$", body, flags=re.M)
        digest = m.group(1).strip() if m else ""
        info["摘要"] = digest
        if m:
            body = (body[:m.start()] + body[m.end():]).strip()
        if not digest:
            add("⚠", "摘要", "没写摘要。正文前面单独一行「摘要：……」，转发时显示")
        elif zm.char_count(digest) > DIGEST_MAX and "待填写" not in digest:
            add("✗", "摘要", f"{zm.char_count(digest)} 字，公众号摘要最多 {DIGEST_MAX} 字")
    if platform == "口播":
        m = re.search(r"^时长[：:]\s*(.*)$", body, flags=re.M)
        if m:
            body = (body[:m.start()] + body[m.end():]).strip()
        # zhiyan-talk-script 的写法：「## 开头」这类小标题只分段不念，**词** 是提词器里的重读
        body = re.sub(r"^#{2,6}\s.*$", "", body, flags=re.M).replace("**", "").strip()
        n = zm.char_count(ck.PH.sub("", body))
        info["时长"] = f"约 {n / TALK_CPM:.1f} 分钟（按每分钟 {TALK_CPM} 字）"
        mm = re.search(r"(\d+(?:\.\d+)?)\s*分钟", m.group(1) if m and "待填写" not in m.group(1) else "")
        if mm and abs(n / TALK_CPM - float(mm.group(1))) > max(0.5, float(mm.group(1)) * 0.25):
            add("⚠", "时长", f"目标 {mm.group(1)} 分钟，稿子 {n} 字大约念 {n / TALK_CPM:.1f} 分钟")
        longs = [s for s in zm.sentences(body) if zm.body_len(s) > 30]
        if longs:
            add("⚠", "口语", f"{len(longs)} 句超过 30 字，念起来喘不过气：" + "；".join(s[:20] + "…" for s in longs[:3]))
        marks = sorted(set(re.findall(r"[（）()【】\[\]|*#/]", re.sub(r"【待填写[^】]*】", "", body))))
        if marks:
            add("⚠", "口语", f"有念不出来的符号 {' '.join(marks)}：括号里的话改成直接说或删掉，「mol/L」这类单位写成念法（摩尔每升）")

    bl = zm.char_count(body)
    info["正文字数"] = bl
    if not title or "待填写" in title:
        add("✗", "标题", "还没有标题（第一行写「# 标题」）")
    if zm.char_count(ck.PH.sub("", body)) < 30:
        add("✗", "正文", "还没写")
    else:
        items += ck.length_items(platform, title, bl)
    items += ck.wording_items(f"{title}\n\n{body}", style_md)
    ok, bad = ck.number_check(f"{title}\n\n{body}", units)
    for s in bad:
        add("✗", "数字", f"{s} 在主稿、素材、档案里都没有。改写不能加新数字，照主稿改")
    info["数字核对"] = ok
    ph = zm.placeholders(md)
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(ph)))
    info["正文"] = body
    return items, info


def cmd_check(a) -> int:
    pack = zm.resolve_pack(a.target)
    out = pack / OUT
    present = [(t, out / fn) for t, fn in FILES.items() if (out / fn).is_file()]
    if not present:
        raise zm.UserError(f"{out} 里还没有平台文件，先运行 new")
    ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    pd = zm.profile_dir(ws) if ws else None
    style_md = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    extra = [("主稿 draft.md", (pack / "draft.md").read_text(encoding="utf-8"))] if (pack / "draft.md").exists() else []
    units = ck.source_units(pack, pd, extra)
    vis = load_visual(ws)
    names = {"✗": "✗ 必须改", "待": "待 本人补", "⚠": "⚠ 建议改", "确认": "需人工确认"}
    order = {"✗": 0, "待": 1, "⚠": 2, "确认": 3}

    rep = ["# 各平台版本核对", ""]
    total_x = 0
    any_todo = False
    print(f"内容包：{pack}")
    for platform, f in present:
        items, info = check_one(platform, f, units, style_md)
        items.sort(key=lambda i: order[i[0]])
        x = sum(i[0] == "✗" for i in items)
        total_x += x
        any_todo |= any(i[0] == "待" for i in items)
        w = sum(i[0] == "⚠" for i in items)
        verdict = f"有 {x} 处必须改" if x else ("还有【待填写】" if any(i[0] == "待" for i in items) else "可以发" + (f"，另有 {w} 处建议改" if w else ""))
        extra_info = "；".join(f"{k} {v}" for k, v in (("时长", info.get("时长")), ("标签", len(info.get("标签", [])) if "标签" in info else None)) if v is not None)
        head = f"{platform}（{f.name}）：{verdict}。标题 {zm.char_count(info['标题'])} 字，正文 {info['正文字数']} 字" + (f"，{extra_info}" if extra_info else "")
        print(head)
        for lv, wh, msg in items:
            print(f"  {names[lv].split()[0]} {wh}：{msg}")
        rep += [f"## {platform}（{f.name}）", "", f"结论：**{verdict}**。标题 {zm.char_count(info['标题'])} 字，正文 {info['正文字数']} 字" + (f"，{extra_info}" if extra_info else "") + "。", ""]
        rep += [f"- {names[lv]} · {wh}：{msg}" for lv, wh, msg in items] or ["- 没有问题"]
        if info["数字核对"]:
            rep += ["", "数字出处：" + "；".join(f"{s}（{'、'.join(locs[:2])}）" for s, locs in info["数字核对"])]
        rep.append("")
        if platform == "公众号" and not x and info["正文字数"] >= 30:
            html = wechat_page(info["标题"], info.get("摘要", ""), wechat_html(info["正文"], vis, pack / "images"), vis)
            (out / "wechat.html").write_text(html, encoding="utf-8")
            print(f"  公众号排版：{out / 'wechat.html'}（浏览器打开，点「复制正文」粘贴进公众号编辑器）")
            rep += [f"公众号排版：{OUT}/wechat.html", ""]
        elif platform == "公众号" and (out / "wechat.html").exists():
            # 上一版的排版和现在的 wechat.md 对不上了，留着会被当成新的粘进公众号
            (out / "wechat.html").unlink()
            print("  公众号排版：有必须改的，先删掉了上一版 wechat.html；改好再 check 会重新生成")
            rep += ["公众号排版：有必须改的，上一版 wechat.html 已删掉，改好再 check 重新生成", ""]
    missing = [t for t in FILES if t not in dict(present)]
    if missing:
        rep += [f"没做的平台：{'、'.join(missing)}", ""]
    no = ck.profile_limits(pd)
    if no:
        rep += ["需人工确认：档案里写了不写 / 不能公开：" + "；".join(no) + "。请确认各版本都没碰到", ""]
        print(f"需人工确认：档案里写了不写 / 不能公开：{'；'.join(no)}")
    rep += ["程序只核对字数、用语、数字出处和平台规矩，不证明内容对。发布前请本人看一遍。"]
    (out / REPORT).write_text("\n".join(rep) + "\n", encoding="utf-8")
    total = f"有 {total_x} 处必须改" if total_x else ("还有【待填写】" if any_todo else "各版本都可以交给本人看了")
    print(f"结论：{total}。核对报告：{out / REPORT}")
    return 2 if total_x else 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="multi_platform.py", description="一稿多发：建各平台骨架、核对、公众号排版")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查运行环境")
    s.add_argument("--workspace")
    s = sub.add_parser("new", help="建各平台骨架")
    s.add_argument("target", help="内容包文件夹，或一篇文章（.md / .txt / .docx / .html）")
    s.add_argument("--to", nargs="+", help="小红书 公众号 知乎 口播，默认全部")
    s.add_argument("--workspace")
    s = sub.add_parser("check", help="核对各平台版本")
    s.add_argument("target", help="内容包文件夹")
    s.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "new": cmd_new, "check": cmd_check}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
