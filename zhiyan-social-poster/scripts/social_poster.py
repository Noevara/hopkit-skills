#!/usr/bin/env python3
"""zhiyan-social-poster：营销海报（活动、课程、朋友圈图、视频封面），一次出多种尺寸（纯标准库，出图用本机 Chrome / Edge）。

子命令：
  doctor                         检查浏览器、IP 档案、密钥
  new    "名字" [--kind 课程海报]  在 自媒体/海报/ 下建海报文件夹和 poster.md
  check  海报文件夹               只核对文字（广告法、承诺、价格、日期、数字出处），不出图
  render 海报文件夹               核对后按 poster.md 出各尺寸 PNG；不调模型、不花钱
  bg     海报文件夹 --prompt …    AI 生成背景图（收费）：先报价，加 --confirm 才生成；第一次只出 1 张样张
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sp_check as sc  # noqa: E402
import zy_media as zm  # noqa: E402

SKILL = "zhiyan-social-poster"
THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))
TEMPLATE = HERE.parent / "assets" / "poster.html"
POSTER_DIR = "海报"
SPEC = "poster.md"
FACTS = "资料.md"
SANS = "'PingFang SC','Hiragino Sans GB','Microsoft YaHei','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
SERIF = "'Songti SC','STSong','SimSun','Noto Serif CJK SC','Source Han Serif SC',serif"
MODELS = {
    "seedream-5.0": ("2048x2048", "约 30 秒"),
    "nano-banana-2": ("1024x1024", "约 20 秒"),
    "nano-banana-pro": ("1024x1024", "约 40 秒"),
    "gpt-image-2-count": ("1024x1024", "约 2 分钟，偶尔超时"),
}
DEFAULT_MODEL = "seedream-5.0"
WITH_ME = "。画面里的人物就是参考图里的卡通形象：长相、发型、眼镜、衣服、画风都和参考图一致，只画这一个人，不要写实"
BG_RULE = "，纯背景插画，画面里不要出现任何文字、字母、数字、logo、水印、二维码，主体放在下方或右侧，上方和左侧留出大片干净的空白给文字"

SPEC_HEAD = """# 海报

<!--
每项一行，写成「- 项：内容」；不要的项整行删掉。
  类型：活动海报 / 课程海报 / 朋友圈图 / 视频封面
  尺寸：竖版（9:16）、小红书（3:4）、方图（1:1）、横版（16:9），可写多个，用顿号隔开；不写按类型默认
  标题 必填，想在哪里换行就插「|」；重点 是标题里要换颜色的几个字（和标题一字不差，不能跨「|」）
  要点 最多 4 条，每条一行、12 字以内；小红书、横版放前 3 条，方图有报名信息时不放要点
  时间、地点、主讲、价格、原价、名额、行动、底部 是报名信息，照本人给的写，程序会交给本人逐项确认
  二维码、照片、背景 写这个文件夹里的图片文件名（二维码用本人自己的报名码或公众号码）
  视频封面只用 标题、重点、角标、副标题、要点、照片、背景，其他不放
数字（学员人数、通过率、几年经验）要在 资料.md 或 IP 档案里找得到，render 会核对。
-->
"""
TEMPLATES = {
    "活动海报": """- 类型：活动海报
- 尺寸：竖版、方图、小红书
- 标题：【待填写：活动主题，16 字以内】
- 重点：
- 角标：【待填写：如 线上直播 / 免费分享会；不要可删】
- 副标题：
- 要点：【待填写：听完能带走什么，3 条以内；不要可删】
- 时间：【待填写：如 11月8日（周六）20:00】
- 地点：【待填写：如 腾讯会议 / 视频号直播 / 某某咖啡馆】
- 主讲：{who}
- 行动：【待填写：如 扫码报名】
- 二维码：【待填写：二维码图片文件名，如 qr.png】
""",
    "课程海报": """- 类型：课程海报
- 尺寸：竖版、方图、小红书
- 标题：【待填写：课程名，16 字以内】
- 重点：
- 角标：【待填写：如 第 2 期 / 6 节直播课；不要可删】
- 副标题：【待填写：一句话讲清楚给谁、解决什么】
- 要点：【待填写：学完会什么，3 条以内】
- 时间：【待填写：如 11月15日起 每周六 20:00】
- 主讲：{who}
- 价格：【待填写：如 ¥199；免费写「免费」】
- 行动：【待填写：如 扫码报名】
- 二维码：【待填写：二维码图片文件名】
""",
    "朋友圈图": """- 类型：朋友圈图
- 尺寸：方图、竖版
- 标题：【待填写：一句话，16 字以内】
- 重点：
- 副标题：
- 要点：
- 行动：
""",
    "视频封面": """- 类型：视频封面
- 尺寸：竖版、小红书、横版
- 标题：【待填写：封面大字，12 字以内最好】
- 重点：
- 角标：
- 副标题：
- 照片：【待填写：本人照片文件名，不要可删】
""",
}


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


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


# ---------------------------------------------------------------- 档案和配色（和 cover-card 同一套）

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
    return {"name": name, "t": t, "font": SERIF if vis.get("font") == "serif" else SANS,
            "author": vis.get("author") or "", "account": vis.get("account") or "",
            "avatar": avatar, "ai_label": vis.get("ai_label", True) is not False}


def theme_css(vis: dict) -> tuple[str, bool, bool]:
    t = vis["t"]
    light = t["hero_fg"].upper() not in ("#FFF", "#FFFFFF")
    v = {
        "font": vis["font"], "ink": t["ink"], "ink2": t["ink_2"], "ink3": t["ink_3"],
        "primary": t["primary"], "primary2": t["primary_2"], "soft": t["primary_soft"], "bg": t["bg"], "line": t["line"],
        "hero-bg": t["hero_bg"], "hero-fg": t["hero_fg"],
        "hero-fg2": t["ink_2"] if light else "rgba(255,255,255,.82)",
        "accent": t["hero_accent"], "mark": t["primary_2"] + "55", "grid": t["hero_grid"],
        "pill-bg": t["primary"] if light else t["hero_accent"], "pill-fg": "#FFFFFF" if light else t["ink"],
        "veil": "rgba(255,255,255,.9)" if light else "rgba(10,14,24,.74)",
        "veil0": "rgba(255,255,255,0)" if light else "rgba(10,14,24,0)",
    }
    return " ".join(f"--{k}: {val};" for k, val in v.items()), light, t.get("cover") == "grid"


# ---------------------------------------------------------------- 文件夹

def resolve_folder(arg: str) -> Path:
    p = Path(arg).expanduser()
    if p.is_file():
        p = p.parent
    if p.is_dir():
        return p.resolve()
    try:
        root = zm.find_workspace() / POSTER_DIR
    except zm.UserError:
        root = None
    hits = sorted(d for d in root.iterdir() if d.is_dir() and arg in d.name) if root and root.is_dir() else []
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise zm.UserError(f"「{arg}」对上了 {len(hits)} 个海报文件夹：{'、'.join(h.name for h in hits)}；写完整一点")
    raise zm.UserError(f"找不到海报文件夹：{arg}")


def load(folder: Path) -> tuple[str, dict, Path | None]:
    f = folder / SPEC
    if not f.is_file():
        raise zm.UserError(f"{f} 还没有，先运行 new")
    ws = None
    for up in [folder.parent, *folder.parents]:
        if (up / zm.PROFILE_DIR).is_dir():
            ws = up
            break
    if ws is None:
        try:
            ws = zm.find_workspace()
        except zm.UserError:
            ws = None
    md = f.read_text(encoding="utf-8")
    return md, sc.parse(md), ws


def report(items, ask) -> int:
    order = {"✗": 0, "待": 1, "⚠": 2, "·": 3}
    items = sorted(items, key=lambda i: order[i[0]])
    for lv, wh, msg in items:
        print(f"  {lv} {wh}：{msg}")
    if ask:
        print("发之前本人确认：")
        for a in ask:
            print(f"  □ {a}")
    return sum(i[0] in ("✗", "待") for i in items)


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
              f"署名「{vis['account'] or '没写'}」）")
        root = ws / POSTER_DIR
        n = sum(1 for d in root.iterdir() if (d / SPEC).is_file()) if root.is_dir() else 0
        print(f"  · 海报文件夹：{root}（{n} 张）")
    except zm.UserError as e:
        print(f"  · {e}")
        print("  没有 IP 档案也能做海报，用默认的青色配色、不带署名；海报文件夹建在当前文件夹下。")
    import zy_spend as sp
    print("  ✓ Hopkit 密钥已配置（只有 AI 背景图要用）" if sp.resolve_key() else
          "  · 没找到 Hopkit 密钥：海报照常出；要 AI 背景图得先配置密钥")
    print("海报在本机出图，不联网、不花钱；只有 bg（AI 背景图）会调用 Hopkit 并收费。")
    print("结论：" + ("可以出图。" if ok else "先装好浏览器再出图。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    kind = sc.norm_kind(a.kind or "活动海报")
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError:
        ws = None
    root = (ws / POSTER_DIR) if ws else Path.cwd() / POSTER_DIR
    folder = root / f"{dt.date.today():%Y-%m-%d}-{zm.safe_name(a.name)}"
    if (folder / SPEC).exists():
        print(f"已有，没动：{folder / SPEC}")
    else:
        folder.mkdir(parents=True, exist_ok=True)
        vis = load_visual(ws)
        who = vis["author"] or "【待填写：主讲人称呼和一句头衔；不要可删】"
        (folder / SPEC).write_text(SPEC_HEAD + "\n" + TEMPLATES[kind].format(who=who), encoding="utf-8")
        if not (folder / FACTS).exists():
            (folder / FACTS).write_text(
                "# 资料\n\n<!-- 本人给的课程介绍、往期学员数、通过率、报名页文字等原话贴在这里。"
                "海报上的数字要在这里或 IP 档案里找得到。 -->\n", encoding="utf-8")
        print(f"新建：{folder / SPEC}（{kind}）")
        print(f"      {folder / FACTS}（放本人给的资料原话）")
    if ws:
        zm.remember_workspace(ws)
    print(f"海报文件夹：{folder}")
    print("下一步：把二维码、照片放进这个文件夹，填好 poster.md，再运行 check / render。")
    return 0


# ---------------------------------------------------------------- check / render

def cmd_check(a) -> int:
    folder = resolve_folder(a.target)
    md, p, ws = load(folder)
    items, ask, kind, sizes = sc.check(folder, p, md, ws)
    print(f"海报：{folder}（{kind}；{'、'.join(sizes)}）")
    bad = report(items, ask)
    w = sum(i[0] == "⚠" for i in items)
    print("结论：" + (f"有 {bad} 处 ✗ 或【待填写】，改好再 render。" if bad else
                     f"文字可以出图；{w} 处 ⚠ 建议改。" if w else "文字可以出图。"))
    return 1 if bad else 0


def cmd_render(a) -> int:
    folder = resolve_folder(a.target)
    md, p, ws = load(folder)
    items, ask, kind, sizes = sc.check(folder, p, md, ws)
    if a.size:
        sizes = sc.norm_sizes(a.size, kind)
    print(f"海报：{folder}（{kind}；{'、'.join(sizes)}）")
    if report(items, []):
        print("结论：先把上面的 ✗ 和【待填写】改好，这次没有出图。")
        return 2

    vis = load_visual(ws)
    css, light, grid = theme_css(vis)
    tpl = TEMPLATE.read_text(encoding="utf-8")
    uri = lambda k: (folder / p[k]).resolve().as_uri() if p[k] else ""  # noqa: E731
    poster = dict(p, kind=kind, qr=uri("qr"), photo=uri("photo"), bg=uri("bg"))
    poster.pop("junk", None)
    stem = f"{kind}"
    for s in sizes:
        (folder / f"{stem}-{sc.SIZES[s][3]}.png").unlink(missing_ok=True)
    htmls = []
    for s in sizes:
        code, w, h, tag, _ = sc.SIZES[s]
        data = {"size": code, "label": f"{s}（{tag.replace('x', ':')}）", "light": light, "grid": grid,
                "aiLabel": vis["ai_label"], "account": vis["account"],
                "avatar": Path(vis["avatar"]).as_uri() if vis["avatar"] and Path(vis["avatar"]).is_file() else "",
                "poster": poster, "out": str(folder / f"{stem}-{tag}.png")}
        html = tpl.replace("/*THEME*/", css).replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
        f = folder / f"_{tag}.html"
        f.write_text(html, encoding="utf-8")
        htmls.append({"html": str(f), "width": w, "height": h, "scale": 2})
    try:
        res = run_render({"pages": htmls}, folder)
    finally:
        if not a.keep_html:
            for x in htmls:
                Path(x["html"]).unlink(missing_ok=True)

    x, files = 0, []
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
        tag = Path(f).stem.rsplit("-", 1)[-1]
        use = next((v[4] for v in sc.SIZES.values() if v[3] == tag), "")
        print(f"  {Path(f).name}　{use}")
    if ask:
        print("发之前本人确认：")
        for q in ask:
            print(f"  □ {q}")
    w = sum(i[0] == "⚠" for i in items) + sum(lv == "⚠" for pg in res["pages"] for lv, _ in pg.get("warn", []))
    look = "请本人逐张看一遍" + ("、用手机扫一下二维码" if p["qr"] and kind != "视频封面" else "") + "再发。"
    print("结论：" + (f"有 {x} 处必须改（放不下或图片打不开），改完重新 render。" if x else
                     f"图都出好了；上面有 {w} 处 ⚠ 建议改完再 render 一次。{look}" if w else
                     f"图都出好了。{look}"))
    return 2 if x else 0


# ---------------------------------------------------------------- bg（收费）

def cmd_bg(a) -> int:
    import zy_spend as sp
    folder = resolve_folder(a.target)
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
        ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(folder)
        ref, h = zm.character_ref(ws)
        refs, ref_fp, eta = [sp.file_data_uri(ref)], [h], "约 1 分钟"
    full = prompt + (WITH_ME if a.with_me else "") + BG_RULE
    if a.n > sp.MAX_PER_RUN:
        raise zm.UserError(f"一次最多 {sp.MAX_PER_RUN} 张；要更多先看看这几张")
    led = sp.Ledger(folder, SKILL)
    fps = [sp.fingerprint(model, full, size, *ref_fp, str(i)) for i in range(1, a.n + 1)]
    have = {i: led.done_files(fp, folder) for i, fp in enumerate(fps, 1)}
    sample = not have[1]
    want = [1] if sample else [i for i in range(1, a.n + 1) if not have[i]]
    print(f"海报：{folder}")
    print(f"模型 {model}，{size}，每张{eta}")
    if a.with_me:
        print(f"带上 IP 形象：{ref.name}（作参考图发给模型服务）")
    for i, fs in have.items():
        if fs:
            print(f"  第 {i} 张已有：{fs[-1].name}（不再生成、不再扣费）")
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
        print(f"这个描述还没出过图：先出 1 张样张，本人看过满意，再用 --n {a.n} 出剩下的。")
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
            while any((folder / f"bg-{k:02d}{e}").exists() for e in (".png", ".jpg", ".webp")):
                k += 1
            return folder / f"bg-{k:02d}{ext}"

        f = bg_file(sp.image_ext(data))
        f.write_bytes(data)
        note = ("带形象｜" if a.with_me else "") + prompt[:60]
        led.add("背景图", model, 1, unit, sp.OK, f.name, fp, note)
        made.append(f)
        print(f"  ✓ {f.name}")
        extra += sp.keep_extras(more, lambda k, ext: bg_file(ext), led, "背景图", model, unit, fp, folder, note)
    used = sp.spent(sp.BASE_URL, key, info, expect=bool(made))
    ok, to = led.total()
    if used is not None:
        mine = unit * (len(made) + len(extra))
        note = "" if used - mine < 0.005 else (
            f"；这期间同一个密钥上的其他用量（比如 Codex 本身的对话）也算在里面，出图本身按标价是 {sp.money(mine)}")
        print(f"这次实际扣费 {sp.money(used)}（按平台记账{note}）。")
    print(f"这张海报累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path.name}。")
    if made:
        print(f"用法：在 {SPEC} 里写「- 背景：{made[0].name}」，再运行 render。")
        if sample:
            print("这是样张。本人满意就用它；想多几张备选，原命令加 --n 2～4 --confirm。")
    return 0 if made else 1


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="social_poster.py", description="营销海报")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查浏览器和档案")
    s.add_argument("--workspace")
    s = sub.add_parser("new", help="建海报文件夹")
    s.add_argument("name", help="海报名字，如「11月读文献直播」")
    s.add_argument("--kind", help=f"{' / '.join(sc.KINDS)}，默认活动海报")
    s.add_argument("--workspace")
    for name, hp in (("check", "只核对文字"), ("render", "核对并出图")):
        s = sub.add_parser(name, help=hp)
        s.add_argument("target", help="海报文件夹（或名字里的几个字）")
        s.add_argument("--workspace", help=argparse.SUPPRESS)
        if name == "render":
            s.add_argument("--size", help="这次只出哪几个尺寸，如「竖版、方图」")
            s.add_argument("--keep-html", action="store_true", help=argparse.SUPPRESS)
    s = sub.add_parser("bg", help="AI 生成背景图（收费）")
    s.add_argument("target", help="海报文件夹")
    s.add_argument("--prompt", required=True, help="画面描述")
    s.add_argument("--model", help=f"{' / '.join(MODELS)}，默认 {DEFAULT_MODEL}")
    s.add_argument("--n", type=int, default=1, help="要几张（第一次只出 1 张样张）")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="上次超时、本人看过使用日志后，确认要重新生成")
    s.add_argument("--with-me", action="store_true", help="画上 IP 形象（zhiyan-ip-avatar 定稿），只用 seedream-5.0")
    s.add_argument("--workspace", help="放 IP档案 的文件夹（--with-me 时用）")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "new": cmd_new, "check": cmd_check, "render": cmd_render, "bg": cmd_bg}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"✗ {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
