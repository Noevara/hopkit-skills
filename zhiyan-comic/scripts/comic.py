#!/usr/bin/env python3
"""zhiyan-comic：AI 漫画（单格图卡 / 多格条漫）。纯标准库，合成用本机 Chrome / Edge。

子命令：
  doctor                       检查浏览器、密钥、余额
  new    标题                  建 漫画/<标题>/漫画.md（--mode story 建多格模板）
  draw   项目 [--panel N]      出画面（收费）：不加 --confirm 只报价；第一次只出 1 张样张，看过再用 --all
  render 项目                  把画面和文字合成图卡 / 条漫；不调模型、不花钱

AI 只画画面，标题、说明、旁白、对白、气泡都由程序排版，所以中文一定是对的。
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

SKILL = "zhiyan-comic"
SPEC = "漫画.md"
IMG = "图"
OUT = "成图"
SANS = "'PingFang SC','Hiragino Sans GB','Microsoft YaHei','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
DEFAULT_MODEL = "seedream-5.0"
# 画幅：写进漫画.md「尺寸」的比例如实出图；都是 2K 级别，seedream-5.0 验证过的尺寸
SIZES = {"3:4": "1728x2304", "1:1": "2048x2048", "9:16": "1440x2560", "16:9": "2560x1440", "4:3": "2304x1728"}
# 单格图卡：整张的成品尺寸（宽固定 1080）；插画按 1:1 出，正好放进中间的画框
CARD_CANVAS = {"3:4": 1440, "4:5": 1350}
POS = ("左上", "右上", "左下", "右下", "中上", "中下")
NO_TEXT = "画面里不要出现任何文字、字母、数字、标点、字幕、对话框、水印、签名。"
CARD_RULE = "，一幅完整的插画：方形构图，主体大小适中、完整不被裁切，四周留出空白，下方留出约五分之一的空间（之后要放说明文字）"
PANEL_RULE = "，单幅漫画画面：人物和场景完整、不贴边，画面下方留出放对话框的余地，背景要画满、不要留白边或白条"
TPL_CARD = HERE.parent / "assets" / "card.html"
TPL_STORY = HERE.parent / "assets" / "story.html"


class UserError(Exception):
    pass


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------- 主稿

def strip_comments(md: str) -> str:
    return re.sub(r"<!--.*?-->", "", md, flags=re.S)


def norm_pos(p: str) -> str:
    p = (p or "").strip().strip("角 ")
    return p if p in POS else "右上"


def parse_spec(text: str) -> dict:
    spec = {"模式": "", "尺寸": "", "标题": "", "副标题": "", "说明": "", "小气泡": "",
            "画风": "", "画面": "", "每页格数": 0, "ai": True,
            "panels": [], "chars": [], "junk": []}
    sec, cur = "", None
    for raw in strip_comments(text).splitlines():
        line = raw.strip()
        if line.startswith("## "):
            name = line[3:].strip()
            m = re.match(r"第\s*(\d+)\s*格", name)
            if m:
                cur = {"no": int(m.group(1)), "desc": [], "nar": "", "bubbles": []}
                spec["panels"].append(cur)
                sec = "panel"
            elif re.match(r"^(角色|人物)", name):
                sec, cur = "char", None
            elif re.match(r"^(画面|插画)", name):
                sec, cur = "pic", None
            else:
                sec, cur = "other", None
            continue
        if not line or line.startswith("# "):
            continue
        if sec == "char":
            cells = [c.strip() for c in re.split(r"[|｜]", line)]
            ref = ""
            if len(cells) >= 2 and re.search(r"\.(png|jpe?g|webp)$", cells[-1], re.I):
                ref = cells.pop()
            name = cells[0]
            if name:
                spec["chars"].append({"name": name, "desc": "，".join(c for c in cells[1:] if c), "ref": ref})
            continue
        if sec == "pic":
            spec["画面"] = (spec["画面"] + "\n" + line).strip()
            continue
        m = re.match(r"^([^：:]{1,10})[：:]\s*(.*)$", line)
        if not m:
            spec["junk"].append(line)
            continue
        k, v = m.group(1).strip(), m.group(2).strip()
        if sec == "panel" and cur:
            if k in ("画面", "插图", "插画"):
                cur["desc"].append(v)
            elif k in ("旁白", "字幕"):
                cur["nar"] = v
            elif k in ("气泡", "台词", "对话"):
                who, text_, pos = "", v, ""
                parts = [p.strip() for p in re.split(r"[|｜]", v)]
                if len(parts) >= 3:
                    who, text_, pos = parts[0], "｜".join(parts[1:-1]), parts[-1]
                elif len(parts) == 2:
                    if parts[1] in POS or parts[1].strip("角 ") in POS:
                        text_, pos = parts[0], parts[1]
                    else:
                        who, text_ = parts
                cur["bubbles"].append({"who": who, "text": text_, "pos": norm_pos(pos)})
            else:
                spec["junk"].append(line)
            continue
        if sec == "other":
            spec["junk"].append(line)
            continue
        # 全局设置
        if k == "模式":
            spec["模式"] = "多格" if any(w in v for w in ("多格", "条漫", "故事", "四格")) else "单格"
        elif k in ("尺寸", "比例"):
            spec["尺寸"] = v
        elif k in ("标题", "题目"):
            spec["标题"] = v
        elif k == "副标题":
            spec["副标题"] = v
        elif k in ("说明", "正文"):
            spec["说明"] = v
        elif k in ("小气泡", "气泡", "对话框"):
            spec["小气泡"] = v
        elif k == "画风":
            spec["画风"] = v
        elif k in ("画面", "插画"):
            spec["画面"] = v
        elif k in ("每页格数", "每页"):
            try:
                spec["每页格数"] = max(1, int(re.sub(r"\D", "", v) or 0))
            except ValueError:
                spec["junk"].append(line)
        elif k in ("AI 标识", "AI标识"):
            spec["ai"] = "不" not in v
        else:
            spec["junk"].append(line)
    if not spec["模式"]:
        spec["模式"] = "多格" if spec["panels"] else "单格"
    spec["panels"].sort(key=lambda p: p["no"])
    return spec


def load_spec(proj: Path) -> dict:
    f = proj / SPEC
    if not f.is_file():
        raise UserError(f"{proj} 里没有 {SPEC}：先运行 new 建一份")
    return parse_spec(f.read_text(encoding="utf-8"))


def resolve_proj(target: str) -> Path:
    p = Path(target).expanduser()
    if not p.exists():
        alt = Path.cwd() / "漫画" / target
        if alt.exists():
            p = alt
        else:
            raise UserError(f"找不到项目文件夹：{target}")
    p = p.resolve()
    if not (p / SPEC).is_file():
        raise UserError(f"{p} 里没有 {SPEC}，不是漫画项目")
    return p


def panel_jobs(proj: Path, spec: dict) -> list[dict]:
    if spec["模式"] == "单格":
        return [{"no": 1, "desc": spec["画面"], "nar": "", "bubbles": [], "file": proj / IMG / "画面.png"}]
    return [{"no": p["no"], "desc": "\n".join(p["desc"]), "nar": p["nar"], "bubbles": p["bubbles"],
             "file": proj / IMG / f"画面-{p['no']:02d}.png"} for p in spec["panels"]]


# ---------------------------------------------------------------- 出画面（收费）

def node_exe() -> str:
    exe = os.environ.get("ZHIYAN_NODE") or shutil.which("node")
    if not exe:
        raise UserError("找不到 node。合成和出图要用 Node 18 以上，装好后重开终端")
    return exe


def build_prompt(spec: dict, j: dict, with_ref: bool) -> str:
    bits = [j["desc"].strip()]
    who = [c for c in spec["chars"] if c["name"] and c["name"] in j["desc"]]
    if who:
        bits.append("人物设定：" + "；".join(f"{c['name']}——{c['desc']}" for c in who if c["desc"]))
    if spec["画风"].strip():
        bits.append("画风：" + spec["画风"].strip())
    if with_ref:
        bits.append("画风和人物形象严格按参考图来，只画参考图里的这些人物")
    bits.append(NO_TEXT)
    rule = CARD_RULE if spec["模式"] == "单格" else PANEL_RULE
    return "。".join(b.rstrip("。") for b in bits if b) + rule


def cmd_draw(a) -> int:
    import zy_spend as sp
    proj = resolve_proj(a.target)
    spec = load_spec(proj)
    if not spec["画风"].strip():
        raise UserError("漫画.md 里还没写「画风」：写一句风格和色调，例如「水彩手绘，奶油色调，线条柔和」")
    if spec["模式"] == "单格":
        if spec["尺寸"].strip() and spec["尺寸"].strip() not in CARD_CANVAS:
            raise UserError("单格图卡的「尺寸」只能写 3:4（默认）或 4:5")
        size = SIZES["1:1"]
    else:
        size = SIZES.get(spec["尺寸"].strip()) or SIZES["1:1"]
        if spec["尺寸"].strip() and spec["尺寸"].strip() not in SIZES:
            raise UserError("多格的「尺寸」只能写：" + "、".join(SIZES))
    jobs = panel_jobs(proj, spec)
    if a.panel:
        jobs = [j for j in jobs if j["no"] == a.panel]
        if not jobs:
            raise UserError(f"没有第 {a.panel} 格（这个项目共 {len(panel_jobs(proj, spec))} 格）")
    bad = [j for j in jobs if not j["desc"].strip() or "【待填写" in j["desc"]]
    if bad:
        raise UserError("第 " + "、".join(str(j["no"]) for j in bad) + " 格还没写画面，先在漫画.md 里填好再画")
    (proj / IMG).mkdir(exist_ok=True)
    led = sp.Ledger(proj, SKILL)
    plans = []
    for j in jobs:
        refs, rfps = [], []
        for c in spec["chars"]:
            if c["ref"] and c["name"] in j["desc"]:
                f = proj / c["ref"]
                if f.is_file():
                    refs.append(sp.file_data_uri(f))
                    rfps.append(f"{c['ref']}:{f.stat().st_size}")
        if spec["模式"] == "多格" and j["no"] != 1:
            first = proj / IMG / "画面-01.png"
            if first.is_file():
                refs.append(sp.file_data_uri(first))
                rfps.append(f"画面-01:{first.stat().st_size}")
        prompt = build_prompt(spec, j, bool(refs))
        fp = sp.fingerprint(DEFAULT_MODEL, prompt, size, *rfps)
        plans.append({"job": j, "prompt": prompt, "refs": refs, "fp": fp})
    for p in plans:
        if p["job"]["file"].is_file():
            p["have"] = True
            p["done"] = [p["job"]["file"]]
        else:
            p["have"] = False
            p["done"] = led.done_files(p["fp"], proj)
    print(f"项目：{proj}")
    print(f"模式：{spec['模式']}，{len(plans)} 格待画，模型 {DEFAULT_MODEL}，{size}，每张约 30 秒")
    for p in plans:
        if p["have"]:
            print(f"  第 {p['job']['no']} 格已有：{p['job']['file'].relative_to(proj).as_posix()}（不再生成、不再扣费）")
    missing = [p for p in plans if not p["have"] and not p["done"]]
    ok_total = [r for r in led.rows() if r.get("状态") == "成功"]
    if not missing:
        print("画面都出好了，下一步运行 render 合成。")
        return 0
    for p in missing:
        last = led.last(p["fp"])
        if last and last["状态"] == "超时（可能已扣费）" and not a.retry:
            print(f"✗ 第 {p['job']['no']} 格上次超时（{last['时间']}）。上游可能已经扣费，不会自动重来。")
            print("请本人到控制台的「使用日志」看那次有没有扣费；确认要重新生成，原命令加 --retry。")
            return 3
    want = missing
    if not ok_total and not a.all and not a.panel and len(missing) > 1:
        want = missing[:1]
        print(f"这个项目还没画过：先出第 {want[0]['job']['no']} 格样张，本人看过满意，再用 --all 出剩下的。")
    elif len(want) > 1 and not a.all and not a.panel:
        want = missing[:1]
        print(f"这次没加 --all：先出第 {want[0]['job']['no']} 格；要一次出完加 --all。")
    unit, src = sp.unit_price(DEFAULT_MODEL)
    if unit is None:
        raise UserError(f"查不到 {DEFAULT_MODEL} 的价格")
    hi = unit * len(want)
    print(f"报价：{len(want)} 张 × {sp.money(unit)}（{src}）= {sp.money(hi)}")
    key = sp.resolve_key()
    if not key:
        raise UserError("没找到密钥：在控制台建一个，按技能说明配置好再来")
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  {where}约 {sp.money(info['balance'])}")
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    made = 0
    for p in want:
        j, fp = p["job"], p["fp"]
        print(f"生成第 {j['no']} 格…", flush=True)
        try:
            data, *more = sp.generate_images(DEFAULT_MODEL, p["prompt"], size, key, refs=p["refs"] or None)
        except sp.SpendError as e:
            led.add("画面", DEFAULT_MODEL, 1, unit, e.status, "", fp, str(e))
            print(f"✗ 第 {j['no']} 格{e.status}：{e}")
            if e.status == "超时（可能已扣费）":
                print("上游可能已经扣费，不自动重来。请本人到控制台「使用日志」看看；要重来加 --retry。")
            break
        j["file"].write_bytes(data)
        rel = j["file"].relative_to(proj).as_posix()
        led.add("画面", DEFAULT_MODEL, 1, unit, "成功", rel, fp)
        made += 1
        print(f"  ✓ {rel}")
        if more:
            sp.keep_extras(more, lambda k, ext: proj / IMG / f"多给-{j['no']:02d}-{k}{ext}", led, "画面",
                           DEFAULT_MODEL, unit, fp, proj, f"第 {j['no']} 格")
    left = [p for p in plans if not p["have"] and not p["job"]["file"].is_file()]
    if left:
        print(f"还有 {len(left)} 格没画。看过样张没问题，运行：draw \"{proj}\" --all")
    else:
        print("画面都出好了，下一步运行 render 合成。")
    if made:
        print(f"这一轮实际扣费约 {sp.money(unit * made)}（以控制台为准）。")
    return 0


# ---------------------------------------------------------------- 合成

def run_render(job: dict, tmp: Path) -> dict:
    jf = tmp / "_render-job.json"
    jf.write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8")
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "render", str(jf)],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
    finally:
        jf.unlink(missing_ok=True)
    if r.returncode != 0:
        raise UserError((r.stderr or r.stdout).strip().removeprefix("错误：") or "合成失败")
    return json.loads(r.stdout)


def check_spec(proj: Path, spec: dict, jobs: list[dict]) -> list[tuple[str, str, str]]:
    items = []
    add = lambda *it: items.append(it)  # noqa: E731
    md = (proj / SPEC).read_text(encoding="utf-8")
    ph = re.findall(r"【待填写[^】]*】", strip_comments(md))
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(ph))[:120])
    if not spec["画风"].strip():
        add("✗", "设定", "没写「画风」")
    if spec["模式"] == "单格":
        if not spec["标题"].strip():
            add("✗", "标题", "没写「标题」")
        elif len(spec["标题"]) > 22:
            add("⚠", "标题", f"{len(spec['标题'])} 字，图上太大，16 字以内最好")
        if not spec["说明"].strip():
            add("⚠", "说明", "没写「说明」：图卡下面会是空的")
        elif len(spec["说明"]) > 120:
            add("⚠", "说明", f"{len(spec['说明'])} 字，图卡放不下，100 字以内最好")
        if len(spec["小气泡"]) > 16:
            add("⚠", "小气泡", f"{len(spec['小气泡'])} 字，气泡会盖住画面，12 字以内最好")
    else:
        if not spec["panels"]:
            add("✗", "分镜", "没有「## 第 1 格」这样的分镜")
        if len(spec["panels"]) > 12:
            add("⚠", "分镜", f"{len(spec['panels'])} 格，一条条漫太长了，建议分成两篇")
        for j in jobs:
            if not j["desc"].strip() or "【待填写" in j["desc"]:
                add("✗", f"第 {j['no']} 格", "没写「画面」")
            for b in j["bubbles"]:
                if len(b["text"]) > 30:
                    add("⚠", f"第 {j['no']} 格气泡", f"{len(b['text'])} 字，气泡会很大，24 字以内最好")
            if len(j["bubbles"]) > 3:
                add("⚠", f"第 {j['no']} 格", f"{len(j['bubbles'])} 个气泡，一格放不下")
    if spec["junk"]:
        add("✗", "格式", f"有 {len(spec['junk'])} 行没认出来（「{spec['junk'][0][:18]}」…），"
            "每项写成「键：值」，分镜用「## 第 N 格」加「画面：」「旁白：」「气泡：」")
    for j in jobs:
        if not j["file"].is_file():
            add("✗", f"第 {j['no']} 格", f"还没有画面：先运行 draw 出 {j['file'].relative_to(proj).as_posix()}")
    for c in spec["chars"]:
        if c["ref"] and not (proj / c["ref"]).is_file():
            add("⚠", "角色", f"{c['name']} 的定妆照 {c['ref']} 不存在，画的时候不会参考它")
    return items


def page_html(tpl: Path, data: dict, path: Path, height: int) -> dict:
    html = tpl.read_text(encoding="utf-8")
    html = html.replace("/*FONT*/", SANS)
    html = html.replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/"))
    path.write_text(html, encoding="utf-8")
    return {"html": str(path), "width": 1080, "height": height, "scale": 2}


def split_title(title: str) -> tuple[str, str]:
    m = re.match(r"^\s*([0-9０-９一二三四五六七八九十]+)\s*[|｜]\s*(.+)$", title)
    return (m.group(1), m.group(2).strip()) if m else ("", title.strip())


def cmd_render(a) -> int:
    proj = resolve_proj(a.target)
    spec = load_spec(proj)
    jobs = panel_jobs(proj, spec)
    items = check_spec(proj, spec, jobs)
    order = {"✗": 0, "待": 1, "⚠": 2}
    items.sort(key=lambda i: order[i[0]])
    print(f"项目：{proj}")
    for lv, where, msg in items:
        print(f"  {lv} {where}：{msg}")
    if any(i[0] in ("✗", "待") for i in items):
        print("结论：先把上面的 ✗ 和【待填写】改好，这次没有出图。")
        return 2

    out = proj / OUT
    out.mkdir(exist_ok=True)
    pages = []
    if spec["模式"] == "单格":
        num, head = split_title(spec["标题"])
        target = out / "图卡.png"
        h = CARD_CANVAS.get(spec["尺寸"].strip(), 1440)
        data = {"num": num, "head": head, "sub": spec["副标题"], "caption": spec["说明"],
                "bubble": spec["小气泡"], "img": jobs[0]["file"].as_uri(), "ai": spec["ai"],
                "out": str(target), "h": h}
        pages.append(page_html(TPL_CARD, data, out / "_card.html", h))
    else:
        n = spec["每页格数"] or len(jobs)
        for i in range(0, len(jobs), n):
            chunk = jobs[i:i + n]
            target = out / f"条漫-{i // n + 1:02d}.png"
            data = {"title": spec["标题"], "out": str(target), "panels": [
                {"no": j["no"], "img": j["file"].as_uri(), "nar": j["nar"], "bubbles": j["bubbles"]} for j in chunk]}
            pages.append(page_html(TPL_STORY, data, out / f"_page{i // n + 1}.html", 1440))
    try:
        res = run_render({"pages": pages}, out)
    finally:
        if not a.keep_html:
            for p in pages:
                Path(p["html"]).unlink(missing_ok=True)
    bad = 0
    files = []
    for pg in res["pages"]:
        if pg.get("error"):
            bad += 1
            print(f"  ✗ 合成失败：{pg['error']}")
        for lv, msg in pg.get("warn", []):
            bad += lv == "✗"
            print(f"  {lv} {msg}")
        files += pg["files"]
    print(f"合成（浏览器：{res['browser']}）：")
    for f in files:
        print(f"  {Path(f).relative_to(proj).as_posix()}")
    if spec["模式"] == "单格" and spec["ai"]:
        print("画面是 AI 生成的，图卡右下角标了「AI 生成配图」；发布时平台如有「AI 生成内容」声明也请勾选。")
    elif spec["模式"] == "多格":
        print("画面是 AI 生成的；发布时平台如有「AI 生成内容」声明也请勾选。")
    if spec["模式"] == "单格":
        hh = CARD_CANVAS.get(spec["尺寸"].strip(), 1440)
        print(f"说明：图卡是 1080×{hh}（{spec['尺寸'].strip() or '3:4'}），出图是 2 倍清晰度；"
              "要改字直接改漫画.md 再 render，不花钱。")
    else:
        print(f"说明：每页 {spec['每页格数'] or len(jobs)} 格，按顺序发；要改字直接改漫画.md 再 render，不花钱。")
    print("结论：" + ("有一处没合成出来，看上面的 ✗。" if bad else "都合成好了，请本人看一遍再发。"))
    return 2 if bad else 0


# ---------------------------------------------------------------- new / doctor

def safe_name(s: str) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", s).strip()
    return re.sub(r"\s+", " ", s)[:40] or "未命名漫画"


def cmd_new(a) -> int:
    base = Path(a.dir).expanduser() if a.dir else Path.cwd()
    proj = base / "漫画" / safe_name(a.title)
    if (proj / SPEC).is_file():
        print(f"已经有这个项目：{proj}（没有覆盖）")
        return 0
    (proj / IMG).mkdir(parents=True, exist_ok=True)
    (proj / OUT).mkdir(parents=True, exist_ok=True)
    body = TEMPLATE_STORY if a.mode == "story" else TEMPLATE_CARD
    (proj / SPEC).write_text(body.replace("【标题】", a.title.strip()), encoding="utf-8")
    print(f"新建：{proj / SPEC}")
    print("下一步：照 references/画风与分镜.md 把设定和分镜填好，再运行 draw。")
    return 0


def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=30)
        b = json.loads(r.stdout or "{}").get("browser")
    except (UserError, ValueError, subprocess.TimeoutExpired) as e:
        b = None
        print(f"  ✗ {e}")
    if b:
        print(f"  ✓ 合成用的浏览器：{b}")
        if os.environ.get("CODEX_SANDBOX"):
            print("  · 现在在 Codex 沙箱里：render 要打开浏览器，得在沙箱外运行（对 render 命令申请提权，本人同意即可）")
    else:
        print("  ✗ 没找到 Chrome 或 Edge：Windows 自带 Edge；Mac 请装 Chrome 或 Edge；"
              "装在别处的，用环境变量 ZHIYAN_BROWSER 写浏览器程序的完整路径")
    try:
        import zy_spend as sp
        key = sp.resolve_key()
        if not key:
            print("  ✗ 没找到密钥：要做 AI 画面，得先在控制台建密钥（只做 local 合成可以不管）")
            return 0
        info = sp.account(sp.BASE_URL, key)
        if info:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"  ✓ 密钥可用，{where}约 {sp.money(info['balance'])}")
        else:
            print("  ⚠ 密钥读到了，但查不到余额（网络或服务暂时不通），出画面时会再试")
    except ImportError:
        print("  ✗ 缺 zy_spend.py，技能包不完整，重新下载技能")
    return 0


TEMPLATE_CARD = """# AI 漫画

<!--
怎么填：
- 「标题」想在哪里换行就在数字后面插一个「|」，例如「3|它们超会囤粮」，数字会单独显示、颜色不一样。
- 「说明」是图卡下方的一段话，两三行最好；「小气泡」是画面上的小对话，不要就留空。
- 「画风」写风格和色调，一组图卡用同一句，看起来才是一套。
- 「## 画面」写清楚画什么：一个主体 + 动作 + 表情 + 场景。
- 填好后运行 render。画面上所有文字都由程序排，AI 只画插画，中文不会错。
-->

模式：单格
尺寸：3:4
标题：【标题】
副标题：
说明：【待填写：两三行，讲清一个知识点】
小气泡：
画风：水彩手绘，奶油色调，线条柔和，圆润可爱
AI 标识：写

## 画面
【待填写：一个主体 + 动作 + 表情 + 场景，例如「一只仓鼠把瓜子塞进腮帮，圆滚滚地坐在木屑上」】
"""

TEMPLATE_STORY = """# AI 漫画

<!--
怎么填：
- 「## 角色」一行一个角色：名字｜外形（长相、发型、衣服）｜定妆照（可选，写 图/名字.png）。
- 每个「## 第 N 格」是一格：画面、旁白（可选）、气泡（可以写多条）。
- 气泡写成「气泡：谁｜说的话｜位置」，位置是 左上 / 右上 / 左下 / 右下；不写谁就「气泡：说的话｜右上」。
- 画风每格都会带上，同一个故事不要改，不然画风会飘。
- 先跑 draw 出 1 张样张，看过满意再用 --all 出剩下的，最后 render。
-->

模式：多格
尺寸：1:1
标题：【标题】
画风：日系赛璐璐漫画，干净线稿，明快配色
每页格数：4

## 角色
小雪｜短发女生，白色衬衫，蓝色背带裙，圆脸大眼睛

## 第 1 格
画面：小雪站在校门口，背着书包，回头看向镜头，表情有点紧张
旁白：那天早上，天很冷。
气泡：小雪｜今天真的要一个人去吗？｜右上
"""


def main() -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(prog="comic.py", description="AI 漫画：单格图卡 / 多格条漫")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("doctor", help="检查浏览器、密钥、余额")
    s.set_defaults(fn=cmd_doctor)
    s = sub.add_parser("new", help="建一个漫画项目")
    s.add_argument("title")
    s.add_argument("--mode", choices=["card", "story"], default="card", help="card 单格图卡（默认）；story 多格条漫")
    s.add_argument("--dir", help="建在哪个文件夹下（默认当前文件夹）")
    s.set_defaults(fn=cmd_new)
    s = sub.add_parser("draw", help="出画面（收费，先报价）")
    s.add_argument("target")
    s.add_argument("--panel", type=int, help="只画某一格")
    s.add_argument("--all", action="store_true", help="把还没画的格子一次画完")
    s.add_argument("--confirm", action="store_true", help="本人已经同意报价")
    s.add_argument("--retry", action="store_true", help="上次超时，确认要重新生成")
    s.set_defaults(fn=cmd_draw)
    s = sub.add_parser("render", help="合成图卡 / 条漫（不花钱）")
    s.add_argument("target")
    s.add_argument("--keep-html", action="store_true", help="保留中间的 html")
    s.set_defaults(fn=cmd_render)
    a = ap.parse_args()
    try:
        return a.fn(a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
