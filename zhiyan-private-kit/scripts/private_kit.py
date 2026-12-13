#!/usr/bin/env python3
"""zhiyan-private-kit：私域物料——引流资料 PDF、公众号关键词回复、一页作品集、连载合集 PDF（纯标准库，出 PDF 用本机 Chrome / Edge）。

子命令：
  doctor                        检查浏览器、IP 档案、回报路径表
  plan   [回报路径表]             读回报路径表「第 16 节要做的物料」打了勾的几样，列出要做什么
  find   词 [词…]                在档案、旧文、情节库、内容库里找本人写过的相关内容
  works                         列出内容库里的内容（挑代表作、排合集用）
  new    资料 "名字" | 作品集 | 合集 "名字"   建文件夹和模板
  check  文件夹                  检查文字：承诺、绝对化、数字出处、联系方式、推产品、待填写
  export 文件夹                  先检查，没有 ✗ 才出 PDF（引流资料另出 3:4 封面图）
"""
from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import book_md as bm  # noqa: E402
import publish_check as pc  # noqa: E402
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

SKILL = "zhiyan-private-kit"
THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))
CSS = HERE.parent / "assets" / "kit.css"
OUT_DIR = "私域物料"
PLAN = "计划.json"
SANS = "'PingFang SC','Hiragino Sans GB','Microsoft YaHei','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
SERIF = "'Songti SC','STSong','SimSun','Noto Serif CJK SC','Source Han Serif SC',serif"
KIND_FILE = {"资料": "资料.md", "作品集": "作品集.md", "合集": "合集.md"}
KEYWORD_FILE = "关键词回复.md"
BASIS_FILE = "依据.md"
PH = re.compile(r"【待填写[^】]*】")

# 回报路径表第四部分的五样物料
ITEMS = [("资料", "引流资料 PDF", "引流资料"), ("关键词", "公众号关键词回复", "关键词"), ("作品集", "一页个人作品集", "作品集"),
         ("合集", "连载合集 PDF", "合集"), ("海报", "营销海报", "海报")]
TICK = re.compile(r"\[[xX✓√]\]|[☑☒✅✔✓√]")
BOX = re.compile(r"\[\s?\]|[☐□]")

# 引流资料、关键词回复、合集只引私域、不推产品
PRODUCT_STRONG = re.compile(r"模板包|小课|训练营|陪跑|私教|知识星球|付费(?:社群|课程?|咨询|群|专栏|社区)|报名链接|早鸟价|"
                            r"限时(?:优惠|特价|折扣)|原价|特价|优惠券|优惠码|立减")
PRODUCT_WEAK = re.compile(r"课程|咨询|社群|会员|报名|购买|下单|优惠|折扣")
INFLATE = re.compile(r"资深|专家|大咖|大牛|大神|权威|顶级|知名|著名|首席|金牌|王牌|骨灰级|天花板")
DATA_WORD = re.compile(r"粉丝|关注|阅读|播放|点赞|收藏|浏览|订阅|获赞|赞藏|涨粉")
EFFECT = re.compile(r"提高|提升|增长|增加|翻倍|翻了|减少|降低|缩短|节省|省了|少了|通过率|转化率|成功率|命中率|效率|涨粉|涨了|好评率|满意度")
LEAD_ZL = re.compile(r"微信号?|[vV][xX]|wx号|加我|加V|私信(我)?领|扫码|二维码|进群|拉你进")
SERIES = re.compile(r"连载「(.+?)」第\s*(\d+)\s*篇(?:（共\s*(\d+)\s*篇）)?")
CONTACT_FIX = {
    "资料": "引流资料会被转发、放进网盘谁都能下：不写微信号、手机号、邮箱，「关于我」只写账号名和「公众号同名」",
    "合集": "合集会被转发：不写微信号、手机号、邮箱，想让人找到写「公众号同名」",
    "作品集": "作品集是一对一发的，可以留；但 PDF 会被转发，留邮箱最稳，别发到公开平台",
}


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def read(p: Path) -> str:
    return pc.read(p)


def H(s: str) -> str:
    return html.escape(s or "", quote=True)


def workspace(given: str | None) -> Path:
    ws = zm.find_workspace(given)
    if not zm.profile_dir(ws).is_dir():
        raise zm.UserError(f"{ws} 里没有 IP档案：先用 zhiyan-ip-profile 建档，或者 --workspace 写档案所在的文件夹")
    if given:
        zm.remember_workspace(ws)
    return ws


# ---------------------------------------------------------------- 出图（和 cover-card 同一套）

def node_exe() -> str:
    exe = os.environ.get("ZHIYAN_NODE") or shutil.which("node")
    if not exe:
        raise zm.UserError("找不到 node。出 PDF 要用 Node 18 以上，装好后重开终端")
    return exe


def run_render(job: dict, tmp: Path) -> dict:
    jf = tmp / "_render-job.json"
    jf.write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8")
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "render", str(jf)],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
    finally:
        jf.unlink(missing_ok=True)
    if r.returncode != 0:
        raise zm.UserError((r.stderr or r.stdout).strip().removeprefix("错误：") or "生成 PDF 失败")
    return json.loads(r.stdout)


def browser() -> str | None:
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=30)
        return json.loads(r.stdout or "{}").get("browser")
    except (zm.UserError, ValueError, subprocess.TimeoutExpired, OSError):
        return None


def platform_account(ws: Path | None, platform: str) -> str:
    for pl, name in profile_platforms(ws):
        if pl == platform:
            return name
    return ""


def profile_platforms(ws: Path | None) -> list[tuple[str, str]]:
    f = zm.profile_dir(ws) / "profile.md" if ws else None
    if not f or not f.exists():
        return []
    sec = zm.find_section(zm.sections(zm.strip_comments(read(f))), "平台") or ""
    out = []
    for ln in sec.splitlines():
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[0] and cells[1] and "待填写" not in cells[0] + cells[1] \
                and not set(cells[0]) <= set("-: ") and cells[0] != "平台":
            out.append((cells[0], cells[1]))
    return out


def load_visual(ws: Path | None) -> dict:
    vis = {}
    pd = zm.profile_dir(ws) if ws else None
    if pd and (pd / "visual.json").exists():
        try:
            vis = json.loads(read(pd / "visual.json"))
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
        avatar = str(p.resolve()) if p.is_file() else ""
    plats = profile_platforms(ws)
    account = vis.get("account") or platform_account(ws, "小红书") or (plats[0][1] if plats else "")
    return {
        "name": name, "t": t, "font": SERIF if vis.get("font") == "serif" else SANS,
        "account": account, "wechat": platform_account(ws, "公众号") or account,
        "avatar": avatar, "platforms": plats,
    }


def theme_css(vis: dict) -> str:
    t = vis["t"]
    light = t["hero_fg"].upper() not in ("#FFF", "#FFFFFF")
    v = {
        "font": vis["font"], "ink": t["ink"], "ink2": t["ink_2"], "ink3": t["ink_3"],
        "primary": t["primary"], "primary2": t["primary_2"], "soft": t["primary_soft"], "bg": t["bg"], "line": t["line"],
        "hero-bg": t["hero_bg"], "hero-fg": t["hero_fg"],
        "hero-fg2": t["ink_2"] if light else "rgba(255,255,255,.82)",
        "hero-line": t["line"] if light else "rgba(255,255,255,.25)",
        "accent": t["hero_accent"], "grid": t["hero_grid"],
    }
    return ":root{" + " ".join(f"--{k}: {val};" for k, val in v.items()) + "}"


# ---------------------------------------------------------------- 回报路径表

def find_plan_file(ws: Path, given: str | None) -> Path | None:
    if given:
        p = Path(given).expanduser().resolve()
        if not p.is_file():
            raise zm.UserError(f"找不到：{given}")
        return p
    found = []
    for pat in ("*回报路径表*", "*/*回报路径表*", "*/*/*回报路径表*"):
        found += [p for p in ws.glob(pat) if p.is_file() and p.suffix.lower() in (".md", ".txt", ".docx")
                  and not p.name.startswith(("~$", "."))]
    return max(found, key=lambda p: p.stat().st_mtime) if found else None


def table_rows(block: str | None) -> list[list[str]]:
    rows = []
    for ln in (block or "").splitlines():
        if "|" not in ln:
            continue
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if all(set(c) <= set("-: ") for c in cells):
            continue
        rows.append(cells)
    return rows


def docx_md(path: Path) -> str:
    """回报路径表的 Word 版 → Markdown：保留标题级别、表格和打勾的方框（Word 里方框是项目符号，不在文字里）。"""
    import zipfile
    from xml.etree import ElementTree as ET
    W = zm.W
    try:
        with zipfile.ZipFile(path) as z:
            root = ET.fromstring(z.read("word/document.xml"))
            numbering = ET.fromstring(z.read("word/numbering.xml")) if "word/numbering.xml" in z.namelist() else None
    except (zipfile.BadZipFile, KeyError, ET.ParseError, PermissionError):
        raise zm.UserError(f"{path.name} 打不开，可能正在 Word / WPS 里打开着，关掉后重试") from None
    bullets: dict[tuple[str, str], str] = {}
    if numbering is not None:
        absn = {a.get(W + "abstractNumId"): {lv.get(W + "ilvl"): (lv.find(W + "lvlText").get(W + "val") if lv.find(W + "lvlText") is not None else "")
                                              for lv in a.iter(W + "lvl")} for a in numbering.iter(W + "abstractNum")}
        for n in numbering.iter(W + "num"):
            a = n.find(W + "abstractNumId")
            for lv, txt in absn.get(a.get(W + "val") if a is not None else "", {}).items():
                bullets[(n.get(W + "numId"), lv)] = txt

    def ptext(p) -> str:
        return "".join(el.text or "" if el.tag == W + "t" else " " for el in p.iter() if el.tag in (W + "t", W + "tab")).strip()

    out = []
    body = root.find(W + "body")
    for el in list(body) if body is not None else []:
        if el.tag == W + "tbl":
            rows = [[ptext(c).replace("|", "/") for c in tr.findall(W + "tc")] for tr in el.findall(W + "tr")]
            for i, r in enumerate(rows):
                out.append("| " + " | ".join(r) + " |")
                if i == 0:
                    out.append("|" + "---|" * len(r))
            out.append("")
        elif el.tag == W + "p":
            t = ptext(el)
            st = el.find(f"{W}pPr/{W}pStyle")
            sv = st.get(W + "val") if st is not None else ""
            m = re.fullmatch(r"(?:Heading|heading)?\s*(\d)", sv or "")
            num = el.find(f"{W}pPr/{W}numPr")
            if m and t:
                out += ["#" * int(m.group(1)) + " " + t, ""]
            elif num is not None and t:
                nid, lv = num.find(W + "numId"), num.find(W + "ilvl")
                mark = bullets.get((nid.get(W + "val") if nid is not None else "", lv.get(W + "val") if lv is not None else "0"), "")
                out.append("- " + (mark + " " if BOX.fullmatch(mark) or TICK.fullmatch(mark) else "") + t)
            else:
                out += [t, ""]
    return "\n".join(out)


def plan_text(p: Path) -> str:
    """回报路径表的文字，去掉模板里附的示例。"""
    text = docx_md(p) if p.suffix.lower() == ".docx" else zm.read_doc(p)
    return re.split(r"(?m)^#{1,3}\s*示例", zm.strip_comments(text))[0]


def parse_plan(text: str) -> dict:
    text = re.split(r"(?m)^#{1,3}\s*示例", zm.strip_comments(text))[0]
    secs = zm.sections(text)
    make, skip, listed = [], [], []
    for ln in (zm.find_section(secs, "物料") or "").splitlines():
        key = next((k for k, _, word in ITEMS if word in ln), None)
        if not key or not re.match(r"^\s*([-*+]|\d+[.)、]|\[|[☐□☑☒✅✔✓√])", ln):
            continue
        listed.append(key)
        if TICK.search(ln):
            make.append(key)
        elif BOX.search(ln):
            skip.append(key)
    out = {"make": make, "skip": skip, "material": "", "keyword": "", "products": [], "threshold": "", "first": "", "where": "",
           "note": ""}
    if not make and 0 < len(listed) < len(ITEMS):
        gone = [lb for k, lb, _ in ITEMS if k not in listed]
        out["make"], out["skip"] = listed, []
        out["note"] = f"第四部分没打勾，但删掉了{'、'.join(gone)}：按留下的几样算，跟本人确认一下"
    rows = table_rows(zm.find_section(secs, "私域怎么攒"))
    if rows and sum("引流资料" in c or "关键词" in c for c in rows[0]) >= 2:  # 表头横着写
        pairs = [(h, r[j]) for r in rows[1:] for j, h in enumerate(rows[0]) if j < len(r)]
    else:
        pairs = [(r[0], r[1]) for r in rows if len(r) >= 2]
    for label, val in pairs:
        if not val:
            continue
        if "引流资料" in label:
            out["material"] = val.strip("「」《》")
        elif "关键词" in label:
            m = re.search(r"[「“\"](.+?)[」”\"]", val)
            out["keyword"] = (m.group(1) if m else val).strip()
        elif "放在哪" in label:
            out["where"] = val
    rows = [r for r in table_rows(zm.find_section(secs, "回报路径")) if r and r[0] not in ("顺序", "项")]
    for r in rows:
        if len(r) >= 2 and r[1] and not out["first"]:
            out["first"] = r[1]
        if len(r) >= 2 and "产品" in r[1]:
            what = re.split(r"[：:]", r[1], 1)[-1]
            out["products"] += [w.strip() for w in re.split(r"或|、|，|,|和|/", what) if 1 < len(w.strip()) <= 12 and "产品" not in w]
    m = re.search(r"再推第一个产品[^0-9\n]*?(\d[\d,]*)\s*人", text)
    out["threshold"] = m.group(1) if m else ""
    if not out["threshold"]:
        for r in rows:
            m = re.search(r"私域[^0-9|]{0,8}?(\d[\d,]*)\s*人", " ".join(r[2:])) if len(r) > 2 and "产品" in r[1] else None
            if m:
                out["threshold"] = m.group(1)
                break
    m = re.search(r"回复\s*[「“\"](.+?)[」”\"]", text)
    if not out["keyword"] and m:
        out["keyword"] = m.group(1)
    m = re.search(r"回复\s*[「“\"](.+?)[」”\"]\s*(?:领|获取)\s*[《「]?([^；;。，,\n《》「」]{2,30})", text)
    if not out["material"] and m and m.group(1) == out["keyword"]:
        out["material"] = m.group(2).strip()
    return out


def load_plan(ws: Path) -> dict:
    f = ws / OUT_DIR / PLAN
    if f.exists():
        try:
            return json.loads(read(f))
        except ValueError:
            pass
    p = find_plan_file(ws, None)
    if p:
        try:
            return parse_plan(plan_text(p))
        except zm.UserError:
            pass
    return {}


def cmd_plan(a) -> int:
    ws = workspace(a.workspace)
    p = find_plan_file(ws, a.table)
    if not p:
        print(f"在 {ws} 里没找到回报路径表（文件名里带「回报路径表」的 md / txt / docx）。")
        print("请本人把第 15 节填好的回报路径表放进这个文件夹再运行；没有表的，直接告诉 Codex 要做哪几样（引流资料、关键词回复、作品集、合集）。")
        return 1
    plan = parse_plan(plan_text(p))
    plan["source"] = str(p)
    print(f"回报路径表：{p}")
    if plan["first"]:
        print(f"  第一行（先换什么）：{plan['first']}")
    if not plan["make"]:
        print("第四部分「第 16 节要做的物料」一样都没打勾。请本人把要做的那几样前面的 ☐ 改成 ☑（Word 里可以在那一行打个 √），或者直接告诉 Codex 要做哪几样。")
        return 1
    label = {k: lb for k, lb, _ in ITEMS}
    if plan.get("note"):
        print(f"  {plan['note']}")
    print("要做：" + "、".join(label[k] for k in plan["make"]))
    if plan["skip"]:
        print("这次不做：" + "、".join(label[k] for k in plan["skip"]))
    if plan["material"]:
        print(f"  引流资料：{plan['material']}")
    if plan["keyword"]:
        print(f"  关键词：{plan['keyword']}")
    if plan["products"]:
        print(f"  表里写的产品：{'、'.join(plan['products'])}（引流资料、关键词回复、合集里出现会报 ✗）")
    if plan["threshold"]:
        print(f"  私域攒到 {plan['threshold']} 人再推第一个产品")
    if "海报" in plan["make"]:
        print("  营销海报用 zhiyan-social-poster 做，这个技能不做。")
    if "关键词" in plan["make"] and "资料" not in plan["make"]:
        print("  关键词回复是用来领引流资料的：只勾了关键词回复，就把资料一起做了，或者问本人回复关键词给什么。")
    out = ws / OUT_DIR
    out.mkdir(parents=True, exist_ok=True)
    (out / PLAN).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已记下：{out / PLAN}")
    return 0


# ---------------------------------------------------------------- 本人写过的内容

def library_packs(ws: Path) -> list[Path]:
    lib = ws / zm.LIBRARY_DIR
    return sorted((p for p in lib.iterdir() if p.is_dir() and not p.name.startswith((".", "_"))), key=lambda p: p.name) \
        if lib.is_dir() else []


def pack_title(pack: Path) -> str:
    for rel in ("platforms/wechat.md", "platforms/zhihu.md", "platforms/xhs.md", "draft.md"):
        m = re.search(r"^#\s+(.+?)\s*$", zm.strip_comments(read(pack / rel)), re.M)
        if m and "待填写" not in m.group(1):
            return m.group(1)
    return re.sub(r"^\d{4}-?\d{2}-?\d{2}-?", "", pack.name)


def pack_date(pack: Path) -> str:
    m = re.match(r"(\d{4})-?(\d{2})-?(\d{2})", pack.name)
    return f"{m.group(1)}-{m.group(2)}" if m else ""


def pack_verdict(pack: Path) -> str:
    m = re.search(r"结论：\*\*(.+?)\*\*", read(pack / pc.REPORT))
    return m.group(1) if m else ""


def pack_series(pack: Path) -> tuple[str, int, int] | None:
    m = SERIES.search(read(pack / "brief.md"))
    return (m.group(1), int(m.group(2)), int(m.group(3) or 0)) if m else None


def pack_platform(pack: Path) -> str:
    """brief.md 里写的「平台」（发在哪）。"""
    m = re.search(r"^-\s*平台[：:]\s*([^\s，,、（(]+)", zm.strip_comments(read(pack / "brief.md")), re.M)
    return m.group(1) if m and "待填写" not in m.group(1) else ""


def final_text(pack: Path) -> tuple[str, str]:
    """(用的文件, 正文)：公众号版本 > 知乎 > 小红书 > 主稿（去掉写作依据）。"""
    for fn in ("wechat.md", "zhihu.md", "xhs.md"):
        f = pack / "platforms" / fn
        if f.is_file() and zm.strip_comments(read(f)).strip():
            return f"platforms/{fn}", pc.blank_comments(read(f))
    if (pack / "draft.md").is_file():
        return "draft.md", pc.draft_parts(read(pack / "draft.md"))[0]
    return "", ""


def cmd_works(a) -> int:
    ws = workspace(a.workspace)
    packs = library_packs(ws)
    if not packs:
        print(f"内容库是空的：{ws / zm.LIBRARY_DIR}。作品集的代表作、合集的篇目都从内容库里挑。")
        return 1
    print(f"内容库：{ws / zm.LIBRARY_DIR}（{len(packs)} 条）")
    for p in packs:
        plats = [pl for fn, pl in pc.PLATFORM_FILES.items() if (p / "platforms" / fn).is_file()]
        s = pack_series(p)
        v = pack_verdict(p)
        bp = pack_platform(p)
        if plats:
            shown = "、".join(plats)
        elif (p / "draft.md").is_file():
            shown = f"{bp}（只有主稿，没有平台版本）" if bp else "平台不明（只有主稿）"
        else:
            shown = "还没有稿子"
        bits = [pack_date(p) or "日期不明", shown]
        if s:
            bits.append(f"连载「{s[0]}」第 {s[1]} 篇" + (f"（共 {s[2]} 篇）" if s[2] else ""))
        bits.append(f"检查：{v}" if v else "还没检查")
        print(f"- {p.name}｜{pack_title(p)}｜" + "｜".join(bits))
    print("代表作挑已经发出去的，标题、平台、发布时间照上面写（平台写发在哪，不写「主稿」）；挑哪几篇由本人定。")
    return 0


def search_units(ws: Path) -> list[tuple[str, Path]]:
    pd = zm.profile_dir(ws)
    out = [(f"档案 {n}", pd / n) for n in ("profile.md", "voice.md") if (pd / n).is_file()]
    for d, lbl in ((pd / "旧文", "旧文"), (ws / "情节库" / "原文", "情节库原文")):
        if d.is_dir():
            out += [(f"{lbl} {f.name}", f) for f in sorted(d.rglob("*")) if f.is_file() and f.suffix.lower() in zm.READABLE]
    for p in library_packs(ws):
        for f in [p / "draft.md", *sorted((p / "platforms").glob("*.md")), *sorted((p / ck.SRC_DIR).glob("*.md"))]:
            if f.is_file():
                out.append((f"内容库 {p.name}/{f.relative_to(p).as_posix()}", f))
    kit = ws / OUT_DIR
    if kit.is_dir():
        out += [(f"私域物料 {f.relative_to(kit).as_posix()}", f) for f in sorted(kit.glob(f"*/{ck.SRC_DIR}/{ck.ORAL}"))]
    return out


def cmd_find(a) -> int:
    ws = workspace(a.workspace)
    terms = [t for t in dict.fromkeys(a.words) if t.strip()]
    hits = []
    for lbl, f in search_units(ws):
        try:
            text = zm.read_doc(f)
        except zm.UserError:
            continue
        for n, ln in enumerate(text.splitlines(), 1):
            got = [t for t in terms if t.lower() in ln.lower()]
            if got:
                hits.append((len(got), lbl, n, ln.strip()))
    if not hits:
        print("档案、旧文、情节库、内容库里都没找到。换个说法再找；还是没有的，问本人，本人说的原话记进 素材/本人口述.md。")
        return 1
    hits.sort(key=lambda h: -h[0])
    shown = hits[:a.limit]
    print(f"找到 {len(hits)} 处" + (f"，按命中词数排，列前 {len(shown)} 处" if len(hits) > len(shown) else "") + "：")
    for k, lbl, n, ln in shown:
        print(f"- [{lbl} 第 {n} 行] {ln[:120]}{'…' if len(ln) > 120 else ''}")
    print("用到哪条，就把出处记进物料文件夹的 依据.md。")
    return 0


# ---------------------------------------------------------------- new

ORAL_TPL = """# 本人口述

<!-- 本人在对话里新说的经历、做法、数字（如账号粉丝量级），原话记在这里，一条一行、「- 」开头。check 核对数字时会读这里。 -->

"""
BASIS_TPL = """# 依据

<!-- {what}来自哪里：一行一条，如「第 3 项：旧文 05-报表.md 第 12 行」「我是谁：档案 profile.md 经历」「本人口述第 2 条」。
不放进 PDF，只是给 check 和本人看：没有出处的，就是编的。 -->

"""


def about_line(vis: dict) -> str:
    acc = vis["account"] or "【待填写：账号名】"
    names = [pl for pl, nm in vis["platforms"] if nm == vis["account"]]
    same = "、".join(names) + "同名" if len(names) > 1 else ""
    return f"【待填写：一句话定位】。{acc}" + (f"，{same}" if same else "") + "。"


def new_material(ws: Path, a, plan: dict) -> Path:
    name = (a.name or plan.get("material") or "").strip()
    if not name:
        raise zm.UserError("资料叫什么？加上名字，如 new 资料 \"报表发出前的 12 项检查清单\"")
    folder = ws / OUT_DIR / f"引流资料-{zm.safe_name(name, 30)}"
    if (folder / KIND_FILE["资料"]).exists():
        raise zm.UserError(f"已经有了：{folder}。接着改；要另做一份就换个名字")
    vis = load_visual(ws)
    kw = (a.keyword or plan.get("keyword") or "").strip()
    folder.mkdir(parents=True, exist_ok=True)
    (folder / ck.SRC_DIR).mkdir(exist_ok=True)
    reader = f"给{a.reader}，" if a.reader else "【待填写：给谁用、"
    (folder / KIND_FILE["资料"]).write_text(f"""# {name}

副标题：{reader}{'【待填写：' if a.reader else ''}解决什么问题，一句话】

<!--
写法（check 会查）：
- 每一项都要来自本人的经历、旧文、内容库里写过的：先用 find 找，出处写进 依据.md；本人新说的，原话记进 素材/本人口述.md。
- 正文分 2–4 组，每组一个「### 小标题」；每一项一行「数字. **查什么**：怎么查」，编号接着上一组往下数。
- 不写涨粉、收入承诺，不写「最」「第一」；不推产品；不写微信号、手机号、邮箱。
- 「关于我」一句话定位加账号名，写「小红书、公众号同名」这类说法。
-->

## 这份资料是什么

【待填写：两三句，为什么做这份资料、来自哪段经历】

## 正文

### 【待填写：第一组】

1. **【待填写：查什么】**：【待填写：怎么查】

## 怎么用

【待填写：什么时候用、用的时候注意什么】

## 关于我

{about_line(vis)}
""", encoding="utf-8")
    (folder / BASIS_FILE).write_text(BASIS_TPL.format(what="资料里每一项、每个数字"), encoding="utf-8")
    (folder / ck.SRC_DIR / ck.ORAL).write_text(ORAL_TPL, encoding="utf-8")
    kw_show = kw or "【待填写：关键词】"
    (folder / KEYWORD_FILE).write_text(f"""# 关键词回复：{kw_show}

<!--
三段分别贴到三个地方。关键词 2–4 个字、好打、不容易和别的话撞上，如「清单」。
设置：公众号后台 → 自动回复 → 关键词回复 → 添加回复；关键词写上面这个词，选「全匹配」；回复内容贴「回复内容」那段。
PDF 先传到网盘（分享设成永久有效），把【链接】换成分享链接。设好以后用自己的微信给公众号发一次关键词试试。
-->

## 公众号文末

回复「{kw_show}」，领《{name}》。

## 回复内容

《{name}》在这里：【链接】

## 小红书主页

公众号同名：{vis['wechat'] or '【待填写：公众号名】'}
""", encoding="utf-8")
    return folder


def new_folio(ws: Path, a) -> Path:
    folder = ws / OUT_DIR / "作品集"
    if (folder / KIND_FILE["作品集"]).exists():
        raise zm.UserError(f"已经有了：{folder / KIND_FILE['作品集']}。接着改；求职和合作两版要分开的，把这份复制一份再改")
    vis = load_visual(ws)
    pd = zm.profile_dir(ws)
    secs = zm.sections(zm.strip_comments(read(pd / "profile.md")))
    me = zm.find_section(secs, "我是谁") or ""
    hints = []
    for key in ("身份", "经历", "转折点"):
        m = re.search(rf"{key}[：:]\s*(.+)", me)
        if m and "待填写" not in m.group(1):
            hints.append(f"{key}：{m.group(1).strip()}")
    m = re.search(r"目标人群[：:]\s*(.+)", zm.find_section(secs, "讲给谁") or "")
    if m and "待填写" not in m.group(1):
        hints.append(f"讲给谁：{m.group(1).strip()}")
    views = [v for v in zm.bullet_items(zm.find_section(secs, "核心观点")) if "待填写" not in v][:3]
    plats = vis["platforms"] or [("【待填写：主平台】", "【待填写】")]
    rows = "\n".join(f"| {pl} | {nm} | 【待填写：量级，如「粉丝 1000+」】 |" for pl, nm in plats[:3])
    contact = ("邮箱：【待填写】" if a.purpose == "求职" else
               f"公众号：{vis['wechat'] or '【待填写：公众号名】'}（后台留言）")
    collab = "" if a.purpose == "求职" else """
## 能合作什么

<!-- 本人说能接的 2–4 样（约稿、讲座、测评……），每样一句写清方向；问过本人再填，记进 素材/本人口述.md。不写产品和价格。 -->

- 【待填写：如「约稿：需求文档方向的长文」】
"""
    folder.mkdir(parents=True, exist_ok=True)
    (folder / ck.SRC_DIR).mkdir(exist_ok=True)
    (folder / KIND_FILE["作品集"]).write_text(f"""# {vis['account'] or '【待填写：名字或账号名】'}

【待填写：一句话定位：我是谁，讲给谁】

<!-- 用途：{a.purpose}。一页 A4，放不下就删，不缩字。
档案里可参考：{'；'.join(hints) or '（档案里还没写）'} -->

## 我是谁

【待填写：两三行经历，按时间写，写转折点】

## 我在讲什么

{chr(10).join(f'- {v}' for v in views) if views else '- 【待填写：核心观点 1】'}

## 代表作

<!-- 3–5 篇：用 works 列内容库，本人挑过、同意了再填。发布时间写到月。 -->

| 标题 | 平台 | 发布时间 | 一句话说明 |
|---|---|---|---|
| 【待填写】 | | | |
{collab}
## 账号

<!-- 量级只写「粉丝 1000+」「累计阅读 5 万+」这种，不写精确数、不放截图；本人说的数记进 素材/本人口述.md。 -->

| 平台 | 账号名 | 量级 |
|---|---|---|
{rows}

## 联系我

{contact}
""", encoding="utf-8")
    (folder / BASIS_FILE).write_text(BASIS_TPL.format(what="定位、我是谁、代表作、量级"), encoding="utf-8")
    if not (folder / ck.SRC_DIR / ck.ORAL).exists():
        (folder / ck.SRC_DIR / ck.ORAL).write_text(ORAL_TPL, encoding="utf-8")
    return folder


def series_packs(ws: Path) -> dict[str, list[tuple[int, Path, int]]]:
    out: dict[str, list] = {}
    for p in library_packs(ws):
        s = pack_series(p)
        if s:
            out.setdefault(s[0], []).append((s[1], p, s[2]))
    return {k: sorted(v, key=lambda x: x[0]) for k, v in out.items()}


def new_collection(ws: Path, a) -> Path:
    if a.packs:
        packs = [resolve_in_library(ws, x) for x in a.packs]
        sname = ""
    else:
        allser = series_packs(ws)
        if not allser:
            raise zm.UserError("内容库里没有标了连载的内容包（brief.md 里「连载「名」第 N 篇」）。用 --packs 按顺序写要收的内容包")
        if a.series:
            if a.series not in allser:
                raise zm.UserError(f"没有叫「{a.series}」的连载，内容库里有：{'、'.join(allser)}")
            sname = a.series
        elif len(allser) == 1:
            sname = next(iter(allser))
        else:
            raise zm.UserError(f"内容库里有 {len(allser)} 个连载：{'、'.join(allser)}。用 --series 指定一个")
        eps = allser[sname]
        packs = [p for _, p, _ in eps]
        total = max((t for _, _, t in eps), default=0)
        nums = [n for n, _, _ in eps]
        if total and len(set(nums)) < total:
            miss = [str(i) for i in range(1, total + 1) if i not in nums]
            print(f"提醒：连载共 {total} 篇，内容库里第 {'、'.join(miss)} 篇还没建包。写完再做合集，或者本人同意先收已有的几篇。")
    name = (a.name or sname or "").strip()
    if not name:
        raise zm.UserError("合集叫什么？加上名字，如 new 合集 \"财务新人的第一年\"")
    folder = ws / OUT_DIR / f"合集-{zm.safe_name(name, 30)}"
    if (folder / KIND_FILE["合集"]).exists():
        raise zm.UserError(f"已经有了：{folder / KIND_FILE['合集']}。接着改篇目")
    folder.mkdir(parents=True, exist_ok=True)
    lines = "\n".join(f"{i}. {p.name}" for i, p in enumerate(packs, 1))
    (folder / KIND_FILE["合集"]).write_text(f"""# {name}

副标题：【待填写：一句话，这个系列讲什么、给谁】

<!-- 篇目一行一篇，写内容库里的文件夹名，按这个顺序排。每篇用定稿：有公众号版本用 platforms/wechat.md，其次知乎、小红书，
都没有才用 draft.md（不含写作依据）。合集只在私域发（公众号、读者群），不发小红书。 -->

## 写在前面

【待填写：两三句，这个系列怎么来的；不想写就删掉这一节】

## 篇目

{lines}
""", encoding="utf-8")
    return folder


def resolve_in_library(ws: Path, x: str) -> Path:
    p = Path(x).expanduser()
    if p.is_dir():
        return p.resolve()
    q = ws / zm.LIBRARY_DIR / x
    if q.is_dir():
        return q
    cands = [c for c in library_packs(ws) if x in c.name]
    if len(cands) == 1:
        return cands[0]
    raise zm.UserError(f"内容库里找不到「{x}」" + (f"（有 {len(cands)} 个名字里带它，写全）" if cands else "：用 works 看文件夹名"))


def cmd_new(a) -> int:
    ws = workspace(a.workspace)
    kind = {"资料": "资料", "引流资料": "资料", "作品集": "作品集", "合集": "合集", "连载合集": "合集"}.get(a.kind)
    if not kind:
        raise zm.UserError("new 后面写 资料、作品集 或 合集")
    if kind == "资料":
        folder = new_material(ws, a, load_plan(ws))
        print(f"已建：{folder}")
        print(f"  {KIND_FILE['资料']}：资料正文（写完 check、export 出 PDF）")
        print(f"  {KEYWORD_FILE}：公众号文末、关键词回复、小红书主页三段文字")
        print(f"  {BASIS_FILE}：每一项的出处；{ck.SRC_DIR}/{ck.ORAL}：本人新说的")
    elif kind == "作品集":
        folder = new_folio(ws, a)
        print(f"已建：{folder / KIND_FILE['作品集']}（用途：{a.purpose}）")
        print("  账号、核心观点已按档案填好；代表作用 works 列出来请本人挑，量级问本人。")
    else:
        folder = new_collection(ws, a)
        print(f"已建：{folder / KIND_FILE['合集']}")
        print("  篇目按连载顺序排好了，本人看一眼顺序；副标题、写在前面写好再 check。")
    return 0


# ---------------------------------------------------------------- check

def detect_kind(folder: Path) -> str:
    for k, fn in KIND_FILE.items():
        if (folder / fn).is_file():
            return k
    raise zm.UserError(f"{folder} 里没有 资料.md、作品集.md 或 合集.md：先用 new 建")


def resolve_folder(arg: str) -> Path:
    p = Path(arg).expanduser().resolve()
    if p.is_file():
        p = p.parent
    if p.name == ck.SRC_DIR:
        p = p.parent
    if not p.is_dir():
        raise zm.UserError(f"找不到：{arg}")
    return p


def line_sections(text: str) -> list[str]:
    out, cur = [], ""
    for ln in text.splitlines():
        m = re.match(r"^##\s+(.+?)\s*$", ln)
        if m:
            cur = m.group(1)
        out.append(cur)
    return out


def only_section(text: str, name: str) -> str:
    secs = line_sections(text)
    return "\n".join(ln if s == name and not ln.startswith("## ") else "" for ln, s in zip(text.splitlines(), secs))


def for_numbers(p: pc.Piece) -> pc.Piece:
    """数字核对前去掉列表编号、「第 N 项」和表格里的发布时间。"""
    t = re.sub(r"(?m)^(\s*)(\d+)([.)、])", lambda m: m.group(1) + " " * len(m.group(2)) + m.group(3), p.text)
    t = re.sub(r"第\s*\d+\s*[项篇期集组]", lambda m: " " * len(m.group(0)), t)
    return pc.Piece(p.label, p.platform, p.rel, t)


def privacy(rep: pc.Report, piece: pc.Piece, prof: pc.Profile, kind: str) -> None:
    tmp = pc.Report()
    pc.check_privacy(tmp, piece, prof)
    contact = {k: fx for k, fx in pc.PRIVACY_FIX.items() if k in ("账号", "邮箱", "电话", "手机")}
    for lv, wh, what, msg in tmp.items:
        k = next((k for k, fx in contact.items() if msg.endswith("：" + fx)), "")
        if k and kind in CONTACT_FIX:
            lv = "⚠" if kind == "作品集" else "✗"
            msg = msg[:-len(contact[k])] + CONTACT_FIX[kind]
        rep.add(lv, wh, what, msg)


def own_units(ws: Path | None, folder: Path) -> list[tuple[str, str]]:
    """数字可以引用的本人内容：内容库、情节库原文、回报路径表。标签不用「素材」开头，免得报照抄。"""
    if not ws:
        return []
    out = []
    for p in library_packs(ws):
        for f in [p / "draft.md", *sorted((p / "platforms").glob("*.md")), *sorted((p / ck.SRC_DIR).glob("*.md"))]:
            if f.is_file():
                out.append((f"内容库 {p.name}", read(f)))
    d = ws / "情节库" / "原文"
    if d.is_dir():
        for f in sorted(d.glob("*")):
            if f.is_file() and f.suffix.lower() in zm.TEXT_EXT:
                out.append((f"情节库原文 {f.name}", read(f)))
    p = find_plan_file(ws, None)
    if p:
        try:
            out.append(("回报路径表", plan_text(p)))
        except zm.UserError:
            pass
    return out


def product_items(rep: pc.Report, piece: pc.Piece, plan: dict, strict: bool) -> None:
    named = [w for w in plan.get("products", []) if w]
    need = f"（回报路径表：私域攒到 {plan['threshold']} 人再推第一个产品）" if plan.get("threshold") else ""
    for n, ln in piece.lines():
        found = [m.group(0) for m in PRODUCT_STRONG.finditer(ln)] + [w for w in named if w in ln]
        if found:
            rep.add("✗" if strict else "⚠", pc.where(piece, n), "推产品",
                    f"「{'」「'.join(dict.fromkeys(found))}」：" + (f"引流资料、关键词回复和合集只引私域、不推产品{need}，删掉" if strict
                                                               else "作品集是介绍自己的，推产品会让人觉得在卖东西；谈合作的版本写「能合作什么」就够了"))
            continue
        weak = list(dict.fromkeys(m.group(0) for m in PRODUCT_WEAK.finditer(ln)))
        if weak:
            rep.add("⚠", pc.where(piece, n), "推产品", f"「{'」「'.join(weak)}」：像在推课、推咨询、拉群的话删掉；只是正文里讲到这件事就不用管")


def inflate_items(rep: pc.Report, piece: pc.Piece, lines_ok) -> None:
    for n, ln in piece.lines():
        if not lines_ok(n):
            continue
        found = list(dict.fromkeys(m.group(0) for m in INFLATE.finditer(ln)))
        if found:
            rep.add("⚠", pc.where(piece, n), "夸大", f"「{'」「'.join(found)}」：介绍自己用经历和做过的事说话，不给自己贴「专家」「资深」这类标签")


def oral_claims(rep: pc.Report, piece: pc.Piece, kind: str) -> None:
    """效果数字（通过率、提高了多少、几倍）只有本人口述作出处的：要拿得出原始记录。"""
    oral = f"{ck.SRC_DIR} {ck.ORAL}"
    only = {s for p, ok in rep.numbers if p.rel == piece.rel for s, locs in ok if locs and all(l == oral for l in locs)}
    if not only:
        return
    why = "引流资料会被转发、被追问" if kind == "资料" else "作品集会被 HR、合作方问到"
    seen = set()
    for n, ln in piece.lines():
        for sent in zm.sentences(ln) or [ln]:
            t = zm.nfkc(sent)
            for s in sorted(only):
                rx = rf"(?<![\d.]){re.escape(s[:-1])}\s*%" if s.endswith("%") else rf"(?<![\d.]){re.escape(s)}(?![\d.%])"
                if (n, s) in seen or not re.search(rx, t) or not (s.endswith("%") or "倍" in t or EFFECT.search(t)):
                    continue
                seen.add((n, s))
                rep.add("⚠", pc.where(piece, n), "数据",
                        f"「{sent.strip()[:40]}」：{s} 只有本人口述作出处。{why}，效果数字要拿得出原始记录（后台数据、统计表、截图）；"
                        "拿不出的，换成说得清的经过（如「评审被问倒的次数少了」）或删掉")


def basis_items(rep: pc.Report, folder: Path) -> None:
    b = zm.strip_comments(read(folder / BASIS_FILE))
    b = re.sub(r"^#.*$", "", b, flags=re.M).strip()
    if not b:
        rep.add("⚠", BASIS_FILE, "出处", "依据.md 是空的：写清每一项来自哪段经历、哪篇旧文、本人口述的哪条，本人核对时才知道没编")


def split_keyword_file(folder: Path) -> tuple[str, list[pc.Piece]]:
    raw = pc.blank_comments(read(folder / KEYWORD_FILE))
    m = re.search(r"^#\s*关键词回复[：:]\s*(.+?)\s*$", raw, re.M)
    kw = m.group(1).strip() if m else ""
    pieces = []
    for sec, pl in (("公众号文末", "公众号"), ("回复内容", "公众号"), ("小红书主页", "小红书")):
        pieces.append(pc.Piece(f"关键词回复「{sec}」（{KEYWORD_FILE}）", pl, KEYWORD_FILE, only_section(raw, sec)))
    return kw, pieces


def keyword_items(rep: pc.Report, folder: Path, ws: Path | None, kw: str, pieces: list[pc.Piece]) -> None:
    tail, reply, xhs = pieces
    if not kw or PH.search(kw):
        rep.add("✗", KEYWORD_FILE, "关键词", "第一行「# 关键词回复：」后面还没写关键词")
        return
    if len(kw) > 6:
        rep.add("⚠", KEYWORD_FILE, "关键词", f"关键词「{kw}」有 {len(kw)} 个字：读者要一字不差打出来，2–4 个字最好")
    if not tail.text.strip():
        rep.add("✗", KEYWORD_FILE, "关键词", "「公众号文末」是空的：写一句「回复「关键词」，领《资料名》」")
    elif not re.search(rf"回复\s*[「“\"]?\s*{re.escape(kw)}", tail.text):
        rep.add("✗", KEYWORD_FILE, "关键词", f"「公众号文末」里没有「回复「{kw}」」：读者不知道回复什么")
    if kw in xhs.text:
        rep.add("⚠", KEYWORD_FILE, "导流", f"「小红书主页」里写了关键词「{kw}」：小红书只写「公众号同名」，回复关键词领资料写在公众号里")
    if "【链接】" in reply.text:
        rep.ask("关键词回复：PDF 传到网盘（分享设成永久有效、只能查看），把「回复内容」里的【链接】换成分享链接；"
                "在公众号后台「自动回复 → 关键词回复」设好（选全匹配），用自己的微信给公众号发一次关键词试试")
    elif not re.search(r"https?://", reply.text):
        rep.add("⚠", KEYWORD_FILE, "关键词", "「回复内容」里没有链接，也没有【链接】：读者回复了关键词拿不到资料")
    if ws:
        said = []
        for p in library_packs(ws):
            t = read(p / "platforms" / "xhs.md")
            if t and re.search(rf"回复\s*[「“\"]?{re.escape(kw)}", t):
                said.append(p.name)
        if said:
            rep.add("⚠", KEYWORD_FILE, "导流", f"小红书版本里写了「回复{kw}」：{'、'.join(said[:3])}。小红书笔记里不写关键词，引到公众号就够了")


def folio_items(rep: pc.Report, piece: pc.Piece, ws: Path | None) -> None:
    secs = line_sections(piece.text)
    lines = piece.text.splitlines()
    for n, ln in piece.lines():
        if not DATA_WORD.search(ln):
            continue
        for m in re.finditer(r"(?<![\d.])(\d[\d,]*(?:\.\d+)?)\s*([万wW千kK]?)(\s*[+＋]|\s*(?:多|余|以上))?", ln):
            if m.group(3) or m.group(2) and m.group(1).replace(",", "").isdigit() and "." not in m.group(1):
                continue
            v = float(m.group(1).replace(",", ""))
            if v >= 10 and not re.search(r"[约近超过]\s*$", ln[:m.start()]):
                rep.add("⚠", pc.where(piece, n), "数据", f"「{m.group(0).strip()}」：作品集里只写量级（「粉丝 1000+」「累计阅读 5 万+」），不写精确数")
    rows = [r for r in table_rows(only_section(piece.text, "代表作")) if r and r[0] != "标题" and not PH.search(r[0]) and r[0].strip("【】 ")]
    if rows and not 3 <= len(rows) <= 5:
        rep.add("⚠", "作品集.md · 代表作", "篇数", f"代表作 {len(rows)} 篇：3–5 篇最好，挑最能代表自己的")
    for r in rows:
        pl = r[1] if len(r) > 1 else ""
        if not PH.search(pl) and (not pl or re.search(r"主稿|草稿|draft", pl, re.I)):
            rep.add("⚠", "作品集.md · 代表作", "平台", f"「{r[0]}」的平台写的是「{pl or '空的'}」：写发在哪个平台（公众号、小红书……），"
                    "works 里列着；只有主稿的看 brief.md 的「平台」")
    if ws and rows:
        known = [zm.canon(pack_title(p)) for p in library_packs(ws)] + [zm.canon(p.name) for p in library_packs(ws)]
        for r in rows:
            c = zm.canon(r[0])
            if c and not any(c[:12] in k or (k and k[:12] in c) for k in known):
                rep.add("⚠", "作品集.md · 代表作", "代表作", f"「{r[0]}」在内容库里没找到：确认是已经发出去的，标题和发布的一致")
    if rows:
        rep.ask(f"代表作 {len(rows)} 篇是本人挑的、都已经发出去了；平台、发布时间和实际一致")
    for i, (ln, s) in enumerate(zip(lines, secs), 1):
        if s == "联系我" and PH.search(ln):
            rep.add("⚠", pc.where(piece, i), "联系方式", "联系我还是【待填写】：PDF 里这一行先空着；求职用的，export 加 --email 出实名版，或者本人把邮箱写进来")


def collection_parts(folder: Path, ws: Path | None) -> tuple[list[tuple[Path | None, str]], list[str]]:
    """合集篇目 → [(内容包, 写的名字)]。"""
    raw = zm.strip_comments(read(folder / KIND_FILE["合集"]))
    items = [re.sub(r"^\s*\d+[.)、]\s*", "", ln).strip() for ln in only_section(raw, "篇目").splitlines()
             if re.match(r"^\s*(\d+[.)、]|[-*+])\s*\S", ln)]
    items = [re.sub(r"^[-*+]\s*", "", x) for x in items]
    out = []
    for x in items:
        try:
            out.append((resolve_in_library(ws, x) if ws else None, x))
        except zm.UserError:
            out.append((None, x))
    return out, items


def run_check(folder: Path, ws_arg: str | None = None, quiet: bool = False) -> tuple[int, dict]:
    kind = detect_kind(folder)
    ws = zm.find_workspace(ws_arg) if ws_arg else zm.find_workspace_of_pack(folder)
    if ws and not zm.profile_dir(ws).is_dir():
        ws = None
    prof = pc.load_profile(ws)
    plan = load_plan(ws) if ws else {}
    rep = pc.Report()
    main = folder / KIND_FILE[kind]
    text = pc.blank_comments(read(main))
    pieces = [pc.Piece(f"{kind}（{main.name}）", kind, main.name, text)]
    units = ck.source_units(folder, prof.pd, own_units(ws, folder))
    ctx = {"kind": kind, "ws": ws, "pieces": pieces}

    if kind == "资料":
        if (folder / KEYWORD_FILE).is_file():
            kw, kp = split_keyword_file(folder)
            keyword_items(rep, folder, ws, kw, kp)
            pieces += kp
        else:
            rep.ask(f"没有 {KEYWORD_FILE}：读者怎么领这份资料，本人想好（一般是公众号回复关键词）")
        basis_items(rep, folder)
        if re.search(rf"^##\s*{pc.BASIS}", text, re.M):
            rep.add("⚠", main.name, "依据", "「写作依据」别写在资料里（会印进 PDF）：挪到 依据.md")
        heads = [s for s in line_sections(text)]
        inflate_items(rep, pieces[0], lambda n: heads[n - 1] in ("", "关于我"))
        rep.ask("资料里每一项都是本人做过、用过的；程序只核对数字有没有出处、有没有违规说法，内容对不对本人看")
    elif kind == "作品集":
        basis_items(rep, folder)
        inflate_items(rep, pieces[0], lambda n: True)
        folio_items(rep, pieces[0], ws)
        rep.ask("账号量级是本人给的、和后台对得上；只写量级，不放后台截图")
        rep.ask("作品集一对一发（求职、申请、谈合作），不发到公开平台；实名版只在本机，用完不留在公开网盘")
    else:
        parts, _ = collection_parts(folder, ws)
        pieces[0] = pc.Piece(pieces[0].label, "合集", main.name,
                             "\n".join("" if s == "篇目" else ln for ln, s in zip(text.splitlines(), line_sections(text))))
        if not parts:
            rep.add("✗", main.name, "篇目", "「## 篇目」下面没有篇目：一行一篇，写内容库里的文件夹名")
        for i, (pack, name) in enumerate(parts, 1):
            if not pack:
                rep.add("✗", f"{main.name} · 篇目第 {i} 篇", "篇目", f"内容库里找不到「{name}」：用 works 看文件夹名，照着写")
                continue
            rel, body = final_text(pack)
            if not rel:
                rep.add("✗", f"{pack.name}", "篇目", "这个内容包里还没有稿子")
                continue
            if rel == "draft.md":
                rep.add("⚠", f"{pack.name}/{rel}", "定稿", "没有公众号、知乎、小红书版本，用的是主稿：确认主稿就是定稿")
            elif rel.endswith("xhs.md"):
                rep.add("⚠", f"{pack.name}/{rel}", "定稿", "只有小红书版本，放进合集偏短；有公众号版本更好")
            v = pack_verdict(pack)
            if not v:
                rep.add("⚠", pack.name, "检查", "这篇还没过发布前检查（zhiyan-publish-check）")
            elif "必须改" in v:
                rep.add("⚠", pack.name, "检查", f"这篇上次发布前检查是「{v}」：改过了的，重新检查一次")
            p = pc.Piece(f"第 {i} 篇（{pack.name}/{rel}）", "合集", f"{pack.name}/{rel}", body)
            pieces.append(p)
            pu = ck.source_units(pack, prof.pd, [("主稿 draft.md", pc.draft_parts(read(pack / "draft.md"))[0])] if rel != "draft.md" else [])
            privacy(rep, p, prof, "合集")
            pc.check_rules(rep, p, prof)
            pc.check_sources(rep, for_numbers(p), pu, False, [])
            product_items(rep, p, plan, True)
        rep.ask("合集只在私域发（公众号、读者群）；每篇用的是定稿，发出去以后改过的，以改过的为准")

    first = pieces[0]
    privacy(rep, first, prof, kind)
    pc.check_rules(rep, first, prof)
    pc.check_sources(rep, for_numbers(first), units, False, [])
    if kind in ("资料", "作品集"):
        oral_claims(rep, first, kind)
    if kind == "资料":
        for n, h in pc.hits(first, LEAD_ZL):
            rep.add("⚠", pc.where(first, n), "导流", f"{h}：资料里不放微信号、二维码、进群；想让人找到写「公众号同名」")
        for p in pieces[1:]:
            privacy(rep, p, prof, "")
            pc.check_rules(rep, p, prof)
            product_items(rep, p, plan, True)
    product_items(rep, first, plan, kind != "作品集")
    for p in pieces:
        ph = [x for x in zm.placeholders(p.text)]
        if kind == "作品集" and p is first:
            secs = line_sections(p.text)
            ph = [x for ln, s in zip(p.text.splitlines(), secs) if s != "联系我" for x in zm.placeholders(ln)]
        if ph:
            rep.add("✗", p.rel, "待填写", f"{len(ph)} 处【待填写】还没补：" + "；".join(dict.fromkeys(ph))[:120])

    if not prof.pd:
        rep.ask("没找到 IP 档案：档案里「不写」的内容、本人账号名都没法对，本人自己把关")
    pc.check_limits(rep, pieces, prof)
    if prof.institution:
        rep.ask(f"体制内：档案里身份是「{prof.institution}」。私域里接合作、收费之前，查清单位对兼职和有偿活动的规定")
    rep.ask("PDF 和图片里的内容程序看不到：导出后本人从头到尾翻一遍")
    if quiet:
        x = sum(i[0] == "✗" for i in rep.items)
        return (2 if x else 0), {**ctx, "rep": rep}
    code = pc.write_report(rep, folder, pieces, folder / pc.REPORT, False)
    return code, {**ctx, "rep": rep}


def cmd_check(a) -> int:
    code, _ = run_check(resolve_folder(a.target), a.workspace)
    return code


# ---------------------------------------------------------------- 排版

def runs_html(runs) -> str:
    out = []
    for r in runs:
        if r.note:
            out.append(f'<sup class="fn">{H(r.note)}</sup>')
            continue
        t = H(r.text)
        if r.code:
            t = f"<code>{t}</code>"
        if r.italic:
            t = f"<em>{t}</em>"
        if r.bold:
            t = f"<strong>{t}</strong>"
        if r.href and re.match(r"https?://", r.href):
            t = f'<a href="{H(r.href)}">{t}</a>'
        out.append(t)
    return "".join(out)


def ol_starts(md: str) -> list[int]:
    """book_md 不留列表的起始编号：照它的分块规则从原文里找回来。"""
    starts, state = [], "none"
    for ln in bm.strip_comments(md).replace("\r\n", "\n").split("\n"):
        s = ln.strip()
        if not s:
            state = "none"
            continue
        m = re.match(r"^\s{0,3}(\d+)[.)、]\s*", ln)
        if state in ("ol", "ul") and (m and state == "ol" or ln.startswith((" ", "\t"))):
            continue
        if re.match(r"^(#{1,6}\s|>|```|~~~|!\[)", s):
            state = "none"
            continue
        if re.match(r"^\s{0,3}[-*+]\s+", ln) and state != "para":
            state = "ul"
            continue
        if m and state != "para":
            starts.append(int(m.group(1)))
            state = "ol"
            continue
        state = "para"
    return starts


def blocks_html(md: str, base: Path | None, warn: list[str], items: bool = False) -> str:
    ch = bm.parse(md)
    starts = ol_starts(md)
    n_ol = sum(b.kind == "ol" for b in ch.blocks)
    if len(starts) != n_ol:
        starts = []
    k, nxt, out = 0, 1, []
    for b in ch.blocks:
        if b.kind == "h":
            lv = min(max(b.level, 2), 4)
            out.append(f"<h{lv}>{runs_html(b.runs)}</h{lv}>")
        elif b.kind in ("p", "caption"):
            out.append(f'<p class="{b.kind}">{runs_html(b.runs)}</p>')
        elif b.kind == "ul":
            out.append("<ul>" + "".join(f"<li>{runs_html(it)}</li>" for it in b.items) + "</ul>")
        elif b.kind == "ol":
            st = starts[k] if starts else nxt
            k += 1
            nxt = st + len(b.items)
            if items:
                out.append('<ol class="items">' + "".join(
                    f'<li><span class="n">{st + i}</span><div>{runs_html(it)}</div></li>' for i, it in enumerate(b.items)) + "</ol>")
            else:
                out.append(f'<ol start="{st}">' + "".join(f"<li>{runs_html(it)}</li>" for it in b.items) + "</ol>")
        elif b.kind == "quote":
            out.append("<blockquote>" + "".join(f"<p>{runs_html(it)}</p>" for it in b.items) + "</blockquote>")
        elif b.kind == "table":
            head, *rows = b.rows
            out.append("<table><thead><tr>" + "".join(f"<th>{runs_html(c)}</th>" for c in head) + "</tr></thead><tbody>"
                       + "".join("<tr>" + "".join(f"<td>{runs_html(c)}</td>" for c in r) + "</tr>" for r in rows) + "</tbody></table>")
        elif b.kind == "img":
            p = Path(b.src).expanduser()
            if base and not p.is_absolute():
                p = base / p
            if not re.match(r"https?://", b.src) and p.is_file():
                cap = f"<figcaption>{H(b.caption)}</figcaption>" if b.caption else ""
                out.append(f'<figure><img src="{p.resolve().as_uri()}" alt="{H(b.alt)}">{cap}</figure>')
            else:
                warn.append(f"图片「{b.src}」找不到（网上的图不下载），PDF 里没放")
        elif b.kind == "code":
            out.append(f"<pre>{H(b.text)}</pre>")
        elif b.kind == "hr":
            out.append("<hr>")
    if ch.notes:
        out.append('<ol class="notes">' + "".join(f"<li>{runs_html(r)}</li>" for _, r in ch.notes) + "</ol>")
    return "\n".join(out)


def split_doc(md: str) -> tuple[str, str, list[tuple[str, str]]]:
    """(一级标题, 一级标题和第一个二级标题之间的文字, [(二级标题, 内容)])。"""
    md = bm.strip_comments(md).replace("\r\n", "\n")
    title, lead, secs, cur = "", [], [], None
    for ln in md.split("\n"):
        m = re.match(r"^#\s+(.+?)\s*$", ln)
        if m and not title and cur is None:
            title = m.group(1)
            continue
        m = re.match(r"^##\s+(.+?)\s*$", ln)
        if m:
            cur = [m.group(1), []]
            secs.append(cur)
        elif cur is not None:
            cur[1].append(ln)
        else:
            lead.append(ln)
    return title, "\n".join(lead).strip(), [(h, "\n".join(b).strip()) for h, b in secs]


def subtitle_of(lead: str) -> str:
    return re.sub(r"^副标题[：:]\s*", "", lead.strip().split("\n\n")[0].replace("\n", "")).strip()


def page(css: str, body: str, vis: dict, cls: str = "") -> str:
    grid = " grid" if vis["t"].get("cover") == "grid" else ""
    return (f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>{theme_css(vis)}\n{css}</style></head>'
            f'<body class="{cls}{grid}">{body}</body></html>')


def cover_html(title: str, sub: str, vis: dict, kicker: str = "") -> str:
    av = f'<img src="{Path(vis["avatar"]).as_uri()}" alt="">' if vis["avatar"] else ""
    by = H(vis["account"]) if vis["account"] else ""
    return (f'<section class="cover"><div class="bar"></div>'
            + (f'<div class="kicker">{H(kicker)}</div>' if kicker else "")
            + f'<h1>{H(title)}</h1>' + (f'<div class="sub">{H(sub)}</div>' if sub else "")
            + (f'<div class="by">{av}<span>{by}</span></div>' if by or av else "") + "</section>")


def material_html(folder: Path, vis: dict, warn: list[str]) -> tuple[str, str, str]:
    title, lead, secs = split_doc(read(folder / KIND_FILE["资料"]))
    sub = subtitle_of(lead)
    parts = []
    for h, body in secs:
        if h == pc.BASIS:
            continue
        if h == "正文":
            parts.append(f'<div class="main">{blocks_html(body, folder, warn, items=True)}</div>')
        elif h == "关于我":
            av = f'<img src="{Path(vis["avatar"]).as_uri()}" alt="">' if vis["avatar"] else ""
            parts.append(f'<div class="about">{av}<div><h2>关于我</h2>{blocks_html(body, folder, warn)}</div></div>')
        else:
            parts.append(f"<h2>{H(h)}</h2>" + blocks_html(body, folder, warn))
    return title, sub, f'<main class="doc">{"".join(parts)}</main>'


def folio_html(folder: Path, vis: dict, warn: list[str], name: str = "", email: str = "") -> str:
    title, lead, secs = split_doc(read(folder / KIND_FILE["作品集"]))
    av = f'<img class="av" src="{Path(vis["avatar"]).as_uri()}" alt="">' if vis["avatar"] and not name else ""
    head = (f'<header>{av}<div><h1>{H(name or title)}</h1>'
            + (f'<div class="lead">{blocks_html(lead, folder, warn)}</div>' if lead else "") + "</div></header>")
    parts = []
    for h, body in secs:
        if h == pc.BASIS:
            continue
        if h == "联系我":
            body = PH.sub(email, body) if email else "\n".join(ln for ln in body.splitlines() if not PH.search(ln))
            if not body.strip():
                continue
        parts.append(f'<section><h2>{H(h)}</h2>{blocks_html(body, folder, warn)}</section>')
    return f'<main class="folio">{head}{"".join(parts)}</main>'


def collection_html(folder: Path, ws: Path | None, vis: dict, warn: list[str]) -> tuple[str, str, str]:
    title, lead, secs = split_doc(read(folder / KIND_FILE["合集"]))
    sub = subtitle_of(lead)
    parts, _ = collection_parts(folder, ws)
    pre = "".join(f'<h2>{H(h)}</h2>{blocks_html(b, folder, warn)}' for h, b in secs if h not in ("篇目", pc.BASIS))
    toc, arts = [], []
    for i, (pack, _) in enumerate(parts, 1):
        if not pack:
            continue
        rel, body = final_text(pack)
        t, b, _ = bm.split_chapter(body)
        t = t or pack_title(pack)
        b = re.sub(r"(?m)^\s*(#[^\s#][^#\n]*#?\s*)+$", "", b) if rel.endswith("xhs.md") else b
        toc.append(f'<li><a href="#a{i}"><span class="i">{i:02d}</span>{H(t)}</a></li>')
        meta = pack_date(pack)
        arts.append(f'<section class="art" id="a{i}"><div class="no">第 {i} 篇' + (f" · {meta}" if meta else "") + "</div>"
                    f"<h1>{H(t)}</h1>{blocks_html(b, (pack / rel).parent, warn)}</section>")
    front = f'<section class="front">{pre}<h2>目录</h2><ol class="toc">{"".join(toc)}</ol></section>'
    return title, sub, f'<main class="doc">{front}{"".join(arts)}</main>'


def pdf_pages(p: Path) -> int:
    return len(re.findall(rb"/Type\s*/Page(?![a-zA-Z])", p.read_bytes()))


def cmd_export(a) -> int:
    folder = resolve_folder(a.target)
    code, ctx = run_check(folder, a.workspace)
    if code:
        print("有 ✗ 没改完，先改再导出（见上面和 check.md）。")
        return 2
    kind, ws = ctx["kind"], ctx["ws"]
    if (a.name or a.email) and kind != "作品集":
        raise zm.UserError("--name、--email 只用于作品集的实名版")
    if not browser():
        raise zm.UserError("没找到 Chrome 或 Edge：Windows 自带 Edge；Mac 请安装 Chrome 或 Edge；装在别处的，用环境变量 ZHIYAN_BROWSER 写浏览器程序的完整路径")
    vis = load_visual(ws)
    css = CSS.read_text(encoding="utf-8")
    warn: list[str] = []
    made = []
    with tempfile.TemporaryDirectory(prefix="zy-kit-") as td:
        tmp = Path(td)
        if kind == "资料":
            title, sub, body = material_html(folder, vis, warn)
            out = folder / f"{zm.safe_name(title, 40)}.pdf"
            (tmp / "doc.html").write_text(page(css, cover_html(title, sub, vis) + body, vis, "kit"), encoding="utf-8")
            (tmp / "cover.html").write_text(page(css, cover_html(title, sub, vis), vis, "kit png"), encoding="utf-8")
            res = run_render({"pages": [{"html": str(tmp / "doc.html"), "pdf": str(out), "timeout": 120000},
                                        {"html": str(tmp / "cover.html"), "width": 540, "height": 720, "scale": 2}]}, tmp)
            check_render(res)
            shutil.move(str(tmp / "cover.png"), str(folder / "封面.png"))
            made += [out, folder / "封面.png"]
            print(f"PDF 共 {pdf_pages(out)} 页（含封面）。")
        elif kind == "作品集":
            # 加了真名或邮箱：普通版（发得出去的）和实名版一起出，免得只剩实名版
            real = bool(a.name or a.email)
            outs = [(folder / "作品集.pdf", "", "")] + ([(folder / "作品集-实名.pdf", a.name or "", a.email or "")] if real else [])
            jobs = []
            for i, (out, nm, em) in enumerate(outs):
                (tmp / f"folio{i}.html").write_text(page(css, folio_html(folder, vis, warn, nm, em), vis, "kit one"), encoding="utf-8")
                jobs.append({"html": str(tmp / f"folio{i}.html"), "pdf": str(out)})
            check_render(run_render({"pages": jobs}, tmp))
            pages = {out: pdf_pages(out) for out, _, _ in outs}
            over = [out for out, k in pages.items() if k > 1]
            if over:
                for out in over:
                    out.unlink(missing_ok=True)
                print(f"✗ {'、'.join(o.name for o in over)} 排出来 {max(pages.values())} 页，作品集要一页 A4（字号不缩）。删掉一些再导出：")
                print("  - 代表作留 3 篇，「一句话说明」压到 20 字以内")
                print("  - 「我是谁」压到两行；「我在讲什么」留 3 条")
                print("  - 账号只留主平台和一个辅平台")
                return 2
            made += [out for out, _, _ in outs]
            if real:
                print("作品集.pdf 是不带真名的；作品集-实名.pdf 只在本机：一对一发给 HR、合作方，不传公开网盘，作品集.md 里没有存真名。")
        else:
            title, sub, body = collection_html(folder, ws, vis, warn)
            out = folder / f"{zm.safe_name(title, 40)}.pdf"
            (tmp / "doc.html").write_text(page(css, cover_html(title, sub, vis, "合集") + body, vis, "kit"), encoding="utf-8")
            check_render(run_render({"pages": [{"html": str(tmp / "doc.html"), "pdf": str(out), "timeout": 300000}]}, tmp))
            made.append(out)
            print(f"PDF 共 {pdf_pages(out)} 页。")
    for w in dict.fromkeys(warn):
        print(f"  ⚠ {w}")
    for f in made:
        print(f"✓ {f}")
    print("导出后请本人从头到尾翻一遍 PDF：排版、换页、图片里的内容程序看不到。")
    return 0


def check_render(res: dict) -> None:
    errs = [p.get("error") for p in res.get("pages", []) if p.get("error")]
    if errs:
        raise zm.UserError("；".join(errs))


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    b = browser()
    if b:
        print(f"  ✓ 出 PDF 用的浏览器：{b}")
        if os.environ.get("CODEX_SANDBOX"):
            print("  · 现在在 Codex 沙箱里：export 要打开浏览器，得在沙箱外运行（对 export 命令申请提权，本人同意即可）")
    else:
        ok = False
        print("  ✗ 没找到 Chrome 或 Edge：Windows 自带 Edge；Mac 请安装 Chrome 或 Edge；"
              "装在别处的，用环境变量 ZHIYAN_BROWSER 写浏览器程序的完整路径")
    try:
        ws = workspace(a.workspace)
        print(f"  ✓ IP 档案：{zm.profile_dir(ws)}")
        vis = load_visual(ws)
        print(f"  · 账号名：{vis['account'] or '档案「平台」里还没写'}；公众号：{vis['wechat'] or '没写'}；配色：{vis['name']}")
        p = find_plan_file(ws, None)
        print(f"  {'✓' if p else '·'} 回报路径表：{p or '没找到（文件名带「回报路径表」的放进这个文件夹；没有也能做）'}")
        print(f"  · 内容库：{len(library_packs(ws))} 条内容")
    except zm.UserError as e:
        ok = False
        print(f"  ✗ {e}")
    print("程序只在本机读写文件，不联网、不上传、不调用模型、不花钱。")
    print("结论：" + ("可以开始。" if ok else "先按上面 ✗ 的提示处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="private_kit.py", description="私域物料：引流资料、关键词回复、作品集、合集")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查浏览器、档案、回报路径表")
    s.add_argument("--workspace")
    s = sub.add_parser("plan", help="读回报路径表，列出要做的物料")
    s.add_argument("table", nargs="?", help="回报路径表文件；不写就在工作区里找")
    s.add_argument("--workspace")
    s = sub.add_parser("find", help="在本人写过的内容里找")
    s.add_argument("words", nargs="+")
    s.add_argument("--limit", type=int, default=40)
    s.add_argument("--workspace")
    s = sub.add_parser("works", help="列出内容库")
    s.add_argument("--workspace")
    s = sub.add_parser("new", help="建 资料 / 作品集 / 合集")
    s.add_argument("kind", help="资料、作品集 或 合集")
    s.add_argument("name", nargs="?", help="资料名或合集名")
    s.add_argument("--keyword", help="资料：公众号回复什么领资料")
    s.add_argument("--for", dest="reader", help="资料：给谁用")
    s.add_argument("--purpose", choices=("求职", "合作"), default="求职", help="作品集：求职（联系我写邮箱）或 合作（写公众号）")
    s.add_argument("--series", help="合集：连载名")
    s.add_argument("--packs", nargs="+", help="合集：按顺序写内容包文件夹名")
    s.add_argument("--workspace")
    s = sub.add_parser("check", help="检查物料文字")
    s.add_argument("target", help="物料文件夹")
    s.add_argument("--workspace")
    s = sub.add_parser("export", help="检查通过后出 PDF")
    s.add_argument("target", help="物料文件夹")
    s.add_argument("--name", help="作品集：实名版写的真名（只用在这次导出的 PDF 里，不存）")
    s.add_argument("--email", help="作品集：实名版的邮箱（只用在这次导出的 PDF 里，不存）")
    s.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "plan": cmd_plan, "find": cmd_find, "works": cmd_works, "new": cmd_new,
          "check": cmd_check, "export": cmd_export}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
