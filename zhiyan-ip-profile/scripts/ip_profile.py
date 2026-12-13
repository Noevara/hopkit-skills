#!/usr/bin/env python3
"""zhiyan-ip-profile：建 IP 档案、分析旧文风格、检查档案、导出「我的写稿 Skill」（纯标准库）。

子命令：
  doctor                         检查运行环境，显示档案在哪
  init   [--workspace 文件夹]     建「IP档案」（已有的文件不覆盖）
  scan   旧文... [--workspace]    读 3–10 篇旧文，算风格基线，存一份旧文副本，写进 style.md
  check  [--workspace]           检查档案：没填完的、个人故事、正例是不是旧文原句、视觉设置、账号装修
  card   [--workspace]           按 profile.md 出定位卡：定位卡.md 和 定位卡.png（PNG 用本机 Chrome / Edge）
  decor  [--platform 小红书,视频号] 写 账号装修.md：各平台名字、简介的要求和候选；再运行一次核对候选
  export [--workspace] [--name]  把档案导出成一个独立的写稿 Skill
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
import os
import shutil
import statistics
import subprocess
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import quote_check as qc  # noqa: E402
import zy_media as zm  # noqa: E402

TEMPLATES = HERE.parent / "assets" / "templates"
THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))
PLATFORMS = json.loads((HERE.parent / "assets" / "platforms.json").read_text(encoding="utf-8"))
CARD_HTML = HERE.parent / "assets" / "card.html"
CARD_MD, CARD_PNG, DECOR_MD = "定位卡.md", "定位卡.png", "账号装修.md"
OLD_DIR = "旧文"
ANALYSIS = "分析.md"
MIN_ARTICLES, MAX_ARTICLES = 3, 30
FUNC_HEAD = set("的了是在和与就也都把被对从而")
FUNC_TAIL = set("的了在和与把被对从而是")


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------- doctor / init

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ws = zm.find_workspace(a.workspace, must_exist=False)
    pd = zm.profile_dir(ws)
    if pd.is_dir():
        have = [f for f in zm.PROFILE_FILES if (pd / f).exists()]
        print(f"  ✓ IP 档案：{pd}（{len(have)}/{len(zm.PROFILE_FILES)} 个文件）")
        old = pd / OLD_DIR
        n = len(list(old.glob("[0-9][0-9]-*.md"))) if old.is_dir() else 0
        print(f"  {'✓' if n else '·'} 旧文副本：{n} 篇")
    else:
        print(f"  · 还没有 IP 档案，运行 init 会建在：{pd}")
    try:
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=30)
        b = json.loads(r.stdout or "{}").get("browser")
    except (zm.UserError, ValueError, OSError, subprocess.TimeoutExpired):
        b = None
    if b:
        print(f"  ✓ 出定位卡图片用的浏览器：{b}")
        if os.environ.get("CODEX_SANDBOX"):
            print("  · 现在在 Codex 沙箱里：card 要打开浏览器，得在沙箱外运行（对 card 命令申请提权，本人同意即可）")
    else:
        print("  · 没找到 Chrome 或 Edge：定位卡只能出文字版（Windows 自带 Edge；Mac 请装 Chrome 或 Edge）")
    print("程序只在本机读写文件，不联网、不上传。")
    print("结论：运行环境正常。")
    return 0


def cmd_init(a) -> int:
    ws = zm.find_workspace(a.workspace, must_exist=False)
    pd = zm.profile_dir(ws)
    pd.mkdir(parents=True, exist_ok=True)
    (ws / zm.LIBRARY_DIR).mkdir(exist_ok=True)
    made, kept = [], []
    for name in zm.PROFILE_FILES:
        dst = pd / name
        if dst.exists():
            kept.append(name)
        else:
            shutil.copy2(TEMPLATES / name, dst)
            made.append(name)
    zm.remember_workspace(ws)
    print(f"IP 档案：{pd}")
    print(f"内容库：{ws / zm.LIBRARY_DIR}")
    if made:
        print("新建：" + "、".join(made))
    if kept:
        print("已有、没动：" + "、".join(kept))
    print("下一步：问答填 profile.md；有旧文的运行 scan 分析风格。")
    return 0


# ---------------------------------------------------------------- scan

def _title_of(text: str, path: Path) -> str:
    for ln in text.splitlines():
        ln = re.sub(r"^#+\s*", "", ln).strip()
        if 2 <= len(ln) <= 60:
            return ln
    return path.stem


def _ngrams(text: str, lo: int = 3, hi: int = 6) -> Counter:
    c: Counter = Counter()
    for run in re.findall(r"[㐀-鿿豈-﫿]{%d,}" % lo, text):
        for n in range(lo, hi + 1):
            for i in range(len(run) - n + 1):
                c[run[i:i + n]] += 1
    return c


def _merge(ms: list[dict]) -> dict:
    keys = [k for k in ms[0] if k not in ("字数", "句数", "段数")]
    out = {k: round(statistics.median(m[k] for m in ms), 3 if "占比" in k else 1) for k in keys}
    out["篇数"] = len(ms)
    out["单篇字数中位数"] = int(statistics.median(m["字数"] for m in ms))
    return out


def _clear_old(old: Path) -> None:
    if old.is_dir():
        for f in old.glob("[0-9][0-9]-*.md"):
            f.unlink()


def cmd_scan(a) -> int:
    ws = zm.find_workspace(a.workspace, must_exist=False)
    pd = zm.profile_dir(ws)
    if not (pd / "style.md").exists():
        raise zm.UserError(f"{pd} 里还没有 style.md，先运行 init")
    files, skipped = zm.collect_files(a.items)
    pd_res = pd.resolve()
    files = [f for f in files if pd_res not in f.parents]
    arts, seen, notes = [], set(), []
    for f in files:
        try:
            text = zm.read_doc(f).strip()
        except zm.UserError as e:
            skipped.append((f, str(e)))
            continue
        h = hashlib.sha1(zm.canon(text).encode()).hexdigest()
        if h in seen:
            skipped.append((f, "和前面某篇内容相同，没重复算"))
            continue
        seen.add(h)
        n = zm.char_count(text)
        if n < 150:
            skipped.append((f, f"只有 {n} 字，太短，不能代表风格"))
            continue
        if zm.cjk_ratio(text) < 0.3:
            notes.append(f"{f.name} 中文很少，基线按中文写作算，参考价值有限")
        arts.append((f, text))
    if len(arts) > MAX_ARTICLES:
        raise zm.UserError(f"读到 {len(arts)} 篇，太多了。挑 3–10 篇最能代表自己风格的放进一个文件夹再试")
    if not arts:
        for f, why in skipped:
            print(f"  没读：{f.name}（{why}）")
        raise zm.UserError("一篇能用的旧文都没有读到")

    old = pd / OLD_DIR
    old.mkdir(exist_ok=True)
    _clear_old(old)
    ms, saved = [], []
    tone_hits: dict[str, list[tuple[str, str]]] = defaultdict(list)
    grams_by_art: list[Counter] = []
    for i, (f, text) in enumerate(arts, 1):
        title = _title_of(text, f)
        dst = old / f"{i:02d}-{zm.safe_name(title, 20)}.md"
        dst.write_text(f"<!-- 来源：{f.name} -->\n\n{text}\n", encoding="utf-8")
        saved.append((dst.name, f.name, zm.char_count(text)))
        ms.append(zm.measure(text))
        for r, hit in zm.find_phrases(text, zm.AI_TONE):
            tone_hits[r.label].append((dst.name, hit))
        grams_by_art.append(_ngrams(zm.strip_md(text)))

    base = _merge(ms)
    need = 2 if len(arts) >= 3 else 1
    own = sorted(lbl for lbl, hits in tone_hits.items() if len({h[0] for h in hits}) >= need)
    base["本人常用的AI腔条目"] = own

    df: Counter = Counter()
    tot: Counter = Counter()
    for g in grams_by_art:
        for w, c in g.items():
            df[w] += 1
            tot[w] += c
    cand = [w for w in df if df[w] >= max(2, (len(arts) + 1) // 2) and tot[w] >= 3
            and w[0] not in FUNC_HEAD and w[-1] not in FUNC_TAIL]
    cand.sort(key=lambda w: (-df[w], -tot[w], -len(w)))
    picked: list[str] = []
    for w in cand:
        if any(w in p and tot[w] <= tot[p] + 1 for p in picked):
            continue
        picked = [p for p in picked if not (p in w and tot[p] <= tot[w] + 1)]
        picked.append(w)
        if len(picked) >= 30:
            break

    style = pd / "style.md"
    md = style.read_text(encoding="utf-8")
    block = (f"{zm.BASELINE_START}\n## 基线\n\n由 {len(arts)} 篇旧文算出，写稿技能用它对照新稿。"
             f"{dt.date.today().isoformat()} 生成。\n\n```json\n"
             f"{json.dumps(base, ensure_ascii=False, indent=2)}\n```\n{zm.BASELINE_END}")
    rx = re.compile(re.escape(zm.BASELINE_START) + r".*?" + re.escape(zm.BASELINE_END), re.S)
    md = rx.sub(lambda _: block, md) if rx.search(md) else md.rstrip() + "\n\n" + block + "\n"
    style.write_text(md, encoding="utf-8")

    rep = [f"# 旧文分析\n\n{dt.date.today().isoformat()}，共 {len(arts)} 篇。原文没动，副本在本文件夹。\n",
           "## 读了哪些\n", "| 副本 | 原文件 | 字数 |", "|---|---|---|"]
    rep += [f"| {a_} | {b_} | {c_} |" for a_, b_, c_ in saved]
    if skipped:
        rep += ["\n## 没读的\n"] + [f"- {f.name}：{why}" for f, why in skipped]
    rep += ["\n## 基线（各篇取中位数）\n", "| 指标 | 数值 | 怎么理解 |", "|---|---|---|",
            f"| 句长中位数 | {base['句长中位数']} 字 | 一句话一般多长（不算标点） |",
            f"| 句长 P90 | {base['句长P90']} 字 | 长句大概多长；新稿里明显更长的句子要拆 |",
            f"| 段长中位数 | {base['段长中位数']} 字 | 一段一般多长 |",
            f"| 感叹句 / 问句 | {base['感叹句占比']:.0%} / {base['问句占比']:.0%} | 语气起伏 |",
            f"| 每千字：我 / 你 | {base['每千字我']} / {base['每千字你']} | 多讲自己还是多对读者说 |",
            f"| 每千字语气词 | {base['每千字语气词']} | 吧、呢、啊…口语程度 |",
            f"| 每千字表情 | {base['每千字表情']} | |",
            f"| 单篇字数 | {base['单篇字数中位数']} 字 | |"]
    rep += ["\n## 反复出现的说法（候选，由 Codex 和本人挑出真正有个人特色的写进「常用表达」）\n"]
    rep += [f"- {w}（{df[w]} 篇，共 {tot[w]} 次）" for w in picked] or ["- 没有找到在多篇里反复出现的说法"]
    rep += ["\n## 旧文里的「AI 腔」\n",
            "下面这些通常算 AI 腔。本人在多篇里都用的，记为本人习惯，写稿时不再提示：\n"]
    if tone_hits:
        for lbl, hits in sorted(tone_hits.items(), key=lambda x: -len(x[1])):
            mark = "本人习惯" if lbl in own else "偶尔"
            ex = "；".join(f"{h}（{n_}）" for n_, h in hits[:3])
            rep.append(f"- **{lbl}**：{mark}，{len({h[0] for h in hits})} 篇。{ex}")
    else:
        rep.append("- 没有")
    if notes:
        rep += ["\n## 提醒\n"] + [f"- {x}" for x in notes]
    (old / ANALYSIS).write_text("\n".join(rep) + "\n", encoding="utf-8")

    print(f"读了 {len(arts)} 篇，副本和分析在：{old}")
    for f, why in skipped:
        print(f"  没读：{f.name}（{why}）")
    for x in notes:
        print(f"  提醒：{x}")
    if len(arts) < MIN_ARTICLES:
        print(f"  提醒：只有 {len(arts)} 篇，基线不太稳。最好 3–10 篇，越能代表本人风格越好")
    print(f"基线：句长中位数 {base['句长中位数']} 字，段长中位数 {base['段长中位数']} 字，"
          f"感叹句 {base['感叹句占比']:.0%}，每千字语气词 {base['每千字语气词']}")
    used = {lbl: "、".join(dict.fromkeys(h for _, h in tone_hits[lbl])) for lbl in own}
    print("本人常用、不再当 AI 腔提示的：" + ("；".join(f"{used[l]}（属于「{l}」这类）" for l in own) or "无"))
    print(f"反复出现的说法候选 {len(picked)} 条，见 {ANALYSIS}")
    print("基线已写进 style.md。下一步：读旧文副本和分析，填 style.md 的规则和正反例，再运行 check。")
    return 0


# ---------------------------------------------------------------- check

class Report:
    def __init__(self) -> None:
        self.items: list[tuple[str, str, str]] = []

    def add(self, level: str, where: str, msg: str) -> None:
        self.items.append((level, where, msg))

    def count(self, level: str) -> int:
        return sum(1 for x in self.items if x[0] == level)

    def print(self) -> None:
        for lv in ("✗", "⚠", "✓"):
            for level, where, msg in self.items:
                if level == lv:
                    print(f"  {level} {where}：{msg}")


def _old_texts(pd: Path) -> list[tuple[str, str]]:
    old = pd / OLD_DIR
    if not old.is_dir():
        return []
    return [(f.name, zm.canon(zm.strip_md(f.read_text(encoding="utf-8")))) for f in sorted(old.glob("[0-9][0-9]-*.md"))]


def _quotes(block: str | None) -> list[str]:
    if not block:
        return []
    out, cur = [], []
    for ln in block.splitlines():
        if ln.lstrip().startswith(">"):
            cur.append(re.sub(r"^\s*>\s?", "", ln))
        elif cur:
            out.append(" ".join(cur).strip())
            cur = []
    if cur:
        out.append(" ".join(cur).strip())
    return [q for q in out if q]


def _quote_parts(q: str) -> list[str]:
    return [p for p in re.split(r"\s*(?:…+|\.{3,}|（略）|\(略\))\s*", q) if p.strip()]


# ---------------------------------------------------------------- 个人故事

STORY_PARTS = ("起点", "转折", "结果", "对别人的意义")
STORY_MIN, STORY_MAX = 250, 350
_PART_RX = re.compile(r"^\s*(?:#{3,6}\s*|\*\*\s*|【)?(起点|转折|结果|对别人的意义|意义)\s*(?:\*\*|】)?\s*(?:[：:]|$)", re.M)
# 自己给自己的评价：故事和定位只写事实
BOAST = re.compile(r"资深|深耕|顶级|顶尖|知名|著名|大咖|大牛|权威|首席|领军|泰斗|殿堂|传奇|天才|学霸|"
                   r"一流|业界领先|行业领先|多年经验|丰富经验|经验丰富|无数|众多粉丝|备受|广受好评")
_CN_DIGIT = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CN_NUM = re.compile(r"(?<!第)([零一二两三四五六七八九十百]+)(?=\s*(?:年|岁|次|篇|个|天|月|周|份|门|届|位|本|场|轮|遍|条|万|千))")


def _cn_int(s: str) -> int | None:
    if "百" in s:
        a, _, b = s.partition("百")
        hi = _CN_DIGIT.get(a, 1 if not a else None)
        lo = _cn_int(b.lstrip("零")) if b else 0
        return None if hi is None or lo is None else hi * 100 + lo
    if "十" in s:
        a, _, b = s.partition("十")
        tens = _CN_DIGIT.get(a, 1 if not a else None)
        ones = _CN_DIGIT.get(b, 0 if not b else None)
        return None if tens is None or ones is None else tens * 10 + ones
    return _CN_DIGIT.get(s) if len(s) == 1 else None


def arabize(text: str) -> str:
    """「三年」「二十七岁」换成阿拉伯数字，故事和档案用同一种写法比对。"""
    def rep(m: re.Match) -> str:
        v = _cn_int(m.group(1))
        return m.group(0) if v is None else str(v)
    return _CN_NUM.sub(rep, unicodedata.normalize("NFKC", text))


def check_story(rep: Report, story: str, prof: str) -> None:
    where = "profile.md 个人故事"
    found = {("对别人的意义" if m.group(1) == "意义" else m.group(1)) for m in _PART_RX.finditer(story)}
    if not found:
        rep.add("⚠", where, "没分出四段：按「起点、转折、结果、对别人的意义」写，每段前面加小标题（### 起点），check 才能看出齐不齐")
    elif len(found) < 4:
        rep.add("⚠", where, "少了：" + "、".join(p for p in STORY_PARTS if p not in found))
    body = _PART_RX.sub("", story)
    n = zm.char_count(body)
    if not STORY_MIN <= n <= STORY_MAX:
        rep.add("⚠", where, f"{n} 字，建议 {STORY_MIN}–{STORY_MAX} 字（300 字左右）：" + ("太短，读者记不住转折" if n < STORY_MIN else "删掉细节，留住转折"))
    for w in dict.fromkeys(m.group(0) for m in BOAST.finditer(body)):
        rep.add("⚠", where, f"「{w}」是给自己下的评价：换成事实（做了几年、做了什么）")
    for r, hit in zm.find_phrases(body, zm.ABSOLUTE):
        rep.add("⚠", where, f"「{hit}」（{r.label}）：{r.fix}")
    others = re.sub(r"^##\s+个人故事.*?(?=^##\s|\Z)", "", prof, flags=re.S | re.M)
    idx = qc.NumberIndex([("档案", arabize(others))])
    for s, pct in dict.fromkeys(qc.numbers_in(arabize(body), skip_small=False)):
        if s in ("0", "1") or idx.find(s, pct)[0]:
            continue
        v = s + ("%" if pct else "")
        rep.add("⚠", where, f"数字「{v}」在档案其他地方找不到：是本人说的，就也写进「我是谁 → 经历」；不是就删掉")


# ---------------------------------------------------------------- 账号装修

_LEAD = re.compile(r"微信号?|威信|薇信|v信|vx|wx|weixin|wechat|加\s*[vV微薇]|[vV]\s*[:：]|私\s*[vV]|扣扣|qq|手机号?|电话|"
                   r"(?<!\d)1[3-9]\d{9}(?!\d)|二维码|私域|进群|加群|社群", re.I)
_EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+")
_ORG = re.compile(r"(?:(?![我你他她在读的是了和与从到去上进考做])[一-鿿]){2,10}(?:大学|学院|研究院|研究所|科学院|医院)")


def norm_platform(s: str) -> str | None:
    k = re.sub(r"\s+", "", s).lower()
    for name, p in PLATFORMS["platforms"].items():
        if k in {re.sub(r"\s+", "", x).lower() for x in [name, *p.get("aliases", [])]}:
            return name
    return None


def name_len(s: str, cjk2: bool | None) -> int:
    if not cjk2:
        return len(s)
    return sum(2 if unicodedata.east_asian_width(c) in ("W", "F") else 1 for c in s)


def limit_text(p: dict, what: str) -> str:
    if what == "name":
        if p.get("name_max") is None:
            return "上限未核实"
        unit = "字符（汉字算 2）" if p.get("name_cjk2") else "字"
        lo = f"{p['name_min']}–" if p.get("name_min") else "最多 "
        return f"{lo}{p['name_max']} {unit}"
    if p.get("bio_max") is None:
        return "上限未核实"
    lo = f"{p['bio_min']}–" if p.get("bio_min") else "最多 "
    return f"{lo}{p['bio_max']} 字"


def check_account_text(rep: Report, where: str, plat: str | None, kind: str, text: str, compl: dict) -> None:
    """kind：name 名字 / bio 简介。超字数、导流、极限词、承诺 → ✗；不实名却写了单位 → ⚠。"""
    label = "名字" if kind == "name" else PLATFORMS["platforms"].get(plat or "", {}).get("bio_label", "简介")
    if plat:
        p = PLATFORMS["platforms"][plat]
        hi, lo = p.get(f"{kind}_max"), p.get(f"{kind}_min")
        n = name_len(text, p.get("name_cjk2")) if kind == "name" else len(re.sub(r"\n", "", text)) + text.count("\n")
        note = "" if p.get("verified") else "（上限没有官方出处，以 App 里的提示为准）"
        if hi and n > hi:
            rep.add("✗", where, f"{label} {n} {'字符' if kind == 'name' and p.get('name_cjk2') else '字'}，超过{plat}上限 {hi}{note}：{text[:24]}")
        elif lo and n < lo:
            rep.add("✗", where, f"{label}只有 {n} 字符，{plat}至少要 {lo}：{text}")
    for m in dict.fromkeys(x.group(0) for x in _LEAD.finditer(text)):
        rep.add("✗", where, f"{label}里有「{m}」：平台不许在主页留微信、手机号等联系方式（导流会被清空资料或限流）；"
                "想让人找到你，写「公众号同名」")
    if _EMAIL.search(text):
        rep.add("⚠", where, f"{label}里有邮箱：B 站、知乎一般可以，小红书、抖音可能算导流")
    for r, hit in zm.find_phrases(text, zm.ABSOLUTE + zm.PROMISE):
        rep.add("✗", where, f"{label}里有「{hit}」（{r.label}）：{r.fix}")
    for w in dict.fromkeys(m.group(0) for m in BOAST.finditer(text)):
        rep.add("⚠", where, f"{label}里「{w}」是给自己下的评价：换成事实")
    if compl["hide_org"]:
        for m in dict.fromkeys(x.group(0) for x in _ORG.finditer(text)):
            rep.add("⚠", where, f"{label}里有「{m}」，但合规边界写着「{compl['why']}」：换成「985 博士」「某高校」这类范围，或先和本人确认")


def compliance(secs: dict[str, str]) -> dict:
    body = zm.find_section(secs, "合规边界") or ""
    real = re.search(r"是否实名[：:]\s*(.+)", body)
    real = real.group(1).strip() if real and not zm.placeholders(real.group(1)) else ""
    know = re.search(r"单位和导师是否知道[：:]\s*(.+)", body)
    know = know.group(1).strip() if know and not zm.placeholders(know.group(1)) else ""
    hide = bool(re.search(r"不实名|匿名", real)) or bool(re.search(r"不知道|都不知|不想让", know))
    why = real if re.search(r"不实名|匿名", real) else know
    return {"real": real, "know": know, "hide_org": hide, "why": why}


def decor_entries(block: str) -> list[tuple[str, dict[str, str]]]:
    """## 账号装修 下的「### 平台」小节 → [(平台, {名字, 简介, 头像, 背景图})]；简介可以多行（下一行前面空两格）。"""
    out: list[tuple[str, dict[str, str]]] = []
    cur, key = None, None
    for ln in block.splitlines():
        m = re.match(r"^#{3,6}\s*(.+?)\s*$", ln)
        if m:
            cur, key = {}, None
            out.append((re.sub(r"[（(].*$", "", m.group(1)).strip(), cur))
            continue
        if cur is None:
            continue
        m = re.match(r"^\s*[-*+]\s*([^：:]{1,8})[：:]\s*(.*)$", ln)
        if m:
            key = m.group(1).strip()
            cur[key] = m.group(2).strip()
        elif key and ln.startswith(("  ", "\t")) and ln.strip():
            cur[key] += "\n" + ln.strip()
        elif not ln.strip():
            key = None
    return out


def platform_rows(secs: dict[str, str]) -> list[tuple[str, str, str, str]]:
    rows = []
    for ln in (zm.find_section(secs, "平台") or "").splitlines():
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and ln.strip().startswith("|") and cells[0] not in ("平台", "") and not set(cells[0]) <= set("-: "):
            cells += [""] * (4 - len(cells))
            rows.append(tuple(cells[:4]))
    return rows


def check_decor(rep: Report, pd: Path, secs: dict[str, str]) -> None:
    compl = compliance(secs)
    block = zm.find_section(secs, "账号装修")
    entries = decor_entries(block or "")
    done = set()
    for plat_raw, f in entries:
        plat = norm_platform(plat_raw)
        where = f"profile.md 账号装修 {plat_raw}"
        if not plat:
            rep.add("⚠", where, f"不认识这个平台，没核对字数（认识的：{'、'.join(PLATFORMS['platforms'])}）")
        done.add(plat)
        name = f.get("名字", "")
        bio = next((v for k, v in f.items() if re.search(r"简介|介绍|签名", k)), "")
        if name and not zm.placeholders(name):
            check_account_text(rep, where, plat, "name", name, compl)
        if bio and not zm.placeholders(bio):
            check_account_text(rep, where, plat, "bio", bio, compl)
        if not name or not bio:
            rep.add("⚠", where, "名字或简介还没写")
    for plat_raw, acct, _, intro in platform_rows(secs):
        plat = norm_platform(plat_raw)
        if plat in done or zm.placeholders(plat_raw):
            continue
        where = f"profile.md 平台 {plat_raw}"
        if acct and not zm.placeholders(acct):
            check_account_text(rep, where, plat, "name", acct, compl)
        if intro and not zm.placeholders(intro):
            check_account_text(rep, where, plat, "bio", intro, compl)
    if block is None:
        rep.add("⚠", "profile.md", "还没有「账号装修」：运行 decor 列出各平台的名字、简介候选，挑定后加进来（不影响写稿）")
    elif not entries:
        rep.add("⚠", "profile.md", "「账号装修」还空着：运行 decor 列候选，挑定后照注释里的样子写进来")


# ---------------------------------------------------------------- 检查整份档案

def core_views(secs: dict[str, str]) -> list[str]:
    out = []
    for x in zm.bullet_items(zm.find_section(secs, "核心观点")):
        if not filled(x):
            continue
        x = x.strip().rstrip("。")
        if len(x) > 2 and (x[0], x[-1]) in (("「", "」"), ("“", "”"), ('"', '"')):
            x = x[1:-1].strip().rstrip("。")
        out.append(x)
    return out


def check_views(rep: Report, secs: dict[str, str]) -> None:
    body = zm.find_section(secs, "核心观点")
    if body is None:
        rep.add("⚠", "profile.md", "还没有「核心观点」一节：加在「凭什么是我」后面，写 3–5 条会反复讲的判断，选题和写稿都围着它转")
        return
    views = core_views(secs)
    if not views:
        rep.add("⚠", "profile.md", "「核心观点」还没填：问本人从经历里得出、会反复讲的 3–5 个判断")
        return
    if zm.placeholders(body):
        rep.add("⚠", "profile.md", "「核心观点」还有【待填写】")
    if not 3 <= len(views) <= 5:
        rep.add("⚠", "profile.md", f"核心观点写了 {len(views)} 条，3–5 条最好：太少撑不起选题，太多读者记不住")
    for v in views:
        if zm.char_count(v) > 30:
            rep.add("⚠", "profile.md 核心观点", f"{zm.char_count(v)} 字，一句话说完（30 字以内）：{v[:30]}…")
    for r, hit in zm.find_phrases("\n".join(views), zm.ABSOLUTE):
        rep.add("⚠", "profile.md 核心观点", f"「{hit}」（{r.label}）：{r.fix}")


def check_profile(pd: Path, decor: bool = True) -> Report:
    rep = Report()
    for name in zm.PROFILE_FILES:
        if not (pd / name).exists():
            rep.add("✗", name, "文件不在，运行 init 补上")
    if rep.count("✗"):
        return rep

    prof = zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8"))
    secs = zm.sections(prof)
    for must in ("我是谁", "讲给谁", "凭什么是我"):
        body = zm.find_section(secs, must)
        if body is None:
            rep.add("✗", "profile.md", f"缺少「{must}」一节")
        elif zm.placeholders(body) or not re.sub(r"[-*\s|]", "", body):
            rep.add("✗", "profile.md", f"「{must}」还没填完，写稿全靠这三问")
    story = zm.find_section(secs, "个人故事") or ""
    if zm.placeholders(story):
        rep.add("⚠", "profile.md", "个人故事还没写；写个人经历类内容时会缺素材")
    elif story.strip():
        check_story(rep, story, prof)
    check_views(rep, secs)
    for name in ("内容方向", "平台", "合规边界"):
        body = zm.find_section(secs, name) or ""
        if zm.placeholders(body):
            rep.add("⚠", "profile.md", f"「{name}」还有【待填写】")

    style_raw = (pd / "style.md").read_text(encoding="utf-8")
    style = zm.strip_comments(style_raw)
    ssecs = zm.sections(style)
    left = [k for k, v in ssecs.items() if k != "基线" and zm.placeholders(v)]
    if left:
        rep.add("⚠", "style.md", "还有【待填写】：" + "、".join(left))
    olds = _old_texts(pd)
    base = zm.read_baseline(style_raw)
    if not base:
        rep.add("⚠", "style.md", "没有基线（还没分析旧文）。没有旧文也能用，但写稿技能没法拿数字对照风格")
    elif not olds:
        rep.add("⚠", "style.md", f"有基线，但 {OLD_DIR}/ 里没有旧文副本，正例没法核对；重新运行 scan")
    pos = _quotes(zm.find_section(ssecs, "正例"))
    pos = [q for q in pos if not zm.placeholders(q)]
    if olds:
        bad = 0
        for q in pos:
            parts = _quote_parts(q)
            if not parts or len(zm.canon("".join(parts))) < 6:
                rep.add("⚠", "style.md 正例", f"太短，看不出风格：{q[:30]}")
                continue
            if not all(any(zm.canon(p) in t for _, t in olds) for p in parts):
                bad += 1
                rep.add("✗", "style.md 正例", f"在旧文里找不到原句（正例必须一字不改）：{q[:40]}")
        if pos and not bad:
            rep.add("✓", "style.md 正例", f"{len(pos)} 条都是旧文原句")
        common = zm.bullet_items(zm.find_section(ssecs, "常用表达"))
        for it in common:
            w = re.split(r"\s*(?:（|\(|：|:|——)", it, maxsplit=1)[0].strip("「」“”\"' ")
            if w and "待填写" not in it and not any(zm.canon(x) in t for x in re.split(r"\s*[/／、]\s*", w) if zm.canon(x) for _, t in olds):
                rep.add("⚠", "style.md 常用表达", f"旧文里没出现过：{w}。确认是本人的说法再保留")
    if not pos:
        rep.add("⚠", "style.md", "还没有正例；写稿时没有原句可以模仿")
    banned = zm.style_banned(style_raw)
    if banned:
        rep.add("✓", "style.md 禁用表达", f"{len(banned)} 个词，写稿时会逐个检查")

    try:
        vis = json.loads((pd / "visual.json").read_text(encoding="utf-8"))
        if not isinstance(vis, dict):
            raise ValueError("最外层应该是 {…}")
    except ValueError as e:
        rep.add("✗", "visual.json", f"格式不对（{e}）。常见原因是少了逗号或引号用了中文的")
        vis = None
    if vis is not None:
        th = vis.get("theme", "")
        if th not in THEMES["themes"]:
            rep.add("✗", "visual.json", f"theme「{th}」不存在，可选：{'、'.join(THEMES['themes'])}")
        pc = str(vis.get("primary") or "")
        if pc and not re.fullmatch(r"#[0-9A-Fa-f]{6}", pc):
            rep.add("✗", "visual.json", f"primary「{pc}」要写成 #RRGGBB，或留空用主题的颜色")
        if vis.get("font", "sans") not in THEMES["fonts"]:
            rep.add("✗", "visual.json", "font 只能写 sans（黑体）或 serif（宋体）")
        av = str(vis.get("avatar") or "")
        if av:
            p = Path(av).expanduser()
            if not p.is_absolute():
                p = pd / p
            if not p.is_file():
                rep.add("⚠", "visual.json", f"头像文件找不到：{av}")
        if not vis.get("account") and not vis.get("author"):
            rep.add("⚠", "visual.json", "author 和 account 都空着，卡片和封面上不会署名")

    voice = zm.strip_comments((pd / "voice.md").read_text(encoding="utf-8"))
    if zm.placeholders(voice):
        rep.add("⚠", "voice.md", "还有【待填写】；不做配音可以先不管")

    if decor:
        check_decor(rep, pd, secs)

    allt = re.sub(r"^##\s+(?:账号装修|平台).*?(?=^##\s|\Z)", "", prof, flags=re.S | re.M) + style
    for r, hit in zm.find_phrases(allt, zm.PROMISE):
        rep.add("⚠", "档案", f"出现了「{hit}」（{r.label}），平台不允许承诺数字或收入")
    if not rep.count("✗"):
        rep.add("✓", "档案", "必填项齐全")
    return rep


def cmd_check(a) -> int:
    ws = zm.find_workspace(a.workspace)
    pd = zm.profile_dir(ws)
    rep = check_profile(pd)
    x, w = rep.count("✗"), rep.count("⚠")
    print(f"IP 档案：{pd}")
    print("结论：" + (f"有 {x} 处必须改。" if x else f"可以用了{f'，另有 {w} 处建议补' if w else ''}。"))
    rep.print()
    return 2 if x else 0


# ---------------------------------------------------------------- card 定位卡

SANS = "'PingFang SC','Hiragino Sans GB','Microsoft YaHei','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
SERIF = "'Songti SC','STSong','SimSun','Noto Serif CJK SC','Source Han Serif SC',serif"


def kv(block: str | None) -> dict[str, str]:
    out = {}
    for it in zm.bullet_items(block):
        m = re.match(r"([^：:]{1,10})[：:]\s*(.*)$", it)
        if m:
            out[m.group(1).strip()] = m.group(2).strip()
    return out


def split_items(s: str) -> list[str]:
    s = s.strip().rstrip("。.")
    parts = re.split(r"\s*(?:[、，,；;。]|」\s*「)\s*", s)
    return [p.strip("「」“”\"' ") for p in parts if p.strip("「」“”\"' ")]


def filled(s: str) -> bool:
    return bool(s and s.strip()) and not zm.placeholders(s)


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
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
    finally:
        jf.unlink(missing_ok=True)
    if r.returncode != 0:
        raise zm.UserError((r.stderr or r.stdout).strip().removeprefix("错误：") or "出图失败")
    return json.loads(r.stdout)


def card_data(pd: Path) -> dict:
    prof = zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8"))
    secs = zm.sections(prof)
    me = kv(zm.find_section(secs, "我是谁"))
    aud = kv(zm.find_section(secs, "讲给谁"))
    why = [x for x in zm.bullet_items(zm.find_section(secs, "凭什么是我")) if filled(x)]
    dirs = kv(zm.find_section(secs, "内容方向"))
    missing = [k for k, v in (("我是谁 → 称呼", me.get("称呼", "")), ("我是谁 → 身份", me.get("身份", "")),
                              ("讲给谁 → 目标人群", aud.get("目标人群", "")), ("凭什么是我", "；".join(why)))
               if not filled(v)]
    if missing:
        raise zm.UserError("定位卡要用的这几项还没填：" + "、".join(missing) + "。先问本人填进 profile.md")
    exp = split_items(me.get("经历", "")) if filled(me.get("经历", "")) else []
    pains = split_items(aud.get("他们的困扰", "")) if filled(aud.get("他们的困扰", "")) else []
    names = {}
    for plat, f in decor_entries(zm.find_section(secs, "账号装修") or ""):
        if filled(f.get("名字", "")):
            names[norm_platform(plat) or plat] = f["名字"]
    accounts = []
    for plat, acct, main, _ in platform_rows(secs):
        n = names.get(norm_platform(plat) or plat) or acct
        if filled(plat) and filled(n):
            accounts.append((plat, n, "主" in main and "辅" not in main))
    accounts.sort(key=lambda x: not x[2])
    return {
        "name": me["称呼"], "identity": me["身份"].rstrip("。"),
        "turn": me.get("转折点", "").rstrip("。") if filled(me.get("转折点", "")) else "",
        "cols": [
            {"title": "我是谁", "groups": [{"label": "", "items": exp or [me["身份"]]}]},
            {"title": "讲给谁", "groups": [{"label": "", "items": [aud["目标人群"].rstrip("。")]}]
             + ([{"label": "他们头疼的", "items": pains}] if pains else [])},
            {"title": "凭什么是我", "groups": [{"label": "", "items": [w.rstrip("。") for w in why]}]},
        ],
        "views": core_views(secs),
        "main": split_items(dirs.get("主要写", "")) if filled(dirs.get("主要写", "")) else [],
        "no": split_items(dirs.get("不写", "")) if filled(dirs.get("不写", "")) else [],
        "accounts": [(p, n) for p, n, _ in accounts],
    }


def card_md(d: dict) -> str:
    out = [f"# 定位卡：{d['name']}", "",
           f"<!-- card 按 profile.md 生成（{dt.date.today().isoformat()}）。要改请改 profile.md 再运行 card，这份会被覆盖。 -->", "",
           f"**{d['identity']}**", ""]
    if d["turn"]:
        out += [f"> 转折点：{d['turn']}", ""]
    for c in d["cols"]:
        out += [f"## {c['title']}", ""]
        for g in c["groups"]:
            if g["label"]:
                out += ["", f"{g['label']}：", ""]
            out += [f"- {x}" for x in g["items"]]
        out.append("")
    if d["views"]:
        out += ["## 核心观点", ""] + [f"{i}. {v}" for i, v in enumerate(d["views"], 1)] + [""]
    out += ["## 写什么", ""]
    if d["main"]:
        out.append("- 主要写：" + "、".join(d["main"]))
    if d["no"]:
        out.append("- 不写：" + "、".join(d["no"]))
    if d["accounts"]:
        out += ["", "## 账号", ""] + [f"- {p}：{n}" for p, n in d["accounts"]]
    return "\n".join(out).rstrip() + "\n"


def theme_vars(pd: Path) -> tuple[str, str]:
    vis = {}
    try:
        vis = json.loads((pd / "visual.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        pass
    vis = vis if isinstance(vis, dict) else {}
    name = vis.get("theme") if vis.get("theme") in THEMES["themes"] else "teal"
    t = dict(THEMES["themes"][name])
    if re.fullmatch(r"#[0-9A-Fa-f]{6}", str(vis.get("primary") or "")):
        t["primary"] = vis["primary"]
    v = {"font": SERIF if vis.get("font") == "serif" else SANS, "ink": t["ink"], "ink2": t["ink_2"], "ink3": t["ink_3"],
         "primary": t["primary"], "primary2": t["primary_2"], "soft": t["primary_soft"], "bg": t["bg"], "line": t["line"]}
    avatar = ""
    if vis.get("avatar"):
        p = Path(str(vis["avatar"])).expanduser()
        p = p if p.is_absolute() else pd / p
        avatar = p.resolve().as_uri() if p.is_file() else ""
    return " ".join(f"--{k}: {val};" for k, val in v.items()), avatar


def cmd_card(a) -> int:
    ws = zm.find_workspace(a.workspace)
    pd = zm.profile_dir(ws)
    if not (pd / "profile.md").exists():
        raise zm.UserError(f"{pd} 里没有 profile.md，先运行 init")
    d = card_data(pd)
    (pd / CARD_MD).write_text(card_md(d), encoding="utf-8")
    print(f"文字版：{pd / CARD_MD}")
    if a.md_only:
        return 0
    css, avatar = theme_vars(pd)
    data = dict(d, avatar=avatar, date=dt.date.today().strftime("%Y.%m"), out=str(pd / CARD_PNG),
                accounts=[[p, n] for p, n in d["accounts"]])
    html = (CARD_HTML.read_text(encoding="utf-8").replace("/*THEME*/", css)
            .replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("</", "<\\/")))
    hf = pd / "_card.html"
    hf.write_text(html, encoding="utf-8")
    try:
        res = run_render({"pages": [{"html": str(hf), "width": 1200, "height": 848, "scale": 2}]}, pd)
    except zm.UserError as e:
        print(f"  ✗ 图片没出：{e}")
        print("文字版已经写好；装好浏览器或提权后重跑 card 就能出图，或加 --md-only 只要文字版。")
        return 1
    finally:
        if not a.keep_html:
            hf.unlink(missing_ok=True)
    x = 0
    for pg in res["pages"]:
        if pg.get("error"):
            x += 1
            print(f"  ✗ 出图失败：{pg['error']}")
        for lv, msg in pg.get("warn", []):
            x += lv == "✗"
            print(f"  {lv} {msg}")
    if (pd / CARD_PNG).exists() and not any(pg.get("error") for pg in res["pages"]):
        print(f"图片：{pd / CARD_PNG}（2400×1696，A4 横向比例，可以打印或发群里）")
    return 1 if x else 0


# ---------------------------------------------------------------- decor 账号装修

def compliance_advice(c: dict) -> list[str]:
    real = c["real"]
    if not real:
        out = ["合规边界还没写「是否实名」：先问本人，再定名字和头像"]
    elif re.search(r"不实名|匿名", real):
        out = ["不实名：名字、简介里不写真名、单位全称和导师名字；可以写「985 博士」「材料学博士」这类范围",
               "头像不用正脸照：手绘、背影、只露手、卡通形象都可以（卡通形象可以用 zhiyan-ip-avatar 做，选线描、Q版或不用照片更不容易被认出）"]
    elif "半" in real:
        out = ["半实名：昵称 + 身份（如「小林博士」），单位只写范围（「某 985」「材料学博士」），不写全称",
               "正脸头像可以，但照片里不要有工牌、校徽、实验室门牌；想统一用卡通头像的，用 zhiyan-ip-avatar 做"]
    else:
        out = ["实名：可以写真名和单位；写单位前确认单位、学校对员工或学生开自媒体有没有规定",
               "导师名字、合作单位不写，除非对方同意"]
    if re.search(r"不知道|都不知|不想让", c["know"]):
        out.append(f"单位和导师：{c['know']}。先别放单位、校徽、实验室照片，免得被认出来")
    return out


def decor_section(plat: str, c: dict) -> str:
    p = PLATFORMS["platforms"][plat]
    bio = p.get("bio_label", "简介")
    src = "" if p.get("verified") else "（没有官方出处，以 App 里的提示为准）"
    lines = [f"## {plat}", "",
             f"要求{src}：", "",
             f"- 名字：{limit_text(p, 'name')}；{p.get('name_change') or '改名次数未核实'}",
             f"- {bio}：{limit_text(p, 'bio')}{'；' + p['bio_change'] if p.get('bio_change') else ''}",
             f"- 头像：{p['avatar']}", f"- 背景图：{p['background']}"]
    lines += [f"- {x}" for x in compliance_advice(c)]
    lines += ["", "### 名字候选", "",
              "<!-- 3 个，每个一行：- 「名字」：取舍（好不好搜、好不好记、和定位对不对得上） -->", "",
              "- 「【待填写】」：【待填写】", "- 「【待填写】」：【待填写】", "- 「【待填写】」：【待填写】", "",
              f"### {bio}候选", "",
              f"<!-- 3 个。每个先写一行「**候选 1**：取舍」，下面用 > 写{bio}原文，分几行就写几行 >。3 秒让人看懂：你是谁、讲什么、为什么听你的。 -->", "",
              "**候选 1**：【待填写】", "> 【待填写】", "",
              "**候选 2**：【待填写】", "> 【待填写】", "",
              "**候选 3**：【待填写】", "> 【待填写】", ""]
    return "\n".join(lines)


def decor_candidates(md: str) -> list[tuple[str, str, str]]:
    """账号装修.md → [(平台, name/bio, 候选原文)]。"""
    out = []
    for plat_raw, body in zm.sections(zm.strip_comments(md)).items():
        plat = norm_platform(plat_raw) or plat_raw
        kind, quote = None, []
        for ln in body.splitlines() + [""]:
            if re.match(r"^#{3,6}\s", ln):
                kind = "name" if "名字" in ln else "bio"
                continue
            if kind == "name":
                m = re.match(r"^\s*(?:[-*+]|\d+[.、])\s*[「“]([^」”]+)[」”]", ln)
                if m:
                    out.append((plat, "name", m.group(1).strip()))
            elif kind == "bio":
                if ln.lstrip().startswith(">"):
                    quote.append(re.sub(r"^\s*>\s?", "", ln).rstrip())
                elif quote:
                    out.append((plat, "bio", "\n".join(quote).strip()))
                    quote = []
    return out


def cmd_decor(a) -> int:
    ws = zm.find_workspace(a.workspace)
    pd = zm.profile_dir(ws)
    if not (pd / "profile.md").exists():
        raise zm.UserError(f"{pd} 里没有 profile.md，先运行 init")
    secs = zm.sections(zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8")))
    c = compliance(secs)
    if a.platform:
        plats, bad = [], []
        for x in re.split(r"[,，、\s]+", a.platform):
            if x:
                (plats.append(norm_platform(x)) if norm_platform(x) else bad.append(x))
        if bad:
            raise zm.UserError(f"不认识的平台：{'、'.join(bad)}。可选：{'、'.join(PLATFORMS['platforms'])}")
    else:
        plats = [norm_platform(r[0]) for r in platform_rows(secs) if norm_platform(r[0])]
        if not plats:
            raise zm.UserError("profile.md「平台」里还没有认得的平台，用 --platform 小红书,视频号 指定")
    plats = list(dict.fromkeys(plats))
    f = pd / DECOR_MD
    md = f.read_text(encoding="utf-8") if f.exists() else (
        f"# 账号装修\n\n<!-- decor 生成（{dt.date.today().isoformat()}，平台要求核对于 {PLATFORMS['checked']}）。"
        "候选由 Codex 按 profile.md 写，本人挑定后写进 profile.md 的「账号装修」。再运行 decor 会核对候选，已有的平台不覆盖。 -->\n")
    have = {norm_platform(k) for k in zm.sections(md)}
    added = [p for p in plats if p not in have]
    if added:
        md = md.rstrip() + "\n\n" + "\n\n".join(decor_section(p, c) for p in added) + "\n"
        f.write_text(md, encoding="utf-8")
    print(f"账号装修：{f}")
    if added:
        print("新加了：" + "、".join(added))
    rep = Report()
    cands = [x for x in decor_candidates(md) if filled(x[2])]
    for plat, kind, text in cands:
        p = plat if plat in PLATFORMS["platforms"] else None
        check_account_text(rep, f"{plat} {'名字' if kind == 'name' else '简介'}候选「{text.splitlines()[0][:12]}」", p, kind, text, c)
    if not cands:
        print("候选还没写：照文件里的要求，按 profile.md 每个平台写 3 个名字、3 个简介，写完再运行 decor 核对。")
        return 0
    x = rep.count("✗")
    print(f"核对了 {len(cands)} 个候选：" + (f"{x} 处必须改。" if x else "没有必须改的。"))
    rep.print()
    if not x:
        print("下一步：给本人看候选和取舍，本人挑定后写进 profile.md 的「账号装修」，再运行 check。")
    return 2 if x else 0


# ---------------------------------------------------------------- export

EXPORT_HEAD = """---
name: {name}
description: 按{who}的个人风格写自媒体内容（公众号、小红书、知乎、口播稿）。用户要「用我的风格写」「按我平时的口吻写」「帮我写一篇」时使用。只写档案和素材里有的经历和观点，不替本人编故事。Windows 上读本技能的 md 文件要用 Get-Content -Encoding UTF8（否则中文乱码）。
---

# {who}的写稿规则

这份 Skill 由 IP 档案导出（{date}）。档案改了以后重新导出一次。

## 写之前

1. 先问清楚：写什么、给哪个平台、有没有素材（笔记、录音整理、论文）。
2. 本人的经历、观点、数字只从下面的档案和用户给的素材里取；没有的写【待填写：……】，不要编。
3. 写完对照下面的「禁用表达」和「基线」自查一遍。

## 我是谁、写给谁

{profile}

## 风格规则

{style}
"""


def _section_block(secs: dict[str, str], names: list[str]) -> str:
    out = []
    for n in names:
        body = zm.find_section(secs, n)
        if body and not (zm.placeholders(body) and len(zm.placeholders(body)) == len(body.splitlines())):
            out.append(f"### {n}\n\n{body.strip()}")
    return "\n\n".join(out)


def cmd_export(a) -> int:
    ws = zm.find_workspace(a.workspace)
    pd = zm.profile_dir(ws)
    rep = check_profile(pd, decor=False)
    if rep.count("✗"):
        print("档案还有必须改的地方，先改完再导出：")
        rep.print()
        return 2
    prof = zm.sections(zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8")))
    style_raw = (pd / "style.md").read_text(encoding="utf-8")
    ssecs = zm.sections(zm.strip_comments(re.sub(re.escape(zm.BASELINE_START) + r".*?" + re.escape(zm.BASELINE_END), "", style_raw, flags=re.S)))
    who_line = re.search(r"称呼[：:]\s*(.+)", zm.find_section(prof, "我是谁") or "")
    who = who_line.group(1).strip() if who_line and not zm.placeholders(who_line.group(1)) else "本人"
    base = zm.read_baseline(style_raw)
    style_txt = _section_block(ssecs, list(ssecs))
    if base:
        style_txt += ("\n\n### 基线（从旧文算出）\n\n"
                      f"- 句子一般 {base.get('句长中位数')} 字左右，超过 {base.get('句长P90')} 字的长句要拆\n"
                      f"- 一段一般 {base.get('段长中位数')} 字左右\n"
                      f"- 感叹句约占 {base.get('感叹句占比', 0):.0%}，问句约占 {base.get('问句占比', 0):.0%}\n"
                      f"- 每千字语气词约 {base.get('每千字语气词')} 个，表情约 {base.get('每千字表情')} 个")
    style_txt += "\n\n### 不管什么风格都不写\n\n" + "\n".join(
        f"- {r.label}：{r.fix}" for r in zm.PROMISE + zm.ABSOLUTE[:2])
    name = a.name or "my-writing-style"
    if not re.fullmatch(r"[a-z0-9][a-z0-9-]{1,40}", name):
        raise zm.UserError("--name 只能用小写字母、数字和连字符，如 my-writing-style")
    out = ws / "导出" / name
    if out.exists() and not a.force:
        raise zm.UserError(f"{out} 已经有了。要覆盖加 --force")
    out.mkdir(parents=True, exist_ok=True)
    body = EXPORT_HEAD.format(name=name, who=who, date=dt.date.today().isoformat(),
                              profile=_section_block(prof, ["我是谁", "讲给谁", "凭什么是我", "核心观点", "内容方向"]),
                              style=style_txt)
    (out / "SKILL.md").write_text(body, encoding="utf-8")
    print(f"导出到：{out / 'SKILL.md'}")
    print("要在 Codex 里用：把这个文件夹复制到 ~/.codex/skills/（Windows 是 %USERPROFILE%\\.codex\\skills\\），重开 Codex。")
    print("这是纯文字的 Skill，可以直接打开改；档案改了以后重新导出。")
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="ip_profile.py", description="IP 档案：建档、分析旧文、检查、导出写稿 Skill")
    sub = p.add_subparsers(dest="command", required=True)
    for name, helptext in (("doctor", "检查运行环境"), ("init", "建 IP 档案"), ("check", "检查档案"), ("export", "导出写稿 Skill")):
        s = sub.add_parser(name, help=helptext)
        s.add_argument("--workspace", help="放「IP档案」的文件夹，默认 文稿/自媒体")
        if name == "export":
            s.add_argument("--name", help="导出的 Skill 名，默认 my-writing-style")
            s.add_argument("--force", action="store_true", help="覆盖已有的导出")
    s = sub.add_parser("card", help="出定位卡")
    s.add_argument("--workspace", help="放「IP档案」的文件夹")
    s.add_argument("--md-only", action="store_true", help="只写 定位卡.md，不出图")
    s.add_argument("--keep-html", action="store_true", help=argparse.SUPPRESS)
    s = sub.add_parser("decor", help="账号装修：列要求、核对候选")
    s.add_argument("--platform", help="平台，逗号隔开，如 小红书,视频号；不写就用 profile.md「平台」里的")
    s.add_argument("--workspace", help="放「IP档案」的文件夹")
    s = sub.add_parser("scan", help="分析旧文")
    s.add_argument("items", nargs="+", help="旧文文件或文件夹")
    s.add_argument("--workspace", help="放「IP档案」的文件夹")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "init": cmd_init, "scan": cmd_scan, "check": cmd_check, "export": cmd_export,
          "card": cmd_card, "decor": cmd_decor}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
