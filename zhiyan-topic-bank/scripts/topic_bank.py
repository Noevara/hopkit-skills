#!/usr/bin/env python3
"""zhiyan-topic-bank：选题库。

子命令：
  doctor                          检查 IP 档案和选题库
  init                            建「选题库/选题库.xlsx」（选题库、对标拆解、说明三张表）
  bench "文件或文件夹" [--account] [--platform]   读本人粘贴的对标内容，存副本，写「对标/分析.md」
  add 待加入/xxx.json             校验后追加进 Excel（选题、对标拆解都行），没过的写回「…-未加入.json」
  list [--cat 分类] [--status 状态]  把选题库打印出来给 Codex 看（Codex 不直接读 Excel）
  check                           检查整个选题库
  pick J07 [--platform] [--angle 同行|外行]   用这条选题建内容包，接着用 zhiyan-style-writer 写
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import quote_check as qc  # noqa: E402
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

BANK_DIR = "选题库"
XLSX = "选题库.xlsx"
BENCH_DIR = "对标"
TODO_DIR = "待加入"
DONE_DIR = "已加入"
BAK_DIR = "备份"
ORAL = "本人口述.md"
SPEC = json.loads((HERE.parent / "assets" / "columns.json").read_text(encoding="utf-8"))
OPT = SPEC["选项"]
PREFIX = SPEC["分类前缀"]
GOAL = SPEC["目标"]
CST = dt.timezone(dt.timedelta(hours=8))
EXP = OPT["分类"][0]  # 经历类：依据必须能在档案、旧文或本人口述里找到
PICK_RX = re.compile(r"选题库\s+([A-Z]\d{2,3})")
HEAD_FILL = "1B5C95"
# 11/2 前建的表用的是旧列名
OLD_LABEL = {"讲给同行": "讲给硕博", "讲给外行": "讲给普通人"}

HELP = {
    "编号": "程序编的，不要改。经历 J、方法 F、观点 G、工具 T",
    "分类": "经历 / 方法 / 观点 / 工具",
    "选题": "一句话说清这条讲什么",
    "讲给同行": "讲给同领域、同处境的人：用他们的处境和行话，给具体的坑和办法",
    "讲给外行": "讲给没接触过这个领域的人：去掉术语，接上日常",
    "来源": "本人经历 / 读者提问 / 领域动态 / 对标借鉴",
    "依据": "经历类必须写：档案、旧文或本人口述里的原话，用「」括起来。对标借鉴写对标编号（如 B03）",
    "平台": "打算发在哪",
    "形式": "图文 / 口播 / 录屏 / 长文",
    "优先级": "高 / 中 / 低，本人定",
    "状态": "待写 / 已建包 / 已发 / 放弃；建内容包时程序会改成「已建包」",
    "备注": "随便写；程序只往后追加，不删",
    "账号": "对标账号的名字",
    "标题": "对标内容的原标题",
    "数据": "播放、点赞、收藏，本人看了填；程序不抓平台数据",
    "标题套路": "数字清单、提问、反差、身份标签、结果前置……",
    "开头": "第一句或前 3 秒说了什么，怎么留住人",
    "情绪点": "戳中了什么情绪：焦虑、不甘、好奇、共鸣……",
    "实用性": "看完能带走什么",
    "可借鉴": "结构、角度、节奏上可以学的",
    "不能照搬": "原话、个人经历、数据都不能搬",
    "据此出的选题": "借鉴这条写出的选题编号",
}


class Report:
    def __init__(self):
        self.items: list[tuple[str, str, str]] = []

    def add(self, level: str, where: str, msg: str):
        self.items.append((level, where, msg))

    @property
    def bad(self) -> bool:
        return any(lv == "✗" for lv, _, _ in self.items)


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def now() -> dt.datetime:
    return dt.datetime.now(CST)


def openpyxl():
    try:
        import openpyxl as ox
    except ImportError:
        raise zm.UserError("缺少 openpyxl：请用 SKILL.md 里写的 zhiyan_env.mjs run 命令运行（会自动装好）") from None
    return ox


# ---------------------------------------------------------------- 位置和文字

def bank_dir(ws: Path) -> Path:
    return ws / BANK_DIR


def xlsx_path(ws: Path) -> Path:
    return bank_dir(ws) / XLSX


def cols(kind: str) -> list[dict]:
    return SPEC[kind]["columns"]


def grams(s: str) -> set[str]:
    c = zm.canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)} if len(c) > 1 else {c}


def similar(a: str, b: str) -> float:
    ga, gb = grams(a), grams(b)
    if not ga or not gb or ga == {""} or gb == {""}:
        return 0.0
    return len(ga & gb) / len(ga | gb)


FILLER = set("我的了是在后时把从到被不一个这那就也还都和与先再又要会")


def covered(title: str, quoted: str) -> float:
    """选题的字（去掉虚词）有多少在依据原话里出现，按相邻两字算。"""
    tg = {g for g in grams(title) if not set(g) <= FILLER}
    return len(tg & grams(quoted)) / len(tg) if tg else 1.0


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def profile_units(ws: Path) -> list[tuple[str, str]]:
    """经历的依据可以在哪里找到：档案、旧文副本、选题库/本人口述.md。"""
    pd = zm.profile_dir(ws)
    units = []
    for name in ("profile.md", "voice.md"):
        if (pd / name).exists():
            units.append((f"档案 {name}", zm.strip_comments((pd / name).read_text(encoding="utf-8"))))
    old = pd / "旧文"
    for f in sorted(old.glob("[0-9][0-9]-*.md")) if old.is_dir() else []:
        units.append((f"旧文 {f.name[:2]}", f.read_text(encoding="utf-8")))
    oral = bank_dir(ws) / ORAL
    if oral.exists():
        units.append(("本人口述", zm.strip_comments(oral.read_text(encoding="utf-8"))))
    return units


def bench_copies(ws: Path) -> dict[str, tuple[str, str]]:
    """对标副本：编号 → (标题, 正文)。"""
    d = bank_dir(ws) / BENCH_DIR
    out = {}
    for f in sorted(d.glob("B[0-9][0-9]*-*.md")) if d.is_dir() else []:
        m = re.match(r"(B\d{2,3})-", f.name)
        txt = f.read_text(encoding="utf-8")
        title = next((ln.lstrip("# ").strip() for ln in txt.splitlines() if ln.startswith("# ")), f.stem)
        out[m.group(1)] = (title, txt)
    return out


def profile_reader(ws: Path) -> str:
    p = zm.profile_dir(ws) / "profile.md"
    if not p.exists():
        return ""
    sec = zm.find_section(zm.sections(zm.strip_comments(p.read_text(encoding="utf-8"))), "讲给谁") or ""
    return next((ln.split("：", 1)[1].strip() for ln in sec.splitlines() if "目标人群" in ln and "：" in ln), "")


def limit_terms(ws: Path) -> tuple[list[str], list[str]]:
    """档案里「不写」「不能公开」的条目，以及拆出来能直接查字面的词。"""
    items = ck.profile_limits(zm.profile_dir(ws))
    terms = []
    for it in items:
        for t in re.split(r"[、，,；;/]|以及|和", it):
            t = re.sub(r"^(如|比如|例如)", "", t.strip().strip("「」“”\"'"))
            if len(zm.canon(t)) >= 3 and "待填写" not in t:
                terms.append(t)
    return items, terms


# ---------------------------------------------------------------- Excel

class Book:
    """选题库.xlsx：按表头文字找列，本人在 Excel 里改过的格子原样保留。"""

    def __init__(self, ws: Path):
        self.path = xlsx_path(ws)
        if not self.path.exists():
            raise zm.UserError(f"还没有选题库：先运行 init（会建在 {self.path}）")
        ox = openpyxl()
        try:
            self.wb = ox.load_workbook(self.path)
        except PermissionError:
            raise zm.UserError(f"{self.path.name} 打不开：可能正在 Excel / WPS 里开着，关掉后重试") from None
        except Exception as e:  # noqa: BLE001  文件坏了、被另存成别的格式
            raise zm.UserError(f"{self.path.name} 读不了（{e}）。可以从 {BANK_DIR}/{BAK_DIR}/ 里拿最近的备份换回来") from None
        self.idx: dict[str, dict[str, int]] = {}
        for kind in ("选题库", "对标拆解"):
            name = SPEC[kind]["sheet"]
            if name not in self.wb.sheetnames:
                raise zm.UserError(f"{self.path.name} 里没有「{name}」这张表：表名不要改；改过的请改回来")
            sh = self.wb[name]
            head = {cell_text(c.value): c.column for c in sh[1] if cell_text(c.value)}
            lab = {c["key"]: c["label"] if c["label"] in head else OLD_LABEL.get(c["key"], c["label"]) for c in cols(kind)}
            miss = [c["label"] for c in cols(kind) if lab[c["key"]] not in head]
            if miss:
                raise zm.UserError(f"「{name}」表少了这几列：{'、'.join(miss)}。表头文字不要改（要改列名请改 assets/columns.json）")
            self.idx[kind] = {k: head[v] for k, v in lab.items()}

    def sheet(self, kind: str):
        return self.wb[SPEC[kind]["sheet"]]

    def rows(self, kind: str) -> list[dict]:
        sh, ix = self.sheet(kind), self.idx[kind]
        out = []
        for r in range(2, sh.max_row + 1):
            row = {k: cell_text(sh.cell(r, c).value) for k, c in ix.items()}
            if any(row.values()):
                row["_row"] = r
                out.append(row)
        return out

    def append(self, kind: str, row: dict) -> None:
        sh, ix = self.sheet(kind), self.idx[kind]
        last = max([r["_row"] for r in self.rows(kind)] or [1])
        r = last + 1
        for k, c in ix.items():
            cell = sh.cell(r, c, row.get(k) or None)
            cell.alignment = _wrap()

    def set(self, kind: str, r: int, key: str, value: str) -> None:
        self.sheet(kind).cell(r, self.idx[kind][key], value)

    def save(self) -> None:
        bak = self.path.parent / BAK_DIR
        bak.mkdir(exist_ok=True)
        shutil.copy2(self.path, bak / f"选题库-{now().strftime('%Y%m%d-%H%M%S')}.xlsx")
        for old in sorted(bak.glob("选题库-*.xlsx"))[:-10]:
            old.unlink(missing_ok=True)
        try:
            self.wb.save(self.path)
        except PermissionError:
            raise zm.UserError(f"{self.path.name} 写不进去：正在 Excel / WPS 里开着。关掉后重跑同一条命令") from None


def _wrap():
    from openpyxl.styles import Alignment
    return Alignment(wrap_text=True, vertical="top")


def build_xlsx(path: Path) -> None:
    ox = openpyxl()
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = ox.Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=HEAD_FILL)
    max_rows = 1000

    def header(sh, kind):
        sh.append([c["label"] for c in cols(kind)])
        for c in sh[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, c in enumerate(cols(kind), 1):
            sh.column_dimensions[get_column_letter(i)].width = c["width"]
            note = HELP.get(c["key"])
            if note:
                from openpyxl.comments import Comment
                sh.cell(1, i).comment = Comment(note, "说明")
        sh.row_dimensions[1].height = 30
        sh.page_setup.orientation = "landscape"
        sh.page_setup.paperSize = sh.PAPERSIZE_A4
        sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.print_title_rows = "1:1"
        last = get_column_letter(len(cols(kind)))
        sh.auto_filter.ref = f"A1:{last}{max_rows}"
        return {c["key"]: get_column_letter(i) for i, c in enumerate(cols(kind), 1)}

    def choices(sh, letter, key):
        dv = DataValidation(type="list", formula1='"' + ",".join(OPT[key]) + '"', allow_blank=True,
                            showErrorMessage=True, errorTitle="请从下拉里选", error=f"可以填：{'、'.join(OPT[key])}")
        sh.add_data_validation(dv)
        dv.add(f"{letter}2:{letter}{max_rows}")

    sh = wb.active
    sh.title = SPEC["选题库"]["sheet"]
    L = header(sh, "选题库")
    for key in ("分类", "来源", "平台", "形式", "优先级", "状态"):
        choices(sh, L[key], key)
    last = get_column_letter(len(cols("选题库")))
    for cat, color in SPEC["分类颜色"].items():  # 按分类给整行上色，本人改了分类颜色跟着变
        sh.conditional_formatting.add(f"A2:{last}{max_rows}", FormulaRule(
            formula=[f'${L["分类"]}2="{cat}"'], fill=PatternFill("solid", fgColor=color, bgColor=color)))
    sh.freeze_panes = f"{get_column_letter(list(L).index('选题') + 2)}2"

    sh2 = wb.create_sheet(SPEC["对标拆解"]["sheet"])
    L2 = header(sh2, "对标拆解")
    choices(sh2, L2["平台"], "平台")
    sh2.freeze_panes = f"{get_column_letter(list(L2).index('标题') + 2)}2"

    sh3 = wb.create_sheet("说明")
    sh3.column_dimensions["A"].width = 16
    sh3.column_dimensions["B"].width = 90
    lines = [
        ("选题库", "这份表是你的。可以直接改、删、调优先级；程序只往后追加新行、改「状态」，不会动你改过的格子。"),
        ("怎么加选题", "在 Codex 里说「再加 10 条方法类的选题」「按 B03 的思路帮我出几条」。Codex 写好后用 add 加进来，"
                     "没通过检查的不会加，会告诉你为什么。"),
        ("两种讲法", "同一个选题，「讲给同行」用同领域的人的处境和行话；「讲给外行」去掉术语，接上日常生活。发之前想好这次讲给谁。"),
        ("经历类", "只写你真实经历过的。依据要写出档案、旧文或你在对话里说过的原话，程序会逐条核对，找不到的不加。"),
        ("对标拆解", "把对标账号的内容复制下来交给 Codex，它拆标题、开头、情绪点和实用性。播放、点赞这些数据你看了自己填，程序不抓平台数据。"
                    "借鉴的是结构和角度，原话、别人的经历和数据不能搬。"),
        ("开始写", "挑好一条，在 Codex 里说「用 J07 建内容包」，接着就能用「按我的风格写稿」写。"),
        ("目标", f"一共 {GOAL['总数']} 条左右，四类都要有，每类 {GOAL['每类至少']} 条以上；经历类有几件真事出几件，不够就补充经历，不编。"),
        ("备份", f"每次程序写入前，旧版存在「{BAK_DIR}」文件夹，保留最近 10 份。"),
    ]
    lines += [(f"列：{c['label']}", HELP.get(c["key"], "")) for c in cols("选题库")]
    for k, v in lines:
        sh3.append([k, v])
    for row in sh3.iter_rows():
        row[0].font = Font(bold=True)
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path)


# ---------------------------------------------------------------- 校验

def norm_choice(v: str, key: str) -> str:
    v = (v or "").strip()
    if key == "平台":
        v = {"xhs": "小红书", "红书": "小红书", "b站": "B站", "bilibili": "B站", "微信公众号": "公众号", "公号": "公众号"}.get(v.lower(), v)
    if key == "分类":
        v = v.removesuffix("类")
    if key == "来源":
        v = {"经历": "本人经历", "个人经历": "本人经历", "提问": "读者提问", "动态": "领域动态", "热点": "领域动态",
             "对标": "对标借鉴", "同类账号": "对标借鉴"}.get(v, v)
    return v


def quotes_in(s: str) -> list[str]:
    return [q.strip() for q in re.findall(r"[「“\"]([^」”\"]{2,})[」”\"]", s) if q.strip()]


def check_topic(row: dict, ws: Path, units: list[tuple[str, str]], idx: qc.NumberIndex,
                bench: dict[str, tuple[str, str]], limits: list[str], rep: Report, where: str) -> None:
    for key in ("分类", "来源"):
        if row.get(key) not in OPT[key]:
            rep.add("✗", where, f"{key}「{row.get(key, '')}」不在选项里（{'、'.join(OPT[key])}）")
    for key in ("平台", "形式", "优先级", "状态"):
        if row.get(key) and row[key] not in OPT[key]:
            rep.add("✗", where, f"{key}「{row[key]}」不在选项里（{'、'.join(OPT[key])}）")
    title = row.get("选题", "")
    n = zm.char_count(title)
    if not title:
        rep.add("✗", where, "没写选题")
    elif not 6 <= n <= 40:
        rep.add("⚠", where, f"选题 {n} 字，一句话说清就好（6–40 字）")
    a, b = row.get("讲给同行", ""), row.get("讲给外行", "")
    for k, v in (("讲给同行", a), ("讲给外行", b)):
        if zm.char_count(v) < 8:
            rep.add("✗", where, f"「{k}」{'没写' if not v else '太短'}：两种讲法都要写，各一句完整的话")
    if a and b and (zm.canon(a) == zm.canon(b) or similar(a, b) >= 0.6):
        rep.add("✗", where, "两种讲法几乎一样：讲给外行要去掉术语、换成日常的处境")

    text = "\n".join(row.get(k, "") for k in ("选题", "讲给同行", "讲给外行"))
    for r, hit in zm.find_phrases(text, zm.PROMISE):
        rep.add("✗", where, f"「{hit}」（{r.label}）：{r.fix}")
    for r, hit in zm.find_phrases(text, zm.ABSOLUTE):
        rep.add("⚠", where, f"「{hit}」：{r.fix}")
    m = ck.SELF_AI.search(text)
    if m:
        rep.add("✗", where, f"出现了「{m.group(0)}」，要以本人的口吻写")
    basis = row.get("依据", "")
    for t in limits:
        if zm.canon(t) in zm.canon(text + basis):
            rep.add("✗", where, f"碰到了档案里不写的「{t}」")

    if row.get("分类") == EXP or row.get("来源") == "本人经历":
        qs = quotes_in(basis)
        if not basis:
            rep.add("✗", where, "经历类要写依据：档案、旧文或本人口述里的原话，用「」括起来")
        elif not qs:
            rep.add("✗", where, f"依据「{basis}」里没有「」括起来的原话，核对不了。写成：档案「27 岁辞职读博」")
        else:
            src = [(lbl, zm.canon(t)) for lbl, t in units]
            found = True
            for q in qs:
                cq = zm.canon(q)
                if len(cq) < 4:
                    rep.add("⚠", where, f"依据「{q}」太短，多引几个字")
                elif not any(cq in s for _, s in src):
                    found = False
                    hint = "；本人在对话里说的，先记进 选题库/本人口述.md" if "口述" in basis and not (bank_dir(ws) / ORAL).exists() else ""
                    rep.add("✗", where, f"依据「{q}」在档案、旧文和本人口述里都找不到原话：不能编经历{hint}")
            # 经历类原话都对得上，还要看选题讲的那件事是不是原话里的：只引几句沾边的话、选题却是新编的一件事，要拦下来
            # （方法、观点、工具类是从经历里提炼的办法和看法，字面本来就不会和原话重合，不查这一条）
            cov = covered(title, "".join(qs)) if row.get("分类") == EXP and title else 1.0
            if found and cov < 0.12:
                rep.add("✗", where, "选题讲的事在依据原话里找不到：依据要引写了这件事的那句，"
                        "档案里没有这件事就别出（可以问本人有没有这段经历）")
            elif found and cov < 0.3:
                rep.add("⚠", where, "选题和依据原话对得上的不多：确认这件事档案里真写了，不是由几句话拼出来的")
        for s, pct in dict.fromkeys(qc.numbers_in(text, skip_small=False)):
            st, _ = idx.find(s, pct)
            if not st:
                v = s + ("%" if pct else "")
                big = "." in s or pct or int(s.replace(",", "")) > 10
                rep.add("✗" if big else "⚠", where, f"数字「{v}」在档案、旧文和本人口述里找不到：经历里的数字要照本人说的写")
    else:
        for s, pct in dict.fromkeys(qc.numbers_in(text)):
            if not idx.find(s, pct)[0]:
                rep.add("⚠", where, f"数字「{s}{'%' if pct else ''}」没有出处：写稿时要找到来源，找不到就别用")
        if row.get("来源") == "读者提问" and not basis:
            rep.add("⚠", where, "读者提问：依据里写是谁、在哪问的（如「小红书评论区」）")
        elif row.get("来源") == "读者提问" and re.search(r"本人|口述", basis):
            # 本人在对话里说的读者问题，要先原话记进 本人口述.md，否则以后没人知道这条是哪来的
            src = [zm.canon(t) for _, t in units]
            if any(len(zm.canon(q)) >= 4 and not any(zm.canon(q) in s for s in src) for q in quotes_in(basis)) \
                    or not quotes_in(basis):
                rep.add("⚠", where, f"读者提问的原话不在 选题库/{ORAL} 里：本人在对话里说的，先原话记进去，"
                        "依据写 本人口述「……」")
        if row.get("来源") == "领域动态" and not basis:
            rep.add("⚠", where, "领域动态：依据里写出处（期刊、新闻、链接）；追最近的动态可以用 zhiyan-topic-radar")
    if row.get("来源") == "对标借鉴":
        ref = re.findall(r"B\d{2,3}", basis)
        if not ref:
            rep.add("⚠", where, "对标借鉴：依据里写借鉴的对标编号（如 B03）")
        elif miss := [x for x in ref if x not in bench]:
            rep.add("⚠", where, f"依据里的 {'、'.join(miss)} 在 选题库/对标/ 里没有")
    for code, (bt, body) in bench.items():
        if title and similar(title, bt) >= 0.7:
            rep.add("⚠", where, f"选题和对标 {code} 的标题「{bt}」几乎一样：借鉴角度，换成自己的话")
        cb = zm.canon(body)
        for k in ("讲给同行", "讲给外行"):
            c = zm.canon(row.get(k, ""))
            if len(c) >= 20 and any(c[i:i + 20] in cb for i in range(0, len(c) - 19, 4)):
                rep.add("⚠", where, f"「{k}」有一大段和对标 {code} 原文一样：换成自己的话")
                break


def check_bench(row: dict, rep: Report, where: str) -> None:
    if not row.get("标题"):
        rep.add("✗", where, "没写对标的标题")
    if row.get("平台") and row["平台"] not in OPT["平台"]:
        rep.add("✗", where, f"平台「{row['平台']}」不在选项里（{'、'.join(OPT['平台'])}）")
    for k in ("开头", "情绪点", "实用性", "可借鉴"):
        if not row.get(k):
            rep.add("⚠", where, f"「{dict((c['key'], c['label']) for c in cols('对标拆解'))[k]}」没写")


def print_report(rep: Report) -> None:
    # 同一句提示出现在好几条上，合成一行，编号列在前面
    groups: dict[tuple[str, str], list[str]] = {}
    for lv, where, msg in rep.items:
        groups.setdefault((lv, msg), []).append(where)
    for (lv, msg), wheres in groups.items():
        if len(wheres) > 2:
            print(f"  {lv} {'、'.join(wheres)}（{len(wheres)} 条）：{msg}")
        else:
            for where in wheres:
                print(f"  {lv} {where}：{msg}")


# ---------------------------------------------------------------- 命令

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        openpyxl()
        print("  ✓ openpyxl")
    except zm.UserError as e:
        print(f"  ✗ {e}")
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        print("结论：先建 IP 档案（选题要按档案里的定位、人群和经历出）。")
        return 2
    pd = zm.profile_dir(ws)
    if not pd.is_dir():
        print(f"  ✗ {ws} 里没有 IP档案 文件夹：先用 zhiyan-ip-profile 建档，或者 --workspace 写档案所在的文件夹")
        return 2
    zm.remember_workspace(ws)
    print(f"  ✓ IP 档案：{pd}")
    prof = (pd / "profile.md").read_text(encoding="utf-8") if (pd / "profile.md").exists() else ""
    ph = zm.placeholders(zm.strip_comments(prof))
    if ph:
        print(f"  ⚠ 档案还有 {len(ph)} 处【待填写】：经历类选题只能从档案写了的经历里出，先补「我是谁」「凭什么是我」更好")
    old = list((pd / "旧文").glob("[0-9][0-9]-*.md")) if (pd / "旧文").is_dir() else []
    print(f"  · 旧文副本 {len(old)} 篇（经历类的依据也可以引旧文）")
    p = xlsx_path(ws)
    if not p.exists():
        print(f"  · 选题库：还没有，运行 init 建（{p}）")
        print("结论：先 init。")
        return 0
    try:
        bk = Book(ws)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        return 2
    rows = bk.rows("选题库")
    by = {c: sum(r["分类"] == c for r in rows) for c in OPT["分类"]}
    print(f"  ✓ 选题库：{p}（{len(rows)} 条：" + "、".join(f"{c} {n}" for c, n in by.items()) + f"；对标拆解 {len(bk.rows('对标拆解'))} 条）")
    print(f"  · 对标副本 {len(bench_copies(ws))} 篇")
    todo = sorted((bank_dir(ws) / TODO_DIR).glob("*.json")) if (bank_dir(ws) / TODO_DIR).is_dir() else []
    if todo:
        print(f"  · 待加入还有 {len(todo)} 个文件：{'、'.join(f.name for f in todo)}")
    print("程序只在本机读写文件，不联网、不调用模型、不花钱。")
    print("结论：可以用。")
    return 0


def cmd_init(a) -> int:
    ws = zm.find_workspace(a.workspace)
    bd = bank_dir(ws)
    for d in (bd, bd / BENCH_DIR, bd / TODO_DIR):
        d.mkdir(parents=True, exist_ok=True)
    p = xlsx_path(ws)
    if p.exists():
        print(f"选题库已经有了：{p}（不覆盖）。要重建请先把它改名或挪走。")
    else:
        build_xlsx(p)
        print(f"建好了：{p}")
    zm.remember_workspace(ws)
    print(f"  · 对标内容放 {bd / BENCH_DIR}（用 bench 导入，不用手动放）")
    print(f"  · Codex 写的新选题先存成 JSON 放进 {bd / TODO_DIR}，再用 add 加进 Excel")
    print("下一步：读 IP 档案，按 SKILL.md 出第一批选题。")
    return 0


TITLE_TYPES = [
    ("数字清单", r"\d+\s*[个条种招步件点款篇本]|[一二三四五六七八九十]+[个条种招步件点款]"),
    ("提问", r"[?？]|吗$|怎么|为什么|如何|是不是|该不该|要不要"),
    ("反差", r"从.{1,12}到|不是.{1,12}而是|却|竟然|没想到|反而|居然"),
    ("身份标签", r"博士|硕士|研究生|985|211|教授|导师|博后|公务员|大厂|海归|本科"),
    ("结果前置", r"终于|成功|拿到|上岸|发了|录用|中了|毕业|涨|省下|学会"),
    ("情绪词", r"崩溃|焦虑|后悔|心态|太难|哭|绝了|救命|劝|别再|千万"),
]
CTA = re.compile(r"评论区|留言|关注|收藏|点赞|转发|私信|下期|戳|扣\s*1|你们")


def split_pieces(text: str) -> list[str]:
    parts = re.split(r"\n\s*(?:-{3,}|={3,}|\*{3,})\s*\n", "\n" + text + "\n")
    return [p.strip() for p in parts if zm.char_count(p) >= 10]


def cmd_bench(a) -> int:
    ws = zm.find_workspace(a.workspace)
    d = bank_dir(ws) / BENCH_DIR
    d.mkdir(parents=True, exist_ok=True)
    files, skipped = zm.collect_files(a.paths)
    existing = bench_copies(ws)
    seen_c = {zm.canon(body.split("-->", 1)[-1])[:200] for _, body in existing.values()}
    n = max([int(k[1:]) for k in existing] or [0])
    made, dup = [], 0
    for f in files:
        if f.parent == d:
            continue
        try:
            text = zm.read_doc(f)
        except zm.UserError as e:
            skipped.append((f, str(e)))
            continue
        for piece in split_pieces(text):
            lines = [ln.strip() for ln in piece.splitlines() if ln.strip()]
            title = zm.strip_md(lines[0]).strip()[:80]
            body = "\n\n".join(lines[1:]) if len(lines) > 1 else ""
            key = zm.canon(f"# {title}\n\n{body}")[:200]
            if key in seen_c:
                dup += 1
                continue
            seen_c.add(key)
            n += 1
            code = f"B{n:02d}"
            meta = f"<!-- 对标 {code}：{a.account or '账号未写'}，{a.platform or '平台未写'}，来自 {f.name}。别人的内容，只借鉴结构和角度，不能照搬 -->"
            out = d / f"{code}-{zm.safe_name(title, 20)}.md"
            out.write_text(f"{meta}\n\n# {title}\n\n{body}\n", encoding="utf-8")
            made.append((code, title, body, out))
    if not made:
        msg = "没有新的对标内容" + (f"（{dup} 条已经导入过）" if dup else "")
        for f, why in skipped:
            msg += f"\n  · 没读：{f.name}：{why}"
        raise zm.UserError(msg)

    rows = []
    for code, title, body, out in made:
        sents = zm.sentences(body)
        first = sents[0] if sents else ""
        kinds = [k for k, rx in TITLE_TYPES if re.search(rx, title)]
        tail = "".join(sents[-2:]) if sents else ""
        rows.append({"编号": code, "标题": title, "标题字数": zm.char_count(title), "套路": kinds,
                     "第一句": first[:60], "正文字数": zm.char_count(body), "段数": len(zm.paragraphs(body)),
                     "结尾引导": bool(CTA.search(tail)), "文件": out.name})
    md = [f"# 对标分析 {now().strftime('%Y-%m-%d %H:%M')}", "",
          "<!-- 程序只算了能数出来的；标题套路是按字面猜的，Codex 拆解时以读原文为准。数据（播放、点赞）请本人看了自己填 -->", "",
          "| 编号 | 标题 | 标题字数 | 标题套路（字面） | 正文字数 | 段数 | 结尾引导互动 |", "|---|---|---|---|---|---|---|"]
    for r in rows:
        md.append(f"| {r['编号']} | {r['标题']} | {r['标题字数']} | {'、'.join(r['套路']) or '—'} | {r['正文字数']} | {r['段数']} | {'有' if r['结尾引导'] else '—'} |")
    k = len(rows)
    md += ["", "## 这一批的共同点", "",
           f"- 标题平均 {round(sum(r['标题字数'] for r in rows) / k)} 字",
           *[f"- {name}：{sum(name in r['套路'] for r in rows)}/{k} 条" for name, _ in TITLE_TYPES if any(name in r['套路'] for r in rows)],
           f"- 结尾引导互动：{sum(r['结尾引导'] for r in rows)}/{k} 条", "", "## 每条的开头", ""]
    md += [f"- {r['编号']}：{r['第一句'] or '（只有标题，没有正文）'}" for r in rows]
    md += ["", "## 拆解时看什么", "",
           "- 标题套路：为什么让人想点（数字、提问、反差、身份、结果、情绪）",
           "- 开头：第一句或前 3 秒用什么留人",
           "- 情绪点：戳中了什么",
           "- 实用性：看完能带走什么",
           "- 可以借鉴什么、不能照搬什么（原话、别人的经历和数据都不能搬）"]
    (d / "分析.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    zm.remember_workspace(ws)
    print(f"导入 {len(made)} 条对标内容到 {d}" + (f"（另有 {dup} 条导入过，跳过）" if dup else ""))
    for r in rows:
        extra = "，只有标题" if not r["正文字数"] else ""
        print(f"  {r['编号']} {r['标题']}（标题 {r['标题字数']} 字，正文 {r['正文字数']} 字{extra}）")
    for f, why in skipped:
        print(f"  · 没读：{f.name}：{why}")
    print(f"分析：{d / '分析.md'}")
    print("下一步：读对标副本和分析.md，写对标拆解（JSON 的「对标拆解」，编号用上面的 B 编号），再 add。")
    return 0


def load_todo(p: Path) -> tuple[list[dict], list[dict]]:
    try:
        data = json.loads(zm.read_text_file(p))
    except ValueError as e:
        raise zm.UserError(f"{p.name} 不是合法的 JSON（{e}）：多半是少了逗号或用了中文引号") from None
    if isinstance(data, list):
        data = {"选题": data}
    if not isinstance(data, dict):
        raise zm.UserError(f"{p.name} 的格式不对：要写成 {{\"选题\": [...], \"对标拆解\": [...]}}")
    topics = data.get("选题") or []
    bench = data.get("对标拆解") or []
    if not isinstance(topics, list) or not isinstance(bench, list) or not (topics or bench):
        raise zm.UserError(f"{p.name} 里没有「选题」或「对标拆解」列表")
    old = {v: k for k, v in OLD_LABEL.items()}
    clean = lambda xs: [{old.get(str(k).strip(), str(k).strip()): cell_text(v) for k, v in x.items()} for x in xs if isinstance(x, dict)]  # noqa: E731
    return clean(topics), clean(bench)


def sync_status(bk: Book, ws: Path) -> list[str]:
    """内容库里已经建了包的选题，表里还写「待写」的，改成「已建包」。"""
    lib = ws / zm.LIBRARY_DIR
    picked = {}
    for brief in lib.glob("*/brief.md") if lib.is_dir() else []:
        try:
            for code in PICK_RX.findall(brief.read_text(encoding="utf-8")):
                picked[code] = brief.parent.name
        except OSError:
            continue
    out = []
    for r in bk.rows("选题库"):
        if r["编号"] in picked and r["状态"] in ("", "待写"):
            bk.set("选题库", r["_row"], "状态", "已建包")
            out.append(r["编号"])
    return out


def cmd_add(a) -> int:
    ws = zm.find_workspace(a.workspace)
    p = Path(a.file).expanduser()
    if not p.is_absolute() and not p.exists():
        p = bank_dir(ws) / a.file
        if not p.exists():
            p = bank_dir(ws) / TODO_DIR / a.file
    if not p.exists():
        raise zm.UserError(f"找不到：{a.file}")
    topics, benches = load_todo(p)
    bk = Book(ws)
    old = bk.rows("选题库")
    bench = bench_copies(ws)
    units = profile_units(ws)
    idx = qc.NumberIndex(units + [(f"对标 {k}", v[1]) for k, v in bench.items()])
    _, limits = limit_terms(ws)
    rep = Report()
    added, rejected = [], []

    old_b = {r["编号"] for r in bk.rows("对标拆解")}
    nb = max([int(c[1:]) for c in old_b if re.fullmatch(r"B\d+", c)] + [0])
    for i, row in enumerate(benches, 1):
        row["平台"] = norm_choice(row.get("平台", ""), "平台")
        code = row.get("编号", "").upper()
        where = f"对标 {code or f'第 {i} 条'}"
        if code in old_b:
            rep.add("⚠", where, "已经拆过了，没再加；要改直接在 Excel 里改")
            continue
        r1 = Report()
        check_bench(row, r1, where)
        rep.items += r1.items
        if r1.bad:
            rejected.append(("对标拆解", row))
            continue
        if not code:
            nb += 1
            code = f"B{nb:02d}"
        row["编号"] = code
        old_b.add(code)
        bk.append("对标拆解", row)
        added.append(code)

    serial = {}
    for r in old:
        m = re.fullmatch(r"([A-Z])(\d+)", r["编号"])
        if m:
            serial[m.group(1)] = max(serial.get(m.group(1), 0), int(m.group(2)))
    titles = [(r["编号"], r["选题"]) for r in old if r["选题"]]
    for i, row in enumerate(topics, 1):
        for key in ("分类", "来源", "平台"):
            row[key] = norm_choice(row.get(key, ""), key)
        row.setdefault("状态", "待写")
        row["状态"] = row["状态"] or "待写"
        where = f"选题第 {i} 条「{row.get('选题', '')[:16]}」"
        dupe = next(((c, t) for c, t in titles if similar(row.get("选题", ""), t) >= 0.6), None)
        if dupe:
            rep.add("⚠", where, f"和 {dupe[0]}「{dupe[1]}」重复，没加")
            continue
        r1 = Report()
        check_topic(row, ws, units, idx, bench, limits, r1, where)
        rep.items += r1.items
        if r1.bad:
            rejected.append(("选题", row))
            continue
        pre = PREFIX[row["分类"]]
        serial[pre] = serial.get(pre, 0) + 1
        row["编号"] = f"{pre}{serial[pre]:02d}"
        bk.append("选题库", row)
        titles.append((row["编号"], row["选题"]))
        added.append(row["编号"])

    synced = sync_status(bk, ws)
    if added or synced:
        bk.save()
    done = bank_dir(ws) / DONE_DIR
    left = None
    if p.parent == bank_dir(ws) / TODO_DIR:
        done.mkdir(exist_ok=True)
        shutil.move(str(p), str(zm.unique(done / p.name)))
    if rejected:
        left = zm.unique(bank_dir(ws) / TODO_DIR / f"{p.stem.removesuffix('-未加入')}-未加入.json")
        left.parent.mkdir(exist_ok=True)
        out = {"选题": [r for k, r in rejected if k == "选题"], "对标拆解": [r for k, r in rejected if k == "对标拆解"]}
        left.write_text(json.dumps({k: v for k, v in out.items() if v}, ensure_ascii=False, indent=2), encoding="utf-8")
    zm.remember_workspace(ws)

    rows = bk.rows("选题库")
    by = {c: sum(r["分类"] == c for r in rows) for c in OPT["分类"]}
    print(f"加入 {len(added)} 条：{'、'.join(added) or '无'}")
    if synced:
        print(f"  · 已经建了内容包、状态改成「已建包」：{'、'.join(synced)}")
    print_report(rep)
    if left:
        print(f"没加入的 {len(rejected)} 条写在 {left}：按上面的 ✗ 改好后再 add 这个文件")
    print(f"选题库现在 {len(rows)} 条：" + "、".join(f"{c} {n}" for c, n in by.items()) + f"（目标 {GOAL['总数']} 条）")
    if added:
        print(f"文件：{bk.path}（Excel 里开着的，关掉重新打开才看得到新行）")
    return 1 if rejected else 0


def cmd_list(a) -> int:
    ws = zm.find_workspace(a.workspace)
    bk = Book(ws)
    rows = bk.rows("选题库")
    cat = norm_choice(a.cat, "分类") if a.cat else None
    shown = [r for r in rows if (not cat or r["分类"] == cat) and (not a.status or r["状态"] == a.status)]
    for r in shown:
        extra = "｜".join(x for x in (r["平台"], r["形式"], r["优先级"] and f"优先级{r['优先级']}", r["状态"]) if x)
        print(f"{r['编号']}【{r['分类']}】{r['选题']}（{extra}）")
        if not a.brief:
            print(f"    同行：{r['讲给同行']}")
            print(f"    外行：{r['讲给外行']}")
            if r["依据"]:
                print(f"    依据：{r['依据']}")
            if r["备注"]:
                print(f"    备注：{r['备注']}")
    print(f"共 {len(shown)} 条" + (f"（全库 {len(rows)} 条）" if len(shown) != len(rows) else ""))
    bench = bk.rows("对标拆解")
    if bench and not cat and not a.status:
        print(f"对标拆解 {len(bench)} 条：" + "；".join(f"{b['编号']} {b['标题'][:16]}" for b in bench))
    return 0


def cmd_check(a) -> int:
    ws = zm.find_workspace(a.workspace)
    bk = Book(ws)
    rows = bk.rows("选题库")
    bench = bench_copies(ws)
    units = profile_units(ws)
    idx = qc.NumberIndex(units + [(f"对标 {k}", v[1]) for k, v in bench.items()])
    items, limits = limit_terms(ws)
    rep = Report()
    for r in rows:
        if r["状态"] == "放弃":
            continue
        check_topic(r, ws, units, idx, bench, limits, rep, r["编号"] or f"第 {r['_row']} 行")
    codes = [r["编号"] for r in rows if r["编号"]]
    for c in sorted({c for c in codes if codes.count(c) > 1}):
        rep.add("✗", c, "编号重复：改一个（同类里接着往下编）")
    for i, r in enumerate(rows):
        for o in rows[:i]:
            if r["选题"] and o["选题"] and similar(r["选题"], o["选题"]) >= 0.6:
                rep.add("⚠", r["编号"], f"和 {o['编号']}「{o['选题']}」很像：留一条，或者把角度拉开")
                break
    alive = [r for r in rows if r["状态"] != "放弃"]
    by = {c: sum(r["分类"] == c for r in alive) for c in OPT["分类"]}
    if len(alive) < GOAL["总数"]:
        rep.add("⚠", "总数", f"{len(alive)} 条，目标 {GOAL['总数']} 条")
    for c, n in by.items():
        if n < GOAL["每类至少"]:
            tip = "：档案里的事出完了就问本人还有什么经历，不要编" if c == EXP else ""
            rep.add("⚠", c, f"只有 {n} 条，目标每类 {GOAL['每类至少']} 条{tip}")
        if alive and n > len(alive) / 2:
            rep.add("⚠", c, f"{n} 条，占了一半以上：其他几类补一补")
    bench_rows = bk.rows("对标拆解")
    for b in bench_rows:
        check_bench(b, rep, f"对标 {b['编号']}")
        for x in re.findall(r"[A-Z]\d{2,3}", b.get("据此出的选题", "")):
            if x not in codes:
                rep.add("⚠", f"对标 {b['编号']}", f"「据此出的选题」里的 {x} 在选题库里没有")
    lib = ws / zm.LIBRARY_DIR
    picked = set()
    for brief in lib.glob("*/brief.md") if lib.is_dir() else []:
        picked |= set(PICK_RX.findall(brief.read_text(encoding="utf-8", errors="replace")))
    stale = [r["编号"] for r in rows if r["编号"] in picked and r["状态"] in ("", "待写")]
    if stale:
        rep.add("⚠", "状态", f"{'、'.join(stale)} 已经建了内容包，表里还写「待写」（下次 add 或 pick 时程序会改）")

    print(f"选题库：{bk.path}")
    print(f"  {len(alive)} 条（" + "、".join(f"{c} {n}" for c, n in by.items()) + f"），对标拆解 {len(bench_rows)} 条")
    if items:
        print(f"  档案里不写 / 不能公开：{'；'.join(items)}（字面碰到的已检查，意思相近的请本人看一眼）")
    print_report(rep)
    bad = sum(lv == "✗" for lv, _, _ in rep.items)
    warn = sum(lv == "⚠" for lv, _, _ in rep.items)
    print(f"结论：{'有 ' + str(bad) + ' 处必须改（✗）' if bad else '没有必须改的'}" + (f"，{warn} 处建议看看（⚠）" if warn else "") + "。")
    return 1 if bad else 0


def cmd_pick(a) -> int:
    ws = zm.find_workspace(a.workspace)
    bk = Book(ws)
    code = a.id.strip().upper()
    row = next((r for r in bk.rows("选题库") if r["编号"].upper() == code), None)
    if not row:
        raise zm.UserError(f"选题库里没有 {code}（用 list 看编号）")
    if row["状态"] in ("已建包", "已发") and not a.again:
        raise zm.UserError(f"{code} 的状态是「{row['状态']}」：已经建过内容包了。确实要再建一个加 --again")
    plat = a.platform or row["平台"] or "通用"
    if plat in ("视频号", "抖音", "B站") or (not a.platform and row["形式"] in ("口播", "录屏")):
        plat = "口播"
    platform = ck.norm_platform(plat)
    angle = {"同行": "讲给同行", "外行": "讲给外行", "硕博": "讲给同行", "普通人": "讲给外行"}.get((a.angle or "").removeprefix("讲给"))
    lib = ws / zm.LIBRARY_DIR
    lib.mkdir(exist_ok=True)
    pack = zm.unique(lib / f"{now().date().isoformat()}-{zm.safe_name(row['选题'], 20)}")
    (pack / ck.SRC_DIR).mkdir(parents=True)

    mats = []
    n = 0
    # 依据引到的旧文整篇放进素材：写这段经历时最该参照的就是本人当时怎么写的
    old = zm.profile_dir(ws) / "旧文"
    qs = [zm.canon(q) for q in quotes_in(row["依据"]) if len(zm.canon(q)) >= 4]
    for f in sorted(old.glob("[0-9][0-9]-*.md")) if old.is_dir() and qs else []:
        if any(q in zm.canon(f.read_text(encoding="utf-8")) for q in qs):
            n += 1
            dst = pack / ck.SRC_DIR / f"{n:02d}-旧文-{f.name}"
            shutil.copy2(f, dst)
            mats.append(f"{ck.SRC_DIR}/{dst.name}（依据引到的旧文：经历照这里写，细节不要加）")
    bench = bench_copies(ws)
    for ref in dict.fromkeys(re.findall(r"B\d{2,3}", row["依据"] + row["备注"])):
        src = next((f for f in (bank_dir(ws) / BENCH_DIR).glob(f"{ref}-*.md")), None)
        if src and ref in bench:
            n += 1
            dst = pack / ck.SRC_DIR / f"{n:02d}-对标-{src.name}"
            shutil.copy2(src, dst)
            mats.append(f"{ck.SRC_DIR}/{dst.name}（对标内容：只借鉴结构和角度，原话、经历和数据不能搬）")
    oral = bank_dir(ws) / ORAL
    if oral.exists() and "口述" in row["依据"]:
        shutil.copy2(oral, pack / ck.SRC_DIR / ck.ORAL)
        mats.append(f"{ck.SRC_DIR}/{ck.ORAL}（本人在对话里说过的经历）")

    reader = profile_reader(ws)
    this = f"{angle.removeprefix('讲给')}" if angle else "【待填写：同行 / 外行，和本人定】"
    brief = [f"# {row['选题']}", "", f"- 平台：{platform}",
             f"- 目标读者：{(reader if angle != '讲给外行' else '这个领域以外的普通读者') or '【待填写】'}",
             f"- 这次讲给：{this}",
             "- 想讲清楚的一件事：【待填写：一句话】", "- 角度和结构：【待填写：和本人商量后写】", "",
             "## 选题来源", "",
             f"- 选题库 {row['编号']}（{row['分类']}，来源：{row['来源'] or '未写'}）：{row['选题']}",
             f"- 讲给同行：{row['讲给同行']}", f"- 讲给外行：{row['讲给外行']}"]
    if row["依据"]:
        brief.append(f"- 依据：{row['依据']}")
    if row["备注"]:
        brief.append(f"- 备注：{row['备注']}")
    brief += ["", "## 素材", ""] + ([f"- {m}" for m in mats] or ["- 没有素材，只用 IP 档案和本人口述"])
    (pack / "brief.md").write_text("\n".join(brief) + "\n", encoding="utf-8")
    lim = ck.PLATFORMS[platform]
    (pack / "draft.md").write_text(
        f"# 【待填写：标题，{lim['title'][0]}–{lim['title'][1]} 字】\n\n【待填写：正文】\n\n"
        f"## 写作依据\n\n- 【待填写：每条经历、观点、数字写在哪里有依据，如「27 岁辞职读博：档案」「数据：素材 02」「周末去看了展：本人口述」】\n",
        encoding="utf-8")

    bk.set("选题库", row["_row"], "状态", "已建包")
    note = f"内容包：{pack.name}"
    bk.set("选题库", row["_row"], "备注", f"{row['备注']}；{note}" if row["备注"] else note)
    sync_status(bk, ws)
    bk.save()
    zm.remember_workspace(ws)
    print(f"内容包：{pack}（文件夹名可能比选题短，以这里为准）")
    print(f"选题：{row['编号']} {row['选题']}（平台：{platform}，讲给：{this}）")
    for m in mats:
        print(f"  {m}")
    print(f"选题库里 {code} 已改成「已建包」。")
    print("下一步：按 zhiyan-style-writer 往下走（内容包已建好，跳过它的 new）：读档案和 brief.md，"
          "先给本人两三个「想讲清楚的一件事」挑，定了再写。")
    return 0


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(prog="topic_bank", description="选题库")
    ap.add_argument("--workspace", help="放 IP档案 的文件夹（第一次用、档案不在默认位置时写）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    sub.add_parser("init")
    p = sub.add_parser("bench")
    p.add_argument("paths", nargs="+", help="对标内容的文件或文件夹（txt、md、docx、另存的网页）；一个文件里几条用 --- 隔开")
    p.add_argument("--account", help="对标账号名")
    p.add_argument("--platform", help="对标账号所在平台")
    p = sub.add_parser("add")
    p.add_argument("file", help="待加入/ 里的 JSON")
    p = sub.add_parser("list")
    p.add_argument("--cat", help="只看某一类")
    p.add_argument("--status", help="只看某个状态，如 待写")
    p.add_argument("--brief", action="store_true", help="只列标题")
    sub.add_parser("check")
    p = sub.add_parser("pick")
    p.add_argument("id", help="选题编号，如 J07")
    p.add_argument("--platform", help="不写就用表里的平台")
    p.add_argument("--angle", help="这次讲给谁：同行 / 外行")
    p.add_argument("--again", action="store_true", help="已经建过包的再建一个")
    for sp in sub.choices.values():
        sp.add_argument("--workspace", default=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    a.workspace = getattr(a, "workspace", None)
    cmds = {"doctor": cmd_doctor, "init": cmd_init, "bench": cmd_bench, "add": cmd_add, "list": cmd_list,
            "check": cmd_check, "pick": cmd_pick}
    try:
        return cmds[a.cmd](a)
    except zm.UserError as e:
        print(f"✗ {e}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
