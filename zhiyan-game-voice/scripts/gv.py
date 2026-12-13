"""游戏配音·UI 语音：把游戏台词表整理成能直接交给配音演员或 TTS 的录音包。

读台词表（xlsx / csv），按 角色 → 场景 → 台词 ID 排序分组，按中文 4.5–5.5 字/秒估算时长，
查 UI/系统提示 >20 字、战斗短句 >15 字、单条 >60 字，查称呼/术语写法不一致、ID 断号和
同 ID 不同文本，按 --price（每条或每千字）算预算，出《配音台词表.xlsx》和《录音脚本.docx》。
全部本机算，不联网、不调模型、不上传台词。
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

import hk_route as hk

SPEEDS = {"快": 5.5, "中": 5.0, "慢": 4.5}   # 字/秒
SCENE_ORDER = ["战斗", "UI", "剧情", "系统提示"]
LIMITS = {"UI": 20, "系统提示": 20, "战斗": 15}
HARD_LIMIT = 60
PAUSE_SEC = 0.2          # 每个标点按一次短停顿估
CAP_PRICE = 1000000.0    # 单价超过 100 万基本是写错了

PUNCT = set("，。！？、；：…—～·「」『』“”‘’（）《》〈〉【】,.!?;:\"'()[]{}<>~—_/\\|％×÷±")

SCENE_ALIAS = {
    "战斗": "战斗", "战斗语音": "战斗", "战斗台词": "战斗", "战斗短句": "战斗", "战闘": "战斗",
    "ui": "UI", "ui语音": "UI", "ui台词": "UI", "界面": "UI", "界面语音": "UI",
    "按钮": "UI", "按钮语音": "UI", "hud": "UI",
    "剧情": "剧情", "剧情台词": "剧情", "对白": "剧情", "旁白": "剧情", "对话": "剧情",
    "系统提示": "系统提示", "系统": "系统提示", "提示": "系统提示", "系统播报": "系统提示",
    "系统语音": "系统提示", "播报": "系统提示",
}

# 表头别名（先做 norm_head：去空白、去括号内容、转小写）
HEAD_NAMES = {
    "id": ["台词id", "台词编号", "台词号", "文本id", "编号", "id"],
    "role": ["角色", "角色名", "说话人", "人物", "配音角色"],
    "scene": ["场景", "分类", "类型", "用途", "使用场景", "场景类型"],
    "text": ["台词文本", "台词", "文本", "内容", "对白", "台词内容", "原文"],
    "emotion": ["情绪", "情绪标注", "情感", "语气", "情绪提示"],
    "speed": ["语速", "速度", "节奏"],
    "changeable": ["是否可变", "可变", "是否可改", "可改", "可调整"],
}
HEAD_ALIAS = {n: k for k, names in HEAD_NAMES.items() for n in names}

# 同一角色内出现两种写法就算不一致的常见术语组
TERM_GROUPS = [
    ("血量", ["血量", "生命值", "血条", "HP"]),
    ("法力", ["法力", "蓝量", "MP"]),
    ("首领", ["首领", "boss"]),
    ("冷却", ["冷却", "cd"]),
    ("复活", ["复活", "重生"]),
    ("账号", ["账号", "帐号"]),
    ("登录", ["登录", "登陆"]),
]

SPEED_ALIAS = {
    "快": "快", "快速": "快", "偏快": "快", "快语速": "快",
    "中": "中", "中速": "中", "正常": "中", "标准": "中", "常速": "中", "中等": "中",
    "慢": "慢", "慢速": "慢", "偏慢": "慢", "慢语速": "慢",
}

FALSE_WORDS = {"否", "不可", "不可变", "不可改", "不能", "n", "no", "0", "false"}

DISCLAIM = ("单价是参数，不是行业报价：本技能不内置任何配音价格，算出来的金额只按你给的 --price 计；"
            "含税、棚时、返音、角色难度、版权买断等另算。")


# ---------- 读表 ----------

def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm_head(s):
    s = str(s or "").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = re.sub(r"[\s　]+", "", s)
    return s


def read_rows(f):
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise hk.UserError("CSV 读不出来：请另存为 UTF-8 或 GBK 编码再试")
        return [list(r) for r in csv.reader(io.StringIO(text))]
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise hk.UserError("缺 openpyxl：运行 pip install -r requirements.txt")
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"Excel 打不开：{f.name}（{type(e).__name__}）")
    try:
        ws = wb.active
        return [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def find_header(rows):
    best = (0, -1, {})
    for i, row in enumerate(rows[:12]):
        m = {}
        for j, cell in enumerate(row):
            k = norm_head(cell)
            if k in HEAD_ALIAS and HEAD_ALIAS[k] not in m:
                m[HEAD_ALIAS[k]] = j
        if "text" in m and "role" in m:
            return i, m
        if len(m) > best[0]:
            best = (len(m), i, m)
    return best[1], best[2]


def norm_scene(s):
    t = re.sub(r"\s+", "", str(s or ""))
    if not t:
        return "", False
    if t in SCENE_ALIAS:
        return SCENE_ALIAS[t], True
    tl = t.lower()
    if tl in SCENE_ALIAS:
        return SCENE_ALIAS[tl], True
    for k in sorted(SCENE_ALIAS, key=len, reverse=True):
        if k in tl:
            return SCENE_ALIAS[k], True
    return t, False


def norm_speed(s):
    t = str(s or "").strip()
    if not t:
        return "中", "空"
    if t in SPEED_ALIAS:
        return SPEED_ALIAS[t], ""
    for k in ("快", "中", "慢"):
        if k in t:
            return k, ""
    return "中", f"认不出语速「{t}」"


def norm_bool(s):
    t = str(s or "").strip().lower()
    if t in FALSE_WORDS:
        return "否"
    return "是"


def text_stats(s):
    """返回 (有效字数, 停顿标点数)。字数只算非空白、非标点的字符（汉字/字母/数字）。"""
    chars = pauses = 0
    for c in str(s or ""):
        if c.isspace():
            continue
        if c in PUNCT or unicodedata.category(c).startswith("P"):
            pauses += 1
        else:
            chars += 1
    return chars, pauses


def seconds_of(text, speed):
    ch, pa = text_stats(text)
    if ch == 0:
        return 0.0
    return max(0.4, round(ch / SPEEDS.get(speed, 5.0) + PAUSE_SEC * pa, 1))


def parse_rows(rows, src):
    hi, cols = find_header(rows)
    if "text" not in cols:
        heads = []
        if 0 <= hi < len(rows):
            heads = [cell_str(c) for c in rows[hi] if cell_str(c)]
        elif rows:
            heads = [cell_str(c) for c in rows[0] if cell_str(c)]
        raise hk.UserError("没找到台词列：表头要有「台词文本」「台词」或「对白」"
                           f"（现在读到：{'、'.join(heads[:12]) or '空表'}）")
    if "role" not in cols:
        raise hk.UserError("没找到角色列：表头要有「角色」「角色名」或「说话人」")

    entries = []
    for i, row in enumerate(rows[hi + 1:], hi + 2):   # i = Excel 行号（1 起）
        def cell(k):
            j = cols.get(k)
            if j is None or j >= len(row):
                return ""
            return cell_str(row[j])

        text = cell("text")
        role = cell("role")
        ident = cell("id")
        if not text and not role and not ident:
            continue
        scene_raw = cell("scene")
        scene, scene_ok = norm_scene(scene_raw)
        speed, speed_note = norm_speed(cell("speed"))
        emotion = cell("emotion")
        e = {
            "row": i, "id": ident, "role": role or "（未填角色）",
            "scene": scene or "未分类", "scene_raw": scene_raw, "scene_ok": scene_ok,
            "text": text, "emotion": emotion, "speed": speed, "speed_note": speed_note,
            "changeable": norm_bool(cell("changeable")),
            "id_missing": not ident,
        }
        if not ident:
            e["id"] = f"R{i:03d}"
        if not scene:
            e["scene"] = "未分类"
        e["chars"], e["pauses"] = text_stats(text)
        e["seconds"] = seconds_of(text, speed)
        entries.append(e)
    if not entries:
        raise hk.UserError(f"{src} 里没读到台词（只有表头或全是空行）")
    meta = {"cols": set(cols), "src": src}
    return entries, meta


# ---------- 排序与统计 ----------

def id_key(s):
    return re.sub(r"(\d+)", lambda m: m.group(1).zfill(10), str(s).upper())


def sort_entries(entries):
    order = {}
    for e in entries:
        order.setdefault(e["role"], len(order))
    return sorted(entries, key=lambda e: (
        order[e["role"]],
        SCENE_ORDER.index(e["scene"]) if e["scene"] in SCENE_ORDER else len(SCENE_ORDER),
        str(e["scene"]), id_key(e["id"]), e["row"]))


def aggregate(entries):
    out = []
    for role in dict.fromkeys(e["role"] for e in entries):
        es = [e for e in entries if e["role"] == role]
        out.append({
            "role": role, "entries": es, "count": len(es),
            "chars": sum(e["chars"] for e in es),
            "seconds": round(sum(e["seconds"] for e in es), 1),
            "scenes": Counter(e["scene"] for e in es),
            "emotions": Counter(e["emotion"] or "未标注" for e in es),
            "speeds": Counter(e["speed"] for e in es),
        })
    return out


def totals_of(entries):
    return {"count": len(entries), "chars": sum(e["chars"] for e in entries),
            "seconds": round(sum(e["seconds"] for e in entries), 1),
            "roles": len({e["role"] for e in entries})}


# ---------- 检查 ----------

def shorten(text, limit):
    """机压一句：总长不超过 limit（含结尾的「…」），尽量在标点处断开。"""
    limit = max(4, limit)
    prefix = str(text)[:limit]
    idx = max((i for i, c in enumerate(prefix)
               if c in "，。！？、；：…—～,.;:!?"), default=-1)
    s = prefix[:idx] if idx >= max(4, limit // 2) else str(text)[:limit - 1]
    return s.rstrip("，。！？、；：…—～,.;:!? ") + "…"


def length_issue(e):
    """返回 (级别, 类型, 上限) 或 None。"""
    n = e["chars"]
    if n > HARD_LIMIT:
        return "✘", "超长·必须拆", HARD_LIMIT
    lim = LIMITS.get(e["scene"])
    if lim and n > lim:
        kind = "超长·UI" if e["scene"] in ("UI", "系统提示") else "超长·战斗"
        return "⚠", kind, lim
    return None


def find_gaps(entries):
    groups = {}
    for e in entries:
        m = re.match(r"^(.*?)(\d+)$", str(e["id"]).strip().upper())
        if m:
            g = groups.setdefault(m.group(1), {"nums": set(), "width": 0})
            g["nums"].add(int(m.group(2)))
            g["width"] = max(g["width"], len(m.group(2)))
    out = []
    for prefix, g in groups.items():
        nums = g["nums"]
        if len(nums) < 2:
            continue
        lo, hi = min(nums), max(nums)
        miss = [n for n in range(lo, hi + 1) if n not in nums]
        if miss:
            out.append((prefix, miss, lo, hi, max(2, g["width"])))
    return out


def fmt_ids(ids, limit=5):
    ids = list(dict.fromkeys(ids))
    if len(ids) <= limit:
        return "、".join(ids)
    return "、".join(ids[:limit]) + f" 等 {len(ids)} 条"


def build_issues(entries, meta):
    issues = []
    cols = meta.get("cols") or {}

    def add(level, kind, msg, fix="", items=None):
        items = sorted(items or [], key=lambda e: e["row"])
        issues.append({
            "level": level, "kind": kind, "msg": msg, "fix": fix,
            "rows": sorted({e["row"] for e in items}),
            "ids": [e["id"] for e in items],
            "roles": sorted({e["role"] for e in items}),
        })

    if "id" not in cols:
        gen = [e["id"] for e in entries if e["id_missing"]]
        add("⚠", "没有台词 ID 列", f"表里没有「台词 ID」列，已按行号生成 {fmt_ids(gen)}",
            "加一列台词 ID；断号和同 ID 检查都靠它")
    if "scene" not in cols:
        add("⚠", "没有场景列", "表里没有「场景」列，全部按「未分类」处理，超长只查单条 60 字",
            "加场景列，填 战斗 / UI / 剧情 / 系统提示")
    if "emotion" not in cols:
        add("⚠", "没有情绪列", "表里没有「情绪」列，全部按未标注处理",
            "加情绪列；空情绪会被 TTS 读成平调")
    if "speed" not in cols:
        add("⚠", "没有语速列", "表里没有「语速」列，全部按中速 5.0 字/秒算",
            "加语速列，填 快 / 中 / 慢")

    for e in entries:
        tag = f"{e['id']}（第 {e['row']} 行）"
        if not e["text"]:
            add("✘", "台词为空", f"{tag}没有台词文本", "补上台词，或整行删掉", [e])
            continue
        if e["id_missing"] and "id" in cols:
            add("⚠", "缺台词 ID", f"{tag}没填 ID，已临时用行号代替", "补一个台词 ID（同角色内不重复）", [e])
        if not e["scene_ok"] and "scene" in cols:
            add("⚠", "场景未识别", f"{tag}的场景「{e['scene_raw'] or '空'}」不在 战斗/UI/剧情/系统提示 里",
                "改成这四类之一；不认识的值会按原样保留，但不参与超长规则", [e])
        if not e["emotion"] and "emotion" in cols:
            add("⚠", "情绪未标注", f"{tag}{e['role']} 的台词没写情绪",
                "补一个情绪（平静、温柔、急促、愤怒、嘲讽、悲伤…）；TTS 没有情绪会读成平调", [e])
        if e["speed_note"] and "speed" in cols:
            add("⚠", "语速未识别", f"{tag}{e['speed_note']}，已按中速算",
                "语速列填 快 / 中 / 慢", [e])
        li = length_issue(e)
        if li:
            level, kind, lim = li
            fix = f"保留原意压到 {lim} 字以内（现 {e['chars']} 字）：「{shorten(e['text'], lim)}」"
            if e["changeable"] == "否":
                fix += "；这条标了不可变，只能拆成两条台词，或先申请改词"
            extra = "；UI/系统提示要求 20 字内" if e["scene"] in ("UI", "系统提示") else ""
            add(level, kind, f"{tag}{e['chars']} 字 > {lim} 字（{e['scene']}）{extra}", fix, [e])

    # 台词 ID 重复 / 同 ID 不同文本
    seen = {}
    for e in entries:
        seen.setdefault(str(e["id"]).strip().upper().replace(" ", ""), []).append(e)
    for k, group in seen.items():
        if len(group) < 2:
            continue
        rows = "、".join(str(e["row"]) for e in group)
        texts = {re.sub(r"\s+", "", e["text"]) for e in group}
        if len(texts) > 1:
            add("✘", "ID 重复·文本不同",
                f"{k} 出现 {len(group)} 次（第 {rows} 行），几条文本不一样",
                "给其中一条换 ID；一句拆两条的用 -a / -b 后缀", group)
        else:
            add("⚠", "ID 重复·内容相同",
                f"{k} 出现 {len(group)} 次（第 {rows} 行），文本一模一样",
                "删掉重复行", group)

    # 台词 ID 断号
    for prefix, miss, lo, hi, width in find_gaps(entries):
        shown = "、".join(f"{prefix}{n:0{width}d}" for n in miss[:8])
        if len(miss) > 8:
            shown += f" 等 {len(miss)} 个"
        add("⚠", "台词 ID 断号",
            f"{shown} 缺失（前缀「{prefix}」，现有 {prefix}{lo:0{width}d}–{prefix}{hi:0{width}d}）",
            "补齐缺的 ID，或确认是不是删过台词；断号会让配音和程序对不上")

    # 同一角色称呼（你/您）混用
    for role in dict.fromkeys(e["role"] for e in entries):
        es = [e for e in entries if e["role"] == role]
        ni = [e for e in es if "您" in e["text"]]
        nin = [e for e in es if "你" in e["text"]]
        if ni and nin:
            items = sorted(ni + nin, key=lambda e: e["row"])
            add("⚠", "称呼不一致",
                f"角色 {role} 同时用「你」和「您」（{fmt_ids([e['id'] for e in items])}）",
                "同一角色统一成一种称呼；对玩家用「你」、对上级用「您」，全角色一致", items)

    # 同一角色术语写法不一致
    for role in dict.fromkeys(e["role"] for e in entries):
        es = [e for e in entries if e["role"] == role]
        for name, forms in TERM_GROUPS:
            hits = {}
            for e in es:
                low = e["text"].lower()
                for f in forms:
                    if f.lower() in low:
                        hits.setdefault(f.lower(), {"form": f, "items": []})["items"].append(e)
            if len(hits) >= 2:
                used = [v["form"] for v in hits.values()]
                items = sorted({e["row"]: e for v in hits.values() for e in v["items"]}.values(),
                               key=lambda e: e["row"])
                add("⚠", "术语写法不一致",
                    f"角色 {role} 把「{name}」写成 {len(used)} 种：{' / '.join(used)}"
                    f"（{fmt_ids([e['id'] for e in items])}）",
                    "统一成一个说法；配音和 TTS 都按字面读，写法不同会读成两个东西", items)

    # 同一角色里只差标点/空格/大小写/繁简的句子
    for role in dict.fromkeys(e["role"] for e in entries):
        groups = {}
        for e in entries:
            if e["role"] != role or not e["text"]:
                continue
            groups.setdefault(format_key(e["text"]), []).append(e)
        for group in groups.values():
            if len(group) > 1 and len({e["text"] for e in group}) > 1:
                add("⚠", "疑似重复",
                    f"角色 {role} 有两句只差标点/空格/大小写/全半角：{fmt_ids([e['id'] for e in group])}",
                    "确认是不是重复；不是就保留，但 TTS 读出来几乎一样", group)

    # 全角半角混用
    full = [e for e in entries if re.search(r"[Ａ-Ｚａ-ｚ０-９]", e["text"])]
    half = [e for e in entries if re.search(r"[A-Za-z0-9]", e["text"])]
    if full and half:
        items = sorted({e["row"]: e for e in full + half}.values(), key=lambda e: e["row"])
        add("⚠", "全角半角混用",
            f"表里同时有全角英文数字（{fmt_ids([e['id'] for e in full])}）"
            f"和半角（{fmt_ids([e['id'] for e in half])}）",
            "统一成半角；全角字符有的 TTS 会读错", items)

    rank = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda x: (rank.get(x["level"], 9), x["rows"][0] if x["rows"] else 9999, x["kind"]))
    return issues


def format_key(t):
    t = unicodedata.normalize("NFKC", str(t)).lower()
    t = re.sub(r"[\s　]+", "", t)
    t = re.sub(r"[，。！？、；：…—～·,.!?;:\"'“”‘’（）()【】\[\]《》<>]", "", t)
    return t


# ---------- 预算 ----------

def norm_per(p):
    t = str(p or "").strip().lower()
    if t in ("line", "条", "每条", "per line"):
        return "line"
    if t in ("kchar", "千字", "每千字", "per kchar", "k"):
        return "kchar"
    raise hk.UserError(f"认不出 --per「{p}」：填 line（每条）或 kchar（每千字）")


def validate_price(price):
    if price != price or price in (float("inf"), float("-inf")):
        raise hk.UserError("--price 不是有效数字")
    if price < 0:
        raise hk.UserError(f"--price 不能是负数（现在是 {price}）")
    if price > CAP_PRICE:
        raise hk.UserError(f"--price {price:,.0f} 超过 100 万，像是单位写错了")


def budget_amount(count, chars, price, per):
    if price is None:
        return None
    if per == "line":
        return round(price * count, 2)
    return round(price * chars / 1000.0, 2)


# ---------- 输出小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=1):
    return f"{x * 100:,.{nd}f}%"


def dur_text(sec):
    s = int(round(sec))
    if s < 60:
        return f"{s} 秒"
    return f"{s // 60} 分 {s % 60} 秒"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


def mix_text(counter, n=3):
    if not counter:
        return "—"
    items = counter.most_common()
    s = "、".join(f"{k} {v}" for k, v in items[:n])
    if len(items) > n:
        s += f" 等（共 {len(items)} 种）"
    return s


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.0)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.35
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def voice_hint(agg):
    top = agg["emotions"].most_common(1)[0][0] if agg["emotions"] else "未标注"
    parts = []
    if agg["scenes"].get("战斗"):
        parts.append("战斗句要有爆发力，注意气息和爆点")
    if top in ("温柔", "悲伤", "平静", "疲惫", "苦涩", "沉重", "逞强", "冷静", "冷淡"):
        parts.append("整体偏收，气声多一点，别把尾音咬死")
    if top == "提醒":
        parts.append("提示音要稳、清楚，别拖尾音，句尾收干净")
    if top in ("愤怒", "嘲讽", "坚定", "兴奋", "焦急"):
        parts.append("整体偏放，字头咬清楚")
    slow = agg["speeds"].get("慢", 0)
    if slow >= agg["count"] / 2:
        parts.append("以慢速为主，留足停顿")
    if not parts:
        parts.append("按表里的情绪逐条试，先定一条基准音色")
    return "；".join(parts) + "（按表里台词和情绪归纳，不是官方角色设定，供试音参考）"


def write_docx(out, model):
    entries, roles, issues, total = model["entries"], model["roles"], model["issues"], model["total"]
    id_count = Counter(str(e["id"]).strip().upper() for e in entries)
    dup_ids = {k for k, v in id_count.items() if v > 1}
    d = Doc()
    d.p("游戏配音录音脚本", 20, "黑体", True, center=True, after=2)
    d.p(f"台词表：{model['src']}　｜　{total['roles']} 个角色　／　{total['count']} 条"
        f"　／　约 {dur_text(total['seconds'])}　｜　本机生成，不联网、不上传",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、录音前须知")
    for t in [
        "1. 按角色分节，一个角色一次录完；节内顺序是 战斗 → UI → 剧情 → 系统提示，和游戏里的触发顺序接近。",
        "2. 每条都标了情绪、语速和预计秒数；秒数按中文 4.5–5.5 字/秒估，录出来差 20% 以内算正常。",
        "3. 台词里的「……」是停顿，不要读成「点点点」；数字按中文读法，HP、CD 这类缩写逐字母读。",
        "4. 标「否」的是不可变台词，不能改词；超长的先按备注里的建议拆句或压字。",
        "5. 文件名建议 角色_场景_ID.wav，方便程序回贴；同角色相邻的 ID 可以连着录，减少切音。",
        "6. 情绪列是给演员的提示，也是 TTS 的提示词；没标情绪的先补，不然会被读成平调。",
    ]:
        d.p(t, 10, after=3)
    d.hint("本脚本只整理台词和标注，不判断剧情好坏；台词本身要润色，转到 hopkit-script-murder（免费）。")

    d.h("二、角色分节")
    for agg in roles:
        role = agg["role"]
        d.p(f"{role}（{agg['count']} 条 ／ {agg['chars']} 字 ／ 约 {dur_text(agg['seconds'])}）",
            14, "黑体", True, before=12, after=3)
        scenes = "、".join(f"{k} {v}" for k, v in agg["scenes"].most_common())
        speeds = "、".join(f"{k} {v}" for k, v in agg["speeds"].most_common())
        d.p(f"角色设定：场景 {scenes}；情绪 {mix_text(agg['emotions'])}；语速 {speeds}。", 10, after=2)
        d.p(f"情绪提示：{voice_hint(agg)}", 10, after=2)

        notes = []
        mine = [it for it in issues if role in it["roles"]]
        for it in mine:
            if it["level"] in ("✘", "⚠"):
                notes.append(f"{it['level']} {it['kind']}：{it['msg']}。改法：{it['fix']}")
        n_fixed = sum(1 for e in agg["entries"] if e["changeable"] == "否")
        if n_fixed:
            notes.append(f"本角色有 {n_fixed} 条标了「不可变」，录之前先确认这些词不能再改。")
        if not notes:
            notes.append("没有发现需要先改的地方；按表逐条录即可。")
        d.p("注意事项：", 10, bold=True, after=2)
        for n in notes:
            d.p("· " + n, 9.5, after=2)

        rows = []
        for e in agg["entries"]:
            note = []
            li = length_issue(e)
            if li:
                _, kind, lim = li
                note.append(f"{kind}，压到 {lim} 字：" + shorten(e["text"], lim))
            if e["speed_note"]:
                note.append(e["speed_note"] + "，按中速")
            if not e["emotion"]:
                note.append("情绪未标注")
            if str(e["id"]).strip().upper() in dup_ids:
                note.append("ID 重复，先确认保留哪条")
            rows.append([e["id"], e["scene"], e["text"], e["emotion"] or "（未标注）",
                         e["speed"], f"{e['seconds']:.1f}", "；".join(note)])
        d.table(["ID", "场景", "台词", "情绪", "语速", "秒", "备注"], rows,
                [1.7, 1.8, 7.0, 1.7, 1.2, 1.2, 2.4], 8.5)
        d.hint("秒数是估算值，按该条的字数和语速算；备注里的「压到 N 字」是机压草稿，改词要人工定稿。")

    d.h("三、全场合计")
    rows = []
    for agg in roles:
        amount = agg.get("amount")
        rows.append([agg["role"], str(agg["count"]), str(agg["chars"]),
                     f"{agg['seconds']:.1f} 秒", pct(agg["share"]) if agg.get("share") is not None else "—",
                     fmt(amount, 2) if amount is not None else "—"])
    d.table(["角色", "条数", "字数", "预计时长", "时长占比", "金额（元）"], rows,
            [3.4, 2.2, 2.4, 3.0, 2.8, 3.4], 9)
    d.p(f"合计：{total['count']} 条，{total['chars']} 字，约 {dur_text(total['seconds'])}"
        + (f"；预算 {fmt(model['price_total'], 2)} 元（{model['price_label']}）。"
           if model.get("price") is not None else "；没给 --price，不算金额。"), 10.5, bold=True, after=4)

    if model.get("price") is not None:
        d.h("四、预算")
        rows = [[agg["role"], str(agg["count"]), str(agg["chars"]),
                 fmt(agg["amount"], 2), pct(agg["share"])] for agg in roles]
        d.table(["角色", "条数", "字数", "金额（元）", "占比"], rows, [3.4, 2.4, 2.8, 3.6, 2.6], 9)
        d.p(f"口径：{model['price_label']}，合计 {fmt(model['price_total'], 2)} 元。", 10, after=3)
        d.p(DISCLAIM, 9, color=(120, 120, 120))

    d.h("五、检查发现" if model.get("price") is not None else "四、检查发现")
    real = [it for it in issues if it["level"] in ("✘", "⚠")]
    if not real:
        d.p("没有发现要改的问题。")
    else:
        rows = [[it["level"], it["kind"], fmt_ids(it["ids"]) or "—",
                 "、".join(str(r) for r in it["rows"]) or "—", it["msg"], it["fix"]]
                for it in real]
        d.table(["级别", "类型", "台词 ID", "行号", "问题", "建议"], rows,
                [1.2, 2.6, 3.2, 2.0, 4.6, 4.6], 8.5)
    d.hint("完整的检查结果和逐条标记在《配音台词表.xlsx》的「问题清单」「台词总表」两页。")
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, model):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    entries, roles, issues, total = model["entries"], model["roles"], model["issues"], model["total"]
    level_fill = {"✘": "F8CBAD", "⚠": "FFE699", "·": "E7E6E6"}
    row_marks = {}
    for it in issues:
        for r in it["rows"]:
            row_marks.setdefault(r, []).append(it)

    wb = Workbook()
    ws = wb.active
    ws.title = "台词总表"
    ws["A1"] = f"游戏配音台词表（{total['roles']} 个角色 / {total['count']} 条）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"按 角色 → 场景 → 台词 ID 排；字数只算汉字/字母/数字，标点按 {PAUSE_SEC} 秒停顿；"
                f"总时长约 {dur_text(total['seconds'])}；本机生成，不联网")
    ws["A2"].font = Font(size=9, color="787878")
    head = ["序号", "台词 ID", "角色", "场景", "台词文本", "情绪", "语速", "是否可变",
            "字数", "预计秒数", "标记"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, e in enumerate(entries, 5):
        marks = row_marks.get(e["row"], [])
        kinds = []
        for it in marks:
            k = it["kind"]
            if k not in kinds:
                kinds.append(k)
        vals = [i - 4, e["id"], e["role"], e["scene"], e["text"],
                e["emotion"] or "（未标注）", e["speed"], e["changeable"],
                e["chars"], e["seconds"], "；".join(kinds)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 9:
                c.number_format = "0"
            elif j == 10:
                c.number_format = "0.0"
            if j == 5:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if any(it["level"] == "✘" for it in marks):
            ws.cell(i, 11).fill = PatternFill("solid", fgColor="F8CBAD")
            ws.cell(i, 11).font = Font(color="C00000", bold=True)
        elif marks:
            ws.cell(i, 11).fill = PatternFill("solid", fgColor="FFE699")
        if not e["emotion"]:
            ws.cell(i, 6).fill = PatternFill("solid", fgColor="FFE699")
    r = 5 + len(entries) + 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 2, f"{total['count']} 条 / {total['chars']} 字 / {total['seconds']:.1f} 秒")
    for j, w in enumerate([6, 10, 12, 10, 54, 12, 7, 9, 7, 9, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("按角色汇总")
    ws2["A1"] = "按角色汇总"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = "同角色的台词是连续的，可以一个角色一次录完"
    ws2["A2"].font = Font(size=9, color="787878")
    head2 = ["角色", "条数", "字数", "预计秒数", "时长占比", "场景分布", "情绪分布", "问题数"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, agg in enumerate(roles, 5):
        mine = sum(1 for it in issues if agg["role"] in it["roles"] and it["level"] in ("✘", "⚠"))
        vals = [agg["role"], agg["count"], agg["chars"], agg["seconds"],
                total["seconds"] and agg["seconds"] / total["seconds"] or 0,
                "、".join(f"{k} {v}" for k, v in agg["scenes"].most_common()),
                mix_text(agg["emotions"], 4), mine]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j == 4:
                c.number_format = "0.0"
            elif j == 5:
                c.number_format = "0.0%"
    r2 = 5 + len(roles)
    ws2.cell(r2, 1, "合计").font = Font(bold=True)
    ws2.cell(r2, 2, total["count"])
    ws2.cell(r2, 3, total["chars"])
    ws2.cell(r2, 4, total["seconds"]).number_format = "0.0"
    ws2.cell(r2, 5, 1 if total["seconds"] else 0).number_format = "0.0%"
    for j, w in enumerate([12, 8, 9, 11, 10, 30, 40, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A5"

    ws3 = wb.create_sheet("问题清单")
    ws3["A1"] = "问题清单"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = "✘ 先改（会导致返工/对不上）　⚠ 建议改　· 提示；改完再 pack 一次"
    ws3["A2"].font = Font(size=9, color="787878")
    head3 = ["序号", "级别", "类型", "台词 ID", "角色", "行号", "问题", "建议"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, it in enumerate(issues, 5):
        vals = [i - 4, it["level"], it["kind"], fmt_ids(it["ids"], 6) or "—",
                "、".join(it["roles"]) or "—",
                "、".join(str(r) for r in it["rows"]) or "—", it["msg"], it["fix"] or "—"]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws3.cell(i, 2).fill = PatternFill("solid", fgColor=level_fill.get(it["level"], "FFFFFF"))
        ws3.cell(i, 2).font = Font(bold=True)
    if not issues:
        ws3.cell(5, 1, "没有发现问题。")
    for j, w in enumerate([6, 6, 18, 20, 12, 14, 52, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A5"

    ws4 = wb.create_sheet("预算")
    ws4["A1"] = "预算测算"
    ws4["A1"].font = Font(bold=True, size=13)
    ws4["A2"] = ("单价是参数，不是行业报价：本技能不内置任何配音价格，只按你给的 --price 算。"
                 "含税、棚时、返音、角色难度、版权买断另算。")
    ws4["A2"].font = Font(size=9, color="787878")
    if model.get("price") is None:
        ws4["A4"] = "没给 --price，这里只列工作量；要金额加 --price 80 --per line（每条）或 --price 80 --per kchar（每千字）"
        ws4["A4"].font = Font(bold=True, color="C00000")
        head4 = ["角色", "条数", "字数", "预计秒数"]
        for j, h in enumerate(head4, 1):
            c = ws4.cell(6, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="E2EFDA")
            c.alignment = Alignment(horizontal="center")
        for i, agg in enumerate(roles, 7):
            for j, v in enumerate([agg["role"], agg["count"], agg["chars"], agg["seconds"]], 1):
                c = ws4.cell(i, j, v)
                if j == 4:
                    c.number_format = "0.0"
        r4 = 7 + len(roles)
        ws4.cell(r4, 1, "合计").font = Font(bold=True)
        ws4.cell(r4, 2, total["count"])
        ws4.cell(r4, 3, total["chars"])
        ws4.cell(r4, 4, total["seconds"]).number_format = "0.0"
        for j, w in enumerate([12, 8, 9, 11], 1):
            ws4.column_dimensions[get_column_letter(j)].width = w
    else:
        ws4["A4"] = f"口径：{model['price_label']}　｜　合计 {fmt(model['price_total'], 2)} 元"
        ws4["A4"].font = Font(bold=True)
        head4 = ["角色", "条数", "字数", "金额（元）", "占比"]
        for j, h in enumerate(head4, 1):
            c = ws4.cell(6, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="E2EFDA")
            c.alignment = Alignment(horizontal="center")
        for i, agg in enumerate(roles, 7):
            vals = [agg["role"], agg["count"], agg["chars"], agg["amount"], agg["share"]]
            for j, v in enumerate(vals, 1):
                c = ws4.cell(i, j, v)
                if j == 4:
                    c.number_format = "#,##0.00"
                elif j == 5:
                    c.number_format = "0.0%"
        r4 = 7 + len(roles)
        ws4.cell(r4, 1, "合计").font = Font(bold=True)
        ws4.cell(r4, 2, total["count"])
        ws4.cell(r4, 3, total["chars"])
        ws4.cell(r4, 4, model["price_total"]).number_format = "#,##0.00"
        ws4.cell(r4, 5, 1 if model["price_total"] else 0).number_format = "0.0%"
        for j, w in enumerate([12, 8, 9, 13, 9], 1):
            ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "A7"
    wb.save(str(out))


# ---------- 命令 ----------

def load_table(f):
    rows = read_rows(f)
    entries, meta = parse_rows(rows, f.name)
    return sort_entries(entries), meta


def cmd_pack(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    entries, meta = load_table(f)
    price = a.price
    per = norm_per(a.per) if price is not None else "line"
    if price is not None:
        validate_price(price)

    issues = build_issues(entries, meta)
    roles = aggregate(entries)
    total = totals_of(entries)
    price_total = 0.0
    for agg in roles:
        agg["amount"] = budget_amount(agg["count"], agg["chars"], price, per)
        if agg["amount"] is not None:
            price_total += agg["amount"]
    price_total = round(price_total, 2)
    for agg in roles:
        agg["share"] = (agg["amount"] / price_total) if (price_total and agg["amount"] is not None) else 0.0

    model = {"entries": entries, "roles": roles, "issues": issues, "total": total,
             "src": f.name, "price": price, "per": per, "price_total": price_total,
             "price_label": (f"按每条 {fmt(price, 2)} 元" if per == "line"
                             else f"按每千字 {fmt(price, 2)} 元") if price is not None else ""}

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    out_x = hk.new_path(out_dir / "配音台词表.xlsx")
    out_d = hk.new_path(out_dir / "录音脚本.docx")
    try:
        write_xlsx(out_x, model)
        write_docx(out_d, model)
    except ImportError as e:
        raise hk.UserError(f"缺依赖 {e.name}：运行 pip install -r requirements.txt")

    print("配音录音包（本机生成，不联网、不上传）\n")
    print(f"读入 {f.name}：{total['count']} 条台词 / {total['roles']} 个角色 / {total['chars']} 字")
    print(f"时长估算：快 {SPEEDS['快']} / 中 {SPEEDS['中']} / 慢 {SPEEDS['慢']} 字/秒，"
          f"每个标点加 {PAUSE_SEC} 秒停顿")
    print(f"预计总时长：{total['seconds']:.1f} 秒（约 {dur_text(total['seconds'])}）\n")

    widths = [12, 6, 8, 10, 9]
    head_row(["角色", "条数", "字数", "秒数", "占比"], widths)
    for agg in roles:
        share = agg["seconds"] / total["seconds"] if total["seconds"] else 0
        row_out([agg["role"], agg["count"], agg["chars"], f"{agg['seconds']:.1f}",
                 pct(share)], widths, [0, 1, 1, 1, 1])
    row_out(["合计", total["count"], total["chars"], f"{total['seconds']:.1f}",
             "100.0%" if total["seconds"] else "—"], widths, [0, 1, 1, 1, 1])

    bad = sum(1 for it in issues if it["level"] == "✘")
    warn = sum(1 for it in issues if it["level"] == "⚠")
    print(f"\n问题：✘ {bad} 处、⚠ {warn} 处" + ("（详见「问题清单」页）" if bad or warn else "，没有要改的"))

    if price is not None:
        print(f"\n预算（{model['price_label']}）：")
        for agg in roles:
            print(f"  {agg['role']}　{agg['count']} 条 / {agg['chars']} 字　→　"
                  f"{fmt(agg['amount'], 2)} 元（{pct(agg['share'])}）")
        print(f"  合计 {fmt(price_total, 2)} 元")
        print("  单价是你给的参数，不是行业报价；含税、棚时、返音、版权另算。")
    else:
        print("\n没给 --price，不算金额；要预算加 --price 80 --per line 或 --price 80 --per kchar。")

    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    print("\n下一步：直接合成配音 → hopkit-voiceover（要 Key，先报价）；配背景音乐 → hopkit-bgm。")
    return 0


def cmd_check(a):
    if not a.file:
        return selftest()
    f = hk.need_file(a.file, ".xlsx", ".csv")
    entries, meta = load_table(f)
    issues = build_issues(entries, meta)
    total = totals_of(entries)

    print(f"检查 {f.name}：{total['count']} 条台词，{total['roles']} 个角色\n")
    bad = warn = 0
    for it in issues:
        if it["level"] == "✘":
            bad += 1
        elif it["level"] == "⚠":
            warn += 1
        print(f"{it['level']} {it['kind']}：{it['msg']}")
        if it["fix"]:
            print(f"   改法：{it['fix']}")
    if not issues:
        print("  ✔ 没有发现问题。")

    roles = aggregate(entries)
    print(f"\n· 统计：{total['count']} 条，共 {total['chars']} 字，预计 {total['seconds']:.1f} 秒"
          f"（约 {dur_text(total['seconds'])}）；平均每条 {total['seconds'] / total['count']:.1f} 秒")
    print("· 分布：" + " / ".join(f"{r['role']} {r['count']} 条" for r in roles))
    longest = max(entries, key=lambda e: e["chars"])
    print(f"· 最长：{longest['id']} {longest['chars']} 字、{longest['seconds']:.1f} 秒（{longest['scene']}）")
    print("· 口径：字数只算汉字/字母/数字，标点按 "
          f"{PAUSE_SEC} 秒停顿；快 {SPEEDS['快']} / 中 {SPEEDS['中']} / 慢 {SPEEDS['慢']} 字/秒")

    if bad or warn:
        print(f"\n结论：{bad + warn} 处要改（✘ {bad} 处必须先改，⚠ {warn} 处建议改）。改完再 pack。")
    else:
        print("\n结论：可以 pack。")
    return 2 if bad else 0


def selftest():
    print("自检：时长、超长、断号、预算、排序")
    fails = 0

    def ok(cond, label):
        nonlocal fails
        if cond:
            print(f"  ✔ {label}")
        else:
            print(f"  ✘ {label}")
            fails += 1

    ch, pa = text_stats("你好，世界！")
    ok((ch, pa) == (4, 2), "字数与停顿：你好，世界！→ 4 字 2 停顿")
    ok(seconds_of("你好，世界！", "中") == 1.2, "中速 1.2 秒")
    ok(seconds_of("你好，世界！", "快") == 1.1, "快速 1.1 秒")
    ok(seconds_of("你好，世界！", "慢") == 1.3, "慢速 1.3 秒")
    ok(seconds_of("", "中") == 0.0, "空台词 0 秒")
    ok(abs(seconds_of("魔法的尽头是什么？", "中") - 1.8) < 1e-9, "8 字 1 个问号 → 1.8 秒")

    def fake(scene, n, changeable="是"):
        return {"scene": scene, "chars": n, "changeable": changeable, "text": "测" * n,
                "id": "T1", "row": 2, "role": "测试"}
    ok(length_issue(fake("UI", 21)) is not None, "UI 21 字 → 超长")
    ok(length_issue(fake("UI", 20)) is None, "UI 20 字 → 不报")
    ok(length_issue(fake("系统提示", 25)) is not None, "系统提示 25 字 → 超长")
    ok(length_issue(fake("战斗", 16)) is not None, "战斗 16 字 → 超长")
    ok(length_issue(fake("战斗", 15)) is None, "战斗 15 字 → 不报")
    ok(length_issue(fake("剧情", 61))[0] == "✘", "剧情 61 字 → ✘ 必须拆")
    ok(length_issue(fake("剧情", 60)) is None, "剧情 60 字 → 不报")

    g = find_gaps([{"id": "L001"}, {"id": "L003"}, {"id": "A-01"}, {"id": "A-03"}])
    ok([(x[0], x[1]) for x in g] == [("L", [2]), ("A-", [2])], "断号：L002、A-02 缺失")
    ok(g[1][4] == 2, "断号按原 ID 位数补零：A-02")
    ok(find_gaps([{"id": "L001"}, {"id": "L004"}])[0][4] == 3, "三位编号断号：L002、L003")
    g2 = find_gaps([{"id": "L001"}, {"id": "L001"}, {"id": "L002"}])
    ok(g2 == [], "重复 ID 不算断号")

    ok(budget_amount(3, 0, 12.5, "line") == 37.5, "按每条 12.5 × 3 = 37.50 元")
    ok(budget_amount(0, 1500, 90, "kchar") == 135.0, "按每千字 90 × 1.5 = 135.00 元")
    ok(budget_amount(1, 1, None, "line") is None, "没给价格不算金额")
    ok(norm_per("条") == "line" and norm_per("千字") == "kchar", "价格口径别名：条 / 千字")

    es = [{"role": "A", "scene": "剧情", "id": "A2", "row": 3},
          {"role": "A", "scene": "战斗", "id": "A1", "row": 2},
          {"role": "A", "scene": "剧情", "id": "A1", "row": 4},
          {"role": "B", "scene": "剧情", "id": "B2", "row": 5}]
    s = sort_entries(es)
    ok([e["id"] for e in s] == ["A1", "A1", "A2", "B2"] and s[0]["scene"] == "战斗",
       "排序：角色 → 战斗/UI/剧情/系统提示 → ID，重复 ID 按原行序")
    ok(id_key("L2") == id_key("L002"), "ID 自然排序：L2 与 L002 同位")

    ok(norm_scene("UI 语音") == ("UI", True), "场景别名：UI 语音 → UI")
    ok(norm_scene("系统提示") == ("系统提示", True), "场景：系统提示 不被「提示」抢走")

    if fails:
        print(f"\n结论：{fails} 项不对，先别用。")
        return 2
    print("\n结论：全部通过，可以 pack。")
    return 0


SAMPLE = [
    # (ID, 角色, 场景, 台词, 情绪, 语速, 是否可变)
    ("L001", "艾琳", "战斗", "霜火听我号令！", "坚定", "快", "是"),
    ("L002", "艾琳", "战斗", "别靠太近，我的法术会伤到你。", "急促", "中", "是"),
    ("L003", "艾琳", "战斗", "护盾撑不住了，往后撤！", "焦急", "快", "是"),
    ("L004", "艾琳", "战斗", "这一击，替我师父还你。", "愤怒", "中", "是"),
    ("L005", "艾琳", "战斗", "冰墙起！拦住他们！", "坚定", "快", "是"),
    ("L006", "艾琳", "战斗", "我还能撑住，你先走。", "疲惫", "慢", "是"),
    ("L007", "艾琳", "剧情", "你终于来了，我等了很久。", "温柔", "慢", "是"),
    ("L008", "艾琳", "剧情", "这座塔里的每一块石头，我都认得。", "平静", "中", "是"),
    ("L009", "艾琳", "剧情", "师父走的那天，也是这样的雪。", "悲伤", "慢", "是"),
    ("L010", "艾琳", "剧情", "别用那种眼神看我，我没事。", "逞强", "中", "是"),
    ("L011", "艾琳", "剧情", "如果有一天我不在了，替我看看北边的海。", "平静", "慢", "否"),
    ("L012", "艾琳", "剧情", "你相信命运吗？", "平静", "中", "是"),
    ("L012", "艾琳", "剧情", "命运这东西，我早就不信了。", "嘲讽", "中", "是"),
    ("L013", "艾琳", "剧情", "把手给我，这里太冷了。", "温柔", "慢", "是"),
    ("L014", "艾琳", "剧情", "谢谢你，真的。", "温柔", "慢", "是"),
    ("L015", "艾琳", "战斗", "魔力见底了……还能再放一次。", "疲惫", "慢", "是"),
    ("L016", "艾琳", "剧情", "记住，火不是用来烧人的。", "严肃", "中", "是"),

    ("L017", "铁牙", "战斗", "吼——谁敢上来！", "愤怒", "快", "是"),
    ("L018", "铁牙", "战斗", "就这点力气？再来！", "嘲讽", "快", "是"),
    ("L019", "铁牙", "战斗", "盾墙顶住，别退！", "坚定", "快", "是"),
    ("L020", "铁牙", "战斗", "疼？这点伤算什么。", "逞强", "中", "是"),
    ("L021", "铁牙", "战斗", "掩护我，我要冲了！", "急促", "快", "是"),
    ("L022", "铁牙", "战斗", "斧头都砍卷了……", "疲惫", "慢", "是"),
    ("L023", "铁牙", "剧情", "小丫头，别一个人往前冲。", "关切", "中", "是"),
    ("L024", "铁牙", "剧情", "我这条命是捡回来的，不金贵。", "平静", "慢", "是"),
    ("L025", "铁牙", "剧情", "当年在矿里，我答应过带他们出来。", "沉重", "慢", "是"),
    ("L026", "铁牙", "剧情", "酒呢？打完这仗得喝一杯。", "兴奋", "中", "是"),
    ("L027", "铁牙", "剧情", "你说什么？大声点，我耳朵不好。", "", "中", "是"),
    ("L028", "铁牙", "剧情", "走吧，天快黑了。", "平静", "中", "是"),
    ("L029", "铁牙", "战斗", "站到我身后！", "坚定", "快", "是"),
    ("L030", "铁牙", "剧情", "别叫我英雄，我只是没跑。", "苦涩", "慢", "是"),

    ("L031", "塔灵", "UI", "欢迎回来，指挥官。", "平静", "中", "是"),
    ("L032", "塔灵", "UI", "背包已满，请先整理。", "提醒", "中", "是"),
    ("L033", "塔灵", "UI", "检测到新的区域开放，请前往地图界面查看任务详情并领取奖励", "提醒", "中", "是"),
    ("L034", "塔灵", "系统提示", "存档成功。", "平静", "中", "是"),
    ("L035", "塔灵", "系统提示", "连接中断，正在重试。", "提醒", "中", "是"),
    ("L036", "塔灵", "UI", "今日任务已完成 3 项。", "平静", "中", "是"),
    ("L037", "塔灵", "系统提示", "战力不足，建议提升装备后再挑战。", "提醒", "慢", "是"),
    ("L038", "塔灵", "剧情", "我的声音，是这座塔最后的记忆。", "悲伤", "慢", "否"),

    ("L039", "凯", "剧情", "嘘——别出声。", "紧张", "慢", "是"),
    ("L040", "凯", "剧情", "门后有两个人，交给我。", "冷静", "中", "是"),
    ("L041", "凯", "剧情", "我从不欠人情，这次也一样。", "冷淡", "中", "是"),
    ("L042", "凯", "战斗", "背后交给你了！", "急促", "快", "是"),
    ("L043", "凯", "战斗", "太慢了。", "嘲讽", "中", "是"),
    ("L044", "凯", "剧情", "如果我没回来，把这封信烧了。", "平静", "慢", "否"),
    ("L045", "凯", "剧情", "别跟着我，我走的路不适合你。", "冷淡", "中", "是"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "台词示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "台词表"
    ws["A1"] = "示例：游戏台词表（46 条，4 个角色；数字和台词都是编的，只用来试 check / pack）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["台词 ID", "角色", "场景", "台词文本", "情绪", "语速", "是否可变"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.alignment = Alignment(wrap_text=True)
    for j, w in enumerate([10, 10, 10, 52, 10, 7, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "台词 ID：同一项目里唯一；一句拆两条用 -a / -b 后缀。断号会让配音和程序对不上。",
        "角色：说话的角色名；同一个角色的台词 pack 时会排在一起。",
        "场景：战斗 / UI / 剧情 / 系统提示（也认 界面、按钮、播报、对白 等别名）。",
        "台词文本：要念的字；标点算停顿，不按字数算。",
        "情绪：平静、温柔、急促、愤怒、嘲讽、悲伤…；空着会被 TTS 读成平调。",
        "语速：快 / 中 / 慢；空着按中速。",
        "是否可变：是 / 否；标「否」的超长台词不能改词，只能拆句。",
        "表头写「台词 ID」「角色」「场景」「台词文本」「情绪」「语速」「是否可变」就能认出来，括号里的单位会忽略。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))
    print(f"已存：{out}")
    print("46 条、4 个角色，故意留了 3 处问题：")
    print("  · L012 出现两次，两条文本不一样（ID 重复）")
    print("  · L033 是 UI 台词，27 字，超过 20 字")
    print("  · L027 的情绪是空的")
    print("\n接着跑：check 台词示例.xlsx　和　pack 台词示例.xlsx --price 80 --per line")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读台词表、能写配音台词 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写录音脚本 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("时长口径：快 5.5 / 中 5.0 / 慢 4.5 字/秒，标点各加 0.2 秒停顿")
    print("这个技能在本机运行：不联网、不用 Key、不上传台词，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="gv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("pack", help="出配音台词表和录音脚本（主命令）")
    c.add_argument("file", help="台词表（.xlsx 或 .csv）")
    c.add_argument("--price", type=float, help="配音单价（必须自己给，技能不内置行业报价）")
    c.add_argument("--per", default="line", help="单价口径：line 每条（默认）/ kchar 每千字")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="检查台词表（✘ 必须先改 / ⚠ 建议改 / · 提示）")
    c.add_argument("file", nargs="?", help="台词表（.xlsx 或 .csv）；不给就跑内置自检")

    c = s.add_parser("sample", help="造一份 46 条的台词示例表")
    c.add_argument("--out", help="示例表存到哪（默认当前目录的 台词示例.xlsx）")

    return hk.run(p, {"pack": cmd_pack, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
