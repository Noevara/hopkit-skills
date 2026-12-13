"""内容质量审计：读文稿统计（篇名、字数、段落数、最长段落字数、平均句长、被动句数、
连接词数、重复句数、标题、开头句、结尾句），算可读性分、被动句比例、连接词密度、
重复句比例，查句长过长、段落过长、被动句过多、标题过长过短、开头太弱、结尾为空、
字数为 0、重复句多，按篇打 0–100 分并分档。
出质量审计表、问题明细、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("内容质量审计只按表里的统计数算：字数、句数、被动句、重复句都是表里填的，"
            "填错了分就偏；分数是改稿的参考，不是编辑意见，发不发还是人说了算。")

TITLE_MIN, TITLE_MAX = 6, 30         # 标题几个字算合格
SENT_MAX, SENT_BAD = 60, 80          # 平均句长超过 60 提醒、超过 80 报错
PARA_MAX, PARA_BAD = 300, 500        # 最长段落超过 300 提醒、超过 500 报错
PASSIVE_WARN, PASSIVE_BAD = Decimal("0.20"), Decimal("0.35")
REPEAT_WARN, REPEAT_BAD = Decimal("0.10"), Decimal("0.25")
OPEN_MIN = 10                        # 开头句少于几个字算太弱

GRADES = [("优秀", Decimal("85")), ("良好", Decimal("70")), ("合格", Decimal("60")),
          ("待改", Decimal("40")), ("问题多", Decimal("-1"))]

# ---------- 表头 ----------

ART_ALIASES = {
    "doc": ("篇名", "文章名", "文章", "文稿", "稿件", "文件名", "作品名", "章节名", "名称", "篇目"),
    "headline": ("标题", "小标题", "主标题", "题名", "文章标题"),
    "words": ("字数", "总字数", "字符数", "篇幅", "正文字数", "全文字数"),
    "paras": ("段落数", "段落", "段数", "自然段", "段落个数"),
    "maxpara": ("最长段落字数", "最长段落", "最长段字数", "单段最长", "最长段", "段落最长字数"),
    "sentlen": ("平均句长", "句子长度", "平均句字数", "句长", "平均句子长度", "平均每句字数"),
    "passive": ("被动句数", "被动句", "被动句个数", "被字句数"),
    "conj": ("连接词数", "连接词", "连接词个数", "关联词数", "关联词"),
    "dup": ("重复句数", "重复句", "重复句子数", "重复句个数"),
    "open": ("开头句", "首句", "开篇句", "第一句", "开头"),
    "close": ("结尾句", "末句", "结句", "最后一句", "结尾"),
}
ART_ORDER = ["doc", "headline", "words", "paras", "maxpara", "sentlen",
             "passive", "conj", "dup", "open", "close"]
ART_NAME = {"doc": "篇名", "headline": "标题", "words": "字数", "paras": "段落数",
            "maxpara": "最长段落字数", "sentlen": "平均句长", "passive": "被动句数",
            "conj": "连接词数", "dup": "重复句数", "open": "开头句", "close": "结尾句"}

LV_ORDER = {"✘": 0, "⚠": 1, "·": 2}
CAT_LABEL = {
    "sent": "句长过长",
    "para": "段落过长",
    "passive": "被动句过多",
    "title": "标题过长过短",
    "open": "开头弱",
    "close": "结尾空",
    "zero": "字数为 0 / 字数认不出",
    "repeat": "重复句多",
    "conj": "连接词（顺带看看）",
    "other": "别的",
}
CHECK_CATS = ["sent", "para", "passive", "title", "open", "close", "zero", "repeat", "conj", "other"]


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_art(cols):
    if "doc" not in cols or "words" not in cols:
        return -1
    return (len(cols) + (2 if "sentlen" in cols else 0) + (2 if "maxpara" in cols else 0)
            + (2 if "headline" in cols else 0))


def find_art_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ART_ALIASES, ART_ORDER)
        sc = score_art(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 单元格、数字 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    return str(v).replace("　", " ").strip()


NUM_CLEAN = re.compile(r"[,，\s字个篇条%％]")


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = NUM_CLEAN.sub("", str(v))
    if not s:
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def to_int(v):
    d = to_dec(v)
    if d is None:
        return None
    return int(d.quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def pct(x):
    return f"{float(x) * 100:.1f}%"


def short(s, n=18):
    s = str(s or "")
    return s if len(s) <= n else s[:n] + "…"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if all(sval(c) == "" for c in r):
            continue

        def g(role):
            j = cols.get(role)
            return r[j] if (j is not None and j < len(r)) else None

        doc = sval(g("doc")) or f"第 {i + 1} 行"
        words_raw, sent_raw = g("words"), g("sentlen")
        out.append({
            "row": i + 1,
            "doc": doc,
            "words": to_dec(words_raw),
            "paras": to_int(g("paras")),
            "maxpara": to_dec(g("maxpara")),
            "sentlen": to_dec(sent_raw),
            "passive": to_int(g("passive")),
            "conj": to_int(g("conj")),
            "dup": to_int(g("dup")),
            "headline": sval(g("headline")),
            "open": sval(g("open")),
            "close": sval(g("close")),
            "words_raw": sval(words_raw),
            "sent_raw": sval(sent_raw),
        })
    return out


# ---------- 计算 ----------

def grade(score):
    for name, lo in GRADES:
        if score >= lo:
            return name
    return "问题多"


def has_hook(text):
    t = str(text or "")
    return bool(re.search(r"\d", t)) or ("？" in t) or ("?" in t)


def metrics(a):
    """单篇的分项：句数、比例、可读性、结构分、表达分、总分"""
    words = a["words"] if a["words"] is not None else Decimal(0)
    if words < 0:
        words = Decimal(0)
    sentlen = a["sentlen"] if a["sentlen"] is not None else Decimal(0)
    maxpara = a["maxpara"] if a["maxpara"] is not None else Decimal(0)
    paras = a["paras"] if a["paras"] is not None else 0
    passive = Decimal(a["passive"] or 0)
    conj = Decimal(a["conj"] or 0)
    rep = Decimal(a["dup"] or 0)

    n_sent = None
    if words > 0 and sentlen > 0:
        n_sent = int((words / sentlen).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        if n_sent < 1:
            n_sent = 1

    # 可读性 = 100 − 句长扣分 − 段落扣分 − 被动句扣分（最低 0）
    d_sent = Decimal(0)
    if sentlen > SENT_MAX:
        d_sent = (sentlen - SENT_MAX) * 5 / 10          # 每超 10 字扣 5 分
    d_para = Decimal(0)
    if maxpara > PARA_MAX:
        d_para = (maxpara - PARA_MAX) * 5 / 100         # 每超 100 字扣 5 分
    passive_ratio = (passive / n_sent) if n_sent else None
    d_pass = Decimal(10) if (passive_ratio is not None and passive_ratio > PASSIVE_WARN) else Decimal(0)
    readability = Decimal(100) - d_sent - d_para - d_pass
    if readability < 0:
        readability = Decimal(0)

    rep_ratio = (rep / n_sent) if n_sent else None
    conj_density = (conj / words) if words > 0 else None            # 连接词 ÷ 字数；×100 就是每百字几个

    # 结构分（0–25）：标题 10 + 开头 8 + 结尾 7
    tl = len(a["headline"].strip())
    if tl == 0:
        s_title, title_ok = 0, False
    elif TITLE_MIN <= tl <= TITLE_MAX:
        s_title, title_ok = 10, True
    else:
        s_title, title_ok = 5, False
    ol = len(a["open"].strip())
    if ol == 0:
        s_open, open_lv = 0, "none"
    elif ol < OPEN_MIN:
        s_open, open_lv = 3, "short"
    elif has_hook(a["open"]):
        s_open, open_lv = 8, "ok"
    else:
        s_open, open_lv = 5, "flat"
    s_close = 7 if a["close"].strip() else 0
    struct = Decimal(s_title + s_open + s_close)

    # 表达分（0–25）：重复句 15 + 连接词 10
    if rep_ratio is None:
        s_rep = 0
    elif rep_ratio <= Decimal("0.05"):
        s_rep = 15
    elif rep_ratio <= Decimal("0.10"):
        s_rep = 12
    elif rep_ratio <= Decimal("0.20"):
        s_rep = 7
    else:
        s_rep = 0
    if conj_density is None or words == 0:
        s_conj = 0
    elif Decimal("0.005") <= conj_density <= Decimal("0.02"):
        s_conj = 10
    elif Decimal("0.003") <= conj_density <= Decimal("0.03"):
        s_conj = 7
    elif conj_density > 0:
        s_conj = 4
    else:
        s_conj = 0
    expr = Decimal(s_rep + s_conj)

    if words == 0:
        score = Decimal(0)
        readability = Decimal(0)
    else:
        score = readability * Decimal("0.5") + struct + expr
    score = q1(score)

    return {
        "words_missing": a["words"] is None,
        "words": words, "paras": paras, "maxpara": maxpara, "sentlen": sentlen,
        "passive": int(passive), "conj": int(conj), "dup": int(rep),
        "n_sent": n_sent, "passive_ratio": passive_ratio, "rep_ratio": rep_ratio,
        "conj_density": conj_density,
        "d_sent": d_sent, "d_para": d_para, "d_pass": d_pass,
        "readability": readability, "struct": struct, "expr": expr,
        "s_title": s_title, "s_open": s_open, "s_close": s_close,
        "s_rep": s_rep, "s_conj": s_conj, "title_ok": title_ok,
        "title_len": tl, "open_len": ol, "open_lv": open_lv,
        "score": score, "grade": grade(score),
    }


def analyze(articles):
    problems = []

    def add(lv, cat, row, doc, what, fix):
        problems.append({"lv": lv, "cat": cat, "row": row, "doc": doc,
                         "what": what, "fix": fix})

    rows = []
    for a in articles:
        m = metrics(a)
        a.update(m)
        rows.append(a)
        doc = a["doc"]
        row = a["row"]
        words = m["words"]

        if m["words_missing"]:
            add("✘", "zero", row, doc,
                "字数空着或者认不出" + (f"（原值「{short(a['words_raw'])}」）" if a["words_raw"] else "")
                + "，可读性算不出来，这篇按 0 分处理",
                "填数字，可以带千分位（1,200）或「字」（1200 字），别写「约一千二百」")
        elif words == 0:
            add("✘", "zero", row, doc, "字数为 0，可读性算不出来，这篇直接按 0 分处理",
                "补上字数和各项统计；空稿别丢进统计表，会拉低平均分")
        if m["words_missing"] or (words > 0 and m["sentlen"] == 0):
            add("·", "other", row, doc, "字数或平均句长没填，句数、被动句比例算不出来",
                "补上字数和平均句长；句数 ≈ 字数 ÷ 平均句长")

        if m["title_len"] == 0:
            add("✘", "title", row, doc, "标题空着", "补一个 6–30 字的标题，把主题说清楚")
        elif m["title_len"] > TITLE_MAX:
            add("⚠", "title", row, doc, f"标题 {m['title_len']} 字，超过 {TITLE_MAX} 字，读起来喘不上气",
                "砍到 30 字以内：留主谓宾，去掉「关于……的……的研究报告」这种套话")
        elif m["title_len"] < TITLE_MIN:
            add("⚠", "title", row, doc, f"标题只有 {m['title_len']} 字，太短，看不出写的是什么",
                "补到 6 字以上，把对象和结论写进去")

        if m["open_lv"] == "none":
            add("✘", "open", row, doc, "开头句空着", "补一句开头：先给结论或者抛一个问题")
        elif m["open_lv"] == "short":
            add("⚠", "open", row, doc, f"开头句只有 {m['open_len']} 字，太弱，读者容易划走",
                "开头写到 10 字以上，第一句就把读者拽住")
        elif m["open_lv"] == "flat":
            add("⚠", "open", row, doc, "开头句没有疑问也没有数字，钩子不够",
                "在开头塞一个数字（多少人、多少钱、多少天）或者一个问句，提示增强")

        if not a["close"].strip():
            add("⚠", "close", row, doc, "结尾句空着，文章没落地",
                "补一句收尾：下一步做什么，或者一句话结论")

        if m["rep_ratio"] is not None:
            if m["rep_ratio"] > REPEAT_BAD:
                add("✘", "repeat", row, doc,
                    f"重复句 {m['dup']} 句、占 {pct(m['rep_ratio'])}，超过 {pct(REPEAT_BAD)}，"
                    "读起来像绕圈子",
                    "把重复的句子删掉或者合并；同一句话别换几个说法反复讲")
            elif m["rep_ratio"] > REPEAT_WARN:
                add("⚠", "repeat", row, doc,
                    f"重复句 {m['dup']} 句、占 {pct(m['rep_ratio'])}，超过 {pct(REPEAT_WARN)}",
                    "看看是不是同一个意思写了两遍，删掉一半")

        if m["sentlen"] > SENT_BAD:
            add("✘", "sent", row, doc,
                f"平均句长 {float(m['sentlen']):.0f} 字，超过 {SENT_BAD} 字，一句话看完要喘口气",
                "长句拆成两三句；一句只讲一件事，主语别隔太远")
        elif m["sentlen"] > SENT_MAX:
            add("⚠", "sent", row, doc,
                f"平均句长 {float(m['sentlen']):.0f} 字，超过 {SENT_MAX} 字",
                "把「的」「和」「并且」堆起来的长句拆开")

        if m["maxpara"] > PARA_BAD:
            add("✘", "para", row, doc,
                f"最长段落 {float(m['maxpara']):.0f} 字，超过 {PARA_BAD} 字，手机上是一整屏字",
                "按意思拆成三四段，每段一个要点")
        elif m["maxpara"] > PARA_MAX:
            add("⚠", "para", row, doc,
                f"最长段落 {float(m['maxpara']):.0f} 字，超过 {PARA_MAX} 字",
                "拆段；段落之间的空行是免费的阅读节奏")

        if m["passive_ratio"] is not None:
            if m["passive_ratio"] > PASSIVE_BAD:
                add("✘", "passive", row, doc,
                    f"被动句 {m['passive']} 句、占 {pct(m['passive_ratio'])}，超过 {pct(PASSIVE_BAD)}，"
                    "读起来像公文",
                    "把「被……所」「予以」「加以」改成主动句：谁做了什么")
            elif m["passive_ratio"] > PASSIVE_WARN:
                add("⚠", "passive", row, doc,
                    f"被动句 {m['passive']} 句、占 {pct(m['passive_ratio'])}，超过 {pct(PASSIVE_WARN)}",
                    "能改成主动的就改，改完句子短一半")

        if m["conj_density"] is not None and m["words"] >= 300 and m["conj_density"] < Decimal("0.003"):
            add("·", "conj", row, doc,
                f"连接词密度 {float(m['conj_density']):.4f}（每百字 {float(m['conj_density']) * 100:.2f} 个），"
                "句子之间有点跳",
                "该用「所以」「但是」「另外」的地方补一点，别硬堆")

    problems.sort(key=lambda p: (LV_ORDER[p["lv"]], p["row"]))

    by_grade = {}
    for name, _ in GRADES:
        by_grade[name] = [r for r in rows if r["grade"] == name]
    scores = [r["score"] for r in rows]
    total_words = sum((r["words"] for r in rows), Decimal(0))
    by_cat = {}
    for p in problems:
        d = by_cat.setdefault(p["cat"], {"n": 0, "rows": set()})
        d["n"] += 1
        d["rows"].add(p["row"])

    return {
        "rows": rows, "problems": problems, "by_grade": by_grade, "by_cat": by_cat,
        "n": len(rows), "total_words": total_words,
        "avg_score": q1(sum(scores, Decimal(0)) / len(scores)) if scores else Decimal(0),
        "max_score": max(scores) if scores else Decimal(0),
        "min_score": min(scores) if scores else Decimal(0),
        "max_row": max(rows, key=lambda r: r["score"]) if rows else None,
        "min_row": min(rows, key=lambda r: r["score"]) if rows else None,
        "level": {lv: sum(1 for p in problems if p["lv"] == lv) for lv in ("✘", "⚠", "·")},
    }


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


def n2(x):
    return f"{Decimal(x):.0f}" if x is not None else "—"


def p1(x):
    return f"{Decimal(x):.1f}" if x is not None else "—"


# ---------- Excel ----------

def _head(ws, row, head, fill, box, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


GRADE_FILL = {"优秀": "E2EFDA", "良好": "DDEBF7", "合格": "FFF2CC", "待改": "FFEB9C", "问题多": "FFC7CE"}


def build_audit_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "逐篇得分"
    head = ["序号", "篇名", "字数", "段落数", "句数", "平均句长", "可读性", "句长扣分",
            "段落扣分", "被动句扣分", "被动句比例", "连接词密度", "重复句比例",
            "结构分", "表达分", "得分", "分档", "问题数"]
    ws.append([f"内容质量审计（{res['n']} 篇，平均 {p1(res['avg_score'])} 分）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    for i, r in enumerate(res["rows"], 4):
        mine = [p for p in res["problems"] if p["row"] == r["row"]]
        ws.append([
            i - 3, r["doc"],
            float(r["words"]) if not r.get("words_missing") else "—", r["paras"] or 0,
            r["n_sent"] if r["n_sent"] is not None else "—",
            float(r["sentlen"]) if r["sentlen"] else "—",
            float(q1(r["readability"])), float(q1(r["d_sent"])), float(q1(r["d_para"])),
            float(q1(r["d_pass"])),
            float(q1(r["passive_ratio"] * 100)) / 100 if r["passive_ratio"] is not None else "—",
            float(r["conj_density"].quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))
            if r["conj_density"] is not None else "—",
            float(q1(r["rep_ratio"] * 100)) / 100 if r["rep_ratio"] is not None else "—",
            int(r["struct"]), int(r["expr"]), float(r["score"]), r["grade"], len(mine)])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in (7, 8, 9, 10, 14, 15, 16):
            ws.cell(i, j).number_format = "0.0"
        for j in (11, 13):
            ws.cell(i, j).number_format = "0.0%"
        ws.cell(i, 12).number_format = "0.0000"
        ws.cell(i, 17).fill = PatternFill("solid", fgColor=GRADE_FILL[r["grade"]])
        if r["score"] < Decimal("40"):
            ws.cell(i, 16).fill = PatternFill("solid", fgColor="FFC7CE")
    for j, w in enumerate([6, 22, 10, 8, 7, 10, 9, 9, 9, 10, 11, 11, 11, 8, 8, 8, 8, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("分项说明")
    head2 = ["指标", "算式", "说明"]
    _head(ws2, 1, head2, head_fill, box, center)
    lines = [
        ("可读性", "100 − 句长扣分 − 段落扣分 − 被动句扣分", "最低 0 分，越高越好读"),
        ("句长扣分", "(平均句长 − 60) ÷ 10 × 5", "平均句长超过 60 字才开始扣，每超 10 字扣 5 分"),
        ("段落扣分", "(最长段落字数 − 300) ÷ 100 × 5", "最长段落超过 300 字才开始扣，每超 100 字扣 5 分"),
        ("被动句扣分", "被动句比例 > 20% 扣 10", "被动句比例 = 被动句数 ÷ 句数，扣一次 10 分，不叠加"),
        ("句数", "字数 ÷ 平均句长，四舍五入", "表里没填句数，用这个估算"),
        ("被动句比例", "被动句数 ÷ 句数", "超过 20% 提醒，超过 35% 报错"),
        ("连接词密度", "连接词数 ÷ 字数", "× 100 就是每百字几个；0.005–0.02（每百字 0.5–2 个）算正常"),
        ("重复句比例", "重复句数 ÷ 句数", "超过 10% 提醒，超过 25% 报错"),
        ("结构分", "标题 10 + 开头 8 + 结尾 7", "标题 6–30 字满分、超范围 5 分、空 0 分；"
                                          "开头有数字或问句 8 分、平淡 5 分、太短 3 分、空 0 分；结尾非空 7 分"),
        ("表达分", "重复句 15 + 连接词 10", "重复句比例 ≤5% 15 分、≤10% 12 分、≤20% 7 分、再高 0 分；"
                                        "连接词密度 0.005–0.02（每百字 0.5–2 个）给 10 分"),
        ("得分", "可读性 × 0.5 + 结构分 + 表达分", "满分 100；字数为 0 直接 0 分"),
        ("分档", "优秀 ≥85、良好 ≥70、合格 ≥60、待改 ≥40、问题多 <40", "按四舍五入到 0.1 后的得分判"),
    ]
    for i, (a, b, c) in enumerate(lines, 2):
        ws2.append([a, b, c])
        for j in (1, 2, 3):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([12, 44, 70], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("口径说明")
    txt = [
        "一、这份表怎么来的",
        "    数据来源：" + meta["src"],
        "    所有指标都来自「文稿统计」表里填的数，技能不读原文、不数字、不调模型。",
        "    字数、句长、被动句、连接词、重复句怎么统计的，取决于你用的统计工具，口径要一致才能横比。",
        "",
        "二、怎么用这张表",
        "    1. 先看「分档」和「得分」：优秀 85 以上可以直接发，待改 40–60 要动结构，问题多 40 以下基本重写。",
        "    2. 再看扣在哪：可读性低多半是句太长或段落太长，结构分低多半是标题、开头、结尾没弄好。",
        "    3. 同一批稿子横比才有意义，单篇 90 分不代表读者爱看。",
        "",
        "三、这个技能不做什么",
        "    不判断事实对不对、不查重、不评观点价值、不给选题建议；分数低不等于稿子差，只是不好读。",
        "    不读原文，所以改稿意见都指向统计数（句长、段落、被动句、重复句），具体改哪儿还要自己看稿。",
    ]
    for i, t in enumerate(txt, 1):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))


def build_issues_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "问题明细"
    head = ["级别", "行号", "篇名", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"], p["doc"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 22, 52, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("统计")
    head2 = ["问题类型", "条数", "涉及篇数"]
    _head(ws2, 1, head2, head_fill, box, center)
    r = 2
    for cat in CHECK_CATS:
        d = res["by_cat"].get(cat)
        if not d:
            continue
        ws2.cell(r, 1, CAT_LABEL[cat]).border = box
        ws2.cell(r, 2, d["n"]).border = box
        ws2.cell(r, 3, len(d["rows"])).border = box
        r += 1
    ws2.cell(r, 1, "级别小计").font = Font(bold=True)
    for lv, k in (("✘", r), ("⚠", r + 1), ("·", r + 2)):
        ws2.cell(k, 1, f"{lv} 条数").border = box
        ws2.cell(k, 2, res["level"][lv]).border = box
        ws2.cell(k, 3, "").border = box
    ws2.cell(r + 3, 1, "合计").font = Font(bold=True)
    ws2.cell(r + 3, 2, len(res["problems"])).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 26
    ws2.column_dimensions["B"].width = 10
    ws2.column_dimensions["C"].width = 10

    wb.save(str(out))


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    head = ["项目", "数值", "说明"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    rows = [
        ("篇数", res["n"], "统计表里的文章数"),
        ("总字数", f"{res['total_words']:,}", "各篇字数相加"),
        ("平均字数", f"{q1(res['total_words'] / res['n']):,}" if res["n"] else "—", "总字数 ÷ 篇数"),
        ("平均分", p1(res["avg_score"]), "各篇得分的平均"),
        ("最高分", f"{p1(res['max_score'])}（{res['max_row']['doc'] if res['max_row'] else '—'}）", "最好的一篇"),
        ("最低分", f"{p1(res['min_score'])}（{res['min_row']['doc'] if res['min_row'] else '—'}）", "最差的一篇"),
        ("问题条数", len(res["problems"]),
         f"✘ {res['level']['✘']} 条、⚠ {res['level']['⚠']} 条、· {res['level']['·']} 条"),
        ("优秀", len(res["by_grade"]["优秀"]), "≥ 85 分"),
        ("良好", len(res["by_grade"]["良好"]), "70–85 分"),
        ("合格", len(res["by_grade"]["合格"]), "60–70 分"),
        ("待改", len(res["by_grade"]["待改"]), "40–60 分"),
        ("问题多", len(res["by_grade"]["问题多"]), "< 40 分"),
    ]
    for i, (a, b, c) in enumerate(rows, 2):
        ws.append([a, b, c])
        for j in (1, 2, 3):
            ws.cell(i, j).border = box
    for j, w in enumerate([14, 24, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按分档")
    head2 = ["分档", "篇数", "占比", "篇名"]
    _head(ws2, 1, head2, head_fill, box, center)
    for i, (name, _) in enumerate(GRADES, 2):
        mine = res["by_grade"][name]
        ws2.append([name, len(mine),
                    float(q1(Decimal(len(mine)) * 100 / res["n"])) / 100 if res["n"] else 0,
                    "、".join(r["doc"] for r in mine) or "—"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(i, 3).number_format = "0.0%"
        ws2.cell(i, 1).fill = PatternFill("solid", fgColor=GRADE_FILL[name])
    for j, w in enumerate([10, 8, 9, 70], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按问题类型")
    head3 = ["问题类型", "条数", "涉及篇数", "涉及篇名"]
    _head(ws3, 1, head3, head_fill, box, center)
    r = 2
    for cat in CHECK_CATS:
        d = res["by_cat"].get(cat)
        if not d:
            continue
        docs = [x["doc"] for x in res["rows"] if x["row"] in d["rows"]]
        ws3.cell(r, 1, CAT_LABEL[cat]).border = box
        ws3.cell(r, 2, d["n"]).border = box
        ws3.cell(r, 3, len(d["rows"])).border = box
        ws3.cell(r, 4, "、".join(docs)).border = box
        ws3.cell(r, 4).alignment = Alignment(vertical="top", wrap_text=True)
        r += 1
    for j, w in enumerate([20, 8, 10, 70], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("结论")
    lines = ["一、整体"]
    lines.append(f"    {res['n']} 篇、共 {res['total_words']:,} 字，平均 {p1(res['avg_score'])} 分；"
                 f"最高 {p1(res['max_score'])}（{res['max_row']['doc'] if res['max_row'] else '—'}）、"
                 f"最低 {p1(res['min_score'])}（{res['min_row']['doc'] if res['min_row'] else '—'}）。")
    lines.append("    " + "；".join(f"{name} {len(res['by_grade'][name])} 篇" for name, _ in GRADES))
    lines.append("")
    lines.append("二、排在前面的问题")
    cats = sorted(res["by_cat"].items(), key=lambda kv: (-kv[1]["n"], kv[0]))[:5]
    if cats:
        for cat, d in cats:
            lines.append(f"    {CAT_LABEL[cat]}：{d['n']} 条，涉及 {len(d['rows'])} 篇")
    else:
        lines.append("    没发现问题。")
    lines.append("")
    lines.append("三、先改哪几篇")
    worst = sorted(res["rows"], key=lambda r: r["score"])[:3]
    for r in worst:
        lines.append(f"    {r['doc']}：{p1(r['score'])} 分（{r['grade']}），"
                     f"句长 {n2(r['sentlen'])}、最长段落 {n2(r['maxpara'])}、"
                     f"被动句比例 {pct(r['passive_ratio']) if r['passive_ratio'] is not None else '—'}")
    lines.append("")
    lines.append("四、注意")
    lines.append("    分数是改稿的参考，不是编辑意见；分数低不等于稿子差，只是不好读。")
    lines.append("    统计数是从表里读的，字数、句长怎么算要前后一致，否则横比没意义。")
    for i, t in enumerate(lines, 1):
        c = ws4.cell(i, 1, t)
        if t and t[0] in "一二三四" and "、" in t[:3]:
            c.font = Font(bold=True, size=11)
    ws4.column_dimensions["A"].width = 100

    wb.save(str(out))


def build_summary(res, meta):
    print(f"共 {res['n']} 篇、总字数 {res['total_words']:,}；平均 {p1(res['avg_score'])} 分；"
          f"最高 {p1(res['max_score'])}（{res['max_row']['doc'] if res['max_row'] else '—'}）、"
          f"最低 {p1(res['min_score'])}（{res['min_row']['doc'] if res['min_row'] else '—'}）")

    print("\n一、逐篇得分")
    rows = []
    for r in res["rows"]:
        rows.append([r["doc"], "—" if r.get("words_missing") else n2(r["words"]),
                     r["n_sent"] if r["n_sent"] is not None else "—",
                     p1(q1(r["readability"])), int(r["struct"]), int(r["expr"]),
                     p1(r["score"]), r["grade"]])
    if rows:
        print_table(["篇名", "字数", "句数", "可读性", "结构", "表达", "得分", "分档"], rows)

    print("\n二、分档")
    parts = [f"{name} {len(res['by_grade'][name])} 篇" for name, _ in GRADES]
    print("  " + "；".join(parts))

    print("\n三、问题按类型")
    rows = []
    for cat in CHECK_CATS:
        d = res["by_cat"].get(cat)
        if d:
            rows.append([CAT_LABEL[cat], d["n"], len(d["rows"])])
    if rows:
        print_table(["问题类型", "条数", "涉及篇数"], rows)

    bad, warn, info = res["level"]["✘"], res["level"]["⚠"], res["level"]["·"]
    print(f"\n四、检查：✘ {bad} 条、⚠ {warn} 条、· {info} 条")
    for p in res["problems"][:8]:
        print(f"  {p['lv']} 第 {p['row']} 行　{p['doc']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「问题明细.xlsx」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_art_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到文稿统计表：表头里要有「篇名」和「字数」两列")
        name, rows = best[1]
    hrow, cols, sc = find_art_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到文稿统计表头：需要「篇名」和「字数」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_audit(a):
    f, sheet, rows, hrow, cols = load_book(a)
    articles = parse_rows(rows, hrow, cols)
    if not articles:
        raise hk.UserError(f"「{sheet}」里只有表头，没有文稿记录；先跑 sample 看看表该怎么填")
    res = analyze(articles)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "质量审计表.xlsx")
    x2 = hk.new_path(out_dir / "问题明细.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "src": f"{f.name}（工作表「{sheet}」），{res['n']} 篇",
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；按表里的统计数算，不读原文。"
                 "满分 100：可读性占一半，结构和表达各占四分之一。"),
    }
    build_audit_xlsx(x1, res, meta)
    build_issues_xlsx(x2, res, meta)
    build_summary_xlsx(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ART_NAME[r] for r in ART_ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    逐篇得分（可读性、结构分、表达分、总分、分档）+ 分项说明 + 口径说明")
    print(f"  {x2}")
    print("    问题明细（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print(f"  {x3}")
    print("    总览 + 按分档 + 按问题类型 + 结论")
    print("\n改过统计表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    f, sheet, rows, hrow, cols = load_book(a)
    articles = parse_rows(rows, hrow, cols)
    if not articles:
        raise hk.UserError(f"「{sheet}」里只有表头，没有文稿记录")
    res = analyze(articles)
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ART_NAME[r] for r in ART_ORDER if r in cols))
    print(f"共 {res['n']} 篇、总字数 {res['total_words']:,}；平均 {p1(res['avg_score'])} 分")
    print("只列问题，不出文件；改完表再跑 audit。\n")
    for k, cat in enumerate(CHECK_CATS, 1):
        mine = [p for p in res["problems"] if p["cat"] == cat]
        print(f"{k}、{CAT_LABEL[cat]}：{len(mine)} 条")
        if not mine:
            print("    没有。")
            continue
        for p in mine:
            print(f"    {p['lv']} 第 {p['row']} 行　{p['doc']}　{p['what']}")
    print(f"\n结论：✘ {res['level']['✘']} 条要先改，⚠ {res['level']['⚠']} 条看着办，"
          f"· {res['level']['·']} 条顺手补。改完跑 audit 出表。")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（内容质量审计）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def A(row, doc, words, sentlen, maxpara=200, passive=0, conj=10, dup=0,
          headline="一篇正常的标题", open_="这是一个不咸不淡的开头。", close="最后一句收个尾。",
          paras=5):
        return {"row": row, "doc": doc, "words": Decimal(str(words)),
                "paras": paras, "maxpara": Decimal(str(maxpara)),
                "sentlen": Decimal(str(sentlen)), "passive": passive, "conj": conj,
                "dup": dup, "headline": headline, "open": open_, "close": close,
                "words_raw": str(words), "sent_raw": str(sentlen)}

    print("\n例子 1：句长 80、段落 500、被动句 10/13 → 可读性 70")
    r = analyze([A(3, "甲篇", 1000, 80, maxpara=500, passive=10, conj=10, dup=2)])
    a1 = r["rows"][0]
    ok(a1["n_sent"] == 13, f"句数 = 1000 ÷ 80 = 12.5 → 13（实际 {a1['n_sent']}）")
    ok(q1(a1["d_sent"]) == Decimal("10.0"),
       f"句长扣分 = (80 − 60) ÷ 10 × 5 = 10.0（实际 {q1(a1['d_sent'])}）")
    ok(q1(a1["d_para"]) == Decimal("10.0"),
       f"段落扣分 = (500 − 300) ÷ 100 × 5 = 10.0（实际 {q1(a1['d_para'])}）")
    ok(q1(a1["d_pass"]) == Decimal("10.0") and q1(a1["passive_ratio"] * 100) == Decimal("76.9"),
       f"被动句 10 ÷ 13 = 76.9% > 20% 扣 10（实际 {q1(a1['passive_ratio'] * 100)}%）")
    ok(q1(a1["readability"]) == Decimal("70.0"),
       f"可读性 = 100 − 10 − 10 − 10 = 70.0（实际 {q1(a1['readability'])}）")
    ok(int(a1["struct"]) == 22, f"结构分 = 标题 10 + 开头 5 + 结尾 7 = 22（实际 {int(a1['struct'])}）")
    ok(int(a1["expr"]) == 17, f"表达分 = 重复句 7 + 连接词 10 = 17（实际 {int(a1['expr'])}）")
    ok(a1["score"] == Decimal("74.0"),
       f"得分 = 70 × 0.5 + 22 + 17 = 74.0（实际 {a1['score']}）")
    ok(a1["grade"] == "良好", f"74 分是良好（实际 {a1['grade']}）")

    print("\n例子 2：字数为 0 → 0 分、问题多")
    r2 = analyze([A(3, "空稿", 0, 0, maxpara=0, conj=0, headline="", open_="", close="")])
    a2 = r2["rows"][0]
    ok(a2["score"] == 0 and a2["grade"] == "问题多",
       f"0 字 → 0 分、问题多（实际 {a2['score']} 分、{a2['grade']}）")
    ok(any(p["cat"] == "zero" and p["lv"] == "✘" for p in r2["problems"]), "报 ✘ 字数为 0")
    ok(any(p["cat"] == "title" and p["lv"] == "✘" for p in r2["problems"]), "报 ✘ 标题空着")
    ok(any(p["cat"] == "open" and p["lv"] == "✘" for p in r2["problems"]), "报 ✘ 开头句空着")
    ok(any(p["cat"] == "close" and p["lv"] == "⚠" for p in r2["problems"]), "报 ⚠ 结尾空")

    print("\n例子 3：标题 6–30 字合格，5 字和 31 字不合格")
    for name, head, want in [
        ("6 字", "六个字的标题", True),
        ("30 字", "一" * 30, True),
        ("5 字", "五个字标题", False),
        ("31 字", "一" * 31, False),
    ]:
        m = metrics(A(3, name, 500, 20, headline=head))
        ok(m["title_ok"] is want and (m["s_title"] == (10 if want else 5)),
           f"标题 {name}（{m['title_len']} 字）→ {'合格 10 分' if want else '不合格 5 分'}"
           f"（实际 {m['s_title']} 分）")

    print("\n例子 4：被动句 20% 正好不报，21% 报 ⚠")
    m20 = metrics(A(3, "甲篇", 1000, 20, passive=10))       # 50 句，10 ÷ 50 = 20%
    m21 = metrics(A(3, "乙篇", 1000, 20, passive=11))       # 11 ÷ 50 = 22%
    ok(m20["n_sent"] == 50 and q1(m20["passive_ratio"] * 100) == Decimal("20.0"),
       f"1000 字 ÷ 20 = 50 句，10 ÷ 50 = 20.0%（实际 {q1(m20['passive_ratio'] * 100)}%）")
    ok(m20["d_pass"] == 0, "正好 20% 不扣分（要严格大于 20%）")
    ok(m21["d_pass"] == 10 and q1(m21["readability"]) == Decimal("90.0"),
       f"22% > 20% 扣 10 → 可读性 90.0（实际 {q1(m21['readability'])}）")

    print("\n例子 5：重复句 10% 只 ⚠，25% 不报，26% 报 ✘")
    m10 = metrics(A(3, "甲篇", 600, 20, dup=3))             # 30 句，3 ÷ 30 = 10%
    m26 = metrics(A(3, "乙篇", 600, 20, dup=8))             # 8 ÷ 30 = 26.7%
    ok(q1(m10["rep_ratio"] * 100) == Decimal("10.0"), f"3 ÷ 30 = 10.0%（实际 {q1(m10['rep_ratio'] * 100)}%）")
    ok(m10["s_rep"] == 12, f"10% 拿 12 分（实际 {m10['s_rep']}）")
    ok(q1(m26["rep_ratio"] * 100) == Decimal("26.7"), f"8 ÷ 30 = 26.7%（实际 {q1(m26['rep_ratio'] * 100)}%）")
    ok(m26["s_rep"] == 0, "超过 20% 表达分里重复句 0 分")
    r5 = analyze([A(3, "甲篇", 600, 20, dup=3), A(4, "乙篇", 600, 20, dup=4),
                  A(5, "丙篇", 600, 20, dup=8)])
    ok(not any(p["cat"] == "repeat" and p["row"] == 3 for p in r5["problems"]),
       "正好 10% 不报（要严格大于 10%）")
    ok(any(p["cat"] == "repeat" and p["lv"] == "⚠" and p["row"] == 4 for p in r5["problems"]),
       "4 ÷ 30 = 13.3% 报 ⚠ 重复句")
    ok(any(p["cat"] == "repeat" and p["lv"] == "✘" and p["row"] == 5 for p in r5["problems"]),
       "26.7% 报 ✘ 重复句多")

    print("\n例子 6：开头句——10 字以上且有数字 8 分，平淡 5 分，太短 3 分")
    m_ok = metrics(A(3, "甲篇", 500, 20, open_="第一句话先给三个数字：30%、12 天、8 万。"))
    m_flat = metrics(A(3, "乙篇", 500, 20, open_="这篇文章主要讲一些基本情况。"))
    m_short = metrics(A(3, "丙篇", 500, 20, open_="大家好。"))
    ok(m_ok["s_open"] == 8 and m_ok["open_lv"] == "ok", f"有数字 → 8 分（实际 {m_ok['s_open']}）")
    ok(m_flat["s_open"] == 5 and m_flat["open_lv"] == "flat", f"平淡 → 5 分（实际 {m_flat['s_open']}）")
    ok(m_short["s_open"] == 3 and m_short["open_lv"] == "short", f"太短 → 3 分（实际 {m_short['s_open']}）")
    r6 = analyze([A(3, "乙篇", 500, 20, open_="这篇文章主要讲一些基本情况。")])
    ok(any(p["cat"] == "open" and p["lv"] == "⚠" for p in r6["problems"]),
       "开头无数字无疑问 → ⚠ 提示增强")

    print("\n例子 7：分档边界 85 / 70 / 60 / 40")
    ok(grade(Decimal("85")) == "优秀" and grade(Decimal("84.9")) == "良好", "85 优秀、84.9 良好")
    ok(grade(Decimal("70")) == "良好" and grade(Decimal("69.9")) == "合格", "70 良好、69.9 合格")
    ok(grade(Decimal("60")) == "合格" and grade(Decimal("59.9")) == "待改", "60 合格、59.9 待改")
    ok(grade(Decimal("40")) == "待改" and grade(Decimal("39.9")) == "问题多", "40 待改、39.9 问题多")

    print("\n例子 8：连接词密度 = 连接词 ÷ 字数")
    m = metrics(A(3, "甲篇", 800, 20, conj=12))
    ok(m["conj_density"] == Decimal("0.015"),
       f"12 ÷ 800 = 0.015（每百字 1.5 个，实际 {m['conj_density']}）")
    ok(m["s_conj"] == 10, f"0.015 落在 0.005–0.02 → 10 分（实际 {m['s_conj']}）")

    print()
    if fails:
        print(f"✘ {len(fails)} 项没通过：")
        for m in fails:
            print("  - " + m)
        return 1
    print("✔ 全部通过：可读性、结构分、表达分、总分、分档、阈值边界都算对了。")
    return 0


SAMPLE_ROWS = [
    ("热泵选型指南", 1200, 8, 260, 28, 5, 14, 1,
     "热泵怎么选：三步定方案", "选错热泵，一年多花 30000 元电费。", "先量负荷，再谈品牌。"),
    ("办公楼空调改造记录", 860, 6, 340, 48, 9, 8, 2,
     "某办公楼中央空调系统节能改造实施过程中的技术选择与效果评估报告",
     "2025 年夏天，我们给这栋楼换了空调。", "改造完成后，电费降了三成。"),
    ("空稿", 0, 0, 0, 0, 0, 0, 0, "未命名", "", ""),
    ("长句样板", 900, 5, 280, 85, 6, 12, 2,
     "长句与短文：写作中的节奏感", "写东西最难的不是写出来，是写清楚。", "短句多一点，读者就不累。"),
    ("项目周报", 640, 4, 620, 70, 3, 6, 4,
     "项目周报是怎样写成的", "本周完成情况如下。", "下周继续推进。"),
    ("产品说明书改写", 800, 7, 380, 20, 16, 4, 3,
     "阀门说明书怎么改写才有人看", "读者只看前 30 秒。", "把参数表挪到第二屏。"),
    ("演讲稿初稿", 600, 5, 240, 20, 4, 9, 9,
     "感谢与展望", "各位领导、各位同事，大家好。", ""),
    ("技术白皮书结论", 300, 2, 280, 90, 12, 2, 3,
     "结论", "综上所述。", ""),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "文稿统计.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "文稿统计.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "文稿统计"
    ws["A1"] = "文稿统计（示例，篇名、数字都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["篇名", "字数", "段落数", "最长段落字数", "平均句长", "被动句数",
            "连接词数", "重复句数", "标题", "开头句", "结尾句"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([20, 8, 8, 12, 9, 9, 9, 9, 40, 40, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "8 篇稿子，5 个分档都占到了：优秀 2 篇（热泵选型指南、产品说明书改写）、"
        "良好 3 篇（办公楼空调改造记录、长句样板、演讲稿初稿）、合格 1 篇（项目周报）、"
        "待改 1 篇（技术白皮书结论）、问题多 1 篇（空稿）。",
        "字数为 0 1 篇：空稿（标题只写了「未命名」3 字，开头、结尾都空着）。",
        "句长过长 3 篇：长句样板 85 字、技术白皮书结论 90 字（> 80 报 ✘），项目周报 70 字（> 60 报 ⚠）。",
        "段落过长 3 篇：项目周报 620 字（✘）、办公楼空调改造记录 340 字、产品说明书改写 380 字（⚠）。",
        "被动句过多 5 篇：办公楼空调改造记录 50%、长句样板 54.5%、产品说明书改写 40%、"
        "技术白皮书结论 400%（句数太少，比例会虚高）、项目周报 33.3%。",
        "标题不合规 4 篇：办公楼空调改造记录 31 字（过长）；空稿 3 字、演讲稿初稿 5 字、"
        "技术白皮书结论 2 字（过短）。",
        "开头弱 5 篇：空稿（空）、项目周报 9 字、技术白皮书结论 5 字（太短）；"
        "长句样板、演讲稿初稿（够长但没有数字也没有问句）。",
        "结尾空 3 篇：空稿、演讲稿初稿、技术白皮书结论。",
        "重复句多 5 篇：技术白皮书结论 100%、项目周报 44.4%、演讲稿初稿 30%（✘），"
        "长句样板 18.2%、办公楼空调改造记录 11.1%（⚠）。",
        "跑 audit 文稿统计.xlsx 看三份表；跑 check 文稿统计.xlsx 先看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 100

    wb.save(str(out))
    print(f"已存：{out}（文稿统计 8 篇 + 说明）")
    print("故意留的：空稿 1 篇、句长过长 3 篇、段落过长 3 篇、被动句过多 5 篇、"
          "标题不合规 4 篇、开头弱 5 篇、结尾空 3 篇、重复句多 5 篇。")
    print("\n接着跑：audit 文稿统计.xlsx　（出质量审计表、问题明细、汇总）")
    print("　　　　check 文稿统计.xlsx　（只列问题，不出文件）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D(7) / _D(10) != _D("0.7"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="nrzl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="出质量审计表、问题明细、汇总三份 Excel")
    c.add_argument("file", help="文稿统计表（xlsx/csv）")
    c.add_argument("--sheet", help="统计表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件时自检算法；带文件时体检，只列问题不出文件")
    c.add_argument("file", nargs="?", help="文稿统计表（可省）")
    c.add_argument("--sheet", help="统计表在 Excel 的第几张表")

    c = s.add_parser("sample", help="造示例：8 篇文稿统计，含长句、长段、空稿、标题不合规")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
