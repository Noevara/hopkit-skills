"""关键词规划表：读关键词表（关键词、搜索量、竞争度 高/中/低、当前排名、落地页、所属词根），
按词根去重合并、查完全重复和同义重复（去空格、全半角后相同），按意图分组
（找方案、找产品、找教程、找品牌），算词根覆盖数、排名分布、有落地页比例和覆盖率，
查重复词、搜索量为空或负、竞争度不在枚举、没有落地页、词根过多，
出分组表、覆盖度表和优先做清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("关键词规划只按表里的词算：搜索量、竞争度以你导入的那份数据为准，排名是导入时的快照；"
            "覆盖率、优先清单是排期参考，不代表实际能拿到的流量。")

MAX_ROOTS = 30          # 词根超过这么多个就算散
VOL_HIGH = 1000         # 搜索量达到多少算「高搜索量」（另外还取前 20%）
TOP_N = 5               # 每组列几个代表词

INTENT_PRODUCT = ("价格", "报价", "多少钱", "购买", "哪里买", "哪家", "订购", "下单", "买", "优惠",
                  "团购", "批发", "厂家", "旗舰店", "专卖", "直销", "官网", "推荐", "选购")
INTENT_TUTORIAL = ("教程", "步骤", "图解", "入门", "教学", "安装", "做法", "怎么装")
INTENT_PLAN = ("怎么", "如何", "方法", "怎么办", "怎样", "攻略", "技巧", "解决", "思路",
               "有用吗", "值不值", "哪个好", "哪个牌子", "牌子好", "怎么选")
INTENTS = ("找产品", "找教程", "找方案", "找品牌", "其他")

# ---------- 表头 ----------

ALIASES = {
    "kw": ("关键词", "词", "关键词名称", "搜索词", "长尾词", "keyword", "词条", "查询词"),
    "vol": ("搜索量", "月搜索量", "月均搜索量", "搜索指数", "搜索次数", "搜索热度", "volume", "搜索量(月)"),
    "comp": ("竞争度", "竞争程度", "竞争等级", "竞争", "难度", "关键词难度", "kd"),
    "rank": ("当前排名", "排名", "自然排名", "搜索排名", "当前位次", "位次", "排名位置", "position"),
    "url": ("落地页", "落地页面", "落地页地址", "落地页url", "目标页", "承接页", "页面", "landing"),
    "root": ("所属词根", "词根", "核心词", "主词", "主题词", "类目词", "词族"),
    "note": ("备注", "说明"),
}
ORDER = ["kw", "vol", "comp", "rank", "url", "root", "note"]
CN = {"kw": "关键词", "vol": "搜索量", "comp": "竞争度", "rank": "当前排名",
      "url": "落地页", "root": "所属词根", "note": "备注"}

NO_RANK = ("", "无", "没有", "未排名", "无排名", "—", "-", "－", "n/a", "na", "/", "待定")
ROOT_SPLIT = re.compile(r"[\s,，、/|;；+＋·.。]+")

COMP_HIGH = ("高", "很高", "高竞争", "高难度", "难", "high", "h", "3")
COMP_MID = ("中", "中等", "中竞争", "中难度", "一般", "medium", "m", "2")
COMP_LOW = ("低", "很低", "低竞争", "低难度", "易", "容易", "简单", "low", "l", "1")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_cols(cols):
    if "kw" not in cols:
        return -1
    return len(cols) + (2 if "vol" in cols else 0) + (2 if "rank" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_cols(cols)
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


# ---------- 解析 ----------

def clean(s):
    return re.sub(r"\s+", " ", str(s if s is not None else "")).strip()


def key_of(s):
    """去空格、全角转半角、转小写之后的比较键"""
    t = unicodedata.normalize("NFKC", str(s or ""))
    return re.sub(r"\s+", "", t).strip().lower()


def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    if m.group(2) == "万":
        x *= 10000
    elif m.group(2) == "千":
        x *= 1000
    return int(round(x))


def parse_rank(v):
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, (int, float)):
        return (int(v), "") if float(v).is_integer() else (None, str(v))
    s = clean(v)
    if not s:
        return None, ""
    low = s.lower().replace(" ", "")
    if low in NO_RANK:
        return None, s
    if low[0] in "-−":
        return None, s          # 负的排名当认不出，别按正数算
    m = re.search(r"\d+", low)
    if m:
        return int(m.group(0)), s
    return None, s


def parse_comp(v):
    if v is None:
        return None, ""
    s = clean(v)
    if not s:
        return None, ""
    low = s.lower().replace(" ", "")
    if low in COMP_HIGH:
        return "高", s
    if low in COMP_MID:
        return "中", s
    if low in COMP_LOW:
        return "低", s
    return None, s


def intent_of(kw, brands):
    t = key_of(kw)
    if any(w in t for w in INTENT_PRODUCT):
        return "找产品"
    if any(w in t for w in INTENT_TUTORIAL):
        return "找教程"
    if any(w in t for w in INTENT_PLAN):
        return "找方案"
    if brands and any(b in t for b in brands):
        return "找品牌"
    return "其他"


def split_roots(v, do_split):
    s = clean(v)
    if not s:
        return []
    if not do_split:
        return [s]
    return [x for x in (y.strip() for y in ROOT_SPLIT.split(s)) if x]


def parse_rows(rows, hrow, cols, do_split, brands):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(clean(v) for v in row):
            continue
        kw = clean(g("kw"))
        if not kw:
            continue
        if kw.startswith(("合计", "小计", "总计")):
            continue
        rank, rank_raw = parse_rank(g("rank"))
        comp, comp_raw = parse_comp(g("comp"))
        out.append({
            "row": i + 1,
            "kw": kw,
            "key": key_of(kw),
            "vol": parse_int(g("vol")),
            "vol_raw": clean(g("vol")),
            "comp": comp,
            "comp_raw": comp_raw,
            "rank": rank,
            "rank_raw": rank_raw,
            "url": clean(g("url")),
            "roots": split_roots(g("root"), do_split),
            "root_raw": clean(g("root")),
            "intent": intent_of(kw, brands),
            "note": clean(g("note")),
        })
    return out


# ---------- 分析 ----------

def bucket(rank):
    if rank is None:
        return "无排名"
    if rank <= 3:
        return "前3"
    if rank <= 10:
        return "4–10"
    if rank <= 50:
        return "11–50"
    return "50外"


BUCKETS = ("前3", "4–10", "11–50", "50外", "无排名")


def local_rank(rank):
    """排名 > 50 的和没排名的一样，都算「还没排上」，优先清单里都能做"""
    return rank is None or rank > 50


def quantile80(vols):
    xs = sorted(v for v in vols if v is not None and v > 0)
    if not xs:
        return 0
    return xs[int(round(0.8 * (len(xs) - 1)))]


def analyze(rows, max_roots, vol_high):
    probs = []
    recs = []

    def add(e, lv, item, what, fix):
        probs.append({"lv": lv, "row": e["row"], "kw": e["kw"], "item": item,
                      "what": what, "fix": fix})

    seen_exact, seen_key = {}, {}
    for r in rows:
        e = dict(r)
        e["issues"] = []
        if e["vol"] is None:
            if e["vol_raw"]:
                add(e, "⚠", "搜索量认不出", f"搜索量「{e['vol_raw']}」不是数字",
                    "填整数，或者写 1,200、1.2万 这种；没有数据就空着")
            else:
                add(e, "⚠", "搜索量为空", "搜索量空着",
                    "从关键词工具导出搜索量填上；空白不算 0，会单独提示")
        elif e["vol"] < 0:
            add(e, "✘", "搜索量为负", f"搜索量 {e['vol']}，不能为负",
                "改成实际的正数；负数多半是复制串行或者公式算错")
        if not e["comp"]:
            add(e, "✘", "竞争度不认识", f"竞争度「{e['comp_raw'] or '空'}」不在高/中/低里",
                "只能写 高、中、低（也认 很高/中等/低竞争/高/中/低英文）")
        if not e["url"]:
            add(e, "⚠", "缺落地页", "没有落地页（这个词打算落到哪个页面）",
                "填目标页面地址；没定就先写候选页，没落地页的词做不起来")
        if not e["roots"]:
            add(e, "⚠", "缺所属词根", "词根空着",
                "填一个词根（比如 儿童书包）；--root-split 时可用空格拆多个")
        if e["rank"] is None and e["rank_raw"] and e["rank_raw"].lower().replace(" ", "") not in NO_RANK:
            add(e, "⚠", "排名认不出", f"当前排名「{e['rank_raw']}」不是数字",
                "填 5、12 这种整数；没排名就空着或写「无」")

        # 重复
        if e["kw"] in seen_exact:
            e["dup"] = "完全重复"
            add(e, "⚠", "重复词", f"和第 {seen_exact[e['kw']]} 行完全一样",
                "删掉一条；重复词只会把工作量和预算摊薄，不会多一个入口")
        elif e["key"] in seen_key:
            first = seen_key[e["key"]]
            e["dup"] = "同义重复"
            add(e, "⚠", "重复词", f"和第 {first['row']} 行「{first['kw']}」同义重复"
                                  "（去空格、全半角后相同）",
                "合并成一条：按搜索量高的那个写法保留，另一个做变体词或放进正文同义表达")
        else:
            e["dup"] = ""
            seen_exact[e["kw"]] = e["row"]
            seen_key[e["key"]] = e
        recs.append(e)

    # 词根
    roots = {}
    for e in recs:
        for rt in e["roots"]:
            s = roots.setdefault(rt, {"kw": 0, "uniq": 0, "vol": 0, "ranked": 0,
                                      "low": 0, "b": {k: 0 for k in BUCKETS}, "keys": set()})
            s["kw"] += 1
            if e["key"] not in s["keys"]:
                s["keys"].add(e["key"])
                s["uniq"] += 1
            if e["vol"] and e["vol"] > 0:
                s["vol"] += e["vol"]
            if e["rank"] is not None:
                s["ranked"] += 1
            if e["comp"] == "低":
                s["low"] += 1
            s["b"][bucket(e["rank"])] += 1
    if not roots:
        roots["（未填词根）"] = {"kw": 0, "uniq": 0, "vol": 0, "ranked": 0, "low": 0,
                              "b": {k: 0 for k in BUCKETS}, "keys": set()}
    if len(roots) > max_roots:
        probs.append({"lv": "✘", "row": 0, "kw": "", "item": "词根超限",
                      "what": f"词根有 {len(roots)} 个，超过上限 {max_roots} 个，词的摊子铺太散",
                      "fix": f"合并同义词根，或者加 --max-roots 放宽；词根太多，每个都做不深"})

    # 分组
    by_intent = {k: {"n": 0, "vol": 0, "ranked": 0, "low": 0, "kw": []} for k in INTENTS}
    for e in recs:
        s = by_intent[e["intent"]]
        s["n"] += 1
        if e["vol"] and e["vol"] > 0:
            s["vol"] += e["vol"]
        if e["rank"] is not None:
            s["ranked"] += 1
        if e["comp"] == "低":
            s["low"] += 1
        s["kw"].append(e["kw"])

    # 排名分布
    dist = {k: 0 for k in BUCKETS}
    for e in recs:
        dist[bucket(e["rank"])] += 1

    n = len(recs)
    ranked = sum(1 for e in recs if e["rank"] is not None)
    with_url = sum(1 for e in recs if e["url"])
    dup_exact = sum(1 for e in recs if e["dup"] == "完全重复")
    dup_syn = sum(1 for e in recs if e["dup"] == "同义重复")

    # 优先做：高搜索量 × 低竞争 × 还没排上
    q80 = quantile80([e["vol"] for e in recs])
    prio = []
    for e in recs:
        vol = e["vol"] or 0
        if vol <= 0 or e["comp"] != "低" or not local_rank(e["rank"]):
            continue
        if not (vol >= vol_high or vol >= q80):
            continue
        why = []
        if e["rank"] is None:
            why.append("没排名")
        else:
            why.append(f"排名 {e['rank']} 名，还没进前 50")
        why.append("低竞争")
        why.append("搜索量前 20%" if vol < vol_high else "搜索量够大")
        prio.append({**e, "why": "、".join(why)})
    prio.sort(key=lambda x: (-(x["vol"] or 0), x["kw"]))

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": recs, "problems": probs, "by_intent": by_intent, "roots": roots,
        "dist": dist, "prio": prio, "n": n, "ranked": ranked, "with_url": with_url,
        "dup_exact": dup_exact, "dup_syn": dup_syn,
        "vol_sum": sum(e["vol"] for e in recs if e["vol"] and e["vol"] > 0),
        "cover": (ranked / n) if n else 0.0,
        "url_rate": (with_url / n) if n else 0.0,
        "q80": q80, "vol_high": vol_high, "max_roots": max_roots,
        "root_n": len(roots),
        "must": sum(1 for p in probs if p["lv"] == "✘"),
        "warn": sum(1 for p in probs if p["lv"] == "⚠"),
    }


def by_item(res):
    g = {}
    for p in res["problems"]:
        g.setdefault(p["item"], []).append(p)
    return dict(sorted(g.items(), key=lambda kv: (-len(kv[1]), kv[0])))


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


def num(x):
    return "—" if x is None else f"{x:,}"


# ---------- Excel ----------

def _setup():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_report(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _setup()
    box, wrap, Font = st["box"], st["wrap"], st["Font"]

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"关键词规划（{res['n']} 个词，{res['root_n']} 个词根）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = meta["note"]
    rows_ov = [
        ("关键词行数", res["n"], "读进来的词条数（含重复）"),
        ("完全重复", res["dup_exact"], "和前面某行一字不差"),
        ("同义重复", res["dup_syn"], "去空格、全半角后相同，写法不同"),
        ("去重后词数", res["n"] - res["dup_exact"] - res["dup_syn"], "行数 − 两类重复"),
        ("词根数", res["root_n"], f"上限 {res['max_roots']}，超了报词根超限"),
        ("搜索量合计", res["vol_sum"], "只加正数搜索量"),
        ("有排名", res["ranked"], f"覆盖率 {res['cover'] * 100:.1f}%"),
        ("有落地页", res["with_url"], f"比例 {res['url_rate'] * 100:.1f}%"),
        ("前3", res["dist"]["前3"], "排名 1–3"),
        ("4–10", res["dist"]["4–10"], "排名 4–10"),
        ("11–50", res["dist"]["11–50"], "排名 11–50"),
        ("50外", res["dist"]["50外"], "排名 51 以后"),
        ("无排名", res["dist"]["无排名"], "空着或写「无」"),
        ("高搜索量门槛", res["vol_high"], "另有：搜索量排前 20% 的也算高"),
        ("前 20% 分位", res["q80"], "全部正搜索量里第 80 百分位那个数"),
        ("优先做", len(res["prio"]), "高搜索量 × 低竞争 × 还没排上"),
        ("问题条数", len(res["problems"]), f"✘ {res['must']}、⚠ {res['warn']}"),
    ]
    head = ["项目", "数值", "说明"]
    ws.append(head)
    _head(ws, 3, head, st)
    for i, (k, v, note) in enumerate(rows_ov, 4):
        ws.cell(i, 1, k).border = box
        ws.cell(i, 2, v).border = box
        ws.cell(i, 3, note).border = box
        ws.cell(i, 1).font = Font(bold=(k in ("关键词行数", "词根数", "优先做")))
    for j, w in enumerate([16, 12, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("关键词明细")
    head2 = ["序号", "行号", "关键词", "搜索量", "竞争度", "当前排名", "排名区间", "意图分组",
             "落地页", "所属词根", "重复", "备注"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, e in enumerate(res["rows"], 2):
        ws2.append([i - 1, e["row"], e["kw"], e["vol"] if e["vol"] is not None else "",
                    e["comp"] or (e["comp_raw"] or "空"),
                    e["rank"] if e["rank"] is not None else (e["rank_raw"] or "无"),
                    bucket(e["rank"]), e["intent"], e["url"],
                    "、".join(e["roots"]) or "（空）", e["dup"], e["note"]])
        fill = st["yellow"] if e["dup"] else (st["red"] if (e["vol"] or 0) < 0 else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 30, 10, 9, 10, 10, 10, 30, 22, 10, 22], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C2"

    ws3 = wb.create_sheet("意图分组")
    head3 = ["意图", "词数", "搜索量合计", "有排名", "覆盖率", "低竞争", "代表词"]
    ws3.append(head3)
    _head(ws3, 1, head3, st)
    r = 2
    for k in INTENTS:
        s = res["by_intent"][k]
        if not s["n"]:
            continue
        ws3.append([k, s["n"], s["vol"], s["ranked"],
                    (s["ranked"] / s["n"]) if s["n"] else 0, s["low"],
                    "、".join(s["kw"][:TOP_N])])
        ws3.cell(r, 5).number_format = "0.0%"
        for j in range(1, len(head3) + 1):
            ws3.cell(r, j).border = box
            ws3.cell(r, j).alignment = wrap
        r += 1
    ws3.append(["合计", res["n"], res["vol_sum"], res["ranked"], res["cover"],
                sum(1 for e in res["rows"] if e["comp"] == "低"), ""])
    ws3.cell(r, 5).number_format = "0.0%"
    for j in range(1, len(head3) + 1):
        ws3.cell(r, j).font = Font(bold=True)
        ws3.cell(r, j).fill = st["green"]
        ws3.cell(r, j).border = box
    for j, w in enumerate([10, 8, 12, 8, 8, 8, 56], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("覆盖度")
    head4 = ["词根", "词数", "去重后", "搜索量合计", "有排名", "覆盖率", "低竞争",
             "前3", "4–10", "11–50", "50外", "无排名"]
    ws4.append(head4)
    _head(ws4, 1, head4, st)
    items = sorted(res["roots"].items(), key=lambda kv: (-kv[1]["vol"], kv[0]))
    for i, (name, s) in enumerate(items, 2):
        ws4.append([name, s["kw"], s["uniq"], s["vol"], s["ranked"],
                    (s["ranked"] / s["kw"]) if s["kw"] else 0, s["low"],
                    s["b"]["前3"], s["b"]["4–10"], s["b"]["11–50"], s["b"]["50外"], s["b"]["无排名"]])
        ws4.cell(i, 6).number_format = "0.0%"
        for j in range(1, len(head4) + 1):
            ws4.cell(i, j).border = box
    tr = len(items) + 2
    ws4.cell(tr, 1, "合计（按词根累加，一词多根会重复计）").font = Font(bold=True)
    ws4.cell(tr, 2, sum(s["kw"] for s in res["roots"].values())).font = Font(bold=True)
    ws4.cell(tr, 3, sum(s["uniq"] for s in res["roots"].values())).font = Font(bold=True)
    ws4.cell(tr, 4, sum(s["vol"] for s in res["roots"].values())).font = Font(bold=True)
    for j in range(1, len(head4) + 1):
        ws4.cell(tr, j).fill = st["green"]
        ws4.cell(tr, j).border = box
    for j, w in enumerate([24, 7, 8, 12, 8, 8, 8, 7, 7, 8, 7, 8], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "A2"

    ws5 = wb.create_sheet("优先做清单")
    head5 = ["排序", "关键词", "搜索量", "竞争度", "当前排名", "意图", "落地页", "为什么先做"]
    ws5.append(head5)
    _head(ws5, 1, head5, st)
    for i, e in enumerate(res["prio"], 2):
        ws5.append([i - 1, e["kw"], e["vol"], e["comp"],
                    e["rank"] if e["rank"] is not None else "无", e["intent"],
                    e["url"], e["why"]])
        for j in range(1, len(head5) + 1):
            ws5.cell(i, j).border = box
    if not res["prio"]:
        ws5.append(["—", "没有同时满足「高搜索量 + 低竞争 + 没排上」的词", "", "", "", "", "",
                    "调低 --vol-high，或者先补搜索量和竞争度"])
    for j, w in enumerate([6, 30, 10, 9, 10, 10, 30, 34], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    ws6 = wb.create_sheet("口径说明")
    ws6["A1"] = "这份规划怎么算的"
    ws6["A1"].font = Font(bold=True, size=12)
    notes = [
        ("词根", "所属词根一格写一个；--root-split 时按空格和 ,，、/|;；+· 拆成多个词根"),
        ("去重合并", "同一个词根下的词按「去空格、全半角、转小写」后的样子合并，"
                    "合并数和每根词数都能在覆盖度表看到"),
        ("重复词", "完全重复 = 一字不差；同义重复 = 去空格、全半角后相同（如「儿童书包 价格」和「儿童书包价格」）"),
        ("意图分组", "找产品（价格、购买、哪家、厂家、批发…）＞找教程（教程、步骤、图解…）＞"
                    "找方案（怎么、如何、方法、哪个好…）＞找品牌（--brands 传进来的品牌词）＞其他，"
                    "一条词命中多个意图时按这个先后归"),
        ("排名区间", "前3 = 1–3；4–10 = 4–10；11–50 = 11–50；50外 = 51 以后；无排名 = 空着或写「无」"),
        ("覆盖率", "有排名的词（含 50 名以外）÷ 关键词行数"),
        ("高搜索量", f"搜索量 ≥ {res['vol_high']}（--vol-high 可改），或者排进全部词的前 20%（本期是 {res['q80']}）"),
        ("优先做", "高搜索量 × 低竞争 × 还没排上（没排名，或者 50 名以外），按搜索量从大到小排"),
        ("词根超限", f"词根超过 {res['max_roots']} 个（--max-roots 可改）就报，摊子铺太散每个都做不深"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws6.cell(i, 1, k).font = Font(bold=True)
        ws6.cell(i, 2, v)
        ws6.cell(i, 1).border = box
        ws6.cell(i, 2).border = box
        ws6.cell(i, 2).alignment = wrap
    ws6.column_dimensions["A"].width = 14
    ws6.column_dimensions["B"].width = 84

    wb.save(str(out))


# ---------- 命令 ----------

def load_table(a, brands):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到关键词表：表头里要有「关键词」这一列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到关键词表头：需要「关键词」，表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols, a.root_split, brands)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有关键词；先跑 sample 看看表该怎么填")
    return f, name, recs, cols


def brand_list(a):
    raw = a.brands or ""
    return [key_of(x) for x in re.split(r"[,，、\s]+", raw) if clean(x)]


def print_prio(res):
    if not res["prio"]:
        print("  没有同时满足「高搜索量 + 低竞争 + 还没排上」的词。")
        print(f"  可以调低 --vol-high（现在是 {res['vol_high']}），或者先补搜索量和竞争度。")
        return
    rows = [[e["kw"], num(e["vol"]), e["comp"], e["rank"] if e["rank"] is not None else "无",
             e["intent"], e["why"]] for e in res["prio"][:15]]
    print_table(["关键词", "搜索量", "竞争度", "排名", "意图", "为什么先做"], rows)
    if len(res["prio"]) > 15:
        print(f"  （只列前 15 个，完整清单见「优先做清单」）")


def cmd_plan(a):
    if not a.file:
        raise hk.UserError("给一个关键词表 Excel，比如：plan 关键词表.xlsx")
    brands = brand_list(a)
    f, sheet, recs, cols = load_table(a, brands)
    try:
        max_roots = int(a.max_roots)
        vol_high = int(a.vol_high)
    except (TypeError, ValueError):
        raise hk.UserError("--max-roots 和 --vol-high 要写整数")
    if max_roots <= 0:
        raise hk.UserError("--max-roots 要大于 0")
    res = analyze(recs, max_roots, vol_high)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "关键词规划表.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）；{res['n']} 个词、{res['root_n']} 个词根；"
                     + ("品牌词：" + "、".join(brands) + "；" if brands else "") + DISCLAIM)}
    build_report(out, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CN[r] for r in ORDER if r in cols))
    if brands:
        print("品牌词：" + "、".join(brands))
    print(f"关键词 {res['n']} 行，去重后 {res['n'] - res['dup_exact'] - res['dup_syn']} 个词；"
          f"完全重复 {res['dup_exact']}、同义重复 {res['dup_syn']}；词根 {res['root_n']} 个"
          + ("（超限）" if res["root_n"] > max_roots else ""))
    print(f"搜索量合计 {res['vol_sum']:,}；有排名 {res['ranked']} 个（覆盖率 {res['cover'] * 100:.1f}%）；"
          f"有落地页 {res['with_url']} 个（{res['url_rate'] * 100:.1f}%）")

    print("\n一、意图分组")
    rows = []
    for k in INTENTS:
        s = res["by_intent"][k]
        if not s["n"]:
            continue
        rows.append([k, s["n"], num(s["vol"]), s["ranked"],
                     f"{s['ranked'] / s['n'] * 100:.1f}%", s["low"],
                     "、".join(s["kw"][:3])])
    print_table(["意图", "词数", "搜索量", "有排名", "覆盖率", "低竞争", "代表词"], rows)

    print("\n二、排名分布")
    rows = [[k, res["dist"][k], f"{res['dist'][k] / res['n'] * 100:.1f}%"] for k in BUCKETS]
    print_table(["区间", "词数", "占比"], rows)

    print("\n三、词根覆盖（前 10）")
    items = sorted(res["roots"].items(), key=lambda kv: (-kv[1]["vol"], kv[0]))
    rows = [[name, s["kw"], s["uniq"], num(s["vol"]), s["ranked"],
             f"{(s['ranked'] / s['kw'] * 100) if s['kw'] else 0:.1f}%"] for name, s in items[:10]]
    print_table(["词根", "词数", "去重后", "搜索量", "有排名", "覆盖率"], rows)
    if len(items) > 10:
        print(f"  （共 {len(items)} 个词根，完整见「覆盖度」）")

    print(f"\n四、优先做（高搜索量 × 低竞争 × 还没排上，共 {len(res['prio'])} 个）")
    print_prio(res)

    print(f"\n五、数据检查：✘ {res['must']} 条，⚠ {res['warn']} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "整张表"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「关键词明细」的重复列和上面的说明）")
    if not res["problems"]:
        print("  没发现问题。")

    print("\n已生成：")
    print(f"  {out}")
    print("    总览 + 关键词明细（重复标黄）+ 意图分组 + 覆盖度 + 优先做清单 + 口径说明")
    print("\n改过关键词表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def _fmt(items, n=5):
    items = list(items)
    return "、".join(items[:n]) + ("…" if len(items) > n else "") if items else "—"


def cmd_check(a):
    if not a.file:
        return self_test()
    brands = brand_list(a)
    f, sheet, recs, cols = load_table(a, brands)
    try:
        max_roots = int(a.max_roots)
    except (TypeError, ValueError):
        raise hk.UserError("--max-roots 要写整数")
    res = analyze(recs, max_roots, VOL_HIGH)

    print(f"体检：{f.name}（工作表「{sheet}」），{res['n']} 个词、{res['root_n']} 个词根")
    print(f"覆盖率 {res['cover'] * 100:.1f}%（有排名 {res['ranked']} 个），"
          f"有落地页 {res['url_rate'] * 100:.1f}%")

    g = by_item(res)
    dup = [p for p in res["problems"] if p["item"] == "重复词"]
    neg = [p for p in res["problems"] if p["item"] == "搜索量为负"]
    badc = [p for p in res["problems"] if p["item"] == "竞争度不认识"]
    nourl = [p for p in res["problems"] if p["item"] == "缺落地页"]
    over = [p for p in res["problems"] if p["item"] == "词根超限"]
    novol = [p for p in res["problems"] if p["item"] == "搜索量为空"]

    print("\n按检查项（体检必看的几项）：")
    rows = [
        ["重复词", len(dup), _fmt([p["kw"] for p in dup], 6) or "没有"],
        ["搜索量为负", len(neg), _fmt([f"{p['kw']}（第 {p['row']} 行）" for p in neg], 6) or "没有"],
        ["竞争度不认识", len(badc), _fmt([p["kw"] for p in badc], 6) or "没有"],
        ["缺落地页", len(nourl), _fmt([p["kw"] for p in nourl], 6) or "没有"],
        ["词根超限", len(over), (f"{res['root_n']} 个，上限 {max_roots} 个" if over else "没有")],
    ]
    print_table(["检查项", "条数", "词"], rows)

    other = {k: v for k, v in g.items()
             if k not in ("重复词", "搜索量为负", "竞争度不认识", "缺落地页", "词根超限")}
    if other:
        print("\n另外：")
        for k, v in other.items():
            print(f"  {k} {len(v)} 条：" + _fmt([p["kw"] for p in v], 6))
    print(f"\n合计 {len(res['problems'])} 条：✘ {res['must']}、⚠ {res['warn']}"
          + (f"；搜索量为空 {len(novol)} 个" if novol else ""))
    print("要出分组表、覆盖度表和优先做清单，跑 plan 同一个文件。")
    return 0


def self_test():
    print("内置例子自检（关键词规划表）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, kw, vol, comp, rank, url, root, note=""):
        r, raw = parse_rank(rank)
        c, craw = parse_comp(comp)
        return {"row": row, "kw": kw, "key": key_of(kw), "vol": parse_int(vol),
                "vol_raw": clean(vol), "comp": c, "comp_raw": craw, "rank": r,
                "rank_raw": raw, "url": clean(url), "roots": split_roots(root, True),
                "root_raw": clean(root), "intent": intent_of(kw, []), "note": note}

    print("\n例子 1：完全重复、同义重复")
    rows = [R(4, "儿童书包推荐", 1200, "中", 5, "/a", "儿童书包"),
            R(5, "儿童书包推荐", 1200, "中", 5, "/a", "儿童书包"),
            R(6, "儿童书包 价格", 800, "低", None, "/b", "儿童书包"),
            R(7, "儿童书包价格", 800, "低", 12, "/b", "儿童书包")]
    r = analyze(rows, 30, 1000)
    ok(r["dup_exact"] == 1, f"完全重复 1 条（实际 {r['dup_exact']}）")
    ok(r["dup_syn"] == 1, f"同义重复 1 条（带空格 vs 不带，实际 {r['dup_syn']}）")
    ok(r["n"] - r["dup_exact"] - r["dup_syn"] == 2, "去重后 2 个词")

    print("\n例子 2：意图分组（产品 > 教程 > 方案 > 品牌 > 其他）")
    ok(intent_of("儿童书包价格", []) == "找产品", "「儿童书包价格」→ 找产品")
    ok(intent_of("儿童书包怎么选", []) == "找方案", "「儿童书包怎么选」→ 找方案")
    ok(intent_of("书包清洗教程", []) == "找教程", "「书包清洗教程」→ 找教程")
    ok(intent_of("巴布豆书包", ["巴布豆"]) == "找品牌", "「巴布豆书包」+ --brands 巴布豆 → 找品牌")
    ok(intent_of("巴布豆书包价格", ["巴布豆"]) == "找产品",
       "「巴布豆书包价格」→ 找产品（产品优先于品牌）")
    ok(intent_of("书包", []) == "其他", "「书包」→ 其他")

    print("\n例子 3：排名区间和覆盖率")
    ok(bucket(3) == "前3" and bucket(4) == "4–10" and bucket(10) == "4–10"
       and bucket(11) == "11–50" and bucket(50) == "11–50" and bucket(51) == "50外"
       and bucket(None) == "无排名", "3/4/10/11/50/51/空 的分档都对")
    rows = [R(4, "a", 100, "低", 1, "/", "根"),
            R(5, "b", 100, "低", 20, "/", "根"),
            R(6, "c", 100, "低", "无", "", "根"),
            R(7, "d", 100, "低", None, "/", "根")]
    r = analyze(rows, 30, 1000)
    ok(r["ranked"] == 2 and abs(r["cover"] - 0.5) < 1e-9,
       f"4 个词 2 个有排名 → 覆盖率 50%（实际 {r['cover'] * 100:.1f}%）")
    ok(r["with_url"] == 3 and abs(r["url_rate"] - 0.75) < 1e-9, "3 个有落地页 → 75%")

    print("\n例子 4：词根拆分与去重合并")
    ok(split_roots("儿童书包 价格词", True) == ["儿童书包", "价格词"],
       "--root-split：按空格拆成两个词根")
    ok(split_roots("儿童书包 价格词", False) == ["儿童书包 价格词"],
       "不加 --root-split：整格当一个词根")
    ok(split_roots("儿童书包、学生书包", True) == ["儿童书包", "学生书包"], "顿号也拆")
    rows = [R(4, "儿童书包推荐", 100, "低", 1, "/", "儿童书包"),
            R(5, "儿童书包价格", 100, "低", 2, "/", "儿童书包"),
            R(6, "小学生书包", 100, "低", 3, "/", "小学生书包")]
    r = analyze(rows, 30, 1000)
    ok(r["root_n"] == 2, f"两个词根（实际 {r['root_n']}）")
    ok(r["roots"]["儿童书包"]["kw"] == 2 and r["roots"]["儿童书包"]["uniq"] == 2,
       "儿童书包下 2 个词、去重后 2 个")
    rows = [R(4, "儿童书包推荐", 100, "低", 1, "/", "儿童书包"),
            R(5, "儿童书包 推荐", 100, "低", 2, "/", "儿童书包")]
    r = analyze(rows, 30, 1000)
    ok(r["roots"]["儿童书包"]["uniq"] == 1, "同义写法在同一词根下合并成 1 个")

    print("\n例子 5：搜索量为负、为空、竞争度不认识、缺落地页")
    rows = [R(4, "a", -50, "中", 1, "/", "根"),
            R(5, "b", "", "低", 2, "/", "根"),
            R(6, "c", 100, "极高", 3, "/", "根"),
            R(7, "d", 100, "低", 4, "", "根")]
    r = analyze(rows, 30, 1000)
    items = [p["item"] for p in r["problems"]]
    ok("搜索量为负" in items, f"−50 → 报搜索量为负（{items}）")
    ok("搜索量为空" in items, "空着 → 报搜索量为空")
    ok("竞争度不认识" in items, "「极高」不在枚举 → 报竞争度不认识")
    ok("缺落地页" in items, "落地页空 → 报缺落地页")
    ok(parse_comp("极高") == (None, "极高") and parse_comp("很高") == ("高", "很高")
       and parse_comp("中等") == ("中", "中等") and parse_comp("低")[0] == "低",
       "竞争度认 高/中/低（含很高、中等、低竞争），「极高」认不出")

    print("\n例子 6：词根超限")
    rows = [R(4 + i, f"词{i}", 100, "低", None, "/", f"根{i}") for i in range(31)]
    r = analyze(rows, 30, 1000)
    ok(r["root_n"] == 31 and any(p["item"] == "词根超限" for p in r["problems"]),
       "31 个词根 > 上限 30 → 报词根超限")
    r = analyze(rows, 40, 1000)
    ok(not any(p["item"] == "词根超限" for p in r["problems"]), "--max-roots 40 时不报")

    print("\n例子 7：优先做（高搜索量 × 低竞争 × 还没排上）")
    rows = [R(4, "高量低竞争无排名", 1500, "低", None, "/", "根"),
            R(5, "高量高竞争", 1500, "高", None, "/", "根"),
            R(6, "低量低竞争", 100, "低", None, "/", "根"),
            R(7, "低量低竞争2", 90, "低", None, "/", "根"),
            R(8, "高量低竞争已排上", 1600, "低", 2, "/", "根"),
            R(9, "高量低竞争50外", 1700, "低", 60, "/", "根")]
    r = analyze(rows, 30, 1000)
    names = [e["kw"] for e in r["prio"]]
    ok("高量低竞争无排名" in names, f"高量 + 低竞争 + 没排名 → 进清单（{names}）")
    ok("高量高竞争" not in names, "高竞争不进清单")
    ok("低量低竞争" not in names, "低量不进清单（100 < 1000 且不在前 20%）")
    ok("高量低竞争已排上" not in names, "已经排到第 2 名的不算「还没排上」")
    ok("高量低竞争50外" in names, "排到 60 名的算没排上，能进清单")
    ok(names[0] == "高量低竞争50外", f"按搜索量从大到小排（第一个是 {names[0]}）")

    print("\n例子 8：搜索量写法（1,200、1.2万）")
    ok(parse_int("1,200") == 1200, "1,200 → 1200")
    ok(parse_int("1.2万") == 12000, "1.2万 → 12000")
    ok(parse_int("3千") == 3000, "3千 → 3000")
    ok(parse_int("abc") is None, "abc → 认不出")

    print("\n例子 9：排名写法（第 5 名、无、空）")
    ok(parse_rank("第 5 名")[0] == 5, "「第 5 名」→ 5")
    ok(parse_rank("无")[0] is None and parse_rank("")[0] is None, "「无」和空 → 没排名")
    ok(parse_rank("#12")[0] == 12, "「#12」→ 12")
    ok(parse_rank("-3")[0] is None, "负数排名（-3）当认不出，不按 3 算")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：重复判定、意图分组、排名分档、覆盖率、词根拆分合并、各类报错、"
          "优先清单筛选和排序都对。")
    return 0


SAMPLE = [
    # (关键词, 搜索量, 竞争度, 当前排名, 落地页, 所属词根)
    ("儿童书包推荐", 1200, "中", 5, "/products/", "儿童书包"),
    ("儿童书包推荐", 1200, "中", 5, "/products/", "儿童书包"),
    ("儿童书包 价格", 800, "低", None, "", "儿童书包"),
    ("儿童书包价格", 800, "低", 12, "/price/", "儿童书包"),
    ("儿童书包怎么选", 500, "低", 3, "/blog/how-to-choose/", "儿童书包"),
    ("儿童书包哪个牌子好", 700, "高", None, "/brand/", "儿童书包"),
    ("儿童书包哪个牌子好", 650, "低", None, "/brand/", "儿童书包"),
    ("儿童书包品牌排行榜", 450, "中", 8, "/brand/rank/", "书包品牌"),
    ("书包品牌排名", 800, "低", None, "/brand/rank/", "书包品牌"),
    ("巴布豆书包", 600, "低", 5, "/brand/babudou/", "书包品牌"),
    ("巴布豆书包价格", 350, "中", None, "/brand/babudou/", "书包品牌"),
    ("小学生书包推荐", 900, "中", 6, "/products/school/", "小学生书包"),
    ("小学生书包尺寸", 300, "低", 15, "/blog/size/", "小学生书包"),
    ("小学生书包怎么背", 200, "低", None, "", "小学生书包"),
    ("小学生书包哪个好", 550, "中", None, "/products/school/", "小学生书包"),
    ("小学生书包怎么选", 620, "低", None, "/blog/how-to-choose/", "小学生书包"),
    ("减负护脊书包", 600, "高", 20, "/products/spine/", "减负护脊书包"),
    ("护脊书包有用吗", 350, "低", 9, "/blog/spine/", "减负护脊书包"),
    ("护脊书包哪个牌子好", 400, "中", None, "/brand/", "减负护脊书包"),
    ("护脊书包哪个牌子好", "", "低", None, "/brand/", "减负护脊书包"),
    ("减负书包推荐", 560, "低", None, "/products/spine/", "减负护脊书包"),
    ("书包清洗方法", 260, "低", 4, "/blog/wash/", "书包清洗"),
    ("书包怎么洗干净", 180, "低", None, "/blog/wash/", "书包清洗"),
    ("书包发霉怎么处理", 120, "低", 30, "/blog/mold/", "书包清洗"),
    ("书包清洗教程", 90, "低", 70, "/blog/wash/", "书包清洗"),
    ("书包尺寸对照表", 220, "低", 7, "/blog/size/", "书包尺寸"),
    ("书包背带怎么调", 110, "低", None, "/blog/strap/", "书包尺寸"),
    ("书包定制", 150, "低", None, "", "书包定制"),
    ("儿童书包厂家", -50, "中", 40, "/factory/", "儿童书包"),
    ("儿童书包厂家直销", 320, "低", 60, "/factory/", "儿童书包"),
    ("儿童书包批发", 420, "极高", None, "/factory/", "儿童书包"),
    ("儿童书包", 1100, "高", 2, "/", "儿童书包 品牌词"),
    ("儿童书包多少钱", 280, "低", 11, "/price/", "儿童书包"),
    ("书包", 2000, "中", 1, "/", "儿童书包"),
    ("儿童书包清洗剂", 60, "低", None, "/blog/wash/", "书包清洗"),
    ("小学生书包品牌推荐", 1300, "低", None, "/brand/", "小学生书包"),
    ("书包品牌大全", 1100, "低", None, "/brand/rank/", "书包品牌"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "关键词表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "关键词表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "关键词表"
    ws["A1"] = "关键词表（示例，关键词和搜索量都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["关键词", "搜索量", "竞争度", "当前排名", "落地页", "所属词根"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([30, 10, 9, 10, 28, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"{len(SAMPLE)} 行、8 个词根；搜索量、竞争度、排名都是编的，别拿去当真实数据。",
        "完全重复 3 组：「儿童书包推荐」「儿童书包哪个牌子好」「护脊书包哪个牌子好」各出现两次；"
        "同义重复：「儿童书包 价格」和「儿童书包价格」。",
        "搜索量为负：「儿童书包厂家」填了 −50；搜索量为空：「护脊书包哪个牌子好」有一行没填。",
        "竞争度不认识：「儿童书包批发」写的是「极高」，不在 高/中/低 里。",
        "缺落地页：「儿童书包 价格」「小学生书包怎么背」「书包定制」没有落地页。",
        "词根 8 个（不加 --root-split 时「儿童书包 品牌词」算一个）：默认上限 30 不报，"
        "加 --max-roots 5 就会报词根超限。",
        "所属词根「儿童书包 品牌词」加了 --root-split 会拆成两个词根。",
        "品牌词：加 --brands 巴布豆 才能分出「找品牌」这一组。",
        "跑 plan 关键词表.xlsx 看分组表、覆盖度、优先做清单；check 关键词表.xlsx 只看体检项。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88

    wb.save(str(out))
    print(f"已存：{out}（关键词 {len(SAMPLE)} 行 + 说明）")
    print("故意留的：完全重复 3 组、同义重复 1 组、搜索量为负 1 个、搜索量为空 1 个、"
          "竞争度不认识 1 个、缺落地页 3 个。")
    print("\n接着跑：plan 关键词表.xlsx　（出分组表、覆盖度表、优先做清单）")
    print("　　　　plan 关键词表.xlsx --brands 巴布豆　（分出品牌组）")
    print("　　　　plan 关键词表.xlsx --root-split　（按空格拆词根）")
    print("　　　　plan 关键词表.xlsx --max-roots 5　（看词根超限）")
    print("　　　　check 关键词表.xlsx　（只看体检项）")
    print("　　　　check（内置例子自检）")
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
    import unicodedata as _u
    if _u.normalize("NFKC", "Ａ１") != "A1":
        ok = False
        print("unicodedata 全半角转换不对，换一个 Python 再试")
    else:
        print("全半角转换用标准库 unicodedata，不用 pandas、numpy。")
    print("这个技能在本机运行：不联网、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="kw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="出分组表、覆盖度表、优先做清单")
    c.add_argument("file", nargs="?", help="关键词表（xlsx/csv）")
    c.add_argument("--sheet", help="关键词表在 Excel 的第几张表")
    c.add_argument("--root-split", action="store_true",
                   help="所属词根按空格和符号拆成多个词根")
    c.add_argument("--brands", help="品牌词，逗号或空格分开；命中的词归到「找品牌」")
    c.add_argument("--max-roots", default=str(MAX_ROOTS),
                   help=f"词根超过多少个报散（默认 {MAX_ROOTS}）")
    c.add_argument("--vol-high", default=str(VOL_HIGH),
                   help=f"搜索量达到多少算高（默认 {VOL_HIGH}，另外取前 20%）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置自检；带文件=只看体检项")
    c.add_argument("file", nargs="?", help="关键词表（xlsx/csv），不带就自检")
    c.add_argument("--sheet", help="关键词表在 Excel 的第几张表")
    c.add_argument("--root-split", action="store_true", help="所属词根按空格和符号拆开")
    c.add_argument("--brands", help="品牌词，逗号或空格分开")
    c.add_argument("--max-roots", default=str(MAX_ROOTS), help=f"词根上限（默认 {MAX_ROOTS}）")

    c = s.add_parser("sample", help="造示例：35 行关键词，含重复、负搜索量、缺落地页")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
