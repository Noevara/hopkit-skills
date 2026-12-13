"""评标打分汇总：读评分表（投标人、评委、评分项、得分，或一行一个投标人×评委的宽表）、评分办法
（评分项、满分、类别 技术/商务/价格）和报价表（投标人、投标报价），技术分和商务分评委 ≥5 人时去掉
一个最高一个最低再平均，价格分按低价优先法或平均价法算，总分排名；查评委打分偏离、超满分、漏打、
无区分度；出《评标汇总.xlsx》和《评标报告.docx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("本汇总只按表里的分数和报价机械计算，评分办法以招标文件为准；评委打分偏离、超满分、漏打要由评标委员会"
            "核实更正并签字确认，推荐中标候选人以评标委员会出具的正式评标报告为准。")

CATS = ("技术", "商务", "价格")

ALIASES = {
    "bidder": ("投标人", "投标单位", "投标人名称", "供应商", "供应商名称", "单位名称", "投标企业", "公司名称", "公司"),
    "judge": ("评委", "评委姓名", "专家", "评审专家", "专家姓名", "评委编号", "评标专家", "评审人"),
    "item": ("评分项", "评分项目", "评分因素", "评审项", "评审因素", "评分内容", "指标", "评分指标", "项目"),
    "score": ("得分", "分数", "评分", "打分", "评分值", "分值得分"),
    "max": ("满分", "分值", "最高分", "标准分", "满分值", "权重分"),
    "cat": ("类别", "类型", "分类", "评分类别", "部分", "评分类型"),
    "quote": ("投标报价", "报价", "投标总价", "报价金额", "投标价", "总报价", "投标金额"),
    "ceiling": ("最高限价", "控制价", "拦标价", "最高投标限价", "招标控制价"),
}


# ---------- 通用 ----------

def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[(][^)]*[)]", "", s)
    return s.replace(":", "")


def norm_name(s):
    """投标人名称归一：全角半角、空格、括号统一"""
    s = unicodedata.normalize("NFKC", str(s or ""))
    return re.sub(r"\s+", "", s).strip()


def clean(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip().replace(",", "").replace("¥", "").replace("元", "")
    s = s.replace("万", "").replace("分", "").replace(" ", "")
    if not s or s in ("-", "—", "/", "无", "缺", "未打", "NA", "N/A"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def is_blank(v):
    return v is None or str(v).strip() == ""


def find_col(headers, role):
    hs = [norm(h) for h in headers]
    for i, h in enumerate(hs):
        if h and h in ALIASES[role]:
            return i
    best = None
    for i, h in enumerate(hs):
        if not h:
            continue
        hit = [a for a in ALIASES[role] if a in h]
        if hit and (best is None or max(map(len, hit)) > best[0]):
            best = (max(map(len, hit)), i)
    return best[1] if best else None


def open_sheets(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            rows = [r for r in rows if any(not is_blank(v) for v in r)]
            if rows:
                out.append((name, rows[:20000]))
        return out
    finally:
        wb.close()


def classify(rows):
    """看前 10 行哪行像表头，判断是评分办法、报价表还是评分表"""
    for i, r in enumerate(rows[:10]):
        c = {k: find_col(r, k) for k in ALIASES}
        if c["item"] is not None and c["max"] is not None and c["bidder"] is None:
            return "method", i, c
        if c["bidder"] is not None and c["judge"] is not None:
            return "score", i, c
        if c["bidder"] is not None and c["quote"] is not None:
            return "quote", i, c
    return None, None, None


def guess_cat(raw, item):
    s = norm(raw)
    for c in CATS:
        if c in s:
            return c
    if "报价" in s or "价" == s:
        return "价格"
    if any(k in s for k in ("资信", "信誉", "业绩", "资质")):
        return "商务"
    if s in ("tech", "technical"):
        return "技术"
    if s in ("business", "commercial"):
        return "商务"
    if s in ("price",):
        return "价格"
    if not s:
        n = norm(item)
        if "价格" in n or "报价" in n:
            return "价格"
        if any(k in n for k in ("商务", "业绩", "资信", "信誉", "资质", "财务")):
            return "商务"
        return "技术"
    return None


# ---------- 读数据 ----------

def load(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv", ".xls") for p in a.files]
    method_rows, quote_rows, score_rows = [], [], []
    srcs = {"method": [], "quote": [], "score": []}
    for f in files:
        for name, rows in open_sheets(f):
            kind, hi, c = classify(rows)
            if not kind:
                continue
            srcs[kind].append(f"{f.name}「{name}」")
            {"method": method_rows, "quote": quote_rows, "score": score_rows}[kind].append((name, rows, hi, c))
    if not score_rows:
        raise hk.UserError("没认出评分表：表头至少要有「投标人」和「评委」两列，"
                           "再加「评分项」「得分」两列（长表），或每个评分项一列（宽表）")
    if not method_rows:
        raise hk.UserError("没认出评分办法：要有一张表，表头是「评分项、满分、类别（技术/商务/价格）」；"
                           "可以和评分表放在同一个 Excel 的另一张表里，也可以单独给一个文件")
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    # 评分办法
    method, order = {}, []
    for name, rows, hi, c in method_rows:
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(k):
                return r[c[k]] if c[k] is not None and c[k] < len(r) else None
            item = clean(g("item"))
            if not item or item in ("合计", "总计", "小计"):
                continue
            mx = to_num(g("max"))
            cat = guess_cat(g("cat"), item)
            if cat is None:
                add("✘", f"评分办法 第 {rn} 行", f"「{item}」的类别写的是「{clean(g('cat'))}」，认不出",
                    "类别只写 技术 / 商务 / 价格 三种之一")
                cat = "技术"
            if mx is None or mx <= 0:
                add("✘", f"评分办法 第 {rn} 行", f"「{item}」的满分是「{clean(g('max'))}」，不是正数",
                    "满分写成数字，比如 20")
                mx = 0.0
            key = norm(item)
            if key in method:
                add("⚠", f"评分办法 第 {rn} 行", f"评分项「{item}」写了两次，按后一次算", "删掉重复的一行")
            else:
                order.append(key)
            method[key] = {"name": item, "max": mx, "cat": cat}
    if not method:
        raise hk.UserError("评分办法表里一个评分项也没读到")
    total_max = sum(m["max"] for m in method.values())
    if abs(total_max - 100) > 1e-6:
        add("⚠", "评分办法", f"满分合计 {total_max:g} 分，不是 100 分",
            "核对招标文件的评分办法，各项满分加起来一般是 100；少了或多了会让总分没法跟别的项目比")
    price_items = [k for k in order if method[k]["cat"] == "价格"]
    price_full = sum(method[k]["max"] for k in price_items)
    if not price_items:
        add("⚠", "评分办法", "没有类别为「价格」的评分项，价格分按 0 算", "评分办法加一行：价格分、满分（如 30）、类别 价格")

    # 报价
    quotes, qname, ceiling = {}, {}, None
    seen_raw = {}
    for name, rows, hi, c in quote_rows:
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(k):
                return r[c[k]] if c[k] is not None and c[k] < len(r) else None
            raw = clean(g("bidder"))
            if not raw:
                continue
            key = norm_name(raw)
            q = to_num(g("quote"))
            cl = to_num(g("ceiling"))
            if cl and ceiling is None:
                ceiling = cl
            if key in seen_raw:
                same = seen_raw[key] == raw
                add("✘", f"报价表 第 {rn} 行",
                    f"投标人「{raw}」和第 {quotes[key]['rn']} 行「{seen_raw[key]}」"
                    + ("是同一个名字，报价写了两遍" if same else "只差空格或全角半角括号，算同一家"),
                    "一家投标人只留一行报价；名称照营业执照统一写法，评分表里也用同一个写法")
                if q is not None:
                    quotes[key]["q"] = q
                continue
            seen_raw[key] = raw
            qname[key] = raw
            quotes[key] = {"q": q, "rn": rn, "raw": clean(g("quote"))}
    if a.ceiling is not None:
        ceiling = a.ceiling

    # 评分
    scores = {}       # (bidder, judge, item) -> value
    bidders, judges = {}, {}
    extra_items = {}
    for name, rows, hi, c in score_rows:
        head = rows[hi]
        long = c["item"] is not None and c["score"] is not None
        item_cols = []
        if not long:
            skip = {c[k] for k in ("bidder", "judge", "quote", "ceiling") if c[k] is not None}
            for j, h in enumerate(head):
                if j in skip or is_blank(h):
                    continue
                hn = norm(h)
                if hn in ("序号", "编号", "备注", "说明", "合计", "总分", "小计", "签字", "评委签字", "技术分合计", "商务分合计"):
                    continue
                item_cols.append((j, clean(h)))
            if not item_cols:
                raise hk.UserError(f"评分表「{name}」只有投标人和评委两列：宽表要每个评分项一列；"
                                   "长表要有「评分项」「得分」两列")
        for rn, r in enumerate(rows[hi + 1:], hi + 2):
            def g(j):
                return r[j] if j is not None and j < len(r) else None
            braw, jraw = clean(g(c["bidder"])), clean(g(c["judge"]))
            if not braw and not jraw:
                continue
            if not braw or not jraw:
                add("✘", f"评分表「{name}」第 {rn} 行", "投标人或评委空着，这行没法算", "补上投标人和评委")
                continue
            bk = norm_name(braw)
            bidders.setdefault(bk, braw)
            judges.setdefault(jraw, len(judges))
            pairs = [(clean(g(c["item"])), g(c["score"]))] if long else [(h, g(j)) for j, h in item_cols]
            for iname, val in pairs:
                if not iname:
                    continue
                ik = norm(iname)
                if ik not in method:
                    extra_items.setdefault(iname, []).append(rn)
                    continue
                if method[ik]["cat"] == "价格":
                    continue
                if is_blank(val):
                    continue
                v = to_num(val)
                where = f"评分表「{name}」第 {rn} 行"
                if v is None:
                    add("✘", where, f"{braw} / {jraw} /「{iname}」的得分「{clean(val)}」不是数字", "改成数字")
                    continue
                key = (bk, jraw, ik)
                if key in scores:
                    add("⚠", where, f"{braw} / {jraw} /「{iname}」打了两次分，按后一次算", "删掉重复的那行")
                scores[key] = (v, where)
    for iname, rns in extra_items.items():
        add("✘", "评分表", f"评分项「{iname}」不在评分办法里（{len(rns)} 处，第 {rns[0]} 行起），没算进总分",
            "要么评分办法里补上这一项和满分，要么改成办法里的名字，要么删掉这一列")

    for key in quotes:
        if key not in bidders:
            add("⚠", f"报价表 第 {quotes[key]['rn']} 行", f"「{qname[key]}」有报价，评分表里没有它",
                "确认是不是名称写法不一致，或者这家没进入详细评审")
            bidders.setdefault(key, qname[key])
    return {"method": method, "order": order, "total_max": total_max, "price_full": price_full,
            "quotes": quotes, "ceiling": ceiling, "scores": scores, "bidders": bidders,
            "judges": sorted(judges, key=judges.get), "prob": prob, "srcs": srcs, "files": files}


# ---------- 计算 ----------

def trimmed(vals, trim):
    """返回（平均, 去掉的最高值下标集合, 去掉的最低值下标集合）"""
    n = len(vals)
    if not n:
        return None, set(), set()
    if trim <= 0 or n < 2 * trim + 3:
        return sum(vals) / n, set(), set()
    idx = sorted(range(n), key=lambda i: vals[i])
    lo, hi = set(idx[:trim]), set(idx[-trim:])
    kept = [vals[i] for i in range(n) if i not in lo and i not in hi]
    return sum(kept) / len(kept), hi, lo


def compute(d, a):
    method, order, scores = d["method"], d["order"], d["scores"]
    judges, bidders = d["judges"], d["bidders"]
    prob = d["prob"]

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    # 超满分、负数
    for (bk, jd, ik), (v, where) in scores.items():
        mx = method[ik]["max"]
        if v < 0:
            add("✘", where, f"{bidders[bk]} / {jd} /「{method[ik]['name']}」得分 {v:g}，是负数",
                "得分不能为负，请评委核实更正")
        elif v > mx + 1e-9:
            add("✘", where, f"{bidders[bk]} / {jd} /「{method[ik]['name']}」得分 {v:g}，超过满分 {mx:g}",
                "请评委核实更正；照现在的数算总分会偏高")

    judged_items = [k for k in order if method[k]["cat"] != "价格"]
    scored_bidders = sorted({bk for bk, _, _ in scores}, key=lambda k: list(bidders).index(k))
    # 漏打
    miss = {}
    for bk in scored_bidders:
        for jd in judges:
            got = [ik for ik in judged_items if (bk, jd, ik) in scores]
            if not got and not any((bk, jd, x) in scores for x in judged_items):
                lack = judged_items
            else:
                lack = [ik for ik in judged_items if (bk, jd, ik) not in scores]
            if lack:
                miss[(bk, jd)] = lack
                add("✘", "评分表", f"{jd} 没给「{bidders[bk]}」打「{'、'.join(method[k]['name'] for k in lack)}」",
                    "请评委补打；没补之前，这位评委对这家这一类的分不参与平均")

    res = {}
    matrix = []   # 评委打分矩阵行
    for bk in scored_bidders:
        r = {"bk": bk, "name": bidders[bk], "item": {}, "cat": {c: 0.0 for c in CATS}, "removed": {}, "n_judge": {}}
        for cat in ("技术", "商务"):
            items = [k for k in judged_items if method[k]["cat"] == cat]
            if not items:
                continue
            if a.trim_on == "item":
                tot = 0.0
                for ik in items:
                    js = [jd for jd in judges if (bk, jd, ik) in scores]
                    vals = [scores[(bk, jd, ik)][0] for jd in js]
                    m, hi, lo = trimmed(vals, a.trim)
                    r["item"][ik] = m
                    r["removed"][ik] = ({js[i] for i in hi}, {js[i] for i in lo})
                    r["n_judge"][ik] = len(js)
                    tot += m or 0
                r["cat"][cat] = tot
            else:
                js = [jd for jd in judges if all((bk, jd, ik) in scores for ik in items)]
                sums = [sum(scores[(bk, jd, ik)][0] for ik in items) for jd in js]
                m, hi, lo = trimmed(sums, a.trim)
                r["cat"][cat] = m or 0.0
                rm_hi, rm_lo = {js[i] for i in hi}, {js[i] for i in lo}
                r["removed"][cat] = (rm_hi, rm_lo)
                r["n_judge"][cat] = len(js)
                kept = [jd for jd in js if jd not in rm_hi and jd not in rm_lo]
                for ik in items:
                    r["item"][ik] = (sum(scores[(bk, jd, ik)][0] for jd in kept) / len(kept)) if kept else None
        res[bk] = r
        for jd in judges:
            row = {"bk": bk, "judge": jd, "vals": {}, "cat": {}, "flags": []}
            for ik in judged_items:
                row["vals"][ik] = scores.get((bk, jd, ik), (None,))[0]
            for cat in ("技术", "商务"):
                items = [k for k in judged_items if method[k]["cat"] == cat]
                vs = [row["vals"][k] for k in items]
                row["cat"][cat] = sum(vs) if items and all(v is not None for v in vs) else None
                if a.trim_on == "sum" and cat in r["removed"]:
                    h, lo = r["removed"][cat]
                    if jd in h:
                        row["flags"].append(f"{cat}去最高")
                    if jd in lo:
                        row["flags"].append(f"{cat}去最低")
            if a.trim_on == "item":
                for ik in judged_items:
                    if ik in r["removed"]:
                        h, lo = r["removed"][ik]
                        if jd in h:
                            row["flags"].append(f"{method[ik]['name']}去最高")
                        if jd in lo:
                            row["flags"].append(f"{method[ik]['name']}去最低")
            vs = list(row["vals"].values())
            row["total"] = sum(vs) if vs and all(v is not None for v in vs) else None
            matrix.append(row)

    # 偏离
    devs = []
    for bk in scored_bidders:
        rows = [m for m in matrix if m["bk"] == bk and m["total"] is not None]
        for m in rows:
            others = [x["total"] for x in rows if x is not m]
            if not others:
                continue
            avg = sum(others) / len(others)
            if avg <= 0:
                continue
            diff = (m["total"] - avg) / avg
            m["dev"] = diff
            if abs(diff) > a.dev:
                devs.append({"bk": bk, "judge": m["judge"], "score": m["total"], "others": avg, "diff": diff})
                add("·", "评委偏离", f"{m['judge']} 给「{bidders[bk]}」打 {m['total']:g} 分，其他评委平均 {avg:.2f}，"
                    f"{'高' if diff > 0 else '低'} {abs(diff):.1%}", "请评委说明打分理由并在评分表上签字确认")
    flat = []
    if len(scored_bidders) >= 2:
        for jd in judges:
            ts = [m["total"] for m in matrix if m["judge"] == jd]
            if all(t is not None for t in ts) and len(set(ts)) == 1:
                flat.append(jd)
                add("·", "评委区分度", f"{jd} 给 {len(ts)} 家投标人都打了 {ts[0]:g} 分，没有区分度",
                    "请评委核实是否认真评审；必要时按招标文件规定处理")

    # 价格分
    pr = price_scores(d, a, scored_bidders)
    for bk in scored_bidders:
        res[bk]["cat"]["价格"] = pr[bk]["score"]
        res[bk]["price"] = pr[bk]
        res[bk]["total"] = sum(res[bk]["cat"].values())
    ranked = sorted(res.values(), key=lambda r: (not r["price"]["valid"], -round(r["total"], 6),
                                                 -round(r["price"]["score"], 6), r["name"]))
    n = 0
    for r in ranked:
        if r["price"]["valid"]:
            n += 1
            r["rank"] = n
        else:
            r["rank"] = None
    return {"res": res, "ranked": ranked, "matrix": matrix, "devs": devs, "flat": flat,
            "miss": miss, "price": pr, "judged_items": judged_items, "bidders": scored_bidders}


def price_scores(d, a, bks):
    quotes, ceiling, full = d["quotes"], d["ceiling"], d["price_full"]
    prob = d["prob"]
    out = {}
    for bk in bks:
        q = quotes.get(bk, {}).get("q")
        note, valid = "", True
        if bk not in quotes:
            valid, note = False, "报价表里没有"
            prob.append(("✘", "报价表", f"「{d['bidders'][bk]}」没有报价", "报价表补上这一家的投标报价"))
        elif q is None:
            valid, note = False, "报价缺失"
            prob.append(("✘", f"报价表 第 {quotes[bk]['rn']} 行", f"「{d['bidders'][bk]}」的报价「{quotes[bk]['raw']}」空着或不是数字",
                         "填上开标一览表上的投标报价"))
        elif q <= 0:
            valid, note = False, "报价不是正数"
            prob.append(("✘", f"报价表 第 {quotes[bk]['rn']} 行", f"「{d['bidders'][bk]}」报价 {q:g}，不是正数", "核对开标一览表"))
        elif ceiling is not None and q > ceiling + 1e-9:
            valid, note = False, f"超最高限价 {ceiling:g}"
            prob.append(("✘", f"报价表 第 {quotes[bk]['rn']} 行",
                         f"「{d['bidders'][bk]}」报价 {q:g}，超过最高限价 {ceiling:g}",
                         "按招标文件一般作无效投标处理；本汇总不给价格分、不进入推荐名单"))
        out[bk] = {"q": q, "valid": valid, "note": note, "score": 0.0, "dev": None}
    vq = [out[bk]["q"] for bk in bks if out[bk]["valid"]]
    base = None
    if vq:
        if a.price == "base":
            base = min(vq)
        else:
            base = sum(vq) / len(vq) * (1 - a.down)
    for bk in bks:
        o = out[bk]
        if not o["valid"] or base is None or full <= 0:
            continue
        if a.price == "base":
            o["score"] = base / o["q"] * full
            o["dev"] = (o["q"] - base) / base
        else:
            pct = (o["q"] - base) / base * 100
            o["dev"] = pct / 100
            ded = pct * a.high if pct > 0 else -pct * a.low
            o["score"] = max(0.0, full - ded)
    return {"rows": out, "base": base, "n_valid": len(vq), "avg": (sum(vq) / len(vq)) if vq else None,
            "min": min(vq) if vq else None, **out}


# ---------- 文字 ----------

def f2(x):
    return "—" if x is None else f"{x:.2f}"


def price_rule(a, d):
    full = d["price_full"]
    if a.price == "base":
        s = f"低价优先法：评标基准价 = 有效报价中的最低价；价格分 = 评标基准价 ÷ 投标报价 × {full:g}"
    else:
        s = (f"平均价法：评标基准价 = 有效报价平均值 × (1 − {a.down:g})；报价等于基准价得 {full:g} 分，"
             f"每高 1% 扣 {a.high:g} 分、每低 1% 扣 {a.low:g} 分，最低 0 分")
    if d["ceiling"] is not None:
        s += f"；超过最高限价 {d['ceiling']:g} 的报价无效，不参与基准价、不得价格分"
    return s


def trim_rule(a):
    if a.trim <= 0:
        return "技术分、商务分取全部评委的算术平均（--trim 0，不去最高最低）"
    unit = "每个评分项" if a.trim_on == "item" else "每位评委给的技术分合计、商务分合计"
    return (f"{unit}在评委 ≥ {2 * a.trim + 3} 人时去掉 {a.trim} 个最高、{a.trim} 个最低，其余取算术平均；"
            f"评委不足 {2 * a.trim + 3} 人时直接取平均；漏打的评委这一类不参与平均")


# ---------- Excel ----------

def write_xlsx(out, d, c, a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")
    method, judged = d["method"], c["judged_items"]

    wb = Workbook()

    def sheet(ws, title, notes, head, rows, widths=None):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        for i, t in enumerate(notes, 2):
            ws.cell(i, 1, t)
        hr = 2 + len(notes) + 1
        for j, h in enumerate(head, 1):
            x = ws.cell(hr, j, h)
            x.font = Font(bold=True)
            x.fill = head_fill
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, hr + 1):
            for j, v in enumerate(r, 1):
                x = ws.cell(i, j, round(v, 2) if isinstance(v, float) else v)
                if isinstance(v, float):
                    x.number_format = "0.00"
        for j, h in enumerate(head, 1):
            w = (widths or {}).get(j) or max(8, min(40, max([len(str(h)) * 2] + [len(str(r[j - 1])) * 1.6 for r in rows if j - 1 < len(r)] + [0])))
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(hr + 1, 2)
        return hr

    # 1 总分排名
    ws = wb.active
    ws.title = "总分排名"
    rows = []
    for r in c["ranked"]:
        rows.append([r["rank"] if r["rank"] else "—", r["name"], r["cat"]["技术"], r["cat"]["商务"], r["cat"]["价格"],
                     r["total"], r["price"]["q"] if r["price"]["q"] is not None else "—",
                     "推荐中标候选人" if r["rank"] and r["rank"] <= 3 else (r["price"]["note"] or "")])
    hr = sheet(ws, "评标总分排名", [
        f"评分办法：满分合计 {d['total_max']:g}（技术 {sum(m['max'] for m in method.values() if m['cat'] == '技术'):g}、"
        f"商务 {sum(m['max'] for m in method.values() if m['cat'] == '商务'):g}、价格 {d['price_full']:g}）",
        "去高去低：" + trim_rule(a), "价格分：" + price_rule(a, d),
        "总分 = 技术分 + 商务分 + 价格分；同分时价格分高的在前；报价无效的不排名", DISCLAIM],
        ["排名", "投标人", "技术分", "商务分", "价格分", "总分", "投标报价", "说明"], rows, {2: 30, 8: 22})
    for i, r in enumerate(c["ranked"], hr + 1):
        if r["rank"] and r["rank"] <= 3:
            for j in range(1, 9):
                ws.cell(i, j).fill = green
        elif not r["rank"]:
            for j in range(1, 9):
                ws.cell(i, j).fill = grey

    # 2 各项得分明细
    ws = wb.create_sheet("各项得分明细")
    head = ["投标人"] + [f"{method[k]['name']}（{method[k]['cat']} {method[k]['max']:g}）" for k in judged] + \
           ["技术分", "商务分", "价格分", "总分"]
    rows = []
    for r in c["ranked"]:
        rows.append([r["name"]] + [r["item"].get(k) if r["item"].get(k) is not None else "—" for k in judged]
                    + [r["cat"]["技术"], r["cat"]["商务"], r["cat"]["价格"], r["total"]])
    sheet(ws, "各项得分明细", ["每项是去掉最高最低后（或全部）评委的平均分；"
                           + ("按合计去高去低时，各项平均用的是保留下来的评委，所以各项加起来正好等于技术分/商务分" if a.trim_on == "sum" else "每项各自去高去低")],
          head, rows, {1: 30})

    # 3 价格分计算
    ws = wb.create_sheet("价格分计算")
    pr = c["price"]
    rows = []
    for r in sorted(c["ranked"], key=lambda r: (r["price"]["q"] is None, r["price"]["q"] or 0)):
        p = r["price"]
        rows.append([r["name"], p["q"] if p["q"] is not None else "—", "有效" if p["valid"] else "无效（" + p["note"] + "）",
                     pr["base"] if p["valid"] and pr["base"] is not None else "—",
                     f"{p['dev']:+.2%}" if p["dev"] is not None else "—", p["score"]])
    notes = [price_rule(a, d), f"有效报价 {pr['n_valid']} 家；最低 {f2(pr['min'])}，平均 {f2(pr['avg'])}；评标基准价 {f2(pr['base'])}",
             f"价格满分 {d['price_full']:g}" + (f"；最高限价 {d['ceiling']:g}" if d["ceiling"] is not None else "；没给最高限价（--ceiling 或报价表「最高限价」列）")]
    hr = sheet(ws, "价格分计算", notes, ["投标人", "投标报价", "是否有效", "评标基准价", "相对基准价", "价格分"], rows, {1: 30, 3: 24})

    # 4 评委打分矩阵
    ws = wb.create_sheet("评委打分矩阵")
    head = ["投标人", "评委"] + [f"{method[k]['name']}（{method[k]['max']:g}）" for k in judged] + ["技术合计", "商务合计", "合计", "偏离其他评委", "去高去低"]
    rows, fills = [], []
    for r in c["ranked"]:
        for m in (x for x in c["matrix"] if x["bk"] == r["bk"]):
            rows.append([r["name"], m["judge"]] + [m["vals"][k] if m["vals"][k] is not None else "漏打" for k in judged]
                        + [m["cat"].get("技术") if m["cat"].get("技术") is not None else "—",
                           m["cat"].get("商务") if m["cat"].get("商务") is not None else "—",
                           m["total"] if m["total"] is not None else "—",
                           f"{m['dev']:+.1%}" if m.get("dev") is not None else "—", "、".join(m["flags"])])
            fills.append(m)
    hr = sheet(ws, "评委打分矩阵", ["红：超满分、负数或漏打；黄：和其他评委平均差超过 "
                                  f"{a.dev:.0%}；灰字列「去高去低」写明这位评委的哪一类分被去掉"], head, rows, {1: 28})
    for i, m in enumerate(fills, hr + 1):
        for j, k in enumerate(judged, 3):
            v = m["vals"][k]
            if v is None or v < 0 or v > method[k]["max"] + 1e-9:
                ws.cell(i, j).fill = red
        if m.get("dev") is not None and abs(m["dev"]) > a.dev:
            ws.cell(i, len(judged) + 6).fill = yellow

    # 5 评委偏离分析
    ws = wb.create_sheet("评委偏离分析")
    rows = []
    for jd in d["judges"]:
        ms = [m for m in c["matrix"] if m["judge"] == jd]
        ds = [m["dev"] for m in ms if m.get("dev") is not None]
        n_over = sum(1 for m in ms for k in judged if m["vals"][k] is not None and (m["vals"][k] > method[k]["max"] + 1e-9 or m["vals"][k] < 0))
        n_miss = sum(len(v) for (bk, j), v in c["miss"].items() if j == jd)
        n_dev = sum(1 for x in ds if abs(x) > a.dev)
        ts = [m["total"] for m in ms if m["total"] is not None]
        rows.append([jd, len(ms), f"{statistics.mean(ds):+.1%}" if ds else "—", f"{max(ds, key=abs):+.1%}" if ds else "—",
                     n_dev, n_over, n_miss, "是" if jd in c["flat"] else "",
                     round(statistics.pstdev(ts), 2) if len(ts) >= 2 else "—"])
    hr = sheet(ws, "评委偏离分析", [f"偏离 = (这位评委给某家的合计 − 其他评委给这家的平均) ÷ 其他评委平均；超过 ±{a.dev:.0%} 标出",
                                "无区分度：给所有投标人打的合计都一样"],
               ["评委", "评了几家", "平均偏离", "最大偏离", f"偏离超 {a.dev:.0%} 次数", "超满分/负数", "漏打项数", "无区分度", "合计分标准差"], rows)
    r0 = hr + len(rows) + 2
    ws.cell(r0, 1, "偏离明细").font = Font(bold=True)
    for j, h in enumerate(["评委", "投标人", "该评委合计", "其他评委平均", "偏离"], 1):
        x = ws.cell(r0 + 1, j, h)
        x.font, x.fill = Font(bold=True), head_fill
    for i, dv in enumerate(sorted(c["devs"], key=lambda x: -abs(x["diff"])), r0 + 2):
        for j, v in enumerate([dv["judge"], d["bidders"][dv["bk"]], dv["score"], round(dv["others"], 2), f"{dv['diff']:+.1%}"], 1):
            ws.cell(i, j, v).fill = yellow
    if d["prob"]:
        ws = wb.create_sheet("数据问题")
        sheet(ws, "数据问题", ["✘ 必须改；⚠ 留意；· 请评委核实"], ["级别", "位置", "问题", "怎么改"],
              [list(p) for p in d["prob"]], {2: 22, 3: 60, 4: 50})
    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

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
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                cell = t.cell(i, j)
                cell.width = Cm(widths[j])
                cell.paragraphs[0].text = ""
                self.run(cell.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        self.p(after=4)
        return t


def write_docx(out, d, c, a):
    doc = Doc()
    method = d["method"]
    doc.p("评标报告", 20, "黑体", True, center=True, after=10)
    doc.h("一、项目信息")
    doc.table(None, [["项目名称", "（待填）"], ["项目编号", "（待填）"], ["招标人", "（待填）"], ["招标代理机构", "（待填）"],
                     ["开标时间", "（待填）"], ["评标地点", "（待填）"],
                     ["评标委员会", f"共 {len(d['judges'])} 人：" + "、".join(d["judges"])],
                     ["投标人", f"共 {len(c['bidders'])} 家"]], [4, 12])
    doc.h("二、评分办法")
    doc.table(["评分项", "类别", "满分"], [[method[k]["name"], method[k]["cat"], f"{method[k]['max']:g}"] for k in d["order"]]
              + [["合计", "", f"{d['total_max']:g}"]], [8, 4, 4])
    doc.p("去高去低：" + trim_rule(a), 10.5)
    doc.p("价格分：" + price_rule(a, d), 10.5)
    doc.p("总分 = 技术分 + 商务分 + 价格分，按总分从高到低排名；总分相同时价格分高者优先。", 10.5)
    doc.h("三、评审结果")
    doc.table(["排名", "投标人", "技术分", "商务分", "价格分", "总分", "投标报价"],
              [[r["rank"] or "—", r["name"], f2(r["cat"]["技术"]), f2(r["cat"]["商务"]), f2(r["cat"]["价格"]),
                f2(r["total"]), "—" if r["price"]["q"] is None else f"{r['price']['q']:g}"] for r in c["ranked"]],
              [1.3, 5.2, 1.9, 1.9, 1.9, 1.9, 2.1])
    bad = [r for r in c["ranked"] if not r["rank"]]
    if bad:
        doc.p("报价无效、未参与排名：" + "；".join(f"{r['name']}（{r['price']['note']}）" for r in bad), 10.5)
    doc.h("四、推荐中标候选人")
    top = [r for r in c["ranked"] if r["rank"]][:3]
    for i, r in enumerate(top, 1):
        doc.p(f"第{'一二三'[i - 1]}中标候选人：{r['name']}，总分 {f2(r['total'])}，投标报价 {r['price']['q']:g}。", 11)
    if not top:
        doc.p("没有有效投标人，无法推荐。", 11)
    doc.h("五、评委打分偏离说明")
    if c["devs"]:
        doc.table(["评委", "投标人", "该评委合计", "其他评委平均", "偏离"],
                  [[x["judge"], d["bidders"][x["bk"]], f"{x['score']:g}", f2(x["others"]), f"{x['diff']:+.1%}"]
                   for x in sorted(c["devs"], key=lambda x: -abs(x["diff"]))], [2.5, 5.5, 2.6, 2.8, 2.6])
    else:
        doc.p(f"没有评委对某家投标人的合计分偏离其他评委平均超过 {a.dev:.0%}。", 10.5)
    if c["flat"]:
        doc.p("给所有投标人打分完全相同（无区分度）的评委：" + "、".join(c["flat"]) + "。", 10.5)
    others = [p for p in d["prob"] if p[0] == "✘"]
    if others:
        doc.p("数据问题（需评标委员会核实更正）：", 10.5, bold=True)
        for p in others[:30]:
            doc.p(f"· {p[1]}：{p[2]}", 10)
    doc.p("上述偏离由相关评委书面说明理由，评标委员会讨论后确认。", 10.5)
    doc.h("六、评标委员会签字")
    doc.table(None, [[j, ""] for j in d["judges"]], [5, 11])
    doc.p(DISCLAIM, 9, color=(120, 120, 120))
    doc.d.save(str(out))


# ---------- 命令 ----------

def check_args(a):
    if a.trim < 0:
        raise hk.UserError("--trim 不能是负数：0 不去，1 去一个最高一个最低")
    if not 0 <= a.down < 1:
        raise hk.UserError("--down 是下浮率，写 0 到 1 之间的小数，比如 0.05 表示下浮 5%")
    if a.dev <= 0:
        raise hk.UserError("--dev 写正的小数，比如 0.2 表示 20%")
    if a.high < 0 or a.low < 0:
        raise hk.UserError("--high / --low 不能是负数")
    if a.ceiling is not None and a.ceiling <= 0:
        raise hk.UserError("--ceiling 最高限价要是正数")


def cmd_summary(a):
    check_args(a)
    d = load(a)
    c = compute(d, a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xo = hk.new_path(out_dir / "评标汇总.xlsx")
    write_xlsx(xo, d, c, a)
    do = hk.new_path(out_dir / "评标报告.docx")
    write_docx(do, d, c, a)
    print("读表：评分表 " + "、".join(d["srcs"]["score"]) + "；评分办法 " + "、".join(d["srcs"]["method"])
          + "；报价 " + ("、".join(d["srcs"]["quote"]) or "（没有）"))
    print(f"投标人 {len(c['bidders'])} 家，评委 {len(d['judges'])} 人，评分项 {len(d['order'])} 个（满分合计 {d['total_max']:g}）")
    print("去高去低：" + trim_rule(a))
    print("价格分：" + price_rule(a, d))
    print(f"评标基准价 {f2(c['price']['base'])}（有效报价 {c['price']['n_valid']} 家）")
    print("\n排名：")
    for r in c["ranked"]:
        print(f"  {r['rank'] or '—':>2}  {r['name']}　技术 {f2(r['cat']['技术'])}　商务 {f2(r['cat']['商务'])}　"
              f"价格 {f2(r['cat']['价格'])}　总分 {f2(r['total'])}" + (f"　{r['price']['note']}" if r["price"]["note"] else ""))
    top = [r["name"] for r in c["ranked"] if r["rank"]][:3]
    print("\n推荐中标候选人：" + ("、".join(top) if top else "无"))
    nb = sum(1 for p in d["prob"] if p[0] == "✘")
    print(f"评委偏离超 {a.dev:.0%}：{len(c['devs'])} 处；无区分度评委：{'、'.join(c['flat']) or '无'}；✘ 数据问题 {nb} 条"
          + ("（先跑 check 看清楚，改好再出正式结果）" if nb else ""))
    print(f"\n已生成：{xo}\n已生成：{do}")
    return 0


def cmd_check(a):
    check_args(a)
    d = load(a)
    c = compute(d, a)
    prob = d["prob"]
    print(f"评标数据检查：投标人 {len(c['bidders'])} 家，评委 {len(d['judges'])} 人，评分项 {len(d['order'])} 个")
    for lv, text in (("✘", "必须改：不改的话总分和排名不对"), ("⚠", "留意"), ("·", "请评委核实")):
        items = [p for p in prob if p[0] == lv]
        print(f"\n{lv} {text}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items, 1):
            print(f"  {i}. [{where}] {what}")
            print(f"     怎么改：{fix}")
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"\n合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 summary 出正式结果。" if nb else "✘ 没有；可以跑 summary。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "评标数据.xlsx")
    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")

    def put(ws, rows):
        for r in rows:
            ws.append(r)
        for x in ws[1]:
            x.font, x.fill = Font(bold=True), fill
        for col in "ABCDEFGHIJ":
            ws.column_dimensions[col].width = 16
        ws.column_dimensions["A"].width = 28

    ws = wb.active
    ws.title = "评分办法"
    put(ws, [["评分项", "满分", "类别"], ["技术方案", 20, "技术"], ["实施计划", 15, "技术"], ["质量与售后", 15, "技术"],
             ["类似业绩", 10, "商务"], ["企业资信", 10, "商务"], ["价格分", 30, "价格"]])
    bid = ["华建工程有限公司", "中联（北京）科技有限公司", "江南信息技术股份有限公司", "鼎盛建设集团有限公司", "远航系统集成有限公司"]
    judges = ["评委1", "评委2", "评委3", "评委4", "评委5"]
    base = {  # 技术方案, 实施计划, 质量与售后, 类似业绩, 企业资信
        bid[0]: [17, 12, 12, 8, 8], bid[1]: [16, 13, 12, 9, 8], bid[2]: [15, 11, 11, 7, 9],
        bid[3]: [18, 13, 13, 8, 7], bid[4]: [13, 10, 10, 6, 7]}
    jitter = [[0, 0, 1, 0, 0], [1, 1, 0, 1, 0], [-1, 0, -1, 0, 1], [1, -1, 0, -1, 0], [0, 1, 0, 0, -1]]
    ws = wb.create_sheet("评分表")
    rows = [["投标人", "评委", "技术方案", "实施计划", "质量与售后", "类似业绩", "企业资信", "服务承诺"]]
    for bi, b in enumerate(bid):
        for ji, j in enumerate(judges):
            v = [max(0, x + jitter[(bi + ji) % 5][k]) for k, x in enumerate(base[b])]
            if ji == 3:          # 评委4 给每家都打一样的分：无区分度
                v = [15, 12, 12, 8, 8]
            rows.append([b, j] + v + [3 if bi % 2 == 0 else None])
    rows[1 + 0 * 5 + 1][2] = 22             # 问题：华建 / 评委2 技术方案 22 > 满分 20
    rows[1 + 2 * 5 + 2][4] = None           # 问题：江南 / 评委3 质量与售后漏打
    rows[1 + 4 * 5 + 4][2:7] = [20, 15, 15, 10, 10]   # 问题：远航 / 评委5 打满分，偏离其他评委
    put(ws, rows)
    ws = wb.create_sheet("报价表")
    put(ws, [["投标人", "投标报价（万元）", "最高限价（万元）"], [bid[0], 468.0, 500], ["中联(北京)科技有限公司", 455.5, None],
             [bid[2], 432.0, None], [bid[3], 520.0, None], [bid[4], 398.0, None],
             ["中联（北京） 科技有限公司", 455.5, None]])
    wb.save(str(out))
    print(f"已生成：{out}")
    print("三张表：评分办法（6 项，技术 50 / 商务 20 / 价格 30）、评分表（宽表，5 家 × 5 位评委）、报价表（最高限价 500 万）")
    print("故意埋了 6 处问题：")
    print("  1. 华建 / 评委2「技术方案」打 22 分，超过满分 20")
    print("  2. 江南 / 评委3「质量与售后」漏打")
    print("  3. 评分表多了一列「服务承诺」，评分办法里没有")
    print("  4. 鼎盛报价 520 万，超过最高限价 500 万")
    print("  5. 报价表里「中联(北京)科技有限公司」和「中联（北京） 科技有限公司」重名（只差括号和空格）")
    print("  6. 评委4 给 5 家都打一样的分（无区分度）；另外评委5 给远航打满分，偏离其他评委")
    print("\n接着跑：check 评标数据.xlsx　和　summary 评标数据.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    for mod, pip, use in (("openpyxl", "openpyxl", "读写 Excel"), ("docx", "python-docx", "写 Word 报告")):
        try:
            m = __import__(mod)
            print(f"{pip} {getattr(m, '__version__', '')}：能{use}")
        except ImportError:
            ok = False
            print(f"{pip} 没装（{use}要用）：运行 pip install -r requirements.txt")
    try:
        mod = Path(getattr(hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"公共库 hk_route 有问题：{e}")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, help_text in (("summary", "评标汇总：出 评标汇总.xlsx 和 评标报告.docx"),
                            ("check", "查数据：超满分、负数、漏打、评分项不在办法里、满分合计、报价、重名")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("files", nargs="+", help="评分表、评分办法、报价表（可以是同一个 Excel 的几张表，也可以分开几个文件）")
        c.add_argument("--trim", type=int, default=1, help="去掉几个最高几个最低，默认 1；0 不去")
        c.add_argument("--trim-on", choices=("sum", "item"), default="sum",
                       help="sum：按每位评委的技术分合计、商务分合计去高去低（默认）；item：每个评分项分别去")
        c.add_argument("--price", choices=("base", "avg"), default="base", help="base 低价优先法（默认）；avg 平均价法")
        c.add_argument("--down", type=float, default=0.0, help="平均价法的下浮率，默认 0，如 0.05")
        c.add_argument("--high", type=float, default=1.0, help="平均价法：每高于基准价 1%% 扣几分，默认 1")
        c.add_argument("--low", type=float, default=0.5, help="平均价法：每低于基准价 1%% 扣几分，默认 0.5")
        c.add_argument("--ceiling", type=float, help="最高限价（和报价同一单位）；不给就用报价表「最高限价」列")
        c.add_argument("--dev", type=float, default=0.2, help="评委偏离阈值，默认 0.2（20%%）")
        if name == "summary":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例：评标数据.xlsx（评分办法、评分表、报价表），故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"summary": cmd_summary, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
