"""绩效考核汇总：读指标表（指标、权重、评分人类型、满分）和评分表（被考核人、评分人、评分人类型
上级/同事/自评/下级、各指标分），按评分人类型权重加权（缺某类按剩余比例归一），查漏评、超范围、
离群打分、全给满分、自评明显高于他评，按比例强制分布出等级；出考核汇总 Excel 和每人一页的结果单 Word。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import statistics
import sys
import unicodedata
from datetime import date
from pathlib import Path

import hk_route as hk

TYPES = ["上级", "同事", "自评", "下级"]
DEF_W = {"上级": 60, "同事": 20, "自评": 10, "下级": 10}
DEF_DIST = [("S", 10), ("A", 20), ("B", 50), ("C", 15), ("D", 5)]
FULL = 100.0
Z_LIMIT = 2.0
SELF_GAP = 10.0
HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"

TYPE_ALIAS = {
    "上级": ("上级", "直属上级", "领导", "主管", "上级领导", "经理", "上级评", "上级评分", "直接上级"),
    "同事": ("同事", "同级", "平级", "同事评", "同事互评", "互评", "协作方", "同级同事"),
    "自评": ("自评", "本人", "自己", "自我评价", "自我评分", "个人自评"),
    "下级": ("下级", "下属", "下级评", "团队成员", "直接下级"),
}
ALL_WORDS = ("全部", "所有", "全体", "都评", "全", "")

I_ALIASES = {
    "ind": ("指标", "指标名称", "考核指标", "考核项", "考核项目", "评分项"),
    "w": ("权重", "指标权重", "权重%", "占比", "比重"),
    "types": ("评分人类型", "评分人", "评价人类型", "谁来评", "适用评分人", "评分主体"),
    "full": ("满分", "最高分", "分值", "满分值"),
}
S_ALIASES = {
    "ee": ("被考核人", "被评人", "被评价人", "被考核者", "考核对象", "姓名", "员工"),
    "er": ("评分人", "评价人", "打分人", "评分者", "评委"),
    "type": ("评分人类型", "评价人类型", "评分类型", "评分关系", "关系", "类型"),
    "dept": ("部门", "被考核人部门", "所属部门"),
    "ind": ("指标", "考核指标", "考核项"),
    "score": ("分数", "得分", "评分", "打分"),
}
R_ALIASES = {"ee": S_ALIASES["ee"], "er": S_ALIASES["er"], "type": S_ALIASES["type"]}
EXCLUDE = ("合计", "小计", "总计", "平均")


# ---------- 读表 ----------

def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return unicodedata.normalize("NFKC", str(v)).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = cell(v).replace(",", "").replace("%", "").replace("分", "")
    if not s or s in ("-", "—", "/", "无", "未评"):
        return None
    try:
        return float(s)
    except ValueError:
        return "bad"


def detect(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role, al in aliases.items():
        for i, h in enumerate(hs):
            if i not in used and h and h in al:
                found[role] = i
                used.add(i)
                break
    for role, al in aliases.items():
        if role in found:
            continue
        best = None
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in al if len(a) > 1 and a in h]
            if hit and (best is None or max(map(len, hit)) > best[0]):
                best = (max(map(len, hit)), i)
        if best:
            found[role] = best[1]
            used.add(best[1])
    return found


def find_header(rows, aliases, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(r, aliases)
        if not all(k in cols for k in need):
            continue
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def read_tables(f):
    suf = f.suffix.lower()
    if suf in (".csv", ".tsv", ".txt"):
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suf == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = [(n, [list(r) for r in wb[n].iter_rows(values_only=True)][:20000]) for n in wb.sheetnames]
        return [t for t in out if t[1]]
    finally:
        wb.close()


def norm_type(s):
    s = norm(s)
    for t, al in TYPE_ALIAS.items():
        if s in al:
            return t
    for t, al in TYPE_ALIAS.items():
        if any(a in s for a in al if len(a) > 1):
            return t
    return None


def parse_types(s):
    s = cell(s)
    if norm(s) in ALL_WORDS:
        return list(TYPES), []
    out, bad = [], []
    for x in re.split(r"[/、,，;；\s+]+", s):
        if not x:
            continue
        t = norm_type(x)
        (out if t else bad).append(t or x)
    return list(dict.fromkeys(out)), bad


def pick(tables, aliases, need, prefer, sheet=None, skip=()):
    best = None
    for name, rows in tables:
        if sheet and name != sheet:
            continue
        if name in skip:
            continue
        h, cols = find_header(rows, aliases, need)
        if h is None:
            continue
        sc = len(cols) + (5 if any(p in name for p in prefer) else 0)
        if best is None or sc > best[0]:
            best = (sc, name, rows, h, cols)
    return best


def load(a):
    """返回 dict：指标、评分记录、应评关系、问题"""
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".tsv", ".txt", ".xls")
    tables = read_tables(f)
    itabs = tables
    if getattr(a, "indicators", None):
        itabs = read_tables(hk.need_file(a.indicators, ".xlsx", ".xlsm", ".csv"))
    prob = []

    def add(lv, kind, where, what, fix):
        prob.append({"lv": lv, "kind": kind, "where": where, "what": what, "fix": fix})

    ib = pick(itabs, I_ALIASES, ["ind", "w"], ("指标",))
    if not ib:
        raise hk.UserError("没找到指标表：要一张表带「指标、权重」两列（可选「评分人类型」「满分」），"
                           "放在评分 Excel 的另一张表里，或者用 --indicators 指标.xlsx")
    _, iname, rows, h, cols = ib
    inds = []
    for ri in range(h + 1, len(rows)):
        r = rows[ri] or []

        def g(k):
            return r[cols[k]] if k in cols and cols[k] < len(r) else None
        nm = cell(g("ind"))
        if not nm or any(t in nm for t in EXCLUDE):
            continue
        w = to_num(g("w"))
        ts, badt = parse_types(g("types")) if "types" in cols else (list(TYPES), [])
        full = to_num(g("full")) if "full" in cols else None
        if w in (None, "bad") or w < 0:
            add("✘", "结构", f"指标表第 {ri + 1} 行「{nm}」", f"权重「{cell(g('w'))}」不是非负数字", "写 30、20 这样的数字（百分比）")
            w = 0.0
        if badt:
            add("✘", "结构", f"指标表第 {ri + 1} 行「{nm}」", f"评分人类型认不出：{'、'.join(badt)}",
                "写 上级 / 同事 / 自评 / 下级，多个用 / 隔开，全都评写 全部")
        if not ts:
            ts = list(TYPES)
        if full == "bad" or (isinstance(full, float) and full <= 0):
            add("✘", "结构", f"指标表第 {ri + 1} 行「{nm}」", "满分不是正数", "写 100、10、5 这样的数字")
            full = None
        inds.append({"name": nm, "w": w, "types": ts, "full": full or a.full, "row": ri + 1})
    if not inds:
        raise hk.UserError(f"指标表「{iname}」里一个指标也没读到")
    names = [i["name"] for i in inds]
    for n in set(names):
        if names.count(n) > 1:
            add("✘", "结构", f"指标「{n}」", f"指标重名 {names.count(n)} 次", "改成不同名字")
    tw = sum(i["w"] for i in inds)
    if tw <= 0:
        raise hk.UserError("指标权重加起来是 0：至少给一个指标写权重")
    if abs(tw - 100) > 0.01 and abs(tw - 1) > 0.0001:
        add("⚠", "结构", "指标表", f"指标权重合计 {tw:g}，不是 100", "按比例归一化后照算；想精确就改成合计 100")

    skip = {iname} if itabs is tables else set()
    sb = pick(tables, S_ALIASES, ["ee", "er"], ("评分", "打分"), getattr(a, "sheet", None), skip)
    if not sb:
        raise hk.UserError("没找到评分表：要一张表带「被考核人、评分人、评分人类型」和各指标分数列")
    _, sname, rows, h, cols = sb
    head = [cell(x) for x in rows[h]]
    nidx = {norm(n): k for k, n in enumerate(names)}
    long = "ind" in cols and "score" in cols
    icol = {}
    if not long:
        for j, x in enumerate(head):
            k = nidx.get(norm(x))
            if k is not None and j not in cols.values():
                icol[k] = j
        miss = [names[k] for k in range(len(names)) if k not in icol]
        if not icol:
            raise hk.UserError(f"评分表「{sname}」里没有和指标表对上的分数列：表头要写指标名（{'、'.join(names[:4])}…）")
        for m in miss:
            add("✘", "结构", f"评分表「{sname}」", f"没有指标「{m}」这一列", "在评分表里加这一列，表头和指标表一字不差")
        extra = [x for j, x in enumerate(head) if x and j not in icol.values() and j not in cols.values()
                 and to_num(x) is None and x not in ("序号", "备注", "说明", "评语")]
        if extra:
            add("⚠", "结构", f"评分表「{sname}」", f"这些列不是指标表里的指标，没算：{'、'.join(extra)}",
                "是指标就把名字改成和指标表一致")
    if "type" not in cols:
        add("⚠", "结构", f"评分表「{sname}」", "没有「评分人类型」列", "评分人和被考核人同名的按自评，其余都按上级算；建议加这一列")
    recs = {}
    order = []
    for ri in range(h + 1, len(rows)):
        r = rows[ri] or []

        def g(j):
            return r[j] if j is not None and j < len(r) else None
        ee = re.sub(r"\s+", "", cell(g(cols["ee"])))
        er = re.sub(r"\s+", "", cell(g(cols["er"])))
        if not ee and not er:
            continue
        if any(t in ee for t in EXCLUDE):
            continue
        where = f"评分表第 {ri + 1} 行"
        if not ee or not er:
            add("✘", "数据", where, "被考核人或评分人是空的", "补上姓名")
            continue
        traw = cell(g(cols.get("type")))
        t = norm_type(traw) if traw else None
        if not t:
            t = "自评" if ee == er else "上级"
            if "type" in cols:
                add("✘", "数据", where, f"评分人类型「{traw}」认不出，暂按「{t}」算", "写 上级 / 同事 / 自评 / 下级")
        if t == "自评" and ee != er:
            add("⚠", "数据", where, f"类型写的自评，但评分人「{er}」不是被考核人「{ee}」", "核对类型或姓名")
        if t != "自评" and ee == er:
            add("⚠", "数据", where, f"{ee} 给自己打分，但类型写的是「{t}」，按自评算", "改成 自评")
            t = "自评"
        key = (ee, er, t)
        if key not in recs:
            recs[key] = {"ee": ee, "er": er, "type": t, "dept": cell(g(cols.get("dept"))),
                         "scores": {}, "raw": {}, "rows": []}
            order.append(key)
        elif not long:
            add("✘", "数据", where, f"{er} 给 {ee} 的{t}评分重复了（之前在第 {recs[key]['rows'][0]} 行）",
                "删掉多余的一行；现在按后一行覆盖")
        rec = recs[key]
        rec["rows"].append(ri + 1)
        if long:
            k = nidx.get(norm(g(cols["ind"])))
            if k is None:
                add("⚠", "结构", where, f"指标「{cell(g(cols['ind']))}」不在指标表里，没算", "改成指标表里的名字")
                continue
            pairs = [(k, g(cols["score"]))]
        else:
            pairs = [(k, g(j)) for k, j in icol.items()]
        for k, v in pairs:
            ind = inds[k]
            if t not in ind["types"]:
                if to_num(v) not in (None,):
                    add("·", "数据", where, f"「{ind['name']}」不归{t}评，这一格没算", "指标表里改评分人类型，或者删掉这格")
                continue
            x = to_num(v)
            rec["raw"][k] = cell(v)
            if x is None:
                continue
            if x == "bad":
                rec.setdefault("bad", set()).add(k)
                add("✘", "超范围", where, f"{er}→{ee}「{ind['name']}」写的是「{cell(v)}」，不是数字", "改成数字；没评就留空")
                continue
            if x < 0 or x > ind["full"]:
                rec.setdefault("bad", set()).add(k)
                add("✘", "超范围", where, f"{er}→{ee}「{ind['name']}」{x:g} 分，超出 0–{ind['full']:g}",
                    "改成范围内的分；这一格先不算")
                continue
            rec["scores"][k] = x
    records = [recs[k] for k in order]
    if not records:
        raise hk.UserError(f"评分表「{sname}」读到表头，但下面一行评分也没有")

    rel = None
    rb = pick(tables, R_ALIASES, ["ee", "er", "type"], ("关系", "应评", "评分人名单"), None, {sname, iname})
    if rb and rb[1] != sname and any(p in rb[1] for p in ("关系", "应评", "名单")):
        _, rname, rrows, rh, rcols = rb
        rel = []
        for ri in range(rh + 1, len(rrows)):
            r = rrows[ri] or []
            ee = re.sub(r"\s+", "", cell(r[rcols["ee"]] if rcols["ee"] < len(r) else ""))
            er = re.sub(r"\s+", "", cell(r[rcols["er"]] if rcols["er"] < len(r) else ""))
            t = norm_type(cell(r[rcols["type"]] if rcols["type"] < len(r) else ""))
            if ee and er and t:
                rel.append((ee, er, t))
        rel = list(dict.fromkeys(rel))
    return {"file": f, "sheet": sname, "isheet": iname, "rsheet": rb[1] if rel is not None else None,
            "inds": inds, "records": records, "rel": rel, "prob": prob, "long": long}


# ---------- 计算 ----------

def parse_kv(s, keys, what):
    out = {}
    for x in re.split(r"[,，;；\s]+", s.strip()):
        if not x:
            continue
        m = re.fullmatch(r"(.+?)[=:：](\d+(?:\.\d+)?)%?", x)
        if not m:
            raise hk.UserError(f"{what}要写成 {'、'.join(f'{k}=数字' for k in keys[:2])} 这样：{x}")
        k = m.group(1).strip()
        if what == "--weights":
            k = norm_type(k) or k
        if k not in keys and what == "--weights":
            raise hk.UserError(f"--weights 只认 上级、同事、自评、下级：{k}")
        out[k] = float(m.group(2))
    return out


def type_weights(a):
    w = dict(DEF_W)
    if a.weights:
        w.update(parse_kv(a.weights, TYPES, "--weights"))
    return w


def dist_plan(a):
    if not a.dist:
        return list(DEF_DIST)
    out = [(k, v) for k, v in parse_kv(a.dist, [], "--dist").items()]
    if not out:
        raise hk.UserError("--dist 写成 S=10,A=20,B=50,C=15,D=5")
    if abs(sum(v for _, v in out) - 100) > 0.01:
        raise hk.UserError(f"--dist 比例加起来是 {sum(v for _, v in out):g}，要等于 100")
    return out


def weighted(rec, inds, t):
    """一条评分（某评分人对某人）按指标权重折成百分制；只算这一类型该评的、评了的指标"""
    ks = [k for k, i in enumerate(inds) if t in i["types"] and i["w"] > 0 and k in rec["scores"]]
    tw = sum(inds[k]["w"] for k in ks)
    if not ks or tw <= 0:
        return None
    return sum(inds[k]["w"] * rec["scores"][k] / inds[k]["full"] * 100 for k in ks) / tw


def compute(D, tw):
    inds, records = D["inds"], D["records"]
    people = list(dict.fromkeys(r["ee"] for r in records))
    if D["rel"]:
        people = list(dict.fromkeys(people + [x[0] for x in D["rel"]]))
    dept = {}
    for r in records:
        if r["dept"]:
            dept.setdefault(r["ee"], r["dept"])
    res = []
    for p in people:
        rs = [r for r in records if r["ee"] == p]
        ts = {}
        ind_avg = {}
        for t in TYPES:
            sub = [r for r in rs if r["type"] == t]
            # 每个指标：该类型评分人平均（百分制）
            avg = {}
            for k, i in enumerate(inds):
                if t not in i["types"]:
                    continue
                xs = [r["scores"][k] / i["full"] * 100 for r in sub if k in r["scores"]]
                if xs:
                    avg[k] = sum(xs) / len(xs)
            ks = [k for k in avg if inds[k]["w"] > 0]
            wsum = sum(inds[k]["w"] for k in ks)
            if ks and wsum > 0:
                ts[t] = sum(inds[k]["w"] * avg[k] for k in ks) / wsum
                ind_avg[t] = avg
        used = {t: tw.get(t, 0) for t in ts if tw.get(t, 0) > 0}
        tot_w = sum(used.values())
        total = sum(used[t] * ts[t] for t in used) / tot_w if tot_w else None
        others = {t: tw.get(t, 0) for t in ts if t != "自评" and tw.get(t, 0) > 0}
        ow = sum(others.values())
        other = sum(others[t] * ts[t] for t in others) / ow if ow else None
        res.append({"name": p, "dept": dept.get(p, ""), "ts": ts, "used": used, "total": total,
                    "other": other, "ind_avg": ind_avg,
                    "n": {t: sum(1 for r in rs if r["type"] == t and weighted(r, inds, t) is not None) for t in TYPES}})
    return res


def missing(D, res, tw):
    """应评未评：有关系表就按关系表；没有就要求每人有自评、至少一个上级（权重>0 的类型）"""
    inds, records = D["inds"], D["records"]
    have = {(r["ee"], r["er"], r["type"]): r for r in records}
    out = []
    if D["rel"]:
        for ee, er, t in D["rel"]:
            r = have.get((ee, er, t))
            need = [k for k, i in enumerate(inds) if t in i["types"]]
            if r is None:
                out.append((ee, er, t, "整份没评", len(need)))
            else:
                lack = [inds[k]["name"] for k in need if k not in r["scores"] and k not in r.get("bad", ())]
                if lack:
                    out.append((ee, er, t, "缺指标：" + "、".join(lack), len(lack)))
        rel = set(D["rel"])
        extra = [(r["ee"], r["er"], r["type"]) for r in records if (r["ee"], r["er"], r["type"]) not in rel]
        return out, extra
    for r in records:
        need = [k for k, i in enumerate(inds) if r["type"] in i["types"]]
        lack = [inds[k]["name"] for k in need if k not in r["scores"] and k not in r.get("bad", ())]
        if lack and len(lack) < len(need):
            out.append((r["ee"], r["er"], r["type"], "缺指标：" + "、".join(lack), len(lack)))
        elif lack:
            out.append((r["ee"], r["er"], r["type"], "整行空着", len(lack)))
    for p in res:
        for t in ("自评", "上级"):
            if t not in {r["type"] for r in records}:
                continue
            if tw.get(t, 0) > 0 and not any(r["ee"] == p["name"] and r["type"] == t for r in records):
                out.append((p["name"], "—", t, f"没有{t}评分", 0))
    return out, []


def rater_analysis(D, z_limit):
    """对每条他评：偏差 = 这条分 − 同一被考核人其他他评的平均；
    评分人的偏差用「去掉他本人后」所有偏差的标准差衡量，|z|>阈值记一次离群；
    超过一半的人离群记为离群评分人。全给满分：评了 ≥2 人、每个该评的指标都是满分。"""
    inds, records = D["inds"], D["records"]
    rows = []
    for r in records:
        if r["type"] == "自评":
            continue
        s = weighted(r, inds, r["type"])
        if s is None:
            continue
        oth = [weighted(x, inds, x["type"]) for x in records
               if x["ee"] == r["ee"] and x["type"] != "自评" and x is not r]
        oth = [x for x in oth if x is not None]
        dev = s - sum(oth) / len(oth) if oth else None
        rows.append({"er": r["er"], "ee": r["ee"], "type": r["type"], "score": s, "dev": dev, "rec": r})
    raters = list(dict.fromkeys(x["er"] for x in rows))
    out = []
    for er in raters:
        mine = [x for x in rows if x["er"] == er]
        rest = [x["dev"] for x in rows if x["er"] != er and x["dev"] is not None]
        sd = statistics.pstdev(rest) if len(rest) >= 3 else None
        flags = []
        for x in mine:
            x["z"] = (x["dev"] / sd) if (sd and x["dev"] is not None) else None
            if x["z"] is not None and abs(x["z"]) > z_limit:
                flags.append(x)
        fullmark = len(mine) >= 2 and all(
            all(x["rec"]["scores"].get(k) == inds[k]["full"] for k, i in enumerate(inds) if x["type"] in i["types"])
            for x in mine)
        devs = [x["dev"] for x in mine if x["dev"] is not None]
        mark = []
        if len(mine) >= 2 and len(flags) * 2 > len(mine):
            mark.append(f"离群：{len(flags)}/{len(mine)} 人偏离超过 {z_limit:g} 个标准差")
        out.append({"er": er, "types": "、".join(dict.fromkeys(x["type"] for x in mine)), "n": len(mine),
                    "avg": sum(x["score"] for x in mine) / len(mine),
                    "dev": sum(devs) / len(devs) if devs else None, "sd": sd,
                    "nflag": len(flags), "full": fullmark,
                    "mark": "；".join(mark + ([f"全给满分（{len(mine)} 人）"] if fullmark else [])), "items": mine})
    return out


def assign_grades(res, plan, tiebreak_note=True):
    """最大余数法把比例取整成人数（合计 = 总人数）；按总分排，同分依次比上级分、他评分；
    仍同分且卡在等级线上的整组同等级：归到离计划累计人数更近的一侧，一样近归较高等级。"""
    ok = [p for p in res if p["total"] is not None]
    n = len(ok)
    raw = [n * v / 100 for _, v in plan]
    cnt = [int(math.floor(x)) for x in raw]
    left = n - sum(cnt)
    for i in sorted(range(len(plan)), key=lambda i: (-(raw[i] - cnt[i]), i))[:left]:
        cnt[i] += 1

    def key(p):
        return (-round(p["total"], 2), -round(p["ts"].get("上级", -1), 2), -round(p["other"] or -1, 2))
    ok.sort(key=lambda p: (key(p), p["name"]))
    for i, p in enumerate(ok):
        p["rank"] = 1 + sum(1 for q in ok if key(q) < key(p))
    bounds = []
    c = 0
    for x in cnt:
        c += x
        bounds.append(c)
    pos, ties = 0, []
    for g, (name, _) in enumerate(plan):
        end = max(bounds[g], pos)
        if g == len(plan) - 1:
            end = n
        if 0 < end < n and end > pos and key(ok[end]) == key(ok[end - 1]):
            lo = end
            while lo > pos and key(ok[lo - 1]) == key(ok[end]):
                lo -= 1
            hi = end
            while hi < n and key(ok[hi]) == key(ok[end - 1]):
                hi += 1
            new = hi if (hi - bounds[g]) <= (bounds[g] - lo) or lo == pos else lo
            ties.append(f"{name}/{plan[g + 1][0]} 线上 {hi - lo} 人同分（{ok[lo]['total']:.2f}），整组归 "
                        f"{name if new == hi else plan[g + 1][0]}；累计比计划{'多' if new > bounds[g] else '少'} "
                        f"{abs(new - bounds[g])} 人，由后面等级吸收")
            end = new
        for p in ok[pos:end]:
            p["grade"] = name
        pos = end
    for p in res:
        if p["total"] is None:
            p["grade"], p["rank"] = "—", None
    actual = [sum(1 for p in ok if p["grade"] == name) for name, _ in plan]
    return ok, cnt, actual, ties


# ---------- 汇总问题 ----------

def analyse(D, a):
    tw = type_weights(a)
    res = compute(D, tw)
    miss, extra = missing(D, res, tw)
    ra = rater_analysis(D, a.z)
    prob = list(D["prob"])

    def add(lv, kind, where, what, fix):
        prob.append({"lv": lv, "kind": kind, "where": where, "what": what, "fix": fix})
    for ee, er, t, what, _ in miss:
        add("✘", "漏评", f"{er}→{ee}（{t}）", what, "找评分人补评；补不了的这一类按剩余类型权重归一（会在结果单上写明）")
    for ee, er, t in extra:
        add("⚠", "数据", f"{er}→{ee}（{t}）", "评分关系表里没有这一对，照算", "核对关系表或删掉这行")
    for r in ra:
        if r["full"]:
            add("⚠", "全给满分", f"评分人 {r['er']}（{r['types']}）", f"给 {r['n']} 人的每个指标都是满分",
                "满分没有区分度，和评分人确认；确属敷衍可删掉他的行后重算")
        if r["nflag"] * 2 > r["n"] and r["n"] >= 2:
            add("⚠", "离群", f"评分人 {r['er']}（{r['types']}）",
                f"{r['nflag']}/{r['n']} 人偏离超过 {a.z:g} 个标准差" + (f"；平均比别人{'高' if (r['dev'] or 0) > 0 else '低'} {abs(r['dev'] or 0):.1f} 分" if r["dev"] is not None else ""),
                "和评分人确认打分口径；确属失真可在评分表删掉他的行后重算")
    norm_map = {}
    for p in res:
        s = p["ts"].get("自评")
        if s is not None and p["other"] is not None and s - p["other"] > a.self_gap:
            add("⚠", "自评偏高", p["name"], f"自评 {s:.1f}，他评 {p['other']:.1f}，高 {s - p['other']:.1f} 分",
                "面谈时对一下事实依据；自评只占 {:g}% 权重".format(tw.get("自评", 0)))
        if p["total"] is None:
            add("✘", "漏评", p["name"], "一条有效评分都没有，算不出总分", "补评分")
        lack = [t for t in TYPES if tw.get(t, 0) > 0 and t not in p["ts"]]
        if lack and p["total"] is not None:
            norm_map.setdefault("、".join(lack), []).append(p["name"])
    for k, v in norm_map.items():
        add("·", "归一", f"{len(v)} 人", f"没有{k}评分，按其余类型权重归一：{'、'.join(v)}", "如果应该有，去补评")
    for r in D["records"]:
        if r["type"] == "自评" and r["ee"] not in {x["ee"] for x in D["records"] if x["type"] != "自评"}:
            add("⚠", "数据", r["ee"], "只有自评，没有任何他评", "补上级或同事评分")
    return tw, res, miss, ra, prob


def dump_prob(prob):
    for tag, title in (("✘", "必须处理"), ("⚠", "留意"), ("·", "说明")):
        items = [p for p in prob if p["lv"] == tag]
        print(f"{tag} {title}（{len(items)}）")
        kinds = list(dict.fromkeys(p["kind"] for p in items))
        n = 0
        for k in kinds:
            for p in [x for x in items if x["kind"] == k]:
                n += 1
                if n > 60:
                    continue
                print(f"  {n}. [{p['kind']}] {p['where']}　{p['what']}")
                if tag != "·":
                    print(f"     怎么改：{p['fix']}")
        if n > 60:
            print(f"  …还有 {n - 60} 条，见 Excel「问题」页")


def f1(x):
    return None if x is None else round(x, 2)


# ---------- 输出 ----------

def write_xlsx(out, D, tw, res, ok, plan, cnt, actual, ties, ra, prob):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    inds = D["inds"]
    wb = Workbook()

    def sheet(ws, head, rows, widths, top=None):
        r0 = 1
        if top:
            for line in top:
                ws.cell(r0, 1, line).font = Font(color="666666")
                r0 += 1
            r0 += 0
        for j, h in enumerate(head, 1):
            c = ws.cell(r0, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=HEAD_FILL)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, r0 + 1):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if isinstance(v, float):
                    c.number_format = "0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(r0 + 1, 2)
        return r0

    ws = wb.active
    ws.title = "总表"
    flags = {}
    for p in prob:
        if p["kind"] in ("自评偏高", "归一", "漏评"):
            nm = p["where"].split("→")[-1].split("（")[0] if "→" in p["where"] else p["where"]
            flags.setdefault(nm, []).append(p["kind"])
    used_t = [t for t in TYPES if any(t in p["ts"] for p in res)]
    head = ["排名", "被考核人", "部门"] + [f"{t}分" for t in used_t] + ["他评分", "加权总分", "等级", "实际权重", "提示"]
    rows = []
    for p in sorted(res, key=lambda p: (p["rank"] is None, p["rank"] or 0, p["name"])):
        tot = sum(p["used"].values())
        rows.append([p["rank"], p["name"], p["dept"]] + [f1(p["ts"].get(t)) for t in used_t]
                    + [f1(p["other"]), f1(p["total"]), p["grade"],
                       " ".join(f"{t}{v / tot * 100:.0f}%" for t, v in p["used"].items()) if tot else "",
                       "、".join(dict.fromkeys(flags.get(p["name"], [])))])
    top = [f"权重：" + "、".join(f"{t} {tw.get(t, 0):g}%" for t in TYPES) + "；缺某类评分的按剩余类型比例归一。分数都折成百分制。"]
    r0 = sheet(ws, head, rows, [6, 10, 12] + [9] * len(used_t) + [9, 10, 6, 28, 20], top)
    gi = head.index("等级") + 1
    for i in range(r0 + 1, r0 + 1 + len(rows)):
        if ws.cell(i, len(head)).value:
            ws.cell(i, len(head)).fill = PatternFill("solid", fgColor=WARN_FILL)
        ws.cell(i, gi).font = Font(bold=True)

    ws = wb.create_sheet("明细")
    head = ["行号", "被考核人", "评分人", "类型"] + [i["name"] for i in inds] + ["本条折算分", "偏离他人", "z", "标记"]
    zmap = {(x["ee"], x["er"], x["type"]): x for r in ra for x in r["items"]}
    rows = []
    for r in D["records"]:
        z = zmap.get((r["ee"], r["er"], r["type"]))
        mk = []
        if r.get("bad"):
            mk.append("有超范围分")
        need = [k for k, i in enumerate(inds) if r["type"] in i["types"]]
        if any(k not in r["scores"] and k not in r.get("bad", ()) for k in need):
            mk.append("缺指标")
        if z and z.get("z") is not None and abs(z["z"]) > a_z:
            mk.append("离群")
        rows.append([",".join(map(str, r["rows"])), r["ee"], r["er"], r["type"]]
                    + [r["scores"].get(k, ("不评" if r["type"] not in i["types"] else (r["raw"].get(k) or None)))
                       for k, i in enumerate(inds)]
                    + [f1(weighted(r, inds, r["type"])), f1(z["dev"]) if z else None,
                       f1(z.get("z")) if z else None, "、".join(mk)])
    sheet(ws, head, rows, [7, 10, 10, 6] + [10] * len(inds) + [10, 9, 7, 16],
          ["本条折算分 = 这位评分人给的各指标分折成百分制，按指标权重加权（只算该类型要评的指标）。偏离他人 = 本条 − 同一被考核人其他他评的平均。"])

    ws = wb.create_sheet("评分人分析")
    sheet(ws, ["评分人", "类型", "评了几人", "平均给分", "平均偏离他人", "参照标准差", f"|z|>{a_z:g} 人数", "全给满分", "标记"],
          [[r["er"], r["types"], r["n"], f1(r["avg"]), f1(r["dev"]), f1(r["sd"]), r["nflag"],
            "是" if r["full"] else "", r["mark"]] for r in sorted(ra, key=lambda r: (not r["mark"], r["er"]))],
          [10, 10, 8, 9, 11, 10, 10, 8, 40],
          ["自评不进这张表。离群：评了 2 人以上、超过一半的人偏离超过阈值（标准差用去掉本人后的全部他评偏离算）。"])

    ws = wb.create_sheet("分布对比")
    rows = []
    for (g, v), c, x in zip(plan, cnt, actual):
        ss = [p["total"] for p in ok if p["grade"] == g]
        rows.append([g, v / 100, round(len(ok) * v / 100, 2), c, x, (x / len(ok)) if ok else 0,
                     f"{min(ss):.2f}–{max(ss):.2f}" if ss else "—"])
    rows.append(["合计", sum(v for _, v in plan) / 100, len(ok), sum(cnt), sum(actual), 1 if ok else 0, ""])
    r0 = sheet(ws, ["等级", "计划比例", "按比例人数", "取整后人数", "实际人数", "实际比例", "总分区间"], rows,
               [8, 10, 12, 12, 10, 10, 16],
               ["取整：最大余数法（先取整数部分，余下的名额按小数部分从大到小补），合计正好等于总人数。",
                "排序：加权总分（保留 2 位）从高到低；同分比上级分，再比他评分；仍同分的整组进同一等级：卡在等级线上时整组归到离计划人数更近的一侧，一样近归较高等级。"]
               + ties)
    for i in range(r0 + 1, r0 + 1 + len(rows)):
        ws.cell(i, 2).number_format = "0%"
        ws.cell(i, 6).number_format = "0.0%"

    ws = wb.create_sheet("问题")
    sheet(ws, ["级别", "类别", "位置", "问题", "怎么改"],
          [[p["lv"], p["kind"], p["where"], p["what"], p["fix"]] for p in prob], [6, 9, 26, 50, 44])
    for i in range(2, len(prob) + 2):
        if ws.cell(i, 1).value == "✘":
            ws.cell(i, 1).fill = PatternFill("solid", fgColor=BAD_FILL)

    ws = wb.create_sheet("指标")
    sheet(ws, ["指标", "权重", "归一后", "满分", "谁来评"],
          [[i["name"], i["w"], i["w"] / sum(x["w"] for x in inds), i["full"], "、".join(i["types"])] for i in inds],
          [20, 8, 8, 8, 24])
    for i in range(2, len(inds) + 2):
        ws.cell(i, 3).number_format = "0.0%"
    wb.save(str(out))


a_z = Z_LIMIT


def write_docx(out, D, tw, res, title, prob):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    inds = D["inds"]
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.left_margin = sec.right_margin = Cm(2.2)

    def run(p, text, size=10.5, bold=False, font="宋体", color=None):
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def para(text="", size=10.5, bold=False, center=False, font="宋体", after=3, color=None):
        p = d.add_paragraph()
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.space_before = Pt(0)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            run(p, text, size, bold, font, color)
        return p

    def table(head, rows, widths):
        t = d.add_table(rows=len(rows) + 1, cols=len(head))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate([head] + rows):
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                run(c.paragraphs[0], v, 9.5, i == 0, "黑体" if i == 0 else "宋体")
        para(after=2)

    byname = {}
    for p in prob:
        m = re.search(r"→(.+?)（", p["where"])
        byname.setdefault(m.group(1) if m else p["where"], []).append(p)
    n_all = len([p for p in res if p["total"] is not None])
    people = sorted(res, key=lambda p: (p["rank"] is None, p["rank"] or 0, p["name"]))
    for idx, p in enumerate(people):
        para(title, 16, True, True, "黑体", 2)
        para(f"被考核人：{p['name']}" + (f"　　部门：{p['dept']}" if p["dept"] else ""), 11, after=6)
        if p["total"] is None:
            para("没有有效评分，算不出总分。请补评后重算。", 11, True, color=(180, 0, 0))
        else:
            para(f"加权总分 {p['total']:.2f}　　等级 {p['grade']}　　排名 {p['rank']}/{n_all}", 13, True, after=6)
        tot = sum(p["used"].values())
        rows = []
        for t in TYPES:
            if tw.get(t, 0) <= 0 and t not in p["ts"]:
                continue
            s = p["ts"].get(t)
            rows.append([t, f"{tw.get(t, 0):g}%", f"{p['used'][t] / tot * 100:.1f}%" if t in p["used"] and tot else "—",
                         p["n"][t], f"{s:.2f}" if s is not None else "未评",
                         f"{p['used'][t] / tot * s:.2f}" if s is not None and t in p["used"] and tot else "—"])
        para("一、按评分人类型", 11, True, font="黑体")
        table(["评分人类型", "设定权重", "实际权重", "评分人数", "该类得分", "折合"], rows, [2.6, 2.2, 2.2, 2.2, 2.6, 2.4])
        para("二、按指标（各类评分人平均，百分制）", 11, True, font="黑体")
        ts_used = [t for t in TYPES if t in p["ind_avg"]]
        rows = []
        for k, i in enumerate(inds):
            rows.append([i["name"], f"{i['w']:g}"] + [
                (f"{p['ind_avg'][t][k]:.1f}" if k in p["ind_avg"][t] else ("—" if t not in i["types"] else "缺"))
                for t in ts_used])
        if ts_used:
            w0 = 16.6 - 4.2 - 1.6
            table(["指标", "权重"] + ts_used, rows, [4.2, 1.6] + [w0 / len(ts_used)] * len(ts_used))
        notes = []
        if p["ts"].get("自评") is not None and p["other"] is not None:
            gap = p["ts"]["自评"] - p["other"]
            notes.append(f"自评 {p['ts']['自评']:.1f}，他评 {p['other']:.1f}，"
                         + (f"自评高 {gap:.1f} 分。" if gap >= 0.05 else f"自评低 {-gap:.1f} 分。" if gap <= -0.05 else "两者一致。"))
        lack = [t for t in TYPES if tw.get(t, 0) > 0 and t not in p["ts"]]
        if lack:
            notes.append(f"没有{'、'.join(lack)}评分，总分按其余类型权重归一计算。")
        for q in byname.get(p["name"], []):
            if q["kind"] in ("漏评", "超范围"):
                notes.append(f"{q['where']}：{q['what']}")
        para("三、说明", 11, True, font="黑体")
        for x in notes or ["无。"]:
            para("· " + x, 10)
        para("算法：各类评分人对每个指标取平均并折成百分制，按指标权重得该类得分；再按评分人类型权重加权，"
             "缺某类时按剩余比例归一。等级按强制分布比例确定。", 9, color=(110, 110, 110), after=10)
        para("被考核人确认：____________　　上级确认：____________　　日期：____________", 10.5, after=0)
        if idx < len(people) - 1:
            d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.save(str(out))


# ---------- 命令 ----------

def cmd_score(a):
    global a_z
    a_z = a.z
    D = load(a)
    plan = dist_plan(a)
    tw, res, miss, ra, prob = analyse(D, a)
    ok, cnt, actual, ties = assign_grades(res, plan)
    od = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    fx = hk.new_path(od / "考核汇总.xlsx")
    fd = hk.new_path(od / "个人结果单.docx")
    write_xlsx(fx, D, tw, res, ok, plan, cnt, actual, ties, ra, prob)
    write_docx(fd, D, tw, res, a.title or "绩效考核结果单", prob)

    print(f"读表：{D['file'].name}　指标「{D['isheet']}」{len(D['inds'])} 个，评分「{D['sheet']}」{len(D['records'])} 条"
          + (f"，应评关系「{D['rsheet']}」{len(D['rel'])} 对" if D["rel"] else "，没有应评关系表（按每人要有自评和上级查漏评）"))
    print("类型权重：" + "、".join(f"{t} {tw.get(t, 0):g}%" for t in TYPES) + "；缺某类按剩余比例归一")
    print(f"\n一、总分排名（{len(ok)} 人）")
    for p in ok:
        print(f"  {p['rank']:>2}. {p['name']}　{p['total']:.2f}　{p['grade']}　"
              + " ".join(f"{t}{p['ts'][t]:.1f}" for t in TYPES if t in p["ts"]))
    for p in res:
        if p["total"] is None:
            print(f"   —  {p['name']}　没有有效评分")
    print("\n二、强制分布")
    for (g, v), c, x in zip(plan, cnt, actual):
        print(f"  {g}　计划 {v:g}% → {len(ok) * v / 100:.2f} 人 → 取整 {c}　实际 {x}")
    print(f"  合计：取整 {sum(cnt)} = 实际 {sum(actual)} = 总人数 {len(ok)}")
    for t in ties:
        print("  ⚠ " + t)
    print("\n三、要处理的")
    kinds = {}
    for p in prob:
        kinds[(p["lv"], p["kind"])] = kinds.get((p["lv"], p["kind"]), 0) + 1
    for (lv, k), n in sorted(kinds.items(), key=lambda x: "✘⚠·".index(x[0][0])):
        print(f"  {lv} {k} {n} 条")
    for p in prob:
        if p["kind"] in ("漏评", "超范围", "离群", "全给满分", "自评偏高") and p["lv"] != "·":
            print(f"    {p['lv']} [{p['kind']}] {p['where']}　{p['what']}")
    print(f"\n已生成：\n  {fx}\n    总表、明细、评分人分析、分布对比、问题、指标 六张表\n  {fd}\n    每人一页：总分、等级、按类型、按指标、说明、签字栏")
    return 0


def cmd_check(a):
    global a_z
    a_z = a.z
    D = load(a)
    tw, res, miss, ra, prob = analyse(D, a)
    print(f"考核表检查：{D['file'].name}")
    print(f"  指标表「{D['isheet']}」：{len(D['inds'])} 个指标，权重合计 {sum(i['w'] for i in D['inds']):g}")
    for i in D["inds"]:
        print(f"    {i['name']}　{i['w']:g}　满分 {i['full']:g}　{'/'.join(i['types'])}")
    print(f"  评分表「{D['sheet']}」：{len(D['records'])} 条评分（{'长表：一行一个指标' if D['long'] else '宽表：一行一份评分'}），"
          f"被考核 {len(res)} 人，评分人 {len({r['er'] for r in D['records']})} 人")
    cnt = {t: sum(1 for r in D["records"] if r["type"] == t) for t in TYPES}
    print("  各类型评分条数：" + "、".join(f"{t} {n}" for t, n in cnt.items()))
    print("  应评关系：" + (f"「{D['rsheet']}」{len(D['rel'])} 对" if D["rel"] else "没有（按每人要有自评和上级查）"))
    print()
    dump_prob(prob)
    nb = sum(1 for p in prob if p["lv"] == "✘")
    print(f"\n合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p['lv'] == '⚠')} 条")
    print("先处理 ✘（漏评、超范围、结构问题）再出结果；不处理也能算，但对应格子不计分。" if nb else "✘ 没有；可以 score 出汇总和结果单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    od = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(od / "绩效评分.xlsx")
    inds = [("工作业绩", 40, "上级/同事/自评"), ("工作质量", 20, "全部"), ("团队协作", 15, "同事/下级/自评"),
            ("学习成长", 10, "上级/自评"), ("工作态度", 15, "全部")]
    staff = [("周明", "产品部", "陈总"), ("吴芳", "产品部", "陈总"), ("郑强", "产品部", "陈总"),
             ("王磊", "研发部", "林总"), ("李娜", "研发部", "林总"), ("张伟", "研发部", "林总"),
             ("刘洋", "研发部", "林总"), ("赵敏", "市场部", "何总"), ("孙杰", "市场部", "何总"),
             ("钱丽", "市场部", "何总"), ("胡涛", "研发部", "林总"), ("马超", "产品部", "陈总")]
    base = {"周明": 88, "吴芳": 82, "郑强": 75, "王磊": 91, "李娜": 79, "张伟": 70, "刘洋": 85,
            "赵敏": 77, "孙杰": 83, "钱丽": 72, "胡涛": 80, "马超": 68}
    lead = {"王磊": ["李娜", "张伟"], "周明": ["马超"]}

    def sc(nm, er, k):
        v = base[nm] + ((len(nm) * 3 + len(er) * 5 + k * 7 + sum(map(ord, er)) % 7) % 9) - 4
        return max(55, min(98, v))
    rel, rows = [], []
    for nm, dp, boss in staff:
        rel.append((nm, boss, "上级"))
        rel.append((nm, nm, "自评"))
        peers = [s[0] for s in staff if s[1] == dp and s[0] != nm][:2]
        for pe in peers:
            rel.append((nm, pe, "同事"))
        for sub in lead.get(nm, []):
            rel.append((nm, sub, "下级"))
    for ee, er, t in rel:
        dp = next(s[1] for s in staff if s[0] == ee)
        row = [ee, dp, er, t]
        for k, (iname, _, ts) in enumerate(inds):
            ok_t = ts == "全部" or t in ts.split("/")
            v = sc(ee, er, k) if ok_t else None
            if ok_t and t == "自评":
                v = min(100, v + 6)
            row.append(v)
        rows.append(row)
    # 故意：漏评、超范围、全给满分、自评偏高
    rows = [r for r in rows if not (r[0] == "孙杰" and r[2] == "何总")]                   # 孙杰的上级没评
    for r in rows:
        if r[0] == "张伟" and r[2] == "王磊":
            r[4] = 120                                                                   # 超范围
        if r[2] == "李娜" and r[3] != "自评":
            r[4:] = [100 if v is not None else None for v in r[4:]]                       # 李娜全给满分
        if r[0] == "马超" and r[3] == "自评":
            r[4:] = [98 if v is not None else None for v in r[4:]]                        # 自评偏高
        if r[0] == "钱丽" and r[2] == "赵敏":
            r[6] = None                                                                   # 缺一个指标
    wb = Workbook()
    for title, head, data, widths in (
            ("指标", ["指标", "权重", "评分人类型", "满分"], [[a_, b, c, 100] for a_, b, c in inds], [12, 8, 18, 8]),
            ("评分", ["被考核人", "部门", "评分人", "评分人类型"] + [x[0] for x in inds], rows, [10, 10, 10, 10] + [10] * 5),
            ("评分关系", ["被考核人", "评分人", "评分人类型"], [list(x) for x in rel], [10, 10, 10])):
        ws = wb.active if title == "指标" else wb.create_sheet(title)
        ws.title = title
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        for i, r in enumerate(data, 2):
            for j, v in enumerate(r, 1):
                ws.cell(i, j, v)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + j)].width = w
    wb.save(str(out))
    print(f"已存：{out}")
    print(f"三张表：「指标」5 个（权重 40/20/15/10/15，各指标谁来评不同），「评分」{len(rows)} 条（12 人，"
          f"上级/同事/自评/下级），「评分关系」{len(rel)} 对（应评名单，用来查漏评）。")
    print("故意留了：孙杰的上级没评（漏评）、钱丽的一份同事评分缺「团队协作」、王磊给张伟「工作业绩」打了 120（超范围）、"
          "李娜给同事全打满分、马超自评明显高于他评。")
    print("\n接着跑：check 绩效评分.xlsx　→　score 绩效评分.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    for mod, what in (("openpyxl", "能读指标表和评分表、能写考核汇总 Excel"), ("docx", "能写个人结果单 Word")):
        try:
            m = __import__(mod)
            print(f"{'python-docx' if mod == 'docx' else mod} {getattr(m, '__version__', '?')}：{what}")
        except ImportError:
            ok = False
            print(f"{'python-docx' if mod == 'docx' else mod} 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传评分，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ps.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file", help="评分 Excel（里面有指标表、评分表，可选评分关系表）")
        c.add_argument("--indicators", help="指标表单独一个文件时用")
        c.add_argument("--sheet", help="评分表叫什么（不指定就自动找）")
        c.add_argument("--weights", help="评分人类型权重，如 上级=60,同事=20,自评=10,下级=10（默认）")
        c.add_argument("--full", type=float, default=FULL, help="指标表没写满分时的满分（默认 100）")
        c.add_argument("--z", type=float, default=Z_LIMIT, help="离群阈值，几个标准差（默认 2）")
        c.add_argument("--self-gap", type=float, default=SELF_GAP, help="自评比他评高多少分算偏高（默认 10）")

    c = s.add_parser("score", help="出考核汇总 Excel 和个人结果单 Word")
    common(c)
    c.add_argument("--dist", help="强制分布比例，如 S=10,A=20,B=50,C=15,D=5（默认）")
    c.add_argument("--title", help="结果单标题")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查表结构和数据：漏评、超范围、离群、全给满分、自评偏高")
    common(c)
    c = s.add_parser("sample", help="造一份 12 人的示例评分表，故意留 5 处问题")
    c.add_argument("--out-dir")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
