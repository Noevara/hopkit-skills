"""专利证据链：把权利要求的技术特征、对应技术效果和手上的证据（实验数据、检测报告、
对比实施例、文献）对成一张矩阵，算每个特征的支撑度，找出缺口、存疑、稀释和表述问题，
出证据矩阵和补强清单。整理参考，不构成法律意见。全部本机运行，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# 打包后 hk_route.py 就在 scripts/ 里，hk.ROOT 就是技能目录；开发时它在 ../_common，
# hk.ROOT 会指到上一级，这里纠回来（只影响本进程），find/list 才能读到本技能的 routes.json。
if not (hk.ROOT / "references" / "routes.json").exists():
    hk.ROOT = Path(__file__).resolve().parent.parent

DISCLAIM = ("本清单是按你提供的特征表和证据表整理的参考材料，不构成法律意见，也不能替代专利代理师、"
            "专利审查员或律师的专业判断；证据够不够、能不能用，以审查意见、复审无效决定和法院认定为准。")

# 证据类型：按这个顺序认，先认到的说了算
TYPE_ALIAS = (
    ("对比实施例", ("对比实施例", "对比例", "对比实验", "对比例子", "比较例")),
    ("实验数据", ("实验数据", "试验数据", "实验记录", "实验报告", "测试数据", "实验")),
    ("检测报告", ("检测报告", "测试报告", "检验报告", "第三方检测", "检测", "报告")),
    ("文献", ("文献", "论文", "专利文献", "公开资料", "标准", "综述")),
)
TYPE_SHORT = ("实验数据", "检测报告", "对比实施例", "文献", "未填")

# 判定阈值：只按字面重合度算，给一个起点
DIRECT = 0.30   # 结论和效果重合到这个数、且结论里有数，算直接支撑
WEAK = 0.07     # 低于这个数，认为这条证据说的不是这个特征的效果
CAP = 1.0       # 支撑度封顶
SHARE = 3       # 一条证据被这么多个特征共用，算稀释

# 指标词：两边说的是同一个指标，且结论带数，即使字面重合度不到 DIRECT 也算直接支撑
METRIC = ("内阻", "库仑效率", "效率", "容量保持率", "保持率", "容量", "比表面积", "面密度",
          "压实密度", "密度", "粒径", "厚度", "强度", "硬度", "伸长率", "收缩率", "透过率",
          "导电率", "导热", "耐温", "耐热", "含量", "收率", "产率", "纯度", "成本", "良率",
          "膨胀", "倍率", "恢复率", "附着力", "粘度", "固含量", "含水率", "灰分", "一致性")

STRONG = ("显著", "大幅", "明显", "极大", "成倍", "远远", "远高于", "大大提高", "大幅提升",
          "明显提升", "显著提升", "显著改善", "显著降低", "大幅提高")
NEG = re.compile(r"(未能?(?:提高|提升|改善|降低|达到|实现)|没有(?:提高|提升|改善|降低)|"
                 r"反而(?:下降|降低|变差|更差)|无(?:明显)?(?:改善|提高|提升)|劣于|不如|"
                 r"效果不佳|无明显差异)")

CODE = {"gap": "缺口", "opt_gap": "可选无证据", "low": "只有间接证据", "inconsistent": "存疑",
        "dilute": "稀释", "vague": "补强点", "late": "日期", "type": "类型",
        "bad_date": "日期", "dup": "编号重复", "bad_ref": "引用错", "empty": "空行",
        "need": "必要性"}

FATAL = {"dup", "bad_ref", "empty", "no_no"}


# ---------- 文字处理 ----------

def norm(s):
    """全角数字和字母转半角、收掉多余空白；中文标点原样保留。"""
    if s is None:
        return ""
    s = str(s)
    out = []
    for c in s:
        o = ord(c)
        if 0xFF10 <= o <= 0xFF19 or 0xFF21 <= o <= 0xFF3A or 0xFF41 <= o <= 0xFF5A:
            out.append(chr(o - 0xFEE0))
        elif c in ("　", "\xa0"):
            out.append(" ")
        else:
            out.append(c)
    return re.sub(r"[ \t]+", " ", "".join(out)).strip()


KEEP = re.compile(r"[0-9a-z%℃一-鿿]+")


def _txt(s):
    """只留中文、字母和单位符号；数字去掉——数不数是单独判断的，混进字面比对会把短句稀释掉。"""
    t = re.sub(r"[0-9]", "", norm(s).lower())
    return "".join(KEEP.findall(t))


def metrics(s):
    t = norm(s)
    return {m for m in METRIC if m in t}


def _grams(s):
    t = _txt(s)
    if len(t) < 2:
        return {t} if t else set()
    return {t[i:i + 2] for i in range(len(t) - 1)}


def sim(a, b):
    """两段话的字面重合度：2 字组合的重合数 / 短的那段，短话被长话包含时得高分。"""
    A, B = _grams(a), _grams(b)
    if not A or not B:
        return 0.0
    return len(A & B) / min(len(A), len(B))


def fkey(v):
    """特征编号归一：1、F1、特征1、第1项 都当成 1；认不出的保留原文。"""
    s = norm(v).upper().replace(" ", "").strip("()（）[]【】《》")
    if not s:
        return None
    if s.isdigit():
        return int(s)
    m = re.fullmatch(r"(?:第|特征|NO\.?|F|T)?0*(\d+)(?:项|号|个|条|#)?", s)
    if m:
        return int(m.group(1))
    return s


def type_of(raw):
    s = norm(raw)
    if not s:
        return "未填"
    for name, words in TYPE_ALIAS:
        if any(w in s for w in words):
            return name
    return "未填"


def need_of(raw):
    s = norm(raw)
    if "可选" in s or s.startswith("选") or "非必要" in s:
        return "可选"
    return "必要"


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = norm(v)
    if not s:
        return None
    s = (s.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
          .replace(".", "-").replace(" ", ""))
    for pat, dflt in ((r"(\d{4})-?(\d{1,2})-?(\d{1,2})", 0), (r"(\d{4})-?(\d{1,2})", 1)):
        m = re.fullmatch(pat, s)
        if m:
            g = m.groups()
            try:
                return date(int(g[0]), int(g[1]), int(g[2]) if not dflt else 1)
            except ValueError:
                return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


# ---------- 读表 ----------

HEAD_LIMIT = 12


def read_sheet(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 另存为 .xlsx，或者另存为 .csv 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception:  # noqa: BLE001
        raise hk.UserError(f"这个表打不开（{f.name}）：确认没加密、不是改了后缀的 .xls")
    try:
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                return rows
        return []
    finally:
        wb.close()


def _h(c):
    return norm(c).replace(" ", "")


def _map(k, kind):
    if kind == "feature":
        if ("特征" in k and "编号" in k) or k in ("特征号", "特征序号"):
            return "no"
        if any(t in k for t in ("特征描述", "技术特征", "特征内容", "权利要求特征")) or k == "描述":
            return "desc"
        if any(t in k for t in ("技术效果", "有益效果", "对应技术效果")) or k in ("效果", "作用"):
            return "effect"
        if "必要" in k or k in ("类型", "必要性"):
            return "need"
        return None
    if ("证据" in k and "编号" in k) or k in ("证据号", "证据序号"):
        return "no"
    if "类型" in k:
        return "type"
    if "对应特征" in k or ("特征" in k and ("对应" in k or "涉及" in k)) or k in ("特征编号", "涉及特征"):
        return "refs"
    if "结论" in k or "结果" in k:
        return "concl"
    if "日期" in k or "时间" in k:
        return "date"
    return None


def find_header(rows, kind):
    best = (None, {}, 0)
    for i, row in enumerate(rows[:HEAD_LIMIT]):
        mp, sc = {}, 0
        for j, c in enumerate(row):
            k = _h(c)
            if not k:
                continue
            m = _map(k, kind)
            if m and m not in mp:
                mp[m] = j
                sc += 1
        if sc > best[2]:
            best = (i, mp, sc)
    if best[2] < 2:
        return None, {}
    return best[0], best[1]


def _cell(row, mp, k):
    j = mp.get(k)
    return row[j] if j is not None and j < len(row) else None


def read_features(f):
    rows = read_sheet(f)
    hi, mp = find_header(rows, "feature")
    if hi is None:
        raise hk.UserError(
            f"{f.name} 里没认出表头：至少要有一列写「特征编号」或「特征描述」，"
            f"建议四列都写——特征编号、特征描述、对应技术效果、必要/可选")
    out = []
    for ri, row in enumerate(rows[hi + 1:], hi + 2):
        if not any(norm(c) for c in row):
            continue
        no_raw = norm(_cell(row, mp, "no"))
        desc = norm(_cell(row, mp, "desc"))
        effect = norm(_cell(row, mp, "effect"))
        need_raw = norm(_cell(row, mp, "need"))
        if not no_raw and not desc and not effect:
            continue
        out.append({"row": ri, "no_raw": no_raw, "label": no_raw or "（没填）",
                    "key": fkey(no_raw), "desc": desc, "effect": effect,
                    "need_raw": need_raw, "need": need_of(need_raw)})
    return out


def read_evidence(f):
    rows = read_sheet(f)
    hi, mp = find_header(rows, "evidence")
    if hi is None:
        raise hk.UserError(
            f"{f.name} 里没认出表头：至少要有一列写「证据编号」，建议五列都写——"
            f"证据编号、类型（实验数据/检测报告/对比实施例/文献）、对应特征、结论、日期")
    out = []
    for ri, row in enumerate(rows[hi + 1:], hi + 2):
        if not any(norm(c) for c in row):
            continue
        no = norm(_cell(row, mp, "no"))
        raw_type = norm(_cell(row, mp, "type"))
        refs_raw = norm(_cell(row, mp, "refs"))
        concl = norm(_cell(row, mp, "concl"))
        d_raw = _cell(row, mp, "date")
        if not no and not refs_raw and not concl:
            continue
        out.append({"row": ri, "no": no, "type": type_of(raw_type), "type_raw": raw_type,
                    "refs_raw": refs_raw, "concl": concl,
                    "date": parse_date(d_raw), "date_raw": norm(d_raw),
                    "refs": [], "bad": []})
    return out


ALL_WORDS = ("全部", "所有", "每条", "每一条")
SEP = re.compile(r"[、，,；;/／|\\\s]+|和|及|与|以及|&|\+")
RANGE = re.compile(r"(\d+)\s*(?:[-–—~～至到])\s*(\d+)")


def parse_refs(raw, valid):
    """证据的「对应特征」列：1、2 / F1-F3 / 全部 / 特征1和特征3 都认。返回 (好的, 坏的)。"""
    s = norm(raw)
    if not s:
        return [], []
    if any(w in s for w in ALL_WORDS):
        return list(valid), []
    keys, bad = [], []
    for t in SEP.split(s):
        t = t.strip("()（）[]【】.。 ")
        if not t:
            continue
        rm = RANGE.search(t)
        if rm:
            a, b = int(rm.group(1)), int(rm.group(2))
            if a <= b and b - a <= 50:
                for k in range(a, b + 1):
                    (keys if k in valid else bad).append(k)
                continue
        k = fkey(t)
        if k is None:
            continue
        (keys if k in valid else bad).append(k)
    seen, out = set(), []
    for k in keys:
        if k not in seen:
            seen.add(k)
            out.append(k)
    return out, bad


# ---------- 判定 ----------

def level_of(ev, feat):
    """一条证据对一个特征的支撑等级：● 直接、○ 间接、空。返回 (等级, 重合度)。"""
    s = sim(ev["concl"], feat["effect"])
    num = bool(re.search(r"\d", ev["concl"]))
    same = bool(metrics(ev["concl"]) & metrics(feat["effect"]))
    if s < WEAK and not (same and num):
        return "", s
    if num and ev["type"] != "文献" and (s >= DIRECT or same):
        return "●", s
    return "○", s


def vague(effect):
    """效果里写了「显著/大幅」这类词，却没有一个数。"""
    if not effect:
        return []
    if re.search(r"\d", effect) or "%" in effect:
        return []
    return [w for w in STRONG if w in effect]


def verdict_of(d, i):
    sc = min(CAP, d + 0.5 * i)
    if d + i == 0:
        v = "无证据"
    elif sc >= CAP:
        v = "充分"
    else:
        v = "部分"
    return sc, v


# ---------- 主分析 ----------

def issue(lv, code, feat=None, ev=None, title="", lack="", fix="", where=""):
    return {"lv": lv, "code": code, "feat": feat, "ev": ev, "title": title,
            "lack": lack, "fix": fix, "where": where}


def adv_gap(f):
    eff = f["effect"] or "（这张特征没填对应技术效果）"
    d = f["desc"] or "（没填特征描述）"
    return ("能证明「%s」确实做出来了、并且带来「%s」的原始材料：实验记录、检测报告或对比实施例"
            % (d[:36] + ("…" if len(d) > 36 else ""), eff[:36] + ("…" if len(eff) > 36 else "")),
            "补 1 组对照实验：实验组按本特征的参数做，对照组用现有工艺或本特征边界之外的参数；"
            "每组至少 3 个平行样。把效果里的指标做成可测量的数——测什么、用什么方法、和谁比，做出一张数据表",
            "研发实验记录本、工艺参数台账、中试和量产批次的检验单、第三方检测的委托单和报告、"
            "同批次的对比样品测试记录；公开文献只能当旁证，不能替代自己的数据")


def adv_low(f, d, i):
    return ("至少一条直接支撑的证据（●）。现在只有 %d 条间接证据（○）、%d 条直接证据" % (i, d),
            "间接证据多半是「说得对但没数」或者文献。给这个特征补一条带数值的实测结果"
            "（同一批样品的检测报告最省事），或者把文献换成自己做的对比数据",
            "原有检测报告里的分项数据、实验记录里的原始测量值；同一份报告能拆出多条证据")


def adv_inconsistent(f, e):
    eff = f["effect"] or "（没填效果）"
    return ("一条结论落在本特征效果上的证据——「%s」现在答的是另一件事" % e["no"],
            "要么补做一次直接测「%s」的实验，要么把效果描述改成这条证据能支持的说法，两者别混着用；"
            "答复审查意见时拿对不上的证据去论证，反而会被追问" % eff[:36],
            "先回看这条证据的原始记录（检测委托项目、实验方案、样品编号），确认是不是特征挂错了；"
            "确实是另一件事，就另找材料，别硬凑")


def adv_dilute(e, feats):
    names = "、".join(f["label"] for f in feats)
    return ("能单独证明这些特征的证据",
            "「%s」同时挂了 %d 个特征（%s）。一条证据最多主打 1–2 个特征："
            "把它拆成不同的实验组或检测项分别挂，或者给多出来的特征另找证据。"
            "一条证据包打天下，审查时会被认为针对性不足" % (e["no"], len(feats), names),
            "同一次检测的不同检测项本来就该分开写；实验记录的原始数据里通常也有分组，按组拆成几条证据")


def adv_vague(f, words):
    return ("可量化的效果表述",
            "「%s」里的「%s」要落到数上：提高了多少、和谁比、用什么方法测、几次平行、误差多大"
            % (f["effect"][:40], "、".join(words[:2])),
            "检测报告的原始数据、实验记录里的测量值、对照组数据。表述改成"
            "「由 X 提高到 Y（按 Z 方法测，n=…）」，别只写「显著提高」")


def adv_late(e, apply_date):
    return ("申请日（%s）之前的证据" % apply_date,
            "「%s」的日期是 %s，晚于申请日。这条证据可能不能作为原始申请的依据；"
            "答复审查意见时它可以当补强材料，但要说明它证明的技术效果在申请日就已能由原申请文件得出"
            % (e["no"], e["date"].isoformat()),
            "找申请日之前的实验记录、内部报告、送检单、样机测试记录；找不到就别把它当成申请日已有的依据")


def analyze(features, evidence, apply_date=None):
    issues = []
    # 特征编号
    seen = {}
    for f in features:
        if f["key"] is None:
            issues.append(issue("✘", "no_no", f, None,
                                "第 %d 行没填特征编号，或者填的东西认不出" % f["row"],
                                "给每个特征一个编号", "填 1、2、3…（写 F1、特征1 也认）", "特征表第一列"))
        elif f["key"] in seen:
            issues.append(issue("✘", "dup", f, None,
                                "特征编号「%s」重复（第 %d 行和第 %d 行）" % (f["label"], seen[f["key"]], f["row"]),
                                "一个特征一个编号", "把重复的编号改掉，或者把两条合成一条", "特征表第一列"))
        else:
            seen[f["key"]] = f["row"]
        if not f["desc"]:
            issues.append(issue("✘", "empty", f, None,
                                "第 %d 行（特征 %s）没有特征描述" % (f["row"], f["label"]),
                                "把权利要求里这一条技术特征抄进「特征描述」",
                                "照权利要求书抄；一句话一条，别把两条并成一条", "权利要求书"))
    # 证据编号
    evno = {}
    for e in evidence:
        if not e["no"]:
            issues.append(issue("✘", "no_no", None, e,
                                "第 %d 行没填证据编号" % e["row"],
                                "给每条证据一个号", "填 E1、E2…（证据 1、1 也认）", "证据表第一列"))
        elif e["no"] in evno:
            issues.append(issue("✘", "dup", None, e,
                                "证据编号「%s」重复（第 %d 行和第 %d 行）" % (e["no"], evno[e["no"]], e["row"]),
                                "一条证据一个编号", "把重复的改掉", "证据表第一列"))
        else:
            evno[e["no"]] = e["row"]

    valid = {f["key"] for f in features if f["key"] is not None}
    by_key = {f["key"]: f for f in features if f["key"] is not None}

    # 引用
    for e in evidence:
        good, bad = parse_refs(e["refs_raw"], valid)
        e["refs"], e["bad"] = good, bad
        if not e["refs_raw"]:
            issues.append(issue("⚠", "bad_ref", None, e,
                                "「%s」没填对应特征，这条证据不会进矩阵" % e["no"],
                                "要挂到哪些特征上",
                                "填特征编号，多个用「、」隔开（如 1、2）；不确定就先空着，别乱填",
                                "证据表「对应特征」列"))
        if bad:
            have = "、".join(str(k) for k in sorted(valid, key=str)) or "（没有）"
            issues.append(issue("✘", "bad_ref", None, e,
                                "「%s」引用了不存在的特征：%s" % (e["no"], "、".join(str(b) for b in bad)),
                                "现有的特征编号", "改成表里有的编号（现有：%s），或者先在特征表里补上这个特征" % have,
                                "证据表「对应特征」列"))
        if e["type"] == "未填":
            issues.append(issue("⚠", "type", None, e,
                                "「%s」的类型「%s」认不出" % (e["no"], e["type_raw"] or "（空）"),
                                "证据类型", "只填四种之一：实验数据、检测报告、对比实施例、文献", "证据表「类型」列"))
        if e["date"] is None and e["date_raw"]:
            issues.append(issue("⚠", "bad_date", None, e,
                                "「%s」的日期「%s」认不出" % (e["no"], e["date_raw"]),
                                "可比较的日期", "写 2024-03-01、2024/3/1、2024年3月1日 都行", "证据表「日期」列"))
        elif e["date"] is None:
            issues.append(issue("⚠", "bad_date", None, e,
                                "「%s」没填日期" % e["no"],
                                "证据的形成日期", "补上日期；日期直接影响能不能作为申请日前的依据", "证据表「日期」列"))
        elif apply_date and e["date"] > apply_date:
            lack, fix, where = adv_late(e, apply_date.isoformat())
            issues.append(issue("⚠", "late", None, e,
                                "「%s」的日期 %s 晚于申请日 %s" % (e["no"], e["date"].isoformat(),
                                                                 apply_date.isoformat()),
                                lack, fix, where))

    # 矩阵
    cells = {}
    for e in evidence:
        for k in e["refs"]:
            f = by_key.get(k)
            if f is None:
                continue
            lv, s = level_of(e, f)
            cells[(k, e["no"])] = (lv, s)

    scores = {}
    told = set()
    for f in features:
        if f["key"] is None:
            continue
        d = sum(1 for e in evidence if cells.get((f["key"], e["no"]), ("",))[0] == "●")
        i = sum(1 for e in evidence if cells.get((f["key"], e["no"]), ("",))[0] == "○")
        sc, v = verdict_of(d, i)
        scores[f["key"]] = {"d": d, "i": i, "score": sc, "verdict": v}

    # 缺口 / 只有间接证据
    for f in features:
        if f["key"] is None or f["key"] not in scores or f["key"] in told:
            continue
        told.add(f["key"])
        st = scores[f["key"]]
        if st["d"] + st["i"] == 0:
            if f["need"] == "必要":
                lack, fix, where = adv_gap(f)
                issues.append(issue("✘", "gap", f, None,
                                    "必要特征 %s 没有任何证据" % f["label"], lack, fix, where))
            else:
                issues.append(issue("⚠", "opt_gap", f, None,
                                    "可选特征 %s 没有证据" % f["label"],
                                    "可补可不补的证据",
                                    "可选特征不影响主要结论；要写进答复意见的话，补一条能证明它的数据更稳",
                                    "同 adv_gap 的去处：实验记录、检测报告、对比样品"))
        elif f["need"] == "必要" and st["d"] == 0:
            lack, fix, where = adv_low(f, st["d"], st["i"])
            issues.append(issue("⚠", "low", f, None,
                                "必要特征 %s 只有间接证据（○ %d 条，● 0 条）" % (f["label"], st["i"]),
                                lack, fix, where))

    # 存疑：挂了证据，但结论和效果对不上，或者结论是反的
    for e in evidence:
        for k in e["refs"]:
            f = by_key.get(k)
            if f is None:
                continue
            lv, s = cells.get((k, e["no"]), ("", 0.0))
            neg = bool(NEG.search(e["concl"]))
            if lv == "" or neg:
                why = "结论和效果对不上" if lv == "" else "结论和效果相反"
                lack, fix, where = adv_inconsistent(f, e)
                issues.append(issue("⚠", "inconsistent", f, e,
                                    "特征 %s 的证据「%s」%s（重合度 %.2f）" % (f["label"], e["no"], why, s),
                                    lack, fix, where))

    # 稀释
    for e in evidence:
        fs = [by_key[k] for k in e["refs"] if k in by_key]
        if len(fs) >= SHARE:
            lack, fix, where = adv_dilute(e, fs)
            issues.append(issue("⚠", "dilute", None, e,
                                "「%s」同时被 %d 个特征引用（%s）" % (e["no"], len(fs),
                                                                "、".join(f["label"] for f in fs)),
                                lack, fix, where))

    # 补强点：显著/大幅 但没有数
    for f in features:
        ws = vague(f["effect"])
        if ws:
            lack, fix, where = adv_vague(f, ws)
            issues.append(issue("⚠", "vague", f, None,
                                "特征 %s 的效果写了「%s」，但没有量化数据" % (f["label"], "、".join(ws)),
                                lack, fix, where))

    order = {"✘": 0, "⚠": 1}
    corder = {"gap": 0, "dup": 0, "bad_ref": 0, "no_no": 0, "empty": 0, "low": 1,
              "inconsistent": 2, "dilute": 3, "vague": 4, "late": 5,
              "opt_gap": 6, "type": 7, "bad_date": 7}
    issues.sort(key=lambda x: (order.get(x["lv"], 9), corder.get(x["code"], 9),
                               str(x["feat"]["key"]) if x["feat"] else "",
                               x["ev"]["no"] if x["ev"] else ""))
    fatal = [x for x in issues if x["code"] in FATAL]
    return {"features": features, "evidence": evidence, "cells": cells,
            "scores": scores, "issues": issues, "fatal": fatal, "apply_date": apply_date}


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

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

    def kv(self, label, text, size=10.5):
        from docx.shared import Pt
        q = self.d.add_paragraph()
        q.paragraph_format.line_spacing = 1.4
        q.paragraph_format.space_after = Pt(2)
        self.run(q, label + "：", size, "黑体", True)
        self.run(q, text, size, "宋体")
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


def docx_report(out, ctx):
    meta, feats, evs, sc = ctx["meta"], ctx["features"], ctx["evidence"], ctx["scores"]
    issues = ctx["issues"]
    d = Doc()
    d.p("专利证据链补强清单", 20, "黑体", True, center=True, after=2)
    d.p("%s　｜　特征 %d 项 × 证据 %d 条　｜　本机生成，不联网、不上传"
        % (meta.get("title") or "专利（未填名称）", len(feats), len(evs)),
        9.5, color=(110, 110, 110), center=True, after=8)

    need = [f for f in feats if f["need"] == "必要"]
    opt = [f for f in feats if f["need"] == "可选"]
    full = [f for f in feats if f["key"] in sc and sc[f["key"]]["verdict"] == "充分"]
    part = [f for f in feats if f["key"] in sc and sc[f["key"]]["verdict"] == "部分"]
    none = [f for f in feats if f["key"] in sc and sc[f["key"]]["verdict"] == "无证据"]

    d.h("一、总体情况")
    d.table(["项目", "情况"], [
        ["专利 / 申请日", (meta.get("title") or "未填") + "　｜　" + (meta.get("apply") or "未填")],
        ["特征", f"共 {len(feats)} 项（必要 {len(need)}、可选 {len(opt)}）"],
        ["证据", f"共 {len(evs)} 条（" + "、".join(
            f"{t} {sum(1 for e in evs if e['type'] == t)}" for t in TYPE_SHORT[:4]
            if any(e["type"] == t for e in evs)) + "）"],
        ["支撑情况", f"充分 {len(full)} 项、部分 {len(part)} 项、无证据 {len(none)} 项"],
        ["问题", "缺口 %d、只有间接证据 %d、存疑 %d、稀释 %d、补强点 %d、日期 %d、其他 %d" % (
            sum(1 for x in issues if x["code"] == "gap"),
            sum(1 for x in issues if x["code"] == "low"),
            sum(1 for x in issues if x["code"] == "inconsistent"),
            sum(1 for x in issues if x["code"] == "dilute"),
            sum(1 for x in issues if x["code"] == "vague"),
            sum(1 for x in issues if x["code"] == "late"),
            sum(1 for x in issues if x["code"] in ("opt_gap", "type", "bad_date", "bad_ref")))],
    ], [3.2, 13.0])
    if none:
        d.p("没有证据的特征：" + "、".join(f["label"] for f in none) + "。这几条先补，别的都在后面排。", 10)
    if not meta.get("apply"):
        d.p("这次没给申请日，证据日期是不是晚于申请日没查。要查就加 --apply-date 2024-03-01 这样再跑一次。", 10)

    # 二、按必要特征排序
    d.h("二、按必要特征排序的补强任务")
    rank = {"无证据": 0, "部分": 1, "充分": 2}
    if not need:
        d.p("特征表里没有标「必要」的特征，全部按可选处理，下面只列可选特征。")
    for i, f in enumerate(sorted(need, key=lambda x: (rank.get(sc.get(x["key"], {}).get("verdict"), 9),
                                                      x["row"])), 1):
        st = sc.get(f["key"], {"d": 0, "i": 0, "score": 0.0, "verdict": "无证据"})
        q = d.p(f"{i}. 特征 {f['label']}｜{st['verdict']}（支撑度 {st['score']:.1f}）", 12, "黑体", True,
                before=8, after=3,
                color=(176, 32, 32) if st["verdict"] == "无证据" else (32, 96, 160))
        q.paragraph_format.keep_with_next = True
        d.kv("特征", f["desc"] or "（没填）")
        d.kv("要达到的效果", f["effect"] or "（没填）")
        got = [(e["no"], ctx["cells"].get((f["key"], e["no"]), ("",))[0]) for e in evs
               if (f["key"], e["no"]) in ctx["cells"]]
        d.kv("现有证据", "、".join(
            f"{n} " + ("●直接" if lv == "●" else "○间接" if lv == "○" else "（结论对不上）")
            for n, lv in got) or "无——一条能挂上的都没有")
        mine = [x for x in issues if x["feat"] is not None and x["feat"]["key"] == f["key"]
                and x["code"] in ("gap", "low", "inconsistent", "vague", "opt_gap")]
        if not mine:
            d.kv("结论", "证据够用，这条先不动；答复意见里可以直接引这几条证据。")
            d.p(after=4)
            continue
        for x in mine[:3]:
            d.kv("问题", x["title"])
            d.kv("缺什么", x["lack"])
            d.kv("怎么补", x["fix"])
            d.kv("去哪找", x["where"])
        d.p(after=4)

    # 三、可选特征
    d.h("三、可选特征")
    if not opt:
        d.p("没有标「可选」的特征。")
    else:
        d.p("可选特征不影响主要结论，先保必要特征；要写进答复意见的，按下面的补。", 10)
        for f in opt:
            st = sc.get(f["key"], {"score": 0.0, "verdict": "无证据"})
            d.kv(f"特征 {f['label']}（{st['verdict']}，支撑度 {st['score']:.1f}）",
                 (f["desc"] or "（没填）") + "　效果：" + (f["effect"] or "（没填）"))

    # 四、其他问题
    others = [x for x in issues if x["code"] in ("dilute", "late", "opt_gap") or
              (x["code"] in ("type", "bad_date", "bad_ref") and x["lv"] == "⚠")]
    d.h("四、其他问题")
    if not others:
        d.p("没有。")
    else:
        for x in others:
            head = x["title"]
            d.p("· " + head, 10, bold=True, after=1)
            d.p("　缺什么：" + x["lack"], 9.5, after=1)
            d.p("　怎么补：" + x["fix"], 9.5, after=1)
            d.p("　去哪找：" + x["where"], 9.5, after=4)

    d.h("五、免责声明")
    d.p("1. 本清单只按你给的「权利要求特征表」和「证据表」整理，不判断新颖性、创造性，也不判断权利要求是否有效。", after=2)
    d.p("2. 支撑度是字面重合度算出来的参考值，不理解技术方案；●／○ 和缺口都得由专利代理师按技术事实复核。", after=2)
    d.p("3. 证据能不能用（公开时间、公开充分、能否作为申请日前的依据）由审查员和法院认定，本工具只做提示。", after=2)
    d.p(DISCLAIM, 10, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_matrix_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    feats, evs, cells, sc = ctx["features"], ctx["evidence"], ctx["cells"], ctx["scores"]
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "矩阵"
    ws.cell(1, 1, "证据矩阵：%d 项特征 × %d 条证据" % (len(feats), len(evs))).font = Font(bold=True, size=13)
    ws.cell(2, 1, "● 直接支撑（结论对得上效果、同一指标、且有量化结果）　○ 间接支撑（对得上但只是定性，或文献类）　空白＝这条证据和这个特征对不上")
    ws.cell(2, 1).font = Font(size=9, color="787878")

    head = ["特征编号", "必要性", "特征描述", "对应技术效果"] + \
           [f"{e['no']}\n{e['type']}\n{e['date'].isoformat() if e['date'] else '日期未填'}" for e in evs] + \
           ["支撑度", "判定"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box
    ws.row_dimensions[4].height = 46

    for i, f in enumerate(feats, 5):
        st = sc.get(f["key"], {"score": 0.0, "verdict": "无证据"})
        vals = [f["label"], f["need"], f["desc"], f["effect"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (3, 4))
            c.border = box
        for k, e in enumerate(evs):
            lv = cells.get((f["key"], e["no"]), ("",))[0]
            c = ws.cell(i, 5 + k, lv or "")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = box
            if lv == "●":
                c.fill = PatternFill("solid", fgColor="C6E0B4")
            elif lv == "○":
                c.fill = PatternFill("solid", fgColor="FFE699")
        c = ws.cell(i, 5 + len(evs), round(st["score"], 2))
        c.alignment = Alignment(horizontal="center")
        c.border = box
        if st["verdict"] == "无证据":
            c.fill = PatternFill("solid", fgColor="F8CBAD")
        c = ws.cell(i, 6 + len(evs), st["verdict"])
        c.alignment = Alignment(horizontal="center")
        c.border = box
        if st["verdict"] == "无证据" and f["need"] == "必要":
            c.fill = PatternFill("solid", fgColor="F8CBAD")

    for j, w in enumerate([10, 9, 38, 32] + [12] * len(evs) + [8, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "E5"

    # 支撑度
    ws2 = wb.create_sheet("支撑度")
    ws2["A1"] = "每个特征的支撑度（直接 1 分、间接 0.5 分，封顶 1）"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = "判定：支撑度 1 为充分、0.5 为部分（只有间接证据）、0 为无证据。必要特征无证据的先补。"
    ws2["A2"].font = Font(size=9, color="787878")
    head2 = ["特征编号", "必要性", "特征描述", "对应技术效果", "直接支撑（●）", "间接支撑（○）",
             "支撑度", "判定", "依据（哪几条证据）", "还缺什么"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box
    rank = {"无证据": 0, "部分": 1, "充分": 2}
    rows = sorted(feats, key=lambda f: (0 if f["need"] == "必要" else 1,
                                        rank.get(sc.get(f["key"], {}).get("verdict"), 9), f["row"]))
    for i, f in enumerate(rows, 5):
        st = sc.get(f["key"], {"d": 0, "i": 0, "score": 0.0, "verdict": "无证据"})
        got = [(e["no"], cells.get((f["key"], e["no"]), ("",))[0]) for e in evs
               if (f["key"], e["no"]) in cells and cells[(f["key"], e["no"])][0]]
        lack = "—"
        if f["need"] == "必要" and st["d"] == 0 and st["i"] == 0:
            lack = "一条证据都没有，先补实验数据或检测报告"
        elif f["need"] == "必要" and st["d"] == 0:
            lack = "只有间接证据，补一条带数值的直接证据"
        elif st["d"] == 0:
            lack = "只有间接证据，可选补强"
        vals = [f["label"], f["need"], f["desc"], f["effect"], st["d"], st["i"],
                round(st["score"], 2), st["verdict"],
                "、".join(f"{n} {'●' if lv == '●' else '○'}" for n, lv in got) or "无", lack]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (3, 4, 9, 10))
            c.border = box
        if st["verdict"] == "无证据":
            ws2.cell(i, 8).fill = PatternFill("solid", fgColor="F8CBAD")
        elif st["verdict"] == "部分":
            ws2.cell(i, 8).fill = PatternFill("solid", fgColor="FFE699")
    for j, w in enumerate([10, 9, 34, 30, 13, 13, 9, 9, 22, 32], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A5"

    # 缺口清单
    ws3 = wb.create_sheet("缺口清单")
    ws3["A1"] = "问题清单：缺口、只有间接证据、存疑、稀释、补强点、日期"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = "✘ 是必须处理的；⚠ 是要看一眼的。处理顺序：先补缺口，再看存疑和稀释。"
    ws3["A2"].font = Font(size=9, color="787878")
    head3 = ["级别", "问题类型", "特征编号", "涉及证据", "问题", "缺什么", "怎么补", "去哪找"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = box
    if not ctx["issues"]:
        ws3.cell(5, 1, "没发现问题").font = Font(bold=True)
    for i, x in enumerate(ctx["issues"], 5):
        vals = [x["lv"], CODE.get(x["code"], x["code"]),
                x["feat"]["label"] if x["feat"] else "—",
                x["ev"]["no"] if x["ev"] else "—",
                x["title"], x["lack"], x["fix"], x["where"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j >= 5)
            c.border = box
        if x["lv"] == "✘":
            ws3.cell(i, 1).fill = PatternFill("solid", fgColor="F8CBAD")
    for j, w in enumerate([7, 12, 10, 10, 34, 32, 46, 36], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A5"

    # 口径
    ws4 = wb.create_sheet("口径")
    for i, (a, b) in enumerate([
        ("● 直接支撑", "这条证据的结论和本特征的「对应技术效果」说的是同一件事——字面重合度高，"
                     "或者两边测的是同一个指标词（内阻、比表面积、容量保持率…）——并且结论里带数，类型不是文献。"),
        ("○ 间接支撑", "对得上但只是定性描述、或者证据类型是文献（公开资料不能替代自己做的数据）。"),
        ("空白", "证据挂了本特征，但结论和效果对不上（重合度低于 %.2f）；这类会在「缺口清单」里记成存疑。" % WEAK),
        ("支撑度", "● 记 1 分、○ 记 0.5 分，加起来封顶 1。1 分算充分、0.5 分算部分（只有间接证据）、0 分算无证据。"),
        ("缺口", "必要特征一条证据都没有。"),
        ("存疑", "证据挂在这个特征下，但结论答的是另一件事，或者结论和效果相反。"),
        ("稀释", "一条证据被 %d 个及以上的特征共用——针对性会被质疑，建议拆开或另找证据。" % SHARE),
        ("补强点", "效果描述里用了「显著/大幅/明显」这类词，却没有一个数字，建议改成可测量的表述。"),
        ("日期", "证据日期晚于申请日（要加 --apply-date 才查），可能不能作为原始申请的依据。"),
        ("怎么算的", "全部按文字重合度算，机器不理解技术方案；等级和问题都只是起点，必须人工复核。"),
        ("免责", DISCLAIM),
    ], 1):
        ws4.cell(i, 1, a).font = Font(bold=True)
        ws4.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 14
    ws4.column_dimensions["B"].width = 100
    wb.save(str(out))


# ---------- 命令 ----------

FEAT_HEAD = ["特征编号", "特征描述", "对应技术效果", "必要/可选"]
EV_HEAD = ["证据编号", "类型（实验数据/检测报告/对比实施例/文献）", "对应特征", "结论", "日期"]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)

    feats = [
        ("1", "硅碳复合颗粒的核为纳米硅，平均粒径为 80–120 nm", "首次库仑效率提高到 88% 以上", "必要"),
        ("2", "核表面包覆厚度为 5–20 nm 的无定形碳层", "循环 500 次容量保持率由 78% 提高到 92%", "必要"),
        ("3", "复合颗粒的比表面积为 3–8 m²/g", "极片压实密度显著提高，加工时不易开裂", "必要"),
        ("4", "导电剂为碳纳米管与导电炭黑，质量比为 1:2", "内阻降低约 25%", "必要"),
        ("5", "电解液中添加质量分数 2% 的碳酸亚乙烯酯", "高温 60℃ 存储 7 天后容量恢复率不低于 95%", "可选"),
        ("6", "负极极片单面涂布面密度为 12±0.5 mg/cm²", "极片厚度一致性提高，循环后期不鼓包", "必要"),
    ]
    evs = [
        ("E1", "实验数据", "1、2",
         "平均粒径 100nm、包覆层 12nm 的样品首次库仑效率 89.2%，500 次容量保持率 92.5%", "2023-11-20"),
        ("E2", "检测报告", "2、3、4",
         "比表面积 6.2 m²/g，压实密度 3.45 g/cm³，250 次循环后极片无开裂，内阻 28 mΩ", "2024-05-18"),
        ("E3", "对比实施例", "2",
         "未包覆的对比样 500 次容量保持率 79%，包覆样 92%", "2023-12-05"),
        ("E4", "文献", "3",
         "文献报道比表面积大于 10 m²/g 时极片易开裂", "2022-08-10"),
        ("E5", "文献", "5",
         "文献综述认为碳酸亚乙烯酯可改善高温存储性能，未给出具体数据", "2023-02-10"),
        ("E6", "实验数据", "4",
         "对比 3 种导电剂配比，碳纳米管与炭黑 1:2 时内阻最低", "2023-06-30"),
        ("E7", "检测报告", "3",
         "材料的采购成本比进口同类产品低 18%", "2024-01-08"),
    ]

    out1 = hk.new_path(d / "权利要求特征.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "权利要求特征"
    ws["A1"] = "示例：一种锂离子电池硅碳负极复合材料（编号和数值都是编的，只用来试 check / matrix）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(FEAT_HEAD, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(feats, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(wrap_text=j in (2, 3), vertical="top")
    for j, w in enumerate([10, 46, 40, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("说明")
    for i, t in enumerate([
        "这份示例是编的，只用来试 check 和 matrix，不是真实案件。",
        "特征表四列：特征编号（1、2、3…，写 F1、特征1 也认）、特征描述（照权利要求抄）、"
        "对应技术效果（写上数最好）、必要/可选。",
        "例子里故意留了几个问题，check 会一条条报出来（见证据表「说明」页）。",
    ], 1):
        ws2.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out1))

    out2 = hk.new_path(d / "证据表.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "证据"
    ws["A1"] = "示例：这个方案手上的证据（编的，只用来试 check / matrix）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(EV_HEAD, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(evs, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(wrap_text=j in (3, 4), vertical="top")
    for j, w in enumerate([10, 16, 12, 62, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("说明")
    for i, t in enumerate([
        "类型只填四种：实验数据、检测报告、对比实施例、文献。文献只算间接支撑（○）。",
        "对应特征填特征编号，多个用「、」隔开（2、3、4）；写「全部」就挂到所有特征上。",
        "日期写 2024-05-18、2024/5/18、2024年5月18日 都行；日期会用来判断是不是晚于申请日。",
        "这份示例故意留了 5 个问题：",
        "  · 特征 6（必要）一条证据都没有 —— 缺口",
        "  · E2 同时挂了 2、3、4 三个特征 —— 稀释",
        "  · E7 挂在特征 3 下，结论讲的却是采购成本 —— 存疑",
        "  · 特征 3 的效果写「显著提高」但没有数 —— 补强点",
        "  · E2 日期 2024-05-18，示例申请日按 2024-03-01 算，晚于申请日 —— 日期（加 --apply-date 2024-03-01 才查）",
    ], 1):
        ws2.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out2))

    print(f"已存：{out1}")
    print(f"已存：{out2}")
    print("这份示例故意留了 5 个问题：")
    print("  · 特征 6（必要）没有证据 —— 缺口")
    print("  · E2 同时挂了 2、3、4 三个特征 —— 稀释")
    print("  · E7 挂在特征 3 下，结论讲的是采购成本 —— 存疑")
    print("  · 特征 3 的效果写「显著提高」但没有数 —— 补强点")
    print("  · E2 日期晚于示例申请日 2024-03-01 —— 日期（要加 --apply-date 才查）")
    print("\n接着跑：check 权利要求特征.xlsx 证据表.xlsx --apply-date 2024-03-01")
    print("　　　　matrix 权利要求特征.xlsx 证据表.xlsx --apply-date 2024-03-01")
    return 0


def guess_kind(f):
    try:
        rows = read_sheet(f)
    except hk.UserError:
        return None
    k = " ".join(_h(c) for row in rows[:HEAD_LIMIT] for c in row if c)
    e = sum(1 for t in ("证据编号", "证据号", "结论", "日期", "检测报告") if t in k)
    ft = sum(1 for t in ("特征描述", "技术特征", "技术效果", "必要") if t in k)
    if e > ft:
        return "evidence"
    if ft > e:
        return "feature"
    return None


def resolve_two(a):
    feats = Path(a.features).expanduser() if a.features else None
    evs = Path(a.evidence).expanduser() if a.evidence else None
    for x in (a.files or []):
        f = Path(x).expanduser()
        if not f.is_file():
            raise hk.UserError(f"找不到文件：{x}")
        if (feats is not None and f.resolve() == feats.resolve()) or \
                (evs is not None and f.resolve() == evs.resolve()):
            raise hk.UserError(f"同一个文件给了两次：{x}。特征表和证据表是两个文件，"
                               f"证据不要和特征写在同一个表里")
        kind = guess_kind(f)
        if kind == "evidence" and evs is None:
            evs = f
        elif kind == "feature" and feats is None:
            feats = f
        elif feats is None:
            feats = f
        elif evs is None:
            evs = f
        else:
            raise hk.UserError(f"多给了文件：{x}。这里只要两张表——权利要求特征表、证据表")
    if feats is None or evs is None:
        miss = "特征表" if feats is None else "证据表"
        raise hk.UserError(f"没给{miss}：写 matrix 权利要求特征.xlsx 证据表.xlsx（顺序不限，按表头自动认），"
                           f"或者 --features … --evidence …")
    for f in (feats, evs):
        if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
            raise hk.UserError(f"{f.name} 不是 Excel 或 CSV：只认 .xlsx、.xlsm、.csv")
    return feats, evs


def parse_apply(a):
    raw = getattr(a, "apply_date", None)
    if not raw:
        return None
    d = parse_date(raw)
    if d is None:
        raise hk.UserError(f"申请日「{raw}」认不出：写 2024-03-01、2024/3/1、2024年3月1日 都行")
    return d


def load(a):
    ff, ef = resolve_two(a)
    features = read_features(ff)
    evidence = read_evidence(ef)
    if not features:
        raise hk.UserError(f"【{ff.name}】里一条特征都没有：按「特征编号、特征描述、对应技术效果、必要/可选」"
                           f"把权利要求的技术特征抄进去，一条一行")
    if not evidence:
        raise hk.UserError(f"【{ef.name}】里一条证据都没有：按「证据编号、类型、对应特征、结论、日期」"
                           f"填至少一条；手上真没有证据，就先别做矩阵，先去取证")
    return ff, ef, features, evidence


def show_issues(issues):
    for x in issues:
        print(f"  {x['lv']} [{CODE.get(x['code'], x['code'])}] {x['title']}")
        if x["lv"] == "✘":
            print(f"      怎么改：{x['fix']}")


def cmd_check(a):
    if not (a.files or a.features or a.evidence):
        return selftest()
    ff, ef, features, evidence = load(a)
    apply_date = parse_apply(a)
    print(f"【{ff.name}】读到 {len(features)} 项特征"
          f"（必要 {sum(1 for f in features if f['need'] == '必要')}、"
          f"可选 {sum(1 for f in features if f['need'] == '可选')}）")
    print(f"【{ef.name}】读到 {len(evidence)} 条证据"
          f"（" + "、".join(f"{t} {sum(1 for e in evidence if e['type'] == t)}"
                           for t in TYPE_SHORT[:4] if any(e["type"] == t for e in evidence)) + "）")
    print(f"申请日：{apply_date.isoformat() if apply_date else '没给（证据日期是否晚于申请日这次不查）'}")
    print("")
    ctx = analyze(features, evidence, apply_date)
    if not ctx["issues"]:
        print("  没发现问题。必要特征都有证据，结论和效果也对得上，可以直接 matrix。")
        return 0
    show_issues(ctx["issues"])
    nbad = sum(1 for x in ctx["issues"] if x["lv"] == "✘")
    nwarn = len(ctx["issues"]) - nbad
    print("")
    print(f"结论：{nbad} 处要改、{nwarn} 处提醒。")
    if nbad:
        if ctx["fatal"]:
            print("要改的先改：编号重复、引用了不存在的特征、空特征，这几类会让矩阵对不上，matrix 会直接拦下来。")
        else:
            print("✘ 的是必要特征的缺口：先补证据，补不上就先在补强清单里排上，别直接拿去答复。")
        return 2
    print("可以 matrix；提醒的地方顺手看一下，能补的先补。")
    return 0


def selftest():
    print("自检：用内置算例检查判定和检查规则")
    bad = 0

    def case(name, cond, got=""):
        nonlocal bad
        if cond:
            print(f"  ✔ {name}")
        else:
            print(f"  ✘ {name}：{got}")
            bad += 1

    def F(no, desc, effect="", need="必要"):
        return {"row": 3, "no_raw": no, "label": no, "key": fkey(no), "desc": desc,
                "effect": effect, "need_raw": need, "need": need}

    def E(no, typ, refs, concl, d="2024-01-01"):
        return {"row": 3, "no": no, "type": typ, "type_raw": typ, "refs_raw": refs,
                "concl": concl, "date": parse_date(d), "date_raw": d, "refs": [], "bad": []}

    case("特征编号 F1/特征1/第1项 都认成 1",
         fkey("F1") == 1 and fkey("特征1") == 1 and fkey("第1项") == 1 and fkey("1") == 1)

    f1 = F("1", "平均粒径 80-120nm", "首次库仑效率提高到 88% 以上")
    e1 = E("E1", "实验数据", "1", "平均粒径 100nm 的样品首次库仑效率 89.2%")
    case("结论带数的直接对上 → 直接支撑", level_of(e1, f1)[0] == "●", level_of(e1, f1))
    e2 = E("E2", "文献", "1", "平均粒径 100nm 的样品首次库仑效率 89.2%")
    case("文献同样文字最多算间接", level_of(e2, f1)[0] == "○", level_of(e2, f1))
    e3 = E("E3", "检测报告", "1", "采购成本比进口产品低 18%")
    case("结论对不上 → 空", level_of(e3, f1)[0] == "", level_of(e3, f1))

    case("支撑度：直接 1 分封顶 1", verdict_of(2, 0)[0] == 1.0)
    case("支撑度：间接 0.5", abs(verdict_of(0, 1)[0] - 0.5) < 1e-9)
    case("支撑度：无证据记 0、判无证据", verdict_of(0, 0) == (0, "无证据"))

    case("效果里有「显著」没数 → 补强点", vague("压实密度显著提高") != [])
    case("效果里带数就不算补强点", vague("压实密度显著提高 30%") == [])

    case("引用写 1、2 能拆开", parse_refs("1、2", {1, 2, 3})[0] == [1, 2])
    case("引用写 1-3 能展开", parse_refs("1-3", {1, 2, 3})[0] == [1, 2, 3])
    case("引用不存在的特征能挑出来", parse_refs("1、9", {1, 2})[1] == [9])
    case("引用写「全部」挂到所有特征", sorted(parse_refs("全部", {1, 2, 3})[0]) == [1, 2, 3])

    case("日期认 2024-05-18", parse_date("2024-05-18") == date(2024, 5, 18))
    case("日期认 2024年5月18日", parse_date("2024年5月18日") == date(2024, 5, 18))
    case("日期认 20240518", parse_date("20240518") == date(2024, 5, 18))

    fs = [F("1", "甲", "效率提高到 88% 以上"), F("2", "乙", "保持率提高到 92%"), F("3", "丙", "内阻降低 25%")]
    es = [E("E1", "实验数据", "1、2、3", "效率 89%、保持率 92%、内阻降低 25%"),
          E("E2", "检测报告", "2、3", "保持率 92%、内阻降低 25%")]
    ctx = analyze(fs, es, parse_date("2024-03-01"))
    dil = [x for x in ctx["issues"] if x["code"] == "dilute"]
    case("一条证据挂 3 个特征 → 稀释", len(dil) == 1, [x["title"] for x in ctx["issues"]])

    fs2 = [F("1", "甲", "效率提高到 88% 以上", "必要")]
    ctx2 = analyze(fs2, [], None)
    case("必要特征没证据 → 缺口", any(x["code"] == "gap" for x in ctx2["issues"]))

    fs3 = [F("1", "甲", "效率提高到 88% 以上"), F("1", "乙", "保持率 92%")]
    ctx3 = analyze(fs3, [E("E1", "实验数据", "1", "效率 88%")], None)
    case("编号重复能查出来", any(x["code"] == "dup" and x["lv"] == "✘" for x in ctx3["issues"]))

    fs4 = [F("1", "甲", "效率提高到 88% 以上")]
    ctx4 = analyze(fs4, [E("E1", "检测报告", "1", "采购成本比进口产品低 18%")], None)
    case("证据结论和效果对不上 → 存疑", any(x["code"] == "inconsistent" for x in ctx4["issues"]))

    ctx5 = analyze(fs4, [E("E1", "实验数据", "1", "采购成本 18%", "2024-06-01")], parse_date("2024-03-01"))
    case("证据日期晚于申请日 → 标注",
         any(x["code"] == "late" for x in ctx5["issues"]))

    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print("结论：判定和检查规则正常，可以 sample / check / matrix。")
    print(f"（{DISCLAIM}）")
    return 0


def cmd_matrix(a):
    ff, ef, features, evidence = load(a)
    apply_date = parse_apply(a)
    ctx = analyze(features, evidence, apply_date)
    if ctx["fatal"]:
        print(f"【{ff.name}】【{ef.name}】")
        for x in ctx["fatal"][:6]:
            print(f"  ✘ {x['title']}　→ {x['fix']}")
        raise hk.UserError(f"有 {len(ctx['fatal'])} 处会让矩阵对不上，先改再跑："
                           f"跑一次 check 看全部（check {ff.name} {ef.name}）")

    print(f"读取 {ff.name}：{len(features)} 项特征"
          f"（必要 {sum(1 for f in features if f['need'] == '必要')}、"
          f"可选 {sum(1 for f in features if f['need'] == '可选')}）")
    print(f"读取 {ef.name}：{len(evidence)} 条证据")
    if apply_date:
        print(f"申请日：{apply_date.isoformat()}")
    sc = ctx["scores"]
    full = sum(1 for f in features if sc.get(f["key"], {}).get("verdict") == "充分")
    part = sum(1 for f in features if sc.get(f["key"], {}).get("verdict") == "部分")
    none = sum(1 for f in features if sc.get(f["key"], {}).get("verdict") == "无证据")
    print(f"支撑情况：充分 {full}、部分 {part}、无证据 {none}")

    gaps = [x for x in ctx["issues"] if x["code"] == "gap"]
    if gaps:
        print("必要特征没证据：" + "、".join(x["feat"]["label"] for x in gaps))
    others = [x for x in ctx["issues"] if x["code"] in ("inconsistent", "dilute", "vague", "late", "low")]
    if others:
        print(f"另有 {len(others)} 条要看的：" +
              "、".join(dict.fromkeys(CODE.get(x["code"], x["code"]) for x in others)))

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)
    out_x = hk.new_path(d / "证据矩阵.xlsx")
    out_w = hk.new_path(d / "补强清单.docx")
    meta = {"title": a.title, "patent_no": a.patent_no,
            "apply": apply_date.isoformat() if apply_date else ""}
    ctx["meta"] = meta
    ctx["src"] = [ff.name, ef.name]
    write_matrix_xlsx(out_x, ctx)
    docx_report(out_w, ctx)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_w}")
    print("矩阵页：行是特征、列是证据，● 直接支撑、○ 间接支撑、空白对不上；支撑度页看每个特征够不够；"
          "缺口清单页按严重程度排好了。")
    print(f"（{DISCLAIM}）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读特征表和证据表，能写证据矩阵")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写补强清单 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"阈值：结论和效果重合度 ≥{DIRECT:.2f}（或测的是同一个指标词）且带数、类型不是文献 → ●；"
          f"≥{WEAK:.2f} → ○；一条证据被 {SHARE} 个以上特征共用算稀释")
    print("这个技能在本机运行：不联网、不用 Key、不上传案情材料，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pe.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份权利要求特征表和证据表（故意留 5 处问题）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    for name, helptext in (("check", "查特征表和证据表：编号、引用、缺口、存疑、稀释、补强点、日期"),
                           ("matrix", "主命令：出证据矩阵.xlsx 和补强清单.docx")):
        c = s.add_parser(name, help=helptext)
        c.add_argument("files", nargs="*", help="特征表、证据表（顺序不限，按表头自动认）")
        c.add_argument("--features", help="权利要求特征表（.xlsx / .csv）")
        c.add_argument("--evidence", help="证据表（.xlsx / .csv）")
        c.add_argument("--apply-date", dest="apply_date",
                       help="申请日（如 2024-03-01），用来判断证据是否晚于申请日")
        if name == "matrix":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
            c.add_argument("--title", help="专利名称")
            c.add_argument("--patent-no", help="专利号")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "matrix": cmd_matrix}, argv)


if __name__ == "__main__":
    sys.exit(main())
