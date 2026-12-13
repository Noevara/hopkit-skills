"""学情分析·成绩统计·临界生：读一份成绩表（学号、姓名、班级、语文/数学/英语/物理/化学，
表头带满分），逐科算均分、最高最低、及格率、优秀率、标准差，算总分和班排/级排、单科短板、
临界生、分数段，有「上次成绩」sheet 时算进步退步，出《学情分析.xlsx》和《讲评建议.docx》。
全部在本机算，不联网、不调模型、不上传成绩。"""
from __future__ import annotations

import argparse
import math
import re
import statistics
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

SUBJECTS = ("语文", "数学", "英语", "物理", "化学")
SUB_ALIAS = {
    "语文": ("语文", "国语", "语"),
    "数学": ("数学", "数"),
    "英语": ("英语", "英文", "外语", "英"),
    "物理": ("物理", "物"),
    "化学": ("化学", "化"),
}
DEFAULT_FULL = {"语文": 150, "数学": 150, "英语": 150, "物理": 100, "化学": 100}
PASS_RATE = 0.60          # 及格线 = 满分的 60%
GOOD_RATE = 0.85          # 优秀线 = 满分的 85%
CRIT = 10.0               # 临界生：离目标线 ±10 分
BAND = 10.0               # 分数段：每 10 分一档
TOP_N = 10                # 进步/退步各列前 10
SD_K = 1.0                # 低于班均 1 个标准差算短板
MISS_WORDS = ("缺考", "免考", "未考", "请假", "缺席", "弃考", "未参加", "旷考", "免试")
NO_CLASS = "（未填班级）"
CRIT_FULL = "满分"

ROLE_ALIAS = (
    ("sid", ("学号", "考号", "准考证号", "学籍号", "学生编号", "学生号", "编号", "id")),
    ("name", ("姓名", "学生姓名", "名字", "学生", "name")),
    ("cls", ("班级", "班别", "行政班", "教学班", "所在班级", "班", "class")),
    ("total", ("总分", "总成绩", "成绩合计", "合计", "总计", "total")),
)
ROLE_NAME = {"sid": "学号", "name": "姓名", "cls": "班级", "total": "总分"}
SUB_NAME = {"语文": "语文", "数学": "数学", "英语": "英语", "物理": "物理", "化学": "化学"}


# ---------- 小工具 ----------

def _txt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:  # NaN
            return ""
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return _g(v)
    return str(v).strip()


def _g(x):
    """数字转字符串：3.0 → 3，2.5 → 2.5。"""
    try:
        f = float(x)
    except (TypeError, ValueError):
        return str(x)
    if abs(f - round(f)) < 1e-9:
        return str(int(round(f)))
    return f"{f:.2f}".rstrip("0").rstrip(".")


def fmt(x, nd=1):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def signed(x, nd=1):
    try:
        v = float(x)
    except (TypeError, ValueError):
        return str(x)
    if abs(v) < 1e-9:
        return "0"
    return f"{v:+,.{nd}f}"


def pct(x, nd=1):
    if x is None:
        return "—"
    return f"{x * 100:,.{nd}f}%"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def _v(x):
    """写进 Excel 时尽量用数字：整的写成 int，其余保留 float。"""
    try:
        f = float(x)
    except (TypeError, ValueError):
        return x
    return int(round(f)) if abs(f - round(f)) < 1e-9 else f


def _blank(v):
    return _txt(v) in ("", "-", "—", "–", "无", "/", "﹣")


def _num(v):
    """宽容地读数字：去逗号、空格、分、元；认不出抛 ValueError。"""
    s = unicodedata.normalize("NFKC", _txt(v))
    s = (s.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
         .replace("分", "").replace("元", "").replace("¥", "").replace("￥", ""))
    s = s.replace("＋", "+").replace("（", "(").replace("）", ")")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    if s in ("", "+", "-"):
        raise ValueError("空")
    return float(s)


def norm_key(v):
    """表头比对的键：去掉括号里的说明（满分就在括号里）、空格、标点和大小写。"""
    s = _txt(v)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[\s　:：*＊.。、%％]+", "", s)
    return s.lower()


def head_full(v):
    """从表头里抠满分：「语文（150）」「数学(150分)」→ 150.0。"""
    m = re.search(r"[（(]\s*(\d+(?:\.\d+)?)\s*分?\s*[）)]", _txt(v))
    if m:
        return float(m.group(1))
    return None


def role_of(key):
    for rid, names in ROLE_ALIAS:
        if key in names:
            return rid
    for rid, names in ROLE_ALIAS:
        for n in names:
            if len(n) >= 2 and key.startswith(n):
                return rid
    return None


def sub_of(key):
    for s in SUBJECTS:
        for a in SUB_ALIAS[s]:
            if key == a:
                return s
        for a in SUB_ALIAS[s]:
            if len(a) >= 2 and key.startswith(a):
                return s
    return None


def read_score(v):
    """返回 (分数 或 None, 状态)：状态是 ""、缺考、或「非数字：xxx」。"""
    s = _txt(v)
    if _blank(v):
        return None, "缺考"
    for w in MISS_WORDS:
        if w in s:
            return None, "缺考"
    try:
        return _num(v), ""
    except ValueError:
        return None, f"非数字：{s[:10]}"


# ---------- 读表 ----------

def _sheets(f):
    """返回 [(工作表名, 二维列表)]，跳过全空的工作表。"""
    suf = f.suffix.lower()
    if suf == ".csv":
        import csv
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            try:
                text = raw.decode(enc)
                break
            except (UnicodeDecodeError, UnicodeError):
                continue
        if text is None:
            text = raw.decode("utf-8", "replace")
        return [("", [list(r) for r in csv.reader(text.splitlines())])]
    if suf not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 是 {f.suffix} 文件，只认 .xlsx 和 .csv（.xls 先在 Excel 里另存为 .xlsx）")
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    try:
        out = []
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if any(any(not _blank(v) for v in r) for r in rows):
                out.append((ws.title, rows))
        if not out:
            raise hk.UserError(f"{f.name} 是空的：里面一张有数据的表都没有")
        return out
    finally:
        wb.close()


def parse_head(headers):
    """认表头：返回 {"cols": {角色: 列号}, "subs": {科目: 列号}, "fulls": {科目: 满分}}。"""
    cols, subs, fulls = {}, {}, {}
    for i, h in enumerate(headers):
        raw = _txt(h)
        if not raw:
            continue
        key = norm_key(raw)
        if not key:
            continue
        rid = role_of(key)
        if rid:
            if rid not in cols:
                cols[rid] = i
            continue
        s = sub_of(key)
        if s and s not in subs:
            subs[s] = i
            fl = head_full(raw)
            if fl:
                fulls[s] = fl
    return {"cols": cols, "subs": subs, "fulls": fulls}


def head_score(h):
    p = parse_head(h)
    n = len(p["subs"])
    if not n:
        return 0
    return n * 2 + (3 if "sid" in p["cols"] else 0) + (3 if "name" in p["cols"] else 0)


def find_head(rows):
    """表头不一定在第一行：前 12 行里挑最像表头的一行。"""
    best, bi = 0, None
    for i, r in enumerate(rows[:12]):
        s = head_score(r)
        if s > best:
            best, bi = s, i
    if bi is None:
        return None, None
    return bi, parse_head(rows[bi])


def data_rows(rows, hrow):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if r and any(not _blank(v) for v in r):
            out.append((i + 1, r))   # 行号按 Excel 的算法（从 1 开始）
    return out


def is_full_row(r, cols):
    """「满分」行：姓名/学号那一格写的是满分。"""
    for rid in ("name", "sid", "cls"):
        if rid in cols:
            j = cols[rid]
            if j < len(r) and _txt(r[j]) in (CRIT_FULL, "满分值", "总分满分", "各科满分"):
                return True
    return False


def parse_full_arg(text):
    """--full 语文=150,数学=150 → {"语文": 150.0, "数学": 150.0}"""
    out = {}
    if not text:
        return out
    for part in re.split(r"[,，;；\s]+", text):
        if not part:
            continue
        m = re.match(r"(.+?)[=:：](\d+(?:\.\d+)?)$", part)
        if not m:
            raise hk.UserError(f"--full 写错了：{part}。写成 语文=150,数学=150 这样")
        s = sub_of(norm_key(m.group(1)))
        if not s:
            raise hk.UserError(f"--full 里的科目认不出：{m.group(1)}。只有 语文 数学 英语 物理 化学")
        out[s] = float(m.group(2))
    return out


# ---------- 解析成学生记录 ----------

def build_records(rows, hrow, head, fulls):
    """把表行变成学生记录。返回 (records, fulls_used, notes)。"""
    cols, subs = head["cols"], head["subs"]
    subjects = [s for s in SUBJECTS if s in subs]
    fulls = dict(fulls)
    for s in subjects:
        fulls.setdefault(s, DEFAULT_FULL[s])
    recs, notes = [], []
    for rn, r in data_rows(rows, hrow):
        if is_full_row(r, cols):
            for s in subjects:
                j = subs[s]
                if j < len(r) and not _blank(r[j]):
                    try:
                        fulls[s] = _num(r[j])
                    except ValueError:
                        pass
            notes.append(f"第 {rn} 行是「满分」行，按它取了各科满分")
            continue
        rec = {"row": rn, "scores": {}, "state": {}}
        for rid in ("sid", "name", "cls"):
            j = cols.get(rid)
            rec[rid] = _txt(r[j]) if j is not None and j < len(r) else ""
        for s in subjects:
            j = subs[s]
            val, why = read_score(r[j] if j < len(r) else None)
            rec["scores"][s] = val
            rec["state"][s] = why
        rec["cls"] = rec["cls"] or NO_CLASS
        if not rec["sid"] and not rec["name"]:
            continue
        recs.append(rec)
    return recs, fulls, subjects, notes


def load_table(f, sheet=None):
    """读主表：返回 (标题, rows, hrow, head, all_sheets)。"""
    sheets = _sheets(f)
    picked = None
    if sheet:
        for i, (title, rows) in enumerate(sheets):
            if title == sheet or str(i + 1) == str(sheet):
                picked = (title, rows)
                break
        if picked is None:
            names = "、".join(t or "Sheet1" for t, _ in sheets)
            raise hk.UserError(f"表里没有叫「{sheet}」的工作表。有的是：{names}")
    else:
        picked = max(sheets, key=lambda x: head_score(_head_row(x[1])))
    title, rows = picked
    hrow, head = find_head(rows)
    if hrow is None or not head["subs"]:
        raise hk.UserError(
            f"{f.name}（{title or 'Sheet1'}）没认出成绩列：表头要有 学号、姓名、班级，"
            "再加语文、数学、英语、物理、化学各一列（表头写成「语文（150）」这样带满分更准）")
    if "sid" not in head["cols"] and "name" not in head["cols"]:
        raise hk.UserError("没认出学号列，也没认出姓名列：至少留一列写学号或姓名，不然排不了名")
    return title, rows, hrow, head, sheets


def _head_row(rows):
    hrow, _ = find_head(rows)
    return rows[hrow] if hrow is not None else []


def load_last(f, sheets, main_title, fulls, subjects, last_sheet=None):
    """读「上次成绩」：返回 {学号或姓名: 上次总分} 或 None。"""
    cand = None
    if last_sheet:
        for title, rows in sheets:
            if title == last_sheet:
                cand = (title, rows)
                break
        if cand is None:
            raise hk.UserError(f"没有叫「{last_sheet}」的工作表")
    else:
        for title, rows in sheets:
            if title == main_title:
                continue
            if any(k in title for k in ("上次", "上回", "前次", "上一次", "上次成绩")):
                cand = (title, rows)
                break
    if cand is None:
        return None, None
    title, rows = cand
    hrow, head = find_head(rows)
    if hrow is None or not head["subs"]:
        return None, None
    subs = [s for s in SUBJECTS if s in head["subs"]]
    base = dict(fulls)
    base.update(head["fulls"])      # 上次成绩表头写了满分就按它的算（两次满分可能不同）
    for s in subs:
        base.setdefault(s, DEFAULT_FULL[s])
    out, name_out = {}, {}
    for rn, r in data_rows(rows, hrow):
        if is_full_row(r, head["cols"]):
            for s in subs:
                j = head["subs"][s]
                if j < len(r) and not _blank(r[j]):
                    try:
                        base[s] = _num(r[j])
                    except ValueError:
                        pass
            continue
        sid = name = ""
        if "sid" in head["cols"]:
            j = head["cols"]["sid"]
            sid = _txt(r[j]) if j < len(r) else ""
        if "name" in head["cols"]:
            j = head["cols"]["name"]
            name = _txt(r[j]) if j < len(r) else ""
        tot = None
        if "total" in head["cols"]:
            j = head["cols"]["total"]
            val, why = read_score(r[j] if j < len(r) else None)
            tot = val
        if tot is None and subs:
            vals = []
            ok = True
            for s in subs:
                j = head["subs"][s]
                val, why = read_score(r[j] if j < len(r) else None)
                if val is None:
                    ok = False
                    break
                vals.append(val)
            if ok and vals:
                tot = sum(vals)
        if tot is None:
            continue
        if sid:
            out[sid] = tot
        if name:
            name_out[name] = tot
    full_used = {s: base[s] for s in subs} if subs else {}
    return ({"sid": out, "name": name_out, "title": title, "subs": subs,
             "fulls": full_used, "total": sum(full_used.values()) if full_used else None}, title)


# ---------- 统计 ----------

def _sd(vals):
    if len(vals) < 2:
        return None
    return statistics.stdev(vals)


def subject_stats(recs, subjects, fulls, by_class=None):
    """每个科目的统计。by_class 传班级时只算这个班。"""
    out = {}
    for s in subjects:
        vals = [r["scores"][s] for r in recs
                if r["scores"].get(s) is not None and (by_class is None or r["cls"] == by_class)]
        full = fulls[s]
        pass_line, good_line = full * PASS_RATE, full * GOOD_RATE
        if not vals:
            out[s] = {"full": full, "n": 0, "mean": None, "max": None, "min": None,
                      "sd": None, "pass": None, "good": None,
                      "pass_line": pass_line, "good_line": good_line,
                      "pass_n": 0, "good_n": 0, "miss": 0}
            continue
        out[s] = {
            "full": full, "n": len(vals),
            "mean": sum(vals) / len(vals), "max": max(vals), "min": min(vals),
            "sd": _sd(vals),
            "pass_line": pass_line, "good_line": good_line,
            "pass_n": sum(1 for v in vals if v >= pass_line - 1e-9),
            "good_n": sum(1 for v in vals if v >= good_line - 1e-9),
            "miss": sum(1 for r in recs if r["scores"].get(s) is None
                        and (by_class is None or r["cls"] == by_class)),
        }
        out[s]["pass"] = out[s]["pass_n"] / len(vals)
        out[s]["good"] = out[s]["good_n"] / len(vals)
    return out


def comp_rank(scores):
    """竞赛式排名（并列同名次，后面跳号）：{下标: 名次}，分数高在前。"""
    idx = sorted(scores, key=lambda i: (-scores[i], i))
    out, last_val, last_rank = {}, None, 0
    for pos, i in enumerate(idx, 1):
        v = scores[i]
        if last_val is not None and abs(v - last_val) < 1e-9:
            out[i] = last_rank
        else:
            out[i] = pos
            last_rank, last_val = pos, v
    return out


def analyze_model(f, recs, fulls, subjects, line=None, last=None):
    total_full = sum(fulls[s] for s in subjects)
    classes = sorted({r["cls"] for r in recs})
    for i, r in enumerate(recs):
        r["idx"] = i
        taken = [r["scores"][s] for s in subjects if r["scores"].get(s) is not None]
        r["total"] = sum(taken) if taken else None
        r["miss"] = [s for s in subjects if r["scores"].get(s) is None]
        r["complete"] = not r["miss"] and r["total"] is not None
        r["short"] = []
        r["progress"] = None
        r["old"] = None
        r["cls_rank"] = None
        r["grade_rank"] = None

    if line is None:
        line = total_full * PASS_RATE
    if not (0 < line <= total_full):
        raise hk.UserError(f"目标线 {_g(line)} 分不合理：要在 1 到总分满分 {_g(total_full)} 之间")

    full_stu = [r for r in recs if r["complete"]]

    # 总分：班级均分、年级均分
    cls_mean, cls_n = {}, {}
    for c in classes:
        vals = [r["total"] for r in full_stu if r["cls"] == c]
        cls_n[c] = len(vals)
        cls_mean[c] = sum(vals) / len(vals) if vals else None
    all_mean = sum(r["total"] for r in full_stu) / len(full_stu) if full_stu else None
    all_sd = _sd([r["total"] for r in full_stu]) if full_stu else None

    for r in recs:
        r["cls_mean"] = cls_mean.get(r["cls"])
        r["gap"] = (r["total"] - r["cls_mean"]) if (r["complete"] and r["cls_mean"] is not None) else None

    # 排名
    grade_rank = comp_rank({r["idx"]: r["total"] for r in full_stu})
    for c in classes:
        sub = [r for r in full_stu if r["cls"] == c]
        rk = comp_rank({r["idx"]: r["total"] for r in sub})
        for r in sub:
            r["cls_rank"] = rk[r["idx"]]
    for r in recs:
        r["grade_rank"] = grade_rank.get(r["idx"])

    # 科目统计（全年级 + 每班）
    st_all = subject_stats(recs, subjects, fulls)
    st_cls = {c: subject_stats(recs, subjects, fulls, c) for c in classes}

    # 短板科：低于本班均分 1 个标准差
    for r in recs:
        st = st_cls.get(r["cls"], st_all)
        for s in subjects:
            v = r["scores"].get(s)
            if v is None:
                continue
            m, sd = st[s]["mean"], st[s]["sd"]
            if m is not None and sd and v < m - SD_K * sd:
                r["short"].append(s)

    # 临界生
    crit = [r for r in full_stu if abs(r["total"] - line) <= CRIT + 1e-9]
    crit.sort(key=lambda r: (abs(r["total"] - line), -r["total"]))

    # 分数段（总分，每 10 分一档）
    bands = {}
    for r in full_stu:
        lo = math.floor(r["total"] / BAND) * BAND
        bands.setdefault(lo, []).append(r)
    for lo in bands:
        bands[lo].sort(key=lambda r: -r["total"])
    bkeys = sorted(bands, reverse=True)

    # 进步退步
    progress = None
    if last:
        by_sid, by_name = last["sid"], last["name"]
        matched = same_full = 0
        for r in recs:
            if not r["complete"]:
                continue
            old = by_sid.get(r["sid"]) if r["sid"] else None
            if old is None and r["name"]:
                old = by_name.get(r["name"])
            if old is None:
                continue
            matched += 1
            r["old"] = old
            if last.get("total") and abs(last["total"] - total_full) < 1e-9:
                r["progress"] = r["total"] - old
                r["progress_kind"] = "分"
                same_full += 1
            else:
                r["progress"] = r["total"] / total_full * 100 - old / (last["total"] or total_full) * 100
                r["progress_kind"] = "点"
        scored = [r for r in recs if r["progress"] is not None]
        scored.sort(key=lambda r: (-r["progress"], (r["name"] or r["sid"])))
        for i, r in enumerate(scored, 1):
            r["progress_rank"] = i
        progress = {
            "title": last.get("title") or "上次成绩",
            "matched": matched, "scored": len(scored),
            "kind": "点" if scored and scored[0].get("progress_kind") == "点" else "分",
            "same_full": same_full,
            "up": [r for r in scored[:TOP_N] if r["progress"] > 0],
            "down": [r for r in list(reversed(scored))[:TOP_N] if r["progress"] < 0],
            "n_up": sum(1 for r in scored if r["progress"] > 0),
            "n_down": sum(1 for r in scored if r["progress"] < 0),
            "n_same": sum(1 for r in scored if abs(r["progress"]) < 1e-9),
        }

    return {
        "file": f.name, "recs": recs, "fulls": fulls, "subjects": subjects,
        "total_full": total_full, "classes": classes,
        "st_all": st_all, "st_cls": st_cls,
        "cls_mean": cls_mean, "cls_n": cls_n, "all_mean": all_mean, "all_sd": all_sd,
        "line": line, "crit": crit, "bands": bands, "bkeys": bkeys,
        "full_stu": full_stu, "n": len(recs), "n_full": len(full_stu),
        "progress": progress,
        "pass_line": total_full * PASS_RATE, "good_line": total_full * GOOD_RATE,
    }


# ---------- 控制台输出 ----------

def print_overview(m):
    print(f"学情分析：{m['file']}　{len(m['classes'])} 个班　{m['n']} 名学生"
          f"（全科参考 {m['n_full']} 人）　总分满分 {_g(m['total_full'])}")
    print("科目：" + "、".join(f"{s}（满分 {_g(m['fulls'][s])}）" for s in m["subjects"]))
    print()
    print(pad("科目", 8) + pad("满分", 6, True) + pad("均分", 8, True) + pad("最高", 7, True)
          + pad("最低", 7, True) + pad("及格率", 8, True) + pad("优秀率", 8, True) + pad("标准差", 8, True))
    print("-" * 60)
    for s in m["subjects"]:
        st = m["st_all"][s]
        vals = [_g(st["mean"]) if st["mean"] is not None else "—",
                _g(st["max"]) if st["max"] is not None else "—",
                _g(st["min"]) if st["min"] is not None else "—",
                pct(st["pass"]), pct(st["good"]),
                fmt(st["sd"], 2) if st["sd"] is not None else "—"]
        print(pad(s, 8) + pad(_g(st["full"]), 6, True)
              + "".join(pad(v, w, True) for v, w in zip(vals, (8, 7, 7, 8, 8, 8))))
    if m["all_mean"] is not None:
        print("-" * 60)
        print(f"总分：均分 {fmt(m['all_mean'], 1)}　最高 {_g(max(r['total'] for r in m['full_stu']))}"
              f"　最低 {_g(min(r['total'] for r in m['full_stu']))}"
              f"　标准差 {fmt(m['all_sd'], 2) if m['all_sd'] else '—'}　"
              f"及格线 {_g(m['pass_line'])}　优秀线 {_g(m['good_line'])}")
    print()


# ---------- 数据检查 ----------

def check_table(f, sheet=None, last_sheet=None, full_arg=None):
    title, rows, hrow, head, sheets = load_table(f, sheet)
    cols, subs = head["cols"], head["subs"]
    subjects = [s for s in SUBJECTS if s in subs]
    fulls = dict(head["fulls"])
    over = parse_full_arg(full_arg)
    fulls.update(over)
    recs, fulls, subjects, notes = build_records(rows, hrow, head, fulls)

    print(f"检查：{f.name}（工作表：{title or 'Sheet1'}，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出的列：" + ("　".join(
        [f"{ROLE_NAME[r]}={_txt(rows[hrow][cols[r]])}" for r in ("sid", "name", "cls") if r in cols]
        + [f"{SUB_NAME[s]}={_txt(rows[hrow][subs[s]])}（满分 {_g(fulls[s])}）" for s in subjects]))
          or "一列都没认出来")
    print()
    if not recs:
        raise hk.UserError("表里没有学生数据：表头下面至少要有一行成绩")

    issues = []          # (级别, 现象, 怎么补)
    for n in notes:
        print(f"· {n}\n")

    # 列
    if "sid" not in cols:
        issues.append(("✘", "没认出学号列",
                       "加一列「学号」（考号、准考证号也行）。没有学号，上次成绩对不上，重复的人也没法查。"))
    if "name" not in cols:
        issues.append(("✘", "没认出姓名列",
                       "加一列「姓名」，讲评、找人都要用；只有学号时人不好对。"))
    if "cls" not in cols:
        issues.append(("⚠", "没认出班级列",
                       "加一列「班级」，不然班排、班均都算不了，全班当一个大班处理。"))
    for s in SUBJECTS:
        if s not in subs:
            issues.append(("⚠", f"没认出{SUB_NAME[s]}列",
                           f"如果要算{SUB_NAME[s]}，表头加一列「{SUB_NAME[s]}（满分）」；"
                           "这科没有就只算认出来的科目。"))

    # 满分
    has_full_row = any(is_full_row(r, cols) for _, r in data_rows(rows, hrow))
    lost = {s for s in subjects
            if head_full(_txt(rows[hrow][subs[s]])) is None and s not in over}
    if lost and not has_full_row:
        issues.append(("⚠", "这几科的满分没写在表头，按默认值算：" + "、".join(
            f"{SUB_NAME[s]} {_g(fulls[s])}" for s in subjects if s in lost),
            "表头写成「语文（150）」「物理（100）」直接标满分，或用 --full 语文=150,物理=100 指定；"
            "满分数错了，及格率、优秀率、标准差全都跟着错。"))

    # 逐行
    over_rows, neg_rows, miss_rows, bad_rows = [], [], [], []
    for r in recs:
        for s in subjects:
            v = r["scores"].get(s)
            st = r["state"].get(s, "")
            if v is None:
                if st == "缺考":
                    miss_rows.append((r, s))
                else:
                    bad_rows.append((r, s, st))
                continue
            if v > fulls[s] + 1e-9:
                over_rows.append((r, s, v))
            elif v < 0:
                neg_rows.append((r, s, v))

    if over_rows:
        who = "、".join(f"第 {r['row']} 行 {r['name'] or r['sid']} {SUB_NAME[s]}={_g(v)}"
                        for r, s, v in over_rows[:5])
        issues.append(("✘", f"有 {len(over_rows)} 个分数超过满分（{who}{' 等' if len(over_rows) > 5 else ''}）",
                       "两种可能：满分写小了，或者分数录错了（多打一位、看成总分）。"
                       "先核对卷面分和表头括号里的满分，改完再跑 analyze。"))
    if neg_rows:
        who = "、".join(f"第 {r['row']} 行 {r['name'] or r['sid']} {SUB_NAME[s]}={_g(v)}"
                        for r, s, v in neg_rows[:5])
        issues.append(("✘", f"有 {len(neg_rows)} 个负分（{who}{' 等' if len(neg_rows) > 5 else ''}）",
                       "分数不会是负的：多半是格式串了（如「-」当成负号）或录入多打了负号，改回正数。"))
    if bad_rows:
        who = "、".join(f"第 {r['row']} 行 {r['name'] or r['sid']} {SUB_NAME[s]}「{st[4:]}」"
                        for r, s, st in bad_rows[:5])
        issues.append(("✘", f"有 {len(bad_rows)} 个格子的内容认不出（{who}{' 等' if len(bad_rows) > 5 else ''}）",
                       "分数格里只写数字；没考写「缺考」，留空也算缺考，别写「请假未考-」这类混合写法。"))

    # 缺考
    if miss_rows:
        names = []
        for r, s in miss_rows:
            tag = r["name"] or r["sid"]
            if tag not in [x[0] for x in names]:
                names.append((tag, []))
            for x in names:
                if x[0] == tag:
                    x[1].append(SUB_NAME[s])
        lines = "、".join(f"{n}（{'/'.join(ss)}）" for n, ss in names[:8])
        issues.append(("·", f"缺考 {len(names)} 人、{len(miss_rows)} 科次：{lines}"
                             f"{' 等' if len(names) > 8 else ''}",
                       "缺考怎么算：这一科不参与均分、及格率、优秀率、标准差（当它不存在）；"
                       "这名学生算「缺考 n 科」，总分不进排名、不进分数段、不进临界生，但会列在「学生明细」里，"
                       "补考后把分数填回去重跑一次即可。"))

    # 学号/姓名
    seen, dup = {}, []
    for r in recs:
        if not r["sid"]:
            continue
        if r["sid"] in seen:
            dup.append((r["sid"], seen[r["sid"]], r["row"]))
        else:
            seen[r["sid"]] = r["row"]
    if dup:
        who = "、".join(f"学号 {sid}（第 {a} 行和第 {b} 行）" for sid, a, b in dup[:5])
        issues.append(("✘", f"学号重复 {len(dup)} 处：{who}{' 等' if len(dup) > 5 else ''}",
                       "同一个人录了两遍，或者学号抄错。删掉重复那一行 / 改成正确学号，"
                       "不然上次成绩会对错人，排名里也会多出一个人。"))
    no_sid = [r for r in recs if not r["sid"]]
    if no_sid:
        issues.append(("⚠", f"有 {len(no_sid)} 名学生没填学号（第 "
                             f"{'、'.join(str(r['row']) for r in no_sid[:5])} 行）",
                       "补上学号；没有学号只能用姓名去对上次成绩，重名就会对错。"))

    # 班级
    no_cls = [r for r in recs if r["cls"] == NO_CLASS]
    if no_cls:
        issues.append(("⚠", f"有 {len(no_cls)} 名学生班级为空（第 "
                             f"{'、'.join(str(r['row']) for r in no_cls[:5])} 行）",
                       "补上班级（如「高一(1)班」）。空班级会被归到「" + NO_CLASS + "」，"
                       "班排、班均、短板都按这一组算，结果会失真。"))

    # 上次成绩
    if len(sheets) > 1:
        info, ltitle = None, None
        try:
            info, ltitle = load_last(f, sheets, title, fulls, subjects, last_sheet)
        except hk.UserError as e:
            issues.append(("✘", str(e), "改成工作表里真实存在的名字。"))
        if info and info["sid"]:
            known = {r["sid"] for r in recs if r["sid"]}
            extra = [k for k in info["sid"] if k not in known]
            lack = [r for r in recs if r["sid"] and r["sid"] not in info["sid"]]
            hit = sum(1 for r in recs if r["sid"] and r["sid"] in info["sid"])
            line = f"「{ltitle}」对上了 {hit} 人"
            if extra:
                line += f"，上次成绩里有 {len(extra)} 个学号这次没有（{('、'.join(extra[:5]))}）"
            if lack:
                line += f"，这次有 {len(lack)} 人在上次成绩里找不到（{('、'.join(r['name'] or r['sid'] for r in lack[:5]))}）"
            if extra or lack:
                issues.append(("⚠", line + "。",
                               "进步退步只算两边都对得上的人；对不上的多是学号写法不一致"
                               "（前导 0、空格、文本/数字），统一一下就能全对上。"))
            else:
                issues.append(("·", line + "，可以算进步退步。",
                               "analyze 会自动读「上次成绩」，出进步/退步前 10。"))

    for level, what, fix in issues:
        print(f"{level} {what}")
        print(f"   → {fix}")
        print()
    hard = sum(1 for i in issues if i[0] == "✘")
    soft = sum(1 for i in issues if i[0] == "⚠")
    if not issues:
        print("没发现问题：列齐、分数都在满分以内、学号不重复、班级都填了。\n")
    print(f"结论：必须改 {hard} 条，建议改 {soft} 条" + ("，改完再跑 analyze。" if hard else "，可以直接跑 analyze。"))
    return 0


# ---------- 分析 ----------

def cmd_analyze(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    title, rows, hrow, head, sheets = load_table(f, a.sheet)
    subjects = [s for s in SUBJECTS if s in head["subs"]]
    fulls = dict(head["fulls"])
    fulls.update(parse_full_arg(a.full))
    recs, fulls, subjects, notes = build_records(rows, hrow, head, fulls)
    if not recs:
        raise hk.UserError("表里没有学生数据：表头下面至少要有一行成绩")

    bad_num = [(r, s) for r in recs for s in subjects
               if r["scores"].get(s) is None and r["state"].get(s) not in ("缺考", "")]
    if bad_num:
        r, s = bad_num[0]
        raise hk.UserError(f"第 {r['row']} 行 {r['name'] or r['sid']} 的{SUB_NAME[s]}认不出"
                           f"（{r['state'].get(s)}）。先把分数改成数字，没考的写「缺考」，再跑 analyze")

    odd = [(r, s) for r in recs for s in subjects
           if r["scores"].get(s) is not None and (r["scores"][s] > fulls[s] + 1e-9 or r["scores"][s] < 0)]
    if odd:
        r0, s0 = odd[0]
        print(f"⚠ 有 {len(odd)} 个分数超出满分或为负（如第 {r0['row']} 行 {r0['name'] or r0['sid']} "
              f"{SUB_NAME[s0]}={_g(r0['scores'][s0])}，满分 {_g(fulls[s0])}），均分、及格率会失真；"
              "先跑 check 核对一下。\n")

    line = a.line
    last = None
    if len(sheets) > 1:
        try:
            last, _ = load_last(f, sheets, title, fulls, subjects, a.last_sheet)
        except hk.UserError:
            last = None
    m = analyze_model(f, recs, fulls, subjects, line=line, last=last)
    m["title"] = title
    m["notes"] = notes

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    if a.out_dir:
        outdir.mkdir(parents=True, exist_ok=True)
    xlsx = hk.new_path(outdir / "学情分析.xlsx")
    docx = hk.new_path(outdir / "讲评建议.docx")

    print_overview(m)
    write_xlsx(xlsx, m)
    write_docx(docx, m)

    print(f"已存：{xlsx}")
    print(f"已存：{docx}")
    top_short = sorted(((s, m["st_all"][s]["mean"] / m["st_all"][s]["full"])
                        for s in subjects if m["st_all"][s]["mean"] is not None), key=lambda x: x[1])
    if top_short:
        s0 = top_short[0][0]
        print(f"\n最该补的科目：{SUB_NAME[s0]}（均分率 {top_short[0][1] * 100:.1f}%，"
              f"及格率 {pct(m['st_all'][s0]['pass'])}）")
    if m["all_mean"] is not None:
        n_pass = sum(1 for r in m["full_stu"] if r["total"] >= m["pass_line"] - 1e-9)
        print(f"总分：均分 {fmt(m['all_mean'], 1)}，及格 {n_pass} 人（{pct(n_pass / m['n_full'])}），"
              f"临界生（离 {_g(m['line'])} 分线 ±{_g(CRIT)}）{len(m['crit'])} 人")
    if m["progress"]:
        p = m["progress"]
        print(f"进步退步：对上 {p['matched']} 人，进步 {p['n_up']} 人、退步 {p['n_down']} 人"
              f"（按总分变化{'（单位：分）' if p['kind'] == '分' else '（满分不同的，按得分率百分点）'}）")
    print("\n接着可以：把《讲评建议.docx》交给 hopkit-report-ppt 做家长会 PPT；"
          "要按知识点补漏，用 hopkit-exam-points 分析这次卷子。")
    return 0


# ---------- Excel ----------

def _head(ws, row, head, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def band_label(lo, total_full):
    hi = min(lo + BAND - 1, total_full)
    if lo >= total_full:
        return _g(total_full)
    return f"{_g(lo)}–{_g(hi)}"


def band_note(lo, n, biggest, m):
    tip = []
    mid = lo + BAND / 2
    if mid >= m["good_line"]:
        tip.append("基础扎实，讲综合题、压轴题，练速度和卷面规范")
    elif mid >= m["pass_line"]:
        tip.append("中等生：抓中档题，把会做的做对，减少无谓丢分")
    elif lo + BAND > m["pass_line"]:
        tip.append("卡在及格线附近：先补必考基础题型，逐个过关")
    else:
        tip.append("基础薄弱：回课本例题和公式，面批作业，先提信心再提分")
    if biggest:
        tip.insert(0, "人数最多")
    return "；".join(tip)


def write_xlsx(out, m):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    subjects = m["subjects"]
    wb = Workbook()

    # ---- 总览 ----
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"学情分析（{m['file']}　{len(m['classes'])} 个班　{m['n']} 名学生）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("本机分析，不联网、不上传成绩；只按表里的分数算，不做排名以外的评价。"
                "缺考科目不计入统计，缺考学生不进排名。")
    ws["A2"].font = Font(size=9, color="787878")

    _head(ws, 4, ["项目", "数值"], "E2EFDA")
    n_pass = sum(1 for r in m["full_stu"] if r["total"] >= m["pass_line"] - 1e-9)
    n_good = sum(1 for r in m["full_stu"] if r["total"] >= m["good_line"] - 1e-9)
    rows = [
        ("班级数", len(m["classes"])),
        ("学生人数", m["n"]),
        ("全科参考人数", m["n_full"]),
        ("缺考（有科目缺考的学生）", m["n"] - m["n_full"]),
        ("科目", "、".join(subjects)),
        ("总分满分", _g(m["total_full"])),
        ("总分级（全年级）均分", fmt(m["all_mean"], 1) if m["all_mean"] is not None else "—"),
        ("总分标准差", fmt(m["all_sd"], 2) if m["all_sd"] is not None else "—"),
        ("总分及格线（满分 60%）", _g(m["pass_line"])),
        ("总分及格人数 / 及格率", f"{n_pass} 人 / {pct(n_pass / m['n_full']) if m['n_full'] else '—'}"),
        ("总分优秀线（满分 85%）", _g(m["good_line"])),
        ("总分优秀人数 / 优秀率", f"{n_good} 人 / {pct(n_good / m['n_full']) if m['n_full'] else '—'}"),
        ("临界生目标线", _g(m["line"]) + ("（默认：总分满分的 60%）" if abs(m["line"] - m["total_full"] * PASS_RATE) < 1e-9
                                        else "（--line 指定）")),
        ("临界生人数（±10 分）", len(m["crit"])),
    ]
    if m["progress"]:
        p = m["progress"]
        rows.append((f"上次成绩（{p['title']}）对上人数", f"{p['matched']} 人"))
        rows.append(("进步 / 退步", f"{p['n_up']} 人 / {p['n_down']} 人"))
    for i, (k, v) in enumerate(rows, 5):
        ws.cell(i, 1, k)
        c = ws.cell(i, 2, v)
        c.alignment = Alignment(horizontal="left")

    r = 5 + len(rows) + 1
    ws.cell(r, 1, "结论").font = Font(bold=True, size=11)
    for i, line in enumerate(conclusions(m), 1):
        ws.cell(r + i, 1, f"{i}.")
        ws.cell(r + i, 2, line).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r + i, start_column=2, end_row=r + i, end_column=9)
    _widths(ws, [30, 26, 14, 12, 14, 14, 12, 12, 12])

    # ---- 学生明细 ----
    ws = wb.create_sheet("学生明细")
    head = (["学号", "姓名", "班级"] + [f"{SUB_NAME[s]}（{_g(m['fulls'][s])}）" for s in subjects]
            + ["总分", "班排", "级排", "与班均差", "短板科", "状态"])
    with_last = m["progress"] is not None
    if with_last:
        head += ["上次总分", "变化"]
    ws["A1"] = "学生明细（按级排；缺考学生排在后面，不参与排名和均分）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("班排 = 本班内名次，级排 = 全年级名次；与班均差 = 本人总分 − 本班总分均分；"
                "短板科 = 低于本班该科均分 1 个标准差")
    ws["A2"].font = Font(size=9, color="787878")
    _head(ws, 4, head)
    order = sorted(m["recs"], key=lambda r: (r["grade_rank"] is None, r["grade_rank"] or 0,
                                             r["cls"], r["sid"] or r["name"]))
    for i, r in enumerate(order, 5):
        vals = [r["sid"], r["name"], r["cls"]]
        for s in subjects:
            v = r["scores"].get(s)
            vals.append(_v(v) if v is not None else "缺考")
        vals += [_v(r["total"]) if r["total"] is not None else "—",
                 r.get("cls_rank") or "—", r.get("grade_rank") or "—",
                 _v(r["gap"]) if r["gap"] is not None else "—",
                 "、".join(r["short"]) or "—",
                 ("缺考：" + "、".join(r["miss"])) if r["miss"] else "全科"]
        if with_last:
            vals += [_v(r["old"]) if r["old"] is not None else "—",
                     _v(r["progress"]) if r["progress"] is not None else "—"]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)
        c_tot = 4 + len(subjects)
        for j in (c_tot + 3, c_tot + 7 if with_last else 0):
            if j and isinstance(ws.cell(i, j).value, (int, float)):
                ws.cell(i, j).number_format = "+0.0;-0.0;0.0"
        if not r["complete"]:
            ws.cell(i, c_tot).font = Font(color="C00000")
        if not r["complete"]:
            ws.cell(i, 1).font = Font(color="808080")
    ws.freeze_panes = "D5"
    _widths(ws, [12, 10, 12] + [10] * len(subjects) + [9, 7, 7, 11, 14, 16] + ([10, 10] if with_last else []))
    r0 = 5 + len(order) + 1
    note = "说明：总分带 * 的缺考未考全，总分只按已考科目累加，不参与排名、均分、分数段和临界生。"
    if with_last:
        note += ("变化 = 本次总分 − 上次总分（分）；两次考试满分不同时改按得分率算（百分点）。")
    ws.cell(r0, 1, note)
    ws.cell(r0, 1).font = Font(size=9, color="787878")

    # ---- 单科 ----
    ws = wb.create_sheet("单科")
    ws["A1"] = "各科统计（及格线 = 满分 × 60%，优秀线 = 满分 × 85%）"
    ws["A1"].font = Font(bold=True, size=12)
    _head(ws, 3, ["科目", "满分", "参考人数", "缺考", "均分", "均分率", "最高", "最低",
                  "标准差", "及格线", "及格人数", "及格率", "优秀线", "优秀人数", "优秀率", "最集中分数段"])
    rr = 4
    for s in subjects:
        st = m["st_all"][s]
        bands = {}
        for r in m["recs"]:
            v = r["scores"].get(s)
            if v is not None:
                lo = math.floor(v / BAND) * BAND
                bands[lo] = bands.get(lo, 0) + 1
        top_band = max(bands.items(), key=lambda kv: (kv[1], -kv[0])) if bands else None
        ws.cell(rr, 1, SUB_NAME[s])
        for j, v in enumerate([
            _g(st["full"]), st["n"], st["miss"],
            fmt(st["mean"], 1) if st["mean"] is not None else "—",
            pct(st["mean"] / st["full"]) if st["mean"] is not None else "—",
            _g(st["max"]) if st["max"] is not None else "—",
            _g(st["min"]) if st["min"] is not None else "—",
            fmt(st["sd"], 2) if st["sd"] is not None else "—",
            _g(st["pass_line"]), st["pass_n"], pct(st["pass"]),
            _g(st["good_line"]), st["good_n"], pct(st["good"]),
            band_label(top_band[0], st["full"]) + f"（{top_band[1]} 人）" if top_band else "—",
        ], 2):
            ws.cell(rr, j, v)
        rr += 1
    rr += 1
    if len(m["classes"]) > 1:
        ws.cell(rr, 1, "分班对比（均分）").font = Font(bold=True, size=11)
        rr += 1
        _head(ws, rr, ["班级", "参考人数"] + [SUB_NAME[s] for s in subjects] + ["总分均分"])
        rr += 1
        for c in m["classes"]:
            ws.cell(rr, 1, c)
            ws.cell(rr, 2, m["cls_n"][c])
            for j, s in enumerate(subjects, 3):
                st = m["st_cls"][c][s]
                ws.cell(rr, j, fmt(st["mean"], 1) if st["mean"] is not None else "—")
            ws.cell(rr, 3 + len(subjects),
                    fmt(m["cls_mean"][c], 1) if m["cls_mean"].get(c) is not None else "—")
            rr += 1
        rr += 1
    ws.cell(rr, 1, "口径：均分、及格率、优秀率、标准差都只算有分的同学（缺考不计入分母）；"
                   "标准差用样本标准差（n−1）。").font = Font(size=9, color="787878")
    _widths(ws, [10, 8, 10, 8, 9, 10, 8, 8, 9, 9, 10, 9, 9, 10, 9, 18])

    # ---- 临界生 ----
    ws = wb.create_sheet("临界生")
    ws["A1"] = f"临界生（总分离目标线 {_g(m['line'])} 分 ±{_g(CRIT)} 分内，按离线的距离从近到远）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "差几分 = 目标线 − 总分：正数是还差几分，负数是已经超线。补哪科看「短板科」和「最弱科」。"
    ws["A2"].font = Font(size=9, color="787878")
    _head(ws, 4, ["#", "学号", "姓名", "班级", "总分", "目标线", "差几分", "状态",
                  "班排", "级排", "短板科", "最弱科", "这科班均", "要补的分"])
    for i, r in enumerate(m["crit"], 1):
        weak, weak_mean, need = weakest(r, m, subjects)
        vals = [i, r["sid"], r["name"], r["cls"], _g(r["total"]), _g(m["line"]),
                signed(m["line"] - r["total"], 1),
                "还差 {0} 分".format(_g(max(0, m["line"] - r["total"]))) if r["total"] < m["line"] - 1e-9
                else "已过线 {0} 分".format(_g(r["total"] - m["line"])),
                r.get("cls_rank") or "—", r.get("grade_rank") or "—",
                "、".join(r["short"]) or "—", SUB_NAME[weak] if weak else "—",
                fmt(weak_mean, 1) if weak_mean is not None else "—",
                _g(need) if need is not None else "—"]
        for j, v in enumerate(vals, 1):
            ws.cell(i + 4, j, v)
    if not m["crit"]:
        ws.cell(5, 1, f"没有临界生：没有学生的总分落在 {_g(m['line'] - CRIT)}–{_g(m['line'] + CRIT)} 分之间。")
    _widths(ws, [5, 12, 10, 12, 8, 8, 9, 14, 7, 7, 14, 9, 9, 9])

    # ---- 分数段 ----
    ws = wb.create_sheet("分数段")
    ws["A1"] = f"总分分数段（每 {_g(BAND)} 分一档，全年级）"
    ws["A1"].font = Font(bold=True, size=12)
    tag = []
    if abs(m["line"] - m["pass_line"]) > 1e-9:
        tag.append(f"目标线 {_g(m['line'])} 分")
    tag += [f"及格线 {_g(m['pass_line'])} 分", f"优秀线 {_g(m['good_line'])} 分"]
    ws["A2"] = ("只统计全科参考的学生；累计占比从上往下累加。"
                + "、".join(tag) + "，讲评建议按档位给。")
    ws["A2"].font = Font(size=9, color="787878")
    _head(ws, 4, ["分数段", "人数", "占比", "累计占比", "学生（前几名）", "讲评建议"])
    biggest = max((len(v) for v in m["bands"].values()), default=0)
    cum, rr = 0, 5
    for lo in m["bkeys"]:
        lst = m["bands"][lo]
        cum += len(lst)
        ws.cell(rr, 1, band_label(lo, m["total_full"]))
        ws.cell(rr, 2, len(lst))
        ws.cell(rr, 3, pct(len(lst) / m["n_full"]) if m["n_full"] else "—")
        ws.cell(rr, 4, pct(cum / m["n_full"]) if m["n_full"] else "—")
        ws.cell(rr, 5, "、".join((r["name"] or r["sid"]) for r in lst[:4])
                + (" 等" if len(lst) > 4 else ""))
        c = ws.cell(rr, 6, band_note(lo, len(lst), len(lst) == biggest, m))
        c.alignment = Alignment(wrap_text=True, vertical="top")
        rr += 1
    if not m["bkeys"]:
        ws.cell(5, 1, "没有可统计的分数。")
    _widths(ws, [12, 7, 8, 9, 34, 42])

    wb.save(str(out))


def weakest(r, m, subjects):
    """这名学生最弱的一科（得分率最低），返回 (科目, 该科班均, 差班均多少分)。"""
    best = (None, None, None)
    rate = None
    for s in subjects:
        v = r["scores"].get(s)
        if v is None:
            continue
        st = m["st_cls"].get(r["cls"], m["st_all"])[s]
        rr = v / st["full"]
        if rate is None or rr < rate:
            rate = rr
            best = (s, st["mean"], (st["mean"] - v) if st["mean"] is not None else None)
    return best


def conclusions(m):
    out = []
    if m["all_mean"] is not None:
        out.append(f"全年级（{len(m['classes'])} 个班、{m['n_full']} 人）总分均分 {fmt(m['all_mean'], 1)}，"
                   f"最高 {_g(max(r['total'] for r in m['full_stu']))}、"
                   f"最低 {_g(min(r['total'] for r in m['full_stu']))}。")
    rates = [(s, m["st_all"][s]["mean"] / m["st_all"][s]["full"], m["st_all"][s])
             for s in m["subjects"] if m["st_all"][s]["mean"] is not None]
    if rates:
        rates.sort(key=lambda x: x[1])
        worst, wrate, wst = rates[0]
        best_s, brate, bst = rates[-1]
        out.append(f"最弱的是{SUB_NAME[worst]}：均分 {fmt(wst['mean'], 1)}（均分率 {wrate * 100:.1f}%），"
                   f"及格率 {pct(wst['pass'])}，优秀率 {pct(wst['good'])}。"
                   f"最强的是{SUB_NAME[best_s]}（均分率 {brate * 100:.1f}%）。")
        gap = (brate - wrate) * 100
        if gap >= 8:
            out.append(f"科与科之间差了 {gap:.1f} 个百分点，班内偏科的不少，讲评时先把最弱那科的基础题过一遍。")
    if m["all_sd"] is not None:
        cv = m["all_sd"] / m["all_mean"] if m["all_mean"] else 0
        L = "两极分化明显" if cv >= 0.2 else ("有一定差距" if cv >= 0.12 else "整体比较齐")
        out.append(f"总分标准差 {fmt(m['all_sd'], 2)}（变异系数 {cv * 100:.1f}%），{L}，"
                   + ("要分层布置作业、分层讲评。" if cv >= 0.2 else "可以按同一节奏推进，个别辅导补差。"))
    n_short = sum(1 for r in m["recs"] if r["short"])
    if n_short:
        cnt = {}
        for r in m["recs"]:
            for s in r["short"]:
                cnt[s] = cnt.get(s, 0) + 1
        top = sorted(cnt.items(), key=lambda kv: -kv[1])[:2]
        out.append(f"有 {n_short} 人存在单科短板（低于本班该科均分 1 个标准差），"
                   f"集中在" + "、".join(f"{SUB_NAME[s]}（{n} 人）" for s, n in top) + "。")
    if m["crit"]:
        below = sum(1 for r in m["crit"] if r["total"] < m["line"] - 1e-9)
        out.append(f"临界生 {len(m['crit'])} 人，其中 {below} 人还在目标 {_g(m['line'])} 分以下，"
                   "是这次讲评最该盯住的人。")
    if m["progress"]:
        p = m["progress"]
        out.append(f"和「{p['title']}」比：进步 {p['n_up']} 人、退步 {p['n_down']} 人，"
                   f"对上 {p['matched']} 人（按总分{'变化' if p['kind'] == '分' else '得分率变化'}）。")
    if not out:
        out.append("表里的科目一列都没认出来，先把表头补齐再分析。")
    return out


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

    def bullet(self, text, size=10.5):
        q = self.d.add_paragraph(style="List Bullet")
        q.paragraph_format.line_spacing = 1.35
        q.paragraph_format.space_after = 1
        self.run(q, text, size)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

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


def write_docx(out, m):
    d = Doc()
    subjects = m["subjects"]
    d.p("学情分析与讲评建议", 20, "黑体", True, center=True, after=2)
    d.p(f"{m['file']}　｜　{len(m['classes'])} 个班 {m['n']} 人　｜　科目 "
        + "、".join(subjects), 9.5, color=(110, 110, 110), center=True, after=2)
    d.p("本机分析，不联网、不上传成绩；只按表里的分数算", 9, color=(140, 140, 140), center=True, after=10)

    # 一、班级整体
    d.h("一、班级整体")
    for line in conclusions(m):
        d.p(line, 10.5, after=3)
    d.p("各科统计", 11, "黑体", True, before=4, after=2)
    rows = []
    for s in subjects:
        st = m["st_all"][s]
        rows.append([SUB_NAME[s], _g(st["full"]), str(st["n"]),
                     fmt(st["mean"], 1) if st["mean"] is not None else "—",
                     pct(st["mean"] / st["full"]) if st["mean"] is not None else "—",
                     _g(st["max"]) if st["max"] is not None else "—",
                     _g(st["min"]) if st["min"] is not None else "—",
                     pct(st["pass"]), pct(st["good"]),
                     fmt(st["sd"], 1) if st["sd"] is not None else "—"])
    d.table(["科目", "满分", "参考", "均分", "均分率", "最高", "最低", "及格率", "优秀率", "标准差"],
            rows, [1.7, 1.4, 1.3, 1.7, 1.7, 1.3, 1.3, 1.7, 1.7, 1.7], 8.5)
    d.hint("及格 = 满分的 60%，优秀 = 满分的 85%；均分、比率只算有分的同学，缺考不计入分母。")

    if len(m["classes"]) > 1:
        d.p("分班对比", 11, "黑体", True, before=4, after=2)
        rows = []
        for c in m["classes"]:
            rows.append([c, str(m["cls_n"][c])]
                        + [fmt(m["st_cls"][c][s]["mean"], 1) if m["st_cls"][c][s]["mean"] is not None else "—"
                           for s in subjects]
                        + [fmt(m["cls_mean"][c], 1) if m["cls_mean"].get(c) is not None else "—"])
        d.table(["班级", "参考人数"] + [SUB_NAME[s] for s in subjects] + ["总分均分"],
                rows, [3.0, 1.4] + [1.8] * len(subjects) + [2.0], 8.5)
        d.hint("班排按本班算，级排按全部班级一起算；两班差距大的科目，备课组先统一进度和难度。")

    # 二、进步
    d.h("二、Top 进步" + ("（对比上次成绩）" if m["progress"] else ""))
    p = m["progress"]
    if not p:
        d.p("这份表里没有「上次成绩」工作表，算不了进步退步。要算的话，在同一个文件里加一张名字带「上次」的表，"
            "列上 学号、姓名 和各科分数（或者直接一列总分），再跑一次 analyze。", 10.5)
    elif not p["scored"]:
        d.p(f"找到了「{p['title']}」，但没有一名学生两边都对得上（学号/姓名对不上，或者上次成绩缺科目）。"
            "先跑 check 看是哪几个人对不上。", 10.5)
    else:
        unit = "分" if p["kind"] == "分" else "个百分点"
        d.p(f"对上 {p['matched']} 人：进步 {p['n_up']} 人、退步 {p['n_down']} 人、基本持平 {p['n_same']} 人。"
            f"下面是进步最多的 {len(p['up'])} 人和退步最多的 {len(p['down'])} 人（按总分变化，单位：{unit}）。", 10.5)
        if p["up"]:
            d.p("进步最多的同学", 11, "黑体", True, before=4, after=2)
            d.table(["#", "姓名", "班级", "本次总分", "上次总分", "变化"],
                    [[str(i), r["name"] or r["sid"], r["cls"], _g(r["total"]),
                      _g(r["old"]), signed(r["progress"], 1)]
                     for i, r in enumerate(p["up"], 1)],
                    [1.0, 2.4, 3.0, 2.6, 2.6, 2.4], 9.5)
            d.p("先请这几位说说怎么做到的（哪一科、用了什么方法），在班里讲，比老师说三遍都管用。", 10)
        if p["down"]:
            d.p("退步最多的同学", 11, "黑体", True, before=4, after=2)
            d.table(["#", "姓名", "班级", "本次总分", "上次总分", "变化"],
                    [[str(i), r["name"] or r["sid"], r["cls"], _g(r["total"]),
                      _g(r["old"]), signed(r["progress"], 1)]
                     for i, r in enumerate(p["down"], 1)],
                    [1.0, 2.4, 3.0, 2.6, 2.6, 2.4], 9.5)
            d.p("退步的同学单独聊，先问清楚是状态、作业还是某一科掉下来了；不要在全班点名批评。", 10)

    # 三、需要关注
    d.h("三、需要关注")
    if m["crit"]:
        d.p(f"临界生 {len(m['crit'])} 人（离目标线 {_g(m['line'])} 分 ±{_g(CRIT)} 分）", 11, "黑体", True, before=4, after=2)
        rows = []
        for i, r in enumerate(m["crit"][:15], 1):
            weak, wm, need = weakest(r, m, subjects)
            rows.append([str(i), r["name"] or r["sid"], r["cls"], _g(r["total"]),
                         signed(m["line"] - r["total"], 1),
                         "、".join(r["short"]) or "—", SUB_NAME[weak] if weak else "—",
                         fmt(need, 1) if need is not None else "—"])
        d.table(["#", "姓名", "班级", "总分", "差几分", "短板科", "最弱科", "差班均"],
                rows, [0.9, 2.2, 2.8, 1.6, 1.6, 2.8, 1.6, 1.6], 8.5)
        d.hint("差几分 = 目标线 − 总分（正数还差着，负数已超线）；按离线的距离从近到远排。"
               + ("表中只列前 15 人，全部见「学情分析.xlsx」的临界生页。" if len(m["crit"]) > 15 else ""))
    else:
        d.p(f"没有分数落在目标线 {_g(m['line'])} 分 ±{_g(CRIT)} 分之间的学生。"
            "要看别的线，跑 analyze 时加 --line 指定（如 --line 420）。", 10.5)

    short_cnt = {}
    for r in m["recs"]:
        for s in r["short"]:
            short_cnt[s] = short_cnt.get(s, 0) + 1
    if short_cnt:
        d.p("单科短板集中在哪", 11, "黑体", True, before=4, after=2)
        for s, n in sorted(short_cnt.items(), key=lambda kv: -kv[1]):
            names = [r["name"] or r["sid"] for r in m["recs"] if s in r["short"]]
            d.bullet(f"{SUB_NAME[s]}：{n} 人低于本班该科均分 1 个标准差——"
                     + "、".join(names[:8]) + (" 等" if len(names) > 8 else ""), 10)

    lack = [r for r in m["recs"] if not r["complete"]]
    if lack:
        d.p("缺考", 11, "黑体", True, before=4, after=2)
        d.p("这次有 " + str(len(lack)) + " 人缺考："
            + "、".join(f"{r['name'] or r['sid']}（缺{'、'.join(r['miss'])}）" for r in lack[:10])
            + "。缺考那一科不算进均分和及格率，这些同学也不进排名；补考后把分填回去重跑一次。", 10.5)

    # 四、下步教学建议
    d.h("四、下步教学建议")
    for line in teaching_tips(m):
        d.bullet(line, 10.5)

    # 五、口径
    d.h("五、统计口径")
    for line in [
        "及格 = 得分 ≥ 满分 × 60%；优秀 = 得分 ≥ 满分 × 85%；满分取表头括号里的数，没写的用 --full 或默认（语数英 150，理化 100）。",
        "均分、最高、最低、标准差、及格率、优秀率都只算有分的同学；标准差用样本标准差（n−1）。",
        "总分 = 各科之和；有科目缺考的学生不参与总分均分、排名、分数段和临界生，只在明细里列出来。",
        "班排在本班内排，级排在全年级（表里所有班级）排；并列同名次，后面跳号。",
        "短板科 = 该科得分低于本班该科均分 1 个标准差（标准差为 0 时不判）。",
        f"临界生 = 总分在目标线 ±{_g(CRIT)} 分内；目标线默认总分满分的 60%，可用 --line 指定。",
        f"分数段每 {_g(BAND)} 分一档；进步退步按总分变化排，两次满分不同时改按得分率（百分点）比。",
    ]:
        d.bullet(line, 9.5)
    d.hint("分数只说明这次考得怎么样，不等于学生行不行；讲评对事不对人，别在班里念排名。")
    d.save(out)


def teaching_tips(m):
    tips = []
    rates = [(s, m["st_all"][s]["mean"] / m["st_all"][s]["full"], m["st_all"][s])
             for s in m["subjects"] if m["st_all"][s]["mean"] is not None]
    rates.sort(key=lambda x: x[1])
    if rates:
        s, r, st = rates[0]
        tips.append(f"先补{SUB_NAME[s]}：均分率只有 {r * 100:.1f}%，及格率 {pct(st['pass'])}。"
                    f"讲评留 20 分钟专讲这科的基础题和必考题型，把全班都错的题挑出来重讲一遍，"
                    f"再出 5 道同类变式当堂做。")
    low = [r for r in m["full_stu"] if r["total"] < m["pass_line"]]
    if low:
        tips.append(f"总分不及格的 {len(low)} 人（{pct(len(low) / m['n_full'])}）："
                    "这批人缺的是基础不是难题，作业分层，先保证课本例题、单词、公式这类必得分拿到手，"
                    "每周面批一次。")
    if m["crit"]:
        below = [r for r in m["crit"] if r["total"] < m["line"] - 1e-9]
        if below:
            tips.append(f"临界生里 {len(below)} 人还在线下：按「最弱科 + 差班均分」列个补漏清单，"
                        "一个人盯一科，两周一小测，看分有没有挪动。")
    if rates and rates[-1][1] - rates[0][1] >= 0.08:
        tips.append(f"最弱和最强行差 {(rates[-1][1] - rates[0][1]) * 100:.0f} 个百分点："
                    "备课组对一下进度和作业量，别让弱科越拖越弱。")
    if m["all_sd"] and m["all_mean"] and m["all_sd"] / m["all_mean"] >= 0.2:
        tips.append("两极分化明显：同一份卷子分成基础卷和提高卷两份作业，讲评时先讲全班都错的，"
                    "再给前面的人单独加一道综合题。")
    if m["progress"] and m["progress"]["down"]:
        n = len(m["progress"]["down"])
        tips.append(f"退步明显的 {n} 人单独聊：问清楚是状态、作息、手机还是某一科跟不上了，"
                    "别一上来就谈分数。")
    if m["progress"] and m["progress"]["up"]:
        tips.append("把进步最大的几位请上台讲方法（怎么复习、错题怎么整理），同学之间的经验比老师说更管用。")
    tips.append("讲评课别从头讲到尾：先给 5 分钟自己改错，再挑 3 道错得最多的题讲思路，"
                "最后留 10 分钟做同类题当堂验收。")
    return tips


# ---------- 示例数据 ----------

SURNAME = list("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁宋谢唐许韩冯邓曹彭曾肖田董袁潘蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦方白邹孟熊秦邱江尹薛段雷侯")
GIVEN = ("子涵 雨辰 思远 欣怡 浩宇 佳琪 嘉怡 明轩 雅静 一鸣 雨欣 博文 诗涵 俊杰 欣哲 可欣 "
         "梓萱 宇轩 若曦 子墨 书瑶 奕辰 思彤 泽宇 文博 欣然 雨泽 晨曦 嘉豪 语桐 浩然 若涵 "
         "天宇 锦程 若溪 皓轩 秋月 明哲 子瑜 亦凡 心怡 承宇 雨桐 睿哲 书瑶 沐阳 雅思 泓毅").split()


def sample_students(seed=20260101):
    """48 名学生、2 个班，分数固定可复现。"""
    import random
    rng = random.Random(seed)
    cls_def = [("高一(1)班", 24, 0.00), ("高一(2)班", 24, -0.04)]
    bias = {"语文": 0.04, "数学": -0.07, "英语": 0.01, "物理": -0.05, "化学": -0.02}
    out = []
    k = 0
    for ci, (cname, n, shift) in enumerate(cls_def, 1):
        for i in range(n):
            ability = rng.uniform(0.38, 0.94) + shift
            row = {"sid": f"2025{ci:02d}{i + 1:02d}", "name": SURNAME[k] + GIVEN[(k * 7) % len(GIVEN)],
                   "cls": cname, "scores": {}}
            for s in SUBJECTS:
                v = ability + bias[s] + rng.gauss(0, 0.07)
                v = min(1.0, max(0.06, v))
                row["scores"][s] = round(DEFAULT_FULL[s] * v)
            out.append(row)
            k += 1
    # 故意留的两种情况：空格子、写「缺考」
    out[5]["scores"]["化学"] = None
    out[5]["miss_note"] = "空着"
    out[30]["scores"]["英语"] = "缺考"
    out[30]["miss_note"] = "写缺考"
    return out


def sample_last(students, seed=20260102):
    """上次成绩：比这次低一点，个别同学反而高，用来看进步退步。"""
    import random
    rng = random.Random(seed)
    out = []
    for st in students:
        row = {"sid": st["sid"], "name": st["name"], "cls": st["cls"], "scores": {}}
        for s in SUBJECTS:
            v = st["scores"][s]
            if not isinstance(v, (int, float)):
                v = DEFAULT_FULL[s] * rng.uniform(0.55, 0.85)
            else:
                v = v + rng.gauss(0.0, 5.0)
            row["scores"][s] = max(0, round(min(DEFAULT_FULL[s], v)))
        out.append(row)
    return out


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "成绩表.xlsx")
    students = sample_students()
    lasts = sample_last(students)

    wb = Workbook()
    ws = wb.active
    ws.title = "成绩"
    ws["A1"] = "高一 2025 学年第一学期期中考试成绩（数字是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["学号", "姓名", "班级"] + [f"{s}（{DEFAULT_FULL[s]}）" for s in SUBJECTS]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rr = 3
    for st in students:
        ws.cell(rr, 1, st["sid"])
        ws.cell(rr, 2, st["name"])
        ws.cell(rr, 3, st["cls"])
        for j, s in enumerate(SUBJECTS, 4):
            v = st["scores"][s]
            c = ws.cell(rr, j, "缺考" if v is None and st.get("miss_note") == "写缺考" else v)
            c.alignment = Alignment(horizontal="center")
        rr += 1
    for j, w in enumerate([12, 10, 12, 10, 10, 10, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("上次成绩")
    ws2["A1"] = "上次（月考）成绩，用来算进步退步"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["学号", "姓名", "班级"] + [f"{s}（{DEFAULT_FULL[s]}）" for s in SUBJECTS], 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rr = 3
    for st in lasts:
        ws2.cell(rr, 1, st["sid"])
        ws2.cell(rr, 2, st["name"])
        ws2.cell(rr, 3, st["cls"])
        for j, s in enumerate(SUBJECTS, 4):
            ws2.cell(rr, j, st["scores"][s]).alignment = Alignment(horizontal="center")
        rr += 1
    for j, w in enumerate([12, 10, 12, 10, 10, 10, 10, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"两个班 {len(students)} 名学生，5 科，总分满分 {sum(DEFAULT_FULL.values())}；"
          "另带一张「上次成绩」sheet，可以算进步退步。")
    print("故意留了 2 处缺考，用来看 check 怎么报、analyze 怎么跳过：")
    print("  · 一名学生化学空着（第 8 行）")
    print("  · 一名学生英语写了「缺考」（第 33 行）")
    print("\n接着跑：check 成绩表.xlsx　→　analyze 成绩表.xlsx　→　doctor")
    return 0


# ---------- 环境 ----------

def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读成绩表、能写学情分析.xlsx")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写讲评建议.docx")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传成绩，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sa.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一份 48 人的示例成绩表")
    c.add_argument("--out")
    c = s.add_parser("check", help="数据质量检查：超满分、负分、缺考、学号重复、班级为空")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张表是成绩表")
    c.add_argument("--last-sheet", help="哪张表是上次成绩")
    c.add_argument("--full", help="各科满分，如 语文=150,数学=150")
    c = s.add_parser("analyze", help="算统计、排名、短板、临界生、分数段，出 Excel 和 Word")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张表是成绩表")
    c.add_argument("--last-sheet", help="哪张表是上次成绩（默认自动找名字带「上次」的）")
    c.add_argument("--line", type=float, help="临界生的目标线分数（默认总分满分的 60%）")
    c.add_argument("--full", help="各科满分，如 语文=150,数学=150")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    return hk.run(p, {"sample": cmd_sample, "check": lambda a: check_table(
        hk.need_file(a.file, ".xlsx", ".xlsm", ".csv"), a.sheet, a.last_sheet, a.full),
        "analyze": cmd_analyze}, argv)


if __name__ == "__main__":
    sys.exit(main())
