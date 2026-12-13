"""备课包检查：读课时计划表（课题、课时数、教学目标、重点、难点、教学活动、作业、评价方式、资源）
和材料清单（材料名称、类型、对应课题、是否齐备），查目标—活动—评价是否对得上、课时合计和总课时
差多少、重难点有没有对应活动、作业能不能对上目标、资源缺没缺、目标里有没有空话；
出备课检查表.xlsx、课时分配表.xlsx、待补清单.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("备课检查只看表里写没写、对不对得上：目标、活动、评价是不是一一对应，课时合不合得上，"
            "资源缺没缺。课上得好不好、目标定得合不合课标，得教研组人看。")

# ---------- 表头 ----------

LESSON_ALIASES = {
    "no": ("课次", "序号", "编号"),
    "topic": ("课题", "课名", "课程名称", "单元课题", "教学课题", "教学内容", "标题", "课时名称"),
    "hours": ("课时数", "课时", "节数", "学时", "课时安排", "学时数", "计划课时"),
    "goals": ("教学目标", "目标", "学习目标", "教学目的", "目标设计"),
    "key": ("重点", "教学重点", "重点内容", "教学重点难点"),
    "hard": ("难点", "教学难点", "难点内容"),
    "acts": ("教学活动", "活动", "教学过程", "活动设计", "师生活动", "教学环节", "教学设计"),
    "homework": ("作业", "作业布置", "课后作业", "练习", "课后练习", "作业设计"),
    "eval": ("评价方式", "评价", "评价方法", "考核方式", "教学评价", "评价手段", "评价设计"),
    "res": ("资源", "教学资源", "所需资源", "需要资源", "所需材料", "材料"),
}
L_ORDER = ["no", "topic", "hours", "goals", "key", "hard", "acts", "homework", "eval", "res"]
L_NAME = {"no": "课次", "topic": "课题", "hours": "课时数", "goals": "教学目标", "key": "重点",
          "hard": "难点", "acts": "教学活动", "homework": "作业", "eval": "评价方式", "res": "资源"}

MAT_ALIASES = {
    "name": ("材料名称", "名称", "材料", "资源名称", "材料名", "资源"),
    "kind": ("类型", "材料类型", "类别", "资源类型"),
    "topic": ("对应课题", "课程", "所属课题", "对应课次", "对应课程", "适用课题"),
    "ready": ("是否齐备", "齐备", "是否齐全", "状态", "已备", "是否备齐", "齐全"),
}
M_ORDER = ["name", "kind", "topic", "ready"]
M_NAME = {"name": "材料名称", "kind": "类型", "topic": "对应课题", "ready": "是否齐备"}

READY_NO = ("否", "未", "没有", "未齐备", "缺", "无", "未备", "待补", "n", "no", "0", "×", "x")
READY_YES = ("是", "有", "齐备", "已备", "齐", "y", "yes", "1", "√", "✓", "已齐备")

# 目标里常见的空话词：光有这些，看不出学生到底会不会
VAGUE = ("了解", "掌握", "培养", "提高", "认识", "体会", "感受", "懂得")
# 能看出行为的动词：有这些才算“可观察、可检测”
OBSERVABLE = (
    "说出", "写出", "算出", "列出", "比较", "描述", "举例", "画出", "完成", "说明", "分析", "归纳",
    "背诵", "演示", "测量", "设计", "计算", "区分", "判断", "朗读", "复述", "默写", "识别", "标注",
    "解释", "概括", "总结", "翻译", "证明", "绘制", "操作", "填写", "选择", "匹配", "连线", "排序",
    "分类", "提取", "阐述", "评价", "推断", "预测", "找到", "使用", "应用", "修改", "补充", "推导",
    "讨论", "汇报", "展示", "复现", "默读", "圈出", "划出", "数出", "摆出", "拼出", "讲解",
)
# 作业写得笼统、看不出练什么
VAGUE_HW = ("练习册", "练习本", "作业本", "课后练习", "课后习题", "同步练习", "做练习", "完成练习",
            "试卷", "习题", "配套练习")

SEP = re.compile(r"[；;\n\r]+")
SEP_RES = re.compile(r"[；;、，,\n\r]+")


def norm_h(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm_h(h) for h in headers]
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


def score_lesson(cols):
    if "topic" not in cols:
        return -1
    if not any(k in cols for k in ("goals", "acts", "eval")):
        return -1
    return len(cols) + (3 if "goals" in cols else 0) + (2 if "hours" in cols else 0)


def score_mat(cols):
    if "name" not in cols:
        return -1
    return len(cols) + (2 if "ready" in cols else 0) + (2 if "topic" in cols else 0)


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def need_xlsx(path_arg):
    f = Path(path_arg).expanduser()
    if not f.is_file():
        raise hk.UserError(f"找不到文件：{path_arg}")
    if f.suffix.lower() == ".xls":
        raise hk.UserError(f"{f.name} 是老 .xls：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if f.suffix.lower() == ".csv":
        raise hk.UserError(f"{f.name} 是 CSV：用 Excel 打开另存为 .xlsx；课时计划和材料清单分两个文件放")
    if f.suffix.lower() not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 Excel（要 .xlsx）：Word、PDF 里的表先转成 Excel 再跑")
    return f


def open_sheets(f, sheet=None):
    if f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if f.suffix.lower() == ".csv":
        raise hk.UserError("这个技能要 xlsx：把 CSV 用 Excel 打开另存为 .xlsx（多张表要分成两个文件）")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:5000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace("课时", "").replace("节", "").replace(" ", "")
    if not s:
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def split_items(v, sep=SEP):
    s = str(v or "").strip()
    if not s:
        return []
    return [x.strip(" 　。；;") for x in sep.split(s) if x.strip(" 　。；;")]


def topic_same(a, b):
    """课题名：完全一样或互相包含都算同一课（「分数的意义」和「第一课 分数的意义」）"""
    a, b = norm(a), norm(b)
    if not a or not b:
        return False
    return a == b or a in b or b in a


def ready_of(v):
    s = norm_h(v)
    if not s:
        return None
    if s in READY_NO or any(k == s for k in READY_NO):
        return False
    if s in READY_YES:
        return True
    if any(k in s for k in ("未", "缺", "否", "没")):
        return False
    if any(k in s for k in ("是", "齐", "有", "已")):
        return True
    return None


def find_total_hours(rows):
    """表里写「总课时：8」就按它算；没写就用课时数合计"""
    for r in rows[:20]:
        for j, v in enumerate(r or []):
            s = str(v or "")
            m = re.search(r"(?:总课时|计划课时|总学时|学期课时)\s*[：:]?\s*(\d+(?:\.\d+)?)", s)
            if m:
                return Decimal(m.group(1)), "表里的总课时"
            if norm_h(s) in ("总课时", "计划课时", "总学时", "学期课时"):
                for v2 in (r[j + 1:j + 3] if j + 1 < len(r) else []):
                    n = to_num(v2)
                    if n is not None:
                        return n, "表里的总课时"
    return None, ""


def parse_lessons(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        topic = str(g("topic") or "").strip()
        if topic.startswith(("合计", "小计", "总计")):
            continue
        if not topic:
            continue
        hours = to_num(g("hours"))
        rec = {
            "row": i + 1, "no": len(out) + 1, "topic": topic, "hours": hours,
            "hours_raw": str(g("hours") or "").strip(),
            "goals": split_items(g("goals")),
            "key": str(g("key") or "").strip(),
            "hard": str(g("hard") or "").strip(),
            "acts": split_items(g("acts")),
            "homework": split_items(g("homework")),
            "eval": split_items(g("eval")),
            "res": split_items(g("res"), SEP_RES),
        }
        out.append(rec)
    return out


def parse_mats(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if not name or name.startswith(("合计", "小计")):
            continue
        out.append({"row": i + 1, "name": name, "kind": str(g("kind") or "").strip(),
                    "topic": str(g("topic") or "").strip(), "ready": ready_of(g("ready")),
                    "ready_raw": str(g("ready") or "").strip()})
    return out


# ---------- 文字比对 ----------

def norm(s):
    s = re.sub(r"[\s　]+", "", str(s or ""))
    s = re.sub(r"[，。；：、！？（）()“”\"'’‘·…—\-–·,.;:!?\[\]【】/]", "", s)
    return s


def lcs_len(a, b):
    """最长公共子串长度：两段话重合多少字，用来判断“这条目标/重点在活动里有没有对应”"""
    if not a or not b:
        return 0
    prev = [0] * (len(b) + 1)
    best = 0
    for i in range(1, len(a) + 1):
        cur = [0] * (len(b) + 1)
        ai = a[i - 1]
        for j in range(1, len(b) + 1):
            if ai == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                if cur[j] > best:
                    best = cur[j]
        prev = cur
    return best


def match(text, ref):
    """返回 (结果, 重合字数)：重合 4 字以上算有对应，2–3 字算待确认，再少就是没对应"""
    n = lcs_len(norm(text), norm(ref))
    if n >= 4:
        return "有", n
    if n >= 2:
        return "待确认", n
    return "未对应", n


def is_vague(goal):
    g = str(goal or "")
    if not any(w in g for w in VAGUE):
        return False
    return not any(v in g for v in OBSERVABLE)


def is_vague_hw(hw):
    return any(k in str(hw) for k in VAGUE_HW)


# ---------- 检查 ----------

def audit(lessons, mats, total_hours=None, total_src="", has_mats=True):
    items, todos = [], []

    def add(L, check, result, note, kind="", pri="", todo=False):
        items.append({"no": L["no"], "topic": L["topic"], "check": check,
                      "result": result, "note": note})
        if todo and result in ("⚠", "✘"):
            todos.append({"no": L["no"], "topic": L["topic"], "kind": kind or check,
                          "what": note, "pri": pri or ("高" if result == "✘" else "中")})

    total_used = Decimal("0")
    for L in lessons:
        h = L["hours"] if L["hours"] is not None else Decimal("1")
        total_used += h
        if L["hours"] is None:
            add(L, "课时数", "⚠", f"没写课时数（原值「{L['hours_raw']}」），按 1 课时算", "课时数", "中", True)
            L["hours"] = Decimal("1")
        elif L["hours"] <= 0:
            add(L, "课时数", "⚠", f"课时数是 {L['hours']}，检查一下", "课时数", "中", True)
        else:
            add(L, "课时数", "✔", f"{L['hours']:g} 课时")

        # 教学目标
        if not L["goals"]:
            add(L, "教学目标", "✘", "这一课没写教学目标：目标和活动、评价就都没法对", "教学目标", "高", True)
        else:
            add(L, "教学目标", "✔", f"{len(L['goals'])} 条目标")

        # 目标 → 活动
        acts_text = "；".join(L["acts"])
        if not L["acts"]:
            add(L, "目标—活动", "✘",
                f"没写教学活动：{len(L['goals'])} 条目标都找不到对应活动" if L["goals"] else "没写教学活动",
                "教学活动", "高", True)
        elif L["goals"]:
            bad, weak = [], []
            for g in L["goals"]:
                r, n = match(g, acts_text)
                if r == "未对应":
                    bad.append(g)
                elif r == "待确认":
                    weak.append(g)
            if bad:
                add(L, "目标—活动", "⚠",
                    f"{len(bad)}/{len(L['goals'])} 条目标在活动里找不到对应：" + "；".join(x[:24] for x in bad[:2])
                    + ("…" if len(bad) > 2 else ""), "教学活动", "中", True)
            elif weak:
                add(L, "目标—活动", "⚠",
                    f"{len(weak)}/{len(L['goals'])} 条目标和活动只对上一两个字，待确认："
                    + "；".join(x[:24] for x in weak[:2]), "教学活动", "低", True)
            else:
                add(L, "目标—活动", "✔", f"{len(L['goals'])} 条目标在活动里都能找到对应")

        # 目标 → 评价
        if not L["eval"]:
            add(L, "目标—评价", "✘",
                f"没写评价方式：{len(L['goals'])} 条目标都没有对应评价" if L["goals"] else "没写评价方式",
                "评价方式", "高", True)
        elif L["goals"] and len(L["eval"]) < len(L["goals"]):
            add(L, "目标—评价", "⚠",
                f"评价方式 {len(L['eval'])} 种，少于目标 {len(L['goals'])} 条，核对是不是每条目标都有评价",
                "评价方式", "低", True)
        else:
            add(L, "目标—评价", "✔", f"{len(L['eval'])} 种评价方式：" + "、".join(L["eval"][:3]))

        # 重点、难点
        for role, label in (("key", "重点"), ("hard", "难点")):
            val = L[role]
            if not val:
                add(L, label, "⚠", f"没写教学{label}", label, "中", True)
                continue
            if not L["acts"]:
                add(L, label, "⚠", f"没有教学活动，{label}「{val[:20]}」没法核对", label, "中", True)
                continue
            r, n = match(val, acts_text)
            if r == "有":
                add(L, label, "✔", f"「{val[:20]}」在活动里有对应")
            else:
                add(L, label, "⚠",
                    f"「{val[:24]}」在活动里{match_why(r, n)}，待确认", label, "中", True)

        # 作业
        if not L["homework"]:
            add(L, "作业", "⚠", "没布置作业", "作业", "中", True)
        else:
            hit = [h for h in L["homework"] if L["goals"] and any(
                match(h, g)[0] == "有" for g in L["goals"])]
            if hit:
                add(L, "作业", "✔", f"「{hit[0][:22]}」能对上目标")
            elif all(is_vague_hw(h) for h in L["homework"]):
                add(L, "作业", "⚠",
                    "作业写得笼统（" + "、".join(h[:12] for h in L["homework"][:2])
                    + "），看不出练什么、对应哪条目标", "作业", "低", True)
            else:
                add(L, "作业", "⚠",
                    "作业和本课目标对不上：" + "；".join(h[:22] for h in L["homework"][:2]),
                    "作业", "中", True)

        # 资源
        if not has_mats:
            add(L, "资源", "·", "没给材料清单，这一项没核对（加 --materials 材料清单.xlsx 可以一起查）")
        else:
            mine = [m for m in mats if not norm(m["topic"]) or topic_same(m["topic"], L["topic"])]
            missing, not_ready = [], []
            for r in L["res"]:
                found = None
                for m in mine:
                    if match(r, m["name"])[0] != "未对应" or norm(r) == norm(m["name"]):
                        found = m
                        break
                if found is None:
                    missing.append(r)
                elif found["ready"] is False:
                    not_ready.append(found["name"])
            for m in mine:
                if m["ready"] is False and m["name"] not in not_ready and not any(
                        match(m["name"], r)[0] == "有" for r in L["res"]):
                    not_ready.append(m["name"])
            if not_ready:
                add(L, "资源", "✘", "材料清单里这些没备齐：" + "、".join(not_ready[:4]), "资源", "高", True)
            elif missing:
                add(L, "资源", "⚠", "材料清单里找不到：" + "、".join(missing[:4]), "资源", "中", True)
            elif L["res"]:
                add(L, "资源", "✔", f"{len(L['res'])} 项资源都有、而且齐备")
            else:
                add(L, "资源", "✔", "没列资源（不需要材料也行）")

        # 空话
        vague = [g for g in L["goals"] if is_vague(g)]
        if vague:
            add(L, "目标空话", "⚠",
                "目标里有「了解/掌握/培养/提高」这类词，但看不出学生要做什么：" + "；".join(g[:26] for g in vague[:2]),
                "目标空话", "中", True)
        else:
            add(L, "目标空话", "✔", "目标都有可观察的行为动词")

    # 材料清单里对不上课题的行
    orphan = [m for m in mats if m["topic"] and not any(topic_same(m["topic"], L["topic"]) for L in lessons)]
    if orphan:
        items.append({"no": "", "topic": "（材料清单）", "check": "材料对应课题", "result": "⚠",
                      "note": "这些材料的「对应课题」在课时计划里找不到：" +
                              "、".join(f"{m['name']}→{m['topic']}" for m in orphan[:3])})
        for m in orphan[:10]:
            todos.append({"no": "", "topic": m["topic"], "kind": "材料清单",
                          "what": f"材料「{m['name']}」的对应课题和课时计划对不上", "pri": "低"})

    if total_hours is None:
        total_hours = total_used
        total_src = "没写总课时，按课时数合计"
    diff = total_used - total_hours
    hours = {"used": total_used, "total": total_hours, "diff": diff, "src": total_src}

    order = {"✘": 0, "⚠": 1, "·": 2, "✔": 3}
    items.sort(key=lambda x: (x["no"] if isinstance(x["no"], int) else 999, order[x["result"]]))
    pri = {"高": 0, "中": 1, "低": 2}
    todos.sort(key=lambda x: (pri[x["pri"]], x["no"] if isinstance(x["no"], int) else 999))
    counts = {"✘": 0, "⚠": 0, "✔": 0, "·": 0}
    for it in items:
        counts[it["result"]] += 1
    return {"items": items, "todos": todos, "hours": hours, "counts": counts,
            "lessons": lessons, "mats": mats, "orphan": orphan}


def match_why(r, n):
    if r == "待确认":
        return f"只对上一两个字（「{n}」字）"
    return "找不到对应的字"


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def summary(res):
    h = res["hours"]
    bad = [p for p in res["items"] if p["result"] == "✘"]
    warn = [p for p in res["items"] if p["result"] == "⚠"]
    print("\n一、课时")
    print(f"  {len(res['lessons'])} 课，课时数合计 {h['used']:g}；计划总课时 {h['total']:g}（{h['src']}）")
    if h["diff"] == 0:
        print("  课时对得上，没有差额。")
    else:
        print(f"  ✘ 差 {h['diff']:+g} 课时：" + ("多出来了，要么某一课记多了，要么总课时该改" if h["diff"] > 0
                                                 else "总课时没排满，看看是不是漏了课"))
    print("\n二、对齐情况")
    print(f"  目标 {sum(len(L['goals']) for L in res['lessons'])} 条、活动 {sum(len(L['acts']) for L in res['lessons'])} 条、"
          f"评价方式 {sum(len(L['eval']) for L in res['lessons'])} 种、资源 {sum(len(L['res']) for L in res['lessons'])} 项")
    lack_eval = [L for L in res["lessons"] if not L["eval"]]
    lack_act = [L for L in res["lessons"] if not L["acts"]]
    if lack_eval:
        print("  缺评价方式：" + "、".join(f"第{L['no']}课 {L['topic']}" for L in lack_eval))
    if lack_act:
        print("  缺教学活动：" + "、".join(f"第{L['no']}课 {L['topic']}" for L in lack_act))
    info = [p for p in res["items"] if p["result"] == "·"]
    tail = f"、· {len(info)} 条没核对" if info else ""
    print(f"\n三、问题：✘ {len(bad)} 条、⚠ {len(warn)} 条{tail}（共 {len(res['items'])} 个检查点）")
    for p in (bad + warn)[:8]:
        where = f"第{p['no']}课 " if p["no"] else ""
        print(f"  {p['result']} {where}{p['check']}：{p['note'][:46]}")
    if len(bad) + len(warn) > 8:
        print(f"  （还有 {len(bad) + len(warn) - 8} 条，见「备课检查表.xlsx」和「待补清单.xlsx」）")
    if not bad and not warn:
        print("  没发现问题。")


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="EEEEEE"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    fill = {"✘": S["red"], "⚠": S["yellow"], "✔": S["green"], "·": S["grey"]}

    wb = Workbook()
    ws = wb.active
    ws.title = "检查表"
    ws["A1"] = f"备课检查表（{meta['title']}）"
    ws["A1"].font = S["Font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    ws.merge_cells("A1:F1")
    ws.merge_cells("A2:F2")
    head = ["课次", "课题", "检查项", "结果", "说明与建议"]
    ws.append([])
    ws.append(head)
    for j in range(1, 6):
        c = ws.cell(4, j)
        c.font = S["Font"](bold=True)
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    r = 5
    for it in res["items"]:
        ws.cell(r, 1, it["no"])
        ws.cell(r, 2, it["topic"])
        ws.cell(r, 3, it["check"])
        c = ws.cell(r, 4, it["result"])
        c.alignment = S["center"]
        c.fill = fill[it["result"]]
        ws.cell(r, 5, it["note"])
        for j in range(1, 6):
            ws.cell(r, j).border = S["box"]
        ws.cell(r, 5).alignment = S["wrap"]
        ws.cell(r, 2).alignment = S["wrap"]
        r += 1
    for j, w in enumerate([6, 18, 14, 6, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("汇总")
    head2 = ["检查项", "✔", "⚠", "✘", "·", "说明"]
    ws2.append(head2)
    for j, _ in enumerate(head2, 1):
        c = ws2.cell(1, j)
        c.font = S["Font"](bold=True)
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    kinds, order = {}, []
    for it in res["items"]:
        if it["check"] not in kinds:
            kinds[it["check"]] = {"✔": 0, "⚠": 0, "✘": 0, "·": 0}
            order.append(it["check"])
        kinds[it["check"]][it["result"]] += 1
    for k in order:
        v = kinds[k]
        ws2.append([k, v["✔"], v["⚠"], v["✘"], v["·"], ""])
        rr = ws2.max_row
        if v["✘"]:
            ws2.cell(rr, 1).fill = S["red"]
        elif v["⚠"]:
            ws2.cell(rr, 1).fill = S["yellow"]
        else:
            ws2.cell(rr, 1).fill = S["green"]
        for j in range(1, 7):
            ws2.cell(rr, j).border = S["box"]
    tt = res["counts"]
    ws2.append(["合计", tt["✔"], tt["⚠"], tt["✘"], tt["·"], ""])
    for j in range(1, 7):
        ws2.cell(ws2.max_row, j).font = S["Font"](bold=True)
        ws2.cell(ws2.max_row, j).border = S["box"]
    ws2.append([])
    h = res["hours"]
    ws2.append(["课时数合计", f"{h['used']:g}", "计划总课时", f"{h['total']:g}", h["src"]])
    ws2.append(["差额", f"{h['diff']:+g}", "课数", len(res["lessons"]),
                "合计和总课时一致" if h["diff"] == 0 else "差多少课时"])
    ws2.append([])
    ws2.append(["材料清单", len(res["mats"]), "对不上课题", len(res["orphan"]), meta["mats_src"]])
    for rr in range(ws2.max_row - 4, ws2.max_row + 1):
        for j in range(1, 7):
            ws2.cell(rr, j).border = S["box"]
    for j, w in enumerate([16, 8, 12, 10, 8, 36], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("怎么改")
    tips = [
        ("目标—活动", "每条目标都要在活动里找到对应：活动里写清哪一步在落实这条目标，最好按目标顺序写（①②③），对不上就补活动或删目标。"),
        ("目标—评价", "每条目标都要有评价方式：课堂提问、随堂检测、作业讲评、观察记录都行；评价方式至少和目标条数一样多，最好一条对一个。"),
        ("重点/难点", "重难点要在活动里有对应环节；只在教案开头写「重点」、活动里一句不提，等于没落实。"),
        ("作业", "作业要能对上目标：写清练什么（第几题、练哪个知识点），别只写「完成练习册第 X 页」。"),
        ("资源", "材料清单里标未齐备的、课时计划写了但材料清单里没有的，开课前补齐。"),
        ("目标空话", "「了解/掌握/培养/提高」后面要接可观察的动作：说出、写出、算出、列出、比较、举例、画出、完成……"),
        ("课时", "课时数合计和计划总课时要对得上；对不上要么补课，要么改总课时。"),
    ]
    ws3.append(["检查项", "怎么改"])
    for j in range(1, 3):
        c = ws3.cell(1, j)
        c.font = S["Font"](bold=True)
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for k, v in tips:
        ws3.append([k, v])
        rr = ws3.max_row
        ws3.cell(rr, 1).border = S["box"]
        ws3.cell(rr, 2).alignment = S["wrap"]
        ws3.cell(rr, 2).border = S["box"]
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 86
    wb.save(str(out))


def build_hours_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "课时分配"
    ws["A1"] = f"课时分配表（{meta['title']}）"
    ws["A1"].font = S["Font"](bold=True, size=12)
    ws.merge_cells("A1:F1")
    head = ["课次", "课题", "课时数", "累计课时", "占比", "备注"]
    ws.append([])
    ws.append(head)
    for j in range(1, 7):
        c = ws.cell(3, j)
        c.font = S["Font"](bold=True)
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    used = res["hours"]["used"] or Decimal("1")
    acc = Decimal("0")
    r = 4
    for L in res["lessons"]:
        acc += L["hours"]
        ws.cell(r, 1, L["no"])
        ws.cell(r, 2, L["topic"])
        ws.cell(r, 3, float(L["hours"]))
        ws.cell(r, 4, float(acc))
        c = ws.cell(r, 5, f"{(L['hours'] / used * 100):.1f}%")
        note = []
        if not L["eval"]:
            note.append("缺评价方式")
        if not L["acts"]:
            note.append("缺教学活动")
        if L["hours"] > 1:
            note.append(f"本课 {L['hours']:g} 课时")
        ws.cell(r, 6, "；".join(note))
        for j in range(1, 7):
            ws.cell(r, j).border = S["box"]
        r += 1
    ws.cell(r, 1, "合计").font = S["Font"](bold=True)
    ws.cell(r, 3, float(res["hours"]["used"])).font = S["Font"](bold=True)
    ws.cell(r, 5, "100%" if used else "").font = S["Font"](bold=True)
    for j in range(1, 7):
        ws.cell(r, j).fill = S["green"]
        ws.cell(r, j).border = S["box"]
    r += 2
    rows = [
        ("课时数合计", f"{res['hours']['used']:g}"),
        ("计划总课时", f"{res['hours']['total']:g}"),
        ("差额", f"{res['hours']['diff']:+g}"),
        ("口径", res["hours"]["src"]),
        ("结论", "对得上" if res["hours"]["diff"] == 0 else
         ("课时排多了，核对哪一课记多了或总课时要改" if res["hours"]["diff"] > 0
          else "总课时没排满，看看是不是漏了课")),
    ]
    for k, v in rows:
        ws.cell(r, 1, k).font = S["Font"](bold=True)
        ws.cell(r, 3, v)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        for j in range(1, 7):
            ws.cell(r, j).border = S["box"]
        r += 1
    for j, w in enumerate([8, 26, 10, 10, 10, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_todo_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    fill = {"高": S["red"], "中": S["yellow"], "低": S["green"]}
    wb = Workbook()
    ws = wb.active
    ws.title = "待补清单"
    ws["A1"] = f"待补清单（{meta['title']}）"
    ws["A1"].font = S["Font"](bold=True, size=12)
    ws.merge_cells("A1:G1")
    head = ["序号", "课次", "课题", "缺口类型", "缺什么", "怎么补", "优先级"]
    ws.append([])
    ws.append(head)
    for j in range(1, 8):
        c = ws.cell(3, j)
        c.font = S["Font"](bold=True)
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    how = {
        "评价方式": "给这一课加评价方式：课堂提问、随堂检测、作业讲评、观察记录都行，最好一条目标对一个",
        "教学活动": "把落空的目标补进活动：活动里加一步，写清怎么落实这条目标",
        "教学目标": "先写目标：这件事做什么、做到什么程度，用可观察的动词",
        "课时数": "补上课时数，和总课时对一下",
        "重点": "重难点在活动里要有对应环节，活动里加一步讲这个重点",
        "难点": "难点要拆成小台阶，活动里写明怎么突破",
        "作业": "作业写清练什么（第几题、哪个知识点），别只写「完成练习册第 X 页」",
        "资源": "开课前把材料补齐，或者换一个现成的资源",
        "目标空话": "「了解/掌握/培养/提高」后面接可观察的动作：说出、写出、算出、列出、比较、举例",
        "材料清单": "材料清单里的「对应课题」和课时计划写成一样的",
    }
    r = 4
    for i, t in enumerate(res["todos"], 1):
        ws.cell(r, 1, i)
        ws.cell(r, 2, t["no"])
        ws.cell(r, 3, t["topic"])
        ws.cell(r, 4, t["kind"])
        ws.cell(r, 5, t["what"])
        ws.cell(r, 6, how.get(t["kind"], "按检查表的说明改"))
        c = ws.cell(r, 7, t["pri"])
        c.alignment = S["center"]
        c.fill = fill[t["pri"]]
        for j in range(1, 8):
            ws.cell(r, j).border = S["box"]
            if j in (3, 5, 6):
                ws.cell(r, j).alignment = S["wrap"]
        r += 1
    if not res["todos"]:
        ws.cell(r, 1, "（没有要补的，都齐了）")
    for j, w in enumerate([6, 6, 18, 12, 52, 52, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 命令 ----------

def load_lessons(a):
    f = need_xlsx(a.file)
    sheets = open_sheets(f, a.sheet)
    best = (-1, None, None, {})
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, LESSON_ALIASES, L_ORDER, score_lesson)
        if sc > best[0]:
            best = (sc, name, hrow, cols)
    sc, name, hrow, cols = best
    if sc < 0:
        raise hk.UserError("没找到课时计划表：表头里要有「课题」，还要有「教学目标」或「教学活动」；"
                           "表头放在前几行，别合并单元格")
    rows = dict(sheets)[name]
    lessons = parse_lessons(rows, hrow, cols)
    if not lessons:
        raise hk.UserError(f"「{name}」里只有表头，没有课题行；先跑 sample 看看表该怎么填")
    total_cell, total_src = find_total_hours(rows)
    return f, name, cols, lessons, total_cell, total_src


def load_mats(a):
    if not a.materials:
        return None, "", [], ""
    f = need_xlsx(a.materials)
    sheets = open_sheets(f, None)
    best = (-1, None, None, {})
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, MAT_ALIASES, M_ORDER, score_mat)
        if sc > best[0]:
            best = (sc, name, hrow, cols)
    sc, name, hrow, cols = best
    if sc < 0:
        raise hk.UserError(f"{f.name} 里没找到材料清单：表头里要有「材料名称」，"
                           "最好还有「类型」「对应课题」「是否齐备」")
    rows = dict(sheets)[name]
    return f, name, parse_mats(rows, hrow, cols), \
        "、".join(M_NAME[r] for r in M_ORDER if r in cols)


def run_audit(a):
    f, sheet, cols, lessons, total_cell, total_src = load_lessons(a)
    mf, msheet, mats, mcols = load_mats(a)
    total = to_num(a.total_hours) if a.total_hours else None
    src = "命令行 --total-hours"
    if total is None:
        total, src = total_cell, total_src
    res = audit(lessons, mats, total, src, has_mats=mf is not None)
    res["src"] = f"{f.name}（工作表「{sheet}」）"
    res["msrc"] = f"{mf.name}（工作表「{msheet}」）" if mf else ""
    res["cols"] = cols
    return res, f


def cmd_audit(a):
    res, f = run_audit(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    title = a.title or f.stem
    meta = {
        "title": title,
        "note": f"来源：{res['src']}" + (f"；材料清单：{res['msrc']}" if res["msrc"] else "；没给材料清单，资源只查课时计划里写了什么") +
                "。✔ 没问题、⚠ 建议改、✘ 必须补。",
        "mats_src": res["msrc"] or "没给材料清单",
    }
    p1 = hk.new_path(out_dir / "备课检查表.xlsx")
    p2 = hk.new_path(out_dir / "课时分配表.xlsx")
    p3 = hk.new_path(out_dir / "待补清单.xlsx")
    build_check_xlsx(p1, res, meta)
    build_hours_xlsx(p2, res, meta)
    build_todo_xlsx(p3, res, meta)

    print(f"读表：{res['src']}")
    print("认出 " + str(len(res["cols"])) + " 列：" + "、".join(L_NAME[r] for r in L_ORDER if r in res["cols"]))
    if res["mats"]:
        print(f"材料清单：{res['msrc']}，{len(res['mats'])} 条")
    else:
        print("材料清单：没给（--materials 材料清单.xlsx 可以一起查）")
    summary(res)
    print("\n已生成：")
    print(f"  {p1}")
    print("    检查表（逐课逐项）、汇总（各类问题几条）、怎么改（每类怎么补）")
    print(f"  {p2}")
    print("    课时分配（每课几课时、累计、占比、合计对总课时差多少）")
    print(f"  {p3}")
    print(f"    待补清单（{len(res['todos'])} 条，按优先级排）")
    print(f"\n共 {len(res['lessons'])} 课 {res['hours']['used']:g} 课时。改完表再跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：只检查不出文件，打印摘要"""
    if not a.file:
        return selftest()
    res, f = run_audit(a)
    print(f"检查：{f.name}（{len(res['lessons'])} 课）——只检查，不写文件")
    summary(res)
    if res["todos"]:
        print("\n待补的（前面几条）：")
        for t in res["todos"][:6]:
            where = f"第{t['no']}课 " if t["no"] else ""
            print(f"  {t['pri']} {where}{t['kind']}：{t['what'][:40]}")
    print("\n要出三个 Excel 跑：audit " + f.name)
    if a.strict and (res["counts"]["✘"] or res["hours"]["diff"] != 0):
        return 1
    return 0


def selftest():
    """内置小例子：算得对不对，不依赖任何文件"""
    print("内置例子自检（备课包检查）")

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def L(no, topic, hours, goals, key="", hard="", acts=None, hw=None, ev=None, res=None):
        return {"no": no, "topic": topic, "hours": Decimal(str(hours)) if hours is not None else None,
                "hours_raw": "" if hours is not None else "", "goals": goals or [],
                "key": key, "hard": hard, "acts": acts or [], "homework": hw or [],
                "eval": ev or [], "res": res or []}

    base = [
        L(1, "分数的意义", 1, ["能说出分数的意义"],
          "理解分数的意义", "理解单位1的含义",
          ["用分月饼的情境理解分数的意义，说出分数的意义", "用纸折出并涂色表示一个分数，理解单位1的含义"],
          ["用一张纸表示出三个不同的分数"], ["课堂提问", "随堂检测"], ["课件（PPT）"]),
        L(2, "分数与除法", 1, ["了解分数与除法的关系"],
          "掌握分数与除法的关系", "用除法算分数",
          ["用分饼的情境归纳分数与除法的关系", "练习用除法算分数"],
          ["完成练习册第2页"], [], ["课件（PPT）"]),
        L(3, "通分", 2, ["能把两个分数通分"],
          "通分的方法", "理解公分母的选取",
          ["讲解通分的方法并示范，学生练习把两个分数通分"],
          ["预习下一课"], ["课堂提问"], ["实验器材包"]),
    ]
    mats = [
        {"name": "课件（PPT）", "kind": "课件", "topic": "分数的意义", "ready": True, "ready_raw": "是"},
        {"name": "课件（PPT）", "kind": "课件", "topic": "分数与除法", "ready": True, "ready_raw": "是"},
    ]
    res = audit(base, mats, Decimal("5"), "例子：总课时 5")

    print("\n例子 1：课时 1 + 1 + 2 = 4，总课时写 5")
    ok(res["hours"]["used"] == Decimal("4"), f"课时合计 {res['hours']['used']:g}（应 4）")
    ok(res["hours"]["diff"] == Decimal("-1"), f"差 {res['hours']['diff']:+g} 课时（应 -1：没排满）")

    print("\n例子 2：第 2 课没写评价方式")
    ev = [it for it in res["items"] if it["no"] == 2 and it["check"] == "目标—评价"]
    ok(ev and ev[0]["result"] == "✘", "第 2 课「目标—评价」报 ✘")

    print("\n例子 3：第 2 课目标是空话（了解…）")
    vg = [it for it in res["items"] if it["no"] == 2 and it["check"] == "目标空话"]
    ok(vg and vg[0]["result"] == "⚠", "「了解分数与除法的关系」报 ⚠ 空话")

    print("\n例子 4：第 3 课难点「理解公分母的选取」活动里没提")
    hd = [it for it in res["items"] if it["no"] == 3 and it["check"] == "难点"]
    ok(hd and hd[0]["result"] == "⚠" and "待确认" in hd[0]["note"], "难点报 ⚠ 待确认")

    print("\n例子 5：作业")
    hw2 = [it for it in res["items"] if it["no"] == 2 and it["check"] == "作业"]
    ok(hw2 and hw2[0]["result"] == "⚠" and "笼统" in hw2[0]["note"], "「完成练习册第2页」报 ⚠ 笼统")
    hw3 = [it for it in res["items"] if it["no"] == 3 and it["check"] == "作业"]
    ok(hw3 and hw3[0]["result"] == "⚠" and "对不上" in hw3[0]["note"], "「预习下一课」报 ⚠ 对不上目标")

    print("\n例子 6：资源")
    r1 = [it for it in res["items"] if it["no"] == 1 and it["check"] == "资源"]
    ok(r1 and r1[0]["result"] == "✔", "第 1 课课件在材料清单里、已齐备 → ✔")
    r3 = [it for it in res["items"] if it["no"] == 3 and it["check"] == "资源"]
    ok(r3 and r3[0]["result"] == "⚠" and "找不到" in r3[0]["note"], "「实验器材包」材料清单里没有 → ⚠")

    print("\n例子 7：资源未齐备")
    mats2 = mats + [{"name": "实验器材包", "kind": "教具", "topic": "通分", "ready": False, "ready_raw": "否"}]
    res2 = audit(base, mats2, Decimal("4"), "例子")
    r3b = [it for it in res2["items"] if it["no"] == 3 and it["check"] == "资源"]
    ok(r3b and r3b[0]["result"] == "✘", "材料清单里实验器材包标「否」→ ✘")

    print("\n例子 8：没写教学活动")
    res3 = audit([L(1, "约分", 1, ["能把一个分数约成最简分数"], acts=[])], [], Decimal("1"), "例子")
    a1 = [it for it in res3["items"] if it["check"] == "目标—活动"]
    ok(a1 and a1[0]["result"] == "✘", "没写活动 → ✘")

    print("\n例子 9：课时数没写，按 1 算")
    res4 = audit([L(1, "通分", None, ["能把两个分数通分"])], [], Decimal("1"), "例子")
    h1 = [it for it in res4["items"] if it["check"] == "课时数"]
    ok(h1 and h1[0]["result"] == "⚠", "课时数空着 → ⚠ 按 1 课时算")
    ok(res4["hours"]["used"] == Decimal("1"), "合计 1 课时")

    print("\n例子 10：材料清单的对应课题在课时计划里找不到")
    res5 = audit([L(1, "约分", 1, ["能把一个分数约成最简分数"], acts=["讲解约分的方法"])],
                 [{"name": "课件（PPT）", "kind": "课件", "topic": "分数的意义", "ready": True, "ready_raw": "是"}],
                 Decimal("1"), "例子")
    ok(any(it["check"] == "材料对应课题" for it in res5["items"]), "材料对应课题对不上 → 报一条 ⚠")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：课时差额、缺评价、空话、重难点待确认、作业对不上、资源缺失和未齐备、缺活动、"
          "课时默认值、材料对应课题都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    rows = [
        ("分数的意义", 1, "能说出分数的意义，举例说明分数的读写方法；能用长方形纸折出并涂色表示一个分数",
         "理解分数的意义", "理解单位1的含义",
         "情境导入：用分月饼的情境理解分数的意义；操作活动：用长方形纸折出并涂色表示四分之三，说出分数的读写方法；"
         "小结：结合分月饼理解单位1的含义",
         "用长方形纸折出并涂色表示三个不同的分数", "课堂提问；随堂检测", "课件（PPT）；长方形纸片"),
        ("分数与除法", 1, "了解分数与除法的关系",
         "掌握分数与除法的关系", "用除法算分数",
         "复习除法算式，用分饼的情境归纳分数与除法的关系，板书 a÷b 与 a/b 的对应；练习用除法算分数",
         "完成练习册第2页", "课堂提问", "课件（PPT）"),
        ("真分数和假分数", 1, "能判断一个分数是真分数还是假分数；能说出真分数和假分数与1的大小关系",
         "真分数和假分数的特征", "假分数与带分数的关系",
         "出示一组分数分类，归纳真分数和假分数的特征；举例判断一个分数是真分数还是假分数；"
         "初步认识假分数与带分数的关系；比较真分数、假分数与1的大小",
         "完成练习册第3页", "", "课件（PPT）"),
        ("分数的基本性质", 1, "能说出分数的基本性质；能用分数的基本性质把一个分数化成指定分母的分数",
         "分数的基本性质", "理解性质中同时乘或除以相同数的道理",
         "用三张同样大的纸折出1/2、2/4、4/8，比较大小；归纳分数的基本性质；"
         "结合分数的基本性质，理解同时乘或除以相同数的道理；练习把一个分数化成指定分母的分数",
         "完成练习册第4页", "随堂检测；作业讲评", "课件（PPT）"),
        ("约分", 1, "培养学习数学的兴趣；能把一个分数约成最简分数",
         "约分的方法", "找出分子分母的最大公因数",
         "复习最大公因数，讲解约分的方法并示范；练习把一个分数约成最简分数",
         "完成练习册第5页", "课堂提问；随堂检测", "课件（PPT）"),
        ("通分", 2, "能把两个分数通分；能比较异分母分数的大小",
         "通分的方法", "理解公分母的选取",
         "讲解通分的方法并示范，学生练习把两个分数通分；比较异分母分数的大小",
         "完成练习册第6页", "", "课件（PPT）"),
        ("分数与小数的互化", 1, "能把分数化成小数；能把小数化成分数",
         "分数与小数互化的方法", "判断分数能否化成有限小数",
         "讲解分数与小数互化的方法并示范，用分数与除法的关系把分数化成小数；把小数化成分数；"
         "判断分数能否化成有限小数",
         "完成练习册第7页", "课堂提问；随堂检测", "实验器材包"),
        ("分数加减法", 1, "能计算同分母分数的加减法；能计算异分母分数的加减法",
         "同分母分数加减法的计算方法", "异分母分数加减法先通分",
         "讲解同分母分数加减法的计算方法并练习；讲解异分母分数加减法先通分再计算",
         "预习下一课", "课堂提问；随堂检测", "分数加减法练习卡"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "课时计划"
    ws["A1"] = "五年级上册 分数单元 备课计划（示例，内容是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "总课时：8"
    ws["A2"].font = Font(bold=True)
    ws["A3"] = "表头下面一行一课；教学目标有多条用分号隔开；教学活动、评价方式、作业也可以写多条，同样用分号隔开。"
    ws.merge_cells("A1:I1")
    ws.merge_cells("A3:I3")
    head = ["课次", "课题", "课时数", "教学目标", "重点", "难点", "教学活动", "作业", "评价方式", "资源"]
    for j, h in enumerate(head, 1):
        c = ws.cell(5, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 6):
        ws.cell(i, 1, i - 5)
        for j, v in enumerate(r, 2):
            ws.cell(i, j, v)
    for j, w in enumerate([6, 16, 8, 44, 20, 22, 56, 26, 18, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "材料清单"
    ws2["A1"] = "材料清单（示例）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["材料名称", "类型", "对应课题", "是否齐备"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    mats = [
        ("课件（PPT）", "课件", "分数的意义", "是"),
        ("长方形纸片", "讲义", "分数的意义", "是"),
        ("课件（PPT）", "课件", "分数与除法", "是"),
        ("课件（PPT）", "课件", "真分数和假分数", "是"),
        ("课件（PPT）", "课件", "分数的基本性质", "否"),
        ("课件（PPT）", "课件", "约分", "是"),
        ("课件（PPT）", "课件", "通分", "是"),
        ("分数加减法练习卡", "习题", "分数加减法", "是"),
    ]
    for i, r in enumerate(mats, 4):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([20, 10, 18, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    p1 = hk.new_path(out_dir / "备课计划.xlsx")
    p2 = hk.new_path(out_dir / "材料清单.xlsx")
    wb.save(str(p1))
    wb2.save(str(p2))
    print(f"已存：{p1}")
    print(f"已存：{p2}")
    print("""示例是 8 课、总课时写 8，故意留了 6 类问题：
  1. 第 3 课、第 6 课没写评价方式（缺评价）
  2. 课时数合计 9（第 6 课通分排了 2 课时），比总课时 8 多 1
  3. 第 2 课目标「了解分数与除法的关系」、第 5 课「培养学习数学的兴趣」是空话
  4. 第 6 课难点「理解公分母的选取」在活动里没提 → 待确认
  5. 资源：第 4 课的课件在材料清单里标「否」；第 7 课的「实验器材包」材料清单里没有
  6. 作业：第 8 课「预习下一课」和本课目标对不上；其余写「完成练习册第 X 页」太笼统

接着跑：bk.py audit 备课计划.xlsx --materials 材料清单.xlsx""")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        try:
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
    print("只用 openpyxl 和标准库（decimal 算课时），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bk.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("--materials", help="材料清单 Excel（材料名称、类型、对应课题、是否齐备）")
        c.add_argument("--total-hours", help="计划总课时；不写就取表里的「总课时」，再没有就按课时数合计")
        c.add_argument("--sheet", help="课时计划在 Excel 的第几张表")
        c.add_argument("--title", help="报表抬头，默认用文件名")

    c = s.add_parser("audit", help="主命令：查备课包，出备课检查表、课时分配表、待补清单")
    c.add_argument("file", help="课时计划 Excel（一行一课）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    add_common(c)

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：只检查不出文件")
    c.add_argument("file", nargs="?", help="课时计划 Excel（不写就跑内置自检）")
    c.add_argument("--strict", action="store_true", help="有 ✘ 或课时对不上时退出码 1")
    add_common(c)

    c = s.add_parser("sample", help="造示例：备课计划.xlsx + 材料清单.xlsx（8 课，带问题）")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
