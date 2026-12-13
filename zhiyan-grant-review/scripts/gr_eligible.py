"""申请资格自查：按《2026 年度国家自然科学基金项目指南》判断能申请哪几类（面上、青年 A / B / C 类、地区）。

规则写在 RULES 里，出处见 references/eligibility_2026.md。指南每年调整，输出一律提醒「以当年指南为准」。
"""

from __future__ import annotations

import datetime as dt
import re

RULE_YEAR = 2026
WINDOW = "2026 年 3 月 1 日至 3 月 20 日 16 时（依托单位的内部截止时间通常更早）"
RULES = {
    # 申请当年 1 月 1 日未满多少周岁：(男, 女)
    "C类": (35, 40),
    "B类": (38, 40),
    "A类": (45, 48),
    "A类单独评审": (35, 38),
}
TYPES = ("面上", "青年基金C类", "地区", "青年基金B类", "青年基金A类")
STATUS = ("在职", "在站博后", "在职攻读", "在读研究生", "无单位或非依托单位")
DEGREES = ("博士", "硕士", "学士", "其他")
SRC = {
    "通用": "申请规定一（一）1",
    "无单位": "申请规定一（一）2",
    "港澳": "申请规定一（一）3",
    "在读": "申请规定一（一）4",
    "博后": "申请规定一（一）5",
    "地区": "申请规定一（一）6",
    "限项": "申请规定二",
    "C类": "指南·青年科学基金项目（C 类）",
    "B类": "指南·青年科学基金项目（B 类）",
    "A类": "指南·青年科学基金项目（A 类）",
}


class EligError(Exception):
    pass


def parse_birth(s: str) -> dt.date:
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s or "")
    if not m:
        raise EligError(f"出生日期「{s}」看不懂，请写成 1993-05-20")
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        raise EligError(f"出生日期「{s}」不是有效日期")


def age_ok(birth: dt.date, gender: str, kind: str, year: int) -> tuple[bool, str]:
    m, f = RULES[kind]
    lim = m if gender == "男" else f
    line = dt.date(year - lim, 1, 1)
    ok = birth >= line
    return ok, f"{gender}性未满 {lim} 周岁，即 {line.year} 年 1 月 1 日（含）以后出生"


def judge(p: dict) -> dict:
    """p: year, birth(date|None), gender, degree, senior(bool), recommenders(bool), status, hkmo(bool),
    region(bool|None), c_before, a_before, b_before, b_running, last_year(set), pi_count, part_count, plan(set)。
    返回 {"rows": [(类型, 结论, [理由])], "notes": [...], "warn": [...]}。结论：可以 / 不可以 / 需确认。"""
    year = p["year"]
    st = p["status"]
    rows, notes, warn = [], [], []
    if year != RULE_YEAR:
        warn.append(f"内置规则是 {RULE_YEAR} 年度的，你问的是 {year} 年。年龄线、限项每年会调整，请找到 {year} 年度指南逐条核对")

    basic = p["senior"] or p["degree"] == "博士" or p["recommenders"]
    basic_why = ("有高级职称" if p["senior"] else "有博士学位" if p["degree"] == "博士"
                 else "有 2 名同领域高级职称人员推荐" if p["recommenders"] else "")
    phd_or_senior = p["senior"] or p["degree"] == "博士"

    def row(kind, bad: list[str], unsure: list[str], good: list[str]):
        if bad:
            rows.append((kind, "不可以", bad))
        elif unsure:
            rows.append((kind, "需确认", unsure + good))
        else:
            rows.append((kind, "可以", good))

    # 限项（A、B 类申请时不计入）
    cap_bad = []
    if p["senior"]:
        used = p["pi_count"] + p["part_count"]
        if used >= 2:
            cap_bad.append(f"有高级职称：申请和正在承担的面上、C 类、地区等合计限 2 项，你已有 {used} 项计入（{SRC['限项']}）")
    else:
        if p["pi_count"] >= 1:
            cap_bad.append(f"没有高级职称：作为申请人申请和作为负责人承担的合计限 1 项，你已作为负责人承担 {p['pi_count']} 项（{SRC['限项']}）")

    for kind in TYPES:
        bad, unsure, good = [], [], []
        if st == "在读研究生":
            bad.append(f"正在攻读研究生学位、截止日期前拿不到学位的，不能作为申请人申请各类项目（{SRC['在读']}）")
            row(kind, bad, unsure, good)
            continue
        if kind in ("面上", "青年基金C类", "地区"):
            if not basic:
                bad.append(f"要有高级职称或博士学位，或者有 2 名同领域高级职称人员推荐（{SRC['通用']}）")
            else:
                good.append(f"基本条件：{basic_why}（{SRC['通用']}）")
        else:
            if not phd_or_senior:
                bad.append(f"要有高级职称或博士学位（{SRC[kind[-2:]]}）")
        if st == "无单位或非依托单位" and kind not in ("面上", "青年基金C类"):
            bad.append(f"无工作单位或所在单位不是依托单位的，只能申请面上和 C 类（{SRC['无单位']}）")
        if st == "在职攻读":
            if kind not in ("面上", "青年基金C类", "地区"):
                bad.append(f"在职攻读研究生学位的只能申请面上、C 类、地区（{SRC['在读']}）")
            elif p["hkmo"]:
                bad.append(f"在职攻读研究生学位的不能通过港澳依托单位申请（{SRC['在读']}）")
            else:
                good.append("在职攻读：要导师签字同意的函件（写明与学位论文的关系、工作时间和条件保证），扫描后作为附件上传；"
                            "受聘单位必须是依托单位")
        if st == "在站博后":
            if kind in ("青年基金A类", "青年基金B类"):
                bad.append(f"在站（聘）博士后不能申请（{SRC[kind[-2:]]}；{SRC['博后']}）")
            elif kind == "青年基金C类" and p["hkmo"]:
                bad.append(f"在站博士后不能通过港澳依托单位申请 C 类（{SRC['博后']}）")
        if p["hkmo"] and kind in ("面上", "地区"):
            bad.append(f"港澳依托单位只开放青年科学基金 A、B、C 类和创新研究群体项目（B 类）（{SRC['港澳']}）")

        if kind == "地区":
            if p["region"] is False:
                bad.append(f"要是地区科学基金资助区域内依托单位的全职人员（或三年以上援疆援藏人员）（{SRC['地区']}）")
            elif p["region"] is None:
                unsure.append(f"要是地区科学基金资助区域内依托单位的全职人员（或三年以上援疆援藏人员），区域见指南地区科学基金部分（{SRC['地区']}）")
        for t in ("面上", "地区"):
            if kind == t and t in p["last_year"]:
                bad.append(f"上年度作为负责人获得{t}项目资助的，本年度不能申请同类型项目（{SRC['限项']}）")

        if kind == "青年基金C类":
            if p["c_before"]:
                bad.append(f"作为负责人承担过 C 类（含原青年基金、1 年期小额探索、被终止或撤销的）不能再申请（{SRC['C类']}）")
            if p["birth"]:
                ok, why = age_ok(p["birth"], p["gender"], "C类", year)
                (good if ok else bad).append(f"年龄：{why}（{SRC['C类']}）" if ok else f"超过年龄线：要求{why}（{SRC['C类']}）")
        if kind == "青年基金B类":
            if p["a_before"] or p["b_before"]:
                bad.append(f"获得过 A 类或 B 类（含原杰青、优青）资助的不能申请（{SRC['B类']}）")
            if "青年基金A类" in p["plan"]:
                bad.append(f"当年申请 A 类的不能再申请 B 类（{SRC['B类']}）")
            if p["birth"]:
                ok, why = age_ok(p["birth"], p["gender"], "B类", year)
                (good if ok else bad).append(f"年龄：{why}（{SRC['B类']}）" if ok else f"超过年龄线：要求{why}（{SRC['B类']}）")
            good.append("还要求：与境外单位没有正式聘用关系（港澳依托单位除外），资助期内每年在依托单位工作 9 个月以上")
        if kind == "青年基金A类":
            if p["a_before"]:
                bad.append(f"获得过 A 类（含原杰青）资助的不能申请（{SRC['A类']}）")
            if p["b_running"]:
                bad.append(f"正在承担 B 类（含原优青）且今年资助期未满的不能申请（{SRC['A类']}）")
            if "青年基金B类" in p["plan"]:
                bad.append(f"当年申请 B 类的不能再申请 A 类（{SRC['A类']}）")
            if p["birth"]:
                ok, why = age_ok(p["birth"], p["gender"], "A类", year)
                (good if ok else bad).append(f"年龄：{why}（{SRC['A类']}）" if ok else f"超过年龄线：要求{why}（{SRC['A类']}）")
                if ok:
                    sep, why2 = age_ok(p["birth"], p["gender"], "A类单独评审", year)
                    if sep:
                        good.append(f"符合 A 类单独评审（{why2}）：允许申请时尚未在国内正式工作，但要与依托单位签工作合同或意向协议，"
                                    f"获批后须在 {year} 年 11 月底前到岗")
            good.append("还要求：资助期内每年在依托单位工作 9 个月以上")
        if kind in ("青年基金A类", "青年基金B类"):
            good.append("A、B 类执行国家科技人才计划统筹衔接：同层次人才计划只能承担一项、同年只能申请一项、不得逆层次申请")
            good.append(f"A、B 类申请时不计入限项，正式接收后计入（{SRC['限项']}）")
        if kind in ("面上", "青年基金C类", "地区") and cap_bad:
            bad.extend(cap_bad)
        if not p["birth"] and kind.startswith("青年基金"):
            unsure.append("没给出生日期，年龄线没法判断")
        row(kind, bad, unsure, good)

    if p["senior"]:
        notes.append("限项（有高级职称）：申请（申请人和主要参与者）+ 正在承担（负责人和主要参与者）的面上、C 类、地区、重点、联合基金等合计限 2 项；"
                     "作为主要参与者承担的 2019 年（含）以前批准的不计入")
    else:
        notes.append("限项（没有高级职称）：作为申请人申请 + 作为负责人承担合计限 1 项；作为主要参与者申请 + 承担合计限 2 项；"
                     "作为主要参与者承担的 2022 年（含）以前批准的不计入")
    notes.append("申请当年资助期满的项目不计入限项；同年同类型只能申请 1 项")
    notes.append("青年科学基金 A / B / C 类实行经费包干制，申请时不编预算；面上、地区要编预算（可用「基金申请书检查与预算」技能核算）")
    notes.append("面上、C 类、重点项目按研究属性（自由探索类 / 目标导向类）分类评审，申请时二选一")
    notes.append(f"{year} 年集中接收：{WINDOW}" if year == RULE_YEAR else
                 f"集中接收时间以 {year} 年的申请通告为准（{RULE_YEAR} 年是 3 月 1 日至 20 日）")
    return {"rows": rows, "notes": notes, "warn": warn}


def render(res: dict, p: dict) -> str:
    out = [f"# 国家自然科学基金申请资格自查（按 {RULE_YEAR} 年度指南，以当年指南为准）", ""]
    who = [f"{p['gender']}" if p["gender"] else "", f"{p['birth'].isoformat()} 出生" if p["birth"] else "",
           p["degree"], "有高级职称" if p["senior"] else "没有高级职称", p["status"], "港澳依托单位" if p["hkmo"] else ""]
    out += ["你提供的情况：" + "，".join(x for x in who if x), ""]
    for w in res["warn"]:
        out += [f"⚠ {w}", ""]
    mark = {"可以": "✓", "不可以": "✗", "需确认": "?"}
    for kind, verdict, why in res["rows"]:
        out.append(f"## {mark[verdict]} {kind}：{verdict}")
        out += [f"- {x}" for x in why] or ["- （没有特别限制）"]
        out.append("")
    out += ["## 其他要点", ""] + [f"- {n}" for n in res["notes"]] + [""]
    out += ["以上按你提供的信息和内置的 2026 年度规则判断，只是自查。项目类型的特殊要求、依托单位的内部规定和限项的细节，"
            "请以当年《国家自然科学基金项目指南》和依托单位科研处的通知为准。"]
    return "\n".join(out)
