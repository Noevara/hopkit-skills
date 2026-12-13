"""申请资格自查：按《2026 年国家社会科学基金年度项目申报公告》判断能申报重点、一般、青年、西部中的哪几类。

规则写在 RULES 里，出处见 references/nssf_2026.md（公告第四、六、八、九、十、十一、十五条）。
公告每年调整，输出一律提醒「以当年公告为准」。
"""

from __future__ import annotations

import datetime as dt
import re

RULE_YEAR = 2026
CUTOFF = dt.date(2026, 6, 7)  # 申报截止日；年龄线、学位证书日期、结项证书日期都按这天
WINDOW = "2026 年 5 月 29 日零时至 6 月 7 日 17 时（单位和省社科规划办的内部截止通常更早）"
RULES = {
    # 青年项目年龄上限：(男, 女)，按截止日算，即「某年 6 月 7 日后出生」
    "青年": (35, 40),
}
FUND = {"重点": 35, "一般": 20, "青年": 20, "西部": 20}
TYPES = ("重点", "一般", "青年", "西部")
STATUS = ("在职", "全脱产博后", "在职博后", "在职攻读", "全日制在读研究生")
DEGREES = ("博士", "硕士", "学士", "其他")
WEST = ("内蒙古", "广西", "海南", "重庆", "四川", "贵州", "云南", "西藏", "陕西", "甘肃", "青海", "宁夏", "新疆", "兵团")
SEPARATE = {"教育学": "全国教育科学规划办", "艺术学": "全国艺术科学规划办", "军事学": "全军社科规划办"}
OTHER_APPS = ("国自然", "其他国家级", "教育部人文社科一般")
SRC = {
    "条件": "公告第四条（一）",
    "青年": "公告第四条（二）",
    "西部": "公告第四条（三）",
    "在读": "公告第四条（四）",
    "学科": "公告第六条",
    "限项1": "公告第十条（一）",
    "限项2": "公告第十条（二）",
    "限项3": "公告第十条（三）",
    "博士论文": "公告第十条（六）",
}


class EligError(Exception):
    pass


def parse_date(s: str, what: str = "出生日期") -> dt.date:
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s or "")
    ym = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?\s*", s or "")
    if not m and ym and what != "出生日期":
        y, mo = int(ym.group(1)), int(ym.group(2))
        if (y, mo) == (CUTOFF.year, CUTOFF.month):
            raise EligError(f"{what}「{s}」正好在截止那个月，要看是不是 {CUTOFF.month} 月 {CUTOFF.day} 日之前，请写到日，如 "
                            f"{y}-{mo:02d}-05")
        if not 1 <= mo <= 12:
            raise EligError(f"{what}「{s}」不是有效日期")
        return dt.date(y, mo, 1)
    if not m:
        raise EligError(f"{what}「{s}」看不懂，请写成 1993-05-20")
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        raise EligError(f"{what}「{s}」不是有效日期")


parse_birth = parse_date


def age_line(gender: str, year: int) -> tuple[dt.date, int]:
    lim = RULES["青年"][0 if gender == "男" else 1]
    return dt.date(year - lim, CUTOFF.month, CUTOFF.day), lim


def west_of(place: str | None) -> bool | None:
    if not place:
        return None
    return any(w in place for w in WEST)


def judge(p: dict) -> dict:
    """p: year, birth(date|None), gender, degree, degree_date(date|None), senior(bool), status,
    west(bool|None), discipline(str), running_pi(bool), other_apps(set), member_of(int), major(bool),
    phd_based(bool)。
    返回 {"rows": [(类型, 结论, [理由])], "notes": [...], "warn": [...]}。结论：可以 / 不可以 / 需确认。"""
    year = p["year"]
    st = p["status"]
    rows, notes, warn = [], [], []
    if year != RULE_YEAR:
        warn.append(f"内置规则是 {RULE_YEAR} 年度的，你问的是 {year} 年。年龄线、限项每年会调整，请找到 {year} 年的申报公告逐条核对")

    def row(kind, bad, unsure, good):
        if bad:
            rows.append((kind, "不可以", bad))
        elif unsure:
            rows.append((kind, "需确认", unsure + good))
        else:
            rows.append((kind, "可以", good))

    sep = next((k for k in SEPARATE if k in (p.get("discipline") or "")), None)
    if sep:
        for kind in TYPES:
            row(kind, [f"{sep}是单列学科，由{SEPARATE[sep]}另行组织申报，不走这次年度项目（{SRC['学科']}）"], [], [])
        notes.append(f"{sep}请看{SEPARATE[sep]}的当年通知，本技能的规则不覆盖")
        return {"rows": rows, "notes": notes, "warn": warn}

    # 基本条件：副高以上或博士学位（学位证书标注日期在截止日之前）
    phd_ok = p["degree"] == "博士" and (p["degree_date"] is None or p["degree_date"] < CUTOFF)
    phd_late = p["degree"] == "博士" and p["degree_date"] is not None and p["degree_date"] >= CUTOFF
    basic = p["senior"] or phd_ok
    basic_why = "有副高级以上职称" if p["senior"] else "有博士学位" if phd_ok else ""

    # 青年年龄
    young, young_why, young_edge = None, "", False
    if p["birth"]:
        line, lim = age_line(p["gender"], year)
        young = p["birth"] >= line
        young_edge = p["birth"] == line
        young_why = f"{p['gender']}性不超过 {lim} 周岁，即 {line.year} 年 {line.month} 月 {line.day} 日后出生"

    # 限项：对所有类型都生效
    cap_bad = []
    if p["running_pi"]:
        cap_bad.append(f"在研国家社科基金、国家自然科学基金或其他国家级项目的负责人不能申报（结项证书标注日期要在 "
                       f"{CUTOFF.month} 月 {CUTOFF.day} 日之前才算结项）（{SRC['限项2']}）")
    others = [x for x in OTHER_APPS if x in p["other_apps"]]
    if others:
        cap_bad.append(f"同年度已申请{'、'.join(others)}项目的，不能申报国家社科基金（{SRC['限项3']}）")
    if p["major"]:
        cap_bad.append(f"申报年度项目的申请人不能同时申报当年的国家社科基金重大项目，二者选一（{SRC['限项1']}）")
    if p["member_of"] > 0:
        cap_bad.append(f"申请人不能再作为课题组成员参与其他国家社科基金年度项目的申报，你在 {p['member_of']} 个申请里挂了成员，"
                       f"要先退出（{SRC['限项1']}）")

    for kind in TYPES:
        bad, unsure, good = [], [], []
        if st == "全日制在读研究生":
            bad.append(f"全日制在读研究生不能申请（学历、学位证书标注日期都要在 {year} 年 6 月 7 日之前）（{SRC['在读']}）")
            row(kind, bad, unsure, good)
            continue

        need_basic = kind in ("重点", "一般")
        if kind == "西部":
            ok_b, ok_y = basic, young
            if ok_b:
                good.append(f"符合重点 / 一般项目的条件：{basic_why}（{SRC['西部']}）")
            elif ok_y:
                good.append(f"符合青年项目的条件：{young_why}（{SRC['西部']}）")
            elif young is None:
                unsure.append("没有副高职称或博士学位，又没给出生日期：西部项目要满足重点 / 一般或青年的条件之一，没法判断")
            else:
                bad.append(f"要满足重点 / 一般（副高以上或博士学位）或青年（年龄线）的条件之一，两样都不满足（{SRC['西部']}）")
            if p["west"] is False:
                bad.append(f"申请单位要在 13 个西部省区市（{'、'.join(WEST[:-1])}）或新疆生产建设兵团，"
                           f"或是参照西部项目执行的科研单位（{SRC['西部']}）")
            elif p["west"] is None:
                unsure.append(f"没说申请单位在哪个省：西部项目要求单位在 13 个西部省区市或新疆生产建设兵团（{SRC['西部']}）")
            else:
                good.append("申请单位在西部项目范围内")
        if need_basic:
            if basic:
                good.append(f"基本条件：{basic_why}（{SRC['条件']}）")
            elif phd_late:
                bad.append(f"博士学位证书标注日期要在 {year} 年 6 月 7 日之前，你的在这之后，还不能按博士学位申报（{SRC['在读']}）")
            else:
                bad.append(f"要有副高级以上职称或博士学位（{SRC['条件']}）")
        if kind == "青年":
            if young is None:
                unsure.append("没给出生日期，年龄线没法判断")
            elif young_edge:
                unsure.append(f"你正好出生在年龄线那一天：公告写「不超过 {RULES['青年'][0 if p['gender'] == '男' else 1]} 周岁"
                              f"（{young_why[young_why.index('即') + 1:]}）」，截止日当天刚满这个岁数，"
                              f"「后出生」含不含当天公告没写清，请先问单位科研处或省社科规划办（{SRC['青年']}）")
            elif young:
                good.append(f"年龄：{young_why}（{SRC['青年']}）")
            else:
                bad.append(f"超过年龄线：要求{young_why}（{SRC['青年']}）")
            if not basic:
                good.append("公告对青年项目只规定了年龄，没有职称、学位要求；但单位推荐时往往会看前期成果，请问一下科研处")
        if kind == "重点":
            good.append("重点项目要求有较好的前期研究基础，预期成果体量和质量高于一般项目；评审没通过的原则上不再转为一般项目")
        if st == "全脱产博后":
            good.append("全脱产博后要从所在博士后工作站申请（公告第四条（四））")
        elif st == "在职博后":
            good.append("在职博后可以从所在工作单位或博士后工作站申请（公告第四条（四））")
        elif st == "在职攻读":
            good.append("在职攻读学位的，公告没有禁止，但学历、学位按截止日前已取得的算")
        bad.extend(cap_bad)
        row(kind, bad, unsure, good)

    notes.append("每人只能申报 1 个年度项目（重点、一般、青年、西部四选一），也不能再在别的年度项目申请里当成员")
    notes.append("课题组成员最多参与 2 个年度项目申请；在研国家级项目的课题组成员最多参与 1 个；成员要本人签字确认")
    notes.append("国自然或其他国家级项目同年度申请人的课题组成员，也不能当负责人用内容相同或相近的选题申报国家社科基金")
    if p["phd_based"]:
        notes.append(f"以博士论文（博士后出站报告）为基础申报：要在《申请书》表三写明联系和区别，承诺实质性修改，"
                     f"预期成果与原论文的重复比例不超过 60%（{SRC['博士论文']}）")
    else:
        notes.append(f"如果是以博士论文或出站报告为基础申报，要写明联系和区别，预期成果与原文重复不超过 60%（{SRC['博士论文']}）")
    notes.append("和本人已结项的国家级项目内容关联较大的，要在《申请书》里详细说明联系和区别，否则算重复申报")
    notes.append("资助额度：重点 35 万元，一般、青年、西部 20 万元；完成时限：基础理论研究一般 3—5 年，应用对策研究一般 2—3 年")
    notes.append("通讯初评用《课题论证活页》匿名评审：论证不超过 7000 字（含图表），其中选题说明不超过 300 字，不能出现任何可能透露身份的信息")
    notes.append("实行限额申报：单位名额有限，通常要先过校内（院内）遴选")
    notes.append(f"{year} 年网络申报：{WINDOW}" if year == RULE_YEAR else
                 f"申报时间以 {year} 年的申报公告为准（{RULE_YEAR} 年是 5 月 29 日至 6 月 7 日）")
    return {"rows": rows, "notes": notes, "warn": warn}


def render(res: dict, p: dict) -> str:
    out = [f"# 国家社科基金年度项目申报资格自查（按 {RULE_YEAR} 年申报公告，以当年公告为准）", ""]
    who = [p["gender"] or "", f"{p['birth'].isoformat()} 出生" if p["birth"] else "", p["degree"],
           "有副高以上职称" if p["senior"] else "没有副高以上职称", p["status"],
           p.get("place") or "", p.get("discipline") or ""]
    out += ["你提供的情况：" + "，".join(x for x in who if x), ""]
    for w in res["warn"]:
        out += [f"⚠ {w}", ""]
    mark = {"可以": "✓", "不可以": "✗", "需确认": "?"}
    for kind, verdict, why in res["rows"]:
        title = f"{kind}项目" + (f"（{FUND[kind]} 万元）" if kind in FUND else "")
        out.append(f"## {mark[verdict]} {title}：{verdict}")
        out += [f"- {x}" for x in why] or ["- （没有特别限制）"]
        out.append("")
    out += ["## 其他要点", ""] + [f"- {n}" for n in res["notes"]] + [""]
    out += ["以上按你提供的信息和内置的 2026 年申报公告判断，只是自查。单位的限额遴选、省社科规划办的审核要求和限项细节，"
            "请以当年申报公告和单位科研处的通知为准。"]
    return "\n".join(out)


# ---------- 命令行（评审、初稿两个技能的 eligible 共用） ----------

ELIG_MD = "申请资格自查.md"
_OTHER_ALIAS = {"国家自然科学基金": "国自然", "自然科学基金": "国自然", "国自然基金": "国自然", "NSFC": "国自然",
                "教育部": "教育部人文社科一般", "教育部人文社科": "教育部人文社科一般", "教育部一般项目": "教育部人文社科一般",
                "教育部人文社会科学研究一般项目": "教育部人文社科一般", "国家级": "其他国家级"}


def add_args(g) -> None:
    g.add_argument("--birth", help="出生日期，如 1993-05-20")
    g.add_argument("--gender", required=True, help="男 / 女")
    g.add_argument("--degree", required=True, help=f"最高学位：{' / '.join(DEGREES)}")
    g.add_argument("--degree-date", help="博士学位证书标注日期（今年才拿到的要写，6 月 7 日之后的不算）")
    g.add_argument("--senior", action="store_true", help="有副高级以上专业技术职称（职务）")
    g.add_argument("--status", default="在职", help=f"身份：{' / '.join(STATUS)}，默认在职")
    g.add_argument("--place", help="申请单位所在省（区、市），西部项目要看")
    g.add_argument("--west", help="单位是否在西部项目范围内（含兵团和参照执行的单位）：是 / 否，不写就按 --place 判断")
    g.add_argument("--discipline", help="学科，如 社会学（教育学、艺术学、军事学单列，另行申报）")
    g.add_argument("--running-pi", action="store_true", help="正在主持国家社科基金、国自然或其他国家级项目（未结项）")
    g.add_argument("--other-apps", help=f"今年已申请或打算申请的：{' / '.join(OTHER_APPS)}（逗号分隔）")
    g.add_argument("--member-of", type=int, default=0, help="在别人今年的国家社科基金年度项目申请里当课题组成员的个数")
    g.add_argument("--major", action="store_true", help="今年还打算申报国家社科基金重大项目")
    g.add_argument("--phd-based", action="store_true", help="以博士论文或博士后出站报告为基础申报")
    g.add_argument("--year", type=int, default=RULE_YEAR, help=f"申报年度，默认 {RULE_YEAR}")
    g.add_argument("--out", help="把结果另存为「申请资格自查.md」的文件夹")


def _yes(v: str | None, name: str) -> bool | None:
    if v is None:
        return None
    t = v.strip().lower()
    if t in ("是", "有", "yes", "y", "true", "1"):
        return True
    if t in ("否", "没有", "无", "不是", "no", "n", "false", "0"):
        return False
    raise EligError(f"{name} 写「是」或「否」")


def _others(v: str | None) -> set:
    items = set()
    for x in re.split(r"[,，、;；\s]+", v or ""):
        x = x.strip()
        if not x:
            continue
        x = _OTHER_ALIAS.get(x, x)
        if x not in OTHER_APPS:
            raise EligError(f"--other-apps 里的「{x}」看不懂，只能写 {' / '.join(OTHER_APPS)}")
        items.add(x)
    return items


def run(a) -> str:
    """按命令行参数判断，返回 Markdown；有 --out 时另存。参数有误抛 EligError。"""
    from pathlib import Path

    if a.gender not in ("男", "女"):
        raise EligError("--gender 写「男」或「女」（青年项目年龄线男女不同）")
    if a.degree not in DEGREES:
        raise EligError(f"--degree 只能是 {' / '.join(DEGREES)}")
    if a.status not in STATUS:
        raise EligError(f"--status 只能是 {' / '.join(STATUS)}")
    if a.member_of < 0:
        raise EligError("--member-of 不能是负数")
    birth = parse_date(a.birth) if a.birth else None
    ddate = parse_date(a.degree_date, "学位证书日期") if a.degree_date else None
    west = _yes(a.west, "--west")
    if west is None:
        west = west_of(a.place)
    p = {"year": a.year, "birth": birth, "gender": a.gender, "degree": a.degree, "degree_date": ddate,
         "senior": a.senior, "status": a.status, "west": west, "place": a.place or "", "discipline": a.discipline or "",
         "running_pi": a.running_pi, "other_apps": _others(a.other_apps), "member_of": a.member_of, "major": a.major,
         "phd_based": a.phd_based}
    text = render(judge(p), p)
    if a.out:
        out = Path(a.out).expanduser().resolve()
        out.mkdir(parents=True, exist_ok=True)
        (out / ELIG_MD).write_text(text + "\n", encoding="utf-8")
    return text
