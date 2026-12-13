"""持续改进记录：读问题台账（日期、项目、问题描述、发现环节、影响、责任部门、原因类别、措施、责任人、
期限、状态，可选验证结论和 why1–why5），按鱼骨六维（人/机/料/法/环/测）归类原因，做 5Why 追问，
判措施闭环（缺责任人/缺期限/逾期未完成/已完成没验证），查同项目同原因类别的复发，出《改进台账.xlsx》
（总览、鱼骨、闭环、复发）、《复盘报告.docx》和《到期提醒.ics》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import hk_route as hk

DISCLAIM = ("鱼骨维度是按「原因类别」里的词自动归的，不是定论；5Why 是追问模板，要拿现场事实一问一问"
            "往下填；措施闭环只按表里的责任人、期限、状态、验证结论判，台账没写就等于没闭环。")

TZID = "Asia/Shanghai"
UID_DOMAIN = "hopkit-lessons"
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000
HEAD_FILL = "DCE6F1"

# 字段中文名
FIELD_CN = {
    "date": "日期", "proj": "项目", "desc": "问题描述", "stage": "发现环节", "impact": "影响",
    "dept": "责任部门", "cause": "原因类别", "action": "措施", "owner": "责任人", "due": "期限",
    "status": "状态", "verify": "验证结论",
    "why1": "why1", "why2": "why2", "why3": "why3", "why4": "why4", "why5": "why5",
}

ALIASES = {
    "date": ("发现日期", "发生日期", "问题日期", "登记日期", "提出日期", "日期", "时间"),
    "proj": ("项目名称", "项目", "事项", "工程", "产线", "线体", "机组", "产品", "客户项目"),
    "desc": ("问题描述", "问题现象", "异常描述", "异常现象", "现象", "问题", "描述"),
    "stage": ("发现环节", "发现阶段", "发现来源", "来源", "环节", "阶段", "工序"),
    "impact": ("影响程度", "影响描述", "影响", "后果", "损失", "严重度", "等级", "危害"),
    "dept": ("责任部门", "责任单位", "所属部门", "归口部门", "部门", "单位"),
    "cause": ("原因类别", "原因分类", "原因类型", "根因类别", "根本原因", "原因", "类别", "分类"),
    "action": ("纠正措施", "改善措施", "整改措施", "预防措施", "措施", "对策", "行动"),
    "owner": ("责任人", "负责人", "执行人", "跟进人", "担当"),
    "due": ("完成期限", "整改期限", "要求完成时间", "计划完成日期", "截止日期", "期限", "截止", "完成时间"),
    "status": ("措施状态", "闭环状态", "完成情况", "当前状态", "进度", "状态"),
    "verify": ("验证结论", "效果验证", "验证结果", "效果确认", "验证", "确认结论"),
    "why1": ("why1", "为什么1", "为什么一", "5why1", "第一问", "第一层原因"),
    "why2": ("why2", "为什么2", "为什么二", "5why2", "第二问", "第二层原因"),
    "why3": ("why3", "为什么3", "为什么三", "5why3", "第三问", "第三层原因"),
    "why4": ("why4", "为什么4", "为什么四", "5why4", "第四问", "第四层原因"),
    "why5": ("why5", "为什么5", "为什么五", "5why5", "第五问", "第五层原因"),
}
FIELD_ORDER = list(ALIASES)

# ---------- 鱼骨六维 ----------

DIMS = ("人", "机", "料", "法", "环", "测")
DIM_LABEL = {"人": "人（人员）", "机": "机（设备）", "料": "料（物料）", "法": "法（流程/标准）",
             "环": "环（环境）", "测": "测（测量/检验）", "": "未归类"}
DIM_KEYS = {
    "人": ("人员", "员工", "操作工", "操作", "培训", "技能", "意识", "疏忽", "违规", "新人",
           "交接", "责任心", "态度", "误操作", "粗心", "疲劳", "排班", "招聘", "流失", "人机",
           "上岗", "带教", "考核", "man"),
    "机": ("设备", "机器", "机台", "模具", "工装", "夹具", "治具", "刀具", "故障", "保养", "点检",
           "维修", "磨损", "老化", "停机", "报警", "润滑", "气压", "液压", "备件", "machine"),
    "料": ("材料", "物料", "来料", "原料", "辅料", "包材", "配件", "供应商", "批次", "库存",
           "变质", "受潮", "混料", "缺料", "配比", "账实", "material"),
    "法": ("流程", "制度", "标准", "规范", "sop", "工艺", "参数", "方法", "方案", "设计", "图纸",
           "计划", "审批", "排程", "交接班", "文件", "版本", "首件", "复核", "作业", "信息传递", "沟通",
           "表单", "method"),
    "环": ("环境", "温湿度", "温度", "湿度", "照明", "粉尘", "场地", "空间", "5s", "噪音", "振动",
           "天气", "季节", "供电", "水电", "洁净", "布局", "environment"),
    "测": ("测量", "计量", "检验", "检测", "校准", "仪器", "判定", "标准值", "抽检", "化验", "误判",
           "漏检", "读数", "精度", "量具", "measurement"),
}

DIM_ADVICE = {
    "人": "把「靠人记住」改成「让人不做错」：上岗认证 + 关键动作双人复核 + 新人带教签字，"
          "错一次的岗位补一次针对性培训，培训后考一次。",
    "机": "把点检从纸面搬到设备上：关键点位加传感器或防错工装，点检记录自动留痕，"
          "易损件按小时数预防性更换，报警要能停线。",
    "料": "把住入口和批次：供应商变更提前报备，来料按 AQL 加严抽检，关键物料双源，"
          "批次能追到成品和客户。",
    "法": "改流程和标准本身：作业标准写清「做什么、做到什么程度、谁确认」，"
          "加防错和检查点，文件版本集中管控，旧版回收。",
    "环": "把环境变成可测可控：温湿度、粉尘、照明的上下限写进标准并在线记录，"
          "超限自动提醒；现场按 5S 定置，减少搬运和交叉污染。",
    "测": "先保证量得准：量具和仪器建校准台账，到期自动提醒；关键测量做 MSA（重复性再现性），"
          "判定标准只留一个版本，检验记录可追溯。",
}

WHY5 = {
    "人": [
        "谁在什么环节、做了什么具体动作？把时间、岗位、动作写清楚。",
        "他为什么这么做？是不知道（缺培训/缺标准）、做不到（技能/工具不够）还是来不及（排班/负荷）？",
        "为什么「不知道」或「做不到」没有被提前发现？上岗认证、带教、复核做了没有？",
        "为什么复核没拦住？复核人是谁、多久一次、看什么、留没留记录？",
        "制度里缺哪一条？补哪项培训和复核点、谁负责，才能让换个人来做也不出错？",
    ],
    "机": [
        "哪台设备、哪个部位、什么时间出的问题？当时的参数、声音、温度是什么状态？",
        "为什么这个部位会失效？磨损、松动、参数漂移还是从来没人管？",
        "为什么点检和保养没发现？点检项里有没有这一条、多久一次、谁签的字？",
        "为什么点检流于形式？能不能用传感器、防错工装或自动报警替代人工判断？",
        "备件、保养周期、报警阈值该怎么定？谁维护、多久复盘一次？",
    ],
    "料": [
        "哪批料、哪个供应商、什么时候到的？批次号和检验记录对得上吗？",
        "为什么这批料会不合格？供应商变更、运输受潮、储存超期还是规格本身不清？",
        "为什么来料检验没拦住？抽检比例、检验项、判定标准是怎么定的？",
        "为什么标准没拦住？是抽不到（比例太低）、测不出（方法不够）还是不敢判（标准模糊）？",
        "供应商准入、变更报备、加严抽检、双源，哪一条要补进流程？谁负责？",
    ],
    "法": [
        "当时按哪个文件、哪个版本做的？把文件编号和版本写出来。",
        "为什么这个文件会让人做错？是没写清、写错了，还是根本没有这一步？",
        "为什么没人按文件做？文件在不在工位、看不看得懂、有没有人培训过？",
        "为什么改版以后旧做法还在用？版本怎么下发、旧版怎么回收、谁确认？",
        "流程要改哪一步？加哪个检查点（谁、什么时候、看什么、不合格怎么停）？",
    ],
    "环": [
        "出问题时的环境参数是多少？温度、湿度、粉尘、照明、振动，哪个超了？",
        "为什么会超？空调/除湿/过滤能力不够，还是门开、人进出、季节变化？",
        "为什么超了没人知道？有没有在线监测、上下限、超限报警？",
        "为什么报警没有用？报警给谁、多久响应、有没有记录和处理闭环？",
        "环境标准定多少、谁来测、多久测一次、超限怎么停产？写进哪份文件？",
    ],
    "测": [
        "用哪个量具/仪器测的？编号、校准有效期、测量方法是什么？",
        "为什么测不准？校准过期、量具磨损、方法不对还是读数靠人眼？",
        "为什么错判没被发现？有没有复测、比对、MSA，抽检比例多少？",
        "为什么判定标准不统一？图纸、检验规范、客户标准哪个版本说了算？",
        "校准周期、量具台账、判定标准版本、复测机制，哪一条要补？谁负责？",
    ],
    "": [
        "具体是什么现象？时间、地点、数量、涉及的人写清楚。",
        "直接原因是什么？把「原因类别」写成一个能归类的词（人员/设备/物料/流程/环境/测量）。",
        "为什么这个原因会出现？往前追一层。",
        "为什么这一层没被挡住？检查点、复核、报警在哪一环失效了？",
        "改哪一条流程或加哪个检查点，能让同类问题不再发生？谁负责、什么时候验收？",
    ],
}

ST_DONE = ("已完成", "已关闭", "已结案", "已验收", "已闭环", "闭环", "完成", "关闭", "结案", "done")
ST_OPEN = ("未开始", "待办", "待处理", "进行中", "处理中", "计划中", "整改中", "跟进中", "推进中")
ST_CANCEL = ("已取消", "取消", "暂缓", "搁置", "不做", "不适用")

# ---------- 通用小工具 ----------

FW = str.maketrans("０１２３４５６７８９．／－：", "0123456789./-:")


def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) if i < len(r) else 0 for r in rows)) if rows else dw(h)
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


# ---------- 日期 ----------

def parse_date(v):
    """认 2025-11-03、2025/11/3、2025年11月3日、20251103、Excel 日期和日期序列号。认不出返回 None。"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = float(v)
        if SERIAL_MIN <= x <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=x)).date()
        if 19000101 <= int(x) <= 21001231:
            try:
                return date(int(x // 10000), int(x // 100) % 100, int(x) % 100)
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW)
    s = re.sub(r"\s+", " ", s)
    if re.fullmatch(r"\d{8}", s):
        try:
            return date(int(s[:4]), int(s[4:6]), int(s[6:]))
        except ValueError:
            return None
    m = re.match(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*(?:[-/.月]\s*(\d{1,2})\s*日?)?"
                 r"(?:\s*T?\s*\d{1,2}\s*[:：时点]\s*\d{0,2}.*)?$", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        d = int(m.group(3)) if m.group(3) else 1
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$", s)
    if m:
        mo, d = int(m.group(1)), int(m.group(2))
        today = date.today()
        try:
            got = date(today.year, mo, d)
        except ValueError:
            return None
        return got if got <= today + timedelta(days=60) else date(today.year - 1, mo, d)
    return None


def month_only(v):
    s = sval(v).translate(FW)
    return bool(re.match(r"^\d{4}\s*[-/.年]\s*\d{1,2}\s*月?$", s))


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        return [list(r) for r in csv.reader(io.StringIO(text))], f.name

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        wb.close()
        raise hk.UserError(no_header_msg(f.name))
    wb.close()
    return best[1], best[0]


def match_headers(cells):
    found, used = {}, {}
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in FIELD_ORDER:
            for a in ALIASES[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = field, score, len(a)
        if best and best not in used:
            used[best] = j
            found[best] = j
    return found


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if len(cols) < 3 or not ({"desc", "date", "cause"} & set(cols)):
            continue
        score = len(cols) + (3 if "desc" in cols else 0) + (2 if "date" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。第一行至少要有「问题描述」和「日期」，再写清「项目」「原因类别」"
            f"「措施」「责任人」「期限」「状态」；没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 记录 ----------

def classify(cause_text, extra=""):
    """按关键词把「原因类别」归到鱼骨六维。返回 (维度, 命中的词)。"""
    t = norm(cause_text)
    if not t:
        t = norm(extra)
    if not t:
        return "", ""
    best, best_score, best_hit = "", 0, ""
    for dim in DIMS:
        score, hits = 0, []
        for k in DIM_KEYS[dim]:
            if k in t:
                score += len(k)
                hits.append(k)
        if score > best_score:
            best, best_score, best_hit = dim, score, "、".join(hits[:3])
    if not best:
        for dim in DIMS:
            if dim in t:
                return dim, dim
    return best, best_hit


def norm_status(raw):
    t = norm(raw)
    if not t:
        return "", False
    for k in ST_CANCEL:
        if k in t:
            return "cancel", False
    if "未完成" in t:
        return "open", False
    for k in ST_DONE:
        if k in t:
            return "done", False
    for k in ST_OPEN:
        if k in t:
            return "open", False
    return "unknown", True


def parse_records(rows, hrow, cols, today):
    recs, skipped, blank_date = [], [], []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        raw_date = cell(r, cols.get("date"))
        dt = parse_date(raw_date)
        rec = {
            "row": i + 1,
            "date": dt,
            "raw_date": sval(raw_date),
            "proj": sval(cell(r, cols.get("proj"))),
            "desc": sval(cell(r, cols.get("desc"))),
            "stage": sval(cell(r, cols.get("stage"))),
            "impact": sval(cell(r, cols.get("impact"))),
            "dept": sval(cell(r, cols.get("dept"))),
            "cause": sval(cell(r, cols.get("cause"))),
            "action": sval(cell(r, cols.get("action"))),
            "owner": sval(cell(r, cols.get("owner"))),
            "raw_due": sval(cell(r, cols.get("due"))),
            "due": parse_date(cell(r, cols.get("due"))),
            "raw_status": sval(cell(r, cols.get("status"))),
            "verify": sval(cell(r, cols.get("verify"))),
            "whys": [sval(cell(r, cols.get(f"why{k}"))) for k in range(1, 6)],
        }
        rec["dim"], rec["dim_hit"] = classify(rec["cause"], rec["desc"])
        kind, unknown = norm_status(rec["raw_status"])
        rec["st_kind"], rec["st_unknown"] = kind, unknown
        rec["why_depth"] = sum(1 for w in rec["whys"] if w)
        if dt is None:
            if rec["raw_date"]:
                skipped.append((rec["row"], rec["raw_date"]))
            else:
                blank_date.append(rec["row"])
            continue
        recs.append(rec)
    return recs, skipped, blank_date


def verdict(r, today):
    """措施闭环判定：(标签, 类别, 说明)。类别：closed / unverified / open / overdue / nomeasure / cancel。"""
    if r["st_kind"] == "cancel":
        return "已取消", "cancel", "措施取消或暂缓，不算在闭环里；取消要写明理由和批准人。"
    if not r["action"]:
        return "未闭环·无措施", "nomeasure", "只记了问题没写措施：补一条能落地的动作，写清做什么、谁做、什么时候完。"
    miss = []
    if not r["owner"]:
        miss.append("责任人")
    if not r["due"]:
        miss.append("期限")
    if miss:
        hint = []
        if not r["owner"]:
            hint.append("没有责任人，做不做没人负责")
        if not r["due"]:
            hint.append("没有期限，拖到什么时候都算正常")
        return "未闭环·缺" + "和".join(miss), "open", \
            f"措施{'，'.join(hint)}；补上才能进跟踪。"
    if r["st_kind"] == "done" and not r["st_unknown"]:
        if r["verify"]:
            return "已闭环", "closed", ""
        return "未验证", "unverified", "状态写已完成，但没有验证结论：补验谁验、看什么指标、观察多久，验证通过才算闭环。"
    over = (today - r["due"]).days
    if over > 0:
        return f"未闭环·逾期 {over} 天", "overdue", \
            f"期限已过 {over} 天还没完成：要么给新期限并说明原因，要么升级给上级，别一直挂着。"
    note = "状态认不出，按未完成算：状态统一写 未开始/进行中/已完成/已取消。" if r["st_unknown"] \
        else f"未到期，距期限还有 {-over} 天。"
    return "未闭环·未到期", "open", note


def recurrence(recs):
    groups = {}
    for r in recs:
        label = r["cause"] or f"{DIM_LABEL[r['dim']]}（未填类别）"
        key = (r["proj"] or "（未填项目）", norm(label), label)
        groups.setdefault(key, []).append(r)
    out = []
    for (proj, _n, label), rs in groups.items():
        if len(rs) < 2:
            continue
        rs = sorted(rs, key=lambda x: x["date"])
        dim = rs[0]["dim"]
        out.append({
            "proj": proj, "cause": label, "dim": dim, "records": rs, "count": len(rs),
            "first": rs[0]["date"], "last": rs[-1]["date"],
            "advice": upgrade_advice(dim, len(rs)),
            "open": sum(1 for x in rs if x["verdict"][1] not in ("closed", "cancel")),
        })
    out.sort(key=lambda g: (-g["count"], g["proj"]))
    return out


def upgrade_advice(dim, n):
    base = DIM_ADVICE.get(dim, "把原因写成一个能归类的词，再定改哪一步。")
    if n >= 3:
        return (f"同一原因第 {n} 次：前面的措施没管住根子，升级处理——"
                f"由部门负责人牵头做一次专项，考虑改工艺/改设计而不只是加提醒。" + base)
    return "同类问题第二次：先看上次的措施是不是只做了「培训一下」——" + base


def summarize(recs, groups, today):
    n = len(recs)
    cnt = {"closed": 0, "unverified": 0, "open": 0, "overdue": 0, "nomeasure": 0, "cancel": 0}
    for r in recs:
        cnt[r["verdict"][1]] += 1
    denom = n - cnt["cancel"]
    rate = cnt["closed"] / denom if denom else 0.0
    dims = {d: 0 for d in DIMS}
    dims[""] = 0
    for r in recs:
        dims[r["dim"]] += 1
    six = [(d, dims[d]) for d in DIMS if dims[d]]
    six.sort(key=lambda x: (-x[1], DIMS.index(x[0])))
    top_dim = six[0][0] if six else ""
    dims_sorted = six + ([("", dims[""])] if dims[""] else [])
    causes = {}
    for r in recs:
        k = (r["cause"] or "（未填原因类别）", r["dim"])
        causes.setdefault(k, []).append(r)
    top_causes = sorted(causes.items(), key=lambda kv: (-len(kv[1]), kv[0][0]))[:5]
    projects = {r["proj"] for r in recs if r["proj"]}
    depts = {r["dept"] for r in recs if r["dept"]}
    dates = sorted(r["date"] for r in recs)
    return {
        "n": n, "cnt": cnt, "rate": rate, "dims": dims, "dims_sorted": dims_sorted,
        "top_dim": top_dim, "top_causes": top_causes, "projects": projects, "depts": depts,
        "first": dates[0], "last": dates[-1],
        "recur_groups": groups,
        "recur_rows": sum(g["count"] for g in groups),
        "overdue": cnt["overdue"],
        "why_rows": sum(1 for r in recs if r["why_depth"]),
        "why_depth": round(sum(r["why_depth"] for r in recs) / n, 1) if n else 0,
    }


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


VERDICT_FILL = {"closed": "E2EFDA", "unverified": "FFF2CC", "overdue": "FCE4E4",
                "open": "F2F2F2", "nomeasure": "FCE4E4", "cancel": "EDEDED"}


def write_xlsx(out, recs, sm, groups, meta, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # --- 总览 ---
    ws = wb.active
    ws.title = "总览"
    title(ws, "持续改进台账·总览", 8)
    ws["A2"] = f"数据来源：{meta['src']}　期间：{sm['first']:%Y-%m-%d} ~ {sm['last']:%Y-%m-%d}" \
               f"　统计基准日：{today:%Y-%m-%d}"
    ws["A2"].font = Font(size=9, color="666666")
    ws.merge_cells("A2:H2")

    block = [
        ("问题数", sm["n"], "按表里能认出日期的行算，日期认不出的不进统计"),
        ("涉及项目", len(sm["projects"]), "按「项目」列去重"),
        ("涉及部门", len(sm["depts"]), "按「责任部门」列去重"),
        ("最大短板", DIM_LABEL[sm["top_dim"]] if sm["top_dim"] else "—", "鱼骨六维里问题最多的那一维"),
        ("闭环率", f"{sm['rate'] * 100:.1f}%",
         f"已闭环 {sm['cnt']['closed']} / {sm['n'] - sm['cnt']['cancel']}（扣掉已取消）"),
        ("未验证", sm["cnt"]["unverified"], "状态写已完成，但没有验证结论"),
        ("未闭环", sm["cnt"]["open"] + sm["cnt"]["overdue"] + sm["cnt"]["nomeasure"],
         f"其中逾期 {sm['cnt']['overdue']} 条、无措施 {sm['cnt']['nomeasure']} 条"),
        ("复发", f"{len(groups)} 组 / {sm['recur_rows']} 条", "同项目 + 同原因类别出现 2 次及以上"),
    ]
    r = 4
    for k, v, note in block:
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, v)
        ws.cell(r, 3, note).font = Font(size=9, color="666666")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        r += 1

    r += 1
    ws.cell(r, 1, "问题明细").font = Font(bold=True, size=12)
    r += 1
    head = ["序号", "日期", "项目", "问题描述", "发现环节", "影响", "责任部门", "原因类别", "鱼骨维度",
            "措施", "责任人", "期限", "状态", "验证结论", "闭环判定", "逾期天数", "复发"]
    widths = [6, 12, 14, 30, 12, 20, 12, 16, 12, 26, 10, 12, 10, 18, 15, 8, 6]
    sheet_head(ws, head, widths, r)
    for i, rec in enumerate(sorted(recs, key=lambda x: (x["date"], x["row"])), 1):
        rr = r + i
        over = (today - rec["due"]).days if rec["due"] and rec["verdict"][1] == "overdue" else ""
        vals = [i, rec["date"], rec["proj"], rec["desc"], rec["stage"], rec["impact"],
                rec["dept"], rec["cause"], DIM_LABEL[rec["dim"]], rec["action"], rec["owner"],
                rec["due"] or rec["raw_due"], rec["raw_status"], rec["verify"],
                rec["verdict"][0], over, "复发" if rec["recur"] else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(rr, j, v)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=j in (4, 6, 10, 14, 15))
            if j == 2 or j == 12:
                c.number_format = "yyyy-mm-dd"
        ws.cell(rr, 15).fill = PatternFill("solid", fgColor=VERDICT_FILL[rec["verdict"][1]])
        if rec["recur"]:
            ws.cell(rr, 17).font = Font(bold=True, color="C00000")
    ws.freeze_panes = ws.cell(r + 1, 3).coordinate

    # --- 鱼骨 ---
    ws = wb.create_sheet("鱼骨")
    title(ws, "鱼骨六维：原因分布", 6)
    ws["A2"] = "按「原因类别」里的关键词自动归到 人/机/料/法/环/测；归不上的放「未归类」，补关键词就行。"
    ws["A2"].font = Font(size=9, color="666666")
    ws.merge_cells("A2:F2")
    head = ["鱼骨维度", "问题数", "占比", "是否最大短板", "Top 原因类别", "典型问题 / 对策方向"]
    widths = [14, 8, 8, 12, 26, 58]
    sheet_head(ws, head, widths, 4)
    rr = 5
    for dim, c in sm["dims_sorted"]:
        cause_top = [(k[0], len(v)) for k, v in sm["top_causes"] if k[1] == dim]
        cause_top.sort(key=lambda x: -x[1])
        typical = next((x["desc"] for x in recs if x["dim"] == dim), "")
        vals = [DIM_LABEL[dim], c, c / sm["n"], "★ 最大短板" if dim == sm["top_dim"] else "",
                (cause_top[0][0] + f"（{cause_top[0][1]}）") if cause_top else "",
                (typical[:60] + "｜" if typical else "") + DIM_ADVICE.get(dim, "先把原因类别写成一个能归类的词")]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(rr, j, v)
            cc.border = border
            cc.alignment = Alignment(vertical="top", wrap_text=j in (5, 6))
            if j == 3:
                cc.number_format = "0.0%"
        if dim == sm["top_dim"]:
            for j in range(1, 7):
                ws.cell(rr, j).fill = PatternFill("solid", fgColor="FFF2CC")
        rr += 1

    rr += 2
    ws.cell(rr, 1, "原因类别明细").font = Font(bold=True, size=12)
    rr += 1
    sheet_head(ws, ["原因类别", "鱼骨维度", "次数", "涉及项目", "措施已闭环", "涉及序号"], [26, 14, 8, 30, 12, 14], rr)
    rr += 1
    per = {}
    for rec in recs:
        per.setdefault((rec["cause"] or "（未填原因类别）", rec["dim"]), []).append(rec)
    for (cname, dim), rs in sorted(per.items(), key=lambda kv: (-len(kv[1]), kv[0][0])):
        closed = sum(1 for x in rs if x["verdict"][1] == "closed")
        vals = [cname, DIM_LABEL[dim], len(rs),
                "、".join(sorted({x["proj"] for x in rs if x["proj"]})[:4]),
                f"{closed}/{len(rs)}",
                "、".join(str(x["seq"]) for x in sorted(rs, key=lambda y: y["date"])[:8])]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(rr, j, v)
            cc.border = border
            cc.alignment = Alignment(vertical="top", wrap_text=j == 4)
        rr += 1

    rr += 2
    ws.cell(rr, 1, "5Why 追问（Top 5 原因类别）").font = Font(bold=True, size=12)
    rr += 1
    sheet_head(ws, ["原因类别", "鱼骨维度", "已填层数", "追问链（表里有 why1–why5 就用表里的）"], [26, 14, 10, 90], rr)
    rr += 1
    for (cname, dim), rs in sm["top_causes"]:
        rec0 = max(rs, key=lambda x: x["why_depth"])
        depth = rec0["why_depth"]
        if depth:
            text = " → ".join(f"why{i}：{w}" for i, w in enumerate(rec0["whys"], 1) if w)
            if depth < 5:
                text += f"　｜下一问：{WHY5.get(dim, WHY5[''])[depth - 1]}"
        else:
            text = " → ".join(f"why{i}：{q}" for i, q in enumerate(WHY5.get(dim, WHY5[""]), 1))
        vals = [cname, DIM_LABEL[dim], f"{depth}/5" if depth else "模板", text]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(rr, j, v)
            cc.border = border
            cc.alignment = Alignment(vertical="top", wrap_text=j in (1, 4))
        ws.row_dimensions[rr].height = min(120, 15 * max(2, (dw(text) + 88) // 90))
        rr += 1
    ws.freeze_panes = "A5"

    # --- 闭环 ---
    ws = wb.create_sheet("闭环")
    title(ws, "措施闭环台账", 10)
    ws["A2"] = ("判定规则：有措施但没有责任人/期限 = 未闭环；期限已过且状态不是已完成 = 逾期；"
                "状态已完成但没有验证结论 = 未验证。")
    ws["A2"].font = Font(size=9, color="666666")
    ws.merge_cells("A2:J2")
    head = ["序号", "项目", "问题描述", "措施", "责任人", "期限", "状态", "验证结论", "闭环判定", "问题与建议"]
    widths = [6, 14, 30, 28, 10, 12, 10, 20, 15, 44]
    sheet_head(ws, head, widths, 4)
    order = {"overdue": 0, "nomeasure": 1, "open": 2, "unverified": 3, "closed": 4, "cancel": 5}
    rows_sorted = sorted(recs, key=lambda x: (order[x["verdict"][1]],
                                              x["due"] or date.max, x["date"]))
    for i, rec in enumerate(rows_sorted, 1):
        rr = 4 + i
        vals = [rec["seq"], rec["proj"], rec["desc"], rec["action"], rec["owner"],
                rec["due"] or rec["raw_due"], rec["raw_status"], rec["verify"],
                rec["verdict"][0], rec["verdict"][2]]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(rr, j, v)
            cc.border = border
            cc.alignment = Alignment(vertical="top", wrap_text=j in (3, 4, 8, 10))
            if j == 6:
                cc.number_format = "yyyy-mm-dd"
        ws.cell(rr, 9).fill = PatternFill("solid", fgColor=VERDICT_FILL[rec["verdict"][1]])
    ws.freeze_panes = "A5"

    # --- 复发 ---
    ws = wb.create_sheet("复发")
    title(ws, "复发清单：同项目 + 同原因类别 ≥2 次", 7)
    ws["A2"] = "复发说明前面那次措施没管住根子，不是再培训一遍能解决的；按「升级建议」改流程或加检查点。"
    ws["A2"].font = Font(size=9, color="666666")
    ws.merge_cells("A2:G2")
    head = ["项目", "原因类别", "鱼骨维度", "次数", "涉及日期", "最近一次", "升级建议"]
    widths = [18, 26, 14, 8, 30, 12, 60]
    sheet_head(ws, head, widths, 4)
    if groups:
        for i, g in enumerate(groups, 1):
            rr = 4 + i
            vals = [g["proj"], g["cause"], DIM_LABEL[g["dim"]], g["count"],
                    "、".join(d.strftime("%Y-%m-%d") for d in [x["date"] for x in g["records"]]),
                    g["last"], g["advice"]]
            for j, v in enumerate(vals, 1):
                cc = ws.cell(rr, j, v)
                cc.border = border
                cc.alignment = Alignment(vertical="top", wrap_text=j in (5, 7))
                if j == 6:
                    cc.number_format = "yyyy-mm-dd"
            if g["count"] >= 3:
                ws.cell(rr, 4).font = Font(bold=True, color="C00000")
    else:
        ws.cell(5, 1, "本期没有复发（同项目 + 同原因类别都只出现过 1 次）。")
        ws.merge_cells("A5:G5")
    ws.freeze_panes = "A5"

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

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def bullet(self, text):
        q = self.p("· " + text, after=2)
        q.paragraph_format.left_indent = q.paragraph_format.left_indent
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


def next_steps(sm, recs, groups, today):
    out = []
    if sm["top_dim"]:
        c = sm["dims"][sm["top_dim"]]
        out.append(f"本期主攻「{DIM_LABEL[sm['top_dim']]}」：{c} 条问题占 {c / sm['n'] * 100:.0f}%，"
                   f"按这一维的常见对策改：{DIM_ADVICE.get(sm['top_dim'], '')}")
    if sm["overdue"]:
        worst = max((today - r["due"]).days for r in recs if r["verdict"][1] == "overdue")
        out.append(f"{sm['overdue']} 条措施已逾期（最长 {worst} 天）：本周逐条确认新期限和卡在哪一步，"
                   f"做不完的写清原因并升级给上级，不要只改个日期。")
    no_owner = sum(1 for r in recs if r["action"] and not r["owner"])
    if no_owner:
        out.append(f"{no_owner} 条措施没有责任人：一周内认领到人，写进台账；没人认领就说明这件事还不够重要，"
                   f"那就明确不做，别挂在表里当闭环。")
    if sm["cnt"]["unverified"]:
        out.append(f"{sm['cnt']['unverified']} 条措施写已完成但没有验证结论：补验证——谁验、看哪个指标、"
                   f"观察多久、达到什么算通过，验证通过后再改成闭环。")
    for g in groups[:3]:
        out.append(f"复发：{g['proj']} / {g['cause']} 出现 {g['count']} 次——{g['advice']}")
    if sm["why_rows"] < sm["n"]:
        out.append(f"{sm['n'] - sm['why_rows']} 条问题没做 5Why：至少对最大短板里的 Top 3 条往下追到"
                   f"「制度里缺哪一条」，追到人能改的那一层为止。")
    out.append("下次复盘先看三个数：复发组数、闭环率、逾期条数；这三个不降，说明改的还是表面。")
    return out[:8]


def report_docx(out, recs, sm, groups, meta, today):
    d = Doc()
    d.p("持续改进复盘报告", 18, "黑体", True, center=True, after=2)
    d.p(f"期间：{sm['first']:%Y-%m-%d} 至 {sm['last']:%Y-%m-%d}　｜　项目：{len(sm['projects'])} 个"
        f"　｜　生成：{today:%Y-%m-%d}", 9, center=True, color=(120, 120, 120), after=10)

    d.h("一、本期概况")
    d.table(["项目", "内容"], [
        ["问题数", f"{sm['n']} 条（涉及 {len(sm['projects'])} 个项目、{len(sm['depts'])} 个责任部门）"],
        ["最大短板", f"{DIM_LABEL[sm['top_dim']]}，{sm['dims'][sm['top_dim']]} 条，"
                    f"占 {sm['dims'][sm['top_dim']] / sm['n'] * 100:.0f}%" if sm["top_dim"] else "—"],
        ["闭环率", f"{sm['rate'] * 100:.1f}%（已闭环 {sm['cnt']['closed']} 条；未验证 "
                  f"{sm['cnt']['unverified']} 条；未闭环 {sm['cnt']['open'] + sm['cnt']['overdue'] + sm['cnt']['nomeasure']} 条）"],
        ["逾期", f"{sm['cnt']['overdue']} 条措施过了期限还没完成"],
        ["复发", f"{len(groups)} 组、{sm['recur_rows']} 条问题属于同项目同原因的重复发生"],
        ["5Why", f"{sm['why_rows']} 条做了 5Why，平均深度 {sm['why_depth']} 层"
                if sm["why_rows"] else "本期表里没有 why1–why5 列，按原因类别给了追问句"],
    ], [4.2, 11.4])

    d.h("二、Top 原因")
    rows = []
    for i, ((cname, dim), rs) in enumerate(sm["top_causes"], 1):
        rows.append([str(i), DIM_LABEL[dim], cname, str(len(rs)), f"{len(rs) / sm['n'] * 100:.0f}%",
                     rs[0]["desc"][:26]])
    d.table(["#", "鱼骨维度", "原因类别", "次数", "占比", "典型问题"], rows,
            [1.0, 3.2, 4.4, 1.4, 1.6, 4.0])
    d.hint("「典型问题」只是一条代表，完整清单见《改进台账.xlsx》的「鱼骨」页。")

    d.h("三、鱼骨六维分布")
    rows = []
    for dim, c in sm["dims_sorted"]:
        rows.append([DIM_LABEL[dim], str(c), f"{c / sm['n'] * 100:.1f}%",
                     "★" if dim == sm["top_dim"] else "", DIM_ADVICE.get(dim, "")])
    d.table(["维度", "问题数", "占比", "短板", "对策方向"], rows, [3.0, 1.8, 1.6, 1.2, 8.0])
    d.p("六维里问题最多的那一维就是本期短板；只看单条问题容易抓错方向，先看分布。", 10)

    d.h("四、措施闭环")
    cnt = sm["cnt"]
    d.table(["判定", "条数", "说明"], [
        ["已闭环", str(cnt["closed"]), "有措施、有责任人、有期限，状态已完成，且写了验证结论"],
        ["未验证", str(cnt["unverified"]), "状态写已完成但没有验证结论，不能算闭环"],
        ["未闭环·逾期", str(cnt["overdue"]), "期限已过还没完成，最该盯的一类"],
        ["未闭环·其他", str(cnt["open"] + cnt["nomeasure"]), "缺责任人、缺期限、没措施或还没到期"],
        ["已取消", str(cnt["cancel"]), "明确不做了，不计入闭环率"],
    ], [4.0, 2.0, 9.6])
    open_rows = [r for r in recs if r["verdict"][1] in ("overdue", "nomeasure")]
    open_rows.sort(key=lambda x: (x["due"] or date.max))
    if open_rows:
        d.p("最该先处理的措施（逾期或无措施，前 10 条）：", 10, bold=True)
        d.table(["项目", "措施", "责任人", "期限", "判定"],
                [[r["proj"] or "—", (r["action"] or "（没写措施）")[:30],
                  r["owner"] or "（空）", r["due"].strftime("%Y-%m-%d") if r["due"] else "（空）",
                  r["verdict"][0]] for r in open_rows[:10]],
                [2.8, 5.8, 1.8, 2.2, 3.0])

    d.h("五、复发清单")
    if groups:
        d.table(["项目", "原因类别", "维度", "次数", "最近一次", "升级建议"],
                [[g["proj"], g["cause"], g["dim"], str(g["count"]), g["last"].strftime("%Y-%m-%d"),
                  g["advice"]] for g in groups[:10]],
                [2.6, 3.6, 1.2, 1.2, 2.0, 5.0])
        d.p("同项目同原因出现两次以上，说明前面那次措施没管住根子；第三次起要按升级处理，"
            "改流程或改设计，不要再写「加强培训」。", 10)
    else:
        d.p("本期没有复发：同项目同原因都只出现过一次。")

    d.h("六、5Why 追问")
    d.p("选 Top 3 原因类别，按下面的追问往下填；每一层都写事实（谁、什么时候、看到什么），"
        "追到「制度里缺哪一条」再停。", 10)
    for cname, dim, rs in [(k[0], k[1], v) for k, v in sm["top_causes"][:3]]:
        rec0 = max(rs, key=lambda x: x["why_depth"])
        d.p(f"◆ {DIM_LABEL[dim]}｜{cname}（{len(rs)} 条，如：{rec0['proj'] or '未填项目'} - {rec0['desc'][:24]}）",
            10.5, "黑体", True, before=6, after=2)
        if rec0["why_depth"]:
            for i, w in enumerate(rec0["whys"], 1):
                if w:
                    d.p(f"  why{i}：{w}", 10, after=1)
            if rec0["why_depth"] < 5:
                q = WHY5.get(dim, WHY5[""])[rec0["why_depth"] - 1]
                d.p(f"  下一问（why{rec0['why_depth'] + 1}）：{q}", 10, color=(0, 96, 172), after=1)
        else:
            for i, q in enumerate(WHY5.get(dim, WHY5[""]), 1):
                d.p(f"  why{i}：{q}", 10, color=(60, 60, 60), after=1)

    d.h("七、下步措施")
    for s in next_steps(sm, recs, groups, today):
        d.bullet(s)

    d.h("八、口径和没算的")
    notes = [
        "鱼骨维度是按「原因类别」里的关键词自动归的，写「设备点检不到位」归到机、写「培训不足」归到人；"
        "归不上会进「未归类」，把原因类别改成能归类的词再跑一次。",
        "闭环只按表里的责任人、期限、状态、验证结论判，台账没写不等于没做，但会按未闭环算。",
        "复发按「同项目 + 同原因类别」判，项目或类别写法不统一（A线 / A 线）会被当成两组，建议一次写死。",
        "没有算损失金额、没有做趋势对比；要汇报 PPT 把这份报告交给展示类技能。",
    ]
    for t in notes:
        d.bullet(t)
    d.p("口径以公司质量/生产管理要求为准。", 9, color=(120, 120, 120), before=8)
    d.save(out)


# ---------- .ics ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n").replace("\r", ""))


def fold_line(line):
    data = line.encode("utf-8")
    parts, first = [], True
    while data:
        limit = 75 if first else 74
        cut = min(len(data), limit)
        while 0 < cut < len(data) and (data[cut] & 0xC0) == 0x80:
            cut -= 1
        parts.append((b"" if first else b" ") + data[:cut])
        data = data[cut:]
        first = False
    return b"\r\n".join(parts or [b""])


def build_events(recs, today):
    ev = []
    for r in recs:
        kind = r["verdict"][1]
        if kind not in ("open", "overdue", "nomeasure") or not r["due"]:
            continue
        late = (today - r["due"]).days
        if late > 0:
            when, head = today, f"【已逾期 {late} 天】{r['proj'] or '未填项目'}"
        else:
            when, head = r["due"], f"【措施到期】{r['proj'] or '未填项目'}"
        desc = [f"问题：{r['desc']}", f"措施：{r['action'] or '（没写措施，先补措施）'}",
                f"责任人：{r['owner'] or '（未填）'}", f"计划完成：{r['due']:%Y-%m-%d}",
                f"原状态：{r['raw_status'] or '（未填）'}", f"判定：{r['verdict'][0]}"]
        ev.append({"start": when, "proj": r["proj"], "row": r["row"], "due": r["due"],
                   "summary": head, "desc": "\n".join(desc), "kind": kind})
    ev.sort(key=lambda e: (e["start"], e["summary"]))
    return ev


def write_ics(out, events, today):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit//lessons//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:改进措施到期提醒",
             f"X-WR-TIMEZONE:{TZID}",
             "BEGIN:VTIMEZONE", f"TZID:{TZID}", "BEGIN:STANDARD", "DTSTART:19700101T000000",
             "TZOFFSETFROM:+0800", "TZOFFSETTO:+0800", "TZNAME:CST", "END:STANDARD",
             "END:VTIMEZONE"]
    for e in events:
        uid = hashlib.sha1(f"{e['proj']}|{e['row']}|{e['due']}".encode("utf-8")).hexdigest()[:20]
        lines += ["BEGIN:VEVENT",
                  f"UID:{uid}@{UID_DOMAIN}",
                  f"DTSTAMP:{now}",
                  f"DTSTART;TZID={TZID}:{e['start']:%Y%m%d}T090000",
                  f"DTEND;TZID={TZID}:{e['start']:%Y%m%d}T093000",
                  "SUMMARY:" + ics_esc(e["summary"]),
                  "DESCRIPTION:" + ics_esc(e["desc"]),
                  "CATEGORIES:" + ics_esc("改进措施"),
                  "TRANSP:OPAQUE"]
        if e["kind"] != "overdue":
            for trig, text in (("-P3D", "措施还有 3 天到期"), ("-P1D", "措施明天到期")):
                lines += ["BEGIN:VALARM", "ACTION:DISPLAY", f"TRIGGER:{trig}",
                          "DESCRIPTION:" + ics_esc(f"{text}：{e['summary']}"), "END:VALARM"]
        else:
            lines += ["BEGIN:VALARM", "ACTION:DISPLAY", "TRIGGER:-PT2H",
                      "DESCRIPTION:" + ics_esc(f"逾期措施今天要处理：{e['summary']}"), "END:VALARM"]
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    Path(out).write_bytes(b"\r\n".join(fold_line(x) for x in lines) + b"\r\n")


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    return f, rows, sheet, hrow, cols


def cmd_analyze(a):
    today = parse_date(a.as_of) or date.today()
    f, rows, sheet, hrow, cols = load(a)
    recs, skipped, blank_date = parse_records(rows, hrow, cols, today)
    if not recs:
        raise hk.UserError(f"{f.name} 里没有可用的记录（表头在第 {hrow + 1} 行，数据行全是空的，"
                           f"或者日期全都认不出）。一行写一个问题和它的措施，至少要有日期和问题描述。")
    for i, r in enumerate(sorted(recs, key=lambda x: (x["date"], x["row"])), 1):
        r["seq"] = i
        r["verdict"] = verdict(r, today)
    groups = recurrence(recs)
    hot = {(g["proj"], norm(g["cause"])) for g in groups}
    for r in recs:
        r["recur"] = (r["proj"] or "（未填项目）", norm(r["cause"] or f"{DIM_LABEL[r['dim']]}（未填类别）")) in hot
    sm = summarize(recs, groups, today)

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(recs) + len(skipped) + len(blank_date)} 行）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_CN if k in cols))
    print(f"期间：{sm['first']:%Y-%m-%d} 至 {sm['last']:%Y-%m-%d}，{sm['n']} 条，"
          f"{len(sm['projects'])} 个项目、{len(sm['depts'])} 个部门")
    if skipped:
        print(f"跳过：{len(skipped)} 行日期认不出（第 " +
              "、".join(str(x[0]) for x in skipped[:5]) + " 行，如「" + skipped[0][1][:12] + "」）")
    if blank_date:
        print(f"跳过：{len(blank_date)} 行没写日期（第 " + "、".join(str(x) for x in blank_date[:5]) + " 行）")
    if "verify" not in cols:
        print("注意：表里没有「验证结论」列，已完成的措施都会按「未验证」算；加一列写上验证结果就能闭环。")
    if not any("why" in k for k in cols):
        print("注意：表里没有 why1–why5 列，5Why 会按原因类别给追问句；做了 5Why 就加这几列填上。")

    print("\n== 鱼骨六维 ==")
    print_table(["维度", "问题数", "占比", "说明"],
                [[DIM_LABEL[d], c, fmt_pct(c / sm["n"]), "★ 最大短板" if d == sm["top_dim"] else ""]
                 for d, c in sm["dims_sorted"]])
    if sm["top_dim"]:
        c = sm["dims"][sm["top_dim"]]
        print(f"\n最大短板：{DIM_LABEL[sm['top_dim']]}，{c} 条（{c / sm['n'] * 100:.0f}%）→ "
              f"{clip(DIM_ADVICE.get(sm['top_dim'], ''), 46)}")

    print("\n== 措施闭环 ==")
    print(f"闭环率 {sm['rate'] * 100:.1f}%：已闭环 {sm['cnt']['closed']}，未验证 {sm['cnt']['unverified']}，"
          f"未闭环 {sm['cnt']['open'] + sm['cnt']['overdue'] + sm['cnt']['nomeasure']}"
          f"（逾期 {sm['cnt']['overdue']}、无措施 {sm['cnt']['nomeasure']}），已取消 {sm['cnt']['cancel']}")
    todo = [r for r in recs if r["verdict"][1] in ("overdue", "nomeasure")]
    todo.sort(key=lambda x: x["due"] or date.max)
    for r in todo[:6]:
        print(f"  ✘ 第 {r['row']} 行 {r['proj'] or '—'}：{r['desc'][:22]}｜{r['verdict'][0]}")
    if len(todo) > 6:
        print(f"  …另有 {len(todo) - 6} 条，完整清单见台账「闭环」页")

    print("\n== 复发 ==")
    if groups:
        for g in groups[:8]:
            print(f"  ⚠ {g['proj']} / {g['cause']}：{g['count']} 次（{g['first']:%m-%d} 起，最近 {g['last']:%m-%d}）")
            print(f"    升级建议：{clip(g['advice'], 80)}")
        if len(groups) > 8:
            print(f"  …另有 {len(groups) - 8} 组")
    else:
        print("  本期没有复发。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "改进台账.xlsx")
    docx_out = hk.new_path(outdir / "复盘报告.docx")
    ics_out = hk.new_path(outdir / "到期提醒.ics")
    meta = {"src": f"{f.name}（sheet：{sheet}）"}
    write_xlsx(xlsx_out, recs, sm, groups, meta, today)
    report_docx(docx_out, recs, sm, groups, meta, today)
    events = build_events(recs, today)
    write_ics(ics_out, events, today)

    print("\n已出：")
    print(f"  {xlsx_out}（总览、鱼骨、闭环、复发）")
    print(f"  {docx_out}（概况、Top 原因、鱼骨、闭环、复发、5Why、下步措施）")
    print(f"  {ics_out}（{len(events)} 条未闭环措施的期限提醒，可直接导入日历）")
    print("\n下一步：先补「未验证」的验证结论，再认领没有责任人的措施；复发的那几组按升级建议改流程。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, rows, sheet, hrow, cols = load(a)
    headers = rows[hrow]
    today = date.today()
    recs, skipped, blank_date = parse_records(rows, hrow, cols, today)
    data_rows = [i for i in range(hrow + 1, len(rows)) if any(sval(c) for c in rows[i])]
    if not data_rows:
        raise hk.UserError(f"{f.name} 是空表：表头在第 {hrow + 1} 行，下面一条数据都没有。"
                           f"一行写一个问题和它的措施；没有表可以先跑 sample 造一份示例。")

    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(data_rows)} 行）")
    print("认出的列：" + ("　".join(
        (f"{FIELD_CN[k]}={headers[cols[k]]}" if FIELD_CN[k] != k else str(headers[cols[k]]))
        for k in FIELD_CN if k in cols) or "一列都没认出来"))
    print()
    issues = []

    need = {
        "desc": ("✘", "没认出「问题描述」列", "加一列「问题描述」，一行写一个现象，写清时间、地点、批次、数量。"),
        "date": ("✘", "没认出「日期」列", "加一列「日期」，写 2025-11-03 或 2025年11月3日；没有日期分不出本期、排不了先后。"),
        "cause": ("✘", "没认出「原因类别」列", "加一列「原因类别」，写成能归类的词，如「设备点检不到位」「培训不足」；"
                                             "没有它就没法做鱼骨和复发检测。"),
        "action": ("✘", "没认出「措施」列", "加一列「措施」，写具体的动作（改什么、加什么检查点），别写「加强管理」。"),
        "status": ("✘", "没认出「状态」列", "加一列「状态」，填 未开始/进行中/已完成/已取消，闭环判定要用。"),
        "proj": ("⚠", "没认出「项目」列", "加一列「项目」，复发按「同项目 + 同原因」判，没有项目就判不了。"),
        "dept": ("⚠", "没认出「责任部门」列", "加一列「责任部门」，复盘时按部门分派整改任务。"),
        "owner": ("⚠", "没认出「责任人」列", "加一列「责任人」，写具体的人（不写部门），没人的措施等于不会做。"),
        "due": ("⚠", "没认出「期限」列", "加一列「期限」，写具体日期；没期限就排不了到期提醒。"),
        "stage": ("·", "没认出「发现环节」列", "可选：加一列「发现环节」（进料/制程/出货/客诉/巡检），能看出哪道关口漏了。"),
        "impact": ("·", "没认出「影响」列", "可选：加一列「影响」，写损失或后果，用来排优先级。"),
    }
    for role, (lv, why, fix) in need.items():
        if role not in cols:
            issues.append((lv, why, fix))
    if "verify" not in cols:
        issues.append(("·", "没有「验证结论」列",
                       "建议加一列「验证结论」：状态写成已完成但没写验证结果的，会被判成「未验证」，不算闭环。"))
    if not any(f"why{k}" in cols for k in range(1, 6)):
        issues.append(("·", "没有 why1–why5 列",
                       "可选：想认真做 5Why 就加 why1…why5 五列，一行一层往下追；不加会按原因类别给追问句。"))

    # 日期
    if skipped:
        issues.append(("✘", f"{len(skipped)} 行日期认不出（第 "
                             f"{'、'.join(str(x[0]) for x in skipped[:5])}{' 等' if len(skipped) > 5 else ''} 行，"
                             f"如「{skipped[0][1][:12]}」）",
                       "统一成 2025-11-03 或 2025年11月3日，Excel 里设成日期格式也行；"
                       "「11月中旬」「上周」这种认不出，这几行不会进分析。"))
    if blank_date:
        issues.append(("✘", f"{len(blank_date)} 行没写日期（第 "
                             f"{'、'.join(str(x) for x in blank_date[:5])} 行）",
                       "补上发生或发现的日期；实在记不清就写登记日期，并在影响里注明。"))

    # 状态
    bad_status = {}
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        raw = sval(cell(r, cols.get("status")))
        if not raw:
            bad_status.setdefault("（空）", []).append(i + 1)
            continue
        kind, unknown = norm_status(raw)
        if unknown:
            bad_status.setdefault(raw, []).append(i + 1)
    if bad_status:
        show = "；".join(f"「{k}」{len(v)} 行（第 {'、'.join(str(x) for x in v[:3])} 行）"
                         for k, v in list(bad_status.items())[:6])
        issues.append(("✘", f"状态写得不认识：{show}",
                       "状态只填这四类：未开始 / 进行中 / 已完成 / 已取消。"
                       "「搞定了」「OK」「差不多了」这种认不出，会被按未完成算，闭环率就低了。"))

    # 责任人 / 期限
    no_owner = [r["row"] for r in recs if not r["owner"]]
    if no_owner:
        issues.append(("⚠", f"{len(no_owner)} 行没写责任人（第 "
                             f"{'、'.join(str(x) for x in no_owner[:5])}{' 等' if len(no_owner) > 5 else ''} 行）",
                       "写具体的人名，不要写部门；没人的措施会被判「未闭环」，也进不了复盘任务分派。"))
    no_action = [r["row"] for r in recs if not r["action"]]
    if no_action:
        issues.append(("✘", f"{len(no_action)} 行没写措施（第 "
                             f"{'、'.join(str(x) for x in no_action[:5])}{' 等' if len(no_action) > 5 else ''} 行）",
                       "补一条能落地的动作：改哪个文件、加哪个检查点、谁做、什么时候完；"
                       "只写「加强培训」「注意一下」等于没措施。"))
    no_due = [r["row"] for r in recs if not r["due"]]
    if no_due:
        issues.append(("⚠", f"{len(no_due)} 行没写期限或期限认不出（第 "
                             f"{'、'.join(str(x) for x in no_due[:5])}{' 等' if len(no_due) > 5 else ''} 行）",
                       "写具体日期（2025-12-31）；写「尽快」「年底前」的也认不出，会被判未闭环、进不了到期提醒。"))
    late = [r for r in recs if r["due"] and r["due"] < r["date"]]
    if late:
        issues.append(("⚠", f"{len(late)} 行期限早于发生日期（第 "
                             f"{'、'.join(str(x['row']) for x in late[:4])} 行）",
                       "核对是不是把年份写错了，或者问题登记得太晚；期限早于问题日期不合逻辑。"))
    no_desc = [r["row"] for r in recs if not r["desc"]]
    if no_desc:
        issues.append(("✘", f"{len(no_desc)} 行没写问题描述（第 "
                             f"{'、'.join(str(x) for x in no_desc[:5])} 行）",
                       "一行写一个现象：什么时间、哪条线、哪批料、出了什么、多少数量；"
                       "没有描述就分不清是哪个问题，复盘时会漏。"))
    no_proj = [r["row"] for r in recs if not r["proj"]]
    if no_proj:
        issues.append(("⚠", f"{len(no_proj)} 行没写项目（第 {'、'.join(str(x) for x in no_proj[:5])} 行）",
                       "补上项目/产线，复发是按「同项目 + 同原因」判的，空着会归到「（未填项目）」里。"))
    no_cause = [r["row"] for r in recs if not r["cause"]]
    if no_cause:
        issues.append(("⚠", f"{len(no_cause)} 行没写原因类别（第 "
                             f"{'、'.join(str(x) for x in no_cause[:5])} 行）",
                       "补一个能归类的词（人员操作、设备点检、来料检验、作业标准、环境、测量）；"
                       "空着会用问题描述兜底归类，经常归不准。"))
    unclass = [r for r in recs if r["cause"] and not r["dim"]]
    if unclass:
        issues.append(("·", f"{len(unclass)} 行的原因类别归不进鱼骨六维（第 "
                             f"{'、'.join(str(x['row']) for x in unclass[:4])} 行，如「{unclass[0]['cause'][:14]}」）",
                       "在原因类别里带上维度关键词：人（培训/操作/排班）、机（设备/工装/保养）、"
                       "料（来料/物料/供应商）、法（流程/标准/参数）、环（温湿度/粉尘/场地）、测（检验/校准/判定）。"))

    # 验证结论
    unverified = [r["row"] for r in recs if r["st_kind"] == "done" and not r["verify"]]
    if unverified and "verify" in cols:
        issues.append(("⚠", f"{len(unverified)} 行状态是已完成但没有验证结论（第 "
                             f"{'、'.join(str(x) for x in unverified[:5])}{' 等' if len(unverified) > 5 else ''} 行）",
                       "补上怎么验证的：看哪个指标、观察多久、达到什么算通过（如「3 个月无复发」）。"))

    # 完全重复行
    seen, dups = {}, []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        key = tuple(sval(c) for c in r)
        if not any(key):
            continue
        if key in seen:
            dups.append((seen[key] + 1, i + 1))
        else:
            seen[key] = i
    if dups:
        issues.append(("⚠", f"{len(dups)} 行和前面的完全一样（第 " +
                             "、".join(f"{a} 和 {b}" for a, b in dups[:4]) + " 行）",
                       "多半是复制粘贴或导入了两遍：删掉多余的，否则问题数和复发次数都会算多。"))

    # 月度分布
    months = {}
    for r in recs:
        k = f"{r['date']:%Y-%m}"
        months[k] = months.get(k, 0) + 1
    if months:
        print("按月份：" + "　".join(f"{k} {v} 条" for k, v in sorted(months.items())) + "\n")

    for lv, t, fix in issues:
        print(f"{lv} {t}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 analyze。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须改，⚠ 和 · 是建议。改完再跑：analyze {f.name}")
    return 0


# ---------- 示例 ----------

SAMPLE = [
    (-170, "A线灌装", "灌装机出口倒瓶，停线 25 分钟", "制程巡检", "停线 25 分钟，损失约 800 瓶",
     "生产部", "设备点检不到位", "增加开班点检项并留记录", "王建国", -120, "已完成", "连续 2 个月无倒瓶"),
    (-150, "A线灌装", "同位置再次倒瓶，停线 40 分钟", "制程巡检", "停线 40 分钟",
     "生产部", "设备点检不到位", "更换出口星轮并调整护栏", "王建国", -100, "已完成", ""),
    (-96, "A线灌装", "倒瓶第三次，瓶身有划痕", "客户投诉", "客户退货 120 箱",
     "生产部", "设备点检不到位", "改为每班点检并纳入交接班签字", "李海涛", 12, "进行中", ""),
    (-160, "B仓配送", "配送单地址错发到隔壁园区", "出货复核", "多跑 30 公里，客户投诉",
     "仓储部", "出库复核缺失", "出库前双人核对地址", "张敏", -130, "已完成", "抽查 50 单无错发"),
    (-110, "B仓配送", "同一客户再次错发", "客户投诉", "补发运费 260 元",
     "仓储部", "出库复核缺失", "系统地址二次校验", "张敏", 8, "进行中", ""),
    (-140, "C车间注塑", "产品缩水，尺寸超差 0.3mm", "进料检验", "报废 1,200 件",
     "品质部", "来料检验漏检", "加严来料抽检比例", "陈晓峰", -90, "已完成", ""),
    (-86, "C车间注塑", "换料后再次缩水", "制程巡检", "报废 400 件",
     "品质部", "来料检验漏检", "供应商变更须提前报备", "", -14, "进行中", ""),
    (-75, "D线包装", "标签批次号打错，返工 300 箱", "出货复核", "返工 6 小时",
     "生产部", "作业标准缺失", "标签模板加批次校验位", "刘洋", -40, "已完成", "3 批抽检 0 错"),
    (-60, "D线包装", "标签版本用错（旧版模板）", "制程巡检", "返工 80 箱",
     "生产部", "版本管理混乱", "旧模板全部回收，系统只留新版", "刘洋", -3, "进行中", ""),
    (-52, "E线装配", "螺丝漏打 2 颗，客户抽检发现", "客户投诉", "客户罚款 2,000 元",
     "生产部", "人员操作不规范", "增加扭力枪计数报警", "赵磊", -20, "已完成", "计数报警上线，0 漏打"),
    (-40, "E线装配", "新员工漏装垫片", "制程巡检", "返工 150 台",
     "生产部", "培训不足", "新员工上岗前实操考核", "赵磊", 25, "进行中", ""),
    (-35, "F线喷涂", "漆面颗粒，返喷 90 件", "制程巡检", "返喷成本 1,800 元",
     "生产部", "环境粉尘超标", "喷房加装过滤并每班测尘", "孙倩", -5, "进行中", ""),
    (-30, "F线喷涂", "湿度高导致漆面发白", "制程巡检", "返喷 40 件",
     "生产部", "环境温湿度失控", "喷房加除湿机并记录温湿度", "孙倩", 30, "未开始", ""),
    (-28, "G线检测", "检测仪读数漂移，误判 12 件", "出货复核", "误判返工 + 客户抱怨",
     "品质部", "仪器校准过期", "校准计划上系统，到期自动提醒", "陈晓峰", -8, "已完成", ""),
    (-22, "G线检测", "同型号检测仪再次漂移", "制程巡检", "误判 5 件",
     "品质部", "仪器校准过期", "关键仪器双人复核读数", "", None, "进行中", ""),
    (-20, "H线总装", "工装夹具松动，装配间隙超差", "制程巡检", "返工 60 台",
     "工程部", "工装保养缺失", "夹具纳入周保养清单", "周文斌", 10, "进行中", ""),
    (-18, "H线总装", "换型后首件未确认即量产", "制程巡检", "返工 220 台",
     "生产部", "首件确认流于形式", "首件未签核设备锁定", "周文斌", 15, "进行中", ""),
    (-15, "I线焊接", "虚焊，X-Ray 抽检发现", "出货复核", "客户退货 60 台",
     "品质部", "作业参数漂移", "焊温每 2 小时点检记录", "李海涛", -2, "已完成", ""),
    (-12, "I线焊接", "同工位再次虚焊", "客户投诉", "退货 30 台",
     "品质部", "作业参数漂移", "加装焊温实时监控", "李海涛", 40, "进行中", ""),
    (-9, "J线清洗", "清洗液浓度不足，油污残留", "制程巡检", "返洗 300 件",
     "生产部", "物料配比错误", "配液双人复核并记录", "王建国", -9, "进行中", ""),
    (-7, "J线清洗", "清洗槽液位低未报警", "设备点检", "停线 1 小时",
     "设备部", "设备报警缺失", "加装低液位报警", "周文斌", 18, "未开始", ""),
    (-5, "K项目交付", "包装箱唛头与订单不一致", "出货复核", "客户拒收 1 批",
     "销售部", "订单信息传递错误", "下单模板加唛头确认栏", "张敏", 22, "进行中", ""),
    (-3, "K项目交付", "同一客户唛头再次出错", "客户投诉", "空运补货 6,000 元",
     "销售部", "订单信息传递错误", "唛头由客户书面确认后锁定", "张敏", 35, "未开始", ""),
    (-2, "L线包装", "封箱胶带偏移，外观不良", "制程巡检", "返工 50 箱",
     "生产部", "人机配合不顺", "调整封箱机导向", "刘洋", 7, "搞定", ""),
    (-1, "M线备料", "备料单数量与实物差 3 件", "进料检验", "短料停线 40 分钟",
     "仓储部", "账实不符", "备料后双人点数", "赵磊", 6, "已完成", "连续 10 单账实一致"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    today = date.today()
    wb = Workbook()
    ws = wb.active
    ws.title = "问题记录"
    ws["A1"] = "示例：问题与措施台账（数字和日期都是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "项目", "问题描述", "发现环节", "影响", "责任部门", "原因类别", "措施",
            "责任人", "期限", "状态", "验证结论"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    r = 3
    for (doff, proj, desc, stage, impact, dept, cause, action, owner, due_off, status, verify) in SAMPLE:
        ws.cell(r, 1, today + timedelta(days=doff)).number_format = "yyyy-mm-dd"
        ws.cell(r, 2, proj)
        ws.cell(r, 3, desc)
        ws.cell(r, 4, stage)
        ws.cell(r, 5, impact)
        ws.cell(r, 6, dept)
        ws.cell(r, 7, cause)
        ws.cell(r, 8, action)
        ws.cell(r, 9, owner)
        if due_off is not None:
            ws.cell(r, 10, today + timedelta(days=due_off)).number_format = "yyyy-mm-dd"
        ws.cell(r, 11, status)
        ws.cell(r, 12, verify)
        r += 1
    # 故意留一行日期认不出，试 check 能不能找出来
    ws.cell(r, 1, "上月中旬")
    ws.cell(r, 2, "N线备料")
    ws.cell(r, 3, "料架标识与实物不符")
    ws.cell(r, 4, "进料检验")
    ws.cell(r, 5, "找料多花 20 分钟")
    ws.cell(r, 6, "仓储部")
    ws.cell(r, 7, "标识管理混乱")
    ws.cell(r, 8, "料架重新标识并拍照归档")
    ws.cell(r, 9, "赵磊")
    ws.cell(r, 10, today + timedelta(days=9)).number_format = "yyyy-mm-dd"
    ws.cell(r, 11, "进行中")
    ws.cell(r, 12, "")

    for j, w in enumerate([12, 14, 30, 12, 22, 10, 16, 28, 10, 12, 10, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    xlsx = hk.new_path(outdir / "问题记录.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{len(SAMPLE) + 1} 行，日期以今天为基准排的，谁跑都对得上）")
    print("这份示例里故意留了几处问题，用来试 check 和 analyze 能不能找出来：")
    print("  · 1 行日期写成「上月中旬」，认不出，analyze 会跳过")
    print("  · 1 行状态写成「搞定」，认不出，会被按未完成算")
    print("  · 2 行有措施没责任人、1 行没期限，会被判「未闭环」")
    print("  · 3 行期限已过还没完成，会被判「逾期」")
    print("  · 4 行写已完成但没有验证结论，会被判「未验证」")
    print("  · 6 组同项目同原因类别反复出现（A线灌装点检 3 次），会被判「复发」")
    print("\n接着跑：check 问题记录.xlsx　和　analyze 问题记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读问题台账、能写改进台账")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写复盘报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ll.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="归类原因、判闭环、查复发，出台账、报告和到期提醒")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--as-of", help="按哪天判逾期和到期，写 2025-12-31（默认今天）")
    c = s.add_parser("check", help="台账体检：缺列、日期认不出、状态写错、责任人空、期限不对")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 26 行的示例问题台账")
    c.add_argument("--out-dir")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
