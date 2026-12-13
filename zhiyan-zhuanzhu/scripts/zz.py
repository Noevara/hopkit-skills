"""专注力拆解·番茄钟计划：读待办清单（txt 每行一条，或 xlsx），把大任务按「准备→做→检查→交付」
拆成 15–60 分钟能做的下一步，估时，按重要/紧急和精力排序，排一周的番茄钟计划（专注时段、休息、
缓冲），出「专注计划.xlsx」（任务、拆解步骤、番茄数、优先级、安排到哪天几点）和「专注计划.ics」
（可导入日历，番茄钟和休息都在里面）。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import json
import re
import sys
import uuid
from collections import deque
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import hk_route as hk

POMO = 25           # 一个番茄 25 分钟
SHORT_BREAK = 5
LONG_BREAK = 20
LONG_EVERY = 4      # 每 4 个番茄长歇一次
SWITCH = 5          # 换任务缓冲
WRAP = 15           # 每天收尾
FRAG_DAY = 60       # 碎片每天最多占多久
MIN_STEP, MAX_STEP = 15, 60
LONG_TASK = 60
TEXT_MAX = 40       # 一条待办超过这么多字，基本是好几件事

DISCLAIM = ("拆解和时间是按常见情况推的，不是标准答案：做下来觉得某一步还是太大或估得不准，"
            "就把实际用时写回待办再跑一次。计划只排一周，排不下的会单独列出来，别硬塞。")

WD = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
PRIO = {1: "P1 重要且紧急", 2: "P2 重要不紧急", 3: "P3 紧急不重要", 4: "P4 不重要不紧急"}
KIND_CN = {"focus": "专注", "break": "休息", "longbreak": "长休息",
           "buffer": "缓冲", "fragment": "碎片", "wrap": "收尾"}

# ---------- 词表 ----------

VERBS = {
    "写", "撰写", "起草", "改写", "重写", "修改", "改", "调整", "优化", "修", "完善", "补充",
    "整理", "汇总", "归纳", "提炼", "梳理", "归档", "清理", "删除", "备份", "分类",
    "做", "制作", "设计", "画", "排版", "剪", "剪辑", "拍", "录", "录屏", "配音",
    "读", "看", "学", "学习", "背", "复习", "研究", "分析", "算", "测算", "核", "核对",
    "检查", "对账", "比对", "复盘", "规划", "策划", "制定", "定", "排", "安排", "计划",
    "准备", "收集", "找", "查", "联系", "沟通", "对接", "约", "打电话", "回", "回复",
    "发", "发送", "提交", "上传", "交付", "发版", "发布", "汇报", "讲", "分享", "讨论",
    "开", "开会", "参加", "确认", "跟进", "推进", "催", "问", "谈",
    "填", "申报", "报名", "预约", "买", "采购", "打印", "复印", "扫描", "还款", "缴费",
    "面试", "考", "考试", "体检", "搬家", "装修",
    "搭建", "部署", "上线", "测试", "调试", "安装", "迁移", "配置", "跑",
    "构思", "想", "考虑", "琢磨", "评估", "调研", "请教",
    "通勤", "上班", "下班", "出差", "吃饭", "健身", "锻炼",
}
VAGUE = {"搞", "弄", "搞一下", "弄一下", "看看", "看一下", "过一下", "处理", "跟进一下",
         "研究一下", "想想", "看看那个", "弄弄"}

VERB_MIN = {
    "写": 45, "撰写": 60, "起草": 60, "改写": 30, "重写": 45, "修改": 30, "改": 30,
    "调整": 30, "优化": 45, "修": 40, "完善": 30, "补充": 20,
    "整理": 30, "汇总": 30, "归纳": 30, "提炼": 30, "梳理": 45, "归档": 30, "清理": 30,
    "删除": 10, "备份": 20, "分类": 25,
    "做": 60, "制作": 60, "设计": 90, "画": 60, "排版": 40, "剪": 60, "剪辑": 90,
    "拍": 30, "录": 20, "录屏": 30, "配音": 40,
    "读": 45, "看": 30, "学": 45, "学习": 45, "背": 20, "复习": 40, "研究": 60,
    "分析": 45, "算": 30, "测算": 45, "核": 30, "核对": 30, "检查": 30, "对账": 60,
    "比对": 30, "复盘": 45, "规划": 60, "策划": 60, "制定": 45, "定": 20, "排": 30,
    "安排": 20, "计划": 30,
    "准备": 20, "收集": 20, "找": 20, "查": 20, "联系": 15, "沟通": 20, "对接": 20,
    "约": 10, "打电话": 15, "回": 10, "回复": 10, "发": 10, "发送": 10, "提交": 15,
    "上传": 10, "交付": 10, "发版": 30, "发布": 30, "汇报": 30, "讲": 30, "分享": 30,
    "讨论": 30, "开": 60, "开会": 60, "参加": 60, "确认": 10, "跟进": 15, "推进": 30,
    "催": 10, "问": 10, "谈": 20,
    "填": 20, "申报": 60, "报名": 15, "预约": 10, "买": 20, "采购": 30, "打印": 10,
    "复印": 10, "扫描": 20, "还款": 10, "缴费": 10,
    "面试": 60, "考": 90, "考试": 90, "体检": 60, "搬家": 120, "装修": 120,
    "搭建": 90, "部署": 60, "上线": 60, "测试": 45, "调试": 40, "安装": 40,
    "迁移": 90, "配置": 30, "跑": 30,
    "评估": 45, "调研": 60, "请教": 20,
    "通勤": 40, "上班": 40, "下班": 40, "出差": 120, "吃饭": 30, "健身": 60, "锻炼": 50,
}

OBJECT_MIN = {
    "报告": 120, "方案": 90, "提案": 90, "论文": 180, "标书": 150, "PPT": 90, "ppt": 90,
    "课件": 90, "课程": 90, "合同": 60, "预算": 60, "复盘": 90, "总结": 60, "汇报": 60,
    "文档": 60, "代码": 60, "表格": 30, "清单": 20, "邮件": 15, "周报": 30, "月报": 60,
    "计划书": 90, "视频": 90, "海报": 60, "文案": 45, "周会": 60, "例会": 60, "述职": 90,
}

URGENT_WORDS = ["今天", "今晚", "明天", "后天", "本周", "这周", "下周", "截止", "deadline", "到期",
                "马上", "立刻", "尽快", "急", "催", "逾期", "来不及", "月底", "交付", "上线",
                "发布", "考试", "面试", "签证", "报销截止", "周会", "例会"]
IMPORTANT_WORDS = ["客户", "老板", "领导", "甲方", "合同", "报价", "投标", "方案", "汇报", "复盘",
                   "战略", "增长", "财务", "报税", "预算", "面试", "体检", "孩子", "家人", "父母",
                   "健康", "考试", "论文", "专利", "招聘", "绩效", "年度", "季度", "经营", "产品"]
LOW_WORDS = ["有空", "不着急", "不急", "以后", "改天", "周末再说", "偶尔", "想学", "想读", "考虑",
             "也许", "随手", "闲了"]

FRAG_WORDS = ["开会", "会议", "周会", "例会", "站会", "通勤", "路上", "地铁", "公交", "回消息",
              "回复消息", "回微信", "聊微信", "微信", "电话", "取快递", "排队"]
FRAG_RE = re.compile(r"(?:(?:回复|回|处理|看|清|答).{0,8}邮件|邮件.{0,6}(?:回复|回信))")

ENERGY_HIGH = ["写", "方案", "报告", "设计", "学习", "研究", "分析", "代码", "复盘", "汇报",
               "论文", "策划", "深度", "搭建", "规划", "测算"]
ENERGY_LOW = ["整理", "回复", "回消息", "报销", "打印", "买", "预约", "填表", "通勤", "归档",
              "备份", "缴费", "扫码", "贴票"]

# ---------- 小工具 ----------


def dw(s):
    """显示宽度：中文算 2"""
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows, align=None):
    """align：每列是否右对齐，默认第一列左、其余右"""
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    if align is None:
        align = [i > 0 for i in range(len(head))]
    print("  ".join(pad(h, widths[i], right=align[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=align[i]) for i, v in enumerate(r)))


def fmt_min(m):
    m = int(m)
    h, mi = divmod(m, 60)
    if h and mi:
        return f"{h} 小时 {mi} 分"
    if h:
        return f"{h} 小时"
    return f"{mi} 分"


def tstr(minute):
    return f"{minute // 60:02d}:{minute % 60:02d}"


def short(s, n=24):
    s = str(s)
    return s if len(s) <= n else s[:n] + "…"


def hm(s):
    m = re.fullmatch(r"\s*(\d{1,2})[:：](\d{2})\s*", str(s))
    if not m:
        raise hk.UserError("--start 要写成 HH:MM，比如 09:00 或 14:30")
    h, mi = int(m.group(1)), int(m.group(2))
    if h > 23 or mi > 59:
        raise hk.UserError(f"--start「{s}」不是合法时间，小时 0–23、分钟 0–59")
    return h * 60 + mi


def parse_date(s):
    s = str(s).strip()
    today = date.today()
    if s in ("今天", "today"):
        return today
    if s in ("明天", "tomorrow"):
        return today + timedelta(days=1)
    if s == "后天":
        return today + timedelta(days=2)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m-%d", "%m/%d"):
        try:
            d = datetime.strptime(s, fmt).date()
            return d.replace(year=today.year) if fmt in ("%m-%d", "%m/%d") else d
        except ValueError:
            continue
    raise hk.UserError(f"--date「{s}」认不出，写成 2026-12-07 或 12-07")


# ---------- 读待办 ----------

TASK_HEAD = ["任务", "待办", "事项", "内容", "工作", "要做", "事情", "计划事项", "任务名称",
             "task", "todo", "item", "work"]
DUR_HEAD = ["时长", "预计", "预计时长", "预计分钟", "用时", "耗时", "分钟", "估时", "minutes", "duration"]


def strip_marks(s):
    """去掉 - * 1. [ ] 这些清单符号"""
    for _ in range(3):
        before = s
        s = re.sub(r"^\s*[-*•·—+]+\s*", "", s)
        s = re.sub(r"^\s*[\[【][ xX✓✔√]?[\]】]\s*", "", s)
        s = re.sub(r"^\s*(?:\d{1,2}[.、)）]|[（(]\d{1,2}[)）])\s*", "", s)
        s = re.sub(r"^\s*(?:TODO|待办|待办事项)\s*[:：]\s*", "", s, flags=re.I)
        if s == before:
            break
    return s.strip()


DUR_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(分钟|个小时|小时|分|mins|min|hrs|hr|h|m)(?![a-z])", re.I)
UNIT = {"分钟": 1, "分": 1, "min": 1, "mins": 1, "m": 1,
        "小时": 60, "个小时": 60, "h": 60, "hr": 60, "hrs": 60}


def extract_duration(s):
    """→ (分钟或 None, 去掉时长后的文本, 问题说明或 None)"""
    m = DUR_RE.search(s)
    if not m:
        return None, s, None
    val = float(m.group(1)) * UNIT[m.group(2).lower()]
    rest = (s[:m.start()] + " " + s[m.end():]).strip(" ，,、;；|/-—-")
    rest = re.sub(r"\s{2,}", " ", rest).strip()
    minutes = int(round(val))
    if minutes < 5:
        return None, rest or s, f"写的时长「{m.group(0)}」太短，按时长少于 5 分钟处理，按 30 分钟估"
    if minutes > 480:
        return None, rest or s, f"写的时长「{m.group(0)}」超过 8 小时，一条待办不该这么长，按 240 分钟估并拆开"
    return minutes, rest or s, None


def leading_verb(text):
    low = text.lower()
    for v in sorted(VAGUE, key=len, reverse=True):
        if low.startswith(v):
            return v
    for v in sorted(VERBS, key=len, reverse=True):
        if low.startswith(v.lower()):
            return v
    return None


def is_fragment(text):
    return any(w in text for w in FRAG_WORDS) or bool(FRAG_RE.search(text))


def strip_vague(text):
    """「搞一下季度方案」→「季度方案」"""
    s = str(text)
    for v in sorted(VAGUE, key=len, reverse=True):
        if s.lower().startswith(v):
            s = s[len(v):]
            break
    return re.sub(r"^[\s，,、:：的]+", "", s).strip() or text


def norm_key(text):
    t = re.sub(r"[\s，。、；：！？,.;:!?（）()\[\]【】\-—_/\\|]+", "", str(text)).lower()
    return t.rstrip("一下")


def parse_line(no, raw):
    """→ 任务 dict；空行返回 None"""
    s = raw.strip()
    if not s:
        return None
    s = strip_marks(s)
    if not s:
        return None
    imp, urg = None, None
    for tag in re.findall(r"[\[【](重要|紧急|不紧急|不重要|急|不急)[\]】]", s):
        if tag in ("重要", "急"):
            imp = True
        elif tag in ("不重要", "不急", "不紧急"):
            imp = False
        if tag == "紧急":
            urg = True
        elif tag == "不紧急":
            urg = False
        elif tag == "急":
            urg = True
    s = re.sub(r"[\[【](重要|紧急|不紧急|不重要|急|不急)[\]】]", "", s).strip()
    minutes, s, dur_note = extract_duration(s)
    s = re.sub(r"\s{2,}", " ", s).strip(" ，,、;；-—")
    if not s:
        return None
    lv = leading_verb(s)
    t = {"idx": 0, "line": no, "text": s, "raw": raw.strip(),
         "explicit": minutes, "minutes": minutes, "dur_note": dur_note,
         "verb": lv, "vague": lv in VAGUE, "steps": [], "pomos": [], "notes": [],
         "important": imp, "urgent": urg}
    if t["vague"]:
        t["verb"] = None
    t["category"] = "fragment" if is_fragment(s) else "focus"
    return t


def classify(t):
    """重要/紧急、精力、估时"""
    text = t["text"]
    imp = t["important"]
    urg = t["urgent"]
    if any(w in text for w in LOW_WORDS):
        imp = False if imp is None else imp
    hit_imp = any(w in text for w in IMPORTANT_WORDS)
    hit_urg = any(w in text for w in URGENT_WORDS)
    if imp is None:
        imp = True if (hit_imp or not any(w in text for w in LOW_WORDS)) else False
    if urg is None:
        urg = True if hit_urg else False
    if t["category"] == "fragment" and t["urgent"] is None and not hit_urg:
        urg = False
    if imp and urg:
        t["q"] = 1
    elif imp:
        t["q"] = 2
    elif urg:
        t["q"] = 3
    else:
        t["q"] = 4
    if t["category"] == "fragment":
        t["energy"] = "低"
    elif any(w in text for w in ENERGY_HIGH):
        t["energy"] = "高"
    elif any(w in text for w in ENERGY_LOW):
        t["energy"] = "中"
    else:
        t["energy"] = "中"
    # 估时
    t["missing_est"] = False
    if t["minutes"] is None:
        base = None
        if t["verb"] in VERB_MIN:
            base = VERB_MIN[t["verb"]]
        hits = [v for k, v in OBJECT_MIN.items() if k in text]
        if hits:
            base = max(base or 0, max(hits))
        if base is None:
            base = 30
            t["missing_est"] = t["verb"] is not None
            if t["missing_est"]:
                t["notes"].append("没写时长，也看不出是什么活，先按 30 分钟估；行尾写上「30分钟」会更准")
        t["minutes"] = base
    if t["vague"]:
        obj = strip_vague(t["text"])
        t["notes"].append(
            f"补完成标准：把「{short(t['text'], 16)}」写成交付物——比如「写出{short(obj, 10)}的第一版提纲，"
            f"给谁看、分哪 3 部分、什么算完成」")
    elif t["verb"] is None and t["category"] == "focus":
        t["notes"].append(f"没有动词：前面加个具体动作（写/改/整理/核对/联系），"
                          f"比如「核对{short(t['text'], 8)} 45分钟」")
    if t["dur_note"]:
        t["notes"].append(t["dur_note"])
    if len(t["text"]) > TEXT_MAX:
        t["notes"].append("一条太长了，像是好几件事；plan 会按最大块拆，但最好自己拆成两三条")
    return t


def load_rows(f):
    """→ [(行号, 原始文本)]；txt 用行号，xlsx 用 Excel 行号"""
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(str(f), read_only=True, data_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows_to_lines(rows)
    return [(i + 1, s) for i, s in enumerate(hk.read_text(f).splitlines())]


def rows_to_lines(rows):
    """xlsx 的行 → [(Excel 行号, 文本)]；有表头就按表头认列"""
    keep = [(i, r) for i, r in enumerate(rows)
            if any(c is not None and str(c).strip() != "" for c in r)]
    if not keep:
        return []
    first = keep[0][1]
    head = [str(c or "").strip() for c in first]
    ti = di = None
    for i, h in enumerate(head):
        hl = h.lower()
        if ti is None and any(a in hl for a in TASK_HEAD):
            ti = i
        if di is None and any(a in hl for a in DUR_HEAD):
            di = i
    start_at = 0
    if ti is None:
        # 没表头：挑字数最多的那一列，第一行也当数据
        widths = [sum(len(str(r[i] or "")) for _, r in keep if i < len(r))
                  for i in range(len(first))]
        ti = widths.index(max(widths)) if widths else 0
    else:
        start_at = 1
    out = []
    for n, (i, r) in enumerate(keep):
        if n < start_at:
            continue
        txt = str(r[ti] or "").strip() if ti < len(r) else ""
        if not txt:
            continue
        if di is not None and di < len(r) and r[di] is not None and str(r[di]).strip():
            v = r[di]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                txt = f"{txt} {int(round(v))}分钟"
            else:
                sv = str(v).strip()
                if re.fullmatch(r"\d+(\.\d+)?", sv):
                    txt = f"{txt} {sv}分钟"
                elif re.search(r"\d", sv):
                    txt = f"{txt} {sv}"
        out.append((i + 1, txt))
    return out


def parse_tasks(rows):
    tasks, blanks = [], []
    for no, raw in rows:
        t = parse_line(no, raw)
        if t is None:
            blanks.append(no)   # 空行，或者只有「-」「1.」这类符号
            continue
        tasks.append(t)
    seen, dups = {}, []
    uniq = []
    for t in tasks:
        k = norm_key(t["text"])
        if k in seen:
            dups.append((seen[k], t))
            continue
        seen[k] = t
        uniq.append(t)
    for i, t in enumerate(uniq, 1):
        t["idx"] = i
        classify(t)
    return uniq, {"blanks": blanks, "dups": dups, "total": len(tasks)}


# ---------- 拆解 ----------

def done_for(t):
    v = t["verb"] or ""
    text = t["text"]
    if v in ("写", "撰写", "起草", "做", "制作", "设计", "策划", "搭建", "准备", "画"):
        return "写出来了，能自己讲清「做了什么、为什么这么做」"
    if v in ("改", "修改", "调整", "优化", "修", "完善"):
        return "改完能指出改了哪几处、为什么改"
    if v in ("学", "学习", "读", "看", "研究", "复习", "背", "考", "考试"):
        return "合上材料能复述 3 个要点，或做完 1 道题"
    if v in ("整理", "汇总", "核对", "检查", "对账", "梳理", "分类", "盘点"):
        return "清单核对完，差异和缺的项都标出来了"
    if v in ("联系", "沟通", "对接", "约", "回复", "回", "发", "发送", "确认", "跟进", "谈", "问"):
        return "对方给了明确答复，结论记在待办下面"
    if v in ("开会", "会议", "参加", "汇报", "分享", "讲"):
        return "会开完，结论、谁做什么、什么时候交都记在待办里"
    return "有一个能给别人看的结果，不是「做了一半」"


def pomos_for(minutes):
    """一个步骤要几个番茄：整 25 分钟一个；尾巴不到 10 分钟并进上一个番茄"""
    minutes = max(int(minutes), 1)
    n, tail = divmod(minutes, POMO)
    if tail == 0:
        return max(1, n)
    if tail < 10 and n >= 1:
        return n
    return n + 1


def mkstep(no, phase, text, minutes, done):
    return {"no": no, "phase": phase, "text": text,
            "minutes": max(int(minutes), 1), "done": done, "task": None,
            "per": 0, "left": 0, "pomos": []}


def make_steps(t):
    text, mins = t["text"], t["minutes"]
    obj = short(strip_vague(text) if t.get("vague") else text, 22)
    if t["category"] == "fragment":
        return [mkstep(1, "碎片", text, min(mins, 90), "处理完勾掉；有结论的记一行")]
    if mins <= LONG_TASK:
        return [mkstep(1, "做", text, mins, done_for(t))]
    if mins <= 75:
        return [mkstep(1, "做", text, mins - 15, done_for(t)),
                mkstep(2, "交付", f"检查「{obj}」并发送给该看的人", 15,
                       "发出去了，自己也能说清做了什么")]
    if mins <= 90:
        return [mkstep(1, "准备", f"列出「{obj}」要用的材料、数据，写下这次要做到什么程度", 15,
                       "材料齐了，一句话说清做完是什么样"),
                mkstep(2, "做", f"做「{obj}」的主体：一次只推进一段，卡住先标「待补」", mins - 30,
                       done_for(t)),
                mkstep(3, "交付", f"检查「{obj}」并发送给该看的人", 15,
                       "发出去了，自己也能说清做了什么")]
    prep = min(30, max(15, round(mins * 0.15)))
    chk = min(25, max(15, round(mins * 0.12)))
    dly = min(20, max(15, round(mins * 0.10)))
    body = mins - prep - chk - dly
    n = max(1, int(body / 50 + 0.5))
    while body / n > MAX_STEP:
        n += 1
    base = body // n
    chunks = [base] * n
    chunks[-1] += body - base * n
    steps = [mkstep(1, "准备",
                    f"列出「{obj}」要用的材料、数据、目录，写成一张清单", prep,
                    "清单一页，材料齐了，知道从哪下手")]
    if n == 1:
        steps.append(mkstep(2, "做", f"做「{obj}」的主体：一次只推进一段，卡住先标「待补」",
                            chunks[0], done_for(t)))
    else:
        steps.append(mkstep(2, "做", f"写下「{obj}」的目录/框架，每部分一句话",
                            chunks[0], "框架定了，每部分知道写什么"))
        for i in range(1, n):
            steps.append(mkstep(2 + i, "做",
                                f"写第 {i} 部分：只做这一块，卡住的地方标「待补」跳过去",
                                chunks[i], f"第 {i} 部分写完，能自己读通"))
    steps.append(mkstep(n + 2, "检查",
                        f"通读「{obj}」，改错别字、补数据出处、核对前后是否一致", chk,
                        "没有「待补」，每处数字有出处"))
    steps.append(mkstep(n + 3, "交付",
                        f"发送「{obj}」给该看的人，确认收到并记下反馈", dly,
                        "已发出，收到确认或反馈"))
    return steps


# ---------- 排期 ----------


def ev(d, start, end, kind, title, detail, step=None, task=None):
    return {"date": d, "start": start, "end": end, "kind": kind,
            "title": title, "detail": detail, "step": step, "task": task}


def build_plan(tasks, n_days, hours, start_min, base_date, with_weekend=False):
    cap = max(1, int(hours * 60 // POMO))
    dates, d = [], base_date
    while len(dates) < n_days:
        if with_weekend or d.weekday() < 5:
            dates.append(d)
        d += timedelta(days=1)
    focus = [t for t in tasks if t["category"] == "focus"]
    frags = [t for t in tasks if t["category"] == "fragment"]

    queue = deque()
    for t in focus:
        for s in t["steps"]:
            s["task"] = t
            s["per"] = pomos_for(s["minutes"])
            s["left"] = s["per"]
            s["done_min"] = 0
            queue.append(s)

    def nxt():
        while queue:
            s = queue.popleft()
            if s["left"] > 0:
                return s
        return None

    day_plans, cur, frag_i = [], None, 0
    for d in dates:
        events, clock, used, focus_min, last_task = [], start_min, 0, 0, None
        for k in range(1, cap + 1):
            if cur is None:
                cur = nxt()
                # 只剩 1 个番茄时不开要多番茄的步骤，整步挪到第二天
                if cur is not None and not cur["pomos"] and cur["left"] > 1 \
                        and cap - k + 1 == 1:
                    queue.appendleft(cur)
                    cur = None
                    break
            if cur is None:
                break
            if last_task is not None and cur["task"]["idx"] != last_task:
                events.append(ev(d, clock, clock + SWITCH, "buffer", "切换缓冲",
                                 "上个任务收个尾，喝口水，想清楚下一步"))
                clock += SWITCH
            # 这个番茄做多久：满 25 分钟；这一步剩下的不到 10 分钟就并进来
            rem = cur["minutes"] - cur["done_min"]
            dur = min(POMO, rem)
            if 0 < rem - dur < 10:
                dur = rem
            events.append(ev(d, clock, clock + dur, "focus",
                             focus_label(cur["task"], cur),
                             "完成标准：" + cur["done"], step=cur, task=cur["task"]))
            cur["pomos"].append((d, clock))
            cur["task"]["pomos"].append((d, clock))
            cur["done_min"] += dur
            clock += dur
            focus_min += dur
            used += 1
            last_task = cur["task"]["idx"]
            cur["left"] -= 1
            if cur["left"] <= 0:
                cur = None
            if k < cap:
                if k % LONG_EVERY == 0:
                    events.append(ev(d, clock, clock + LONG_BREAK, "longbreak",
                                     "长休息 20 分钟", "站起来走走、远眺，别刷手机"))
                    clock += LONG_BREAK
                else:
                    events.append(ev(d, clock, clock + SHORT_BREAK, "break",
                                     "休息 5 分钟", "起身、喝水、看远处"))
                    clock += SHORT_BREAK
        frag_used = 0
        while frag_i < len(frags) and frag_used < FRAG_DAY:
            f = frags[frag_i]
            dur = max(10, min(f["minutes"], 90))
            if frag_used and frag_used + dur > FRAG_DAY:
                break
            events.append(ev(d, clock, clock + dur, "fragment", f["text"],
                             "会议、通勤、回消息这类碎片活，不占番茄", task=f))
            f["pomos"].append((d, clock))
            if f["steps"]:
                f["steps"][0]["pomos"].append((d, clock))
                f["steps"][0]["per"] = 1
            clock += dur
            frag_used += dur
            frag_i += 1
        if used or frag_used:
            events.append(ev(d, clock, clock + WRAP, "wrap", "收尾缓冲",
                             "记下今天做完的、明天第一件事，关掉待办"))
            clock += WRAP
        day_plans.append({"date": d, "events": events, "pomos": used,
                          "focus_min": focus_min, "end": clock})
    return day_plans, [s for s in queue if s["left"] > 0], frags[frag_i:], cap


def first_pomo(t):
    return t["pomos"][0] if t["pomos"] else None


def focus_label(task, step):
    """任务名和步骤名一样时不要写两遍"""
    if step["text"] == task["text"] or step["text"].startswith(task["text"]):
        return step["text"]
    return f"{task['text']}｜{step['text']}"


def where(t):
    fp = first_pomo(t)
    if not fp:
        return "未排上"
    d, m = fp
    return f"{WD[d.weekday()]} {d:%m-%d} {tstr(m)} 起"


# ---------- 输出 ----------


def write_xlsx(out, tasks, days, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    sub_fill = PatternFill("solid", fgColor="EDF2F9")
    wb = Workbook()

    def head_row(ws, r, head, widths):
        for j, (h, w) in enumerate(zip(head, widths), 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(j)].width = w

    # 1 任务清单
    ws = wb.active
    ws.title = "任务清单"
    ws["A1"] = "专注计划 · 任务清单（按优先级排；1 个番茄 = 25 分钟专注 + 5 分钟休息）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "优先级", "任务", "类别", "精力", "预计分钟", "番茄", "安排", "完成标准", "提示"]
    head_row(ws, 3, head, [6, 16, 34, 8, 6, 10, 6, 22, 30, 40])
    r = 4
    for t in tasks:
        done = done_for(t) if t["steps"] else ""
        p = "—" if t["category"] == "fragment" else sum(s["per"] for s in t["steps"])
        vals = [t["idx"], PRIO[t["q"]], t["text"], "碎片" if t["category"] == "fragment" else "专注",
                t["energy"], t["minutes"], p, where(t), done, "；".join(t["notes"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j in (3, 8, 9, 10)))
        ws.row_dimensions[r].height = 30 if len(str(t["text"])) > 20 else 18
        r += 1
    ws.freeze_panes = "A4"

    # 2 拆解步骤
    ws2 = wb.create_sheet("拆解步骤")
    ws2["A1"] = ("拆解步骤：大任务按「准备 → 做 → 检查 → 交付」拆，每一步 15–60 分钟、"
                 "以动词开头、有完成标准")
    ws2["A1"].font = Font(bold=True, size=12)
    head_row(ws2, 3, ["编号", "任务", "步骤", "这一步做什么", "分钟", "番茄", "完成标准", "安排"],
             [6, 26, 8, 46, 7, 6, 34, 20])
    r = 4
    for t in tasks:
        for s in t["steps"]:
            per = ("—" if t["category"] == "fragment"
                   else (s["per"] or pomos_for(s["minutes"])))
            assign = (f"{WD[s['pomos'][0][0].weekday()]} {s['pomos'][0][0]:%m-%d} "
                      f"{tstr(s['pomos'][0][1])} 起" if s["pomos"] else "未排上")
            vals = [t["idx"], t["text"], f"{s['no']}. {s['phase']}", s["text"], s["minutes"],
                    per, s["done"], assign]
            for j, v in enumerate(vals, 1):
                c = ws2.cell(r, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=(j in (2, 4, 7)))
            ws2.row_dimensions[r].height = 28 if len(s["text"]) > 26 else 18
            r += 1
        if t["category"] == "fragment":
            pass
    ws2.freeze_panes = "A4"

    # 3 一周排期
    ws3 = wb.create_sheet("一周排期")
    ws3["A1"] = "一周排期：每格都能照做；休息和缓冲也写进去了，别跳过"
    ws3["A1"].font = Font(bold=True, size=12)
    widths = [9, 9, 8, 7, 46, 40]
    for j, w in enumerate(widths, 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    r = 3
    for day in days:
        d = day["date"]
        ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws3.cell(r, 1, f"{WD[d.weekday()]} {d:%Y-%m-%d} · {day['pomos']} 个番茄 / "
                           f"专注约 {fmt_min(day['focus_min'])}")
        c.font = Font(bold=True)
        c.fill = sub_fill
        r += 1
        for j, h in enumerate(["开始", "结束", "类型", "番茄", "内容", "说明"], 1):
            c = ws3.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        r += 1
        for e in day["events"]:
            pomo = ""
            if e["kind"] == "focus":
                s = e["step"]
                pomo = f"{s['pomos'].index((e['date'], e['start'])) + 1}/{s['per']}"
            vals = [tstr(e["start"]), tstr(e["end"]), KIND_CN[e["kind"]], pomo,
                    e["title"], e["detail"]]
            for j, v in enumerate(vals, 1):
                c = ws3.cell(r, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=(j in (5, 6)))
            r += 1
        r += 1
    ws3.freeze_panes = "A4"

    # 4 使用说明
    ws4 = wb.create_sheet("使用说明")
    ws4.column_dimensions["A"].width = 96
    ws4["A1"] = "怎么用这份计划"
    ws4["A1"].font = Font(bold=True, size=12)
    lines = [
        "",
        "1. 每天打开「一周排期」，照当天的表做：25 分钟专注 + 5 分钟休息，4 个番茄后长歇 20 分钟。",
        "2. 一个番茄里被打断了，就作废不算，重新开始一个——别把被打断的时间算进番茄。",
        "3. 排不下的任务在「任务清单」里显示「未排上」：加大 --hours，或减少这周要做的事，别挤进休息时间。",
        "4. 「专注计划.ics」导进手机日历（iPhone：日历 → 导入；安卓：日历 App → 导入），到点会响。",
        "5. 做完一条就在待办清单里勾掉；估得不准的，把实际用时写回待办，再跑一次 plan。",
        "",
        "拆解规则",
        "· 超过 60 分钟的任务按「准备 → 做 → 检查 → 交付」拆，每步 15–60 分钟，一个番茄做不完的分两个。",
        "· 每条以动词开头、有明确的完成标准；写完自己读一遍：知道先干什么、干到什么算完。",
        "· 会议、通勤、回消息归为「碎片」，排在专注块之后，不占番茄。",
        "· 意思是「搞一下方案」这种模糊任务，先补完成标准（交给谁、什么算完成），再动手。",
        "",
        "排序规则",
        "· 优先级按「重要 / 紧急」分四档：P1 重要且紧急 → P2 重要不紧急 → P3 紧急不重要 → P4 都不。",
        "· 精力高的时候做「高精力」的活（写方案、做设计、学新东西），精力低的时候做整理、回消息。",
        "· 每天开头的第一个番茄，尽量给 P1 里最费脑子的那件事。",
        "",
        "转别的技能",
        "· 把这张计划做成桌面海报、贴墙上的周计划 → hopkit-poster（免费）",
        "· 想要配图、激励图 → hopkit-imagegen（收费，先报价）",
        "· 要把周计划做成汇报 PPT → hopkit-report-ppt（免费）",
        "",
        "说明",
        "· 本技能只读你指定的待办文件，全部本机算：不联网、不上传、不调模型。",
        "· 拆解和时长是按常见情况推的，不是标准答案。",
    ]
    for i, s in enumerate(lines, 2):
        ws4.cell(i, 1, s)
    for i, s in enumerate(meta, len(lines) + 3):
        ws4.cell(i, 1, "· " + s)
    wb.save(str(out))


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        limit = 75 if not out else 74
        if len(cur) + len(b) > limit:
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def write_ics(out, days):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit-focus-flow//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:专注计划"]
    for day in days:
        counter = {}
        for e in day["events"]:
            d = e["date"]
            st = datetime(d.year, d.month, d.day) + timedelta(minutes=e["start"])
            en = datetime(d.year, d.month, d.day) + timedelta(minutes=e["end"])
            k = e["kind"]
            if k == "focus":
                s = e["step"]
                n = counter.get(id(s), 0) + 1
                counter[id(s)] = n
                summary = f"专注 {n}/{s['per']}｜{short(s['text'], 30)}"
                detail = (f"任务：{e['task']['text']}\n步骤 {s['no']}（{s['phase']}）：{s['text']}\n"
                          f"完成标准：{s['done']}\n番茄：第 {n} / {s['per']} 个")
                transp = "OPAQUE"
            elif k == "fragment":
                summary = short("碎片 · " + e["title"], 40)
                detail = e["detail"]
                transp = "TRANSPARENT"
            else:
                summary = e["title"]
                detail = e["detail"]
                transp = "TRANSPARENT"
            lines += ["BEGIN:VEVENT",
                      f"UID:{uuid.uuid4().hex}@hopkit-focus-flow",
                      f"DTSTAMP:{now}",
                      f"DTSTART:{st:%Y%m%dT%H%M%S}",
                      f"DTEND:{en:%Y%m%dT%H%M%S}",
                      f"SUMMARY:{ics_esc(summary)}",
                      f"DESCRIPTION:{ics_esc(detail)}",
                      f"CATEGORIES:{KIND_CN[k]}",
                      f"TRANSP:{transp}",
                      "END:VEVENT"]
    lines.append("END:VCALENDAR")
    Path(out).write_bytes(b"".join(ics_fold(x) for x in lines))


# ---------- 命令 ----------


def cmd_plan(a):
    f = hk.need_file(a.file)
    if not (1 <= a.hours <= 12):
        raise hk.UserError("--hours 写 1～12 之间（每天能真正专注的小时数，开会、回消息不算）")
    if not (1 <= a.days <= 7):
        raise hk.UserError("--days 写 1～7 之间（一周最多 7 天）")
    start = hm(a.start)
    base = parse_date(a.date) if a.date else date.today()
    if not (5 * 60 <= start <= 20 * 60):
        raise hk.UserError("--start 写 05:00～20:00 之间；再晚，一天的专注块要排到半夜")

    rows = load_rows(f)
    tasks, info = parse_tasks(rows)
    if not tasks:
        raise hk.UserError("没读到待办：每行写一条（前面可以带「-」或「1.」）；先跑 sample 看格式")
    tasks.sort(key=lambda t: (t["q"], 0 if t["category"] == "focus" else 1, t["idx"]))
    for t in tasks:
        t["steps"] = make_steps(t)

    n_focus = sum(1 for t in tasks if t["category"] == "focus")
    n_frag = len(tasks) - n_focus
    total_min = sum(t["minutes"] for t in tasks)
    vague = [t for t in tasks if t.get("vague")]
    noverb = [t for t in tasks if t["verb"] is None and not t.get("vague")]

    days, left_steps, left_frags, cap = build_plan(
        [t for t in tasks], a.days, a.hours, start, base, a.with_weekend)
    total_pomo = sum(d["pomos"] for d in days)
    cap_all = cap * a.days
    while len(days) > 1 and not days[-1]["events"]:
        days.pop()

    print(f"读到：{f.name}，有效 {len(tasks)} 条"
          + (f"，去掉重复 {len(info['dups'])} 条" if info["dups"] else "")
          + (f"，跳过空行 {len(info['blanks'])} 行" if info["blanks"] else ""))
    print(f"分类：专注 {n_focus} 条、碎片 {n_frag} 条"
          + (f"；{len(vague)} 条太模糊，要补完成标准" if vague else ""))
    print(f"估时：合计 {fmt_min(total_min)}，本周容量 {cap_all} 个番茄（每天 {cap} 个 × {a.days} 天）"
          + (f"；实际用掉 {total_pomo} 个" if total_pomo else ""))
    print(f"排期：{days[0]['date']:%m-%d}（{WD[days[0]['date'].weekday()]}）起 {len(days)} 天"
          + ("（含周末）" if a.with_weekend else "，只排工作日")
          + f"，每天 {a.start} 开始\n")

    print("== 任务清单（按优先级）==")
    rows_out = []
    for t in tasks:
        p = sum(s["per"] for s in t["steps"])
        rows_out.append([t["idx"], PRIO[t["q"]].split()[0], short(t["text"], 26),
                         "碎片" if t["category"] == "fragment" else "专注",
                         f"{t['minutes']}",
                         "—" if t["category"] == "fragment" else f"{p}",
                         where(t)])
    print_table(["#", "优先级", "任务", "类别", "分钟", "番茄", "安排"], rows_out,
                align=[False, False, False, False, True, True, False])

    split = [t for t in tasks if len(t["steps"]) > 1]
    if split:
        print(f"\n== 拆解（{len(split)} 条拆成了多步）==")
        for t in split[:6]:
            print(f"[{t['idx']}] {t['text']}（{fmt_min(t['minutes'])}，"
                  f"{sum(s['per'] for s in t['steps'])} 个番茄）")
            for s in t["steps"]:
                print(f"    {s['no']}. {s['phase']}（{s['minutes']} 分）{s['text']}")
                print(f"       完成标准：{s['done']}")
        if len(split) > 6:
            print(f"    还有 {len(split) - 6} 条，见「专注计划.xlsx」的「拆解步骤」页")

    print("\n== 一周排期 ==")
    for day in days:
        d = day["date"]
        print(f"\n{WD[d.weekday()]} {d:%m-%d} · {day['pomos']} 个番茄 / 专注约 {fmt_min(day['focus_min'])}")
        groups = []
        for e in day["events"]:
            if e["kind"] == "focus":
                if groups and groups[-1][0] == "focus" and groups[-1][1] is e["step"]:
                    groups[-1][3] += 1
                    groups[-1][2] = e["end"]
                    continue
                groups.append(["focus", e["step"], e["end"], 1, e["start"], e["title"]])
            elif e["kind"] == "fragment":
                groups.append(["fragment", None, e["end"], 0, e["start"], e["title"]])
            elif e["kind"] == "wrap":
                groups.append(["wrap", None, e["end"], 0, e["start"], e["title"]])
        for g in groups:
            kind, s, end, n, st, title = g
            if kind == "focus":
                print(f"  {tstr(st)}-{tstr(end)}  {n:>2} 番茄  {short(title, 40)}")
            elif kind == "fragment":
                print(f"  {tstr(st)}-{tstr(end)}  碎片       {short(title, 40)}")
            else:
                print(f"  {tstr(st)}-{tstr(end)}  收尾      记录完成情况、明天第一件事")
    print("\n  （每 25 分钟歇 5 分钟，每 4 个番茄长歇 20 分钟；换任务另有 5 分钟缓冲）")

    print()
    if vague:
        print(f"· {len(vague)} 条太模糊，先补完成标准再动手：")
        for t in vague[:4]:
            obj = strip_vague(t["text"])
            print(f"    「{short(t['text'], 20)}」→ 写出{short(obj, 12)}的第一版提纲，"
                  f"给谁看、分哪 3 部分、什么算完成")
    if noverb:
        print(f"· {len(noverb)} 条没有动词，plan 只能按字面排："
              + "、".join(short(t["text"], 12) for t in noverb[:4])
              + "——改成「动词 + 对象」会更准（跑 check 看怎么改）")
    miss = [t for t in tasks if t["missing_est"]]
    if miss:
        print("· 有 " + str(len(miss)) + " 条没写时长、也看不出是什么活，先按 30 分钟估：" +
              "、".join(short(t["text"], 12) for t in miss[:5]))
    if left_steps or left_frags:
        n_left = sum(s["left"] for s in left_steps) + len(left_frags)
        print(f"· 没排上：还差 {n_left} 个番茄的活（{len(left_steps)} 个步骤没做完"
              + (f"、{len(left_frags)} 条碎片" if left_frags else "")
              + "）——这周塞不下，加大 --hours / --days，或者砍掉几件 P3、P4 的。")
        for s in left_steps[:3]:
            name = s["task"]["text"] if s["text"] == s["task"]["text"] else f"{s['task']['text']}：{s['text']}"
            print(f"    {name}（剩 {s['left']} 个番茄）")
    else:
        print("· 全部排进这一周了。每天照表做，做完一条就勾掉一条。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "专注计划.xlsx")
    ics_out = hk.new_path(outdir / "专注计划.ics")
    meta = [f"待办：{f.name}（{len(tasks)} 条）",
            f"排期：{days[0]['date']:%Y-%m-%d} 起 {len(days)} 天"
            + ("（含周末）" if a.with_weekend else "（只排工作日）")
            + f"，每天 {a.start} 开始、{a.hours:g} 小时专注",
            "本机生成，不联网、不上传。"]
    write_xlsx(xlsx_out, tasks, days, meta)
    write_ics(ics_out, days)
    n_ev = sum(len(d["events"]) for d in days)

    print("\n已出：")
    print(f"  {xlsx_out}（任务清单、拆解步骤、一周排期、使用说明）")
    print(f"  {ics_out}（{n_ev} 个日程：番茄、休息、缓冲、碎片，可直接导入日历）")
    print("\n下一步：把 .ics 导进手机日历；要贴墙上的周计划海报用 hopkit-poster，"
          "要汇报用 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    rows = load_rows(f)
    tasks, info = parse_tasks(rows)
    total = len(tasks) + len(info["dups"]) + len(info["blanks"])
    n_focus = sum(1 for t in tasks if t["category"] == "focus")
    print(f"检查：{f.name}（{total} 行，去掉重复和空行后 {len(tasks)} 条）")
    print(f"认出：专注 {n_focus} 条、碎片 {len(tasks) - n_focus} 条；"
          f"估时合计 {fmt_min(sum(t['minutes'] for t in tasks))}")
    print()
    if not tasks and not info["dups"]:
        print("· 一条待办都没读到。")
        print("   怎么补：每行写一条，前面可以带「-」或「1.」；先跑 sample 看格式。\n")
        return 0
    issues = []

    if info["blanks"]:
        issues.append(("·", f"{len(info['blanks'])} 行是空行（第 "
                            + "、".join(str(x) for x in info["blanks"][:6])
                            + (" 等" if len(info["blanks"]) > 6 else "") + " 行）",
                       "空行不影响 plan（会跳过）；只是提醒你别漏写了。"))
    if info["dups"]:
        pairs = "；".join(f"第 {x['line']} 行和第 {y['line']} 行「{short(x['text'], 14)}」"
                          for x, y in info["dups"][:4])
        issues.append(("✘", f"重复 {len(info['dups'])} 处：{pairs}",
                       "删掉多余的那条（或者合并成一条写清楚）；留着会让同一件事排两次、占两个番茄。"))

    long_items = [t for t in tasks + [x for p in info["dups"] for x in p]
                  if len(t["text"]) > TEXT_MAX]
    if long_items:
        issues.append(("⚠", f"{len(long_items)} 条太长（超过 {TEXT_MAX} 字）："
                            + "、".join(f"第 {t['line']} 行「{short(t['text'], 12)}」" for t in long_items[:4]),
                       "一条待办只写一件事；把这句话里的动作拆成两三行（一个动作一行），plan 才拆得准。"))

    nov = [t for t in tasks + [x for p in info["dups"] for x in p] if t["verb"] is None]
    if nov:
        issues.append(("⚠", f"{len(nov)} 条没有具体动词："
                            + "、".join(f"第 {t['line']} 行「{short(t['text'], 12)}」" for t in nov[:5]),
                       "改成「动词 + 对象」：写 / 改 / 整理 / 联系 / 核对 + 具体是哪个东西；"
                       "「搞一下」「看一下」「那个事」这类换个说法，否则拆不出下一步。"))

    miss = [t for t in tasks if t["missing_est"]]
    if miss:
        issues.append(("⚠", f"{len(miss)} 条估时缺失（看不出要多久）："
                            + "、".join(f"第 {t['line']} 行「{short(t['text'], 12)}」" for t in miss[:5]),
                       "在行尾写上时长，比如「构思明年增长方向 45分钟」；不写就只能按 30 分钟估，"
                       "排出来容易挤不下。"))

    bad_dur = [t for t in tasks if t["dur_note"]]
    if bad_dur:
        issues.append(("⚠", f"{len(bad_dur)} 条时长不合理："
                            + "、".join(f"第 {t['line']} 行「{short(t['text'], 12)}」" for t in bad_dur[:4]),
                       "单条待办的时长写 5～480 分钟；超过 8 小时的先拆成几件事，再各写时长。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 plan。")
        print("   示例：plan " + f.name + " --hours 4")
        return 0
    n_bad = sum(1 for x in issues if x[0] == "✘")
    print(f"共 {len(issues)} 条：✘ {n_bad} 条先改，其余不影响跑，但改了排得更准。")
    print(f"改完再跑：plan {f.name} --hours 4")
    return 0


SAMPLE = [
    ("写季度经营复盘报告 120分钟", "大任务，会拆成 5 步"),
    ("改客户报价单（单价和付款条款） 45分钟 [紧急]", "客户等着，标了紧急 → P1"),
    ("整理报销单 30分钟 [不急]", "不着急的活，排最后"),
    ("开会：产品周会 60分钟", "碎片：固定时段"),
    ("通勤：去园区 40分钟", "碎片：不占番茄"),
    ("回复客户邮件", "碎片：没写时长，按规则估"),
    ("搞一下季度方案", "故意留的：太模糊，plan 会提示补完成标准"),
    ("季度销售数据", "故意留的：没有动词"),
    ("写季度经营复盘报告", "故意留的：和第一条重复"),
    ("那个客户的事情处理一下，顺便把上个月的合同、发票、对账单和回款记录都过一遍，"
     "看看有没有漏的、错的、没盖章的，再跟财务确认一下", "故意留的：一条太长"),
    ("学习 Python 数据分析 90分钟", "高精力活，放上午"),
    ("构思明年增长方向", "故意留的：没写时长、也看不出多久"),
]


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "待办示例.txt")
    lines = [line for line, _ in SAMPLE]
    lines.insert(6, "")   # 故意留一个空行，看 check 能不能找出来
    body = "\n".join(lines) + "\n"
    out.write_bytes(body.encode("utf-8-sig"))
    print(f"已存：{out}（{len(SAMPLE)} 条待办）")
    print("这份示例里故意留了 5 个问题，用来试 check 能不能找出来：")
    for line, note in SAMPLE:
        if note.startswith("故意留的"):
            print(f"  · {short(line, 20)} —— {note.split('：', 1)[1]}")
    print("\n接着跑：")
    print("  check 待办示例.txt　查问题")
    print("  plan 待办示例.txt --hours 4　排一周番茄钟计划")
    print("\n也可以自己写：每行一条，超过 25 分钟的事行尾写上「45分钟」，"
          "重要的标 [重要]、急着交的标 [紧急]。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}（{sys.platform}）")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 xlsx 待办、能写「专注计划.xlsx」")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        rs = json.loads(Path(__file__).resolve().parent.parent.joinpath(
            "references", "routes.json").read_text(encoding="utf-8"))
        print(f"references/routes.json：{len(rs)} 条转接（find / list 用）")
    except (OSError, ValueError):
        ok = False
        print("references/routes.json 不见了或写坏了，find / list 会报错；重装技能即可")
    print("日历文件（.ics）是纯文本手写的，不用额外组件。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="zz.py", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="读待办，拆解、估时、排序，排一周番茄钟计划，出 Excel 和日历")
    c.add_argument("file")
    c.add_argument("--hours", type=float, default=4, help="每天能专注几小时（默认 4）")
    c.add_argument("--days", type=int, default=5, help="排几天（默认 5 个工作日）")
    c.add_argument("--start", default="09:00", help="每天几点开始（默认 09:00）")
    c.add_argument("--date", help="从哪天开始（默认今天，写成 2026-12-07 或 12-07）")
    c.add_argument("--with-weekend", action="store_true", help="周六日也排")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="检查待办清单：空行、太长、没有动词、重复、估时缺失")
    c.add_argument("file")
    c = s.add_parser("sample", help="造一份 12 条待办的「待办示例.txt」")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
