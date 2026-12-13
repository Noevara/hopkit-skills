"""会议待办跟踪：读会议纪要（.txt/.md/.docx）或待办表 Excel，按规则抽出行动项（谁、做什么、哪天前），
相对日期（下周五、本周内、月底、3 个工作日内）按会议日期换算；多次会议合并进同一本待办台账，按
「负责人 + 事项」相似度标出可能重复；读回改过状态的台账；标逾期、3 天内到期、无负责人、无截止日，
出待办报告 Excel、每人一份 .ics 和可以直接发群的催办清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta, timezone
from difflib import SequenceMatcher
from pathlib import Path

import hk_route as hk

DISCLAIM = ("行动项是按纪要里的写法用规则抽的，不调模型：认不准的负责人、截止日都标了「待确认」，"
            "没有替人猜。相对日期按会议日期换算，不认节假日调休；发催办前请主持人或记录人过一眼。")

SOON = 3                      # 几天内到期算「即将到期」
DUP_SAME = 0.55               # 同一负责人，事项相似度到这个就标可能重复
DUP_BLANK = 0.75              # 有一边没负责人时要更像才标
STATUS = ("未开始", "进行中", "已完成", "已取消")
OPEN = ("未开始", "进行中")
STATUS_ALIAS = {
    "未开始": ("未开始", "待办", "待处理", "未处理", "未做", "open", "todo", "[ ]", "新建", "待开始", "未完成"),
    "进行中": ("进行中", "处理中", "跟进中", "推进中", "进行", "doing", "inprogress", "wip", "在做", "开发中"),
    "已完成": ("已完成", "完成", "done", "已结束", "已解决", "已关闭", "关闭", "ok", "√", "✓", "✔", "[x]", "已办结"),
    "已取消": ("已取消", "取消", "不做了", "作废", "重复", "已合并", "合并", "cancel", "cancelled", "放弃"),
}
HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREY = "EDEDED"
BLUE = "DDEBF7"

LEDGER_HEAD = ["编号", "会议", "会议日期", "事项", "负责人", "截止日期", "截止原文", "状态",
               "完成日期", "标记", "原文", "备注"]
ALIASES = {
    "id": ("编号", "序号", "id", "待办编号"),
    "meeting": ("会议", "会议名称", "来源会议", "会议主题", "来源"),
    "mdate": ("会议日期", "开会日期", "会议时间"),
    "task": ("事项", "待办事项", "行动项", "任务", "工作事项", "待办", "内容", "事项内容"),
    "owner": ("负责人", "责任人", "执行人", "承办人", "跟进人", "owner"),
    "due": ("截止日期", "截止", "截止时间", "完成时限", "期限", "到期日", "deadline", "截止日"),
    "due_raw": ("截止原文",),
    "status": ("状态", "进度", "完成情况", "当前状态"),
    "done": ("完成日期", "完成时间", "实际完成"),
    "flag": ("标记", "提示"),
    "raw": ("原文", "纪要原文"),
    "note": ("备注", "说明", "进展说明"),
}
FIELD_ORDER = ["id", "meeting", "mdate", "task", "owner", "due", "due_raw", "status", "done", "flag", "raw", "note"]

SECTION_WORDS = ("待办", "行动项", "todo", "to do", "to-do", "下一步", "后续安排", "后续工作", "后续事项",
                 "action item", "actions", "跟进事项", "任务分工", "工作安排", "会议决定", "分工")
NOT_NAME = {"主要", "具体", "共同", "分别", "一起", "各自", "负责", "牵头", "全员", "大家", "我们", "他们",
            "相关", "各组", "本人", "对方", "会议", "时间", "地点", "截止", "事项", "备注", "内容", "说明",
            "主持", "记录", "议题", "结论", "目标", "进展", "问题", "其他", "下一步", "跟进", "待办"}
WEEKDAY = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6, "末": 5}
CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
FW = str.maketrans("０１２３４５６７８９／－：　＠", "0123456789/-: @")
EXCEL_EPOCH = datetime(1899, 12, 30)
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


# ---------- 小工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm_head(s):
    t = re.sub(r"[（(][^）)]*[）)]", "", str(s or ""))
    return re.sub(r"[\s　*：:]", "", t).lower()


def fmt_d(d):
    return d.isoformat() if d else ""


def md(d):
    return f"{d.month}月{d.day}日（{WEEK[d.weekday()]}）" if d else ""


def month_end(y, m):
    return (date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)) - timedelta(days=1)


def add_month(y, m, k=1):
    m += k
    while m > 12:
        y, m = y + 1, m - 12
    return y, m


def parse_date(v):
    """只认写全的日期（台账里的截止日期、会议日期）"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        f = float(v)
        if 20000 <= f <= 80000:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).split(" ")[0].split("T")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})[日号]?", s) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def cn_int(s):
    s = str(s)
    if s.isdigit():
        return int(s)
    if s in CN_NUM:
        return CN_NUM[s]
    if len(s) == 2 and s[0] == "十":
        return 10 + CN_NUM.get(s[1], 0)
    if len(s) == 2 and s[1] == "十":
        return CN_NUM.get(s[0], 0) * 10
    return None


def add_workdays(d, n):
    while n > 0:
        d += timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


# ---------- 截止日期：相对日期按会议日期换算 ----------

UNSURE = ("尽快", "尽早", "asap", "随后", "近期", "抓紧", "择期", "待定", "另行通知", "下次会议前", "下次会前",
          "下次例会前", "会前", "后续", "长期", "持续", "每周", "每天", "定期")


def parse_due(text, m):
    """返回 (日期, 原文, 是否待确认, 说明)。认不出返回 (None, 原文或空, True/False, 说明)"""
    t = str(text or "").translate(FW)
    low = t.lower()
    cands = []

    def hit(mt, d, sure=True, why=""):
        cands.append((mt.start(), d, mt.group(0), sure, why))

    for mt in re.finditer(r"(\d{4})[年\-/.](\d{1,2})[月\-/.](\d{1,2})[日号]?", t):
        try:
            hit(mt, date(int(mt.group(1)), int(mt.group(2)), int(mt.group(3))))
        except ValueError:
            cands.append((mt.start(), None, mt.group(0), False, "日期不存在"))
    for mt in re.finditer(r"(?<![\d年/\-.])(\d{1,2})月(\d{1,2})[日号]?", t):
        mo, dd = int(mt.group(1)), int(mt.group(2))
        try:
            d = date(m.year, mo, dd)
            if (m - d).days > 60:       # 11 月开会写「1月5日」，指的是明年
                d = date(m.year + 1, mo, dd)
            hit(mt, d)
        except ValueError:
            cands.append((mt.start(), None, mt.group(0), False, "日期不存在"))
    for mt in re.finditer(r"(?<![\d/年.\-])(\d{1,2})/(\d{1,2})(?![\d/])", t):
        mo, dd = int(mt.group(1)), int(mt.group(2))
        if 1 <= mo <= 12 and 1 <= dd <= 31:
            try:
                d = date(m.year, mo, dd)
                if (m - d).days > 60:
                    d = date(m.year + 1, mo, dd)
                hit(mt, d)
            except ValueError:
                pass
    for mt in re.finditer(r"(?<![月\d/])(\d{1,2})[日号]前", t):
        dd = int(mt.group(1))
        y, mo = m.year, m.month
        if dd < m.day:
            y, mo = add_month(y, mo)
        try:
            hit(mt, date(y, mo, dd), True, "按当月/次月算")
        except ValueError:
            pass
    for mt in re.finditer(r"今天|今日|当天|会后当天", t):
        hit(mt, m)
    for mt in re.finditer(r"明天|明日", t):
        hit(mt, m + timedelta(days=1))
    for mt in re.finditer(r"(?<!大)后天", t):
        hit(mt, m + timedelta(days=2))
    for mt in re.finditer(r"大后天", t):
        hit(mt, m + timedelta(days=3))
    mon = m - timedelta(days=m.weekday())
    for mt in re.finditer(r"(下下|下个?|本|这个?)?(?:周|星期|礼拜)([一二三四五六日天])", t):
        pre, wd = mt.group(1) or "", WEEKDAY[mt.group(2)]
        if pre.startswith("下下"):
            d = mon + timedelta(days=14 + wd)
        elif pre.startswith("下"):
            d = mon + timedelta(days=7 + wd)
        elif pre:
            d = mon + timedelta(days=wd)
            if d < m:
                cands.append((mt.start(), d, mt.group(0), False, "「本周」那天已经过了"))
                continue
        else:                           # 只写「周五前」：会议日之后最近的那个周五
            d = m + timedelta(days=(wd - m.weekday()) % 7 or 7)
        hit(mt, d)
    for mt in re.finditer(r"(下下|下个?|本|这个?)(?:周|星期|礼拜)(?:内|之内|以内|结束前|末前?)?(?![一二三四五六日天])", t):
        pre = mt.group(1)
        if mt.group(0).endswith(("末", "末前")):
            off = 5
        else:
            off = 4
        if pre.startswith("下下"):
            d = mon + timedelta(days=14 + off)
        elif pre.startswith("下"):
            d = mon + timedelta(days=7 + off)
        else:
            d = mon + timedelta(days=off)
            if d < m:
                d = mon + timedelta(days=6)
        hit(mt, d, True, "按那周周五算" if off == 4 else "按那周周六算")
    for mt in re.finditer(r"(下个?月|本月|这个?月|当月|月)(?:底|末)", t):
        g = mt.group(1)
        y, mo = (add_month(m.year, m.month) if g.startswith("下") else (m.year, m.month))
        d = month_end(y, mo)
        if not g.startswith("下") and (d - m).days < 2:     # 月末最后两天开会说「月底」，多半是下个月底
            hit(mt, month_end(*add_month(m.year, m.month)), False, "会议就在月底，按下月底算")
        else:
            hit(mt, d)
    for mt in re.finditer(r"(下个?月|本月|这个?月)?(月初|上旬|月中|中旬|下旬)", t):
        g, w = mt.group(1) or "", mt.group(2)
        y, mo = (add_month(m.year, m.month) if g.startswith("下") else (m.year, m.month))
        dd = {"月初": 5, "上旬": 10, "月中": 15, "中旬": 20, "下旬": month_end(y, mo).day}[w]
        if not g.startswith("下") and date(y, mo, dd) < m:
            y, mo = add_month(y, mo)
        hit(mt, date(y, mo, dd), w == "下旬", f"「{w}」按 {dd} 日算")
    for mt in re.finditer(r"(年底|年末|年前|春节前)", t):
        if mt.group(0) in ("年底", "年末"):
            hit(mt, date(m.year, 12, 31))
        else:
            cands.append((mt.start(), None, mt.group(0), False, "不认节假日，换成具体日期"))
    for mt in re.finditer(r"(\d+|[一二两三四五六七八九十]+)\s*个?(工作日|天|日|周|星期)(?:内|之内|以内|后|左右)", t):
        n = cn_int(mt.group(1))
        if not n:
            continue
        u = mt.group(2)
        if u == "工作日":
            d = add_workdays(m, n)
        elif u in ("周", "星期"):
            d = m + timedelta(days=7 * n)
        else:
            d = m + timedelta(days=n)
        hit(mt, d, "左右" not in mt.group(0), "「左右」按整数算")
    for w in UNSURE:
        i = low.find(w)
        if i >= 0:
            cands.append((i, None, t[i:i + len(w)], False, f"「{t[i:i + len(w)]}」没有具体日期"))
    if not cands:
        return None, "", False, ""
    cands.sort(key=lambda x: (x[1] is None, x[0]))
    real = [c for c in cands if c[1] is not None]
    if real:
        first = real[0]
        dates = {c[1] for c in real}
        if len(dates) > 1:
            return first[1], first[2], True, "一句里有几个日期，取了第一个"
        why = first[4]
        unsure = not first[3]
        if first[1] < m:
            return first[1], first[2], True, "截止日早于会议日期"
        return first[1], first[2], unsure, why if unsure else ""
    c = min(cands, key=lambda x: x[0])
    return None, c[2], True, c[4]


def strip_due(text):
    """事项里去掉截止说法，只用来比相似度"""
    t = re.sub(r"(\d{4}[年\-/.])?\d{1,2}[月\-/.]\d{1,2}[日号]?(之?前|以前)?", "", text)
    t = re.sub(r"(下下|下个?|本|这个?)?(周|星期|礼拜)[一二三四五六日天]?(内|之内|以内|前|末)?", "", t)
    t = re.sub(r"(今天|明天|后天|月底|月末|本月底|下月底|年底|尽快|月初|月中|\d+个?(工作日|天)(内|后)?)(之?前)?", "", t)
    return t


# ---------- 从纪要里抽行动项 ----------

BULLET = re.compile(r"^\s*(?:[-*+•·●○◆▪]|\d{1,2}[.、．)）]|[（(]\d{1,2}[)）]|[①-⑳])\s*")
CHECK = re.compile(r"^\s*\[( |x|X|√)\]\s*")
HEADING = re.compile(r"^\s*(#{1,6}\s*|[一二三四五六七八九十]+[、.．]\s*|第[一二三四五六七八九十\d]+[部分项条][、：:\s]*|【[^】]{1,12}】\s*$)")
NAME = r"[一-龥]{2,4}"


def meeting_date_of(path, text, given):
    if given:
        d = parse_date(given)
        if d is None:
            raise hk.UserError("--date 要写成 2026-12-01 这样")
        return d, "--date"
    stem = path.stem.translate(FW)
    for pat in (r"(\d{4})[-_.年](\d{1,2})[-_.月](\d{1,2})", r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)"):
        mt = re.search(pat, stem)
        if mt:
            try:
                return date(int(mt.group(1)), int(mt.group(2)), int(mt.group(3))), "文件名"
            except ValueError:
                pass
    for line in text.splitlines()[:30]:
        mt = re.search(r"(?:会议)?(?:时间|日期)\s*[:：]\s*(.+)", line.translate(FW))
        if mt:
            s = mt.group(1)
            mm = re.search(r"(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})", s)
            if mm:
                try:
                    return date(int(mm.group(1)), int(mm.group(2)), int(mm.group(3))), "正文「时间」"
                except ValueError:
                    pass
    raise hk.UserError(f"{path.name}：文件名和正文「时间：」里都没抽到会议日期，"
                       "相对日期（下周五、月底）没法换算；加 --date 2026-12-01 指定开会那天")


def meeting_title(path, text):
    for line in text.splitlines()[:8]:
        s = re.sub(r"^#+\s*", "", line).strip()
        if s and not re.match(r"^(时间|日期|地点|参会|主持|记录)", s.lstrip("-* ")):
            return clip(s, 40)
    t = re.sub(r"\d{4}[-_.年]?\d{1,2}[-_.月]?\d{1,2}日?", "", path.stem).strip(" _-")
    return t or path.stem


def participants(text):
    out = []
    for line in text.splitlines()[:40]:
        mt = re.search(r"(?:参会人员?|参会|出席人?员?|与会人员?|参加人员?|主持人?|记录人?)\s*[:：]\s*(.+)", line)
        if mt:
            for p in re.split(r"[、,，;；\s/]+", mt.group(1)):
                p = re.sub(r"[（(].*", "", p).strip()
                if 2 <= len(p) <= 4 and re.fullmatch(NAME, p) and p not in out and p not in NOT_NAME:
                    out.append(p)
    return out


def is_section_head(line):
    s = HEADING.sub("", line).strip().strip("【】[]：: ").lower()
    if not s or len(s) > 24:
        return False
    if any(w in s for w in ("回顾", "进展", "完成情况", "复盘", "检查")):
        return False
    return any(w in s for w in SECTION_WORDS)


def is_heading(line):
    s = line.strip()
    if not s:
        return False
    if HEADING.match(s) and not BULLET.match(s):
        return True
    return len(s) <= 16 and s.endswith(("：", ":")) and not BULLET.match(s)


def find_owner(body, people):
    """返回 (负责人列表, 是否待确认, 去掉负责人写法后的事项)"""
    owners, unsure = [], False
    t = body

    def add(n):
        n = n.strip()
        if n and n not in owners and n not in NOT_NAME:
            owners.append(n)

    # @张三 / @Tom
    for mt in list(re.finditer(r"@\s*([A-Za-z][\w.\-]*|[一-龥]{2,8})", t)):
        raw = mt.group(1)
        got = next((p for p in sorted(people, key=len, reverse=True) if raw.startswith(p)), None)
        if got is None:
            m2 = re.match(r"[A-Za-z][\w.\-]*$|[一-龥]{2,4}$", raw)
            if m2:
                got = raw
            else:
                got, unsure = raw[:3], True
        add(got)
        t = t.replace("@" + got, "", 1).replace("@ " + got, "", 1)
    # 负责人：张三、李四
    mt = re.search(r"[（(，,；;\s]*(?:负责人|责任人|执行人|跟进人|owner)\s*[:：为是]?\s*((?:" + NAME + r"|[A-Za-z]+)(?:\s*[、/和]\s*(?:" + NAME + r"|[A-Za-z]+))*)[)）]?", t, re.I)
    if mt:
        for n in re.split(r"\s*[、/和]\s*", mt.group(1)):
            n = next((p for p in people if n.startswith(p)), n)
            add(n[:4])
        t = t[:mt.start()] + t[mt.end():]
    # 由张三负责 / 由张三牵头
    mt = re.search(r"由\s*(" + NAME + r"?)\s*(?:负责|牵头|跟进|落实|主导|对接)", t)
    if mt:
        add(mt.group(1))
        t = t[:mt.start()] + t[mt.end():]
    # 张三牵头 / 张三负责（句首或标点后）
    mt = re.search(r"(?:^|[，,；;。：:\s、（(])(?:请|让|安排)?(" + NAME + r"?)\s*(?:牵头|负责)(?!人)", t)
    if mt and mt.group(1) not in NOT_NAME:
        n = mt.group(1)
        if people and n not in people:
            n2 = next((p for p in people if n.endswith(p)), None)
            n = n2 or n
            unsure = unsure or n2 is None
        add(n)
        t = t[:mt.start(1)] + t[mt.end():]
    # 句首「张三：」「【张三】」
    mt = re.match(r"\s*[【\[]?(" + NAME + r"|[A-Za-z]+)[】\]]?\s*[:：]\s*", t)
    if mt and mt.group(1) not in NOT_NAME and (not people or mt.group(1) in people):
        add(mt.group(1))
        t = t[mt.end():]
    # 句首直接是参会人：「张三 本周四和法务过一遍」
    if not owners and people:
        s = t.lstrip()
        p = next((p for p in sorted(people, key=len, reverse=True) if s.startswith(p)), None)
        if p:
            add(p)
            t = s[len(p):]
    task = re.sub(r"\s{2,}", " ", t)
    task = re.sub(r"^[\s，,；;:：、—\-]+|[\s，,；;、—\-]+$", "", task)
    task = re.sub(r"[，,]\s*[，,]", "，", task)
    return owners, unsure, task


def clean_line(line):
    s = line.strip()
    status = None
    s = BULLET.sub("", s)
    mt = CHECK.match(s)
    if mt:
        status = "已完成" if mt.group(1).strip() else "未开始"
        s = s[mt.end():]
    s = re.sub(r"^(?:TODO|To\s?do|待办|行动项|Action)\s*[:：]?\s*|^【(?:待办|行动项|TODO)】\s*", "", s, flags=re.I)
    return s.strip(), status


def is_marked(line):
    s = BULLET.sub("", line.strip())
    s = CHECK.sub("", s)
    if re.match(r"(?:TODO|To\s?do|待办|行动项|Action)\s*[:：\s]|【(?:待办|行动项|TODO)】", s, re.I):
        return True
    if re.search(r"@\s*[一-龥A-Za-z]", s):
        return True
    if re.search(r"(?:负责人|责任人)\s*[:：]", s):
        return True
    if re.search(r"由\s*" + NAME + r"?\s*(?:负责|牵头)", s):
        return True
    return False


def extract(text, mdate, people):
    """按段落和标记抽行动项；返回 [dict]"""
    items, in_sec = [], False
    lines = text.splitlines()
    for no, raw in enumerate(lines, 1):
        line = raw.strip()
        if not line:
            continue
        if line.startswith("|") and set(line.replace("|", "").strip()) <= set("-: "):
            continue
        if is_section_head(line):
            in_sec = True
            rest = re.split(r"[:：]", line, maxsplit=1)
            if len(rest) == 2 and len(rest[1].strip()) > 4:
                line = rest[1]
            else:
                continue
        elif is_heading(line):
            in_sec = False
            continue
        if not in_sec and not is_marked(line):
            continue
        if re.fullmatch(r"[无暂无—\-。.]+", line):
            continue
        if line.startswith("|"):
            cells = [c.strip() for c in line.strip("|").split("|")]
            if any(c in ("事项", "待办事项", "负责人", "行动项") for c in cells):
                continue
            line = "，".join(c for c in cells if c)
        body, st = clean_line(line)
        if len(body) < 4:
            continue
        owners, ounsure, task = find_owner(body, people)
        due, due_raw, dunsure, why = parse_due(body, mdate)
        task = re.sub(r"[，,；;]?\s*(?:截止|期限|deadline)\s*[:：]?\s*$", "", task, flags=re.I).strip("，,；; ")
        task = re.sub(r"(?:截止|期限)\s*[:：]\s*", "", task)
        flags = []
        if not owners:
            flags.append("负责人待确认（纪要里没写谁做）")
        elif ounsure:
            flags.append("负责人待确认（写法认不准）")
        if due is None and not due_raw:
            flags.append("截止日待确认（纪要里没写）")
        elif dunsure:
            flags.append("截止日待确认（" + (why or "说法不明确") + "）")
        items.append({"task": task, "owner": "、".join(owners), "due": due, "due_raw": due_raw,
                      "status": st or "未开始", "flag": "；".join(flags), "raw": line.strip(), "line": no,
                      "why": why})
    return items


# ---------- 读待办表 / 台账 ----------

def read_sheet(f, sheet=None):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。台账要是 .xlsx")
    names = [sheet] if sheet else wb.sheetnames
    if sheet and sheet not in wb.sheetnames:
        raise hk.UserError(f"{f.name} 里没有「{sheet}」这张表；现有：" + "、".join(wb.sheetnames))
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        for i, r in enumerate(rows[:10]):
            cols = match_cols(r)
            if "task" in cols and (best is None or len(cols) > len(best[2])):
                best = (nm, rows, cols, i)
    meetings = []
    if "会议记录" in wb.sheetnames:
        for r in list(wb["会议记录"].iter_rows(values_only=True))[1:]:
            if r and r[0]:
                meetings.append([sval(x) for x in r[:5]])
    if best is None:
        raise hk.UserError(f"{f.name} 里没认出「事项」列：表头写 事项 / 待办事项 / 任务，放在前几行")
    return best[0], best[1], best[2], best[3], meetings


def match_cols(row):
    hs = [norm_head(h) for h in (row or [])]
    found, used = {}, set()
    for k in FIELD_ORDER:
        for j, h in enumerate(hs):
            if j not in used and h and h in [norm_head(a) for a in ALIASES[k]]:
                found[k] = j
                used.add(j)
                break
    return found


def norm_status(v):
    s = sval(v)
    if not s:
        return "", True
    low = s.lower().replace(" ", "")
    for k, al in STATUS_ALIAS.items():
        if low == k or low in [a.replace(" ", "") for a in al]:
            return k, s == k
    for k, al in STATUS_ALIAS.items():
        if any(len(a) >= 2 and a in low for a in al if not a.isascii()):
            return k, False
    return None, False


def load_table(f, sheet=None, mdate=None):
    nm, rows, cols, hr, meetings = read_sheet(f, sheet)
    recs = []
    for i, r in enumerate(rows[hr + 1:], hr + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        if not any(sval(x) for x in r):
            continue
        rec = {"row": i, "id": sval(g("id")), "meeting": sval(g("meeting")), "mdate_raw": g("mdate"),
               "task": sval(g("task")), "owner": sval(g("owner")), "due_cell": g("due"),
               "due_raw": sval(g("due_raw")), "status_raw": sval(g("status")), "done_cell": g("done"),
               "flag": sval(g("flag")), "raw": sval(g("raw")), "note": sval(g("note"))}
        rec["mdate"] = parse_date(rec["mdate_raw"]) or mdate
        rec["due"] = parse_date(rec["due_cell"])
        rec["done"] = parse_date(rec["done_cell"])
        st, _ = norm_status(rec["status_raw"])
        rec["status"] = st or "未开始"
        recs.append(rec)
    return nm, cols, recs, meetings


# ---------- 去重 ----------

def simkey(s):
    t = strip_due(str(s or ""))
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    t = re.sub(r"(继续|再次|再|尽快|完成|负责|牵头|跟进|一下|上次|没修完|发群里|给到|初稿|前)", "", t)
    return re.sub(r"[\W_]+", "", t.lower())


def similar(a, b):
    x, y = simkey(a), simkey(b)
    if not x or not y:
        return 0.0
    r = SequenceMatcher(None, x, y).ratio()
    bx = {x[i:i + 2] for i in range(len(x) - 1)} or {x}
    by = {y[i:i + 2] for i in range(len(y) - 1)} or {y}
    cover = len(bx & by) / min(len(bx), len(by))
    return max(r, cover * 0.9)


def owners_of(s):
    return {p for p in re.split(r"[、/,，\s]+", s or "") if p}


def find_dup(item, pool):
    best = None
    for o in pool:
        if o.get("status") == "已取消":
            continue
        a, b = owners_of(item["owner"]), owners_of(o["owner"])
        if a and b and not (a & b):
            continue
        need = DUP_SAME if (a and b) else DUP_BLANK
        s = similar(item["task"], o["task"])
        if s >= need and (best is None or s > best[0]):
            best = (s, o)
    return best


# ---------- 台账 Excel ----------

def style_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


LEDGER_W = [7, 18, 11, 40, 12, 11, 12, 8, 11, 30, 40, 20]


def write_ledger(out, recs, meetings):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "待办台账"
    style_head(ws, LEDGER_HEAD, LEDGER_W)
    for i, d in enumerate(recs, 2):
        vals = [d["id"], d["meeting"], d["mdate"], d["task"], d["owner"], d["due"], d["due_raw"],
                d["status"], d.get("done"), d["flag"], d["raw"], d.get("note", "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j in (4, 10, 11):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if "可能重复" in d["flag"]:
            ws.cell(i, 10).fill = PatternFill("solid", fgColor=BLUE)
        elif "待确认" in d["flag"]:
            ws.cell(i, 10).fill = PatternFill("solid", fgColor=YELLOW)
        if d["status"] in ("已完成", "已取消"):
            for j in (1, 4, 8):
                ws.cell(i, j).fill = PatternFill("solid", fgColor=GREY)
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUS) + '"', allow_blank=True,
                        errorTitle="状态", error="只能填：" + "、".join(STATUS))
    ws.add_data_validation(dv)
    dv.add(f"H2:H{max(len(recs) + 200, 300)}")
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:L{len(recs) + 1}"

    w2 = wb.create_sheet("会议记录")
    style_head(w2, ["会议", "会议日期", "来源文件", "抽出条数", "合并时间"], [24, 12, 30, 10, 18])
    for i, m in enumerate(meetings, 2):
        for j, v in enumerate(m, 1):
            w2.cell(i, j, v)

    w3 = wb.create_sheet("填写说明")
    tips = [
        "改「状态」就行：未开始 / 进行中 / 已完成 / 已取消（下拉可选）。写「完成」「done」「√」也认，update 会统一成标准写法。",
        "截止日期写成 2026-12-10；只写「12/10」「下周五」update 会按会议日期换算，换算不了的会标出来。",
        "「标记」列写着「可能重复」的：确认是同一件事就把其中一条状态改成「已取消」，备注写并入哪条；不是就把标记清掉。",
        "「标记」列写着「待确认」的：补上负责人或截止日期后清掉标记。",
        "加新会议：add 新纪要.txt --ledger 本台账.xlsx；出催办：report 本台账.xlsx。",
        "编号一旦生成别改，催办清单和日历都靠它对应。",
    ]
    w3.column_dimensions["A"].width = 110
    for i, t in enumerate(tips, 1):
        w3.cell(i, 1, t).alignment = Alignment(wrap_text=True)
    wb.save(str(out))


def next_id(recs):
    n = 0
    for r in recs:
        mt = re.fullmatch(r"A(\d+)", r.get("id") or "")
        if mt:
            n = max(n, int(mt.group(1)))
    return n + 1


# ---------- add ----------

def read_source(f, given):
    suf = f.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        md0 = None
        if given:
            md0 = parse_date(given)
            if md0 is None:
                raise hk.UserError("--date 要写成 2026-12-01 这样")
        else:
            try:
                md0, _ = meeting_date_of(f, "", None)
            except hk.UserError:
                md0 = None
        _, cols, recs, _ = load_table(f, None, md0)
        if "owner" not in cols:
            print("提示：待办表里没认出「负责人」列，全部标成负责人待确认。")
        items = []
        for r in recs:
            if not r["task"]:
                continue
            flags = []
            due, due_raw = r["due"], sval(r["due_cell"])
            if due is None and due_raw:
                base = r["mdate"]
                if base is None:
                    flags.append("截止日待确认（相对日期没法换算：缺会议日期，加 --date）")
                else:
                    due, _, uns, why = parse_due(due_raw, base)
                    if due is None or uns:
                        flags.append("截止日待确认（" + (why or "写法认不出") + "）")
            elif due is None:
                flags.append("截止日待确认（表里没写）")
            if not r["owner"]:
                flags.append("负责人待确认（表里没写）")
            items.append({"task": r["task"], "owner": r["owner"], "due": due, "due_raw": due_raw if due_raw != fmt_d(due) else "",
                          "status": r["status"], "flag": "；".join(flags), "raw": r["raw"] or r["task"],
                          "line": r["row"], "mdate": r["mdate"], "meeting": r["meeting"]})
        mdate = md0 or next((i["mdate"] for i in items if i.get("mdate")), None) or date.today()
        return f.stem, mdate, "待办表" if md0 is None and not given else ("--date" if given else "文件名"), [], items
    if suf not in (".txt", ".md", ".docx", ".markdown"):
        raise hk.UserError(f"{f.name}：纪要只认 .txt、.md、.docx，待办表认 .xlsx")
    text = hk.read_text(f)
    if not text.strip():
        raise hk.UserError(f"{f.name} 是空的")
    mdate, src = meeting_date_of(f, text, given)
    people = participants(text)
    items = extract(text, mdate, people)
    return meeting_title(f, text), mdate, src, people, items


def cmd_add(a):
    f = hk.need_file(a.file)
    title, mdate, src, people, items = read_source(f, a.date)
    title = a.title or title
    print(f"会议：{title}　日期 {mdate.isoformat()}（{WEEK[mdate.weekday()]}，取自{src}）")
    if people:
        print("参会人：" + "、".join(people) + "（用来认负责人）")
    if not items:
        raise hk.UserError("没抽到行动项：纪要里把待办写在「待办 / 行动项 / 下一步」标题下面，一行一条；"
                           "或者在行里写 @张三、负责人：张三、由张三负责")

    old, meetings = [], []
    if a.ledger:
        lf = hk.need_file(a.ledger, ".xlsx")
        _, _, recs, meetings = load_table(lf)
        for r in recs:
            old.append({"id": r["id"], "meeting": r["meeting"], "mdate": r["mdate"], "task": r["task"],
                        "owner": r["owner"], "due": r["due"], "due_raw": r["due_raw"], "status": r["status"],
                        "done": r["done"], "flag": r["flag"], "raw": r["raw"], "note": r["note"]})
        if any(m[2] == f.name and m[1] == mdate.isoformat() for m in meetings):
            if not a.force:
                raise hk.UserError(f"{f.name}（{mdate}）已经合并进这本台账了；确实要再加一遍，加 --force")
        print(f"台账：{lf.name}，已有 {len(old)} 条，来自 {len(meetings)} 次会议")

    nid = next_id(old)
    new = []
    for it in items:
        d = {"id": f"A{nid:03d}", "meeting": it.get("meeting") or title, "mdate": it.get("mdate") or mdate,
             "task": it["task"], "owner": it["owner"], "due": it["due"], "due_raw": it["due_raw"],
             "status": it["status"], "done": None, "flag": it["flag"], "raw": it["raw"], "note": ""}
        hit = find_dup(d, old + new)
        if hit:
            s, o = hit
            tag = f"可能重复：和 {o['id']}（{o['mdate'] or ''} {clip(o['task'], 24)}）像，相似度 {s:.0%}，没自动合并"
            d["flag"] = (d["flag"] + "；" if d["flag"] else "") + tag
            d["dup"] = o["id"]
        nid += 1
        new.append(d)

    print(f"\n抽出 {len(new)} 条行动项：")
    for d in new:
        due = md(d["due"]) if d["due"] else "—"
        raw = f"（原文「{d['due_raw']}」）" if d["due_raw"] and d["due"] else ""
        print(f"  {d['id']}  {d['owner'] or '【负责人？】'}｜{clip(d['task'], 40)}｜截止 {due}{raw}")
        if d["flag"]:
            for fl in d["flag"].split("；"):
                print(f"         ⚠ {fl}")
    meetings.append([title, mdate.isoformat(), f.name, str(len(new)), datetime.now().strftime("%Y-%m-%d %H:%M")])
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(outdir / (Path(a.ledger).name if a.ledger else "待办台账.xlsx"))
    write_ledger(out, old + new, meetings)
    ndup = sum(1 for d in new if d.get("dup"))
    nq = sum(1 for d in new if "待确认" in d["flag"])
    print(f"\n合并后台账共 {len(old) + len(new)} 条（本次新增 {len(new)}，可能重复 {ndup}，待确认 {nq}）")
    print(f"  {out}")
    print("可能重复的没有自动合并：打开台账看「标记」列，是同一件事就把一条改成「已取消」。")
    print("接着：改完状态跑 update，要催办跑 report。")
    return 0


# ---------- update ----------

def cmd_update(a):
    f = hk.need_file(a.file, ".xlsx")
    today = base_date(a)
    _, cols, recs, meetings = load_table(f)
    changed, bad = [], []
    for r in recs:
        st, exact = norm_status(r["status_raw"])
        if st is None:
            bad.append((r, f"状态「{r['status_raw']}」认不出，按未开始处理"))
            st = "未开始"
        elif not exact and r["status_raw"]:
            changed.append((r, f"状态「{r['status_raw']}」→「{st}」"))
        if r["status_raw"] and r["status_raw"].lower() in ("重复", "已合并", "合并") and "重复" not in r["note"]:
            r["note"] = (r["note"] + "；" if r["note"] else "") + "标为重复，已取消"
        r["status"] = st
        if st == "已完成" and r["done"] is None:
            if r["done_cell"] not in (None, ""):
                bad.append((r, f"完成日期「{sval(r['done_cell'])}」认不出，按今天记"))
            r["done"] = today
            changed.append((r, f"补完成日期 {today.isoformat()}"))
        if r["due"] is None and r["due_cell"] not in (None, ""):
            base = r["mdate"]
            d = None
            if base:
                d, _, uns, why = parse_due(sval(r["due_cell"]), base)
            if d and not uns:
                r["due_fixed"] = True
                changed.append((r, f"截止「{sval(r['due_cell'])}」→ {d.isoformat()}"))
                r["due_raw"] = r["due_raw"] or sval(r["due_cell"])
                r["due"] = d
            else:
                bad.append((r, f"截止「{sval(r['due_cell'])}」认不出，写成 2026-12-10 这样"))
        fl = [x for x in r["flag"].split("；") if x]
        if r["owner"]:
            fl = [x for x in fl if not x.startswith("负责人待确认")]
        if r["due"] and (r.get("due_fixed") or r["due_cell"] is None or not isinstance(r["due_cell"], str)):
            # 用户补了日期才清；规则换算出来但拿不准的（「会议就在月底」这类）留着，等人改过状态后再清
            fl = [x for x in fl if not (x.startswith("截止日待确认") and
                                        ("没写" in x or "没有具体日期" in x or r.get("due_fixed")))]
        if r["status"] == "已取消":
            fl = [x for x in fl if not x.startswith("可能重复")]
        if "；".join(fl) != r["flag"]:
            changed.append((r, "清掉已处理的标记"))
        r["flag"] = "；".join(fl)
    gone = {r["id"] for r in recs if r["status"] == "已取消"}
    for r in recs:
        mt = re.search(r"可能重复：和 (A\d+)", r["flag"])
        if mt and mt.group(1) in gone and r["status"] in OPEN:
            r["flag"] = "；".join(x for x in r["flag"].split("；") if not x.startswith("可能重复"))
            r["note"] = (r["note"] + "；" if r["note"] else "") + f"{mt.group(1)} 已取消，以本条为准"
            changed.append((r, f"{mt.group(1)} 已取消，清掉可能重复标记"))
    ids = [r["id"] for r in recs]
    nid = next_id([{"id": i} for i in ids])
    seen = set()
    for r in recs:
        if not r["id"] or r["id"] in seen:
            old_id = r["id"]
            r["id"] = f"A{nid:03d}"
            nid += 1
            changed.append((r, f"编号{'重复' if old_id else '空着'}，改成 {r['id']}"))
        seen.add(r["id"])
    out_recs = [{"id": r["id"], "meeting": r["meeting"], "mdate": r["mdate"], "task": r["task"],
                 "owner": r["owner"], "due": r["due"], "due_raw": r["due_raw"], "status": r["status"],
                 "done": r["done"], "flag": r["flag"], "raw": r["raw"], "note": r["note"]} for r in recs]
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(outdir / f.name)
    write_ledger(out, out_recs, meetings)
    cnt = {s: sum(1 for r in recs if r["status"] == s) for s in STATUS}
    print(f"读回台账：{f.name}，{len(recs)} 条　" + "　".join(f"{k} {v}" for k, v in cnt.items()))
    if changed:
        print(f"\n整理了 {len(changed)} 处：")
        for r, w in changed[:30]:
            print(f"  {r['id']} {clip(r['task'], 26)}：{w}")
    if bad:
        print(f"\n⚠ 要人看的 {len(bad)} 处：")
        for r, w in bad:
            print(f"  第 {r['row']} 行 {r['id']} {clip(r['task'], 26)}：{w}")
    print(f"\n已存成新文件（原表不动）：\n  {out}")
    return 0


# ---------- report ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def classify(r, today):
    if r["status"] not in OPEN:
        return "已结"
    tags = []
    if r["due"] is not None:
        left = (r["due"] - today).days
        r["left"] = left
        if left < 0:
            tags.append("逾期")
        elif left <= SOON:
            tags.append("即将到期")
    else:
        r["left"] = None
        tags.append("无截止日")
    if not r["owner"]:
        tags.append("无负责人")
    return "、".join(tags) or "正常"


def ics_esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = " ", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n".join(out)          # 续行自带开头的一个空格


def write_ics(out, person, recs):
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//会议待办//CN", "CALSCALE:GREGORIAN",
             "METHOD:PUBLISH", f"X-WR-CALNAME:{ics_esc(person)}的会议待办"]
    for r in recs:
        uid = hashlib.md5(f"{r['id']}|{r['task']}|{person}".encode("utf-8")).hexdigest()[:24] + "@hopkit"
        summ = f"[待办 {r['id']}] {r['task']}"
        desc = (f"来自 {r['mdate'] or ''} {r['meeting']}；负责人 {r['owner']}；截止 {fmt_d(r['due'])}"
                + (f"（纪要原文「{r['due_raw']}」）" if r['due_raw'] else "") + f"；当前状态 {r['status']}")
        lines += ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}",
                  f"DTSTART;VALUE=DATE:{r['due']:%Y%m%d}",
                  f"DTEND;VALUE=DATE:{r['due'] + timedelta(days=1):%Y%m%d}",
                  f"SUMMARY:{ics_esc(summ)}", f"DESCRIPTION:{ics_esc(desc)}", "TRANSP:TRANSPARENT",
                  "BEGIN:VALARM", "ACTION:DISPLAY", "TRIGGER:-PT15H", f"DESCRIPTION:{ics_esc('明天截止：' + r['task'])}",
                  "END:VALARM", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s)[:20] or "未命名"


def report_xlsx(out, recs, today, people):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"会议待办跟踪（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    open_ = [r for r in recs if r["status"] in OPEN]
    cnt = lambda k: sum(1 for r in open_ if k in r["cls"])  # noqa: E731
    lines = [f"共 {len(recs)} 条：未结 {len(open_)}、已完成 {sum(r['status'] == '已完成' for r in recs)}、"
             f"已取消 {sum(r['status'] == '已取消' for r in recs)}",
             f"未结里：逾期 {cnt('逾期')}、{SOON} 天内到期 {cnt('即将到期')}、无负责人 {cnt('无负责人')}、"
             f"无截止日 {cnt('无截止日')}、可能重复 {sum('可能重复' in r['flag'] for r in open_)}"]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    head = ["负责人", "未结", "逾期", "3天内到期", "无截止日", "进行中", "已完成", "最早截止"]
    style_head(ws, head, [14, 8, 8, 10, 10, 8, 8, 14], row=5)
    r0 = 6
    for p in people:
        mine = [r for r in recs if p in owners_of(r["owner"])] if p != "（无负责人）" else [r for r in recs if not r["owner"]]
        op = [r for r in mine if r["status"] in OPEN]
        dues = [r["due"] for r in op if r["due"]]
        vals = [p, len(op), sum("逾期" in r["cls"] for r in op), sum("即将到期" in r["cls"] for r in op),
                sum("无截止日" in r["cls"] for r in op), sum(r["status"] == "进行中" for r in op),
                sum(r["status"] == "已完成" for r in mine), min(dues) if dues else None]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r0, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
        if vals[2]:
            ws.cell(r0, 3).fill = PatternFill("solid", fgColor=RED)
        if vals[3]:
            ws.cell(r0, 4).fill = PatternFill("solid", fgColor=YELLOW)
        r0 += 1
    ws.cell(r0 + 1, 1, DISCLAIM).alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=r0 + 1, start_column=1, end_row=r0 + 1, end_column=8)
    ws.row_dimensions[r0 + 1].height = 48

    def detail(name, rows):
        w = wb.create_sheet(name)
        hd = ["编号", "提醒", "剩余天数", "负责人", "事项", "截止日期", "截止原文", "状态", "会议", "会议日期", "标记"]
        style_head(w, hd, [7, 16, 9, 12, 40, 11, 12, 8, 18, 11, 34])
        for i, r in enumerate(rows, 2):
            vals = [r["id"], r["cls"], r.get("left"), r["owner"], r["task"], r["due"], r["due_raw"], r["status"],
                    r["meeting"], r["mdate"], r["flag"]]
            for j, v in enumerate(vals, 1):
                c = w.cell(i, j, v)
                if isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                if j in (5, 11):
                    c.alignment = Alignment(wrap_text=True, vertical="top")
            fill = RED if "逾期" in r["cls"] else YELLOW if ("即将到期" in r["cls"] or "无负责人" in r["cls"]) \
                else GREY if r["cls"] == "已结" else None
            if fill:
                w.cell(i, 2).fill = PatternFill("solid", fgColor=fill)
        w.freeze_panes = "C2"
        w.auto_filter.ref = f"A1:K{len(rows) + 1}"
        if not rows:
            w.cell(2, 5, "没有")

    order = lambda r: (r["cls"] == "已结", r["due"] or date.max, r["id"])  # noqa: E731
    detail("待办台账", sorted(recs, key=order))
    detail("需催办", sorted([r for r in open_ if r["cls"] != "正常"], key=order))
    detail("可能重复", [r for r in recs if "可能重复" in r["flag"] and r["status"] != "已取消"])
    wb.save(str(out))


def remind_md(recs, today, people):
    open_ = [r for r in recs if r["status"] in OPEN]
    L = [f"# 会议待办催办清单（{today.month}月{today.day}日）", ""]
    nov = sum("逾期" in r["cls"] for r in open_)
    nsoon = sum("即将到期" in r["cls"] for r in open_)
    L.append(f"未结 {len(open_)} 条：逾期 {nov} 条，{SOON} 天内到期 {nsoon} 条，"
             f"没定负责人 {sum(not r['owner'] for r in open_)} 条，没写截止日 {sum(r['due'] is None for r in open_)} 条。")
    L.append("")

    def line(r):
        if r["due"] is None:
            tag = "【没定截止日】"
        elif r["left"] < 0:
            tag = f"【逾期 {-r['left']} 天】"
        elif r["left"] == 0:
            tag = "【今天截止】"
        elif r["left"] <= SOON:
            tag = f"【还剩 {r['left']} 天】"
        else:
            tag = ""
        due = f"截止 {md(r['due'])}" if r["due"] else "截止待定"
        st = "，进行中" if r["status"] == "进行中" else ""
        return f"- {tag}{r['task']}（{due}{st}；{r['mdate'].month if r['mdate'] else ''}月{r['mdate'].day if r['mdate'] else ''}日{r['meeting']}，{r['id']}）"

    for p in people:
        if p == "（无负责人）":
            continue
        mine = sorted([r for r in open_ if p in owners_of(r["owner"]) and r["cls"] != "正常"],
                      key=lambda r: (r["due"] or date.max, r["id"]))
        if not mine:
            continue
        ov = sum("逾期" in r["cls"] for r in mine)
        L.append(f"## @{p}" + (f"（逾期 {ov} 条）" if ov else ""))
        L += [line(r) for r in mine]
        L.append("麻烦更新一下进度，完成了回个「已完成」；做不完的说一下新的时间。")
        L.append("")
    no = [r for r in open_ if not r["owner"]]
    if no:
        L.append("## 还没定负责人（请主持人认领或指派）")
        L += [line(r) for r in no]
        L.append("")
    nodue = [r for r in open_ if r["owner"] and r["due"] is None]
    if nodue:
        L.append("## 没写截止日（上面已按人列过，这里汇总给主持人定时间）")
        L += [f"- @{r['owner']} {r['task']}（{r['id']}）" for r in nodue]
        L.append("")
    ok = [r for r in open_ if r["cls"] == "正常"]
    if ok:
        L.append(f"另有 {len(ok)} 条在正常推进，离截止还有 {SOON} 天以上，这次不催。")
        L.append("")
    L.append("---")
    L.append(f"> {DISCLAIM}")
    return "\n".join(L) + "\n"


def cmd_report(a):
    f = hk.need_file(a.file, ".xlsx")
    today = base_date(a)
    _, cols, recs, _ = load_table(f)
    if not recs:
        raise hk.UserError("台账里一条待办也没有")
    for r in recs:
        r["cls"] = classify(r, today)
    people = []
    for r in recs:
        for p in owners_of(r["owner"]):
            if p not in people:
                people.append(p)
    people.sort(key=lambda p: (-sum(1 for r in recs if p in owners_of(r["owner"]) and "逾期" in r["cls"]), p))
    if any(not r["owner"] for r in recs):
        people.append("（无负责人）")
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xl = hk.new_path(outdir / "待办报告.xlsx")
    report_xlsx(xl, recs, today, people)
    mdf = hk.new_path(outdir / "催办清单.md")
    mdf.write_text(remind_md(recs, today, people), encoding="utf-8")
    ics_files = []
    for p in people:
        if p == "（无负责人）":
            continue
        mine = [r for r in recs if p in owners_of(r["owner"]) and r["status"] in OPEN and r["due"]]
        if not mine:
            continue
        o = hk.new_path(outdir / f"待办日历_{safe_name(p)}.ics")
        write_ics(o, p, sorted(mine, key=lambda r: r["due"]))
        ics_files.append((p, len(mine), o))

    open_ = [r for r in recs if r["status"] in OPEN]
    print(f"台账：{f.name}，{len(recs)} 条，未结 {len(open_)}　基准日 {today.isoformat()}")
    for k in ("逾期", "即将到期", "无负责人", "无截止日"):
        rs = [r for r in open_ if k in r["cls"]]
        print(f"  {k if k != '即将到期' else f'{SOON} 天内到期'}：{len(rs)}" +
              ("　" + "、".join(f"{r['id']}{r['owner'] or '?'}" for r in rs[:8]) if rs else ""))
    print("\n输出：")
    print(f"  {xl}")
    print(f"  {mdf}　（按人分组，可以直接贴进群）")
    for p, n, o in ics_files:
        print(f"  {o}　（{p} {n} 条）")
    skipped = [r for r in open_ if r["owner"] and r["due"] is None]
    if skipped:
        print(f"没截止日的 {len(skipped)} 条不进日历，催办清单里单独列了。")
    return 0


# ---------- check ----------

def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx")
    nm, cols, recs, meetings = load_table(f)
    print(f"检查台账：{f.name}（工作表「{nm}」，{len(recs)} 条，{len(meetings)} 次会议）")
    print("认出：" + "、".join(LEDGER_HEAD[FIELD_ORDER.index(k)] for k in FIELD_ORDER if k in cols))
    bad, warn = [], []
    for k, nmz in (("owner", "负责人"), ("due", "截止日期"), ("status", "状态")):
        if k not in cols:
            bad.append((0, "", f"没有「{nmz}」列", f"表头加一列「{nmz}」"))
    ids = {}
    for r in recs:
        tag = r["id"] or "（无编号）"
        st, exact = norm_status(r["status_raw"])
        if st is None:
            bad.append((r["row"], tag, f"状态「{r['status_raw']}」不在 {'/'.join(STATUS)} 里",
                        "改成下拉里的四个之一；update 只认得常见写法"))
        elif not r["status_raw"]:
            warn.append((r["row"], tag, "状态空着", "按未开始算；建议填上"))
        elif not exact:
            warn.append((r["row"], tag, f"状态写成「{r['status_raw']}」", f"会按「{st}」算，update 会统一写法"))
        if not r["task"]:
            bad.append((r["row"], tag, "事项空着", "补上要做的事，或者整行删掉"))
        if not r["owner"] and (st or "未开始") in OPEN:
            bad.append((r["row"], tag, "负责人空着", "补上谁做；纪要里没写的找主持人定"))
        dc = r["due_cell"]
        if dc not in (None, "") and r["due"] is None:
            bad.append((r["row"], tag, f"截止日期「{sval(dc)}」不是日期格式", "写成 2026-12-10；相对说法跑 update 能换算的会自动改"))
        elif dc in (None, "") and (st or "未开始") in OPEN:
            warn.append((r["row"], tag, "没有截止日期", "不进日历，也没法判断逾期；补个日期"))
        if r["mdate_raw"] not in (None, "") and parse_date(r["mdate_raw"]) is None:
            bad.append((r["row"], tag, f"会议日期「{sval(r['mdate_raw'])}」不是日期格式", "写成 2026-11-30"))
        if r["due"] and r["mdate"] and r["due"] < r["mdate"]:
            warn.append((r["row"], tag, f"截止 {r['due']} 早于会议日期 {r['mdate']}", "多半是年份写错了"))
        if r["done_cell"] not in (None, "") and r["done"] is None:
            bad.append((r["row"], tag, f"完成日期「{sval(r['done_cell'])}」不是日期格式", "写成 2026-12-03"))
        if st == "已完成" and r["done_cell"] in (None, ""):
            warn.append((r["row"], tag, "已完成但没写完成日期", "update 会按当天补上"))
        if r["id"]:
            if r["id"] in ids:
                bad.append((r["row"], tag, f"编号和第 {ids[r['id']]} 行重复", "update 会给后一条重新编号"))
            ids.setdefault(r["id"], r["row"])
        if "可能重复" in r["flag"] and (st or "") in OPEN:
            warn.append((r["row"], tag, "标着可能重复还没处理", "是同一件事就把一条改成已取消"))
    for tg, title_, rows in (("✘", "必须改", bad), ("⚠", "留意", warn)):
        print(f"\n{tg} {title_}（{len(rows)}）")
        for i, (row, tag, what, fix) in enumerate(rows[:40], 1):
            pos = f"第 {row} 行 {tag}" if row else "表头"
            print(f"  {i}. {pos}：{what}\n     怎么改：{fix}")
        if len(rows) > 40:
            print(f"  ……还有 {len(rows) - 40} 条")
    print(f"\n合计：{len(recs)} 条，✘ {len(bad)}，⚠ {len(warn)}")
    print("先改 ✘ 再跑 report；不然逾期和催办会漏人。" if bad else "✘ 没有，可以跑 report。")
    return 0


# ---------- sample ----------

def cmd_sample(a):
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    today = date.today()
    m1 = today - timedelta(days=today.weekday() + 7)   # 上周一
    m2 = m1 + timedelta(days=7)                         # 本周一
    t1 = f"""产品周会纪要
时间：{m1.year}年{m1.month}月{m1.day}日 14:00-15:30
地点：3 楼大会议室
参会人：张三、李四、王五、赵六、陈晨
主持：张三　记录：陈晨

一、上周进展
1. 新版首页已灰度 20%，转化率持平。李四负责的竞品调研完成一半。
2. 登录页验证码偶发不显示，影响约 0.3% 的用户。

二、讨论
1. 年终活动预算还没批，市场部希望尽早定。
2. 供应商报价要多比几家。

三、行动项
1. @李四 整理竞品功能对比表，{(m1 + timedelta(days=10)).month}月{(m1 + timedelta(days=10)).day}日前发群里
2. 王五：修复登录页验证码偶发不显示的问题，下周三前上线
3. 由赵六负责联系三家供应商报价，本周内给到初稿
4. 首页灰度扩大到 50% 的评估报告，陈晨牵头，月底前完成
5. 整理客户反馈分类口径，负责人：张三，截止：{(m1 + timedelta(days=5)).month}月{(m1 + timedelta(days=5)).day}日
6. 更新对外帮助中心文档，尽快
7. 下次会议前确认年终活动预算，负责人：王五

四、其他
TODO：赵六 3个工作日内把会议室预订规则发全员
"""
    t2 = f"""# 产品周会纪要（第 {m2.isocalendar()[1]} 周）

- 时间：{m2.year}年{m2.month}月{m2.day}日 14:00
- 参会人：张三、李四、王五、赵六、陈晨、周敏

## 上周待办回顾
- 供应商报价三家已收齐，赵六这项完成。
- 验证码问题定位到 CDN 缓存，还没修完。

## 待办
- [ ] @李四 继续整理竞品功能对比表，补上价格维度，周五前发群里
- [ ] 王五：修复登录页验证码偶发不显示问题，后天上线（上次没修完）
- [ ] 周敏 牵头梳理新人入职手册，{(m2 + timedelta(days=16)).month}月{(m2 + timedelta(days=16)).day}日前
- [ ] 下周二前确认年会场地，负责人：赵六
- [ ] 陈晨负责输出首页灰度 50% 的数据复盘，下周内
- [ ] 准备 Q1 规划会材料，月底
- [ ] TODO 张三 本周四 和法务过一遍用户协议改动

## 备注
下次例会改到周二上午。
"""
    f1 = hk.new_path(outdir / f"{m1.isoformat()} 产品周会纪要.txt")
    f1.write_text(t1, encoding="utf-8")
    f2 = hk.new_path(outdir / f"{m2.isoformat()} 产品周会纪要.md")
    f2.write_text(t2, encoding="utf-8")
    print("造了两次会议的纪要（日期按今天往回推）：")
    print(f"  {f1}　（{m1}，{WEEK[m1.weekday()]}，8 条行动项，写法各不相同）")
    print(f"  {f2}　（{m2}，{WEEK[m2.weekday()]}，7 条，其中 2 条是上次的延续）")
    print("\n故意留的：一条没写负责人（帮助中心文档 / Q1 规划会材料）、「尽快」「下次会议前」这种没日期的、"
          "下周三 / 本周内 / 月底 / 3 个工作日内 / 后天这些相对说法，以及第二次会议里重复上次的两条。")
    print("\n接着跑：")
    print(f"  add \"{f1.name}\"")
    print(f"  add \"{f2.name}\" --ledger 待办台账.xlsx")
    print("  report 待办台账_2.xlsx　　check 待办台账_2.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读写待办台账和报告 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print("python-docx 能用：能读 .docx 纪要")
    except ImportError:
        print("python-docx 没装：读不了 .docx 纪要（.txt/.md 不受影响），要用就 pip install -r requirements.txt")
    print("行动项是按规则抽的，不调模型；.ics 日历用标准库手写。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ma.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("add", help="从纪要或待办表抽行动项，合并进待办台账")
    c.add_argument("file", help="会议纪要 .txt/.md/.docx，或待办表 .xlsx")
    c.add_argument("--ledger", help="已有的待办台账 .xlsx（不写就新建）")
    c.add_argument("--date", help="会议日期，文件名和正文都没写时用，例如 2026-12-01")
    c.add_argument("--title", help="会议名称（默认取纪要第一行）")
    c.add_argument("--force", action="store_true", help="同一份纪要已经合并过也再加一遍")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("update", help="读回改过状态的台账，统一写法、补完成日期、清掉已处理的标记")
    c.add_argument("file")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--out-dir")
    c = s.add_parser("report", help="标逾期和即将到期，出待办报告 Excel、每人 .ics、催办清单")
    c.add_argument("file")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--out-dir")
    c = s.add_parser("check", help="查台账：状态取值、日期格式、负责人空、编号重复")
    c.add_argument("file")
    c = s.add_parser("sample", help="造两次会议的示例纪要")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"add": cmd_add, "update": cmd_update, "report": cmd_report, "check": cmd_check,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
