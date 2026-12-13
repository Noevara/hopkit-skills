"""考博与复试：时间倒排、研究计划书、导师和院校整理、面试记录导出 Word。

  timeline --json 倒排.json [--out 倒排]
        按报名、交材料、笔试、面试（复试）的日期倒排要做的事：倒排.xlsx、倒排.ics、倒排说明.md
  pages 文件或文件夹 ... [--out 来源] [--url S1=https://…]
        把用户给的官网页面（网页另存的 .html、PDF、Word、txt、md）读成文字，编号 S1、S2…：来源/S1.md …、来源/来源.json
  proposal check 计划书.json --source 材料 ... [--words 5000] [--sections "研究背景,研究内容,…"]
        核对研究计划书：章节、字数、【待补充：…】、参考文献要在材料里找得到、个人经历里的数字和名称要在材料里找得到、
        不写「填补空白」「国际领先」：退出码 2 时看 核对清单.md
  proposal build 计划书.json [--out 计划书] [--map 对照表_请勿发给AI.json]
        生成 研究计划书.docx、研究计划书.md、要你补的.md
  mentors check 整理.json [--pages 来源]
        核对导师和院校整理：每一格都要有来源编号和原文摘录，摘录要在那一页里一字不差地找得到
  mentors build 整理.json [--pages 来源] [--out 整理]
        生成 导师院校对比.xlsx、导师院校对比.md
  docx 文件.md [--out 文件.docx]
        Markdown 导出 Word（面试练习记录用）
  doctor
        查依赖（不联网、不扣费）
退出码 0 完成，2 有要改的（看 核对清单.md），1 出错。日期都由脚本算；页面上没有的信息不补，写「页面上没写」。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import html
import json
import re
import sys
import unicodedata
from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

CHECK_MD = "核对清单.md"
FAIL, WARN = "✗ 必须改", "⚠ 提醒"
DISCLAIMER = "报名时间、招生名额、考核方式等以学校研究生院和学院官网的最新通知为准。"


class UserError(ValueError):
    pass


def today(a=None) -> _dt.date:
    v = getattr(a, "today", None) if a is not None else None
    return _dt.date.fromisoformat(v) if v else _dt.date.today()


def read_json(p: Path, what: str):
    if not p.is_file():
        raise UserError(f"找不到{what}：{p}")
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列）：{e.msg}") from None


def _md_table(head: list[str], rows: list[list[str]]) -> list[str]:
    def cell(x) -> str:
        return str(x if x is not None else "").replace("|", "／").replace("\n", " ").strip()
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    return out + ["| " + " | ".join(cell(c) for c in r) + " |" for r in rows]


def write_check(path: Path, title: str, finds: list, note: str) -> None:
    """finds：[(级别, 位置, 问题, 说明, 怎么改)]"""
    if not finds:
        out = [f"# {title}：核对通过", "", "没有要改的地方。"]
    else:
        out = [f"# {title}：要先改的", "", f"本文件由 phd_tool.py 生成。{note}", ""]
    for lvl in (FAIL, WARN):
        fs = [f for f in finds if f[0] == lvl]
        if fs:
            out += [f"## {lvl}（{len(fs)} 处）", ""] + _md_table(["位置", "问题", "说明", "怎么改"], [list(f[1:5]) for f in fs]) + [""]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(out), encoding="utf-8")


def flat(s: str) -> str:
    """比对用：全角半角统一、去掉空白和引号差异、小写。"""
    s = unicodedata.normalize("NFKC", str(s or ""))
    s = s.translate(str.maketrans({"“": '"', "”": '"', "‘": "'", "’": "'", "—": "-", "–": "-", "·": "·", " ": " "}))
    return re.sub(r"\s+", "", s).lower()


def cjk_len(s: str) -> int:
    """中文按字数，夹着的英文一个词算一个字。"""
    s = str(s or "")
    return len(re.findall(r"[㐀-鿿]", s)) + len(re.findall(r"[A-Za-z]+(?:['’\-][A-Za-z]+)*", s)) + len(re.findall(r"\d+(?:\.\d+)?", s))


# ================================================================ 一、时间倒排

KINDS = ("考博", "复试")
DATE_KEYS = {"考博": ("报名截止", "材料截止", "笔试", "面试"), "复试": ("成绩公布", "复试")}


@dataclass
class Task:
    start: _dt.date
    due: _dt.date
    what: str
    note: str
    anchor: str
    key: bool = False      # 截止日、考试日：日历里提前一天提醒
    late: bool = False     # 照常规节奏已经晚了，压缩到今天开始


def _parse_date(v, what: str) -> _dt.date | None:
    if v in (None, ""):
        return None
    s = str(v).strip()
    m = re.fullmatch(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", s)
    if not m:
        raise UserError(f"「{what}」写成 2027-03-20 这样的日期（现在是「{s[:20]}」）")
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise UserError(f"「{what}」不是有效日期：{s}") from None


def timeline_spec(d) -> dict:
    if not isinstance(d, dict):
        raise UserError("倒排.json 最外层要是 { }")
    kind = str(d.get("类型") or "").strip()
    if kind not in KINDS:
        raise UserError("「类型」写 考博 或 复试")
    dates = {k: _parse_date(d.get(k), k) for k in DATE_KEYS[kind]}
    if kind == "复试" and not dates["复试"]:
        raise UserError("要写「复试」的日期（复试通知里的日子；还没通知的，按往年估一个，并记得通知出来后改了再排）")
    if kind == "考博" and not any(dates.values()):
        raise UserError("报名截止、材料截止、笔试、面试至少写一个日期（招生简章里有；面试还没定的，按往年估）")
    contacted = d.get("已联系导师")
    if isinstance(contacted, str):
        contacted = contacted.strip() in ("是", "已联系", "true", "True", "1")
    return {"类型": kind, "学校": str(d.get("学校") or "").strip()[:60], "日期": dates, "已联系导师": bool(contacted)}


def _span(anchor_day: _dt.date, a: int, b: int) -> tuple[_dt.date, _dt.date]:
    return anchor_day - _dt.timedelta(a), anchor_day - _dt.timedelta(b)


def build_timeline(spec: dict, now: _dt.date) -> tuple[list[Task], list[str]]:
    """按常规节奏从关键日子往前推；已经过了开始日的从今天开始（标「晚了」），关键日子已过的整组不排。"""
    kind, dates = spec["类型"], spec["日期"]
    plan: list[tuple[str, int, int, str, str, bool]] = []   # (锚点, 提前几天开始, 提前几天做完, 事项, 说明, 关键)
    notes: list[str] = []
    if kind == "考博":
        doc_anchor = "材料截止" if dates["材料截止"] else "报名截止" if dates["报名截止"] else "面试" if dates["面试"] else "笔试"
        first = min((k for k in ("报名截止", "材料截止", "面试", "笔试") if dates[k]), key=lambda k: dates[k])
        if not spec["已联系导师"]:
            plan += [(first, 60, 50, "整理简历和成果清单", "论文、项目、获奖按时间列清楚，每一项都要有证明材料", False),
                     (first, 50, 40, "读目标导师近三年的论文，写联系邮件", "邮件写清你做过什么、想做什么、为什么是这位导师；附简历", False),
                     (first, 40, 30, "发联系邮件", "一次发一位，一周没回再联系下一位；不要群发同一封", False)]
        if dates["报名截止"] or dates["材料截止"]:
            plan += [(doc_anchor, 35, 21, "研究计划书初稿", "只写你真实做过的和打算做的；可以用「研究计划书」功能起草，再自己逐句改", False),
                     (doc_anchor, 21, 12, "请导师或师兄师姐看研究计划书，改第二稿", "", False),
                     (doc_anchor, 12, 7, "研究计划书定稿", "按学校给的模板和字数排版", False),
                     (doc_anchor, 30, 25, "请两位专家写推荐信", "把你在他那里做过的事、截止日期写给他；推荐信由专家本人写、本人签字", False),
                     (doc_anchor, 7, 7, "提醒推荐人交推荐信", "", False),
                     (doc_anchor, 21, 10, "开成绩单、学位证明，整理成果证明，扫描备份", "按招生简章的材料清单逐项打勾", False),
                     (doc_anchor, 5, 2, "网上报名、交材料，交之前对一遍清单", "", False)]
        for k in ("报名截止", "材料截止"):
            if dates[k]:
                plan.append((k, 0, 0, k, "以招生简章为准", True))
        if dates["笔试"]:
            plan += [("笔试", 45, 3, "专业课复习", "按招生简章写的参考书目和考试大纲", False),
                     ("笔试", 45, 3, "英语复习（阅读、翻译、写作）", "", False),
                     ("笔试", 0, 0, "笔试", "带准考证、身份证", True)]
        if dates["面试"]:
            plan += [("面试", 21, 14, "做研究计划汇报 PPT（5～10 分钟）", "讲清楚想研究什么问题、为什么值得做、打算怎么做、你有什么基础", False),
                     ("面试", 14, 7, "中英文自我介绍定稿，能脱稿讲", "英文 1～2 分钟；不背稿腔，被打断能接着讲", False),
                     ("面试", 12, 8, "想好常被问的：为什么读博、为什么选这位导师、毕业后打算", "", False),
                     ("面试", 10, 10, "第一次模拟面试", "找同学当考官，或让 AI 当考官练一次（选考博面试）", False),
                     ("面试", 5, 5, "第二次模拟面试", "重点练第一次答得不好的题", False),
                     ("面试", 2, 1, "准备原件和复印件、身份证、准考证，查好路线", "按面试通知的材料清单", False),
                     ("面试", 0, 0, "面试", "", True)]
    else:
        if dates["成绩公布"] and dates["成绩公布"] >= now:
            plan.append(("成绩公布", 0, -3, "查复试分数线、复试细则和招生名额", "学院官网和研招网都看；细则里写了笔试科目、面试方式和成绩怎么算", False))
        else:
            plan.append(("复试", 40, 35, "查复试分数线、复试细则和招生名额", "学院官网和研招网都看；细则里写了笔试科目、面试方式和成绩怎么算", False))
        if not spec["已联系导师"]:
            plan.append(("复试", 30, 20, "给想跟的导师发邮件", "附简历，写清初试成绩、做过什么、想做什么；一次一位", False))
        plan += [("复试", 35, 2, "专业课笔试复习", "按复试细则里的科目和参考书目", False),
                 ("复试", 30, 2, "英语听说练习", "自我介绍、常见问题、本专业常用的英文词", False),
                 ("复试", 21, 14, "整理简历、本科成果和获奖证明", "每一项都要能讲清楚你做了什么", False),
                 ("复试", 14, 10, "想清楚读研计划和研究兴趣", "会被问；只说你真实的打算", False),
                 ("复试", 14, 7, "中英文自我介绍定稿，能脱稿讲", "", False),
                 ("复试", 10, 10, "第一次模拟面试", "找同学当考官，或让 AI 当考官练一次（选考研复试）", False),
                 ("复试", 5, 5, "第二次模拟面试", "重点练第一次答得不好的题", False),
                 ("复试", 3, 1, "准备资格审查材料", "按复试通知：准考证、身份证、学历学位证书或学籍证明、成绩单等", False),
                 ("复试", 0, 0, "复试", "", True)]
    tasks: list[Task] = []
    gone = sorted({a for a, *_ in plan if dates.get(a) and dates[a] < now})
    for a in gone:
        notes.append(f"「{a}」（{dates[a].isoformat()}）已经过了，跟它有关的事没有排")
    for a, s, e, what, note, key in plan:
        day = dates.get(a)
        if not day or day < now:
            continue
        start, due = _span(day, s, e)
        if key:
            tasks.append(Task(day, day, what, note, a, key=True))
            continue
        late = False
        if start < now:
            late = True
            start = now
        if due < now:
            due = min(day, now + _dt.timedelta(max(1, (day - now).days // 3)))
        if due < start:
            due = start
        tasks.append(Task(start, due, what, note, a, late=late))
    if not tasks:
        raise UserError("写的日期都已经过了，没有可以排的事；日期有变就改了再排")
    tasks.sort(key=lambda t: (t.due, t.start, not t.key))
    return tasks, notes


def _esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    b = line.encode("utf-8")
    if len(b) <= 75:
        return line
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out)


def write_ics(path: Path, tasks: list[Task], now: _dt.date, name: str) -> None:
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//phd-apply//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH", f"X-WR-CALNAME:{_esc(name)}"]
    stamp = now.strftime("%Y%m%dT000000Z")
    for t in tasks:
        uid = hashlib.md5(f"{t.what}|{t.anchor}|{t.due}".encode()).hexdigest()[:16]
        title = t.what if t.key else f"{t.what}（{t.start.month}/{t.start.day} 开始）" if t.start != t.due else t.what
        L += ["BEGIN:VEVENT", f"UID:{uid}@phd-apply", f"DTSTAMP:{stamp}",
              f"DTSTART;VALUE=DATE:{t.due:%Y%m%d}", f"DTEND;VALUE=DATE:{t.due + _dt.timedelta(1):%Y%m%d}",
              f"SUMMARY:{_esc(title)}", f"DESCRIPTION:{_esc(t.note or '以学校通知为准')}"]
        if t.key:
            L += ["BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{_esc('明天：' + t.what)}", "TRIGGER:-P1D", "END:VALARM"]
        L.append("END:VEVENT")
    L.append("END:VCALENDAR")
    path.write_bytes(("\r\n".join(_fold(x) for x in L) + "\r\n").encode("utf-8"))


def _cn(d: _dt.date, now: _dt.date) -> str:
    y = f"{d.year} 年 " if d.year != now.year else ""
    return f"{y}{d.month} 月 {d.day} 日（{'一二三四五六日'[d.weekday()]}）"


def cmd_timeline(a) -> int:
    now = today(a)
    spec = timeline_spec(read_json(Path(a.json), "倒排.json"))
    tasks, notes = build_timeline(spec, now)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "倒排"
    ws.append(["开始", "做完", "事项", "说明", "对应的日子", "完成"])
    for t in tasks:
        ws.append([t.start.isoformat(), t.due.isoformat(), t.what + ("（晚了，今天就开始）" if t.late else ""), t.note,
                   f"{t.anchor} {spec['日期'][t.anchor].isoformat()}", ""])
        if t.key:
            for c in ws[ws.max_row]:
                c.font = Font(bold=True)
                c.fill = PatternFill("solid", fgColor="FFF2CC")
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (12, 12, 40, 56, 22, 8)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(out / "倒排.xlsx")
    name = f"{spec['类型']}倒排" + (f"·{spec['学校']}" if spec["学校"] else "")
    write_ics(out / "倒排.ics", tasks, now, name)
    keys = [t for t in tasks if t.key]
    lines = [f"# {name}", "", f"从今天（{now.isoformat()}）排起。日期是按常规节奏往前推的「最晚」开始和做完的日子，能早就早。", ""]
    if keys:
        lines += ["## 关键日子", ""] + [f"- {_cn(t.due, now)} {t.what}：还有 {(t.due - now).days} 天" for t in keys] + [""]
    late = [t for t in tasks if t.late]
    if late:
        lines += ["## 已经晚了的", "", "按常规节奏这些事应该已经开始了，今天就开始，时间比平常紧："] + [f"- {t.what}（{_cn(t.due, now)} 前做完）" for t in late] + [""]
    if notes:
        lines += ["## 没有排的", ""] + [f"- {n}" for n in notes] + [""]
    lines += ["## 要做的事", ""] + _md_table(["开始", "做完", "事项", "说明"], [[_cn(t.start, now), _cn(t.due, now), t.what, t.note] for t in tasks]) + [""]
    lines += ["## 文件", "", "- 倒排.xlsx：上面这张表，「完成」列做完打 ✓；",
              "- 倒排.ics：手机日历，每件事放在「做完」那天，报名截止、笔试、面试前一天提醒。iPhone 用微信或邮件发给自己、点开后「添加全部」；安卓和电脑在日历应用里「导入」。", "",
              "日期有变（学校发了新通知）就改了重新排一次。" + DISCLAIMER]
    (out / "倒排说明.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"已排好：{len(tasks)} 件事，关键日子 {len(keys)} 个" + (f"，{len(late)} 件已经晚了" if late else ""))
    print(f"文件：{out / '倒排.xlsx'}、{out / '倒排.ics'}、{out / '倒排说明.md'}")
    return 0


# ================================================================ 二、官网页面 → 来源

class _Text(HTMLParser):
    BLOCK = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "section", "article", "table", "ul", "ol", "dd", "dt", "td", "th"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts, self.skip, self.url = [], 0, ""

    def handle_starttag(self, tag, attrs):
        at = dict(attrs)
        if tag in ("script", "style", "noscript", "svg", "head"):
            self.skip += 1
        if tag == "link" and (at.get("rel") or "").lower() == "canonical" and at.get("href"):
            self.url = self.url or at["href"]
        if tag == "meta" and (at.get("property") or "").lower() == "og:url" and at.get("content"):
            self.url = self.url or at["content"]
        if tag in self.BLOCK:
            self.parts.append("\n")
        if tag in ("td", "th"):
            self.parts.append(" ")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript", "svg", "head") and self.skip:
            self.skip -= 1
        if tag in self.BLOCK:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self.skip:
            self.parts.append(data)


def html_text(raw: str) -> tuple[str, str]:
    """网页 → (文字, 网址)。网址按「saved from url=」注释、canonical、og:url 找。"""
    m = re.search(r"saved from url=\(\d+\)(\S+?)\s*-->", raw[:3000])
    p = _Text()
    try:
        p.feed(raw)
    except Exception:  # noqa: BLE001  坏的网页：退回去掉标签
        p.parts = [re.sub(r"<[^>]+>", "\n", raw)]
    text = html.unescape("".join(p.parts))
    text = re.sub(r"[ \t 　]+", " ", text)
    text = "\n".join(x.strip() for x in text.splitlines())
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text, (m[1] if m else p.url or "")


PAGE_EXTS = (".html", ".htm", ".pdf", ".docx", ".txt", ".md")
MAX_PAGE = 20000


def read_page(p: Path) -> tuple[str, str]:
    import zy_privacy as zp
    ext = p.suffix.lower()
    if ext in (".html", ".htm"):
        got = zp.read_text_file(p)
        if not got:
            raise UserError(f"{p.name} 读不出来")
        return html_text(got[0])
    if ext not in PAGE_EXTS:
        raise UserError(f"{p.name}：只认网页另存的 .html、PDF、Word（.docx）、txt、md")
    try:
        doc = zp.read_doc(p)
    except zp.Unsupported as e:
        raise UserError(f"{p.name}：{e}") from None
    text = "\n".join(u.text for u in doc.units if not u.marks_only)
    text = re.sub(r"[ \t 　]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    m = re.match(r"\s*(?:网址|来源|URL|url)\s*[:：]\s*(https?://\S+)", text)
    return text, (m[1] if m else "")


OFFICIAL = re.compile(r"\.(?:edu\.cn|ac\.cn|gov\.cn|edu|edu\.hk|edu\.mo|edu\.tw)(?::\d+)?(?:/|$)", re.I)


def cmd_pages(a) -> int:
    files: list[Path] = []
    for x in a.paths:
        p = Path(x).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir() if f.is_file() and f.suffix.lower() in PAGE_EXTS)
        elif p.is_file():
            files.append(p)
        else:
            raise UserError(f"找不到：{x}")
    if not files:
        raise UserError("没有可读的页面：要网页另存的 .html、PDF、Word（.docx）、txt、md")
    urls = {}
    for u in a.url or []:
        k, _, v = u.partition("=")
        if not re.fullmatch(r"S\d{1,2}", k.strip()) or not v.strip().startswith("http"):
            raise UserError(f"--url 写成 S1=https://…（现在是「{u[:40]}」）")
        urls[k.strip()] = v.strip()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    items, bad = [], []
    for i, f in enumerate(files, 1):
        sid = f"S{i}"
        try:
            text, url = read_page(f)
        except UserError as e:
            bad.append(str(e))
            continue
        if len(re.sub(r"\s", "", text)) < 30:
            bad.append(f"{f.name}：没有读到文字（可能是扫描件、图片或要登录才能看的页面）")
            continue
        url = urls.get(sid, url)
        cut = len(text) > MAX_PAGE
        text = text[:MAX_PAGE]
        (out / f"{sid}.md").write_text(f"# {sid} {f.name}\n\n网址：{url or '（没写）'}\n\n---\n\n{text}\n", encoding="utf-8")
        items.append({"id": sid, "name": f.name, "url": url, "chars": len(text), "cut": cut,
                      "official": bool(url and OFFICIAL.search(url))})
    (out / "来源.json").write_text(json.dumps(items, ensure_ascii=False, indent=1), encoding="utf-8")
    for it in items:
        tip = "" if it["official"] else "（网址不像学校或研究机构的官网，核对一下）" if it["url"] else "（没有网址：在整理表里会写「网址没写」）"
        print(f"{it['id']} {it['name']}：{it['chars']} 字" + ("，太长只读了前 2 万字" if it["cut"] else "") + tip)
    for b in bad:
        print(f"✗ {b}")
    if not items:
        return 1
    print(f"已写：{out}/S1.md … 和 来源.json。整理时每一格都要写来源编号和原文摘录。")
    return 0


def load_pages(d: Path) -> tuple[list[dict], dict[str, str]]:
    meta = read_json(d / "来源.json", "来源.json（先跑 pages）")
    texts = {}
    for it in meta:
        f = d / f"{it['id']}.md"
        if f.is_file():
            body = f.read_text(encoding="utf-8")
            texts[it["id"]] = body.split("\n---\n", 1)[-1]
    return meta, texts


# ================================================================ 三、研究计划书

SECTIONS = (("研究背景与意义", ("背景", "意义", "缘起")), ("研究现状", ("现状", "综述", "进展", "文献")),
            ("研究问题与目标", ("问题", "目标")), ("研究内容", ("内容",)), ("研究方法与技术路线", ("方法", "路线", "方案", "思路")),
            ("创新点", ("创新", "特色")), ("研究基础", ("基础", "前期", "已有", "个人", "准备")),
            ("进度安排", ("进度", "安排", "计划")), ("预期成果", ("预期", "成果")))
PERSONAL = ("基础", "前期", "已有", "个人", "经历", "准备", "条件")
BACKGROUND = ("背景", "意义", "缘起", "现状", "综述", "进展", "文献")
HOLE = re.compile(r"【待补充[:：]\s*([^【】]{2,100}?)\s*】")
BAD_HOLE = re.compile(r"【待补充[:：]?\s*】|【待补充[^:：】]")
FILLER = re.compile(r"[XＸ×]{2,}|某某|〇〇|○○|\[姓名\]|\[学校\]|\[导师\]")
OVERCLAIM = re.compile(r"填补[^，。；\n]{0,8}?空白|(?:国内外|国内|国际|世界|全球)(?:上)?(?:首次|首创|领先|一流水平|先进水平)|首创|颠覆性|革命性的?突破|"
                       r"(?:必将|一定能|一定会|必然能|保证)(?:取得|发表|解决|实现|成功|录取)")
ROLE = re.compile(r"主持|负责人|第一作者|通讯作者|共同一作|独立作者|独著|独立完成|已发表|发表|已录用|录用|已授权|授权|"
                  r"(?:一|二|三|特)等奖|金奖|银奖|铜奖|优秀奖|国家奖学金|优秀毕业生|优秀毕业论文|(?<![A-Za-z])(?:SCI|SSCI|EI|CSSCI)(?![A-Za-z])|北大核心|顶刊")
COUNT = re.compile(r"(?:\d+|[一二两三四五六七八九十]+)\s*(?:篇|项|次|部|件|本)")
CITE = re.compile(r"\[(\d{1,3})(?:\s*[-–,，]\s*(\d{1,3}))*\]")
AUTHOR_YEAR = re.compile(r"[A-Z][a-z]+ et al\.?|[（(][^（）()\n]{1,30}?[，,]\s*(?:19|20)\d{2}[a-z]?[）)]")


def _ref_key(r: str) -> str:
    r = re.sub(r"^\s*\[?\d{1,3}[\].、]\s*", "", str(r))
    parts = [flat(x) for x in re.split(r"[.。,，;；:：\[\]()（）/]", r)]
    parts = [x for x in parts if len(x) >= 8]
    return max(parts, key=len) if parts else flat(r)


def proposal_shape(d) -> str:
    if not isinstance(d, dict):
        return "最外层要是 { }"
    if not str(d.get("题目") or "").strip():
        return "要有「题目」"
    secs = d.get("章节")
    if not isinstance(secs, list) or not secs:
        return "要有「章节」，是列表"
    for i, s in enumerate(secs, 1):
        if not isinstance(s, dict) or not str(s.get("标题") or "").strip():
            return f"第 {i} 个章节要是 {{\"标题\": …, \"内容\": [段落, …]}}"
        c = s.get("内容")
        if not isinstance(c, list) or not c or not all(isinstance(x, str) and x.strip() for x in c):
            return f"「{s.get('标题')}」的「内容」要是非空的段落列表（每段一个字符串）"
    refs = d.get("参考文献", [])
    if not isinstance(refs, list) or not all(isinstance(x, str) for x in refs):
        return "「参考文献」要是字符串列表；没有就写 []"
    return ""


def body_text(d: dict) -> str:
    return "\n".join("\n".join(s["内容"]) for s in d["章节"])


def check_proposal(d: dict, sources: list[str], words: int = 0, sections: list[str] | None = None) -> list[tuple]:
    import zy_facts as zf
    finds: list[tuple] = []
    why = proposal_shape(d)
    if why:
        return [(FAIL, "计划书.json", "格式不对", why, "按 references/研究计划书格式.md 改")]
    titles = [str(s["标题"]).strip() for s in d["章节"]]
    if sections:
        for want in sections:
            core = re.sub(r"^[一二三四五六七八九十\d]+[、.．]\s*|与|和|及", "", want)
            if not any(flat(core) in flat(t) or flat(want) in flat(t) for t in titles):
                finds.append((FAIL, "章节", f"缺「{want}」", "学校要求的章节要有，名字照学校的写", f"加一节「{want}」"))
    else:
        for name, keys in SECTIONS:
            if not any(any(k in t for k in keys) for t in titles):
                finds.append((FAIL, "章节", f"缺「{name}」", "研究计划书一般要有这一节", f"加一节「{name}」；个人经历没有的写【待补充：…】，不编"))
    if len(set(map(flat, titles))) < len(titles):
        finds.append((FAIL, "章节", "章节标题有重复", "", "合并或改名"))
    refs = [r.strip() for r in d.get("参考文献") or [] if r.strip()]
    flat_src = flat("\n".join(sources))
    for i, r in enumerate(refs, 1):
        if _ref_key(r) not in flat_src:
            finds.append((FAIL, f"参考文献 [{i}]", f"「{r[:50]}」在用户给的材料里找不到", "不凭记忆写文献：作者、年份、刊名容易记错，也可能根本没有这篇",
                          "删掉这条，正文里相应的地方写【待补充：这里引一篇你读过的文献】"))
    for si, (t, s) in enumerate(zip(titles, d["章节"]), 1):
        for pi, para in enumerate(s["内容"], 1):
            where = f"「{t}」第 {pi} 段"
            for m in CITE.finditer(para):
                ns = [int(x) for x in re.findall(r"\d+", m[0])]
                if any(n < 1 or n > len(refs) for n in ns):
                    finds.append((FAIL, where, f"引用 {m[0]} 对不上参考文献", f"参考文献只有 {len(refs)} 条", "编号要在参考文献里有；没有文献就写【待补充：…】"))
            for m in OVERCLAIM.finditer(para):
                finds.append((FAIL, where, f"「{m[0]}」", "还没做的研究不能说领先、首次、填补空白，审读的老师也反感",
                              "改成具体说和已有研究有什么不同"))
            for m in FILLER.finditer(para):
                finds.append((FAIL, where, f"「{m[0]}」", "不要留 XX、某某这类空", "要用户补的写成【待补充：要补什么】"))
            if BAD_HOLE.search(para):
                finds.append((FAIL, where, "【待补充】的写法不对", "", "写成【待补充：要补什么】，冒号后面写清楚要补的内容"))
            if len(para) > 1500:
                finds.append((FAIL, where, f"这一段 {len(para)} 字，太长", "", "拆成几段"))
        text = "\n".join(s["内容"])
        plain = HOLE.sub(" ", text)
        personal = any(k in t for k in PERSONAL)
        background = any(k in t for k in BACKGROUND)
        if not (personal or background):
            continue
        kinds = {"数字", "年份", "日期", "单位", "奖项", "英文词", "英文专有名词"} if personal else {"数字", "年份", "日期", "单位", "奖项"}
        for line, kind, v, ctx in zf.check_facts(plain, sources):
            if kind not in kinds:
                continue
            if personal:
                finds.append((FAIL, f"「{t}」", f"{kind}「{v}」在用户的材料里找不到", f"原句：{ctx}",
                              "个人经历、成果只能用用户材料里有的；不确定的写成【待补充：…】让用户自己填"))
            else:
                finds.append((FAIL, f"「{t}」", f"{kind}「{v}」在用户的材料里找不到", f"原句：{ctx}",
                              "背景和现状里的数据、年份、机构不凭记忆写：删掉，或写成【待补充：数据和出处】"))
        if personal:
            said = "".join(f[2] for f in finds if f[1] == f"「{t}」")
            for m in ROLE.finditer(plain):
                if flat(m[0]) not in flat_src and m[0] not in said:
                    said += f"「{m[0]}」"
                    finds.append((FAIL, f"「{t}」", f"「{m[0]}」在用户的材料里找不到", "角色和成果要照用户材料写：「参与」不能写成「主持」，没发表的不能写发表",
                                  "照用户材料里的说法写；材料里没有的写成【待补充：…】让用户自己填"))
            for m in COUNT.finditer(plain):
                if flat(m[0]) not in flat_src:
                    finds.append((FAIL, f"「{t}」", f"「{m[0]}」在用户的材料里找不到", "论文、项目、奖项的数量要和用户材料一致",
                                  "照用户材料写数量；不确定的写成【待补充：…】"))
        if background:
            for m in AUTHOR_YEAR.finditer(plain):
                if flat(m[0]) not in flat_src:
                    finds.append((FAIL, f"「{t}」", f"「{m[0]}」在用户的材料里找不到", "不凭记忆引作者和年份",
                                  "用参考文献编号 [n] 引用户给的文献；没有就写【待补充：这里引一篇你读过的文献】"))
    n = cjk_len(body_text(d))
    if words:
        if n > words * 1.3:
            finds.append((FAIL, "全文", f"正文约 {n} 字，要求 {words} 字左右", "太长", f"删减到 {int(words * 1.15)} 字以内，不删个人经历里的事实"))
        elif n < words * 0.6:
            finds.append((FAIL, "全文", f"正文约 {n} 字，要求 {words} 字左右", "太短",
                          "研究问题、内容、方法写具体些；个人经历没有的不要补，用【待补充：…】"))
    if not refs:
        finds.append((WARN, "参考文献", "没有参考文献", "用户没给文献，正文里要引的地方写了【待补充】", "让用户补上自己读过的文献再交"))
    return finds


def holes(d: dict) -> list[tuple[str, str]]:
    out = []
    for s in d["章节"]:
        for para in s["内容"]:
            for m in HOLE.finditer(para):
                out.append((str(s["标题"]).strip(), m[1].strip()))
    in_text = sorted({t for _, t in out}, key=len, reverse=True)
    for x in d.get("要你补的") or []:
        if isinstance(x, dict) and str(x.get("要补什么") or "").strip():
            what = str(x["要补什么"]).strip()
            # 模型另列的「要你补的」常把正文里已有的几处空并成一条：去掉正文已有的部分后没剩实质内容，就不再重复列
            rest = what
            for t in in_text:
                rest = rest.replace(t, "")
            if len(re.sub(r"[\s，,、；;。.以及和与]", "", rest)) < 4:
                continue
            out.append((str(x.get("位置") or "全文").strip(), what))
    seen, res = set(), []
    for k in out:
        if k not in seen:
            seen.add(k)
            res.append(k)
    return res


def _restore(text: str, mapping: dict) -> str:
    for k in sorted(mapping, key=len, reverse=True):
        text = text.replace(k, mapping[k])
    return text


def proposal_md(d: dict) -> str:
    L = [f"# {d['题目'].strip()}", ""]
    if str(d.get("报考") or "").strip():
        L += [f">> {d['报考'].strip()}", ""]
    for s in d["章节"]:
        L += [f"## {s['标题'].strip()}", ""] + [p.strip() for p in s["内容"]] + [""]
    refs = [r.strip() for r in d.get("参考文献") or [] if r.strip()]
    if refs:
        L += ["## 参考文献", ""] + [r if re.match(r"^\[\d+\]", r) else f"[{i}] {r}" for i, r in enumerate(refs, 1)] + [""]
    return "\n".join(L)


def proposal_docx(md: str, out: Path) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    def font(run, name, size, bold=False):
        run.font.name, run.font.size, run.bold = name, Pt(size), bold
        rpr = run._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = rpr.makeelement(qn("w:rFonts"), {})
            rpr.append(rf)
        rf.set(qn("w:eastAsia"), name)

    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Cm(2.54)
        s.left_margin = s.right_margin = Cm(3.0)
    for line in md.splitlines():
        s = line.strip()
        if not s:
            continue
        p = doc.add_paragraph()
        if s.startswith("# "):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            font(p.add_run(s[2:]), "黑体", 16, True)
            p.paragraph_format.space_after = Pt(6)
            continue
        if s.startswith(">>"):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            font(p.add_run(s[2:].strip()), "楷体", 12)
            p.paragraph_format.space_after = Pt(12)
            continue
        if s.startswith("## "):
            font(p.add_run(s[3:]), "黑体", 14, True)
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            continue
        ref = s.startswith("[") and re.match(r"^\[\d+\]", s)
        if not ref:
            p.paragraph_format.first_line_indent = Pt(24)
        p.paragraph_format.line_spacing = 1.5
        pos = 0
        for m in HOLE.finditer(s):
            if m.start() > pos:
                font(p.add_run(s[pos:m.start()]), "宋体", 10.5 if ref else 12)
            r = p.add_run(m[0])
            font(r, "宋体", 12, True)
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            pos = m.end()
        if pos < len(s):
            font(p.add_run(s[pos:]), "宋体", 10.5 if ref else 12)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))


def read_sources(paths: list[str]) -> list[str]:
    import zy_facts as zf
    out = []
    for s in paths:
        p = Path(s).expanduser()
        if not p.is_file():
            raise UserError(f"找不到材料：{s}")
        out.append(zf.read_any(p))
    return out


def cmd_proposal(a) -> int:
    p = Path(a.json)
    d = read_json(p, "计划书.json")
    if a.pcmd == "check":
        secs = [x.strip() for x in re.split(r"[,，、;；\n]", a.sections or "") if x.strip()]
        finds = check_proposal(d, read_sources(a.source or []), a.words or 0, secs or None)
        fails = [f for f in finds if f[0] == FAIL]
        write_check(p.parent / CHECK_MD, "研究计划书", finds, "有「✗ 必须改」的，改好 计划书.json 后原命令再跑一次。")
        if fails:
            print(f"✗ 有 {len(fails)} 处必须改，见 {p.parent / CHECK_MD}")
            return 2
        hs = holes(d)
        print(f"核对通过：正文约 {cjk_len(body_text(d))} 字，{len(d['章节'])} 节，要用户补的 {len(hs)} 处" + (f"，提醒 {len(finds)} 条" if finds else ""))
        return 0
    why = proposal_shape(d)
    if why:
        raise UserError(f"计划书.json：{why}")
    mapping = json.loads(Path(a.map).read_text(encoding="utf-8")) if a.map else {}
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    md = _restore(proposal_md(d), mapping)
    (out / "研究计划书.md").write_text(md, encoding="utf-8")
    proposal_docx(md, out / "研究计划书.docx")
    hs = holes(d)
    L = ["# 研究计划书：要你补的", ""]
    if hs:
        L += ["文中标黄的【待补充：…】是你的材料里没有、AI 不能替你编的内容，请自己补上真实的情况；没有的就删掉那一句：", ""]
        L += _md_table(["位置", "要补什么"], [[w, _restore(x, mapping)] for w, x in hs]) + [""]
    else:
        L += ["文中没有要补的空。", ""]
    L += ["## 交之前", "",
          "- 逐句通读：每一句都要是你自己能讲清楚的，面试时老师会顺着计划书问。",
          "- 参考文献逐条核对作者、年份、刊名和页码，没读过的不要列。",
          "- 研究背景、现状里的数据要有出处，写不出出处的删掉。",
          "- 按学校、学院给的模板、字数和格式排版；有的学校要求手写签名或导师意见，按要求办。",
          "- 各学校对申请材料里用 AI 的规定不一样，提交前到招生简章或研究生院官网查清楚，按规定来。", "", DISCLAIMER, ""]
    (out / "要你补的.md").write_text("\n".join(L), encoding="utf-8")
    print(f"已生成：{out / '研究计划书.docx'}、{out / '研究计划书.md'}、{out / '要你补的.md'}（要你补的 {len(hs)} 处）")
    return 0


# ================================================================ 四、导师和院校整理

FIELDS = {"导师": ("学校学院", "职称", "研究方向", "招生专业", "招生要求", "近年论文和项目", "联系方式", "主页"),
          "院校": ("招生专业", "招生方式", "报名时间", "材料要求", "考核方式", "招生人数", "外语要求", "学费", "联系方式")}
NONE = ("页面上没写", "没写", "未写", "无")
SURE = re.compile(r"一定|肯定|保证|稳上|必录|百分之百|100%|稳过|包过")
_VAL_TOKENS = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+|https?://\S+|\d+(?:\.\d+)?|[A-Za-z][A-Za-z\-]{2,}")


def _tok_in(t: str, text: str) -> bool:
    """数字要整个对上：1000 不能算在 10000 里，6 不能算在 6.5 里。"""
    if not re.fullmatch(r"\d+(?:\.\d+)?", t):
        return t in text
    return re.search(r"(?<![\d.])" + re.escape(t) + r"(?!\d|\.\d)", text) is not None


def mentors_shape(d) -> str:
    if not isinstance(d, dict):
        return "最外层要是 { }"
    if not any(isinstance(d.get(k), list) and d.get(k) for k in FIELDS):
        return "要有「导师」或「院校」，是列表"
    for k in FIELDS:
        for i, x in enumerate(d.get(k) or [], 1):
            if not isinstance(x, dict) or not str(x.get("名称") or "").strip() or not isinstance(x.get("字段"), dict):
                return f"「{k}」第 {i} 项要是 {{\"名称\": …, \"字段\": {{…}}}}"
    return ""


def _cell(v) -> tuple[str, str, str]:
    if isinstance(v, dict):
        return str(v.get("值") or "").strip(), str(v.get("来源") or "").strip(), str(v.get("原文") or "").strip()
    return str(v or "").strip(), "", ""


def check_mentors(d: dict, texts: dict[str, str]) -> list[tuple]:
    why = mentors_shape(d)
    if why:
        return [(FAIL, "整理.json", "格式不对", why, "按 references/导师院校整理格式.md 改")]
    finds = []
    flats = {k: flat(v) for k, v in texts.items()}
    every = "".join(flats.values())
    for kind, fields in FIELDS.items():
        for x in d.get(kind) or []:
            name = str(x["名称"]).strip()
            if flat(name) not in every:
                finds.append((FAIL, f"{kind}「{name}」", "名称在给的页面里找不到", "只整理页面上有的导师和院校", "名称照页面抄；页面上没有的删掉这一项"))
            for f, v in x["字段"].items():
                where = f"{kind}「{name}」的「{f}」"
                if f not in fields:
                    finds.append((FAIL, where, "不认识的字段", f"{kind}的字段只有：{'、'.join(fields)}", "放进最接近的字段，或者删掉"))
                    continue
                val, src, quote = _cell(v)
                if not val or val in NONE:
                    continue
                if len(val) > 300:
                    finds.append((FAIL, where, "太长", "一格 300 字以内", "只留要点"))
                if src not in texts:
                    finds.append((FAIL, where, f"来源「{src or '没写'}」不对", f"来源只能是 {'、'.join(texts) or '（没有页面）'}",
                                  "写这条信息出自哪一页的编号；页面上没有就写「页面上没写」"))
                    continue
                if len(flat(quote)) < 4:
                    finds.append((FAIL, where, "没有原文摘录", "", f"从 {src} 里一字不差地抄出能证明这一格的那句话"))
                    continue
                if flat(quote) not in flats[src]:
                    finds.append((FAIL, where, f"原文「{quote[:40]}」在 {src} 里找不到", "摘录要一字不差",
                                  f"从 {src} 里照抄；{src} 里没有就换成对的来源，或者写「页面上没写」"))
                    continue
                fq = flat(quote)
                miss = [t for t in _VAL_TOKENS.findall(val) if not _tok_in(flat(t), fq)]
                if miss:
                    finds.append((FAIL, where, f"「{'、'.join(miss[:3])}」在摘录里没有", "这一格里的数字、邮箱、网址、英文要能在摘录里找到",
                                  "改成摘录里的写法，或者把摘录抄全"))
            rel = str(x.get("和你方向的关系") or "").strip()
            if rel and (len(rel) > 200 or SURE.search(rel)):
                finds.append((FAIL, f"{kind}「{name}」的「和你方向的关系」", "太长或说得太肯定", "这是 AI 的参考看法",
                              "200 字以内，不写一定、肯定、保证、稳上"))
    return finds


def mentors_rows(d: dict, meta: list[dict]) -> dict:
    urls = {m["id"]: m.get("url") or "" for m in meta}
    res = {}
    for kind, fields in FIELDS.items():
        rows, quotes = [], []
        for x in d.get(kind) or []:
            r = {"名称": str(x["名称"]).strip()}
            for f in fields:
                val, src, quote = _cell(x["字段"].get(f))
                if not val or val in NONE:
                    r[f] = "页面上没写"
                else:
                    r[f] = f"{val} [{src}]" if src else val
                    if quote:
                        quotes.append([r["名称"], f, src, urls.get(src, ""), quote])
            r["和你方向的关系（AI 参考）"] = str(x.get("和你方向的关系") or "").strip()
            rows.append(r)
        res[kind] = (["名称", *fields, "和你方向的关系（AI 参考）"], rows, quotes)
    return res


def cmd_mentors(a) -> int:
    p = Path(a.json)
    d = read_json(p, "整理.json")
    meta, texts = load_pages(Path(a.pages))
    finds = check_mentors(d, texts)
    if a.mcmd == "check":
        fails = [f for f in finds if f[0] == FAIL]
        write_check(p.parent / CHECK_MD, "导师和院校整理", finds, "有「✗ 必须改」的，改好 整理.json 后原命令再跑一次。")
        if fails:
            print(f"✗ 有 {len(fails)} 处必须改，见 {p.parent / CHECK_MD}")
            return 2
        n = sum(len(d.get(k) or []) for k in FIELDS)
        print(f"核对通过：{n} 项，每一格都有来源和原文摘录")
        return 0
    why = mentors_shape(d)
    if why:
        raise UserError(f"整理.json：{why}")
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    tabs = mentors_rows(d, meta)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    wb.remove(wb.active)
    for kind, (head, rows, _) in tabs.items():
        if not rows:
            continue
        ws = wb.create_sheet(kind)
        ws.append(head)
        for r in rows:
            ws.append([r.get(h, "") for h in head])
        for i, _h in enumerate(head, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = 18 if i == 1 else 30
    ws = wb.create_sheet("原文摘录")
    ws.append(["名称", "字段", "来源", "网址", "原文"])
    for kind, (_, _, quotes) in tabs.items():
        for q in quotes:
            ws.append(q)
    for col, w in zip("ABCDE", (18, 14, 6, 40, 80)):
        ws.column_dimensions[col].width = w
    ws = wb.create_sheet("来源")
    ws.append(["编号", "文件", "网址", "说明"])
    for m in meta:
        ws.append([m["id"], m["name"], m.get("url") or "网址没写",
                   "" if m.get("official") else "网址不像学校官网，核对一下" if m.get("url") else ""])
    for col, w in zip("ABCD", (6, 30, 50, 24)):
        ws.column_dimensions[col].width = w
    for s in wb.worksheets:
        for c in s[1]:
            c.font = Font(bold=True)
        for row in s.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        s.freeze_panes = "B2"
    wb.save(out / "导师院校对比.xlsx")
    L = ["# 导师和院校对比", "", f"整理日期：{_dt.date.today().isoformat()}。每一格后面的 [S1] 是出自哪一页；原文摘录和网址在 Excel 的「原文摘录」「来源」两页。「页面上没写」的去学院官网或招生简章再找。", ""]
    for kind, (head, rows, _) in tabs.items():
        if rows:
            short = [h for h in head if h not in ("近年论文和项目", "材料要求", "主页")]
            L += [f"## {kind}", ""] + _md_table(short, [[r.get(h, "") for h in short] for r in rows]) + [""]
    miss = [str(x).strip() for x in d.get("没找到") or [] if str(x).strip()]
    if miss:
        L += ["## 页面上没找到的", ""] + [f"- {x}" for x in miss] + [""]
    L += ["## 来源", ""] + [f"- {m['id']} {m['name']}：{m.get('url') or '网址没写'}" for m in meta] + ["",
          "「和你方向的关系」是 AI 按页面内容给的参考看法，不代表导师的意见；招生名额、考核方式每年会变。" + DISCLAIMER, ""]
    (out / "导师院校对比.md").write_text("\n".join(L), encoding="utf-8")
    print(f"已生成：{out / '导师院校对比.xlsx'}、{out / '导师院校对比.md'}")
    return 0


# ================================================================ 其他

def cmd_docx(a) -> int:
    import zy_privacy as zp
    from zy_docx import md_to_docx
    p = Path(a.file).expanduser()
    r = zp.read_text_file(p) if p.is_file() else None
    if not r:
        raise UserError(f"找不到文字文件：{a.file}")
    out = Path(a.out).expanduser() if a.out else p.with_suffix(".docx")
    md_to_docx(r[0], out, "resume")
    print(f"已导出：{out}")
    return 0


def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, name in (("docx", "python-docx"), ("openpyxl", "openpyxl"), ("pypdfium2", "pypdfium2")):
        try:
            __import__(mod)
            print(f"✓ {name}")
        except ImportError:
            ok = False
            print(f"✗ 没装 {name}")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="考博与复试", formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("timeline", help="倒排")
    p.add_argument("--json", required=True)
    p.add_argument("--out", default="倒排")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("pages", help="官网页面读成文字")
    p.add_argument("paths", nargs="+")
    p.add_argument("--out", default="来源")
    p.add_argument("--url", action="append", help="S1=https://…（页面里找不到网址时补上）")
    p = sub.add_parser("proposal", help="研究计划书")
    ps = p.add_subparsers(dest="pcmd", required=True)
    q = ps.add_parser("check")
    q.add_argument("json")
    q.add_argument("--source", action="append", help="用户的材料（简历、论文摘要、自己写的经历、参考文献），可以写几个")
    q.add_argument("--words", type=int, help="要求的字数")
    q.add_argument("--sections", help="学校要求的章节，逗号分隔；不写按常见的九节查")
    q = ps.add_parser("build")
    q.add_argument("json")
    q.add_argument("--out", default="计划书")
    q.add_argument("--map", help="打码对照表，生成时换回原文")
    p = sub.add_parser("mentors", help="导师和院校整理")
    ms = p.add_subparsers(dest="mcmd", required=True)
    for c in ("check", "build"):
        q = ms.add_parser(c)
        q.add_argument("json")
        q.add_argument("--pages", default="来源")
        if c == "build":
            q.add_argument("--out", default="整理")
    p = sub.add_parser("docx", help="Markdown 导出 Word")
    p.add_argument("file")
    p.add_argument("--out")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"timeline": cmd_timeline, "pages": cmd_pages, "proposal": cmd_proposal, "mentors": cmd_mentors,
                "docx": cmd_docx, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
