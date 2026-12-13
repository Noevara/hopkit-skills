"""纪要草稿：解析、核对（出处、数字日期时间、负责人、截止时间）。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from mm_source import Evidence, SourceDoc, dates_in, strip_dates_times, times_in
from quote_check import numbers_in

SECTIONS = ["议题与讨论", "决议事项", "待办任务", "下次会议", "待确认事项"]
REQUIRED = ["议题与讨论", "决议事项", "待办任务"]
HEADER_KEYS = ["会议时间", "会议地点", "主持人", "参会人员", "记录人"]
PLACEHOLDER = re.compile(r"【待[^】]*】")
TAG = re.compile(r"\[((?:[TR]\d+(?:\s*[-–~]\s*[TR]?\d+)?|本人)(?:\s*[,，、]\s*(?:[TR]\d+(?:\s*[-–~]\s*[TR]?\d+)?|本人))*)\]")
NONE = {"无", "无。", "暂无", "没有"}

FAIL, WARN, ASK = "✗ 必须改", "⚠ 建议改", "需人工确认"


@dataclass
class Item:
    line: int
    section: str
    topic: str
    text: str
    level: int = 0
    ids: list[str] = field(default_factory=list)
    self_said: bool = False
    task: str = ""
    owner: str | None = None
    due: str | None = None

    @property
    def body(self) -> str:
        return TAG.sub("", self.text).strip()

    @property
    def is_none(self) -> bool:
        return self.body.rstrip("。") in {n.rstrip("。") for n in NONE}


@dataclass
class Draft:
    path: Path
    title: str = ""
    header: list[tuple[str, str]] = field(default_factory=list)
    sections: list[str] = field(default_factory=list)
    topics: list[str] = field(default_factory=list)
    items: list[Item] = field(default_factory=list)


@dataclass
class Finding:
    level: str
    kind: str
    where: str
    what: str
    fix: str


def _expand(tag: str) -> tuple[list[str], bool]:
    ids, me = [], False
    for part in re.split(r"[,，、]", tag):
        part = part.strip()
        if part == "本人":
            me = True
            continue
        m = re.match(r"([TR])(\d+)\s*[-–~]\s*[TR]?(\d+)$", part)
        if m:
            a, b = int(m[2]), int(m[3])
            ids += [f"{m[1]}{i}" for i in range(min(a, b), max(a, b) + 1)]
        elif part:
            ids.append(part)
    return ids, me


def _field(text: str, name: str) -> str | None:
    m = re.search(rf"{name}[:：]\s*([^｜|\[]*)", text)
    return m[1].strip() if m else None


def parse_draft(path: Path) -> Draft:
    d = Draft(path)
    section, topic = "", ""
    for n, raw in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        line = raw.rstrip()
        s = line.strip()
        if not s or s.startswith(">"):
            continue
        if s.startswith("# ") and not d.title:
            d.title = s[2:].strip()
            continue
        if s.startswith("## "):
            section, topic = s[3:].strip(), ""
            d.sections.append(section)
            continue
        if s.startswith("### "):
            topic = s[4:].strip()
            if section == "议题与讨论":
                d.topics.append(topic)
            continue
        if not section:
            m = re.match(r"(?:[-*]\s*)?(?:\*\*)?([^：:*]{2,8})(?:\*\*)?[：:]\s*(.*)", s)
            if m:
                d.header.append((m[1].strip(), m[2].strip()))
            continue
        m = re.match(r"^(\s*)[-*]\s+(.*)$", line) or re.match(r"^(\s*)\d+[.、．]\s*(.*)$", line)
        if not m:
            if d.items and d.items[-1].section == section:
                d.items[-1].text += s
            continue
        it = Item(n, section, topic, m[2].strip(), level=1 if len(m[1].replace("\t", "  ")) >= 2 else 0)
        for t in TAG.findall(it.text):
            ids, me = _expand(t)
            it.ids += [i for i in ids if i not in it.ids]
            it.self_said |= me
        if section == "待办任务":
            body = it.body
            it.task = re.split(r"[｜|]", body)[0].strip()
            it.owner = _field(body, "负责人")
            it.due = _field(body, "截止(?:时间)?")
        d.items.append(it)
    return d


def _where(it: Item) -> str:
    return f"草稿第 {it.line} 行（{it.section}）"


def _short(s: str, n: int = 28) -> str:
    s = re.sub(r"\s+", " ", s)
    return s if len(s) <= n else s[:n - 1] + "…"


def check(d: Draft, src: SourceDoc) -> tuple[list[Finding], list[dict]]:
    F: list[Finding] = []
    detail: list[dict] = []
    ev = Evidence(src)
    units = src.by_id()

    if not d.items:
        F.append(Finding(FAIL, "草稿是空的", "整份草稿", "草稿里没有任何事项", "照原文把各节写好再生成"))
        return F, detail
    for s in REQUIRED:
        if s not in d.sections:
            F.append(Finding(FAIL, "缺少一节", "整份草稿", f"没有「{s}」一节",
                             f"加上「## {s}」；会上确实没有{s}的，写一条「- 无」"))
        elif not any(i.section == s for i in d.items):
            F.append(Finding(FAIL, "这一节是空的", f"「{s}」", f"「{s}」下面一条也没有",
                             "照原文补上；会上确实没有的，写一条「- 无」"))
    for s in d.sections:
        if s not in SECTIONS:
            F.append(Finding(WARN, "节名不规范", f"「{s}」", f"「{s}」不是纪要的固定节名，Word 里照样输出",
                             "节名用：" + "、".join(SECTIONS)))

    if not d.title or PLACEHOLDER.search(d.title):
        F.append(Finding(ASK, "标题没填", "标题", "纪要标题还没写会议名称", "问本人会议名称，写成「# xx课题组例会纪要」"))
    header = dict(d.header)
    for k in ("会议时间", "参会人员"):
        v = header.get(k, "")
        if not v or PLACEHOLDER.search(v):
            F.append(Finding(ASK, "抬头没填", "抬头", f"「{k}」还没填", "问本人补上；录音里说过的照录音写"))

    for it in d.items:
        if it.is_none:
            continue
        w = _where(it)
        if not it.ids and not it.self_said:
            F.append(Finding(FAIL, "缺出处", w, f"「{_short(it.body)}」没有标出处",
                             "句末标原文编号，如 [T3]；原文里没有、本人说的标 [本人]；都没有的删掉"))
            continue
        bad = [i for i in it.ids if i not in units]
        if bad:
            F.append(Finding(FAIL, "出处编号不存在", w, f"原文里没有 {'、'.join(bad)}",
                             f"编号照原文.md 写，现有 {src.units[0].id}–{src.units[-1].id}"))
        ids = [i for i in it.ids if i in units]
        flagged = [i for i in ids if units[i].flag]
        if flagged:
            F.append(Finding(ASK, "引用了可疑的转写段", w, f"{'、'.join(flagged)} 转写结果可疑：{units[flagged[0]].flag}",
                             "对照录音听一下这一段，原文有错就直接改原文.md，再重新生成"))
        if it.self_said:
            F.append(Finding(ASK, "本人补充", w, f"「{_short(it.body)}」依据是本人说的", "请本人再看一眼"))

        if it.section == "待办任务":
            if not it.task or PLACEHOLDER.fullmatch(it.task or ""):
                F.append(Finding(FAIL, "待办没写任务", w, "这条待办没有写要做什么", "写清楚做什么"))
            for name, val, ph in (("负责人", it.owner, "【待指定】"), ("截止", it.due, "【待确定】")):
                if val is None:
                    F.append(Finding(FAIL, f"待办缺{name}", w, f"「{_short(it.task)}」没写{name}",
                                     f"写成「｜{name}：……」；会上没说的写「｜{name}：{ph}」，问本人"))
                elif not val or PLACEHOLDER.search(val):
                    F.append(Finding(ASK, f"{name}待补", w, f"「{_short(it.task)}」的{name}会上没说", "问本人补上"))
            if it.owner and not PLACEHOLDER.search(it.owner) and not it.self_said:
                for name in re.split(r"[、，,/和及\s]+", it.owner):
                    if not name:
                        continue
                    ok, other = ev.name(name, ids)
                    if not ok:
                        hint = f"原文 {'、'.join(other)} 里有这个名字，出处可能标错了" if other else \
                            "原文里没有这个名字，可能是转写把名字听错了，或负责人是推断的"
                        F.append(Finding(ASK, "负责人没在出处里", w, f"负责人「{name}」在 {'、'.join(ids)} 里找不到；{hint}",
                                         "问本人确认负责人；本人确认的标 [本人]"))

        if not ids:
            continue
        body = it.body
        checks = [("日期", f"{m}月{dd}日", ev.date((m, dd), ids)) for m, dd in sorted(dates_in(body))]
        checks += [("时间", f"{h}:{mm:02d}（12 小时制）", ev.time((h, mm), ids)) for h, mm in sorted(times_in(body, True))]
        checks += [("数字", n + ("%" if p else ""), ev.number(n, p, ids)) for n, p in numbers_in(strip_dates_times(body))]
        for kind, shown, (ok, other) in checks:
            found = "在出处里找到"
            if ok and kind == "日期":
                m_, d_ = map(int, re.findall(r"\d+", shown))
                if not ev.month_said((m_, d_), ids):
                    found = f"出处里只说了「{d_}号」，月份是按会议日期推的"
            detail.append({"位置": w, "类型": kind, "内容": shown, "出处": "、".join(ids),
                           "结论": found if ok else ("在别处找到：" + "、".join(other) if other else "原文里没有")})
            if ok:
                continue
            if it.self_said:
                F.append(Finding(ASK, f"{kind}来自本人", w, f"{kind}「{shown}」原文里没有，依据是本人说的", "请本人核对"))
            elif other:
                F.append(Finding(FAIL, f"{kind}出处标错", w, f"{kind}「{shown}」不在 {'、'.join(ids)}，在 {'、'.join(other)}",
                                 f"出处改成 {'、'.join(other)}，或照所标的那段原文改"))
            else:
                F.append(Finding(FAIL, f"{kind}找不到", w, f"{kind}「{shown}」原文里找不到",
                                 "照原文改；是本人补充的，问过本人后标 [本人]；转写听错了的，先改原文.md"))

    for it in d.items:
        for m in PLACEHOLDER.finditer(it.text):
            if it.section != "待办任务":
                F.append(Finding(ASK, "待补充", _where(it), f"还有「{m.group()}」", "问本人补上，Word 里标黄"))
    return F, detail
