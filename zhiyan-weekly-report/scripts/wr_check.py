"""build 前的核对：草稿每条都有出处、出处编号存在、数字日期能在所引材料里找到、上期计划逐条有交代。"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import PurePath

from quote_check import NumberIndex
from wr_read import find_dates
from wr_scan import DONE, INTENT, PLAN_SECTIONS, REVIEW_SECTION, UNDONE, cn_int

FAIL, WARN, ASK = "✗", "⚠", "需人工确认"
STATUSES = ["已完成", "部分完成", "进行中", "未开展", "已调整", "已取消"]
DONE_SECTIONS = {"本周完成", "本月完成", "科研进展", "教学", "科研", "社会服务", "课程学习", "论文发表与投稿", "学术活动"}
ONGOING_SECTIONS = {"进行中"}
PLACEHOLDER = re.compile(r"【\s*待填写[^】]*】")
_TAG_S = re.compile(r"\[\s*(S\d+(?:\s*[,，、]\s*S?\d+)*)\s*\]")
_TAG_ME = re.compile(r"\[\s*本人(?:确认|提供|口述)?\s*\]")
_TAG_P = re.compile(r"^\s*\[\s*(P\d+)\s*\]\s*")
_BULLET = re.compile(r"^(\s*)(?:[-*•]\s+|\d{1,2}[.、．)]\s*)")
_NONE = re.compile(r"^[（(]?\s*(无|暂无|没有|本期无|无。)\s*[）)]?[。.]?$")


@dataclass
class Item:
    line: int
    section: str
    idx: int
    raw: str
    text: str  # 去掉出处标记后的文字
    sids: list = field(default_factory=list)
    me: bool = False
    plan: str = ""
    status: str = ""
    level: int = 1
    sub: str = ""  # 所在的小标题（### ）


@dataclass
class Draft:
    title: str = ""
    name: str = ""
    header: list = field(default_factory=list)  # [(行号, 文字)]
    sections: list = field(default_factory=list)  # [(节名, 行号)]
    items: list = field(default_factory=list)
    subs: list = field(default_factory=list)


@dataclass
class Finding:
    level: str
    item: str
    where: str
    problem: str
    fix: str = ""


def clean_tags(s: str) -> str:
    s = _TAG_S.sub("", s)
    s = _TAG_ME.sub("", s)
    s = _TAG_P.sub("", s)
    s = re.sub(r"[ \t]+([，。；：、！？）」』,.;:!?)])", r"\1", s)
    return re.sub(r"[ \t]{2,}", " ", s).strip()


def _sec_name(s: str) -> str:
    s = re.sub(r"^\s*(?:[一二三四五六七八九十]+\s*[、.．]|\d+\s*[.、．])\s*", "", s).strip()
    return s.rstrip("：:")


def parse_draft(text: str) -> Draft:
    d = Draft()
    sec, sub, counts = "", "", {}
    for ln, raw in enumerate(text.splitlines(), 1):
        s = raw.rstrip()
        if not s.strip():
            continue
        if s.startswith("# ") and not d.title and not sec:
            d.title = s[2:].strip()
            continue
        if s.startswith("## "):
            sec, sub = _sec_name(s[3:]), ""
            d.sections.append((sec, ln))
            continue
        if s.startswith("### "):
            sub = s[4:].strip()
            d.subs.append((sec, sub, ln))
            continue
        if not sec:
            d.header.append((ln, s.strip()))
            m = re.match(r"^\s*(?:[-*]\s*)?(?:姓名|汇报人|报告人)\s*[：:]\s*(.*)$", s)
            if m:
                d.name = m[1].strip()
            continue
        if s.lstrip().startswith(">"):
            continue
        m = _BULLET.match(s)
        level = 2 if m and len(m.group(1).replace("\t", "    ")) >= 2 else 1
        body = s[m.end():] if m else s.strip()
        counts[sec] = counts.get(sec, 0) + 1
        sids = []
        for g in _TAG_S.findall(body):
            sids += [("S" + x.lstrip("Ss")) for x in re.split(r"\s*[,，、]\s*", g)]
        it = Item(ln, sec, counts[sec], body, clean_tags(body), sids, bool(_TAG_ME.search(body)), level=level, sub=sub)
        mp = _TAG_P.match(body)
        if mp:
            it.plan = mp[1]
            rest = clean_tags(body)
            ms = re.match(r"^\s*(" + "|".join(STATUSES) + r")\s*[：:，,。]?\s*(.*)$", rest)
            if ms:
                it.status, it.text = ms[1], ms[2].strip()
            else:
                it.text = rest
        d.items.append(it)
    return d


# ---------------------------------------------------------------- 数字、日期、编号

_CODE = re.compile(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z_]*-?\d+[A-Za-z0-9]*(?:-\d+)?")
_NUM = re.compile(r"(?<![\d.])(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?![\d])(\s*(?:%|％|个百分点))?")
_CN_COUNT = re.compile(r"(?<![一二两三四五六七八九十百千万第周期拜])([二两三四五六七八九十]{1,3})(?=[位名人篇份个条次章节页天周轮场组项处本段遍])")
_CN_ORD = re.compile(r"第\s*([一二两三四五六七八九十]{1,3})\s*(?=[章节轮次部分篇页条批])")
_YEARMONTH = re.compile(r"(?<!\d)(?:19|20)\d{2}\s*[-/.年]\s*\d{1,2}\s*月?(?![\d\-/.])|(?<!\d)(?:19|20)\d{2}\s*年")


def _blank(s: str, spans) -> str:
    out = list(s)
    for a, b in spans:
        for i in range(a, b):
            out[i] = " "
    return "".join(out)


def tokens(text: str, year: int) -> list[tuple[str, str, object]]:
    """要核对的东西：[(类别, 原样, 值)]。类别：日期 / 编号 / 数字。年份和「2026年9月」这样的年月不核对。"""
    s = unicodedata.normalize("NFKC", text or "")
    out = []
    ds = find_dates(s, year)
    for a, b, d in ds:
        out.append(("日期", s[a:b].strip(), (d.month, d.day)))
    s = _blank(s, [(a, b) for a, b, _ in ds])
    s = _blank(s, [m.span() for m in _YEARMONTH.finditer(s)])
    codes = list(_CODE.finditer(s))
    for m in codes:
        out.append(("编号", m.group(), m.group().lower()))
    s = _blank(s, [m.span() for m in codes])
    for m in _NUM.finditer(s):
        v = m.group(1)
        pct = bool(m.group(2))
        if "." not in v and "," not in v and 1900 <= int(v) <= 2100 and not pct:
            continue
        out.append(("数字", v + ("%" if pct else ""), (v, pct)))
    for rx in (_CN_COUNT, _CN_ORD):
        for m in rx.finditer(s):
            n = cn_int(m[1])
            if n is not None:
                out.append(("数字", s[m.start():m.end() + 1].strip(), (str(n), False)))
    return out


def _cn_expand(text: str) -> str:
    """把「四位」「第三章」里的中文数字也当作数字收进来。"""
    extra = [str(cn_int(m[1])) for rx in (_CN_COUNT, _CN_ORD) for m in rx.finditer(text) if cn_int(m[1]) is not None]
    return text + (" " + " ".join(extra) if extra else "")


class Evidence:
    def __init__(self, units: list[dict], year: int):
        self.by = {u["编号"]: u for u in units}
        self.year = year
        self._dates, self._codes, self._text = {}, {}, {}
        for u in units:
            t = unicodedata.normalize("NFKC", u["文本"])
            ds = {(d.month, d.day) for _, _, d in find_dates(t, year)}
            ds |= {(int(x[5:7]), int(x[8:10])) for x in u.get("日期", [])}
            self._dates[u["编号"]] = ds
            # 数字和编号也认所在文件的文件名（如 batch3_results.csv 里的 batch3）
            t2 = t + "\n" + unicodedata.normalize("NFKC", PurePath(u["文件"]).stem.replace("_", " "))
            self._text[u["编号"]] = _cn_expand(t2)
            self._codes[u["编号"]] = {m.group().lower() for m in _CODE.finditer(t2)}
        self.all = NumberIndex(list(self._text.items()))

    def find(self, kind: str, val, sids: list[str]) -> tuple[bool, list[str], str]:
        """在所引出处里找；找不到时返回别处的位置。"""
        if kind == "日期":
            here = [s for s in sids if val in self._dates.get(s, set())]
            other = [s for s, v in self._dates.items() if val in v][:3]
            return bool(here), here or other, "一致" if here else ""
        if kind == "编号":
            here = [s for s in sids if val in self._codes.get(s, set()) or val in self._text[s].lower()]
            other = [s for s, v in self._codes.items() if val in v][:3]
            return bool(here), here or other, "一致" if here else ""
        num, pct = val
        idx = NumberIndex([(s, self._text[s]) for s in sids])
        st, locs = idx.find(num, pct)
        if st:
            return True, locs, st
        st2, locs2 = self.all.find(num, pct)
        return False, locs2[:3] if st2 else [], ""


# ---------------------------------------------------------------- 核对

def _where(it: Item) -> str:
    return f"草稿第 {it.line} 行（{it.section}第 {it.idx} 条）"


def _short(s: str, n: int = 30) -> str:
    s = re.sub(r"\s+", " ", s)
    return s if len(s) <= n else s[:n - 1] + "…"


def check(draft: Draft, mat: dict) -> tuple[list[Finding], list[dict]]:
    F: list[Finding] = []
    nums: list[dict] = []
    year = int(mat["时间范围"]["止"][:4])
    units = mat["素材"]
    ev = Evidence(units, year)
    plans = {p["编号"]: p for p in ((mat.get("上期") or {}).get("计划") or [])}
    names = mat["结构"]
    secs = [s for s, _ in draft.sections]
    period = mat["名称"]

    # 结构
    if not draft.items:
        F.append(Finding(FAIL, "草稿是空的", "整份草稿", "草稿里没有任何事项", "按素材清单写好各节再生成"))
        return F, nums
    for s in names:
        if s == REVIEW_SECTION and not plans:
            continue
        if s not in secs:
            if s == REVIEW_SECTION:
                F.append(Finding(FAIL, "上期计划漏写", "整份草稿",
                                 f"缺少「{REVIEW_SECTION}」一节，上一期有 {len(plans)} 条计划都没有交代",
                                 "加上这一节，逐条写每条计划的完成情况"))
            else:
                F.append(Finding(WARN, "缺少一节", "整份草稿", f"{period}应有「{s}」一节，草稿里没有",
                                 "没有内容就写一条「无」"))
    for s, ln in draft.sections:
        if s not in names:
            F.append(Finding(WARN, "多出的一节", f"草稿第 {ln} 行", f"「{s}」不在{period}的固定结构里，按事实类小节核对",
                             f"改用固定的节名：{'、'.join(names)}"))
    seen = {}
    for s, ln in draft.sections:
        if s in seen:
            F.append(Finding(WARN, "重复的一节", f"草稿第 {ln} 行", f"「{s}」写了两次（第 {seen[s]} 行已有）", "合并成一节"))
        seen[s] = ln

    # 【待填写】
    if not draft.name:
        F.append(Finding(WARN, "汇报人未写", "草稿开头", "草稿开头没有「汇报人：姓名」这一行，Word 里会显示【待填写】（黄色）",
                         "在标题下面写一行「汇报人：姓名」"))
    for ln, h in draft.header:
        if PLACEHOLDER.search(h):
            F.append(Finding(WARN, "待填写残留", f"草稿第 {ln} 行", f"「{_short(h)}」还是【待填写】，Word 里会原样显示（黄色）",
                             "问本人后补上；发出前在 Word 里补也可以"))
    for it in draft.items:
        if PLACEHOLDER.search(it.raw):
            F.append(Finding(WARN, "待填写残留", _where(it), f"「{_short(it.text)}」还有【待填写】，Word 里会原样显示（黄色）",
                             "问本人后补上；发出前在 Word 里补也可以"))

    reviewed = {}
    for it in draft.items:
        w = _where(it)
        is_plan_sec = it.section in PLAN_SECTIONS
        is_review = it.section == REVIEW_SECTION
        # 出处编号存在
        bad = [s for s in it.sids if s not in ev.by]
        good = [s for s in it.sids if s in ev.by]
        for s in bad:
            F.append(Finding(FAIL, "出处编号不存在", w, f"[{s}] 在素材里没有这个编号", "到素材清单里找到真正的出处编号；找不到出处的内容删掉"))
        if is_review:
            if not it.plan:
                F.append(Finding(WARN, "上期计划格式", w, "这一行没有写对应哪条计划（[P1]、[P2]…）", "每行开头写计划编号"))
                continue
            if it.plan not in plans:
                F.append(Finding(FAIL, "计划编号不存在", w, f"[{it.plan}] 不在上一期的计划里（上一期共 {len(plans)} 条）",
                                 "改成素材清单里的计划编号"))
                continue
            if it.plan in reviewed:
                F.append(Finding(WARN, "上期计划重复", w, f"[{it.plan}] 已在草稿第 {reviewed[it.plan]} 行写过", "合并成一行"))
            reviewed[it.plan] = it.line
            p = plans[it.plan]
            if not it.status:
                F.append(Finding(FAIL, "上期计划状态", w, f"[{it.plan}] 没写完成情况，或写法不认识",
                                 f"计划编号后面写其中一个：{'、'.join(STATUSES)}"))
                continue
            if it.status == "已完成" and p["需本人确认"] and not it.me:
                F.append(Finding(FAIL, "需本人确认写成已完成", w,
                                 f"[{it.plan}]「{_short(p['计划'])}」在本期材料里没找到任何痕迹，不能写成已完成",
                                 "先问本人：做了的，按本人的话写并标 [本人]；没做的写「未开展」并说明原因"))
            elif it.status in ("进行中", "部分完成") and p["需本人确认"] and not it.me:
                if not good:
                    F.append(Finding(FAIL, "需本人确认写成有进展", w,
                                     f"[{it.plan}]「{_short(p['计划'])}」在本期材料里没找到任何痕迹，不能写成{it.status}",
                                     "先问本人；有进展的按本人的话写并标 [本人]，否则写「未开展」"))
                else:
                    F.append(Finding(ASK, "程序没认出进展", w, f"[{it.plan}] 程序没在材料里认出进展，草稿引了 {'、'.join(good)}",
                                     "请本人确认这些材料确实是这条计划的进展"))
            elif it.status == "已完成" and p["初判"] == "有进展" and not it.me:
                undone = [e["出处"] for e in p["依据"] if e["线索"] == "还没做完"]
                F.append(Finding(WARN, "完成与进行中", w,
                                 f"[{it.plan}] 材料显示还没做完" + (f"（{'、'.join(undone)}）" if undone else "（只看到进展，没看到完成的说法）") +
                                 "，草稿写的是已完成",
                                 "确实做完了就问本人并标 [本人]；否则改成「进行中」或「部分完成」"))
            if it.status in ("已完成", "进行中", "部分完成") and not good and not it.me:
                if not p["需本人确认"]:
                    F.append(Finding(FAIL, "出处缺失", w, "这条完成情况没有标出处", "在句末标上依据的出处编号，如 [S12]"))
            if it.status in ("已调整", "已取消") and not good and not it.me:
                F.append(Finding(FAIL, "出处缺失", w, f"写了「{it.status}」，但没说依据（谁决定的、为什么）",
                                 "标上材料出处，或问本人后标 [本人]"))
            if it.me:
                F.append(Finding(ASK, "本人口述", w, f"[{it.plan}]（{it.status}）依据是本人口述，材料里没有", "请本人再看一眼这句话"))
        elif is_plan_sec:
            if not good and not it.me and not PLACEHOLDER.search(it.raw) and not _NONE.match(it.text) and not bad:
                F.append(Finding(FAIL, "计划未经本人确认", w, f"「{_short(it.text)}」没有出处，也没标 [本人]",
                                 f"{mat['名称']}里的计划由本人决定：问过本人的标 [本人]；来自材料（如导师交代）的标出处；还没定的写【待填写】"))
        else:
            if _NONE.match(it.text):
                continue
            if not it.sids and not it.me:
                F.append(Finding(FAIL, "出处缺失", w, f"「{_short(it.text)}」没有标出处", "在句末标上依据的出处编号，如 [S12]；材料里找不到依据的删掉"))
            if it.me:
                F.append(Finding(ASK, "本人口述", w, f"「{_short(it.text)}」的依据是本人口述，材料里没有", "请本人再看一眼这句话"))
            if good and it.section in (DONE_SECTIONS | ONGOING_SECTIONS):
                far = [s for s in good if ev.by[s]["范围"] != "期内"]
                if far and len(far) == len(good):
                    kinds = "、".join(sorted({ev.by[s]["范围"] for s in far}))
                    F.append(Finding(WARN, "出处不在本期", w, f"所引的 {'、'.join(far)} 都是{kinds}的材料",
                                     "确认这件事是不是这段时间做的；不是的删掉或移到别的节"))
            if good and it.section in DONE_SECTIONS and not it.me:
                texts = [ev.by[s]["文本"] for s in good]
                if all(UNDONE.search(t) for t in texts) and not any(DONE.search(t) for t in texts):
                    F.append(Finding(WARN, "完成与进行中", w, f"写在「{it.section}」里，但所引材料显示还没做完（{'、'.join(good)}）",
                                     "改到「进行中」，或补上说明已完成的出处"))
                elif all(INTENT.search(t) and not UNDONE.search(t) and not DONE.search(t) for t in texts) and \
                        all(ev.by[s]["类别"] in ("正文",) for s in good):
                    F.append(Finding(WARN, "完成与进行中", w, f"所引材料（{'、'.join(good)}）只是打算或提醒，不能证明已经做了",
                                     "补上做了的出处，或问本人"))
        # 数字、日期、编号
        if not good and not it.me:
            continue
        toks = tokens(it.text, year)
        codes = {v for k, _, v in toks if k == "编号"}
        for kind, shown, val in toks:
            ok, locs, how = ev.find(kind, val, good) if good else (False, [], "")
            if not ok and kind == "数字" and not val[1] and "." not in val[0] and int(val[0]) <= 10:
                n = int(val[0])
                files = {ev.by[s]["文件"] for s in good}
                if n in (len(codes), len(files), len(set(good))) and n > 1:
                    ok, how, locs = True, "数出来的（与所列编号或出处的个数一致）", good
            row = {"位置": w, "类别": kind, "内容": shown, "结论": how if ok else "", "出处": locs}
            if ok:
                nums.append(row)
                continue
            if it.me:
                row["结论"] = "本人口述"
                nums.append(row)
                F.append(Finding(ASK, f"{kind}来自本人", w, f"{kind}「{shown}」在所引材料里没有，这条标了 [本人]", "请本人确认这个" + kind))
                continue
            row["结论"] = "找不到"
            nums.append(row)
            hint = f"；{'、'.join(locs)} 里有这个{kind}，如果说的是同一件事，把出处改成它" if locs else ""
            F.append(Finding(FAIL, f"{kind}找不到出处", w, f"{kind}「{shown}」在所引的 {'、'.join(good) or '出处'} 里找不到{hint}",
                             "改成材料里的写法；是自己算的或记得的，问本人后标 [本人]；说不清来源的删掉"))
    if plans and REVIEW_SECTION in secs:
        for pid, p in plans.items():
            if pid not in reviewed:
                F.append(Finding(FAIL, "上期计划漏写", f"「{REVIEW_SECTION}」一节",
                                 f"[{pid}]「{_short(p['计划'], 40)}」没有交代", "补一行：完成、进行中还是未开展，没做的写原因"))
    chat_files = {r["文件"] for r in mat.get("文件", []) if r.get("类型") == "聊天记录"}
    chat_lines = [it.line for it in draft.items if any(s in ev.by and ev.by[s]["文件"] in chat_files for s in it.sids)]
    if chat_lines:
        F.append(Finding(ASK, "引用了聊天记录", "草稿第 " + "、".join(str(x) for x in chat_lines) + " 行",
                         "这几条的依据是聊天记录，里面可能有别人的私事或原话",
                         "确认周报里只写了和你工作有关的事实，没有写进别人的隐私"))
    return F, nums
