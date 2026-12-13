"""素材卡：生成空白卡、读卡、逐卡核对（引文是否逐字出现在标注的页、概括里的数字有没有出处、题录是否对得上首页、
证据矩阵的观点有没有指向卡里的摘录）。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from biblio import title_on_page
from quote_check import EXACT, MISSING, MOVED, NEAR, SHORT, Source, check_numbers, expand_hint, fmt_units

FIELDS = ["研究问题", "方法", "数据与样本", "核心结论", "局限"]
LAYERS = ["核心", "方法", "背景"]
TYPES = {"期刊论文": "journal", "预印本": "preprint", "学位论文": "thesis", "会议论文": "conference", "图书": "book",
         "其他": ""}
TYPE_ZH = {v: k for k, v in TYPES.items() if v}
# 证据矩阵
DESIGNS = ["实验", "因果识别", "相关分析", "描述与案例", "综述与理论"]
CAUSAL_DESIGNS = {"实验", "因果识别"}
DIRECTIONS = ["支持", "部分支持", "无显著关系", "反对"]
CAUSAL_WORDS = ["导致", "促进", "提高", "提升", "降低", "造成", "使得", "带来", "因果"]
BIB_KEYS = [("title", "题名"), ("authors", "作者"), ("year", "年份"), ("venue", "来源"), ("volume", "卷"),
            ("issue", "期"), ("pages", "页码"), ("doi", "DOI"), ("arxiv", "arXiv"), ("type", "类型"),
            ("verified_by", "题录来源"), ("note", "题录备注")]


# ---------- 空白卡 ----------

def blank_card(pid: str, rel: str, rec: dict | None) -> dict:
    return {
        "编号": pid,
        "文件": rel,
        "题录": bib_zh(rec or {}),
        "分类层": "",
        "分类理由": "",
        **{f: {"概括": "", "原文": [{"页": "", "摘录": ""}]} for f in FIELDS},
        "与我的关系": "",
        "证据": {"设计": "", "分析单位": "", "地区": "", "观点": []},
        "状态": "待填写",
    }


def bib_zh(rec: dict) -> dict:
    out = {}
    for en, zh in BIB_KEYS:
        v = rec.get(en, "")
        if en == "type":
            v = TYPE_ZH.get(v, "其他" if v else "")
        if en == "year" and v is None:
            v = ""
        out[zh] = v if v is not None else ""
    return out


def bib_en(card: dict) -> dict:
    b = card.get("题录") or {}
    out = {en: b.get(zh, "") for en, zh in BIB_KEYS}
    out["type"] = TYPES.get(b.get("类型", ""), "")
    return out


def is_blank(card: dict) -> bool:
    return not any((card.get(f) or {}).get("概括", "").strip() for f in FIELDS if isinstance(card.get(f), dict))


# ---------- 读卡 ----------

def load_card(path: Path) -> tuple[dict | None, str]:
    try:
        text = path.read_text(encoding="utf-8-sig")
    except FileNotFoundError:
        return None, "卡片文件不存在"
    try:
        card = json.loads(text)
    except json.JSONDecodeError as e:
        return None, f"JSON 格式有误：第 {e.lineno} 行第 {e.colno} 列附近（{_json_hint(e.msg)}）"
    if not isinstance(card, dict):
        return None, "卡片最外层应该是 { … }"
    return card, ""


def _json_hint(msg: str) -> str:
    if "delimiter" in msg:
        return "可能少了逗号"
    if "Expecting property name" in msg:
        return "可能多了逗号，或键名没加双引号"
    if "Unterminated string" in msg:
        return "引号没有配对；摘录里的英文双引号要写成 \\\" 或换成中文引号"
    if "Invalid control character" in msg:
        return "字符串里有换行，请把换行删掉或写成 \\n"
    return msg


# ---------- 核对 ----------

@dataclass
class QuoteResult:
    field: str
    idx: int  # 1 起
    page: object
    text: str
    status: str
    found: list = field(default_factory=list)
    original: str = ""
    note: str = ""


@dataclass
class CardResult:
    pid: str
    filled: bool = False
    errors: list[str] = field(default_factory=list)  # 要改
    warnings: list[str] = field(default_factory=list)  # 提醒
    quotes: list[QuoteResult] = field(default_factory=list)
    numbers: dict = field(default_factory=dict)  # 字段 -> [(数字, 结论, 位置)]

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors

    def summary(self) -> str:
        if not self.filled:
            return "未填写"
        if self.errors:
            return f"{len(self.errors)} 处要改"
        n = len(self.quotes)
        return f"全部一致（{n} 处）" + (f"，{len(self.warnings)} 条提醒" if self.warnings else "")


def check_card(card: dict | None, load_err: str, pid: str, pages: list[str], refs: tuple[int, int] | None,
               topic: str, claims: dict | None = None) -> CardResult:
    r = CardResult(pid)
    if card is None:
        r.filled = True
        r.errors.append(load_err)
        return r
    if is_blank(card):
        return r
    r.filled = True
    src = Source(list(zip(range(1, len(pages) + 1), pages)), "页")

    if card.get("编号") and card["编号"] != pid:
        r.errors.append(f"「编号」写的是 {card['编号']}，这张卡对应的是 {pid}，请改回 {pid}")

    layer = str(card.get("分类层", "")).strip()
    if layer not in LAYERS:
        r.errors.append(f"「分类层」应为 {' / '.join(LAYERS)} 之一，现在是「{layer or '空'}」")
    elif not str(card.get("分类理由", "")).strip():
        r.warnings.append("「分类理由」是空的，请用一句话说明为什么归到这一层")

    for f in FIELDS:
        v = card.get(f)
        if not isinstance(v, dict):
            r.errors.append(f"缺少「{f}」，或格式不对（应为 {{\"概括\": …, \"原文\": [ … ]}}）")
            continue
        summ = str(v.get("概括", "")).strip()
        quotes = v.get("原文") or []
        if not isinstance(quotes, list):
            r.errors.append(f"「{f}」的「原文」应该是列表 [ … ]")
            continue
        quotes = [q for q in quotes if isinstance(q, dict) and str(q.get("摘录", "")).strip()]
        if not summ:
            r.errors.append(f"「{f}」的概括是空的")
        if v.get("原文未写明"):
            if quotes:
                r.warnings.append(f"「{f}」标了「原文未写明」，但又附了摘录，请二选一")
            continue
        if not quotes:
            r.errors.append(f"「{f}」没有原文摘录。每项概括至少要附一句原文和页码；"
                            f"论文确实没写的，概括写「原文未写明」，并加上 \"原文未写明\": true")
            continue
        qpages: set = set()
        for i, q in enumerate(quotes, 1):
            text = str(q.get("摘录", "")).strip()
            page = q.get("页", "")
            hint = expand_hint(page)
            if not hint:
                r.errors.append(f"「{f}」摘录 {i} 没写页码")
            m = src.locate(text, hint or None)
            qr = QuoteResult(f, i, page, text, m.status, m.units, m.original, m.note)
            r.quotes.append(qr)
            qpages |= set(m.units) | {h for h in hint if isinstance(h, int)}
            where = f"「{f}」摘录 {i}"
            if m.status == MOVED:
                r.errors.append(f"{where}：页码不对，{m.note}，请把「页」改成 {fmt_units(m.units)}")
            elif m.status == NEAR:
                r.errors.append(f"{where}：{m.note}。原文是：「{m.original}」")
            elif m.status == SHORT:
                r.errors.append(f"{where}：{m.note}")
            elif m.status == MISSING:
                tail = f"。最接近的是第 {fmt_units(m.units)} 页：「{m.original[:200]}」" if m.original else ""
                r.errors.append(f"{where}：第 {page or '?'} 页找不到这句话（{m.note}）{tail}。"
                                f"摘录必须从原文逐字复制，不能翻译或改写")
            if m.status == EXACT and m.units and _in_refs(text, min(m.units), pages, refs):
                r.warnings.append(f"{where} 在参考文献部分（第 {fmt_units(m.units)} 页），请换成正文里的句子")
            if len(text) > 700:
                r.warnings.append(f"{where} 太长（{len(text)} 字符），摘最关键的一两句即可")
        nums = check_numbers(summ, [str(q.get("摘录", "")) for q in quotes], src, qpages)
        r.numbers[f] = nums
        for s, st, locs in nums:
            if st == "未找到":
                r.errors.append(f"「{f}」概括里的数字 {s} 在原文里找不到，请核对后改正或删掉")
            elif st == "别处":
                r.warnings.append(f"「{f}」概括里的数字 {s} 不在所附摘录里（原文第 {fmt_units(locs[:5])} 页有）。"
                                  f"如果说的是同一件事，请把那一句也摘进来；如果不是，就是数字写错了")

    if topic and not str(card.get("与我的关系", "")).strip():
        r.warnings.append("「与我的关系」是空的")

    _check_biblio(card, pages, r)
    _check_evidence(card, r, claims or {}, src)
    return r


def evidence_filled(card: dict) -> bool:
    ev = card.get("证据")
    if ev is None:
        return False
    if not isinstance(ev, dict):
        return True
    return bool(str(ev.get("设计", "")).strip() or ev.get("观点"))


def _check_evidence(card: dict, r: CardResult, claims: dict, src: Source):
    """「证据」是可选项：没填（或是空白模板）时，只在登记了观点清单的情况下提醒一句。"""
    if not evidence_filled(card):
        if claims:
            r.warnings.append("还没填「证据」（研究设计、分析单位、支持哪些观点），这篇不会出现在证据矩阵里")
        return
    ev = card["证据"]
    if not isinstance(ev, dict):
        r.errors.append("「证据」格式不对，应为 {\"设计\": …, \"分析单位\": …, \"地区\": …, \"观点\": [ … ]}")
        return
    design = str(ev.get("设计", "")).strip()
    if design not in DESIGNS:
        r.errors.append(f"「证据」的「设计」应为 {' / '.join(DESIGNS)} 之一，现在是「{design or '空'}」")
    items = ev.get("观点") or []
    if not isinstance(items, list):
        r.errors.append("「证据」的「观点」应该是列表 [ … ]")
        return
    qmap = {(q.field, q.idx): q for q in r.quotes}
    seen = set()
    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            r.errors.append(f"「证据」观点 {i} 格式不对，应为 {{\"编号\": …, \"方向\": …, \"出处\": …, \"说明\": …}}")
            continue
        cid = str(it.get("编号", "")).strip()
        where = f"「证据」观点 {i}" + (f"（{cid}）" if cid else "")
        if not claims:
            r.errors.append(f"{where}：还没有登记观点清单，请先用 claim 登记要比较的观点")
        elif cid not in claims:
            r.errors.append(f"{where}：「{cid or '空'}」不在观点清单里（现有 {'、'.join(claims)}）")
        elif cid in seen:
            r.warnings.append(f"{where}：同一篇对同一个观点写了两次，请合并成一条")
        seen.add(cid)
        d = str(it.get("方向", "")).strip()
        if d not in DIRECTIONS:
            r.errors.append(f"{where}：「方向」应为 {' / '.join(DIRECTIONS)} 之一，现在是「{d or '空'}」")
        note = str(it.get("说明", "")).strip()
        if d == "部分支持" and not note:
            r.errors.append(f"{where}：「部分支持」要在「说明」里写清楚哪部分支持、哪部分不支持")
        ref = str(it.get("出处", "")).strip()
        m = re.fullmatch(r"(\S+?)\s*(\d+)", ref)
        if not m or m.group(1) not in FIELDS:
            r.errors.append(f"{where}：「出处」应写成「字段 序号」，如「核心结论 1」，指向这张卡里的一句摘录")
            continue
        q = qmap.get((m.group(1), int(m.group(2))))
        if not q:
            r.errors.append(f"{where}：「{m.group(1)}」没有第 {m.group(2)} 句摘录")
            continue
        if note and q.status == EXACT:
            for s, st, _ in check_numbers(note, [q.text], src, set(q.found)):
                if st == "未找到":
                    r.errors.append(f"{where}：「说明」里的数字 {s} 在原文里找不到，请核对后改正或删掉")
                elif st != "引文中":
                    r.warnings.append(f"{where}：「说明」里的数字 {s} 不在所引的「{ref}」里，请换成含这个数字的那句摘录")
        if design in DESIGNS and design not in CAUSAL_DESIGNS and d in ("支持", "部分支持"):
            hit = [w for w in CAUSAL_WORDS if w in note]
            if hit:
                r.warnings.append(f"{where}：研究设计是「{design}」，「说明」里的「{hit[0]}」容易读成因果，"
                                  f"建议写成「正相关」「有关联」")


def _in_refs(text: str, page: int, pages: list[str], refs: tuple[int, int] | None) -> bool:
    """摘录是否落在参考文献部分。参考文献标题所在的那一页，只算标题之后的内容。"""
    if not refs or page < refs[0]:
        return False
    if page > refs[0]:
        return True
    tail = "\n".join(pages[page - 1].split("\n")[refs[1]:])
    return Source([(page, tail)], "页").locate(text, None).status == EXACT


def _check_biblio(card: dict, pages: list[str], r: CardResult):
    b = card.get("题录")
    if not isinstance(b, dict):
        r.errors.append("缺少「题录」")
        return
    title = str(b.get("题名", "")).strip()
    head = "\n".join(pages[:2])
    if not title:
        r.errors.append("「题录」里的题名是空的，请照 PDF 首页填写题名、作者、年份、来源")
        return
    if not title_on_page(title, head):
        r.errors.append(f"题名「{title[:60]}」在 PDF 第 1～2 页上找不到，请照首页逐字填写")
    src = str(b.get("题录来源", "")).strip()
    if not src or src == "首页":
        if not b.get("作者") or not b.get("年份"):
            r.warnings.append("题录缺作者或年份，请照首页补全")
        if not src:
            r.warnings.append("这篇在数据库里没查到，题录是照首页填的，请把「题录来源」写成「首页」，并人工核对一遍")
    if b.get("题录备注"):
        r.warnings.append(f"题录：{b['题录备注']}")


def card_pages(card: dict, field_name: str) -> str:
    v = card.get(field_name) or {}
    ps = []
    for q in v.get("原文") or []:
        if isinstance(q, dict) and str(q.get("摘录", "")).strip() and q.get("页", "") != "":
            ps.append(str(q["页"]))
    return "、".join(dict.fromkeys(ps))


__all__ = ["FIELDS", "LAYERS", "DESIGNS", "CAUSAL_DESIGNS", "DIRECTIONS", "evidence_filled", "blank_card", "bib_zh", "bib_en", "is_blank", "load_card", "check_card",
           "CardResult", "QuoteResult", "card_pages", "EXACT", "NEAR", "MOVED", "MISSING", "SHORT"]
