"""英文论文润色：Word 进，修订版出。改语言，不改内容；数字、引用、公式、术语被改了的句子退回原文。

  doctor    检查运行环境、Hopkit 密钥和余额（只查询，不扣费）
  estimate  只报字数和预计费用，不调用模型
  run       润色。先报字数和费用；超过 ¥10 或余额不够时要加 --confirm 才开始

交付：修订版（Word 修订，可逐条接受 / 拒绝）、润色版（接受全部修订后的干净稿）、修改说明.xlsx、润色报告.md。
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.request
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pp_check as pc
import pp_consist as cs
import pp_read as rd
import zhiyan_cost
import zy_privacy as zp
import zy_revise as zr
import zy_spend

UserError = rd.UserError
BASE_URL = zy_spend.BASE_URL
DEFAULT_MODEL = "claude-sonnet-5"
CHEAP_MODEL = "gpt-6-sol"
MODEL = os.environ.get("ZHIYAN_POLISH_MODEL", DEFAULT_MODEL)
AUTHOR = "AI 润色"
PROMPT_VERSION = "pp1"
BATCH_WORDS = 1200
WORKERS = 3
TIMEOUT = 300
LEVELS = {"light": "轻改", "standard": "标准", "deep": "深改"}
# ¥ / 百万 tokens（输入, 输出）。先从平台 /api/pricing 查，查不到用这里的参考价
PRICES = {"claude-sonnet-5": (8.5, 42.5), "gpt-6-sol": (2, 10), "deepseek-v4-pro": (8.1, 24.3), "claude-opus-5": (21.25, 106.25)}
SYS_TOKENS = 1600
TYPES = {"grammar": "语法", "spelling": "拼写", "punctuation": "标点", "word choice": "用词", "word": "用词", "tone": "语气",
         "concision": "简洁", "clarity": "清晰", "consistency": "统一", "article": "语法", "tense": "语法"}
NOTICE = ("修订版里的每一处改动都请过目再接受。程序只核对了数字、否定词、引用、公式和术语，"
          "意思有没有变、用词合不合领域习惯，要作者自己判断。")
STATEMENT = ("The authors used an AI-assisted tool for English language editing of this manuscript. "
             "All suggested changes were reviewed and approved by the authors, who take full responsibility for the content.")


# ---------------------------------------------------------------- 提示词

RULES = {
    "light": ("Correct errors only: grammar, spelling, punctuation, articles, singular/plural, subject-verb agreement, "
              "tense consistency. Do not rephrase sentences that are already correct. Change as few words as possible "
              "(at most about 20% of the words of any sentence)."),
    "standard": ("Correct all errors (grammar, spelling, punctuation, articles, agreement, tense) and improve academic "
                 "style: remove colloquial wording and redundancy, use more precise words, and split a sentence only "
                 "when it is very long. Keep the author's sentence order and structure. Change at most about 40% of "
                 "the words of any sentence."),
    "deep": ("Do everything of the 'standard' level, with the same limit (at most about 40% of the words of any "
             "sentence). In addition, in \"comments\" give paragraph-level advice where it really helps: logical gaps, "
             "unclear claims, repetition, or a paragraph that should be reordered. Advice goes ONLY into comments; "
             "never rewrite or reorder the paragraph itself."),
}

SYSTEM = """You are a careful copy editor for English academic manuscripts. You edit LANGUAGE ONLY; the content belongs to the authors.

Level: {level}
{rules}
Spelling: {spelling}.{journal}

Hard rules (a program checks every sentence and rejects edits that break them):
1. Tokens like ⟦3⟧ or ⟦3:hint⟧ stand for protected content (citations, formulas, italic species names, superscripts, links, footnote marks). Copy every token exactly, keep it in the same sentence and in the same order, next to the same words. Never add, delete, merge or edit a token. Writing it back as ⟦3⟧ is fine.
2. Never change any number, unit, percentage, p value, range, sample size or statistic, and never spell numbers out or turn words into numbers.
3. Never change the strength of a claim: keep hedges (may, might, suggest, indicate, likely, appear) and keep strong words (demonstrate, show, confirm) as they are. Keep every negation (not, no, without, neither, nor).
4. Never add information: no new facts, citations, examples, names, acronyms or sentences. If something seems missing or unclear, say so in "comments" instead of writing it.
5. Keep technical terms, gene/protein/strain names, abbreviations and the terms in the "keep" list exactly as written.
6. Keep the same sentences in the same order. You may split one long sentence into two or join two short ones, nothing more.
7. Do not paraphrase for its own sake. This is not rewording to avoid plagiarism or AI detection; if a sentence is fine, leave it unchanged.

Input: JSON with "paragraphs" (each has "id" and "text"), an optional "context_before" (the paragraph before them, for reference only, do not return it) and "keep" (terms that must not change).

Reply with JSON only, no markdown fence:
{{"paragraphs": [{{"id": <same id>, "text": "<edited paragraph with every token kept>", "edits": [{{"from": "<original words>", "to": "<new words>", "type": "grammar|spelling|punctuation|word choice|tone|concision|clarity", "why": "<reason in Simplified Chinese, under 25 characters>"}}], "comments": ["<optional note to the author in Simplified Chinese>"]}}]}}
Return every paragraph, in order. If a paragraph needs no change, return its text unchanged with "edits": []. Keep "comments" empty unless there is something the author must decide; at most 2 per paragraph."""

STRICT = ("\n\nIMPORTANT: a previous attempt for these paragraphs was rejected by the checker because it changed numbers, "
          "negations, tokens or terms, or rewrote too much. This time make only minimal corrections of clear errors, "
          "and leave every sentence that is acceptable unchanged.")


def system_prompt(level: str, spelling: str, journal: str, strict: bool) -> str:
    sp = {"us": "American English (analyze, color, center)", "uk": "British English (analyse, colour, centre)"}[spelling]
    j = f"\nTarget journal: {journal}. Follow its usual style where it does not conflict with the rules." if journal else ""
    s = SYSTEM.format(level=level, rules=RULES[level], spelling=sp, journal=j)
    return s + (STRICT if strict else "")


# ---------------------------------------------------------------- 价格和估算

def prices(model: str) -> tuple[float, float, str]:
    """(输入, 输出) ¥/百万 tokens 和来源。"""
    try:
        req = urllib.request.Request(zy_spend.origin() + "/api/pricing", headers={"User-Agent": zy_spend.UA, "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=10) as r:
            d = json.loads(r.read().decode("utf-8"))
        g = (d.get("group_ratio") or {}).get("default", 1)
        for m in d.get("data") or []:
            if m.get("model_name") == model:
                mm = re.search(r"p\s*\*\s*([\d.]+)\s*\+\s*c\s*\*\s*([\d.]+)", m.get("billing_expr") or "")
                if mm:
                    return float(mm[1]) * g, float(mm[2]) * g, "平台标价"
    except Exception:  # noqa: BLE001
        pass
    if model in PRICES:
        return (*PRICES[model], "参考价")
    return (*PRICES[DEFAULT_MODEL], f"查不到 {model} 的价格，按 {DEFAULT_MODEL} 估")


def tokens_of(s: str) -> int:
    return max(1, len(s) // 4)


def usage(units, batches, level: str) -> dict:
    """预计用量（tokens）和用时，不含价格（网页版按自己的价格算）。"""
    body = sum(tokens_of(u.para.shown) for u in units)
    # 实测（样稿 322 词）：占位符和 JSON 让输入约 2 倍正文；回复要整段写回再加每处改动的中文理由，约 4.2 倍
    tin = SYS_TOKENS * len(batches) + int(body * 2)
    tout = int(body * (5 if level == "deep" else 4.5))
    secs = tout / 50 / min(WORKERS, max(1, len(batches))) + 15 * len(batches) / WORKERS
    return {"tokens_in": tin, "tokens_out": tout,
            "minutes": (max(1, round(secs / 60 * 0.7)), max(2, round(secs / 60 * 1.5)))}


def cost_range(tin: int, tout: int, pin: float, pout: float) -> tuple[float, float]:
    mid = tin / 1e6 * pin + tout / 1e6 * pout
    return max(0.01, mid * 0.7), max(0.02, mid * 1.6)


def estimate(units, batches, level: str, model: str) -> dict:
    u = usage(units, batches, level)
    pin, pout, src = prices(model)
    lo, hi = cost_range(u["tokens_in"], u["tokens_out"], pin, pout)
    return {**u, "lo": lo, "hi": hi, "price_src": src, "pin": pin, "pout": pout}


# ---------------------------------------------------------------- 分批、调用、缓存

@dataclass
class Batch:
    no: int
    idx: list[int]           # units 的下标
    context: str = ""


def make_batches(units) -> list[Batch]:
    """按字数分批，不按章节切（每批都要带一遍规则，批数少一点省钱）；标题单独一批，只轻改。"""
    out, cur, words, title = [], [], 0, None
    for i, u in enumerate(units):
        if cur and (words + u.words > BATCH_WORDS or (u.kind == "title") != title):
            out.append(cur)
            cur, words = [], 0
        cur.append(i)
        words += u.words
        title = u.kind == "title"
    if cur:
        out.append(cur)
    res = []
    for n, idx in enumerate(out, 1):
        first = idx[0]
        ctx = units[first - 1].para.text if first > 0 and units[first - 1].section == units[first].section else ""
        res.append(Batch(n, idx, ctx[-1200:]))
    return res


def cache_dir() -> Path:
    d = Path(os.environ.get("ZHIYAN_POLISH_CACHE") or Path.home() / ".cache" / "zhiyan-paper-polish")
    d.mkdir(parents=True, exist_ok=True)
    cutoff = time.time() - 14 * 86400
    for f in d.glob("*.json"):
        try:
            if f.stat().st_mtime < cutoff:
                f.unlink()
        except OSError:
            pass
    return d


def parse_reply(text: str) -> dict:
    t = text.strip()
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", t)
    a, b = t.find("{"), t.rfind("}")
    if a < 0 or b < a:
        raise ValueError("没有 JSON")
    d = json.loads(t[a:b + 1])
    if not isinstance(d.get("paragraphs"), list):
        raise ValueError("缺少 paragraphs")
    return d


FAKE = None  # 测试用：一个函数 (payload: dict, strict: bool) -> dict，替代真实调用


def load_fake():
    global FAKE
    p = os.environ.get("ZHIYAN_POLISH_FAKE")
    if not p:
        return
    import importlib.util
    spec = importlib.util.spec_from_file_location("pp_fake", p)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    FAKE = mod.respond


class Stop(Exception):
    """密钥、余额问题：后面的批次不用再试了。"""


FORMAT_AGAIN = ("\n\nIMPORTANT: your previous reply could not be parsed. Reply with exactly one JSON object in the format above "
                "and nothing else: no explanation, no markdown fence, no text before or after it.")
FORMAT_TRIES = 3


def _post_text(payload: dict, system: str, key: str, strict: bool) -> tuple[str, dict]:
    if FAKE is not None:
        try:
            r = FAKE(payload, strict, system)
        except Exception as e:  # noqa: BLE001  假模型按真实调用的方式报错
            if re.search(r"401|余额|402|403", str(e)):
                raise Stop(str(e)) from None
            raise RuntimeError(str(e)) from None
        return (r if isinstance(r, str) else json.dumps(r, ensure_ascii=False)), {"prompt_tokens": 0, "completion_tokens": 0}
    body = {"model": MODEL, "messages": [{"role": "system", "content": system},
                                         {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]}
    if MODEL.startswith(("claude-", "gpt-")):  # 默认的思考按输出计费，样稿上多花近一倍，改动没有变多
        body["reasoning_effort"] = "low"
    r = zy_spend._post("/chat/completions", body, key, TIMEOUT)
    msg = ((r.get("choices") or [{}])[0].get("message") or {})
    text = msg.get("content") or ""
    if isinstance(text, list):
        text = "".join(x.get("text", "") for x in text if isinstance(x, dict))
    return text, r.get("usage") or {}


def call_model(payload: dict, system: str, key: str, strict: bool) -> tuple[dict, dict]:
    """返回 (解析好的回复, usage)。网络出错等一会再试（共 3 次）；回复格式不对马上重试并提醒只回 JSON（共 3 次）。"""
    err = None
    bad = 0
    waits = iter((5, 15))
    used = Counter()
    while True:
        try:
            text, usage = _post_text(payload, system + (FORMAT_AGAIN if bad else ""), key, strict)
            used.update({k: int(v or 0) for k, v in usage.items() if k in ("prompt_tokens", "completion_tokens")})
            return parse_reply(text), dict(used)
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|402|403", str(e)):
                raise Stop(str(e)) from None
            wait = next(waits, None)
            if wait is None or e.status == zy_spend.TIMEOUT and wait > 5:
                break
            time.sleep(wait)
        except ValueError as e:
            err = ValueError(f"模型回复的格式不对（{e}）")
            bad += 1
            if bad >= FORMAT_TRIES:
                break
    raise RuntimeError(str(err) if err else "调用失败")


@dataclass
class Result:
    new: str = ""                 # 模型改回来的（占位符已规范）
    edits: list = field(default_factory=list)
    comments: list = field(default_factory=list)
    review: object = None
    retried: bool = False
    error: str = ""


class Runner:
    def __init__(self, units, a, key: str, terms: list[str], spelling: str):
        self.units, self.a, self.key, self.terms, self.spelling = units, a, key, terms, spelling
        self.cache = cache_dir()
        self.lock = threading.Lock()
        self.usage = Counter()
        self.calls = 0
        self.cached = 0
        self.done = 0
        self.stop = ""

    def level_of(self, u) -> str:
        return "light" if u.kind == "title" else self.a.level

    def payload(self, idx: list[int], context: str) -> dict:
        d = {"paragraphs": [{"id": i + 1, "text": self.units[i].para.shown} for i in idx]}
        if context:
            d["context_before"] = context
        keep = [t for t in self.terms if any(t in self.units[i].para.text for i in idx)]
        if keep:
            d["keep"] = keep[:80]
        return d

    def ask(self, idx: list[int], context: str, strict: bool) -> dict:
        level = self.a.level if any(self.units[i].kind != "title" for i in idx) else "light"
        system = system_prompt(level, self.spelling, self.a.journal or "", strict)
        payload = self.payload(idx, context)
        fp = zy_spend.fingerprint(PROMPT_VERSION, MODEL, system, json.dumps(payload, ensure_ascii=False, sort_keys=True))
        cf = self.cache / f"{fp}.json"
        # 测试模式默认不用缓存；显式设了 ZHIYAN_POLISH_CACHE 时照常用（测中断后重跑）
        use_cache = FAKE is None or bool(os.environ.get("ZHIYAN_POLISH_CACHE"))
        if cf.exists() and use_cache:
            try:
                d = json.loads(cf.read_text(encoding="utf-8"))
                with self.lock:
                    self.cached += 1
                return d
            except ValueError:
                pass
        if self.stop:
            raise Stop(self.stop)
        d, usage = call_model(payload, system, self.key, strict)
        with self.lock:
            self.calls += 1
            self.usage["in"] += int(usage.get("prompt_tokens") or 0)
            self.usage["out"] += int(usage.get("completion_tokens") or 0)
        if use_cache:
            cf.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
        return d

    def take(self, d: dict, idx: list[int]) -> dict[int, Result]:
        got = {}
        for p in d.get("paragraphs") or []:
            try:
                got[int(p.get("id")) - 1] = p
            except (TypeError, ValueError):
                continue
        out = {}
        for i in idx:
            p = got.get(i) or {}
            u = self.units[i]
            new = pc.norm_tokens(str(p.get("text") or ""))
            rv = pc.review(u.para.flat, new, self.level_of(u), self.terms)
            edits = [e for e in (p.get("edits") or []) if isinstance(e, dict)]
            comments = [str(c).strip() for c in (p.get("comments") or []) if str(c).strip()][:3]
            out[i] = Result(new, edits, comments, rv)
        return out

    def run_batch(self, b: Batch) -> dict[int, Result]:
        try:
            res = self.take(self.ask(b.idx, b.context, False), b.idx)
            # 有句子被退回的段落单独再要一次（严格提示），只重发这几段，多花的钱有限
            again = [i for i in b.idx if res[i].review.whole or res[i].review.reverted]
            if again:
                try:
                    res2 = self.take(self.ask(again, b.context if again[0] == b.idx[0] else "", True), again)
                    for i in again:
                        if len(res2[i].review.reverted) + bool(res2[i].review.whole) * 99 < \
                                len(res[i].review.reverted) + bool(res[i].review.whole) * 99:
                            res[i] = res2[i]
                        res[i].retried = True
                except (RuntimeError, Stop):
                    pass
        except Stop as e:
            with self.lock:
                self.stop = self.stop or str(e)
            res = {i: Result(error=str(e)) for i in b.idx}
        except RuntimeError as e:
            res = {i: Result(error=str(e)) for i in b.idx}
        with self.lock:
            self.done += 1
            n = len(self.batches)
            words = sum(self.units[i].words for i in b.idx)
            bad = sum(1 for i in b.idx if res[i].error)
            print(f"  {self.done}/{n} 批（{words} 词）" + ("：失败，保留原文" if bad else "完成"))
        return res

    def run(self, batches: list[Batch]) -> dict[int, Result]:
        self.batches = batches
        out: dict[int, Result] = {}
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            for r in ex.map(self.run_batch, batches):
                out.update(r)
        return out


# ---------------------------------------------------------------- 结果整理

def visible(para: zr.Para, s: str) -> str:
    return pc.TOKEN.sub(lambda m: para.atoms[int(m.group(1)) - 1].text if int(m.group(1)) <= len(para.atoms) else m.group(), s)


def guess_type(old: str, new: str) -> str:
    wo, wn = pc.words(old.lower()), pc.words(new.lower())
    if wo == wn:
        return "标点"
    if len(wo) == len(wn) == 1:
        a, b = wo[0], wn[0]
        if a.rstrip("s") == b.rstrip("s") or a[:4] == b[:4] and abs(len(a) - len(b)) <= 3:
            return "语法"
    if set(wo) <= {"a", "an", "the"} and set(wn) <= {"a", "an", "the"}:
        return "语法"
    return "用词"


def match_edit(old: str, new: str, edits: list) -> dict | None:
    o, n = old.strip().lower(), new.strip().lower()
    best, score = None, 0.0
    for e in edits:
        ef, et = str(e.get("from") or "").lower(), str(e.get("to") or "").lower()
        s = 0.0
        if n and n in et or et and et in n:
            s += 1
        if o and o in ef or ef and ef in o:
            s += 1
        if s > score:
            best, score = e, s
    return best if score >= 1 else None


@dataclass
class Row:
    where: str
    old: str
    new: str
    kind: str
    why: str
    sentence: str


@dataclass
class Ask:
    where: str
    orig: str
    model: str
    reasons: list
    action: str


def collect(units, results, fixes_by_unit, final) -> tuple[list[Row], list[Ask], Counter]:
    rows, asks = [], []
    for i, u in enumerate(units):
        r = results.get(i)
        para = u.para
        if r is None:
            continue
        if r.error:
            asks.append(Ask(u.where, para.text, "", [f"这一段没有润色成功（{r.error}）"], "保留原文"))
            continue
        rv = r.review
        if rv.whole:
            asks.append(Ask(u.where, para.text, visible(para, r.new), [rv.whole], "整段保留原文"))
        for g in rv.groups:
            if g.status == "reverted" and not rv.whole:
                asks.append(Ask(u.where, visible(para, g.o).strip(), visible(para, g.n).strip(), g.reasons, "这句保留原文"))
            elif g.status == "flagged":
                asks.append(Ask(u.where, visible(para, g.o).strip(), visible(para, g.n).strip(), g.reasons, "已改，请确认"))
            if g.status not in ("kept", "flagged"):
                continue
            o, n = visible(para, g.o), visible(para, g.n)
            for tag, i1, i2, j1, j2 in zr.diff_ops(o, n):
                if tag == "equal":
                    continue
                old, new = o[i1:i2].strip(), n[j1:j2].strip()
                if not old and not new:
                    continue
                e = match_edit(old, new, r.edits)
                kind = TYPES.get(str(e.get("type") or "").lower(), "") if e else ""
                rows.append(Row(u.where, old or "（新加）", new or "（删去）", kind or guess_type(old, new),
                                str(e.get("why") or "") if e else "", n.strip()))
        for f in fixes_by_unit.get(i, []):
            rows.append(Row(u.where, f.old, f.new, "统一", f.why, ""))
    return rows, asks, Counter(r.kind for r in rows)


# ---------------------------------------------------------------- 写 Word

def anchor_runs(doc, para: zr.Para, start: int, end: int):
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    hit = para.anchor_runs(start, end)
    if not hit:
        return None
    p = Paragraph(para.p, doc._body)
    return [Run(hit[0], p), Run(hit[1], p)]


def add_comments(doc, units, results, notes) -> int:
    n = 0

    def put(para, s, e, text):
        nonlocal n
        runs = anchor_runs(doc, para, s, e)
        if runs:
            doc.add_comment(runs, text=text, author=AUTHOR, initials="AI")
            n += 1

    for i, u in enumerate(units):
        r = results.get(i)
        if not r or r.error:
            continue
        para = u.para
        rv = r.review
        for g in rv.groups:
            if g.status == "flagged":
                put(para, g.start, g.end, "；".join(g.reasons))
            elif g.status == "reverted" and not rv.whole:
                model = visible(para, g.n).strip()
                if all(x.startswith("改动较大") for x in g.reasons):
                    put(para, g.start, g.end, "这句改动较大，按规则保留了原文。可以参考的改法：" + model
                        + "\n如果同意，请自己在文中修改。")
                else:
                    put(para, g.start, g.end, "这句保留了原文，没有采用模型的改法，因为" + "；".join(g.reasons)
                        + "。\n模型的改法：" + model + "\n这句里的其他语言问题（如果有）请对照上面自己修改。")
        for c in r.comments:
            put(para, 0, len(para.flat), "建议：" + c)
    for nt in notes:
        if nt.ui is None:
            continue
        r = results.get(nt.ui)
        if nt.find and r and any(nt.find.lower() in c.lower() for c in r.comments):
            continue  # 模型的建议已经说了同一件事
        para = units[nt.ui].para
        k = para.flat.find(nt.find) if nt.find else -1
        put(para, max(0, k), k + len(nt.find) if k >= 0 else len(para.flat), nt.text)
    return n


def write_docs(src: Path, finals: dict[int, str], out_rev: Path, out_clean: Path, results, notes) -> tuple[int, int, list]:
    """写修订版和润色版，并自检：全部拒绝 = 原文，全部接受 = 润色版。返回 (修订数, 批注数, 没写进去的段落)。"""
    paper = rd.read_paper(src)
    doc = paper.doc
    roots = [doc.element.body] + [p.element for p in rd.story_parts(doc)]
    rev = zr.Rev.for_doc(*roots, author=AUTHOR)
    failed = []
    for i, u in enumerate(paper.units):
        t = finals.get(i)
        if t is None or t == u.para.flat:
            continue
        try:
            zr.apply(u.para, t, rev)
        except zr.Mismatch as e:
            failed.append((u.where, str(e)))

    clean = rd.read_paper(src)
    crev = zr.Rev()
    for i, u in enumerate(clean.units):
        t = finals.get(i)
        if t is not None and t != u.para.flat:
            try:
                zr.apply(u.para, t, crev)
            except zr.Mismatch:
                pass
    zr.accept_all(clean.doc.element.body)

    orig = rd.open_paper(src)
    rej = zr.reject_all(copy.deepcopy(doc.element.body))
    acc = zr.accept_all(copy.deepcopy(doc.element.body))
    if zr.canon(rej) != zr.canon(orig.element.body):
        raise RuntimeError("自检没通过：修订版「全部拒绝」后和原文不一样，为了不弄坏稿子，这次没有生成文件")
    if zr.canon(acc) != zr.canon(clean.doc.element.body):
        raise RuntimeError("自检没通过：修订版「全部接受」后和润色版不一样，这次没有生成文件")

    ncom = add_comments(doc, paper.units, results, notes)
    doc.save(str(out_rev))
    clean.doc.save(str(out_clean))
    return rev.count, ncom, failed


def write_xlsx(path: Path, rows: list[Row], asks: list[Ask], notes_all: list[str]):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    head = Font(bold=True)
    fill = PatternFill("solid", fgColor="E8F1EA")
    wrap = Alignment(wrap_text=True, vertical="top")

    def sheet(ws, cols, widths, data):
        ws.append(cols)
        for c in ws[1]:
            c.font, c.fill = head, fill
        for row in data:
            ws.append(row)
        for k, wdt in enumerate(widths):
            ws.column_dimensions[chr(65 + k)].width = wdt
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = wrap
        ws.freeze_panes = "A2"
        if data:
            ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "修改明细"
    sheet(ws, ["序号", "位置", "原文", "改后", "类型", "理由", "所在句子（改后）"], [6, 22, 26, 26, 8, 26, 60],
          [[k, r.where, r.old, r.new, r.kind, r.why, r.sentence] for k, r in enumerate(rows, 1)])
    sheet(wb.create_sheet("要作者确认"), ["序号", "位置", "原文", "模型的改法", "原因", "处理"], [6, 22, 50, 50, 36, 14],
          [[k, x.where, x.orig, x.model, "；".join(x.reasons), x.action] for k, x in enumerate(asks, 1)])
    sheet(wb.create_sheet("全文统一和提示"), ["序号", "内容"], [6, 100], [[k, t] for k, t in enumerate(notes_all, 1)])
    wb.save(str(path))


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while (p := path.with_name(f"{path.stem}_{i}{path.suffix}")).exists():
        i += 1
    return p


# ---------------------------------------------------------------- 命令

def read_terms(path: str | None) -> list[str]:
    if not path:
        return []
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        raise UserError(f"找不到术语表「{path}」")
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise UserError(f"术语表「{p.name}」编码不认识，请另存为 UTF-8 的文本或 CSV")
    out = []
    for line in text.splitlines():
        t = re.split(r"[,\t，]", line)[0].strip()
        if t and t.lower() not in ("term", "术语", "source", "原文"):
            out.append(t)
    if not out:
        raise UserError(f"术语表「{p.name}」是空的。每行写一个不能改的词，例如 CRISPR-Cas9")
    return list(dict.fromkeys(out))


def privacy_gate(a, src: Path, units):
    """文件级只查密级标志；个人信息只查要发给模型的段落（作者、单位、通讯邮箱不发，不用拦）。"""
    zp.require(a, [src], mode="marks")
    hits = []
    for u in units:
        for f in zp.detect(u.para.text):
            if f.tier == "sure":
                hits.append((u, f))
    if not hits:
        return
    if a.privacy_ok:
        print(f"用户已确认可以发给模型：要润色的段落里有 {len(hits)} 处个人信息，照常处理。")
        return
    print(f"⚠ 要润色的段落里有 {len(hits)} 处个人信息或密钥，润色时会发给模型。例如：")
    for u, f in hits[:5]:
        print(f"  {u.where}：{f.kind} {zp.mask(f.value, f.kind)}")
    print("建议先在 Word 里删掉或换成占位写法再运行；如果用户确认可以发给模型，原命令加 --privacy-ok 重新运行。"
          "还没有开始润色，也没有扣费。")
    print("AI 助手：先把上面的类别和数量告诉用户，用户明确同意之前不要加 --privacy-ok。")
    sys.stdout.flush()
    sys.exit(zp.BLOCKED)


def prepare(a):
    src = Path(a.docx).expanduser().resolve()
    paper = rd.read_paper(src)
    units = paper.units
    terms = read_terms(a.terms) if getattr(a, "terms", None) else []
    texts = [u.para.flat for u in units]
    auto = sorted(pc.auto_terms(texts))
    spelling = a.spelling if a.spelling != "auto" else cs.detect_style(texts)
    batches = make_batches(units)
    return src, paper, units, terms, auto, spelling, batches


def print_scope(paper, units, spelling, a):
    kinds = Counter(u.kind for u in units)
    sk = Counter(s.reason.split("（")[0] for s in paper.skipped if s.reason != "标题")
    print(f"「{paper.path.name}」要润色 {len(units)} 段，约 {paper.words:,} 词"
          + (f"（含摘要 {kinds['abstract']} 段、图表标题 {kinds['caption']} 个）" if kinds["abstract"] or kinds["caption"] else "") + "。")
    if sk:
        print("  不润色：" + "、".join(f"{k} {v} 段" for k, v in sk.most_common()) + (f"、表格 {paper.tables} 个" if paper.tables else ""))
    print(f"  档位：{LEVELS[a.level]}；拼写：{'美式' if spelling == 'us' else '英式'}"
          + ("（按稿子里多数的）" if a.spelling == "auto" else "") + (f"；目标期刊：{a.journal}" if a.journal else ""))


def cmd_estimate(a) -> int:
    src, paper, units, terms, auto, spelling, batches = prepare(a)
    est = estimate(units, batches, a.level, MODEL)
    if a.json:
        print(json.dumps({"paragraphs": len(units), "words": paper.words, "batches": len(batches), "model": MODEL,
                          "level": a.level, "spelling": spelling, "lo": round(est["lo"], 2), "hi": round(est["hi"], 2),
                          "minutes": est["minutes"], "skipped": len(paper.skipped)}, ensure_ascii=False))
        return 0
    print_scope(paper, units, spelling, a)
    print(f"预计费用：约 ¥{est['lo']:.2f}～¥{est['hi']:.2f}（模型 {MODEL}，{est['price_src']}）；"
          f"用时约 {est['minutes'][0]}～{est['minutes'][1]} 分钟。只是估算，没有调用模型，没有扣费。")
    return 0


def cmd_run(a) -> int:
    load_fake()
    src, paper, units, terms, auto, spelling, batches = prepare(a)
    privacy_gate(a, src, units)
    est = estimate(units, batches, a.level, MODEL)
    print_scope(paper, units, spelling, a)
    print(f"预计费用：约 ¥{est['lo']:.2f}～¥{est['hi']:.2f}（从 Hopkit 余额扣；模型 {MODEL}）；"
          f"用时约 {est['minutes'][0]}～{est['minutes'][1]} 分钟。")
    if MODEL != DEFAULT_MODEL and est["price_src"] != "平台标价":
        print(f"  注意：{est['price_src']}")
    print("要润色的段落会发给模型服务处理；参考文献、表格、作者信息不发。")
    key = zy_spend.resolve_key() if FAKE is None else "fake"
    if not key:
        raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code、OpenCode 或 WorkBuddy 接入 Hopkit，"
                        "或设置环境变量 ZHIYAN_API_KEY。")
    before = zhiyan_cost.account(BASE_URL, key) if FAKE is None else None
    if FAKE is None and not zhiyan_cost.check(est["hi"], a.confirm, before):
        return 0
    if FAKE is None:
        check_model(key)

    out = Path(a.out).expanduser().resolve() if a.out else src.parent / f"润色_{src.stem}"
    out.mkdir(parents=True, exist_ok=True)
    all_terms = list(dict.fromkeys(terms + auto))
    t0 = time.time()
    print(f"开始润色（{len(batches)} 批，模型 {MODEL}" + (f"，密钥来自 {zy_spend.KEY_FROM}" if zy_spend.KEY_FROM else "") + "）：")
    runner = Runner(units, a, key, all_terms, spelling)
    results = runner.run(batches)

    texts = []
    for i, u in enumerate(units):
        r = results[i]
        texts.append(u.para.flat if r.error else r.review.text)
    unified, fixes, unify_notes = cs.unify(texts, spelling, all_terms)
    fixes_by_unit: dict[int, list] = {}
    for f in fixes:
        fixes_by_unit.setdefault(f.ui, []).append(f)
    notes = cs.check(unified, [u.kind for u in units])
    finals = {i: t for i, t in enumerate(unified)}

    stem = src.stem
    out_rev = unique(out / f"修订版_{stem}.docx")
    out_clean = unique(out / f"润色版_{stem}.docx")
    out_xlsx = unique(out / f"修改说明_{stem}.xlsx")
    out_md = unique(out / "润色报告.md")
    nrev, ncom, failed = write_docs(src, finals, out_rev, out_clean, results, notes)
    rows, asks, kinds = collect(units, results, fixes_by_unit, finals)
    for where, why in failed:
        asks.append(Ask(where, "", "", [f"写进 Word 时出错（{why}）"], "保留原文"))
    notes_all = unify_notes + [n.text for n in notes]
    write_xlsx(out_xlsx, rows, asks, notes_all)
    secs = time.time() - t0

    cost = None
    if FAKE is None:
        cost = zhiyan_cost.spent(BASE_URL, key, before, expect=runner.calls > 0)
        if cost is not None and runner.calls and cost <= 0:
            cost = None
    pin, pout = est["pin"], est["pout"]
    calc = runner.usage["in"] / 1e6 * pin + runner.usage["out"] / 1e6 * pout
    if cost is not None and cost < calc * 0.6:  # 平台记账有延迟，余额只扣了前几批
        cost = None
    if FAKE is not None:
        cost_s = "测试模式，没有调用模型"
    elif cost is not None:
        cost_s = f"¥{cost:.2f}（这个密钥的余额变化，同时间用同一密钥的其他对话也算在内）"
    elif runner.calls:
        cost_s = f"约 ¥{calc:.2f}（按用量估算，以 Hopkit 控制台的扣费记录为准）"
    else:
        cost_s = "¥0（全部用的是上次的结果，没有调用模型）"

    errors = sum(1 for r in results.values() if r.error)
    write_report(out_md, src, a, spelling, units, paper, results, rows, asks, kinds, unify_notes, notes, cost_s, secs,
                 runner, nrev, ncom, (out_rev, out_clean, out_xlsx), errors)
    if a.summary_json:
        Path(a.summary_json).write_text(json.dumps({
            "paragraphs": len(units), "words": paper.words, "changes": len(rows), "revisions": nrev, "comments": ncom,
            "to_confirm": len(asks), "failed_paragraphs": errors, "cost": cost, "cost_estimate": round(calc, 4),
            "calls": runner.calls, "cached": runner.cached, "kinds": dict(kinds), "stopped": runner.stop,
            "files": {"revised": out_rev.name, "clean": out_clean.name, "changes": out_xlsx.name, "report": out_md.name},
        }, ensure_ascii=False), encoding="utf-8")

    print(f"润色完成：{len(units)} 段，改了 {len(rows)} 处，要你确认 {len(asks)} 处；用时 {secs / 60:.1f} 分钟，费用 {cost_s}。")
    print(f"结果文件夹：{out}")
    print(f"  {out_rev.name}：修订版，在 Word / WPS「审阅」里逐条接受或拒绝")
    print(f"  {out_clean.name}：接受全部修订后的干净稿")
    print(f"  {out_xlsx.name}：每处改动的原文、改后、类型、理由")
    print(f"  {out_md.name}：要你确认的地方、全文统一了什么、AI 辅助声明的参考写法")
    print(NOTICE)
    if runner.stop:
        print(f"⚠ 中途停下了：{runner.stop}。已润色的段落不会重复扣费，处理好后原命令再运行一次，会补上剩下的 {errors} 段。")
        return 2
    if errors:
        print(f"⚠ 有 {errors} 段没有润色成功，保留了原文。原命令再运行一次会补上，已润色的段落不重复扣费。")
        return 3
    return 0


def write_report(path, src, a, spelling, units, paper, results, rows, asks, kinds, unify_notes, notes, cost_s, secs,
                 runner, nrev, ncom, files, errors):
    rev_f, clean_f, xlsx_f = files
    reverted = sum(1 for x in asks if x.action != "已改，请确认")
    L = ["# 论文润色报告", "", f"- 原文：{src.name}", f"- 时间：{datetime.now():%Y-%m-%d %H:%M}，用时 {secs / 60:.1f} 分钟",
         f"- 档位：{LEVELS[a.level]}；拼写：{'美式' if spelling == 'us' else '英式'}" + (f"；目标期刊：{a.journal}" if a.journal else ""),
         f"- 润色范围：{len(units)} 段，约 {paper.words:,} 词", f"- 模型：{MODEL}（调用 {runner.calls} 次"
         + (f"，{runner.cached} 批用了上次的结果" if runner.cached else "") + "）",
         f"- 费用：{cost_s}", f"- 改动：{len(rows)} 处（Word 修订 {nrev} 条，批注 {ncom} 条）", ""]
    L += ["## 要你确认的地方", ""]
    if asks:
        L.append(f"共 {len(asks)} 处：{reverted} 处程序退回、保留了原文，{len(asks) - reverted} 处改了但要你确认。"
                 f"修订版里都加了批注，「{xlsx_f.name}」的「要作者确认」页有完整清单。")
        L.append("")
        for k, x in enumerate(asks[:40], 1):
            L.append(f"{k}. **{x.where}**（{x.action}）：{'；'.join(x.reasons)}")
            if x.orig:
                L.append(f"   - 原文：{x.orig[:300]}")
            if x.model and x.action != "保留原文":
                L.append(f"   - 模型的改法：{x.model[:300]}")
        if len(asks) > 40:
            L.append(f"\n还有 {len(asks) - 40} 处见「{xlsx_f.name}」。")
    else:
        L.append("没有。所有改动都通过了程序核对（数字、否定词、引用、公式、术语、改动幅度）。")
    L += ["", "## 改了什么", ""]
    if kinds:
        L.append("| 类型 | 处数 |")
        L.append("|---|---|")
        for k, v in kinds.most_common():
            L.append(f"| {k} | {v} |")
    else:
        L.append("没有改动。")
    L += ["", "## 全文统一", ""]
    L += [f"- {t}" for t in unify_notes] or ["- 拼写和写法本来就统一，没有改。"]
    L += ["", "## 全文检查提示（只提示，没有改）", ""]
    L += [f"- {n.text}" for n in notes] or ["- 没有发现缩写、数字写法方面的问题。"]
    abstract = [u for u in units if u.kind == "abstract"]
    if abstract:
        w = sum(u.words for u in abstract)
        L.append(f"- 摘要约 {w} 词（润色前）。" + ("请对照目标期刊的摘要字数限制。" if a.journal else "投稿前请对照目标期刊的摘要字数限制。"))
    L += ["", "## 没有润色的部分", ""]
    sk = Counter(s.reason for s in paper.skipped)
    for k, v in sk.most_common():
        L.append(f"- {'章节标题' if k == '标题' else k}：{v} 段")
    if paper.tables:
        L.append(f"- 表格：{paper.tables} 个（表格里的文字和数据不动）")
    if paper.footnotes:
        L.append(f"- 脚注 / 尾注：{paper.footnotes} 条（编号保留，内容这一版不润色）")
    L.append("- 斜体、粗体、上下标的文字，引用、公式、超链接：原样保留，不改")
    if errors:
        L.append(f"- ⚠ {errors} 段调用失败，保留了原文；原命令再运行一次会补上")
    L += ["", "## 怎么用修订版", "",
          f"1. 打开「{rev_f.name}」，Word：「审阅」→ 用「上一处 / 下一处」逐条看，点「接受」或「拒绝」；WPS 也在「审阅」里。",
          "2. 批注是要你决定的地方（被退回的句子、语气变了的句子、全文检查提示），看完可以删掉。",
          f"3. 全部同意可以直接用「{clean_f.name}」，它就是接受全部修订后的稿子（不带批注）。",
          "4. 要排版（学位论文排版）的话，先在 Word 里接受或拒绝全部修订，再交给排版。", "",
          "## AI 辅助声明（参考写法）", "",
          "不少期刊要求在致谢、方法或投稿系统里说明用了 AI 改语言。下面是一种参考写法，具体放在哪里、怎么写，以目标期刊的要求为准：", "",
          f"> {STATEMENT}", "",
          "## 说明", "",
          "- 这个工具只改语言，不改内容：数字、引用、公式、术语、结论强弱被改了的句子都退回了原文；每句的改动幅度有上限，不能用来降重或降低 AI 检测率。",
          f"- {NOTICE}", ""]
    path.write_text("\n".join(L), encoding="utf-8")


# ---------------------------------------------------------------- 密钥和模型

def _get(path: str, key: str):
    req = urllib.request.Request(BASE_URL + path, headers={"Authorization": f"Bearer {key}", "User-Agent": zy_spend.UA})
    last = None
    for direct in (False, True):
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({})) if direct else urllib.request.build_opener()
        try:
            with opener.open(req, timeout=20) as r:
                return 200, json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            return e.code, {}
        except Exception as e:  # noqa: BLE001
            last = e
    raise RuntimeError(f"连不上 Hopkit（{type(last).__name__}），请检查网络")


def check_model(key: str):
    code, d = _get("/models", key)
    if code == 401:
        raise UserError(f"Hopkit 拒绝了这个密钥（401，密钥取自{zy_spend.KEY_FROM or '未知'}）：密钥无效，或者余额 / 令牌额度已经用完。"
                        "请到 Hopkit 控制台查看，或设置环境变量 ZHIYAN_API_KEY 指定 Hopkit 的密钥。")
    if code != 200:
        raise RuntimeError(f"检查密钥时服务返回 HTTP {code}")
    ids = {m.get("id") for m in (d.get("data") or [])}
    if MODEL not in ids:
        raise UserError(f"密钥有效，但用不了模型 {MODEL}。可以换成 --model {DEFAULT_MODEL} 或 --model {CHEAP_MODEL}，"
                        "或者到 Hopkit 控制台看这个令牌能用哪些模型")


def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()} {platform.machine()}）")
    ok = True
    for mod, pkg, use in (("docx", "python-docx", "读写 Word"), ("openpyxl", "openpyxl", "写修改说明表")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请用技能自带的方式运行，会自动安装")
    key = zy_spend.resolve_key()
    if not key:
        ok = False
        print("  ✗ 没有找到 Hopkit 密钥。请先让 Codex、Claude Code、OpenCode 或 WorkBuddy 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
    else:
        print(f"  ✓ 找到 Hopkit 密钥（来自 {zy_spend.KEY_FROM}）")
        try:
            check_model(key)
            print(f"  ✓ 密钥有效，可以用模型 {MODEL}")
            info = zhiyan_cost.account(BASE_URL, key)
            if info is not None:
                print(f"  ✓ {'这个密钥剩余额度' if info['scope'] == 'key' else '账户余额'}约 ¥{info['balance']:.2f}")
        except UserError as e:
            ok = False
            print(f"  ✗ {e}")
        except RuntimeError as e:
            print(f"  ⚠ {e}，润色时再看")
    print("检查只查询，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


def main(argv=None) -> int:
    global MODEL
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="paper_polish.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查环境、密钥和余额")
    for name, hp in (("estimate", "只报字数和预计费用"), ("run", "润色论文 Word")):
        t = sub.add_parser(name, help=hp)
        t.add_argument("docx", help="论文 Word（.docx）")
        t.add_argument("--level", choices=list(LEVELS), default="standard", help="light 轻改 / standard 标准（默认）/ deep 深改")
        t.add_argument("--spelling", choices=["auto", "us", "uk"], default="auto", help="美式 us / 英式 uk，默认按稿子里多数的")
        t.add_argument("--journal", default="", help="目标期刊（可不填）")
        t.add_argument("--terms", help="术语表：每行一个不能改的词（文本或 CSV 第一列）")
        t.add_argument("--model", help=f"模型，默认 {DEFAULT_MODEL}；便宜一些用 {CHEAP_MODEL}")
        if name == "estimate":
            t.add_argument("--json", action="store_true", help="输出 JSON")
        else:
            t.add_argument("--confirm", action="store_true", help="费用超过 ¥10 或余额可能不够时，用户同意后加上")
            t.add_argument("--out", help="结果文件夹，默认在 Word 旁边新建「润色_论文名」")
            t.add_argument("--summary-json", help=argparse.SUPPRESS)
            zp.add_args(t, full=True)
    a = ap.parse_args(argv)
    if getattr(a, "model", None):
        MODEL = a.model
    try:
        return {"doctor": cmd_doctor, "estimate": cmd_estimate, "run": cmd_run}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 Word 里打开着，关掉后再试一次。", file=sys.stderr)
        return 2
    except RuntimeError as err:
        print(f"出错了：{err}。过一会儿原命令再运行一次，已润色的段落不会重复扣费。", file=sys.stderr)
        return 3


if __name__ == "__main__":
    sys.exit(main())
