"""基金申请书格式检查：对照当年申请书模板和申请指南，检查提纲、填写说明残留、篇幅、匿名、引用与图表编号、
技术路线图位置；核算预算明细并生成带公式的预算表和预算说明框架。

  doctor
  check  <初稿.docx> [--template 模板.docx] [--guidelines 指南.txt] [--anonymous] [--private 词 ...]
         [--budget 预算明细.xlsx|csv] [--total 申请金额] [--no-pages] [--out 目录]
  budget <预算明细.xlsx|csv> [--guidelines 指南.txt] [--total 申请金额] [--out 目录]

只读取用户材料，不修改原文件；规则一律来自用户提供的当年模板和指南，不写申请书正文。
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

import budget as B  # noqa: E402
import outline as O  # noqa: E402
import pages as PG  # noqa: E402
from docread import read_docx  # noqa: E402
from docxlib import UserError  # noqa: E402
from guidelines import length_limits, read_guidelines, resolve_scope, sentences  # noqa: E402
from privacy import scan_text, split_words  # noqa: E402
from textcheck import (CAP_FIG, CAP_TAB, FIG_RES, REF_HEAD, TAB_RES, citation_stats, compress,  # noqa: E402
                       count_words, item_stats, snippet, split_references)

REPORT = "申请书检查清单.md"
BUDGET_REPORT = "预算检查结果.md"
OK, FAIL, WARN, MANUAL = "✓", "✗", "⚠", "需人工确认"
CATS = ["匿名", "提纲", "篇幅", "填写说明", "引用", "图表", "技术路线图", "预算", "其他"]


class Report:
    def __init__(self):
        self.items: list[tuple[str, str, str]] = []  # (级别, 类别, 说明)
        self.detail: list[str] = []

    def add(self, sev: str, cat: str, text: str):
        if (sev, cat, text) not in self.items:
            self.items.append((sev, cat, text))

    def count(self, sev: str) -> int:
        return sum(1 for s, _, _ in self.items if s == sev)

    def section(self, title: str, lines: list[str]):
        self.n_sec = getattr(self, "n_sec", 0) + 1
        num = "一二三四五六七八九十"[self.n_sec - 1] if self.n_sec <= 10 else str(self.n_sec)
        self.detail += ["", f"### {num}、{title}", ""] + lines

    def summary(self) -> list[str]:
        out = []
        order = {c: k for k, c in enumerate(CATS)}
        for sev, title in ((FAIL, "✗ 必须改"), (WARN, "⚠ 建议改"), (MANUAL, "需人工确认")):
            got = sorted([x for x in self.items if x[0] == sev], key=lambda x: order.get(x[1], 99))
            out += ["", f"## {title}（{len(got)} 项）", ""]
            if not got:
                out.append("无。")
            for k, (_, cat, text) in enumerate(got, 1):
                out.append(f"- [ ] 【{cat}】{text}" if sev == MANUAL else f"{k}. 【{cat}】{text}")
        return out


def cell(s: str) -> str:
    return str(s).replace("|", "／").replace("\n", " ")


# ---------------------------------------------------------------- 结构：提纲在初稿里的位置

def build_sections(d: dict, cmp: dict | None) -> list[dict]:
    """[{i: 标题段号, level, title, core}]，按段号排序。"""
    secs = []
    if cmp:
        for r in cmp["rows"]:
            if r["para"] is not None:
                secs.append({"i": r["para"]["i"], "level": r["head"]["level"], "title": r["para"]["flat"],
                             "core": r["head"]["core"]})
    else:
        kinds: list[str] = []
        for p in O.draft_headings(d):
            kind, _ = O.prefix_of(p["flat"])
            if kind and kind not in kinds:
                kinds.append(kind)
            lvl = p["level"] or (kinds.index(kind) + 1 if kind else 1)
            secs.append({"i": p["i"], "level": lvl, "title": p["flat"], "core": O.core_of(p["flat"])})
    secs.sort(key=lambda s: s["i"])
    n = len(d["paras"])
    for k, s in enumerate(secs):
        s["end"] = next((t["i"] for t in secs[k + 1:] if t["level"] <= s["level"]), n + 1)
    return secs


def where_of(i: int, secs: list[dict]) -> str:
    cur = None
    for s in secs:
        if s["i"] <= i:
            cur = s
    return snippet(cur["title"], 18) if cur else "—"


def find_refs(d: dict, secs: list[dict]) -> tuple[int | None, int | None, list[str]]:
    """参考文献标题段号、列表结束段号（不含）、条目。"""
    paras = d["paras"]
    head = next((p for p in paras if REF_HEAD.match(O.core_of(p["flat"]) or "")), None)
    if head is None:
        return None, None, []
    sec_starts = {s["i"] for s in secs}
    texts, end = [], len(paras) + 1
    for p in paras[head["i"]:]:
        if p["i"] in sec_starts or (O._is_heading(p) and not re.match(r"^\s*\[?\d+[\].、)]", p["flat"])):
            end = p["i"]
            break
        texts.append(p["text"])
    return head["i"], end, split_references(texts)


# ---------------------------------------------------------------- 各项检查

def check_outline(R: Report, d: dict, tpl: dict | None, cmp: dict | None, secs: list[dict]):
    if not tpl:
        heads = O.draft_headings(d)
        lines = ["未提供当年申请书模板，下面只列出初稿里识别到的标题，供你对照当年模板逐条核对。", "",
                 "| 段 | 识别到的标题 |", "|---|---|"]
        lines += [f"| {p['i']} | {cell(snippet(p['flat'], 50))} |" for p in heads[:40]] or ["| — | 没有识别到标题 |"]
        R.section("提纲对照", lines)
        R.add(MANUAL, "提纲", "未提供当年申请书模板：提纲标题有没有缺、有没有被改、顺序对不对，请对照当年模板核对"
                             "（从申报系统或官网下载当年模板，交给 Codex 再查一次）")
        return
    strict = tpl["keep_hint"]
    lines = [f"模板里读出固定提纲标题 {len(tpl['heads'])} 个。"
             + (f"模板原文写明：「{snippet(strict, 60)}」，所以改名、改括号文字、调顺序都按「必须改」处理。" if strict else ""), "",
             "| # | 模板提纲标题 | 初稿 | 状态 |", "|---|---|---|---|"]
    rows = cmp["rows"]
    for k, r in enumerate(rows):
        h, p = r["head"], r["para"]
        st = []
        if r["status"] == "missing":
            prev = next((rows[j]["head"]["text"] for j in range(k - 1, -1, -1) if rows[j]["para"] is not None), None)
            st.append(f"{FAIL} 缺失")
            R.add(FAIL, "提纲", f"缺少提纲标题「{h['text']}」" + (f"（应在「{snippet(prev, 24)}」之后）" if prev else "")
                  + "，按模板原文补上，并在下面写对应内容")
        else:
            sev = FAIL if strict else WARN
            if r["status"] == "renamed":
                st.append(f"{sev} 被改名")
                R.add(sev, "提纲", f"第 {p['i']} 段标题「{snippet(p['flat'], 30)}」与模板「{h['text']}」不一致，建议恢复模板原文")
            if r.get("paren_changed"):
                st.append(f"{sev} 括号文字不同")
                R.add(sev, "提纲", f"第 {p['i']} 段标题括号里的文字和模板不同：模板「{h['text']}」，初稿「{snippet(p['flat'], 40)}」")
            if r.get("prefix_changed"):
                st.append(f"{WARN} 编号不同")
                R.add(WARN, "提纲", f"第 {p['i']} 段标题的编号和模板不同：模板「{snippet(h['text'], 20)}」，初稿「{snippet(p['flat'], 20)}」")
            if r["out_of_order"]:
                st.append(f"{sev} 顺序与模板不同")
                R.add(sev, "提纲", f"提纲「{snippet(h['text'], 24)}」（第 {p['i']} 段）的位置和模板顺序不同，按模板顺序调整")
            if not st:
                st.append(OK)
        got = f"第 {p['i']} 段「{cell(snippet(p['flat'], 30))}」" if p else "未找到"
        lines.append(f"| {k + 1} | {cell(snippet(h['text'], 40))} | {got} | {'；'.join(st)} |")
    R.section("提纲对照", lines)


def check_instructions(R: Report, d: dict, tpl: dict | None, secs: list[dict]):
    lines = []
    left = O.leftover_instructions(tpl, d)
    sev = FAIL if (tpl and tpl["delete_hint"]) else WARN
    if tpl:
        nb = sum(1 for x in tpl["instr"] if x["blue"])
        lines.append(f"模板里识别到填写说明 {len(tpl['instr'])} 处（其中蓝色 {nb} 处）。"
                     + (f"模板原文写明：「{snippet(tpl['delete_hint'], 60)}」。" if tpl["delete_hint"]
                        else "模板没有写明是否要删除说明文字，一般在提交前删除，以当年要求为准。"))
    skip = set()
    rows = []
    for h in left:
        p = h["para"]
        skip.add(p["i"])
        rows.append([str(p["i"]), where_of(p["i"], secs), "模板填写说明", snippet(h["text"], 40), sev])
        R.add(sev, "填写说明", f"第 {p['i']} 段（{where_of(p['i'], secs)}）还留着模板的填写说明「{snippet(h['text'], 30)}」，删掉")
    for h in O.placeholders(d, skip):
        p = h["para"]
        skip.add(p["i"])
        rows.append([str(p["i"]), where_of(p["i"], secs), "占位 / 提示文字", h["text"], FAIL])
        R.add(FAIL, "填写说明", f"第 {p['i']} 段（{where_of(p['i'], secs)}）有占位或提示文字「{snippet(h['text'], 24)}」，换成实际内容或删掉")
    heading_paras = {s["i"] for s in secs}
    for h in O.blue_text(d, skip, heading_paras):
        p = h["para"]
        rows.append([str(p["i"]), where_of(p["i"], secs), "蓝色文字", snippet(h["text"], 40), WARN])
        R.add(WARN, "填写说明", f"第 {p['i']} 段（{where_of(p['i'], secs)}）有蓝色文字「{snippet(h['text'], 24)}」，"
                            "可能是没删的填写说明；是自己的内容就改成黑色")
    if rows:
        lines += ["", "| 段 | 所在提纲 | 类型 | 内容 | 状态 |", "|---|---|---|---|---|"]
        lines += ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
    else:
        lines += ["", f"{OK} 没有发现残留的填写说明、占位文字或蓝色文字。"]
    if not tpl:
        lines += ["", "> 未提供模板，只按蓝色文字和「请在此填写」「XXX」这类常见写法查找；模板里的说明原文没有逐条对照。"]
    R.section("填写说明残留", lines)


def _count(paras: list[dict]) -> tuple[int, int]:
    zh = en = pu = 0
    for p in paras:
        a, b, c = count_words(p["text"])
        zh, en, pu = zh + a, en + b, pu + c
    return zh + en + pu, zh + en


def check_length(R: Report, d: dict, tpl: dict | None, g: dict | None, secs: list[dict], ref_rng, page_info):
    paras = d["paras"]
    lims = []
    if g:
        lims += g["lengths"]
    if tpl:
        for h in tpl["heads"]:
            for lim in length_limits(h["text"], "模板"):
                lim["head"] = h  # 写在标题括号里的限制，针对的就是这一部分
                lims.append(lim)
        for ins in tpl["instr"]:
            near = None
            for h in tpl["heads"]:
                if h["i"] < ins["i"]:
                    near = h
            for lim in length_limits(ins["text"], "模板"):
                lim["near"] = near
                lims.append(lim)
    else:
        # 没有模板时，初稿标题里保留的「（不超过 N 字）」一般是从模板抄来的，也拿来对照
        for s in secs:
            for lim in length_limits(s["title"], "初稿标题"):
                lim["head"] = {"core": s["core"], "text": s["title"]}
                lims.append(lim)
    heads = (tpl["heads"] if tpl else [{"core": s["core"], "text": s["title"]} for s in secs])
    # 去重
    uniq, seen = [], {}
    for lim in lims:
        scope, h = resolve_scope(lim, heads)
        if scope in ("unknown", "whole") and lim.get("near") is not None and not re.search(r"全文|正文|全部|申请书|活页", lim["pre"]):
            scope, h = "head", lim["near"]
        key = (scope, h["core"] if h else None, lim["unit"], lim["op"], lim["n"])
        if key in seen:
            if lim["source"] not in seen[key]["source"]:
                seen[key]["source"] += "、" + lim["source"]
            continue
        lim = {**lim, "scope": scope, "h": h}
        seen[key] = lim
        uniq.append(lim)

    sec_by_core = {s["core"]: s for s in secs}
    full_cnt, full_np = _count(paras)
    lo, hi = ref_rng
    body = [p for p in paras if not (lo is not None and lo <= p["i"] < hi)]
    body_cnt, body_np = _count(body)
    pages, pdf_path, pnote = page_info

    def judge(actual: int, lim: dict, alt: int | None = None, alt_label: str = "不含标点") -> str:
        n, unit = lim["n"], lim["unit"]
        soft = lim["soft"]
        if lim["op"] == "max":
            if actual > n:
                if alt is not None and alt <= n:
                    return f"{WARN} 超出 {actual - n:,} {unit}（按{alt_label}计未超出）"
                return f"{WARN if soft else FAIL} 超出 {actual - n:,} {unit}"
            return OK
        if lim["op"] == "min":
            return f"{WARN if soft else FAIL} 少 {n - actual:,} {unit}" if actual < n else OK
        return OK if abs(actual - n) <= 0.2 * n else f"{WARN} 与「约 {n:,} {unit}」相差较多"

    rows = []
    for lim in uniq:
        req = {"max": "≤", "min": "≥", "about": "约"}[lim["op"]] + f" {lim['n']:,} {lim['unit']}" + ("（建议）" if lim["soft"] else "")
        src = f"{lim['source']}：{snippet(lim['sentence'], 36)}"
        scope = lim["scope"]
        if lim["unit"] == "页":
            if scope != "whole":
                rows.append(["—", req, src, "分部分页数没法自动统计", MANUAL])
                R.add(MANUAL, "篇幅", f"「{snippet(lim['sentence'], 40)}」：分部分的页数请在 Word 里看")
                continue
            if pages is None:
                rows.append(["全文页数", req, src, pnote, MANUAL])
                R.add(MANUAL, "篇幅", f"页数限制 {req}：{pnote}，请在 Word / WPS 里看总页数")
                continue
            st = judge(pages, lim)
            rows.append(["全文页数", req, src, f"{pages} 页（LibreOffice 排版）", st])
            if st != OK:
                R.add(st[0], "篇幅", f"全文 {pages} 页，{src.split('：')[0]}要求 {req}；LibreOffice 和 Word 分页可能差 1 页左右，以 Word 为准")
            continue
        if scope == "head":
            h = lim["h"]
            s = sec_by_core.get(h["core"])
            name = snippet(h["text"], 20)
            if s is None:
                rows.append([name, req, src, "初稿里没找到这一部分", MANUAL])
                R.add(MANUAL, "篇幅", f"「{name}」有字数要求 {req}，但初稿里没找到这一部分，补上后再查")
                continue
            part = [p for p in paras if s["i"] < p["i"] < s["end"]]
            cnt, np_ = _count(part)
            st = judge(cnt, lim, np_)
            rows.append([name, req, src, f"{cnt:,} 字（不含标点 {np_:,}）", st])
            if st != OK:
                R.add(st[0], "篇幅", f"「{name}」（第 {s['i'] + 1}–{s['end'] - 1} 段）{cnt:,} 字，要求 {req}，{st[2:]}")
        elif scope == "whole":
            no_ref = lo is not None and re.search(r"(?:不含|不包含|不包括|不计)[^，,。；;）)]{0,8}参考文献", lim["sentence"])
            if no_ref:
                st = judge(body_cnt, lim, body_np)
                rows.append(["全文（不含参考文献）", req, src, f"{body_cnt:,} 字（不含标点 {body_np:,}；含参考文献 {full_cnt:,}）", st])
                if st != OK:
                    R.add(st[0], "篇幅", f"不含参考文献 {body_cnt:,} 字，要求 {req}，{st[2:]}")
                continue
            st = judge(full_cnt, lim, body_cnt, "不含参考文献") if lo is not None else judge(full_cnt, lim, full_np)
            rows.append(["全文", req, src, f"{full_cnt:,} 字（不含参考文献 {body_cnt:,}；不含标点 {full_np:,}）", st])
            if st != OK:
                R.add(st[0], "篇幅", f"全文 {full_cnt:,} 字，要求 {req}，{st[2:]}"
                      + ("；指南规定不含参考文献时请看「不含参考文献」的字数" if lo is not None else ""))
        elif scope == "abstract":
            ab = next((p for p in paras if O.core_of(p["flat"]) in ("摘要", "中文摘要", "项目摘要")), None)
            if ab is None:
                rows.append(["摘要", req, src, "没找到摘要", MANUAL])
                R.add(MANUAL, "篇幅", f"摘要字数要求 {req}：初稿里没找到「摘要」标题，摘要通常在申报系统里单独填写，请在那里核对")
                continue
            s = next((x for x in secs if x["i"] == ab["i"]), None)
            end = s["end"] if s else ab["i"] + 2
            cnt, np_ = _count([p for p in paras if ab["i"] < p["i"] < end])
            st = judge(cnt, lim, np_)
            rows.append(["摘要", req, src, f"{cnt:,} 字", st])
            if st != OK:
                R.add(st[0], "篇幅", f"摘要 {cnt:,} 字，要求 {req}，{st[2:]}")
        else:
            rows.append(["—", req, src, "没判断出针对哪一部分", MANUAL])
            R.add(MANUAL, "篇幅", f"「{snippet(lim['sentence'], 50)}」：没判断出这条字数限制针对哪一部分，请自己核对")

    lines = []
    if not uniq:
        lines.append("模板和指南里没有提取到字数、页数限制。" if (g or tpl) else "未提供当年模板 / 指南，没有字数、页数限制可以对照。")
        R.add(MANUAL, "篇幅", "没有提取到字数、页数限制" + ("" if (g or tpl) else "（未提供当年指南）")
              + "：请对照当年《指南》和模板核对篇幅要求")
    elif not g:
        lines.append("未提供当年指南，下表只有模板 / 初稿标题里写明的限制；全文字数、页数、摘要等要求请对照当年《指南》。")
        R.add(MANUAL, "篇幅", "未提供当年指南：全文字数、页数、摘要字数等限制没有核对，请对照当年《指南》")
    lines += ["", "| 范围 | 要求 | 来源 | 实际 | 状态 |", "|---|---|---|---|---|"]
    lines += ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
    lines.append(f"| 全文（参考） | — | — | {full_cnt:,} 字；不含参考文献 {body_cnt:,} 字；"
                 f"{(str(pages) + ' 页') if pages is not None else '页数' + MANUAL} | — |")
    if secs:
        lines += ["", "各部分字数（供参考）：", "", "| 段 | 部分 | 字数 |", "|---|---|---|"]
        for s in secs:
            cnt, _ = _count([p for p in paras if s["i"] < p["i"] < s["end"]])
            lines.append(f"| {s['i']} | {'　' * (s['level'] - 1)}{cell(snippet(s['title'], 30))} | {cnt:,} |")
    lines += ["", "> 字数按 Word「字数统计」的算法估算：中文字和中文标点各计 1，英文单词和数字串各计 1；每部分从标题下一段算到下一个"
              "同级标题之前，含表格里的文字。不同基金对是否计标点、参考文献、图表文字的规定不同，以当年《指南》为准。"]
    if pages is not None:
        lines.append(f"> 页数由 LibreOffice 转 PDF 统计（{pdf_path.name if pdf_path else '未保存'}），"
                     "本机缺少申请书用的字体时分页会和 Word 不同，接近上限时请在 Word / WPS 里核对。")
    elif not any(l["unit"] == "页" for l in uniq):
        lines.append(f"> 页数：{pnote}。")
    R.section("篇幅", lines)


def check_anonymous(R: Report, d: dict, secs: list[dict], anon: bool, anon_src: str, words: list[str], g: dict | None):
    if not anon and not words:
        if g and g["anon"]:
            R.add(MANUAL, "匿名", f"指南提到匿名要求（原文：{snippet(g['anon'][0], 60)}）。如果这份材料需要匿名（如活页），"
                                 "告诉 Codex 这份要匿名，并提供姓名、单位，再查一次")
        return
    lines = [f"匿名要求：{anon_src}。" if anon else "这份材料没有设为匿名，只查你指定的姓名、单位等敏感词。"]
    if words:
        lines.append(f"指定的敏感词：{'、'.join(words)}。")
    elif anon:
        lines.append("没有指定姓名、单位、项目编号，下面只能查间接透露身份的写法。")
        R.add(MANUAL, "匿名", "没有指定敏感词：请把姓名、单位、合作者、项目编号等告诉 Codex 再查一次（程序认不出具体人名和单位）")
    rows = []
    hard = {"指定词", "手机号", "座机", "邮箱", "身份证号", "学号/工号", "疑似项目编号", "自述前期成果"}

    def sev_of(kind):
        if not anon:
            return WARN
        return FAIL if kind in hard else WARN

    for p in d["paras"]:
        for h in scan_text(p["text"], words, identity=anon):
            if not anon and h["kind"] != "指定词":
                continue
            sev = sev_of(h["kind"])
            loc = f"第 {p['i']} 段" + ("（表格内）" if p["in_table"] else "")
            rows.append([loc, where_of(p["i"], secs), h["kind"], h["text"], h["context"], h["advice"], sev])
            R.add(sev, "匿名", f"{loc}（{where_of(p['i'], secs)}）{h['kind']}「{h['text']}」：{h['context']} → {h['advice']}")
    for label, t in d["hf"]:
        for h in scan_text(t, words, identity=anon):
            if not anon and h["kind"] != "指定词":
                continue
            sev = sev_of(h["kind"])
            rows.append([label, "—", h["kind"], h["text"], h["context"], h["advice"], sev])
            R.add(sev, "匿名", f"{label}里有{h['kind']}「{h['text']}」→ {h['advice']}")
    if anon:
        low = [w.lower() for w in words]
        for k, v in d["props"].items():
            if not v or v.lower() in ("python-docx",):
                continue
            hit = any(w in v.lower() for w in low)
            sev = FAIL if hit else WARN
            rows.append(["文件属性", "—", f"文件属性「{k}」", v, "—", "清空文件属性里的个人信息", sev])
            R.add(sev, "匿名", f"文件属性「{k}」是「{v}」：Word 里「文件 → 信息 → 检查问题 → 检查文档」，删除文档属性和个人信息；"
                             "WPS 在文档属性里清空作者、单位")
    if d["comments"]:
        authors = sorted({a for a, _ in d["comments"] if a}) or ["（未署名）"]
        sev = FAIL if anon else WARN
        rows.append(["批注", "—", "批注", f"{len(d['comments'])} 条", "作者：" + "、".join(authors), "删除全部批注", sev])
        R.add(sev, "匿名" if anon else "其他", f"文档里有 {len(d['comments'])} 条批注（作者：{'、'.join(authors)}），提交前删除全部批注")
    if d["revisions"]:
        sev = FAIL if anon else WARN
        rows.append(["修订记录", "—", "修订", "、".join(d["revisions"]), "—", "接受或拒绝全部修订", sev])
        R.add(sev, "匿名" if anon else "其他", f"文档里有修订记录（修订人：{'、'.join(d['revisions'])}），「审阅 → 接受所有修订」后再提交")
    if rows:
        lines += ["", "| 位置 | 所在提纲 | 类型 | 命中 | 上下文 | 怎么改 | 状态 |", "|---|---|---|---|---|---|---|"]
        lines += ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
    else:
        lines += ["", f"{OK} 没有发现。"]
    if anon:
        lines += ["", "> 查找范围：正文、表格、页眉页脚、文件属性、批注和修订。间接写法按「本人 / 笔者 / 申请人曾主持 / 我们团队前期发表 / 我校」"
                  "等常见说法查找，会有漏查，提交前请自己通读一遍。参考文献里列自己的成果也可能暴露身份，能否列出按当年《指南》。"]
        if g and g["anon"]:
            lines.append("> 指南原文：" + "；".join(snippet(s, 80) for s in g["anon"][:3]))
    R.section("匿名检查", lines)


def check_citations(R: Report, d: dict, secs: list[dict], ref_head, ref_rng, refs):
    lo, hi = ref_rng
    scan = [(p["i"], p["cite_text"]) for p in d["paras"] if not (lo is not None and lo <= p["i"] < hi)]
    lines = []
    if ref_head is None:
        any_cite = any(re.search(r"\[\d{1,3}(?:[-–,，、]\d{1,3})*\]", t) for _, t in scan)
        if any_cite:
            R.add(WARN, "引用", "正文里有 [n] 形式的引用，但没找到「参考文献」标题和列表")
            lines.append(f"{WARN} 正文里有 [n] 引用，但没找到「参考文献」部分。")
        else:
            R.add(MANUAL, "引用", "没找到「参考文献」部分；模板要求列参考文献时请补上")
            lines.append("没找到「参考文献」部分。")
        R.section("正文引用与参考文献", lines)
        return
    c = citation_stats(scan, refs)
    lines.append(f"参考文献从第 {ref_head} 段开始，识别到 {len(refs)} 条。")
    if not refs:
        R.add(WARN, "引用", "「参考文献」标题下面是空的")
    elif not c["numbered"]:
        R.add(MANUAL, "引用", "参考文献不是 [1]、1. 这样的编号格式（可能是作者-年份制或脚注），正文引用和列表是否对应请人工核对")
        lines.append("参考文献不是编号格式，正文引用和列表的对应需要人工核对。")
    elif not c["order"]:
        R.add(MANUAL, "引用", "正文里没识别到 [n] 形式的引用，正文引用和参考文献是否对应请人工核对")
        lines.append("正文里没识别到 [n] 形式的引用。")
    else:
        rows = [["正文引用", f"{len(c['order'])} 个不同编号（列表 {c['n_listed']} 条）", OK]]
        if c["out_of_range"]:
            locs = "、".join(f"[{n}]（第 {c['where'][n]} 段）" for n in c["out_of_range"][:8])
            rows.append(["正文引用了但列表里没有", "[" + compress(c["out_of_range"]) + "]", f"{FAIL} 列表里没有"])
            R.add(FAIL, "引用", f"正文引用了 {locs}，参考文献列表里没有这些编号，补上条目或改正引用")
        else:
            rows.append(["正文引用了但列表里没有", "无", OK])
        if c["uncited"]:
            rows.append(["列表里有但正文没引用", "[" + compress(c["uncited"]) + "]", f"{WARN} 建议删除或补引"])
            R.add(WARN, "引用", f"参考文献 [{compress(c['uncited'])}] 在正文里没有被引用，删掉或在正文相应位置补上引用")
        else:
            rows.append(["列表里有但正文没引用", "无", OK])
        if c["dup"]:
            rows.append(["列表编号重复", "[" + compress(c["dup"]) + "]", f"{FAIL} 重复"])
            R.add(FAIL, "引用", f"参考文献列表里编号 [{compress(c['dup'])}] 重复出现，重新编号")
        if c["gaps"]:
            rows.append(["列表编号跳号", "缺 [" + compress(c["gaps"]) + "]", f"{WARN} 不连续"])
            R.add(WARN, "引用", f"参考文献列表编号不连续，缺 [{compress(c['gaps'])}]")
        seq = ", ".join(map(str, c["order"][:12])) + ("…" if len(c["order"]) > 12 else "")
        rows.append(["首次引用顺序", seq, OK if c["in_order"] else f"{WARN} 顺序不一致"])
        if not c["in_order"]:
            R.add(WARN, "引用", f"参考文献首次引用顺序为 {seq}；顺序编码制要求按 1、2、3… 首次引用，以模板 / 指南要求的著录方式为准")
        lines += ["", "| 项目 | 结果 | 状态 |", "|---|---|---|"] + ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
        lines += ["", "> 识别 [1]、[2,3]、[4–6] 和上标数字引用。参考文献是否真实、著录是否规范可用 zhiyan-ref-check 核验。"]
    R.section("正文引用与参考文献", lines)


def check_figures(R: Report, d: dict, secs: list[dict], ref_rng):
    lo, hi = ref_rng
    texts = [(p["i"], p["flat"]) for p in d["paras"] if not (lo is not None and lo <= p["i"] < hi)]
    lines, rows = [], []
    for name, rx, cap in (("图", FIG_RES, CAP_FIG), ("表", TAB_RES, CAP_TAB)):
        st = item_stats(texts, rx, cap)
        if not st["max"]:
            rows.append([name, "没有编号", OK])
            continue
        rows.append([name, f"编号到 {st['max']}（{name}题 {len(st['caps'])} 个）", OK])
        if st["missing"]:
            rows.append([f"{name}编号连续性", f"缺{name} " + "、".join(map(str, st["missing"])), f"{WARN} 不连续"])
            R.add(WARN, "图表", f"{name}编号不连续，没有{name} {'、'.join(map(str, st['missing']))}，检查是不是漏了或编错号")
        if st["order"] and st["order"] != sorted(st["order"]):
            seq = ", ".join(map(str, st["order"][:8]))
            rows.append([f"{name}首次提到的顺序", seq, f"{WARN} 顺序不一致"])
            R.add(WARN, "图表", f"正文首次提到{name}的顺序是 {seq}，一般按 1、2、3… 的顺序编号")
        if st["no_caption"]:
            rows.append([f"正文提到但没有{name}题", "、".join(map(str, st["no_caption"])), f"{WARN} 缺{name}题"])
            R.add(WARN, "图表", f"正文提到了{name} {'、'.join(map(str, st['no_caption']))}，但没找到对应的{name}题（如「{name}{st['no_caption'][0]} ……」）")
        if st["uncited_caption"]:
            rows.append([f"有{name}题但正文没提到", "、".join(map(str, st["uncited_caption"])), f"{WARN} 正文没提到"])
            R.add(WARN, "图表", f"{name} {'、'.join(map(str, st['uncited_caption']))} 有{name}题，但正文里没有提到，建议在正文相应位置写「见{name}{st['uncited_caption'][0]}」")
    lines += ["| 项目 | 结果 | 状态 |", "|---|---|---|"] + ["| " + " | ".join(cell(x) for x in r) + " |" for r in rows]
    lines += ["", f"> 初稿里嵌入的图片 {d['images']} 处、Word 表格 {d['tables']} 个。按「图 1」「表 2」「Figure 3」这类写法识别，「图 1-1」这类按章编号的只取第一个数字。"]
    R.section("图表编号", lines)


def check_roadmap(R: Report, d: dict, tpl: dict | None, secs: list[dict]):
    paras = d["paras"]
    mention = [p for p in paras if "技术路线" in p["flat"] or "研究路线" in p["flat"]]
    tpl_need = None
    if tpl:
        tpl_need = next((h for h in tpl["heads"] if "技术路线" in h["text"] or "研究路线" in h["text"]), None)
        if tpl_need is None and re.search(r"技术路线|研究路线", tpl["full"]):
            tpl_need = {"text": "（模板说明里提到技术路线）"}
    pics = [p["i"] for p in paras if p["drawing"]]
    near = None
    for p in mention:
        near = next((i for i in pics if p["i"] - 3 <= i <= p["i"] + 8), None)
        if near:
            break
    hint = "可以用「技术路线图」技能（zhiyan-roadmap）根据你的研究方案画图，导出 PNG / SVG 后插入"
    if near:
        line = f"{OK} 第 {near} 段有图片，紧挨着提到技术路线的段落。"
    elif mention:
        p = mention[0]
        line = f"{WARN} 第 {p['i']} 段（{where_of(p['i'], secs)}）提到技术路线，但附近没找到图片。"
        R.add(WARN, "技术路线图", f"第 {p['i']} 段（{where_of(p['i'], secs)}）提到技术路线，但附近没有图片；{hint}")
    elif tpl_need:
        line = f"{WARN} 模板里有「{snippet(tpl_need['text'], 30)}」，初稿没找到技术路线的内容或图。"
        R.add(WARN, "技术路线图", f"模板要求写技术路线（「{snippet(tpl_need['text'], 30)}」），初稿没找到；{hint}")
    else:
        line = "初稿里没有提到技术路线。"
        R.add(MANUAL, "技术路线图", f"初稿没有技术路线图；当年模板或指南要求时，{hint}")
    R.section("技术路线图", [line, "", f"> 只检查有没有位置和图片，不评价路线图内容。{hint}。"])


def check_misc(R: Report, g: dict | None):
    lines = []
    if g and g["format_sents"]:
        lines += ["指南里的版式要求（程序没有检查字体、字号、行距，请对照）：", ""]
        lines += [f"- {snippet(s, 100)}" for s in g["format_sents"][:8]]
        R.add(MANUAL, "其他", "指南里有字体、字号、行距等版式要求，程序没有检查，请对照清单末尾列出的原文自己核对")
    R.add(MANUAL, "其他", "申报系统里的其他内容（基本信息、简历、承诺、附件等）以申报系统为准，本清单只检查这份 Word 文件")
    if lines:
        R.section("指南里的其他要求（原文）", lines)


# ---------------------------------------------------------------- 命令

def _out_dir(arg, src: Path, prefix: str) -> Path:
    out = Path(arg).expanduser().resolve() if arg else src.parent / f"{prefix}_{src.stem}"
    out.mkdir(parents=True, exist_ok=True)
    return out


def _write(dest: Path, text: str):
    try:
        dest.write_text(text, encoding="utf-8")
    except PermissionError as e:
        raise UserError(f"没法写入 {dest}，请关闭正在打开它的程序后重试") from e


def _budget(R: Report, path: Path, total, g: dict | None, out: Path) -> dict:
    b = B.parse(path)
    a = B.analyze(b, total, g["text"] if g else None)
    for sev, text in B.findings(a):
        R.add(sev, "预算", text)
    xlsx, docx_ = out / "预算表.xlsx", out / "预算说明.docx"
    try:
        B.write_xlsx(a, xlsx)
        B.write_docx(a, docx_)
    except PermissionError as e:
        raise UserError("没法写入预算表 / 预算说明，请关闭正在打开它们的 Excel / Word 后重试") from e
    lines = B.markdown(a) + ["", f"已生成：`{xlsx.name}`（金额、小计、合计都是公式，红色行是算错的，黄色是缺测算依据）、"
                                 f"`{docx_.name}`（预算说明框架，「{B.TODO}」「{B.CHECK}」处需要你补写和核对）。"]
    R.section("预算核算", lines)
    return a


def _header(kind: str, name: str, basis: list[str], missing: list[str]) -> list[str]:
    L = [f"# {kind}", "", f"文件：{name}  "] + [f"{b}  " for b in basis] + [f"检查时间：{time.strftime('%Y-%m-%d %H:%M')}"]
    if missing:
        L += ["", f"> **未提供当年{' / '.join(missing)}，以下仅为通用检查，请以当年《指南》为准。**"]
    return L


def cmd_check(args) -> int:
    src = Path(args.draft).expanduser().resolve()
    if not src.is_file():
        raise UserError(f"找不到申请书文件：{src}")
    zp.require(args, [src], mode="marks")
    d = read_docx(src, "申请书初稿")
    if not d["paras"]:
        raise UserError(f"{src.name} 里没有读到文字")
    tpl = None
    if args.template:
        tp = Path(args.template).expanduser().resolve()
        if not tp.is_file():
            raise UserError(f"找不到模板文件：{tp}")
        if tp == src:
            raise UserError("模板和初稿是同一个文件，请分别指定")
        tpl = O.read_template(read_docx(tp, "模板"))
        tpl["name"] = tp.name
        if not tpl["heads"]:
            raise UserError(f"模板 {tp.name} 里没有识别出提纲标题。请确认用的是当年官方申请书模板（.docx）")
    g = read_guidelines(Path(args.guidelines).expanduser().resolve()) if args.guidelines else None
    words = split_words(args.private)
    head_text = " ".join(p["flat"] for p in d["paras"][:3])
    if args.anonymous:
        anon, anon_src = True, "按你的要求做匿名检查"
    elif "活页" in src.stem or "活页" in head_text:
        anon, anon_src = True, "文件名或标题里有「活页」，自动做匿名检查（不需要匿名时告诉 Codex）"
    else:
        anon, anon_src = False, ""
    if args.not_anonymous:
        anon = False

    out = _out_dir(args.out, src, "基金申请书检查")
    R = Report()
    cmp = O.compare(tpl, d) if tpl else None
    secs = build_sections(d, cmp)
    ref_head, ref_end, refs = find_refs(d, secs)
    ref_rng = (ref_head, ref_end) if ref_head is not None else (None, None)

    page_info = (None, None, "这次没有统计页数") if args.no_pages else \
        PG.convert(src, out / "版式预览.pdf")

    check_anonymous(R, d, secs, anon, anon_src, words, g)
    check_outline(R, d, tpl, cmp, secs)
    check_length(R, d, tpl, g, secs, ref_rng, page_info)
    check_instructions(R, d, tpl, secs)
    check_citations(R, d, secs, ref_head, ref_rng, refs)
    check_figures(R, d, secs, ref_rng)
    check_roadmap(R, d, tpl, secs)
    a = None
    if args.budget:
        bp = Path(args.budget).expanduser().resolve()
        if not bp.is_file():
            raise UserError(f"找不到预算明细：{bp}")
        a = _budget(R, bp, args.total, g, out)
    else:
        R.add(MANUAL, "预算", "没有提供预算明细：需要核算预算时，把预算明细整理成 Excel / CSV，连同申请金额一起交给 Codex 再查一次")
    check_misc(R, g)
    R.add(MANUAL, "其他", "本清单只检查格式，不评价申请书内容；参考文献真实性可用 zhiyan-ref-check 核验")

    basis = []
    if tpl:
        basis.append(f"模板：{tpl['name']}（提纲标题 {len(tpl['heads'])} 个，填写说明 {len(tpl['instr'])} 处）")
    if g:
        got = [f"{'≤' if l['op'] == 'max' else ('≥' if l['op'] == 'min' else '约')} {l['n']:,} {l['unit']}" for l in g["lengths"]]
        basis.append(f"指南：{g['name']}（篇幅限制：{'、'.join(got) or '未提取到'}"
                     + ("；提到匿名要求" if g["anon"] else "") + "）")
    basis.append(f"匿名检查：{'是' if anon else '否'}" + (f"；指定敏感词 {len(words)} 个" if words else ""))
    missing = [x for x, v in (("模板", tpl), ("指南", g)) if not v]
    text = "\n".join(_header("基金申请书检查清单", src.name, basis, missing) + R.summary()
                     + ["", "---", "", "## 检查明细"] + R.detail
                     + ["", "---", "", "> 规则来自你提供的当年模板和指南；结果仅供参考，以当年《指南》和申请书模板为准。"
                                      "本清单不评价申请书内容，也不代写正文。", ""])
    dest = out / REPORT
    _write(dest, text)

    pages = page_info[0]
    full, _ = _count(d["paras"])
    miss = sum(1 for r in (cmp["rows"] if cmp else []) if r["status"] == "missing")
    print(f"已生成检查清单：{dest}")
    if page_info[1]:
        print(f"版式预览（LibreOffice 排版）：{page_info[1]}")
    if a:
        print(f"预算表：{out / '预算表.xlsx'}；预算说明框架：{out / '预算说明.docx'}")
    print(f"统计：全文 {full:,} 字｜页数 {pages if pages is not None else '需人工确认'}｜"
          + (f"提纲 {len(tpl['heads'])} 个（缺 {miss}）｜" if tpl else "")
          + f"必须改 {R.count(FAIL)} 项｜建议改 {R.count(WARN)} 项｜需人工确认 {R.count(MANUAL)} 项"
          + (f"｜未提供{' / '.join(missing)}，按通用标准检查" if missing else ""))
    return 0


def cmd_budget(args) -> int:
    src = Path(args.file).expanduser().resolve()
    if not src.is_file():
        raise UserError(f"找不到预算明细：{src}")
    g = read_guidelines(Path(args.guidelines).expanduser().resolve()) if args.guidelines else None
    out = _out_dir(args.out, src, "预算检查")
    R = Report()
    a = _budget(R, src, args.total, g, out)
    basis = [f"指南：{g['name']}" if g else "指南：未提供",
             f"申请金额：{B.fmt(args.total, a['unit'])} {a['unit'] or ''}" if args.total is not None else "申请金额：未给出"]
    text = "\n".join(_header("预算检查结果", src.name, basis, [] if g else ["指南"]) + R.summary()
                     + ["", "---", "", "## 检查明细"] + R.detail
                     + ["", "---", "", "> 科目名称、开支范围、比例限制以当年《指南》和预算表模板为准；程序不编单价、不补测算依据。", ""])
    dest = out / BUDGET_REPORT
    _write(dest, text)
    print(f"已生成：{dest}")
    print(f"预算表：{out / '预算表.xlsx'}；预算说明框架：{out / '预算说明.docx'}")
    print(f"统计：明细 {len(a['b']['items'])} 行｜科目 {len(a['order'])} 个｜核算合计 {B.fmt(a['total_calc'], a['unit'])} {a['unit'] or ''}｜"
          f"必须改 {R.count(FAIL)} 项｜建议改 {R.count(WARN)} 项｜需人工确认 {R.count(MANUAL)} 项")
    return 0


def cmd_doctor(args) -> int:
    ok = True
    print(f"✓ Python {sys.version.split()[0]}")
    for mod, name in (("docx", "python-docx"), ("openpyxl", "openpyxl"), ("lxml", "lxml")):
        try:
            __import__(mod)
            print(f"✓ {name}")
        except ImportError:
            ok = False
            print(f"✗ {name} 没有安装：请用技能命令运行（node …/zhiyan_env.mjs run --req …），会自动安装")
    so = PG.find_soffice()
    if so:
        print(f"✓ LibreOffice：{so}（用来统计页数）")
    else:
        print("⚠ LibreOffice：未找到。不影响其他检查，页数会标「需人工确认」；需要自动统计页数时安装 LibreOffice，"
              "或设置环境变量 ZHIYAN_SOFFICE 指向 soffice")
    from zy_tmp import work_tmp
    try:
        with work_tmp() as tmp:
            (tmp / "t.txt").write_text("ok", encoding="utf-8")
        print("✓ 临时目录可写")
    except OSError as e:
        ok = False
        print(f"✗ 临时目录不可写：{e}")
    print("全部正常" if ok else "有项目需要处理，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(prog="grant_format.py", description="基金申请书格式检查（对照当年模板和指南）与预算核算")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境")
    c = sub.add_parser("check", help="检查申请书初稿，生成申请书检查清单.md")
    c.add_argument("draft", help="申请书初稿（.docx）")
    c.add_argument("--template", "-t", help="当年官方申请书模板（.docx）")
    c.add_argument("--guidelines", "-g", help="当年申请指南 / 通知（复制粘贴成 .txt）")
    c.add_argument("--anonymous", action="store_true", help="这份材料需要匿名（如活页）")
    c.add_argument("--not-anonymous", action="store_true", help="文件名含「活页」但不需要匿名检查时使用")
    c.add_argument("--private", nargs="*", default=[], metavar="词", help="要查的姓名、单位、项目编号等，空格或逗号分隔")
    c.add_argument("--budget", "-b", help="预算明细（.xlsx 或 .csv），可选")
    c.add_argument("--total", type=float, help="申请金额（与预算明细的金额单位相同）")
    c.add_argument("--no-pages", action="store_true", help="不转 PDF 统计页数（更快）")
    c.add_argument("--out", "-o", help="结果目录（默认在初稿旁边建「基金申请书检查_文件名」）")
    zp.add_args(c, full=False)
    bp = sub.add_parser("budget", help="只核算预算明细，生成预算表.xlsx 和预算说明.docx")
    bp.add_argument("file", help="预算明细（.xlsx 或 .csv）")
    bp.add_argument("--guidelines", "-g", help="当年申请指南（.txt），用来核对比例、上限和科目名称")
    bp.add_argument("--total", type=float, help="申请金额（与预算明细的金额单位相同）")
    bp.add_argument("--out", "-o", help="结果目录（默认在预算明细旁边建「预算检查_文件名」）")
    args = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "check": cmd_check, "budget": cmd_budget}[args.cmd](args)
    except UserError as e:
        print(f"出错：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
