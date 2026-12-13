"""论文视频分镜的核对：出处标注、数字、夸大用语、结构。"""
from __future__ import annotations

import re
from pathlib import Path

import quote_check as qc
import sv_story as ss
import zy_check as ck
from pv_cards import CARDS

# 稿子里出现、原文里没有就不能说的词：{稿子里的写法: 原文里算「有」的写法}
HYPE = {
    "首次": ["first", "首次", "首个", "首例", "第一次"], "第一次": ["first", "首次", "第一次"], "首个": ["first", "首个", "首次"],
    "突破": ["breakthrough", "突破"], "颠覆": ["disrupt", "revolution", "颠覆"], "革命性": ["revolution", "革命"],
    "治愈": ["cure", "治愈"], "根治": ["cure", "根治"], "彻底解决": ["completely solv", "fully solv", "彻底"],
    "攻克": ["overcom", "攻克"], "里程碑": ["milestone", "里程碑"], "史无前例": ["unprecedented", "史无前例"],
    "唯一": ["only", "唯一"], "证明了": ["prove", "demonstrat", "证明"], "100%": ["100%", "100 %"],
    "first": ["first", "首次"], "breakthrough": ["breakthrough", "突破"], "revolutionary": ["revolution", "革命"],
    "unprecedented": ["unprecedented", "史无前例"], "groundbreaking": ["groundbreaking", "breakthrough"],
    "game-changer": ["game-chang", "game chang"], "game changer": ["game-chang", "game chang"],
    "cure": ["cure", "治愈"], "cures": ["cure", "治愈"], "miracle": ["miracle"], "proves": ["prove", "证明"],
    "proven": ["prove", "证明"], "solves": ["solve", "解决"],
}
LATIN_TERM = re.compile(r"\b(?=[A-Za-z0-9-]*[A-Z])(?=[A-Za-z0-9-]*[A-Za-z])[A-Za-z][A-Za-z0-9-]{1,14}\b")
REF = re.compile(r"^(?:P(\d+)|[图表](S?\d+)[a-zA-Z]?|(?:Fig|Table)\.?(S?\d+)[a-zA-Z]?)$", re.I)


def _hype_items(text: str, paper: str) -> list[tuple[str, str, str]]:
    out, low, plow = [], text.lower(), paper.lower()
    for w, alts in HYPE.items():
        hit = re.search(rf"\b{re.escape(w)}\b", low) if w.isascii() and w[0].isalpha() else (w in text)
        if not hit:
            continue
        if any(a.lower() in plow for a in alts):
            out.append(("⚠", "用语", f"「{w}」原文有类似说法，确认是原文的意思、说的是同一件事"))
        else:
            out.append(("✗", "用语", f"「{w}」原文里没有这个意思，不要替作者拔高；改成原文的说法"))
    return out


def ref_key(r: str) -> str | None:
    m = REF.match(r.replace(" ", ""))
    if not m:
        return None
    if m[1]:
        return f"P{int(m[1])}"
    return ("表" if r.lower().startswith(("表", "table")) else "图") + (m[2] or m[3]).upper()


def check(pack: Path, scenes: list[dict], data: dict, max_chars: int | None, row: int,
          figures_used_from_paper: bool) -> list[tuple[str, str, str]]:
    items = ss.basic_items(pack, scenes, max_chars, row=row, cards=CARDS)
    refs = {r["标签"]: r for r in data["段落"]}
    units = [(r["标签"], r["文本"]) for r in data["段落"]]
    units += [(f"第{u.get('页') or '?'}页", u["文本"]) for u in data["原文"]]
    idx = qc.NumberIndex(units)
    paper = "\n".join(t for _, t in units)
    plow = paper.lower()
    shown_all, untagged = [], 0
    for sc in scenes:
        where = f"画面 {sc['no']}"
        img = ss.split_image(sc["image"])[0]
        for ln in sc["lines"]:
            body, tags = ss.strip_src(ln)
            show = ss.split_say(body)[0]
            shown_all.append(show)
            keys = []
            for t in tags:
                if t in ("信息", "无"):
                    continue
                k = ref_key(t)
                if not k or k not in refs:
                    items.append(("✗", where, f"「{show[:14]}」标的 [{t}] 在 paper/段落.md 里没有"))
                else:
                    keys.append(k)
            if not tags and img not in CARDS:
                untagged += 1
            cited = " ".join(refs[k]["文本"] for k in keys)
            for s, pct in qc.numbers_in(ck.PH.sub("", show)):
                st, locs = idx.find(s, pct)
                shown = s + ("%" if pct else "")
                if st not in ("一致", "四舍五入一致"):
                    items.append(("✗", where, f"数字 {shown} 在论文里找不到，照原文改"))
                elif keys and not set(locs) & set(keys):
                    items.append(("⚠", where, f"数字 {shown} 在 {'、'.join(locs[:3])}，不在标注的 [{'、'.join(keys)}]，"
                                              "确认引用的段落对不对"))
            # 句首只是首字母大写的普通词（Existing、But、Post-mortem）不算术语
            lead = {m[1] for m in re.finditer(r"(?:^|[.!?:;]\s+)([A-Z][a-z]+(?:-[a-z]+)*)\b", show)}
            for term in set(LATIN_TERM.findall(show)) - lead:
                if keys and term.lower() not in cited.lower() and term.lower() in plow:
                    items.append(("⚠", where, f"「{term}」不在标注的 [{'、'.join(keys)}] 里，确认出处"))
                elif term.lower() not in plow and len(term) >= 3 and term.isupper():
                    items.append(("⚠", where, f"缩写「{term}」论文里没有，确认写法"))
    if untagged:
        items.append(("⚠", "出处", f"{untagged} 句没标出处：句末加 [P12] 或 [图2]，方便本人逐句对照原文"))
    text = "\n".join(shown_all)
    items += _hype_items(text, paper)
    for lvl, kind, msg in ck.wording_items(text, ""):
        if kind != "AI 腔":
            items.append((lvl, kind, msg))
    imgs = [ss.split_image(sc["image"])[0] for sc in scenes]
    if figures_used_from_paper and "片尾" not in imgs:
        items.append(("✗", "结构", "缺少「## 画面 N：片尾」：片尾卡写明论文出处和 DOI，用了论文的图一定要有"))
    if "片头" not in imgs:
        items.append(("⚠", "结构", "没有「片头」卡：建议画面 1 或 2 用片头，显示题目、作者、期刊"))
    sec = sum(ss.est_seconds(ss.split_say(ln)[1]) for sc in scenes for ln in sc["lines"])
    if sec > 180:
        items.append(("⚠", "时长", f"念出来约 {sec / 60:.1f} 分钟，超过 3 分钟看完的人会明显变少，建议删到 1–2 分钟"))
    return items
