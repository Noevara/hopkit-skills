"""series：Codex 排好的连载提纲（连载/提纲.json）的检查和 提纲.md；pick：给连载的某一篇建内容包。本机，不花钱。"""
from __future__ import annotations

import json
import re
import shutil
from pathlib import Path

import quote_check as qc
import sm_common as cm
import zy_check as ck
import zy_media as zm

MIN_N, MAX_N = 4, 6
EXAMPLE = {
    "连载名": "辞职读博这几年",
    "讲给": "想换赛道、又怕重新开始的人",
    "观点": "V1",
    "篇目": [
        {"篇": 1, "标题": "做了 6 年公务员，我决定辞职读博", "情节": ["S0012", "S0030"],
         "转折": "领导一句话让我下了决心", "转折原句": "（从情节原文里逐字复制的那一句）", "观点": "V1",
         "结尾": "下一篇讲：辞职前犹豫的那 3 年"},
    ],
}


def outline_path(ws: Path) -> Path:
    return cm.mine_dir(ws) / cm.SERIES_DIR / cm.OUTLINE


def load(ws: Path, file: str | None = None) -> tuple[Path, dict]:
    p = Path(file).expanduser() if file else outline_path(ws)
    if file and not p.is_absolute() and not p.exists():
        p = cm.mine_dir(ws) / cm.SERIES_DIR / file
    if not p.exists():
        raise zm.UserError(f"还没有连载提纲：{p}。按 SKILL.md 的格式写好再 check（series --example 看样子）")
    try:
        d = json.loads(zm.read_text_file(p))
    except ValueError as e:
        raise zm.UserError(f"{p.name} 不是合法的 JSON（{e}）：多半是少了逗号或用了中文引号") from None
    if not isinstance(d, dict) or not isinstance(d.get("篇目"), list):
        raise zm.UserError(f"{p.name} 格式不对：要有「连载名」和「篇目」列表（series --example 看样子）")
    return p, d


def check(ws: Path, d: dict) -> list[tuple[str, str, str]]:
    items = {it["id"]: it for it in cm.corpus(ws)}
    gs = cm.grades(ws)
    mk = cm.marks(ws)
    nviews = len(cm.core_views(ws))
    out: list[tuple[str, str, str]] = []
    add = lambda lv, w, m: out.append((lv, w, m))  # noqa: E731
    if not str(d.get("连载名") or "").strip():
        add("✗", "连载", "没写连载名")
    eps = [e for e in d["篇目"] if isinstance(e, dict)]
    if not MIN_N <= len(eps) <= MAX_N:
        add("✗", "连载", f"{len(eps)} 篇：小连载排 {MIN_N}–{MAX_N} 篇")
    sv = str(d.get("观点") or "").strip().upper()
    if not sv:
        add("⚠", "连载", "没写这个连载围着哪条核心观点（V1、V2……）")
    elif not re.fullmatch(r"V\d+", sv) or int(sv[1:]) > nviews:
        add("✗", "连载", f"观点「{sv}」不在档案的核心观点里（共 {nviews} 条）")
    used: dict[str, int] = {}
    turns = []
    for i, ep in enumerate(eps, 1):
        w = f"第 {i} 篇"
        if ep.get("篇") not in (None, i, str(i)):
            add("⚠", w, f"「篇」写的是 {ep.get('篇')}，按顺序应该是 {i}（pick 按顺序算）")
        if not str(ep.get("标题") or "").strip():
            add("✗", w, "没写标题")
        ids = ep.get("情节") or []
        ids = [ids] if isinstance(ids, str) else ids
        ids = [str(x).strip().upper() for x in ids if str(x).strip()]
        if not ids:
            add("✗", w, "没写用哪几篇情节（情节库编号，如 S0012）")
        texts = []
        for x in ids:
            if x not in items:
                add("✗", w, f"{x} 在情节库里没有")
                continue
            g = cm.effective(gs[x], mk) if x in gs else ""
            if g == cm.DROP:
                add("✗", w, f"{x} 本人标了「不用」")
            elif g == "C":
                add("⚠", w, f"{x} 是 C（观点方法类），连载里的事最好来自 A、B")
            elif not g:
                add("⚠", w, f"{x} 还没定级")
            if x in used:
                add("✗", w, f"{x} 第 {used[x]} 篇已经用过：一件事只讲一次，换一篇或者合并两篇")
            used.setdefault(x, i)
            if x in gs and gs[x].get("caution"):
                add("⚠", w, f"{x} 涉及「{'、'.join(gs[x]['caution'])}」：公开前和本人确认")
            try:
                texts.append((x, cm.text_of(ws, items[x])))
            except zm.UserError as e:
                add("✗", w, str(e))
        turn = str(ep.get("转折") or "").strip()
        if not turn:
            add("✗", w, "没写这一篇的转折：每篇只讲一个转折")
        elif re.search(r"[；;]|。.+。|以及|另一个转折|第二个转折", turn):
            add("✗", w, f"转折「{turn}」像是写了两个：每篇只讲一个，另一个挪到下一篇")
        elif zm.char_count(turn) > 40:
            add("⚠", w, f"转折 {zm.char_count(turn)} 字：一句话说清，40 字以内")
        else:
            for j, t in turns:
                if zm.canon(t) == zm.canon(turn):
                    add("✗", w, f"转折和第 {j} 篇一样")
            turns.append((i, turn))
        src = str(ep.get("转折原句") or "").strip()
        if not src:
            add("⚠", w, "没写转折原句：从情节原文里逐字复制写了这个转折的那句，写稿时照它写")
        elif texts:
            m = qc.Source(texts, unit="篇").locate(src)
            if m.status not in (qc.EXACT, qc.NEAR):
                add("✗", w, f"转折原句在 {'、'.join(x for x, _ in texts)} 里找不到：{m.note or m.status}；要逐字复制")
        ev = str(ep.get("观点") or "").strip().upper()
        if ev and (not re.fullmatch(r"V\d+", ev) or int(ev[1:]) > nviews):
            add("✗", w, f"观点「{ev}」不在档案的核心观点里")
    if re.fullmatch(r"V\d+", sv) and int(sv[1:]) <= nviews:
        hit = sum(1 for ep in eps if any(gs.get(str(x).upper(), {}).get("view") == sv
                                         for x in ([ep.get("情节")] if isinstance(ep.get("情节"), str) else ep.get("情节") or [])))
        if hit * 2 < len(eps):
            add("⚠", "连载", f"{len(eps)} 篇里只有 {hit} 篇的情节定级时归在 {sv} 下：交给本人时照实说，"
                           f"请本人看这几件事是不是真的在讲这条观点")
    dates = []
    for i, ep in enumerate(eps, 1):
        ds = [items[x].get("date") for x in (ep.get("情节") or []) if isinstance(x, str) and x.upper() in items]
        ds = [x for x in ds if x]
        dates.append(min(ds) if ds else "")
    known = [x for x in dates if x]
    if len(known) >= 3 and known != sorted(known) and sum(a > b for a, b in zip(known, known[1:])) > 1:
        add("⚠", "连载", "篇目的时间顺序前后跳：按经历的先后排读者更好跟；故意倒叙的忽略这条")
    return out


def to_md(ws: Path, d: dict) -> str:
    items = {it["id"]: it for it in cm.corpus(ws)}
    views = cm.core_views(ws)
    vt = lambda v: next((f"{v} {views[int(v[1:]) - 1]}" for _ in [0] if re.fullmatch(r"V\d+", v or "") and int(v[1:]) <= len(views)), v or "")  # noqa: E731
    lines = [f"# {d.get('连载名', '')}", "", f"- 讲给：{d.get('讲给', '') or '【待填写】'}",
             f"- 围着的观点：{vt(str(d.get('观点') or '').upper()) or '【待填写】'}", f"- 共 {len(d['篇目'])} 篇", ""]
    for i, ep in enumerate(d["篇目"], 1):
        lines += [f"## 第 {i} 篇 {ep.get('标题', '')}", "", f"- 转折：{ep.get('转折', '')}"]
        if ep.get("转折原句"):
            lines.append(f"- 转折原句：「{ep['转折原句']}」")
        for x in ep.get("情节") or []:
            it = items.get(str(x).upper())
            lines.append(f"- 情节 {x}：{it['title']}（{it.get('date') or '日期不详'}）" if it else f"- 情节 {x}：（情节库里没有）")
        if ep.get("观点"):
            lines.append(f"- 观点：{vt(str(ep['观点']).upper())}")
        if ep.get("结尾"):
            lines.append(f"- 结尾：{ep['结尾']}")
        lines.append("")
    lines.append("每篇用 pick 建内容包，再用「按我的风格写稿」写。")
    return "\n".join(lines) + "\n"


def print_items(rep) -> None:
    for lv, w, m in rep:
        print(f"  {lv} {w}：{m}")


def run_check(ws: Path, file: str | None, example: bool) -> int:
    if example:
        print(json.dumps(EXAMPLE, ensure_ascii=False, indent=2))
        print(f"写好存成 {outline_path(ws)}，再运行 series（不带 --example）检查。")
        return 0
    p, d = load(ws, file)
    rep = check(ws, d)
    bad = sum(lv == "✗" for lv, _, _ in rep)
    warn = sum(lv == "⚠" for lv, _, _ in rep)
    print(f"连载提纲：{p}（{d.get('连载名', '')}，{len(d['篇目'])} 篇）")
    print_items(rep)
    if not bad:
        mdp = p.with_suffix(".md")
        mdp.write_text(to_md(ws, d), encoding="utf-8")
        print(f"提纲：{mdp}（给本人看的版本）")
    print(f"结论：{'有 ' + str(bad) + ' 处必须改（✗）' if bad else '没有必须改的'}" + (f"，{warn} 处建议看看（⚠）" if warn else "") + "。")
    if not bad:
        print("下一步：本人看过提纲同意后，pick 1 给第 1 篇建内容包。")
    zm.remember_workspace(ws)
    return 1 if bad else 0


def run_pick(ws: Path, n: int, platform: str | None, again: bool, file: str | None) -> int:
    p, d = load(ws, file)
    rep = check(ws, d)
    bad = [x for x in rep if x[0] == "✗"]
    if bad:
        print_items(bad)
        raise zm.UserError("连载提纲还有必须改的（✗），先改好再建包")
    eps = d["篇目"]
    if not 1 <= n <= len(eps):
        raise zm.UserError(f"连载只有 {len(eps)} 篇，没有第 {n} 篇")
    ep = eps[n - 1]
    name = str(d.get("连载名") or "连载").strip()
    tag = f"连载「{name}」第 {n} 篇"
    lib = ws / zm.LIBRARY_DIR
    if lib.is_dir() and not again:
        for b in lib.glob("*/brief.md"):
            if tag in b.read_text(encoding="utf-8", errors="replace"):
                raise zm.UserError(f"第 {n} 篇已经建过内容包：{b.parent}。确实要再建一个加 --again")
    plat = ck.norm_platform(platform or d.get("平台") or "公众号")
    items = {it["id"]: it for it in cm.corpus(ws)}
    gs = cm.grades(ws)
    views = cm.core_views(ws)
    lib.mkdir(exist_ok=True)
    pack = zm.unique(lib / f"{cm.now().date().isoformat()}-{zm.safe_name(str(ep.get('标题') or name), 20)}")
    (pack / ck.SRC_DIR).mkdir(parents=True)
    mats = []
    for k, x in enumerate([str(i).upper() for i in ep.get("情节") or []], 1):
        it = items[x]
        dst = pack / ck.SRC_DIR / f"{k:02d}-情节-{it['file']}"
        shutil.copy2(cm.mine_dir(ws) / cm.TEXT_DIR / it["file"], dst)
        r = gs.get(x) or {}
        extra = f"；要补：{r['missing']}" if r.get("missing") else ""
        mats.append(f"{ck.SRC_DIR}/{dst.name}（{x} 本人的原文：经历照这里写，细节不要加{extra}）")
    v = str(ep.get("观点") or d.get("观点") or "").upper()
    vtext = views[int(v[1:]) - 1] if re.fullmatch(r"V\d+", v) and int(v[1:]) <= len(views) else ""
    prev = eps[n - 2] if n > 1 else None
    nxt = eps[n] if n < len(eps) else None
    brief = [f"# {ep.get('标题', '')}", "", f"- 平台：{plat}",
             f"- 目标读者：{d.get('讲给') or '【待填写】'}",
             f"- 想讲清楚的一件事：{('【待填写：一句话，围着「' + vtext + '」】') if vtext else '【待填写：一句话】'}",
             "- 角度和结构：【待填写：和本人商量后写】", "",
             "## 选题来源", "",
             f"- {tag}（共 {len(eps)} 篇）",
             f"- 这一篇的转折（只讲这一个）：{ep.get('转折', '')}"]
    if ep.get("转折原句"):
        brief.append(f"- 转折原句：「{ep['转折原句']}」")
    if vtext:
        brief.append(f"- 围着的观点：{vtext}")
    if prev:
        brief.append(f"- 上一篇：{prev.get('标题', '')}（转折：{prev.get('转折', '')}）")
    if nxt:
        brief.append(f"- 下一篇：{nxt.get('标题', '')}（结尾可以预告）")
    if ep.get("结尾"):
        brief.append(f"- 结尾：{ep['结尾']}")
    cautions = sorted({c for x in ep.get("情节") or [] for c in (gs.get(str(x).upper()) or {}).get("caution", [])})
    if cautions:
        brief.append(f"- 慎用：原文涉及「{'、'.join(cautions)}」，写不写、怎么写和本人确认")
    brief += ["", "## 素材", ""] + [f"- {m}" for m in mats]
    (pack / "brief.md").write_text("\n".join(brief) + "\n", encoding="utf-8")
    lim = ck.PLATFORMS[plat]
    (pack / "draft.md").write_text(
        f"# 【待填写：标题，{lim['title'][0]}–{lim['title'][1]} 字】\n\n【待填写：正文】\n\n"
        "## 写作依据\n\n- 【待填写：每条经历、数字写在哪里有依据，如「领导那句话：素材 01」「补的细节：本人口述」】\n",
        encoding="utf-8")
    zm.remember_workspace(ws)
    print(f"内容包：{pack}")
    print(f"{tag}：{ep.get('标题', '')}（平台：{plat}）")
    for m in mats:
        print(f"  {m}")
    print("下一步：按 zhiyan-style-writer 往下走（内容包已建好，跳过它的 new）：读档案和 brief.md，"
          "原文没写的细节先问本人，补的话原话记进 素材/本人口述.md，再写。")
    return 0
