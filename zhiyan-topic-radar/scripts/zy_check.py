"""自媒体技能共用的稿件核对：平台字数、用语、数字出处、照抄。

源文件在 _shared/zy_check.py，打包时复制进 scripts/ 里已有同名文件的技能。依赖同目录的 zy_media.py 和 quote_check.py。
"""
from __future__ import annotations

import re
from pathlib import Path

import quote_check as qc
import zy_media as zm

SRC_DIR = "素材"
ORAL = "本人口述.md"

PLATFORMS = {
    "小红书": {"title": (4, 20), "body": (50, 1000)},
    "公众号": {"title": (8, 64), "body": (300, 20000)},
    "知乎": {"title": (4, 60), "body": (200, 20000)},
    "口播": {"title": (2, 30), "body": (100, 3000)},
    "通用": {"title": (2, 64), "body": (100, 20000)},
}
# 超出上限平台直接发不出去的，记 ✗；其余只提醒
HARD_TITLE = {"小红书", "公众号"}
HARD_BODY = {"小红书"}
ALIASES = {"xhs": "小红书", "红书": "小红书", "wechat": "公众号", "微信": "公众号", "公号": "公众号",
           "zhihu": "知乎", "视频号": "口播", "抖音": "口播", "短视频": "口播", "口播稿": "口播"}
SELF_AI = re.compile(r"作为(一个|一名)?\s*(AI|人工智能|语言模型|大模型)|我是(一个)?\s*(AI|人工智能|语言模型)")
PH = re.compile(r"【待填写[^】]*】")


def norm_platform(p: str | None) -> str:
    p = (p or "通用").strip()
    p = ALIASES.get(p.lower(), ALIASES.get(p, p))
    if p not in PLATFORMS:
        raise zm.UserError(f"平台「{p}」不认识，可以写：{'、'.join(PLATFORMS)}")
    return p


def length_items(platform: str, title: str, body_chars: int) -> list[tuple[str, str, str]]:
    lim, out = PLATFORMS[platform], []
    if title and "待填写" not in title:
        tl = zm.char_count(title)
        lo, hi = lim["title"]
        if not lo <= tl <= hi:
            out.append(("✗" if tl > hi and platform in HARD_TITLE else "⚠", "标题", f"{tl} 字，{platform}要求 {lo}–{hi} 字"))
    lo, hi = lim["body"]
    if body_chars and not lo <= body_chars <= hi:
        out.append(("✗" if body_chars > hi and platform in HARD_BODY else "⚠", "正文", f"{body_chars} 字，{platform}建议 {lo}–{hi} 字"))
    return out


def wording_items(text: str, style_md: str) -> list[tuple[str, str, str]]:
    out = []
    m = SELF_AI.search(text)
    if m:
        out.append(("✗", "用语", f"出现了「{m.group(0)}」，要以本人的口吻写"))
    for r, hit in zm.find_phrases(text, zm.PROMISE):
        out.append(("✗", "承诺", f"「{hit}」（{r.label}）：{r.fix}"))
    for r, hit in zm.find_phrases(text, zm.ABSOLUTE):
        out.append(("⚠", "绝对化用语", f"「{hit}」：{r.fix}"))
    for r, hit in zm.find_phrases(text, zm.AI_TONE, skip=zm.style_own_phrases(style_md)):
        out.append(("⚠", "AI 腔", f"「{hit}」：{r.fix}"))
    for w in zm.style_banned(style_md):
        if w in text:
            out.append(("⚠", "禁用表达", f"「{w}」是 style.md 里本人不用的说法"))
    return out


def source_units(pack: Path, pd: Path | None, extra: list[tuple[str, str]] = ()) -> list[tuple[str, str]]:
    """数字可以引用的地方：内容包的素材和 brief、档案、旧文，以及调用方给的（如主稿 draft.md）。"""
    units = list(extra)
    src = pack / SRC_DIR
    for f in sorted(src.glob("*.md")) if src.is_dir() else []:
        units.append((f"素材 {f.name}", f.read_text(encoding="utf-8")))
    if pd:
        for name in ("profile.md", "voice.md"):
            if (pd / name).exists():
                units.append((f"档案 {name}", (pd / name).read_text(encoding="utf-8")))
        old = pd / "旧文"
        for f in sorted(old.glob("[0-9][0-9]-*.md")) if old.is_dir() else []:
            units.append((f"旧文 {f.name[:2]}", f.read_text(encoding="utf-8")))
    if (pack / "brief.md").exists():
        units.append(("brief.md", (pack / "brief.md").read_text(encoding="utf-8")))
    return units


def number_check(text: str, units: list[tuple[str, str]]) -> tuple[list, list]:
    """返回 (找到的 [(数字, 位置)], 找不到的 [数字])。只认原样或四舍五入一致，不认百分数换算。"""
    idx = qc.NumberIndex(units)
    ok, bad = [], []
    for s, pct in qc.numbers_in(PH.sub("", text)):
        st, locs = idx.find(s, pct)
        shown = s + ("%" if pct else "")
        if st in ("一致", "四舍五入一致"):
            ok.append((shown, locs))
        elif shown not in bad:
            bad.append(shown)
    return ok, bad


def long_copies(body: str, units: list[tuple[str, str]], n: int = 30) -> list[tuple[str, str]]:
    """正文里和素材（本人口述除外）连续 n 字以上一字不差的段落。"""
    src = {lbl: zm.canon(t) for lbl, t in units if lbl.startswith(SRC_DIR) and not lbl.endswith(ORAL)}
    if not src:
        return []
    hits, seen = [], set()
    for para in zm.paragraphs(body):
        c = zm.canon(para)
        i = 0
        while i + n <= len(c):
            lbl = next((l_ for l_, s in src.items() if c[i:i + n] in s), None)
            if not lbl:
                i += 4
                continue
            j = i + n
            while j < len(c) and c[i:j + 1] in src[lbl]:
                j += 1
            if (lbl, c[i:i + 12]) not in seen:
                seen.add((lbl, c[i:i + 12]))
                hits.append((lbl, para[:40]))
            i = j
    return hits


def profile_limits(pd: Path | None) -> list[str]:
    """profile.md 里「内容方向 → 不写」「合规边界 → 不能公开」的内容。"""
    if not pd or not (pd / "profile.md").exists():
        return []
    prof = zm.sections(zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8")))
    no = []
    for sec, key in (("内容方向", "不写"), ("合规边界", "不能公开")):
        no += zm.label_items(zm.find_section(prof, sec), key)
    return list(dict.fromkeys(no))
