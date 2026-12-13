#!/usr/bin/env python3
"""内容流水线：看内容包走到了哪一步、下一步用哪个技能；各步都核对过后，生成发布清单（待发布包）。

选题（zhiyan-topic-bank pick / zhiyan-topic-radar / zhiyan-style-writer new）→ 定方向、写主稿（zhiyan-style-writer）
→ 各平台版本（zhiyan-multi-platform）→ 封面卡片（zhiyan-cover-card）→ 视频（zhiyan-slides-video，可选；本人出镜念的用 zhiyan-talk-script 做提词器）
→ 发布前检查（zhiyan-publish-check）→ 发布清单（本程序）。

只读写本机的内容包，不联网、不调用模型、不发布。
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_media as zm  # noqa: E402

STEPS = ("选题", "定方向", "主稿", "各平台", "封面卡片", "视频", "发布前检查", "发布清单")
SKILLS = {
    "zhiyan-ip-profile": "IP 档案（必需）",
    "zhiyan-style-writer": "风格写稿（必需）",
    "zhiyan-multi-platform": "一稿多发（必需）",
    "zhiyan-cover-card": "封面卡片（必需）",
    "zhiyan-topic-bank": "选题库（可选：攒一批选题、从里面挑一个开写）",
    "zhiyan-topic-radar": "选题雷达（可选：自己有选题的不用）",
    "zhiyan-talk-script": "口播稿与提词器（可选：本人出镜念的才用）",
    "zhiyan-slides-video": "图文转视频（可选：要发视频号、抖音的才用）",
    "zhiyan-voiceover": "配音与声音克隆（可选：想用自己的声音配视频的才用）",
    "zhiyan-publish-check": "发布前检查（建议装：发之前查个人信息、密钥、未发表成果、广告法、AI 声明，不花钱）",
}
PLATFORM_FILES = {"小红书": "xhs.md", "公众号": "wechat.md", "知乎": "zhihu.md", "口播": "talk-script.md"}
NEED_IMAGES = ("小红书", "公众号")
RELEASE = "发布清单.md"
CHECK = "check.md"
VIDEO_DIR = "video"
TODO = "【待填写"
SLACK = 2.0  # 秒；复制文件时时间戳有误差，差这么点不算「改过」


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------- 小工具

def read(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return ""


def mtime(p: Path) -> float:
    try:
        return p.stat().st_mtime
    except OSError:
        return 0.0


def newer(a: Path, b: Path) -> bool:
    """a 比 b 晚改过（两个都要存在）。"""
    return a.exists() and b.exists() and mtime(a) > mtime(b) + SLACK


def field_of(md: str, name: str) -> str:
    m = re.search(rf"^\s*[-*]\s*{re.escape(name)}[：:]\s*(.*)$", md, re.M)
    return m.group(1).strip() if m else ""


def title_of(md: str) -> str:
    for ln in zm.strip_comments(md).splitlines():
        if ln.startswith("# "):
            return ln[2:].strip()
    return ""


def verdict_of(md: str) -> str:
    m = re.search(r"结论：\*\*(.+?)\*\*", md)
    return m.group(1).strip() if m else ""


def short(s: str, n: int = 40) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def rel(pack: Path, p: Path) -> str:
    try:
        return p.relative_to(pack).as_posix()
    except ValueError:
        return str(p)


def profile_limits(ws: Path | None) -> list[str]:
    """profile.md 里「内容方向 → 不写」「合规边界 → 不能公开」的内容。"""
    if not ws:
        return []
    prof = zm.sections(zm.strip_comments(read(zm.profile_dir(ws) / "profile.md")))
    no = []
    for sec, key in (("内容方向", "不写"), ("合规边界", "不能公开")):
        no += zm.label_items(zm.find_section(prof, sec), key)
    return list(dict.fromkeys(no))


def wanted_platforms(brief: str) -> list[str]:
    raw = field_of(brief, "平台")
    return [p for p in PLATFORM_FILES if p in raw]


def split_body(md: str) -> tuple[str, str]:
    """去掉第一行标题，返回 (标题, 其余)。"""
    lines = zm.strip_comments(md).strip().splitlines()
    if lines and lines[0].startswith("# "):
        return lines[0][2:].strip(), "\n".join(lines[1:]).strip()
    return "", "\n".join(lines).strip()


def xhs_parts(md: str) -> tuple[str, str, list[str]]:
    title, body = split_body(md)
    lines = body.splitlines()
    tags: list[str] = []
    while lines and not lines[-1].strip():
        lines.pop()
    if lines and re.fullmatch(r"(\s*#[^\s#]+)+\s*", lines[-1]):
        tags = re.findall(r"#[^\s#]+", lines.pop())
    return title, "\n".join(lines).strip(), tags


# ---------------------------------------------------------------- 内容包走到哪一步

@dataclass
class Step:
    name: str
    mark: str          # ✓ 做完；✗ 没做或要改；… 等本人；⚠ 做完但上游改过；— 不需要
    text: str
    todo: str = ""     # 这一步没完成时，下一步怎么做


@dataclass
class PackState:
    pack: Path
    title: str
    steps: list[Step] = field(default_factory=list)
    platforms: dict[str, tuple[Path, str]] = field(default_factory=dict)  # 平台 → (文件, 核对结论)
    images: dict[str, list[Path]] = field(default_factory=dict)
    videos: list[Path] = field(default_factory=list)

    def next_step(self) -> Step | None:
        for s in self.steps:
            if s.mark in ("✗", "…", "⚠") and s.todo:
                return s
        return None


def cmd_of(skill: str, sub: str, pack: Path) -> str:
    alias = {"zhiyan-style-writer": "SW", "zhiyan-multi-platform": "MP", "zhiyan-cover-card": "CC",
             "zhiyan-slides-video": "SV", "zhiyan-publish-check": "PC", "zhiyan-media-pipeline": "PL"}[skill]
    return f'{alias} {sub} "{pack}"'


def analyze(pack: Path) -> PackState:
    brief_p, draft_p, dc_p = pack / "brief.md", pack / "draft.md", pack / "draft-check.md"
    pdir, idir = pack / "platforms", pack / "images"
    brief, draft = read(brief_p), read(draft_p)
    st = PackState(pack, title_of(brief) or title_of(draft) or pack.name)
    S = st.steps

    # 1 选题
    if not brief:
        S.append(Step("选题", "✗", "没有 brief.md，不像是内容包",
                      "用 zhiyan-topic-bank 从选题库 pick 一个，或 zhiyan-topic-radar 找选题后 pick，或用 zhiyan-style-writer 的 new 建内容包"))
    else:
        secs = zm.sections(zm.strip_comments(brief))
        src = zm.bullet_items(zm.find_section(secs, "选题来源"))
        ask = zm.bullet_items(zm.find_section(secs, "还要本人补的"))
        first = short(re.sub(r"https?://\S+", "", src[0]), 50) if src else ""
        text = (first if first.startswith("选题库") else "选题雷达：" + first) if src else "本人给的选题"
        if len(src) > 2 and not first.startswith("选题库"):
            text += f" 等 {len(src) - 1} 条"
        if ask:
            text += f"；还要本人补 {len(ask)} 条（见 brief.md）"
        S.append(Step("选题", "✓", text))

    # 2 定方向
    one, struct = field_of(brief, "想讲清楚的一件事"), field_of(brief, "角度和结构")
    if brief and (not one or TODO in one or not struct or TODO in struct):
        S.append(Step("定方向", "…", "brief.md 的「想讲清楚的一件事」「角度和结构」还没填",
                      "zhiyan-style-writer 第 2–3 步：读档案和素材，给本人两三个「一件事」和结构让本人挑（一次问完），定了填进 brief.md"))
    elif brief:
        S.append(Step("定方向", "✓", short(one, 50)))

    # 3 主稿
    dc = read(dc_p)
    unwritten = not draft or "【待填写：正文" in draft or "【待填写：标题" in draft
    if unwritten:
        S.append(Step("主稿", "✗", "draft.md 还没写",
                      "zhiyan-style-writer 第 4–5 步：按档案写 draft.md，再 " + cmd_of("zhiyan-style-writer", "check", pack)))
    elif not dc or newer(draft_p, dc_p):
        S.append(Step("主稿", "✗", "draft.md 改过，还没重新核对" if dc else "写了，还没核对",
                      cmd_of("zhiyan-style-writer", "check", pack) + "，有 ✗ 的改完再 check"))
    else:
        v = verdict_of(dc)
        if v.startswith("可以交给本人看了"):
            S.append(Step("主稿", "✓", f"{title_of(draft)}（核对：{v}）"))
        elif "待填写" in v:
            S.append(Step("主稿", "…", "还有【待填写】，要本人补",
                          "把 draft-check.md「待 本人补」的地方问本人，补完再 " + cmd_of("zhiyan-style-writer", "check", pack)))
        else:
            S.append(Step("主稿", "✗", f"核对：{v or '看不懂 draft-check.md 的结论'}",
                          "照 draft-check.md 改 draft.md，再 " + cmd_of("zhiyan-style-writer", "check", pack)))

    # 4 各平台
    present = [(pl, pdir / f) for pl, f in PLATFORM_FILES.items() if (pdir / f).exists()]
    want = wanted_platforms(brief)
    pc_p = pdir / "platforms-check.md"
    if not present:
        to = " --to " + " ".join(want) if want else ""
        S.append(Step("各平台", "✗", "还没做",
                      "本人看过主稿、没意见了，用 zhiyan-multi-platform：" + cmd_of("zhiyan-multi-platform", "new", pack) + to
                      + "，改写后 check（本人还要别的平台，就在 --to 后面加上）"))
    else:
        pc = read(pc_p)
        verdicts = {}
        for head, body in zm.sections(pc).items():
            m = re.match(r"(.+?)（", head)
            if m:
                verdicts[m.group(1)] = verdict_of(body)
        for pl, f in present:
            st.platforms[pl] = (f, verdicts.get(pl, ""))
        changed = [f for _, f in present if newer(f, pc_p)]
        stale = newer(draft_p, pc_p)  # 主稿在上次核对平台版本之后改过
        skel = [pl for pl, f in present if title_of(read(f)).startswith(TODO) or not title_of(read(f))]
        names = "、".join(pl for pl, _ in present)
        if skel:
            S.append(Step("各平台", "✗", f"{'、'.join(skel)} 还没改写",
                          "zhiyan-multi-platform 第 2–4 步：照主稿改写 platforms/ 里的文件，再 " + cmd_of("zhiyan-multi-platform", "check", pack)))
        elif not pc or changed:
            S.append(Step("各平台", "✗", f"{names}：改过，还没重新核对" if pc else f"{names}：写了，还没核对",
                          cmd_of("zhiyan-multi-platform", "check", pack)))
        else:
            bad = [f"{pl}（{v or '没有核对结论'}）" for pl, (_, v) in st.platforms.items() if not v.startswith("可以发")]
            ok = [pl for pl, (_, v) in st.platforms.items() if v.startswith("可以发")]
            miss = [p for p in want if p not in st.platforms]
            if bad:
                S.append(Step("各平台", "✗", "要改：" + "；".join(bad),
                              "照 platforms/platforms-check.md 改，再 " + cmd_of("zhiyan-multi-platform", "check", pack)))
            elif stale:
                S.append(Step("各平台", "⚠", "主稿在平台版本之后改过，平台版本可能是旧的",
                              "对照新的 draft.md 改 platforms/ 里对应的地方（看过不用改的也一样），再 " + cmd_of("zhiyan-multi-platform", "check", pack)))
            elif miss:
                S.append(Step("各平台", "✗", f"{'、'.join(ok)} 可以发；brief 里的 {'、'.join(miss)} 还没做",
                              cmd_of("zhiyan-multi-platform", "new", pack) + " --to " + " ".join(miss)))
            else:
                S.append(Step("各平台", "✓", "、".join(ok) + " 可以发"))

    # 5 封面卡片
    cards_p = idir / "cards.md"
    targets = [p for p in NEED_IMAGES if p in st.platforms] or [p for p in NEED_IMAGES if p in want]
    cover = [p for p in (idir / "cover.png", idir / "cover-1x1.png") if p.exists()]
    xhs = sorted(idir.glob("xhs-[0-9][0-9].png"))
    st.images = {"公众号": cover, "小红书": xhs}
    if not targets and not cards_p.exists():
        S.append(Step("封面卡片", "—", "知乎、口播可以不配图"))
    elif not cards_p.exists():
        S.append(Step("封面卡片", "✗", "还没做",
                      "用 zhiyan-cover-card：" + cmd_of("zhiyan-cover-card", "new", pack)
                      + " → 按小红书版本写 images/cards.md → " + cmd_of("zhiyan-cover-card", "render", pack) + "（要在沙箱外运行）"))
    elif TODO in zm.strip_comments(read(cards_p)):
        S.append(Step("封面卡片", "✗", "images/cards.md 还没写完",
                      "zhiyan-cover-card 第 2 步：按 platforms/xhs.md 和主稿写 cards.md，再 " + cmd_of("zhiyan-cover-card", "render", pack)))
    else:
        pngs = cover + xhs
        old = [p for p in pngs if newer(cards_p, p)]
        lack = [p for p in targets if not st.images[p]]
        xhs_md = pdir / "xhs.md"
        if not pngs or old:
            S.append(Step("封面卡片", "✗", "cards.md 改过，图是旧的" if pngs else "写好了，还没出图",
                          cmd_of("zhiyan-cover-card", "render", pack) + "（要在沙箱外运行）"))
        elif lack:
            S.append(Step("封面卡片", "✗", f"{'、'.join(lack)} 的图还没出（上次可能加了 --only）",
                          cmd_of("zhiyan-cover-card", "render", pack) + "（要在沙箱外运行）"))
        elif any(newer(src, oldest) for src in (xhs_md, draft_p) for oldest in [min(pngs, key=mtime)]):
            S.append(Step("封面卡片", "⚠", "小红书版本或主稿在出图之后改过，卡片里的字可能对不上",
                          "对照新的 xhs.md 看 images/cards.md 要不要跟着改（看过不用改的也一样），再 "
                          + cmd_of("zhiyan-cover-card", "render", pack) + "（要在沙箱外运行）"))
        else:
            parts = []
            if cover:
                parts.append(f"公众号封面 {len(cover)} 张")
            if xhs:
                parts.append(f"小红书 {len(xhs)} 张（xhs-01 是封面）")
            S.append(Step("封面卡片", "✓", "，".join(parts)))

    # 6 视频（可选）
    vdir = pack / VIDEO_DIR
    story_p = vdir / "storyboard.md"
    talk_p = pdir / "talk-script.md"
    try:
        rendered = json.loads(read(vdir / "settings.json") or "{}").get("rendered") or []
    except json.JSONDecodeError:
        rendered = []
    st.videos = [pack / f for f in rendered if (pack / f).exists()]
    if not story_p.exists():
        S.append(Step("视频", "—", "可选：口播稿配上卡片做成配音视频（视频号、抖音、小红书），用 zhiyan-slides-video"
                      + ("" if talk_p.exists() else "；要先有口播版本")
                      + "。本人自己出镜念的，用 zhiyan-talk-script 做提词器"))
    elif not st.videos:
        S.append(Step("视频", "✗", "分镜写了，还没合成",
                      "zhiyan-slides-video：" + cmd_of("zhiyan-slides-video", "check", pack) + " → tts（花钱，先报价）→ render"))
    else:
        first = min(st.videos, key=mtime)
        ups = [n for n, ps in (("分镜", [story_p]), ("卡片图", xhs), ("口播稿", [talk_p])) if any(newer(p, first) for p in ps)]
        if ups:
            S.append(Step("视频", "⚠", f"{'、'.join(ups)}在合成之后改过，视频可能是旧的",
                          "口播稿改过的先对照着改 video/storyboard.md，再 " + cmd_of("zhiyan-slides-video", "tts", pack)
                          + "（只配改过的句子）→ render"))
        else:
            S.append(Step("视频", "✓", "、".join(p.name for p in st.videos)))

    # 7 发布前检查
    chk_p = pack / CHECK
    note_p = vdir / "发布说明.md"
    texts = [draft_p, cards_p, story_p, note_p, *[f for f, _ in st.platforms.values()]]
    pc_cmd = cmd_of("zhiyan-publish-check", "check", pack)
    if not st.platforms and not draft_p.exists():
        S.append(Step("发布前检查", "—", "还没有要发的文字"))
    elif not chk_p.exists():
        S.append(Step("发布前检查", "✗", "还没查（个人信息、密钥、未发表成果、广告法、AI 声明）",
                      "用 zhiyan-publish-check：" + pc_cmd + "（不花钱）"))
    elif any(newer(p, chk_p) for p in texts):
        S.append(Step("发布前检查", "⚠", "查过以后内容改过，check.md 是旧的", "重新运行 " + pc_cmd))
    else:
        v = verdict_of(read(chk_p))
        if v.startswith("有"):
            S.append(Step("发布前检查", "✗", f"{CHECK}：{v}", "照 check.md「必须改」改对应的文件（改法先给本人看），再 " + pc_cmd))
        else:
            S.append(Step("发布前检查", "✓", f"{CHECK}：{v or '查过了'}"))

    # 8 发布清单
    rel_p = pack / RELEASE
    inputs = [brief_p, draft_p, dc_p, pc_p, cards_p, chk_p, *[f for f, _ in st.platforms.values()], *cover, *xhs, *st.videos]
    if not rel_p.exists():
        S.append(Step("发布清单", "✗", "还没生成", cmd_of("zhiyan-media-pipeline", "release", pack)))
    elif any(newer(p, rel_p) for p in inputs if p.exists()):
        S.append(Step("发布清单", "⚠", "内容改过，清单是旧的", "重新运行 " + cmd_of("zhiyan-media-pipeline", "release", pack)))
    elif any(s.mark in ("✗", "…") for s in S):
        S.append(Step("发布清单", "⚠", "前面有没做完的步骤，清单是旧的；做完再重新生成",
                      "重新运行 " + cmd_of("zhiyan-media-pipeline", "release", pack)))
    else:
        S.append(Step("发布清单", "✓", f"{RELEASE}：照着一项项发；发之前本人把「发之前本人确认」看完"))
    return st


def print_state(st: PackState) -> None:
    print(f"内容包：{st.pack}")
    print(f"选题：{st.title}")
    for i, s in enumerate(st.steps, 1):
        print(f"  {i}. {s.name}{'　' * (5 - len(s.name))} {s.mark} {s.text}")
    nxt = st.next_step()
    if nxt:
        print(f"下一步（{nxt.name}）：{nxt.todo}")
    else:
        print("都做完了：本人照 发布清单.md 自己发。程序和 Codex 都不替本人发布。")


# ---------------------------------------------------------------- 找内容包

def find_pack(arg: str | None, ws_arg: str | None) -> Path:
    if arg:
        p = Path(arg).expanduser()
        if p.exists():
            return zm.resolve_pack(str(p))
    ws = zm.find_workspace(ws_arg)
    lib = ws / zm.LIBRARY_DIR
    packs = sorted((d for d in lib.iterdir() if d.is_dir()), key=lambda d: d.name) if lib.is_dir() else []
    if not arg:
        raise zm.UserError("请给内容包文件夹")
    hits = [d for d in packs if d.name == arg] or [d for d in packs if arg in d.name]
    if len(hits) == 1:
        return hits[0]
    if not hits:
        raise zm.UserError(f"找不到内容包：{arg}（在 {lib} 里也没找到名字含它的）。不带内容包运行 status 看有哪些")
    raise zm.UserError(f"名字含「{arg}」的内容包有 {len(hits)} 个：" + "、".join(d.name for d in hits[-5:]) + "。请写全")


# ---------------------------------------------------------------- 命令

def cmd_doctor(a) -> int:
    print(f"Python {sys.version.split()[0]}")
    skills_dir = HERE.parents[1]
    miss = []
    for name, what in SKILLS.items():
        ok = (skills_dir / name / "SKILL.md").exists()
        print(f"  {'✓' if ok else ('✗' if '必需' in what else '·')} {name}：{what}" + ("" if ok or "必需" in what else "（没装）"))
        if not ok and "必需" in what:
            miss.append(name)
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError as e:
        print(f"✗ {e}")
        print("结论：先用 zhiyan-ip-profile 建 IP 档案，流水线的每一步都要读它。")
        return 1
    pd = zm.profile_dir(ws)
    have = [f for f in ("profile.md", "style.md", "visual.json") if (pd / f).exists()]
    print(f"IP 档案：{pd}（有 {'、'.join(have) or '——'}）")
    lib = ws / zm.LIBRARY_DIR
    n = sum(1 for d in lib.iterdir() if d.is_dir()) if lib.is_dir() else 0
    print(f"内容库：{lib}（{n} 个内容包）")
    if miss:
        print(f"结论：还缺 {'、'.join(miss)}。在 Hopkit 的 Skill 库里装上（部分技能需要先开通），装好后重开 Codex。")
        return 1
    if not have:
        print("结论：还没有 IP 档案。先用 zhiyan-ip-profile 建档（init），流水线的每一步都要读它。")
        return 1
    if "style.md" not in have:
        print("结论：能跑，但 IP 档案还没有 style.md（写作风格），写稿不像本人。先用 zhiyan-ip-profile 读旧文提炼风格。")
        return 0
    print("结论：可以开始。各步的命令用对应技能自己的；这里的 status 看走到哪一步。")
    return 0


def cmd_status(a) -> int:
    if a.pack:
        st = analyze(find_pack(a.pack, a.workspace))
        print_state(st)
        return 0
    ws = zm.find_workspace(a.workspace)
    lib = ws / zm.LIBRARY_DIR
    packs = sorted((d for d in lib.iterdir() if d.is_dir() and (d / "brief.md").exists()), key=lambda d: d.name,
                   reverse=True) if lib.is_dir() else []
    if not packs:
        print(f"内容库里还没有内容包：{lib}")
        print("从选题开始：选题库里有存货的用 zhiyan-topic-bank pick，想找新选题用 zhiyan-topic-radar，本人有选题就用 zhiyan-style-writer 的 new。")
        return 0
    print(f"内容库：{lib}（{len(packs)} 个，新的在前）")
    for d in packs[: a.top]:
        st = analyze(d)
        nxt = st.next_step()
        done = sum(s.mark in ("✓", "—") for s in st.steps)
        print(f"- {d.name}：{done}/{len(STEPS)} 步" + (f"，下一步：{nxt.name}（{nxt.text}）" if nxt else "，都做完了"))
    if len(packs) > a.top:
        print(f"（还有 {len(packs) - a.top} 个更早的，--top 改）")
    print("看某一个的详情：status \"内容包文件夹\"")
    return 0


def basis_from_self(draft: str) -> list[str]:
    secs = zm.sections(draft)
    items = zm.bullet_items(zm.find_section(secs, "写作依据"))
    return [i.rsplit("：", 1)[0] for i in items if "本人口述" in i]


def report_items(md: str, heading_word: str) -> list[str]:
    out = []
    for head, body in zm.sections(md).items():
        if heading_word in head:
            out += zm.bullet_items(body)
    for ln in md.splitlines():
        if ln.startswith(heading_word + "：") or ln.startswith("- " + heading_word):
            out.append(ln.split("：", 1)[1].strip() if "：" in ln else ln)
    return out


def cmd_release(a) -> int:
    pack = find_pack(a.pack, a.workspace)
    st = analyze(pack)
    by = {s.name: s for s in st.steps}
    blockers = [s for s in st.steps if s.name in ("选题", "定方向", "主稿") and s.mark != "✓"]
    ready = {pl: f for pl, (f, v) in st.platforms.items() if v.startswith("可以发")}
    if not ready and "各平台" in by and by["各平台"].mark not in ("✓",):
        blockers.append(by["各平台"])
    if blockers:
        print_state(st)
        print("结论：还不能生成发布清单，先把上面没做完的步骤做完。")
        return 2

    ws = zm.find_workspace_of_pack(pack)
    brief, draft = read(pack / "brief.md"), read(pack / "draft.md")
    dc, pc = read(pack / "draft-check.md"), read(pack / "platforms" / "platforms-check.md")
    secs = zm.sections(zm.strip_comments(brief))
    sources = zm.bullet_items(zm.find_section(secs, "选题来源"))
    ask = zm.bullet_items(zm.find_section(secs, "还要本人补的"))
    selfsaid = basis_from_self(draft)
    limits = profile_limits(ws)
    img_step = by.get("封面卡片")
    costs = pack / "costs.csv"
    ai_bg = False
    spent: dict[str, float] = {}
    if costs.exists():
        with costs.open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        paid = [r for r in rows if r.get("状态", "").startswith(("成功", "超时"))]
        ai_bg = any(r.get("状态") == "成功" and r.get("技能", "zhiyan-cover-card") == "zhiyan-cover-card" for r in rows)
        for r in paid:
            k = "视频配音、音乐、画面" if r.get("技能") == "zhiyan-slides-video" else "AI 背景图"
            spent[k] = spent.get(k, 0.0) + float(r.get("金额") or 0)
    if not ai_bg:  # 本人自己的背景图不算 AI 生成；bg 生成的文件名是 bg-01.*
        ai_bg = bool(re.search(r"^\s*-\s*背景：\s*bg-\d+", read(pack / "images" / "cards.md"), re.M))

    out = [f"# 发布清单：{st.title}", "",
           f"生成于 {datetime.now():%Y-%m-%d %H:%M}。内容改过的，重新生成（流水线的 release）。", "",
           "程序和 Codex 都**不替你发布**：照下面一项项复制、上传；发之前先把第一节看完。", ""]

    chk = ["## 发之前本人确认", ""]
    pub = by.get("发布前检查")
    if pub and pub.mark == "✓":
        n = re.search(r"发之前本人确认 (\d+) 项", read(pack / CHECK))
        chk.append(f"- [ ] 发布前检查：{pub.text}。把 {CHECK}「发之前本人确认」" + (f"的 {n.group(1)} 项" if n else "") + "逐项看完")
    elif pub and pub.mark in ("✗", "⚠"):
        chk.append(f"- [ ] 发布前检查：{pub.text}。" + ("发之前用 zhiyan-publish-check 查一遍（不花钱）" if pub.text.startswith("还没查")
                                                     else "改完、重新查过再发（zhiyan-publish-check）"))
    chk.append("- [ ] 数字和经历：draft.md 末尾「写作依据」逐条看一眼" +
               (f"；其中本人口述的 {len(selfsaid)} 条：" + "；".join(short(s, 30) for s in selfsaid) if selfsaid else ""))
    for s in ask:
        chk.append(f"- [ ] 还要本人补的：{s}")
    if limits:
        chk.append("- [ ] 档案里不写、不能公开的：" + "；".join(limits) + "。确认主稿、各版本和卡片都没碰到")
    bank = re.match(r"选题库.*?来源[：:]\s*([^）)]*)", sources[0]) if sources else None
    if bank:  # 本人经历、读者提问没有要注明的出处；领域动态、对标借鉴的出处写在「依据」里
        sources = [s for s in sources if s.startswith("依据")] if re.search(r"领域动态|对标借鉴", bank.group(1)) else []
    names = [short(re.sub(r"^(R\d+|依据)[：:]\s*", "", re.sub(r"https?://\S+", "", s)).strip(), 120)
             for s in sources if not s.startswith(("选题雷达", "讲给", "写作约束", "备注"))]
    if names:
        chk.append("- [ ] 引用出处：选题来自 " + "；".join(names)
                   + "。正文里用了别人的说法、数字的，用文字注明出处（如「Nature 上的一篇文章」）；小红书正文不放链接；数字以原文为准")
    chk.append("- [ ] AI 生成内容声明：这篇的文字是 AI 按你的档案和素材起草的" + ("，封面背景是 AI 画的" if ai_bg else "")
               + ("，视频的配音是 AI 合成的" if st.videos else "")
               + "。按平台规定主动声明（各平台的做法见下面）")
    extra = [i for i in report_items(dc, "需人工确认") + report_items(pc, "需人工确认")
             if "写作依据" not in i and "不写" not in i and "不能公开" not in i]
    for i in dict.fromkeys(extra):
        chk.append(f"- [ ] {i}")
    out += chk + [""]

    for pl, f in ready.items():
        md = read(f)
        v = st.platforms[pl][1]
        out += [f"## {pl}", ""]
        if pl == "小红书":
            t, body, tags = xhs_parts(md)
            out += [f"- 标题（{zm.char_count(t)} 字）：{t}",
                    f"- 正文：复制 {rel(pack, f)} 标题下面、标签上面的部分",
                    f"- 标签：{' '.join(tags) if tags else '（没有标签）'}"]
            imgs = st.images.get("小红书") or []
            if imgs:
                out.append(f"- 图片：按顺序上传 {imgs[0].name}（封面）" + (f" 到 {imgs[-1].name}，共 {len(imgs)} 张" if len(imgs) > 1 else "")
                           + "，都在 images/ 里")
            else:
                out.append("- 图片：还没出图（小红书至少要 1 张图），用 zhiyan-cover-card 做")
            out.append("- 声明：发布页「内容类型声明」（有的版本叫「笔记内容声明」）里勾「笔记含AI合成内容」；只在正文里写一句「AI 生成」不算")
            out.append("- 手动发；别用自动发布工具（会被平台警告、限流）")
        elif pl == "公众号":
            t, body = split_body(md)
            m = re.search(r"^摘要[：:]\s*(.+)$", body, re.M)
            out += [f"- 标题（{zm.char_count(t)} 字）：{t}"]
            if m:
                out.append(f"- 摘要：{m.group(1).strip()}")
            html = f.parent / "wechat.html"
            if html.exists():
                out.append(f"- 正文：浏览器打开 {rel(pack, html)}，点「复制正文」，粘进公众号编辑器（不要复制 wechat.md）")
            else:
                out.append(f"- 正文：{rel(pack, f)}（还没有 wechat.html，重新运行 zhiyan-multi-platform 的 check 生成排版）")
            cov = st.images.get("公众号") or []
            if cov:
                out.append("- 封面：上传 images/cover.png；裁 1:1 时对照 images/cover-1x1.png 选区域")
            else:
                out.append("- 封面：还没出（用 zhiyan-cover-card，或在编辑器里选图）")
            out.append("- 本地图片粘不过去，要在编辑器里重新插入")
            out.append("- 声明：编辑器里有「AI 生成内容」一类的声明就勾上；找不到的，文末写一句「本文由 AI 辅助写作」")
        elif pl == "知乎":
            t, _ = split_body(md)
            out += [f"- 标题 / 回答的问题：{t}", f"- 正文：复制 {rel(pack, f)} 标题下面的部分",
                    "- 声明：按知乎的创作声明，选和 AI 辅助创作相关的那一项"]
            if st.images.get("公众号"):
                out.append("- 配图（可选）：images/cover.png")
        elif pl == "口播":
            t, body = split_body(md)
            m = re.search(r"^时长[：:]\s*(.+)$", body, re.M)
            out.append(f"- 稿子：{rel(pack, f)}" + (f"，目标时长 {m.group(1).strip()}" if m else ""))
            tp = f.parent / "提词器.html"
            if st.videos:
                out.append("- 这份稿子已经做成配音视频（见下面「视频」）；想自己出镜再录一版的，"
                           + (f"打开 {rel(pack, tp)} 对着念" if tp.exists() else "用 zhiyan-talk-script 做提词器"))
            else:
                out.append("- 自己念、自己录" + (f"，打开 {rel(pack, tp)} 当提词器" if tp.exists() else "")
                           + "；发视频时按平台要求声明 AI 辅助创作的文案")
        if "建议改" in v:
            out.append(f"- 核对：{v}（见 platforms/platforms-check.md，不改也能发）")
        out.append("")

    vid_step = by.get("视频")
    if st.videos:
        note = pack / VIDEO_DIR / "发布说明.md"
        out += ["## 视频（视频号 / 抖音 / 小红书）", ""]
        out += [f"- 文件：{rel(pack, v)}" for v in st.videos]
        out.append(f"- 标题、话题、各平台用哪个比例：见 {rel(pack, note)}" if note.exists()
                   else "- 标题、话题：运行 zhiyan-slides-video 的 checklist 生成 video/发布说明.md")
        out.append("- 声明：配音是 AI 合成的，发布页勾选「内容由 AI 生成」一类的声明（用了 AI 背景音乐、开场画面的也算）")
        if vid_step and vid_step.mark == "⚠":
            out.append(f"- 注意：{vid_step.text}")
        out.append("")

    notready = [f"- {pl}：{v or '没有核对结论'}（见 platforms/platforms-check.md）"
                for pl, (_, v) in st.platforms.items() if pl not in ready]
    if img_step and img_step.mark in ("✗", "⚠"):
        notready.append(f"- 封面卡片：{img_step.text}")
    if vid_step and vid_step.mark == "✗":
        notready.append(f"- 视频：{vid_step.text}")
    if pub and pub.mark in ("✗", "⚠"):
        notready.append(f"- 发布前检查：{pub.text}")
    if notready:
        out += ["## 还没准备好的", ""] + notready + [""]

    out += ["## 花费", ""]
    if spent:
        out.append("- " + "；".join(f"{k}：¥{v:.2f}" for k, v in spent.items()) + "（明细见 costs.csv）")
    if "AI 背景图" not in spent:
        out.append("- 封面卡片：¥0（本机模板出图，没用 AI 背景）")
    out.append("- 写稿、改写的模型费用：在 Hopkit 控制台的「使用日志」里看")
    out.append("")

    path = pack / RELEASE
    path.write_text("\n".join(out), encoding="utf-8")
    print(f"发布清单：{path}")
    print(f"可以发：{'、'.join(ready)}" + (f"；还没准备好：{'、'.join(pl for pl in st.platforms if pl not in ready)}"
                                       if len(ready) < len(st.platforms) else ""))
    if img_step and img_step.mark in ("✗", "⚠"):
        print(f"封面卡片：{img_step.text}")
    if pub and pub.mark in ("✗", "⚠"):
        print(f"发布前检查：{pub.text}。{pub.todo}")
    heads = list(dict.fromkeys(re.match(r"- \[ \] ([^：]+)", c).group(1) for c in chk[2:] if c.startswith("- [ ] ")))
    heads = [{"档案里不写、不能公开的": "不能公开的"}.get(h, h) for h in heads]
    print(f"发之前本人确认 {len(chk) - 2} 项（{' / '.join(heads)}），清单第一节。")
    print("提醒本人：程序和 Codex 都不替本人发布，照清单手动发。")
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pipeline.py", description="内容流水线：看内容包走到哪一步，生成发布清单")
    sub = p.add_subparsers(dest="command", required=True)
    d = sub.add_parser("doctor", help="检查各步的技能装了没有、IP 档案在不在")
    d.add_argument("--workspace")
    s = sub.add_parser("status", help="内容包走到了哪一步、下一步做什么；不给内容包就列内容库")
    s.add_argument("pack", nargs="?")
    s.add_argument("--workspace")
    s.add_argument("--top", type=int, default=10)
    r = sub.add_parser("release", help="各步都核对过后，生成 发布清单.md")
    r.add_argument("pack")
    r.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "status": cmd_status, "release": cmd_release}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
