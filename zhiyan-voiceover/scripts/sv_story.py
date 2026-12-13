"""分镜稿 video/storyboard.md：从口播稿和卡片图生成、解析、核对（图文转视频、论文视频共用）。"""
from __future__ import annotations

import re
from pathlib import Path

import zy_check as ck
import zy_media as zm

VIDEO_DIR = "video"
STORY = "storyboard.md"
SCRIPT = "platforms/talk-script.md"
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".heic", ".heif", ".bmp"}
SAY_SEP = "=>"
SUB_ROW = 15          # 竖屏字幕每行大约放得下的汉字数（英文数字算半个）
JOIN_END = "，,、：:；;—-"
UNSPEAKABLE = re.compile(r"[（）()【】\[\]|*#/<>{}~^_=+\\±≈≠≤≥×÷→]")
HEAD = re.compile(r"^##\s*(?:画面|scene)\s*(\d+)\s*(?:[：:]\s*(.*?))?\s*$", re.I)
# 句末的出处标注，如 [P12] [P3,P5] [图2] [信息]：不进字幕、不念
SRC_TAG = re.compile(r"\s*[\[［]((?:P\d+|[图表]\s*S?\d+[a-zA-Z]?|(?:Fig|Table)\.?\s*S?\d+[a-zA-Z]?|信息|无)"
                     r"(?:\s*[,，、;；]\s*(?:P\d+|[图表]\s*S?\d+[a-zA-Z]?|(?:Fig|Table)\.?\s*S?\d+[a-zA-Z]?|信息|无))*)[\]］]\s*$", re.I)
REGIONS = {"左上": (0, 0, .5, .5), "右上": (.5, 0, 1, .5), "左下": (0, .5, .5, 1), "右下": (.5, .5, 1, 1),
           "上": (0, 0, 1, .5), "下": (0, .5, 1, 1), "左": (0, 0, .5, 1), "右": (.5, 0, 1, 1),
           "上三分之一": (0, 0, 1, 1 / 3), "中三分之一": (0, 1 / 3, 1, 2 / 3), "下三分之一": (0, 2 / 3, 1, 1),
           "上半": (0, 0, 1, .5), "下半": (0, .5, 1, 1), "左半": (0, 0, .5, 1), "右半": (.5, 0, 1, 1),
           "左竖三分之一": (0, 0, 1 / 3, 1), "中竖三分之一": (1 / 3, 0, 2 / 3, 1), "右竖三分之一": (2 / 3, 0, 1, 1)}
# 英文分镜里模型常写英文方位，照样认
REGION_EN = {"top left": "左上", "upper left": "左上", "top right": "右上", "upper right": "右上",
             "bottom left": "左下", "lower left": "左下", "bottom right": "右下", "lower right": "右下",
             "top": "上", "upper": "上", "bottom": "下", "lower": "下", "left": "左", "right": "右",
             "top half": "上半", "bottom half": "下半", "left half": "左半", "right half": "右半"}

STORY_HELP = """<!--
分镜：每个「## 画面 N：图片」是一个画面，下面每行是这个画面里念的一句（一行 = 一条字幕）。
  图片写内容包里的相对路径（images/xhs-03.png）或完整路径；不写图片就用纯色底，只显示字幕。
  一行里写「显示的字 => 念法」：字幕显示左边，配音念右边。单位、符号、英文缩写念不顺时用，
  比如「0.5 mol/L 的溶液 => 零点五摩尔每升的溶液」。
  一个画面下面没有句子，就停留 2.5 秒（适合放结尾图）。
  只放大图的一部分：图片后面写「@ 右上」（左上 / 右下 / 上 / 下三分之一 …）或「@ 0.5,0,1,0.5」（x0,y0,x1,y1，0～1）。
  调整哪句配哪张图：把句子剪切到对应画面下面即可；改了字只会重新配音改动的那几句。
-->"""


def video_dir(pack: Path) -> Path:
    d = pack / VIDEO_DIR
    d.mkdir(exist_ok=True)
    return d


# ---------------------------------------------------------------- 口播稿

def read_script(path: Path) -> tuple[str, list[str]]:
    if not path.exists():
        raise zm.UserError(f"找不到口播稿 {path}。先用 zhiyan-talk-script 写口播稿（或 zhiyan-multi-platform 的「口播」版本，"
                           "都在 platforms/talk-script.md），或用 --script 指定一份一句一行的稿子")
    text = zm.strip_comments(zm.read_doc(path))
    title, lines = "", []
    for ln in text.splitlines():
        s = ln.strip()
        if not s:
            continue
        if s.startswith("# ") and not title:
            title = s[2:].strip()
            continue
        if re.match(r"^时长[：:]", s) or s.startswith("#"):
            continue
        s = re.sub(r"^[-*+]\s+|^\d+[.)、]\s+", "", s)
        s = s.replace("**", "").strip()  # zhiyan-talk-script 的重读记号，只给提词器用
        if s:
            lines.append(s)
    if not lines:
        raise zm.UserError(f"{path.name} 里没有可念的句子")
    return title or path.stem, lines


def find_images(pack: Path, given: list[str] | None) -> list[Path]:
    out: list[Path] = []
    for g in given or []:
        p = Path(g).expanduser()
        if not p.is_absolute():
            p = (pack / g) if (pack / g).exists() else p.resolve()
        if p.is_dir():
            out += sorted(f for f in p.iterdir() if f.suffix.lower() in IMAGE_EXT)
        elif p.is_file():
            out.append(p)
        else:
            raise zm.UserError(f"找不到图片：{g}")
    if given:
        return out
    return sorted((pack / "images").glob("xhs-[0-9][0-9].png"))


# ---------------------------------------------------------------- 句子

def strip_src(line: str) -> tuple[str, list[str]]:
    """去掉句末的出处标注，返回 (句子, [P12, 图2 …])。"""
    m = SRC_TAG.search(line)
    if not m:
        return line, []
    refs = [re.sub(r"\s+", "", x) for x in re.split(r"[,，、;；]", m[1]) if x.strip()]
    return line[:m.start()].rstrip(), refs


def split_say(line: str) -> tuple[str, str]:
    line = strip_src(line)[0]
    if SAY_SEP in line:
        show, say = line.split(SAY_SEP, 1)
        return show.strip(), say.strip()
    return line.strip(), line.strip()


def weight(text: str) -> int:
    return max(1, len(re.sub(r"[\s\W_]", "", text)))


def utterances(lines: list[str]) -> list[list[int]]:
    """逗号结尾的行和下一行连起来念（语气连贯），句号等结尾的单独念。返回行号分组。"""
    groups, cur = [], []
    for i, ln in enumerate(lines):
        cur.append(i)
        if not split_say(ln)[1].rstrip().endswith(tuple(JOIN_END)):
            groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)
    return groups


def join_say(parts: list[str]) -> str:
    out = ""
    for p in parts:
        if out and re.match(r"[A-Za-z0-9]", p[:1]) and re.search(r"[A-Za-z0-9,;:.!?)]$", out):
            out += " "
        out += p
    return out


def is_latin(s: str) -> bool:
    return not CJK.search(s) and bool(re.search(r"[A-Za-z]", s))


CJK = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")


def display_width(s: str) -> float:
    return sum(0.5 if ord(c) < 0x2E80 else 1.0 for c in s)


def est_seconds(text: str) -> float:
    """念出来大约多少秒：中文每分钟约 250 字，英文每分钟约 150 词。"""
    cjk = len(CJK.findall(text))
    words = len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*|\d+(?:[.,]\d+)*", CJK.sub(" ", text)))
    return cjk / 250 * 60 + words / 150 * 60


def wrap(s: str, row: int = SUB_ROW) -> list[str]:
    """字幕超过一行时从中间附近的标点或空格处折成两行；英文只在空格处折，不拆单词。"""
    s = s.strip()
    if display_width(s) <= row:
        return [s]
    mid = len(s) // 2
    if is_latin(s):
        cands = [i for i, c in enumerate(s) if c == " "]
        if not cands:
            return [s]
        cut = min(cands, key=lambda i: abs(i - mid))
        return [s[:cut].strip(), s[cut:].strip()]
    cands = [i + 1 for i, c in enumerate(s[:-1]) if c in "，,、：:；; "]
    cut = min(cands, key=lambda i: abs(i - mid)) if cands else mid
    if not cands or abs(cut - mid) > len(s) * 0.3:
        ok = [i for i in range(1, len(s)) if _can_cut(s, i)]
        cut = min(ok, key=lambda i: abs(i - mid)) if ok else mid
    return [s[:cut].strip(), s[cut:].strip()]


def _can_cut(s: str, i: int) -> bool:
    """在 s[i] 前折行会不会拆开书名号、引号、英文单词或数字。"""
    head = s[:i]
    for a, b in ("《》", "“”", "「」", "（）", "()"):
        if head.count(a) > head.count(b):
            return False
    if re.match(r"[A-Za-z0-9.%·]", s[i - 1]) and re.match(r"[A-Za-z0-9.%·]", s[i]):
        return False
    return s[i] not in "，。、；：！？）》」”,.;:!?)%"


# ---------------------------------------------------------------- 分镜稿

def build(title: str, lines: list[str], images: list[Path], pack: Path) -> str:
    groups = utterances(lines)
    n = max(1, len(images))
    w = [sum(weight(split_say(lines[i])[1]) for i in g) for g in groups]
    total, acc, k = sum(w), 0, 0
    scenes: list[list[int]] = [[] for _ in range(n)]
    for g, gw in zip(groups, w):
        # 这一组的中点落在第几份，就放进第几张图
        k = max(k, min(n - 1, int((acc + gw / 2) / total * n)))
        scenes[k].extend(g)
        acc += gw
    out = [f"# 分镜：{title}", "", STORY_HELP, ""]
    for j in range(n):
        img = ""
        if images:
            p = images[j]
            img = p.relative_to(pack).as_posix() if p.is_relative_to(pack) else str(p)
        out.append(f"## 画面 {j + 1}" + (f"：{img}" if img else ""))
        out += [lines[i] for i in scenes[j]]
        out.append("")
    return "\n".join(out)


def parse(md: str) -> tuple[str, list[dict]]:
    title, scenes = "", []
    for ln in zm.strip_comments(md).splitlines():
        s = ln.strip()
        if not s:
            continue
        m = HEAD.match(s)
        if m:
            scenes.append({"no": int(m[1]), "image": (m[2] or "").strip(), "lines": []})
        elif s.startswith("# ") and not title:
            title = re.sub(r"^(?:分镜|storyboard)\s*[：:]\s*", "", s[2:], flags=re.I).strip()
        elif scenes:
            scenes[-1]["lines"].append(s)
        else:
            raise zm.UserError(f"storyboard.md 里「{s[:20]}」写在第一个「## 画面」前面了，请挪到某个画面下面")
    if not scenes:
        raise zm.UserError("storyboard.md 里没有「## 画面 N」")
    return title, scenes


def load(pack: Path) -> tuple[str, list[dict]]:
    f = pack / VIDEO_DIR / STORY
    if not f.exists():
        raise zm.UserError(f"还没有分镜稿，先运行 plan \"{pack}\"")
    return parse(f.read_text(encoding="utf-8"))


def split_image(img: str) -> tuple[str, str]:
    """「图片 @ 区域」→ (图片, 区域写法)。"""
    if "@" in img:
        a, b = img.rsplit("@", 1)
        return a.strip(), b.strip()
    return img.strip(), ""


def parse_region(spec: str) -> tuple[float, float, float, float] | None:
    """「右上」或「x0,y0,x1,y1」（0～1，从左上角算）；写错返回 None。"""
    spec = spec.strip()
    spec = REGION_EN.get(re.sub(r"[\s_-]+", " ", spec.lower()), spec)
    if spec in REGIONS:
        return REGIONS[spec]
    try:
        x0, y0, x1, y1 = (float(v) for v in re.split(r"[,，\s]+", spec))
    except ValueError:
        return None
    return (x0, y0, x1, y1) if 0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1 else None


def image_path(pack: Path, img: str) -> Path | None:
    img = split_image(img)[0]
    if not img:
        return None
    p = Path(img).expanduser()
    return p if p.is_absolute() else pack / p


def image_region(img: str) -> tuple[float, float, float, float] | None:
    spec = split_image(img)[1]
    return parse_region(spec) if spec else None


# ---------------------------------------------------------------- 核对

def basic_items(pack: Path, scenes: list[dict], max_chars: int | None = None, row: int = SUB_ROW,
                cards: set[str] = frozenset()) -> list[tuple[str, str, str]]:
    """和内容无关的核对：图片在不在、区域写法、待填写、念法、字幕长度、配音一段的字数上限。"""
    items = []
    for sc in scenes:
        where = f"画面 {sc['no']}"
        img, spec = split_image(sc["image"])
        p = None if img in cards else image_path(pack, img)
        if p and not p.exists():
            items.append(("✗", where, f"找不到图片 {img}"))
        elif p and p.suffix.lower() not in IMAGE_EXT:
            items.append(("✗", where, f"{p.name} 不是图片"))
        if spec and parse_region(spec) is None:
            items.append(("✗", where, f"「@ {spec}」写法不对：写 {' / '.join(REGIONS)}，或 x0,y0,x1,y1（0～1，x0<x1、y0<y1）"))
        if not sc["lines"]:
            items.append(("·", where, "没有句子，停留 2.5 秒"))
        for ln in sc["lines"]:
            show, say = split_say(ln)
            if ck.PH.search(ln) or "待填写" in ln:
                items.append(("✗", where, f"还有【待填写】：{show[:20]}"))
            if not say:
                items.append(("✗", where, f"「{show[:16]}」=> 后面没写念法"))
            bad = sorted(set(UNSPEAKABLE.findall(say)))
            if bad:
                items.append(("⚠", where, f"「{say[:18]}」有念不出来的符号 {' '.join(bad)}：写成「显示的字 => 念法」"))
            if display_width(show) > row * 2:
                items.append(("⚠", where, f"「{show[:16]}…」字幕要折成 3 行，建议拆成两行"))
    if not any(sc["lines"] for sc in scenes):
        items.append(("✗", "分镜", "一句要念的话都没有"))
    if max_chars:
        for sc in scenes:
            for g in utterances(sc["lines"]):
                say = join_say([split_say(sc["lines"][i])[1] for i in g])
                if len(say) > max_chars:
                    items.append(("✗", f"画面 {sc['no']}", f"连着念的一段 {len(say)} 字，超过这个配音模型一次 {max_chars} 字的上限，在中间加个句号"))
    return items


def check(pack: Path, scenes: list[dict], ws: Path | None, max_chars: int | None = None) -> list[tuple[str, str, str]]:
    items = basic_items(pack, scenes, max_chars)
    pd = zm.profile_dir(ws) if ws else None
    style = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    draft = pack / "draft.md"
    extra = [("主稿 draft.md", draft.read_text(encoding="utf-8"))] if draft.exists() else []
    for f in sorted((pack / "platforms").glob("*.md")) if (pack / "platforms").is_dir() else []:
        if f.name != "platforms-check.md":
            extra.append((f"platforms/{f.name}", f.read_text(encoding="utf-8")))
    text = "\n".join(split_say(ln)[0] for sc in scenes for ln in sc["lines"])
    if not text.strip():
        return items
    _, bad = ck.number_check(text, ck.source_units(pack, pd, extra))
    for b in bad:
        items.append(("✗", "数字", f"{b} 在主稿、各平台稿、素材、档案里都找不到，照主稿改回来"))
    for lvl, kind, msg in ck.wording_items(text, style):
        items.append((lvl, kind, msg))
    return items


def show_items(items: list[tuple[str, str, str]]) -> bool:
    """打印核对结果，返回有没有 ✗。"""
    for lvl, where, msg in items:
        print(f"  {lvl} {where}：{msg}")
    return any(i[0] == "✗" for i in items)
