"""AI 短剧：读剧集设定、角色、剧本，核对，估时长和费用，动态镜头字幕对齐。只读本地文件，不联网、不花钱。"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

SETTING = "剧集设定.md"
CAST_DIR = "角色"
SCENE_DIR = "场景"
SCRIPT = "剧本.md"
CHAR_MD = "角色.md"
NARRATOR = "旁白"
MOTION, STILL = "动态", "图片"
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp")

STYLES = {  # 画风 → (关键帧用, 动态镜头用)
    "国漫": ("国漫二维动画风格，赛璐璐上色，线条干净，色彩明快", "国漫二维动画风格"),
    "3D动画": ("三维动画电影风格，卡通比例人物，柔和光照，材质细腻", "三维动画电影风格"),
    "水彩": ("水彩手绘动画风格，柔和晕染，纸张纹理", "水彩手绘动画风格"),
    "日系动画": ("日系二维动画风格，细腻光影，清新色调", "日系二维动画风格"),
}
REAL_WORDS = ("写实", "真人", "照片", "实拍", "摄影", "photorealistic", "realistic")
SHOT_SIZE = {
    "远景": "远景：人物在画面里很小，主要交代环境",
    "全景": "全景：能看到人物全身和周围环境",
    "中景": "中景：画面拍到人物膝盖以上",
    "近景": "近景：画面只拍到人物胸口以上，人物占画面大部分",
    "特写": "特写：画面只拍到人物的脸，脸占满画面大半",
}
KEYS = {"场景", "出场", "景别", "画面", "时长", "原声", "运镜", "音效"}
MAX_CAST_REFS = 3
MAX_SPEAKERS = 3
CPS = 4.2                # 动态镜头里说台词大约每秒几个字
CPS_TTS = 4.5            # 配音每秒几个字（估价用，配好后按实际时长）
MIN_SEC, MAX_SEC = 4, 15
# 不写的内容（平台规则和本技能的规矩）：出现就报 ✗
BANNED = ("血腥", "肢解", "虐杀", "裸体", "裸露", "色情", "床戏", "吸毒", "自杀", "自残", "爆头", "开膛")
SOFT = ("杀", "血", "尸", "枪", "刀捅", "砍")


class StoryError(Exception):
    pass


@dataclass
class Line:
    who: str
    show: str
    say: str


@dataclass
class Shot:
    no: int
    kind: str
    explicit: bool
    scene: str = ""
    cast: list[str] = field(default_factory=list)     # 「林晚@董事长装」原样
    size: str = ""
    action: str = ""
    lines: list[Line] = field(default_factory=list)
    seconds: int | None = None
    mute: bool = False
    camera: str = ""
    sfx: str = ""
    unknown: list[str] = field(default_factory=list)

    @property
    def talk(self) -> list[Line]:
        return [x for x in self.lines if x.who != NARRATOR]

    @property
    def narration(self) -> list[Line]:
        return [x for x in self.lines if x.who == NARRATOR]

    def speakers(self) -> list[str]:
        out = []
        for x in self.talk:
            if x.who not in out:
                out.append(x.who)
        return out


@dataclass
class Character:
    name: str
    folder: Path
    items: dict
    looks: dict

    def short(self) -> str:
        s = self.items.get("简称") or re.split(r"[，,。；;]", self.items.get("外貌", ""))[0]
        return s.strip() or self.name

    def desc(self, look: str | None) -> str:
        wear = self.looks.get(look) if look else self.items.get("服装", "")
        return "，".join(x for x in (self.items.get("外貌", ""), wear) if x)

    def image(self, look: str | None) -> Path | None:
        stem = f"定妆@{look}" if look else "定妆"
        for ext in IMG_EXT:
            p = self.folder / (stem + ext)
            if p.exists():
                return p
        return None

    def image_target(self, look: str | None) -> Path:
        return self.folder / (f"定妆@{look}.jpg" if look else "定妆.jpg")

    def sample(self) -> Path:
        return self.folder / "声音样本.wav"


def strip_comments(md: str) -> str:
    return re.sub(r"<!--.*?-->", "", md, flags=re.S)


ITEM = re.compile(r"^\s*[-*]\s*([^：:\n]{1,16}?)\s*[：:]\s*(.*?)\s*$")
PLACEHOLDER = re.compile(r"^[（(][^）)]*[）)]$")  # 模板里还没改的「（……）」


def filled(v: str) -> str:
    return "" if PLACEHOLDER.match(v) else v


def split_name(ref: str) -> tuple[str, str | None]:
    name, _, look = ref.partition("@")
    return name.strip(), (look.strip() or None)


def split_say(text: str) -> tuple[str, str]:
    show, sep, say = text.partition("=>")
    return (show.strip(), say.strip()) if sep else (text.strip(), text.strip())


# ---------------------------------------------------------------- 剧集

class Series:
    def __init__(self, root: Path):
        self.root = root
        f = root / SETTING
        if not f.exists():
            raise StoryError(f"{root} 里没有 {SETTING}：先 init 建剧集文件夹")
        md = strip_comments(f.read_text(encoding="utf-8"))
        m = re.search(r"^#\s+(.+)$", md, re.M)
        self.title = (m[1].strip() if m else root.name)
        self.items, self.scenes = {}, {}
        for line in md.splitlines():
            mm = ITEM.match(line)
            if not mm:
                continue
            k, v = mm[1].strip(), filled(mm[2].strip())
            if not v:
                continue
            if k.startswith("场景") and k[2:].strip():
                self.scenes.setdefault(k[2:].strip(), v)
            elif k not in self.items:
                self.items[k] = v
        self.style = self.items.get("画风", "国漫").replace(" ", "")
        self.ratio = "16:9" if self.items.get("比例", "").replace("：", ":") == "16:9" else "9:16"

    def style_text(self) -> tuple[str, str]:
        if self.style in STYLES:
            return STYLES[self.style]
        return self.style, self.style

    def style_bad(self) -> str | None:
        low = self.style.lower()
        if any(w in low for w in REAL_WORDS):
            return f"画风「{self.style}」是写实风格：本技能只做动画风格（Seedance 不接受真人图），改成 {'、'.join(STYLES)} 之一"
        return None

    def characters(self) -> dict[str, Character]:
        out = {}
        d = self.root / CAST_DIR
        if not d.is_dir():
            return out
        for sub in sorted(d.iterdir()):
            f = sub / CHAR_MD
            if not f.exists():
                continue
            items, looks = {}, {}
            for line in strip_comments(f.read_text(encoding="utf-8")).splitlines():
                mm = ITEM.match(line)
                if not mm:
                    continue
                k, v = mm[1].strip(), filled(mm[2].strip())
                if not v:
                    continue
                if k.startswith("造型"):
                    nm = k[2:].strip()
                    if nm:
                        looks[nm] = v
                else:
                    items[k] = v
            out[sub.name] = Character(sub.name, sub, items, looks)
        return out

    def scene_desc(self, scene: str) -> str:
        d = self.scenes.get(scene, "")
        return f"{scene}，{d}" if d else scene

    def scene_image(self, scene: str) -> Path | None:
        if not scene:
            return None
        for ext in IMG_EXT:
            p = self.root / SCENE_DIR / (scene + ext)
            if p.exists():
                return p
        return None

    def episodes(self) -> list[Path]:
        return sorted(p for p in self.root.iterdir() if p.is_dir() and re.fullmatch(r"第\d+集", p.name))

    def episode_dir(self, ep: str) -> Path:
        m = re.fullmatch(r"(?:第)?0*(\d+)(?:集)?", ep.strip())
        if not m:
            raise StoryError(f"集数写成 1、01 或 第01集：{ep}")
        return self.root / f"第{int(m[1]):02d}集"


def find_series(arg: str) -> Series:
    p = Path(arg).expanduser().resolve()
    if p.is_file():
        p = p.parent
    for up in (p, *p.parents):
        if (up / SETTING).exists():
            return Series(up)
        if up.parent == up:
            break
    raise StoryError(f"找不到剧集文件夹（里面要有 {SETTING}）：{arg}")


# ---------------------------------------------------------------- 剧本

def parse_script(text: str, known: set[str]) -> tuple[str, list[Shot]]:
    text = strip_comments(text)
    m = re.search(r"^#\s+(.+)$", text, re.M)
    title = re.sub(r"[：:]?\s*[（(][^）)]*[）)]\s*$", "", m[1].strip()) if m else ""
    shots: list[Shot] = []
    cur: Shot | None = None
    for raw in text.splitlines():
        h = re.match(r"^##\s*镜头\s*(\d+)\s*(?:[|｜/]\s*(动态|图片))?\s*$", raw.strip())
        if h:
            cur = Shot(int(h[1]), h[2] or "", bool(h[2]))
            shots.append(cur)
            continue
        if cur is None:
            continue
        mm = ITEM.match(raw)
        if not mm:
            continue
        k, v = mm[1].strip(), mm[2].strip()
        if k == "场景":
            cur.scene = v
        elif k == "出场":
            cur.cast = [x.strip() for x in re.split(r"[、，,]", v) if x.strip() and x.strip() not in ("无", "空镜")]
        elif k == "景别":
            cur.size = v
        elif k == "画面":
            cur.action = v
        elif k == "时长":
            d = re.search(r"\d+", v)
            cur.seconds = int(d[0]) if d else None
        elif k == "原声":
            cur.mute = v in ("静音", "无", "关")
        elif k == "运镜":
            cur.camera = v
        elif k == "音效":
            cur.sfx = v
        elif k == NARRATOR or k in known or k in {split_name(c)[0] for c in cur.cast}:
            show, say = split_say(v)
            cur.lines.append(Line(k, show, say))
        else:
            cur.unknown.append(k)
    for s in shots:
        if not s.kind:
            s.kind = MOTION if s.talk else STILL
    return title, shots


def load_episode(series: Series, ep_dir: Path) -> tuple[str, list[Shot]]:
    f = ep_dir / SCRIPT
    if not f.exists():
        raise StoryError(f"还没有剧本：{f}")
    known = set(series.characters())
    return parse_script(f.read_text(encoding="utf-8"), known)


def clean(s: str) -> str:
    return re.sub(r"[\s，。！？、；：,.!?;:“”\"'‘’「」『』（）()《》…—\-~～]", "", s)


def motion_seconds(shot: Shot, narr_sec: float | None = None) -> int:
    if shot.seconds:
        return shot.seconds
    chars = sum(len(clean(x.say)) for x in shot.talk)
    est = chars / CPS + 0.45 * len(shot.talk) + 1.3 if shot.talk else MIN_SEC
    n = narr_sec if narr_sec is not None else sum(len(clean(x.say)) for x in shot.narration) / CPS_TTS
    if shot.narration:
        est = max(est, n + 1.0)
    return max(MIN_SEC, min(MAX_SEC, math.ceil(est)))


def still_seconds(shot: Shot) -> float:
    chars = sum(len(clean(x.say)) for x in shot.lines)
    return max(2.5, chars / CPS_TTS + 0.3 * len(shot.lines) + 1.0, float(shot.seconds or 0))


def check(series: Series, shots: list[Shot]) -> list[tuple[str, str]]:
    """[(✗ / ⚠ / ✓, 说明)]。"""
    out = []
    chars = series.characters()
    bad = series.style_bad()
    if bad:
        out.append(("✗", bad))
    if not shots:
        out.append(("✗", "剧本里没有镜头：每个镜头用「## 镜头 1 ｜动态」或「## 镜头 1 ｜图片」开头"))
        return out
    nos = [s.no for s in shots]
    for n in {n for n in nos if nos.count(n) > 1}:
        out.append(("✗", f"镜头号 {n} 重复了"))
    for s in shots:
        tag = f"镜头 {s.no}"
        holes = [k for k, v in [("画面", s.action), ("场景", s.scene)] + [(x.who, x.say) for x in s.lines]
                 if PLACEHOLDER.match(v)]
        if holes:
            out.append(("✗", f"{tag}：「{'、'.join(holes)}」还是模板里的「（……）」，换成真正的内容"))
        if s.unknown:
            out.append(("✗", f"{tag}：不认识「{'、'.join(s.unknown)}」——台词前面要写角色名（角色/ 里有的）或「旁白」，"
                             f"其他项目只能是 {'、'.join(sorted(KEYS))}"))
        if not s.action:
            out.append(("✗", f"{tag}：缺「画面」（这一镜画什么、人物在做什么）"))
        if s.size and s.size not in SHOT_SIZE:
            out.append(("⚠", f"{tag}：景别「{s.size}」不是 {'/'.join(SHOT_SIZE)} 之一，按原样写进描述"))
        for ref in s.cast:
            name, look = split_name(ref)
            c = chars.get(name)
            if not c:
                out.append(("✗", f"{tag}：出场的「{name}」在 角色/ 里没有（先建 角色/{name}/角色.md）"))
                continue
            if look and look not in c.looks:
                out.append(("✗", f"{tag}：{name} 没有「{look}」这套造型（在 角色.md 里加一行「- 造型 {look}：…」）"))
            if not c.image(look):
                out.append(("✗", f"{tag}：{ref} 还没有定妆照 → cast --role {name}" + (f" --look {look}" if look else "")))
        if len(s.cast) > MAX_CAST_REFS:
            out.append(("⚠", f"{tag}：出场 {len(s.cast)} 人，只有前 {MAX_CAST_REFS} 个带定妆照，人多了容易画错，建议拆镜头"))
        for x in s.talk:
            if x.who not in chars:
                out.append(("✗", f"{tag}：说话的「{x.who}」在 角色/ 里没有"))
            elif x.who not in {split_name(c)[0] for c in s.cast}:
                out.append(("⚠", f"{tag}：{x.who} 说话但不在出场里，按画外音处理"))
            if not x.say:
                out.append(("✗", f"{tag}：{x.who} 的台词是空的"))
        if s.kind == MOTION:
            if len(s.speakers()) > MAX_SPEAKERS:
                out.append(("✗", f"{tag}：动态镜头最多 {MAX_SPEAKERS} 个人说话，拆成两个镜头"))
            chars_ = sum(len(clean(x.say)) for x in s.talk)
            need = chars_ / CPS + 0.45 * len(s.talk) + 1.3
            if need > MAX_SEC:
                out.append(("✗", f"{tag}：台词 {chars_} 字，一个动态镜头最长 {MAX_SEC} 秒说不完，拆成两个镜头"))
            if s.seconds and not MIN_SEC <= s.seconds <= MAX_SEC:
                out.append(("✗", f"{tag}：时长要在 {MIN_SEC}–{MAX_SEC} 秒之间"))
            elif s.seconds and s.talk and s.seconds + 0.5 < need:
                out.append(("⚠", f"{tag}：写了 {s.seconds} 秒，台词大约要 {need:.0f} 秒，可能说不完"))
            if s.talk and s.narration:
                out.append(("⚠", f"{tag}：动态镜头里既有台词又有旁白，旁白会和台词叠在一起，建议把旁白挪到前后的图片镜头"))
            if s.mute and s.talk:
                out.append(("✗", f"{tag}：写了「原声：静音」又有台词，静音的镜头说不了话"))
        if s.kind == STILL and not s.lines and not s.seconds:
            out.append(("⚠", f"{tag}：图片镜头没有台词也没写时长，只停 2.5 秒"))
        for x in s.lines:
            if len(x.show) > 40:
                out.append(("⚠", f"{tag}：「{x.show[:12]}…」{len(x.show)} 字，短剧台词一句别太长，字幕会占三行"))
        text = s.action + "".join(x.say for x in s.lines)
        hit = [w for w in BANNED if w in text]
        if hit:
            out.append(("✗", f"{tag}：有「{'、'.join(hit)}」，平台不允许，生成也会被拒，改写成不直接呈现的方式"))
        soft = [w for w in SOFT if w in s.action]
        if soft and not hit:
            out.append(("⚠", f"{tag}：画面里有「{'、'.join(soft)}」，动态镜头可能被判为敏感（失败不扣费），可以写得含蓄一点"))
    return out


def show_items(items: list[tuple[str, str]], say=print) -> bool:
    for mark, msg in items:
        say(f"  {mark} {msg}")
    return any(m == "✗" for m, _ in items)


# ---------------------------------------------------------------- 动态镜头字幕对齐

def speech_spans(silences: list[tuple[float, float]], dur: float) -> list[tuple[float, float]]:
    spans, start = [], 0.0
    for s, e in silences:
        if s > start + 0.08:
            spans.append((start, s))
        start = max(start, e)
    if dur > start + 0.08:
        spans.append((start, dur))
    return spans


def align(weights: list[int], spans: list[tuple[float, float]]) -> tuple[list[tuple[float, float]], bool]:
    """把 k 句台词对到说话段上：取最长的 k-1 个停顿当分句点。对不上时按字数平摊，返回 ok=False。"""
    k = len(weights)
    if not spans or k == 0:
        return [], False
    a0, b0 = spans[0][0], spans[-1][1]

    def spread():
        tot, t, out = sum(max(1, w) for w in weights), a0, []
        for w in weights:
            d = (b0 - a0) * max(1, w) / tot
            out.append((t, t + d))
            t += d
        return out

    if k == 1:
        return [(a0, b0)], True
    if len(spans) < k:
        return spread(), False
    gaps = sorted(((spans[i + 1][0] - spans[i][1], i) for i in range(len(spans) - 1)), reverse=True)[:k - 1]
    cuts = sorted(i for _, i in gaps)
    groups, start = [], 0
    for c in cuts + [len(spans) - 1]:
        groups.append((spans[start][0], spans[c][1]))
        start = c + 1
    for (a, b), w in zip(groups, weights):
        rate = max(1, w) / max(b - a, 0.05)
        if not 1.2 <= rate <= 12:
            return spread(), False
    return groups, True
