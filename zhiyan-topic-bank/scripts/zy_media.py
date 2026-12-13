"""自媒体技能共用：工作区和内容包的位置、读文章和素材、字数和句子、AI 腔 / 承诺 / 绝对化用语清单。

源文件在 _shared/zy_media.py，打包时复制进 scripts/ 里已有同名文件的技能，不要在技能里单独改。
"""

from __future__ import annotations

import html
import json
import os
import re
import statistics
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 位置

CODEX_HOME = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
POINTER = Path(os.environ.get("ZHIYAN_ENV_HOME") or CODEX_HOME / "zhiyan-env") / "media_workspace.json"
PROFILE_DIR = "IP档案"
LIBRARY_DIR = "内容库"
PROFILE_FILES = ("profile.md", "style.md", "visual.json", "voice.md")


def default_workspace() -> Path:
    docs = Path.home() / "Documents"
    return (docs if docs.is_dir() else Path.home()) / "自媒体"


def remember_workspace(ws: Path) -> None:
    try:
        POINTER.parent.mkdir(parents=True, exist_ok=True)
        POINTER.write_text(json.dumps({"workspace": str(ws)}, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def find_workspace(given: str | None = None, must_exist: bool = True) -> Path:
    """工作区 = 放「IP档案」和「内容库」的文件夹。
    顺序：参数 → 环境变量 → 当前文件夹（及上级，在内容包里打开 Codex 也算）→ 上次用过的 → 默认位置。"""
    cands = []
    if given:
        p = Path(given).expanduser().resolve()
        if p.name == PROFILE_DIR:
            p = p.parent
        cands.append(p)
    if os.environ.get("ZHIYAN_MEDIA_HOME"):
        cands.append(Path(os.environ["ZHIYAN_MEDIA_HOME"]).expanduser())
    try:
        here = Path.cwd().resolve()
        cands += [up for up in (here, *here.parents) if (up / PROFILE_DIR).is_dir()][:1]
    except OSError:
        pass
    try:
        cands.append(Path(json.loads(POINTER.read_text(encoding="utf-8"))["workspace"]))
    except (OSError, ValueError, KeyError):
        pass
    cands.append(default_workspace())
    if given or not must_exist:
        return cands[0]
    for c in cands:
        if (c / PROFILE_DIR).is_dir():
            return c
    raise UserError(
        f"还没有 IP 档案。请先用 zhiyan-ip-profile 建档（默认放在 {default_workspace() / PROFILE_DIR}）；"
        "放在别处的，用 --workspace 指定档案所在的文件夹。")


def profile_dir(ws: Path) -> Path:
    return ws / PROFILE_DIR


CHARACTER_DIR = "形象"


def character_ref(ws: Path | None) -> tuple[Path, str]:
    """IP 形象定稿（zhiyan-ip-avatar pick 写进 visual.json 的 character）：(文件, 内容哈希)。
    只认 IP档案/形象/ 里的，免得把别的照片带进 AI 出图。"""
    pd = profile_dir(ws) if ws else None
    if not pd or not pd.is_dir():
        raise UserError("找不到 IP 档案：--with-me 要用 IP档案 里的形象定稿；档案在别处的加 --workspace")
    try:
        rel = str(json.loads((pd / "visual.json").read_text(encoding="utf-8")).get("character") or "").strip()
    except (OSError, ValueError, AttributeError):
        rel = ""
    if not rel:
        raise UserError("还没有 IP 形象：先用 zhiyan-ip-avatar 做形象并定稿（pick），再加 --with-me")
    p = (pd / rel).resolve()
    if p.parent != (pd / CHARACTER_DIR).resolve():  # 照片/ 里是本人真实照片，不能当参考图
        raise UserError(f"visual.json 的 character 只能是 IP档案/{CHARACTER_DIR}/ 里的定稿（zhiyan-ip-avatar pick 写的），不收别处的图")
    if not p.is_file():
        raise UserError(f"找不到形象定稿 {p}：用 zhiyan-ip-avatar 重新 pick")
    import hashlib
    return p, hashlib.sha256(p.read_bytes()).hexdigest()[:12]


def resolve_pack(arg: str) -> Path:
    """接受内容包文件夹，或包里的任一文件。"""
    p = Path(arg).expanduser().resolve()
    if p.is_file():
        p = p.parent
        if p.name in ("platforms", "images", "素材"):
            p = p.parent
    if not p.is_dir():
        raise UserError(f"找不到内容包：{arg}")
    return p


def find_workspace_of_pack(pack: Path) -> Path | None:
    for up in [pack.parent, *pack.parents]:
        if (up / PROFILE_DIR).is_dir():
            return up
    try:
        return find_workspace()
    except UserError:
        return None


def safe_name(s: str, limit: int = 24) -> str:
    s = re.sub(r"[\\/:*?\"<>|\r\n\t#%&{}$!'@+`=]", "", s).strip().strip(".")
    s = re.sub(r"\s+", "-", s)
    return s[:limit] or "未命名"


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


# ---------------------------------------------------------------- 读文件

TEXT_EXT = {".md", ".markdown", ".txt", ".text"}
HTML_EXT = {".html", ".htm", ".mhtml"}
DOCX_EXT = {".docx"}
READABLE = TEXT_EXT | HTML_EXT | DOCX_EXT
NOT_READ = {
    ".pdf": "PDF 不读取，请把正文复制进 .txt 或另存为 .docx",
    ".doc": "旧版 Word 请另存为 .docx",
    ".wps": "WPS 文档请另存为 .docx",
    ".pages": "Pages 文档请导出为 .docx",
}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _docx_text(path: Path) -> str:
    try:
        with zipfile.ZipFile(path) as z:
            root = ET.fromstring(z.read("word/document.xml"))
    except (zipfile.BadZipFile, KeyError, ET.ParseError) as e:
        raise UserError(f"{path.name} 打不开（{e}），可能正在 Word / WPS 里打开着，或文件已损坏") from None
    except PermissionError:
        raise UserError(f"{path.name} 打不开，可能正在 Word / WPS 里打开着，关掉后重试") from None
    paras = []
    for p in root.iter(W + "p"):
        if p.find(f".//{W}delText") is not None and p.find(f".//{W}t") is None:
            continue
        parts = []
        for el in p.iter():
            if el.tag == W + "t" and el.text:
                parts.append(el.text)
            elif el.tag in (W + "tab",):
                parts.append(" ")
            elif el.tag in (W + "br", W + "cr"):
                parts.append("\n")
        t = "".join(parts).strip()
        if t:
            paras.append(t)
    return "\n\n".join(paras)


_BLOCK_TAGS = re.compile(r"</?(p|div|section|br|h[1-6]|li|ul|ol|blockquote|tr|table|figure|figcaption)\b[^>]*>", re.I)


def _html_text(path: Path) -> str:
    s = read_text_file(path)
    s = re.sub(r"<(script|style|noscript)\b.*?</\1>", "", s, flags=re.S | re.I)
    m = re.search(r'id="js_content"[^>]*>(.*)', s, flags=re.S)  # 公众号文章另存的网页只取正文
    if m:
        s = m.group(1)
    s = _BLOCK_TAGS.sub("\n", s)
    s = re.sub(r"<[^>]+>", "", s)
    s = html.unescape(s).replace("\xa0", " ")
    lines = [ln.strip() for ln in s.splitlines()]
    return "\n\n".join(ln for ln in lines if ln)


def read_doc(path: Path) -> str:
    suf = path.suffix.lower()
    if suf in TEXT_EXT:
        return read_text_file(path)
    if suf in DOCX_EXT:
        return _docx_text(path)
    if suf in HTML_EXT:
        return _html_text(path)
    raise UserError(NOT_READ.get(suf, f"{path.name}：不支持的格式，请复制进 .txt"))


def collect_files(items: list[str]) -> tuple[list[Path], list[tuple[Path, str]]]:
    """展开文件和文件夹，返回（能读的，没读的及原因）。"""
    ok, skipped = [], []
    for it in items:
        p = Path(it).expanduser().resolve()
        if not p.exists():
            raise UserError(f"找不到：{it}")
        files = sorted(x for x in p.rglob("*") if x.is_file()) if p.is_dir() else [p]
        for f in files:
            if f.name.startswith((".", "~$")) or any(part.startswith(".") for part in f.relative_to(p.parent).parts[:-1]):
                continue
            if f.suffix.lower() in READABLE:
                ok.append(f)
            else:
                skipped.append((f, NOT_READ.get(f.suffix.lower(), "不是文字材料，没读")))
    seen, uniq = set(), []
    for f in ok:
        if f not in seen:
            seen.add(f)
            uniq.append(f)
    return uniq, skipped


# ---------------------------------------------------------------- 文字统计

_MD_MARK = re.compile(r"^\s{0,3}(#{1,6}\s+|>\s?|[-*+]\s+|\d+[.)、]\s+)|\*\*|__|`|!\[[^\]]*\]\([^)]*\)|\[([^\]]*)\]\([^)]*\)")
_SENT_END = re.compile(r"(?<=[。！？!?；;…])(?![”」』\"'）)])|(?<=[。！？!?][”」』\"'）)])|\n+")
_CJK = re.compile(r"[㐀-鿿豈-﫿]")
_EMOJI = re.compile("[\U0001F300-\U0001FAFF☀-➿\U0001F000-\U0001F2FF]")


def strip_md(text: str) -> str:
    out = []
    for ln in text.splitlines():
        ln = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", ln)
        ln = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", ln)
        ln = re.sub(r"^\s{0,3}(#{1,6}\s+|>\s?|[-*+]\s+(?=\S))", "", ln)
        ln = ln.replace("**", "").replace("__", "").replace("`", "")
        out.append(ln)
    return "\n".join(out)


def char_count(text: str) -> int:
    """按平台的算法数字数：去掉 Markdown 标记和空白，每个汉字、字母、数字、标点、表情都算 1。"""
    return len(re.sub(r"\s+", "", strip_md(text)))


def paragraphs(text: str) -> list[str]:
    return [p.strip() for p in re.split(r"\n\s*\n", strip_md(text)) if p.strip()]


def sentences(text: str) -> list[str]:
    out = []
    for para in paragraphs(text):
        for s in _SENT_END.split(para):
            s = s.strip()
            if len(re.sub(r"\W", "", s)) >= 2:
                out.append(s)
    return out


def body_len(s: str) -> int:
    return len(re.sub(r"[\s\W_]", "", s))


def cjk_ratio(text: str) -> float:
    t = re.sub(r"\s", "", text)
    return len(_CJK.findall(t)) / len(t) if t else 0.0


def emoji_count(text: str) -> int:
    return len(_EMOJI.findall(text))


def nfkc(s: str) -> str:
    return unicodedata.normalize("NFKC", s)


def canon(s: str) -> str:
    return "".join(c for c in nfkc(s).lower() if c.isalnum() and c != "_")


def placeholders(text: str) -> list[str]:
    return re.findall(r"【待填写[^】]*】", text)


# ---------------------------------------------------------------- 风格指标（ip-profile 算基线、写稿时对照，用同一套算法）

PARTICLES = "吧呢啊呀嘛哈啦哦呗"


def _pct(xs: list[float], q: float) -> float:
    if not xs:
        return 0.0
    xs = sorted(xs)
    k = min(len(xs) - 1, max(0, round(q * (len(xs) - 1))))
    return xs[k]


def measure(text: str) -> dict:
    sents = sentences(text)
    paras = paragraphs(text)
    n = max(char_count(text), 1)
    slen = [body_len(s) for s in sents]
    plen = [body_len(p) for p in paras]
    ends = Counter()
    for s in sents:
        t = s.rstrip("”」』\"'）) ")
        ends["！" if t.endswith(("！", "!")) else "？" if t.endswith(("？", "?")) else "…" if t.endswith(("…", "...")) else "。"] += 1
    k = 1000 / n
    return {
        "字数": n,
        "句数": len(sents),
        "段数": len(paras),
        "句长中位数": round(statistics.median(slen), 1) if slen else 0,
        "句长P90": round(_pct(slen, 0.9), 1),
        "段长中位数": round(statistics.median(plen), 1) if plen else 0,
        "感叹句占比": round(ends["！"] / len(sents), 3) if sents else 0,
        "问句占比": round(ends["？"] / len(sents), 3) if sents else 0,
        "每千字表情": round(emoji_count(text) * k, 2),
        "每千字我": round(len(re.findall(r"我(?!们)", text)) * k, 2),
        "每千字你": round(len(re.findall(r"[你您](?!们)", text)) * k, 2),
        "每千字语气词": round(len(re.findall(f"[{PARTICLES}](?=[，。！？!?~～\\s]|$)", text)) * k, 2),
        "中文占比": round(cjk_ratio(text), 3),
    }


# ---------------------------------------------------------------- 用语清单

@dataclass
class Phrase:
    rx: re.Pattern
    label: str
    fix: str


def _p(rx: str, label: str, fix: str) -> Phrase:
    return Phrase(re.compile(rx), label, fix)


# AI 腔：模型常用、真人写自媒体很少这样写的套话。作者旧文里本来就常用的，ip-profile 会记进 style.md 的「本人常用」，不再提示。
AI_TONE = [
    _p(r"在当今[^，。]{0,12}(时代|社会|世界)", "在当今……时代", "删掉，直接从具体的事说起"),
    _p(r"随着[^，。]{1,16}的(不断|快速|飞速|日益)?(发展|进步|普及)", "随着……的发展", "删掉铺垫，开头直接说事"),
    _p(r"在这个[^，。]{1,12}的时代", "在这个……的时代", "删掉，直接从具体的事说起"),
    _p(r"众所周知", "众所周知", "删掉"),
    _p(r"不可否认", "不可否认", "删掉"),
    _p(r"值得(注意|一提|关注)的是", "值得注意的是", "删掉，直接说那件事"),
    _p(r"综上所述|总而言之|总的来说|总结一下", "综上所述 / 总而言之", "结尾换成自己的一句话感受或一个行动建议"),
    _p(r"让我们(一起)?(来)?(看看|探讨|探索|深入)", "让我们一起来看看", "删掉，直接进入正题"),
    _p(r"深入(探讨|剖析|解析|浅出)", "深入探讨", "换成具体动作，如「拆开讲讲」"),
    _p(r"至关重要|不容忽视|举足轻重", "至关重要 / 不容忽视", "说清楚为什么重要，或删掉"),
    _p(r"赋能|抓手|闭环|底层逻辑|颗粒度|组合拳|打通", "赋能 / 抓手 / 闭环", "换成大白话"),
    _p(r"全方位|多维度|多层次|全链路", "全方位 / 多维度", "说具体是哪几个方面"),
    _p(r"不仅仅是[^，。]{1,20}更是", "不仅仅是……更是……", "只说更重要的那一半"),
    _p(r"无论是[^，。]{1,20}还是[^，。]{1,20}都", "无论是……还是……都", "拆开，各说一件具体的事"),
    _p(r"开启[^，。]{0,8}(新篇章|新征程|新时代)|扬帆起航|砥砺前行", "开启新篇章", "删掉口号"),
    _p(r"希望(本文|这篇文章|以上内容)(能)?对(你|您|大家)有所?帮助", "希望本文对你有所帮助", "换成具体的下一步建议或提问"),
    _p(r"首先[，,].{0,60}其次[，,].{0,60}最后[，,]", "首先……其次……最后", "改成小标题或自然过渡"),
    _p(r"(革命性|颠覆性|前所未有|划时代)的?", "革命性 / 前所未有", "用具体数字或对比代替形容词"),
    _p(r"作为一(个|名)[^，。]{1,12}[，,]我(深知|认为|觉得)", "作为一名……，我深知", "直接说观点"),
]

# 承诺数字和收入：平台不允许。
PROMISE = [
    _p(r"(涨|增|吸)粉\s*\d+|\d+\s*[万wW]?\s*粉丝?(不是梦|轻松|稳)", "承诺涨粉数字", "删掉；可以讲自己的真实经历，但不承诺别人能做到"),
    _p(r"月入\s*[过上]?\s*\d*\s*[万千wWkK]|年入\s*\d|日入\s*\d", "月入 / 年入", "删掉收入承诺"),
    _p(r"躺赚|被动收入|稳赚|暴富|财富自由|一夜爆红|快速起号|轻松变现", "躺赚 / 快速起号", "删掉"),
    _p(r"(?<![不没无])(?<!不能)(?<!无法)(?<!没法)(?<!不敢)(保证|包(?![括含装])|稳)你?[^，。！？\n]{0,6}?(涨粉|爆款|上热门|过审|变现|录用|中稿|发顶刊|发文章|发论文|毕业|上岸)", "保证效果", "删掉保证"),
]

# 绝对化用语：广告法禁止，在营销文案里尤其要避开；普通文章里出现也提醒一下。
ABSOLUTE = [
    _p(r"(全网|全国|全球|行业|业内|史上|销量)(第一|最)", "全网第一 / 史上最", "删掉，或换成可查证的具体数据"),
    _p(r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|先进)(?![^，。]{0,4}(之一|的时候|的办法是|的方式是))", "最好 / 最强", "换成具体对比，或加「之一」、说明范围"),
    _p(r"(唯一|顶级|极致|国家级|万能)(?!的?(方法|选择|办法)是)", "唯一 / 顶级 / 万能", "删掉或换成具体描述"),
    _p(r"100\s*[%％]\s*(有效|成功|通过|保证|录用)", "100% 有效", "删掉"),
]


def find_phrases(text: str, rules: list[Phrase], skip: set[str] = frozenset()) -> list[tuple[Phrase, str]]:
    out = []
    for r in rules:
        if r.label in skip:
            continue
        for m in r.rx.finditer(text):
            out.append((r, m.group(0)))
    return out


# ---------------------------------------------------------------- Markdown 小节

def sections(md: str) -> dict[str, str]:
    """## 标题 → 内容（不含下级以外的其他二级标题）。"""
    out, cur, buf = {}, None, []
    for ln in md.splitlines():
        m = re.match(r"^##\s+(.+?)\s*$", ln)
        if m:
            if cur is not None:
                out[cur] = "\n".join(buf).strip()
            cur, buf = m.group(1).strip(), []
        elif cur is not None:
            buf.append(ln)
    if cur is not None:
        out[cur] = "\n".join(buf).strip()
    return out


def find_section(secs: dict[str, str], *names: str) -> str | None:
    for k, v in secs.items():
        if any(n in k for n in names):
            return v
    return None


def bullet_items(block: str | None) -> list[str]:
    if not block:
        return []
    return [re.sub(r"^\s*[-*+]\s+", "", ln).strip() for ln in block.splitlines() if re.match(r"^\s*[-*+]\s+\S", ln)]


def label_items(block: str | None, key: str) -> list[str]:
    """「- 不写：A、B」这一行冒号后的内容，加上它下面缩进的子项（「- 不写：」后换行分条、「另外：」后分条都算）。"""
    out: list[str] = []
    lines = (block or "").splitlines()
    for i, ln in enumerate(lines):
        if ln[:1] in " \t" or "：" not in ln:
            continue
        label, rest = ln.split("：", 1)
        if key not in label or "待填写" in ln:
            continue
        rest = re.sub(r"[。；;]?\s*另外\s*[：:]?\s*$", "", rest.strip()).strip().rstrip("。；;")
        if rest:
            out.append(rest)
        for sub in lines[i + 1:]:
            if not sub.strip():
                continue
            if sub[:1] not in " \t":
                break
            s = re.sub(r"^\s*[-*+]\s+", "", sub).strip().rstrip("。；;")
            if s and "待填写" not in s:
                out.append(s)
    return list(dict.fromkeys(out))


def strip_comments(md: str) -> str:
    return re.sub(r"<!--.*?-->", "", md, flags=re.S)


BASELINE_START = "<!-- 基线 开始：由程序生成，不要手改 -->"
BASELINE_END = "<!-- 基线 结束 -->"


def read_baseline(style_md: str) -> dict:
    m = re.search(re.escape(BASELINE_START) + r"(.*?)" + re.escape(BASELINE_END), style_md, flags=re.S)
    if not m:
        return {}
    j = re.search(r"```json\s*(\{.*?\})\s*```", m.group(1), flags=re.S)
    try:
        return json.loads(j.group(1)) if j else {}
    except ValueError:
        return {}


def style_banned(style_md: str) -> list[str]:
    """style.md「禁用表达」里每条的词（取「→」「：」前面的部分，「/」分隔多个）。"""
    sec = find_section(sections(strip_comments(style_md)), "禁用")
    words = []
    for it in bullet_items(sec):
        head = re.split(r"\s*(?:→|->|：|:|（|\()", it, maxsplit=1)[0]
        for w in re.split(r"\s*[/／、]\s*", head):
            w = w.strip().strip("「」“”\"'")
            if w and "待填写" not in w and len(w) <= 20:
                words.append(w)
    return words


def style_own_phrases(style_md: str) -> set[str]:
    """基线里记录的作者本人常用、不当成 AI 腔的条目。"""
    return set(read_baseline(style_md).get("本人常用的AI腔条目", []))
