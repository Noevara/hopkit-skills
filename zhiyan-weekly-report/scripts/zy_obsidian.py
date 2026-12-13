"""把结果写成 Obsidian 笔记：YAML 属性、[[双链]]、标签、安全文件名、PDF 和 Zotero 跳转链接。

再次生成时不覆盖用户写的东西：
- 「## 我的笔记」标题以下归用户，原样保留；
- 标题以上是程序生成的，用户改过（和上次写出的不一样）就整篇不动，报出来；
- 用户在属性里加的项保留，tags 取并集。
上次写出的内容记在笔记文件夹的 .zy-notes.json（Obsidian 不显示以点开头的文件）。
"""
from __future__ import annotations

import hashlib
import json
import re
import time
from pathlib import Path

MINE = "## 我的笔记"
STATE = ".zy-notes.json"
_BAD = re.compile(r'[\[\]#^|\\/:*?"<>\x00-\x1f]')
_MINE_RE = re.compile(r"^## 我的笔记[ \t]*$", re.M)
_CJK = re.compile(r"[㐀-鿿]")


def safe_name(s, n: int = 80) -> str:
    """能当 Obsidian 笔记名的文件名：去掉 [ ] # ^ | 和系统不允许的字符。"""
    s = _BAD.sub(" ", str(s or ""))
    s = re.sub(r"\s+", " ", s).strip(" .")
    if len(s) > n:
        cut = s[:n]
        if re.match(r"[A-Za-z0-9]{2}", s[n - 1:n + 1]) and " " in cut[n // 2:]:
            cut = cut[:cut.rindex(" ")]
        s = cut
    return s.rstrip(" .") or "未命名"


def tag(s) -> str:
    """Obsidian 标签：只留文字、数字、_ - /，纯数字的不算标签。"""
    s = re.sub(r"[^\w/\-]+", "_", str(s or "").strip()).strip("_/")
    return "" if not s or re.fullmatch(r"[\d_/\-]+", s) else s


def cite(authors: list, year) -> str:
    """Biswas（2021）/ 张三等（2020）/ Smith & Lee（2019）"""
    names = [str(a).strip() for a in authors or [] if str(a).strip()]
    y = year or "n.d."
    if not names:
        return f"佚名（{y}）"
    first = names[0]
    cjk = _CJK.search(first)
    sur = first if cjk else (first.split(",")[0].strip() if "," in first else first.split()[-1])
    if len(names) == 1:
        return f"{sur}（{y}）"
    if len(names) == 2 and not cjk:
        b = names[1]
        return f"{sur} & {b.split(',')[0].strip() if ',' in b else b.split()[-1]}（{y}）"
    return f"{sur}{'等' if cjk else ' 等'}（{y}）"


def one_line(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip()


def quote(text) -> list[str]:
    """引用块：每行前加「> 」。"""
    return [f"> {ln}" if ln.strip() else ">" for ln in str(text or "").strip().splitlines()]


def zotero_item(key: str, group_id=None) -> str:
    return f"zotero://select/{f'groups/{group_id}' if group_id else 'library'}/items/{key}"


def zotero_pdf(att_key: str, group_id=None, page=None) -> str:
    url = f"zotero://open-pdf/{f'groups/{group_id}' if group_id else 'library'}/items/{att_key}"
    return url + (f"?page={page}" if page else "")


# ---------------------------------------------------------------- YAML 属性

def _scalar(v) -> str:
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return str(v)
    return json.dumps(str(v), ensure_ascii=False)   # JSON 字符串就是合法的 YAML 双引号字符串


def frontmatter(d: dict, extra: list[list[str]] | None = None) -> str:
    L = ["---"]
    for k, v in d.items():
        if isinstance(v, (list, tuple)):
            v = [x for x in v if str(x).strip()]
            if v:
                L.append(f"{k}:")
                L += [f"  - {_scalar(x)}" for x in v]
        elif v not in (None, ""):
            L.append(f"{k}: {_scalar(v)}")
    for block in extra or []:
        L += block
    L.append("---")
    return "\n".join(L) + "\n"


def split_note(text: str) -> tuple[str, str]:
    """（属性那几行，正文）。没有属性时第一项是空串。"""
    text = text.replace("\r\n", "\n")
    if text.startswith("---\n"):
        end = text.find("\n---", 4)
        if end != -1:
            nl = text.find("\n", end + 4)
            return text[4:end], text[nl + 1:] if nl != -1 else ""
    return "", text


def _blocks(fm: str) -> list[tuple[str, list[str]]]:
    out = []
    for ln in fm.splitlines():
        m = re.match(r"^([^\s#\-][^:]*):(.*)$", ln)
        if m:
            out.append((m.group(1).strip().strip("'\""), [ln]))
        elif out:
            out[-1][1].append(ln)
    return out


def _list_items(lines: list[str]) -> list[str]:
    first = lines[0].split(":", 1)[1].strip()
    vals = []
    if first.startswith("["):
        vals = first.strip("[]").split(",")
    elif first:
        vals = re.split(r"[,\s]+", first)
    vals += [re.sub(r"^\s*-\s*", "", ln) for ln in lines[1:] if re.match(r"^\s*-\s", ln)]
    return [v.strip().strip("'\"").lstrip("#") for v in vals if v.strip().strip("'\"").lstrip("#")]


# ---------------------------------------------------------------- 读笔记（逐行转成普通文字，行数不变，行号要和原文件对得上）

_IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".webp", ".heic"}
EMBED = re.compile(r"!\[\[([^\]|#^]+)(?:[#^][^\]|]*)?(?:\|[^\]]*)?\]\]")
WIKI = re.compile(r"\[\[([^\]|]*)(?:\|([^\]]*))?\]\]")
CALLOUT = re.compile(r"^(\s*(?:[-*+]\s+)?>\s*)\[!([\w-]+)\][+-]?\s*", re.M)


def _wiki_text(m: re.Match) -> str:
    if m.group(2):
        return m.group(2)
    t = m.group(1)
    page, _, sub = t.partition("#")
    sub = sub.lstrip("^")
    return " > ".join(x for x in (page, sub) if x)


def obsidian_lines(text: str) -> list[str]:
    """[[笔记|别名]] → 别名，![[图.png]] → 〔图片：图.png〕，> [!note] → > 【note】，去掉 %%注释%%、==高亮== 记号和 ^块编号，
    开头的属性区（--- 之间）变成空行。"""
    out, comment = [], False
    lines = text.splitlines()
    fm_end = -1
    if lines and lines[0].strip() == "---":
        fm_end = next((i for i in range(1, len(lines)) if lines[i].strip() in ("---", "...")), -1)
    for i, ln in enumerate(lines):
        if i <= fm_end:
            out.append("")
            continue
        if "%%" in ln:
            kept = []
            for i, part in enumerate(ln.split("%%")):
                if i:
                    comment = not comment
                if not comment:
                    kept.append(part)
            ln = "".join(kept)
        elif comment:
            ln = ""
        ln = EMBED.sub(lambda m: f"〔{'图片' if Path(m.group(1)).suffix.lower() in _IMAGE_EXT else '嵌入'}：{m.group(1).strip()}〕", ln)
        ln = WIKI.sub(_wiki_text, ln)
        ln = CALLOUT.sub(lambda m: f"{m.group(1)}【{m.group(2)}】", ln)
        ln = re.sub(r"==([^=\n]+)==", r"\1", ln)
        ln = re.sub(r"\s\^[A-Za-z0-9-]+$", "", ln)
        out.append(ln)
    return out


# ---------------------------------------------------------------- 写笔记

def find_vault(p: Path) -> Path | None:
    for d in [p, *p.parents]:
        if (d / ".obsidian").is_dir():
            return d
    return None


def target(folder, default_sub: str) -> Path:
    """给的是笔记库根目录（里面有 .obsidian）时，建一个子文件夹放；给的是库里的文件夹就直接放。"""
    p = Path(folder).expanduser().resolve()
    if (p / ".obsidian").is_dir():
        p = p / safe_name(default_sub, 60)
    return p


def _h(s: str) -> str:
    return hashlib.sha1(s.replace("\r\n", "\n").strip().encode("utf-8")).hexdigest()


class Notes:
    def __init__(self, folder: Path):
        self.folder = Path(folder)
        self.vault = find_vault(self.folder)
        self.folder.mkdir(parents=True, exist_ok=True)
        try:
            self.state = json.loads((self.folder / STATE).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.state = {}
        self.state.setdefault("notes", {})
        self.done: dict[str, list] = {"新建": [], "更新": [], "未变": [], "跳过": []}

    def link(self, name: str, alias: str = "", in_table: bool = False) -> str:
        t = name
        if self.vault:
            try:
                t = (self.folder / name).relative_to(self.vault).as_posix()
            except ValueError:
                pass
        sep = "\\|" if in_table else "|"
        return f"[[{t}{sep}{alias}]]" if alias and alias != name else f"[[{t}]]"

    def pdf(self, path: Path | None, page=None, text: str = "", zotero: tuple | None = None) -> str:
        """PDF 链接：在笔记库里的用 Obsidian 自带阅读器（能跳到页）；不在库里的，从 Zotero 来的用 Zotero 打开，
        否则用系统默认程序打开（跳不到页）。zotero=（附件编号, 群组编号）。"""
        text = text or (f"第 {page} 页" if page else "打开 PDF")
        if path and self.vault:
            try:
                rel = Path(path).resolve().relative_to(self.vault).as_posix()
                return f"[[{rel}{f'#page={page}' if page else ''}|{text}]]"
            except ValueError:
                pass
        if zotero and zotero[0]:
            return f"[{text}]({zotero_pdf(zotero[0], zotero[1], page)})"
        if path and not page:
            return f"[{text}]({Path(path).resolve().as_uri()})"
        return text

    def write(self, name: str, fm: dict, body: str, mine: str = "") -> str:
        """写一篇。mine 是第一次生成时放在「我的笔记」下面的初始内容（之后归用户）。"""
        path = self.folder / f"{name}.md"
        gen = body.rstrip() + "\n"
        user = f"{MINE}\n\n{mine.strip()}\n" if mine.strip() else f"{MINE}\n\n"
        extra = []
        status = "新建"
        if path.exists():
            old_fm, rest = split_note(path.read_text(encoding="utf-8", errors="replace"))
            m = _MINE_RE.search(rest)
            above = rest[:m.start()] if m else rest
            prev = self.state["notes"].get(name)
            if not prev:
                self.done["跳过"].append((name, "笔记库里已有同名笔记，不是这里生成的"))
                return "跳过"
            if _h(above) != prev:
                self.done["跳过"].append((name, f"「{MINE[3:]}」以上的内容你改过，没覆盖"))
                return "跳过"
            if m:
                user = rest[m.start():]
            mine_keys = set(fm)
            for k, lines in _blocks(old_fm):
                if k == "tags" and "tags" in fm:
                    fm["tags"] = list(dict.fromkeys(list(fm["tags"]) + _list_items(lines)))
                elif k not in mine_keys:
                    extra.append(lines)
            status = "更新"
        text = frontmatter(fm, extra) + "\n" + gen + "\n" + user
        if path.exists() and path.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n") == text:
            status = "未变"
        else:
            path.write_text(text, encoding="utf-8")
        self.state["notes"][name] = _h(gen)
        self.done[status].append(name)
        return status

    def save(self):
        self.state["updated"] = time.strftime("%Y-%m-%dT%H:%M:%S")
        (self.folder / STATE).write_text(json.dumps(self.state, ensure_ascii=False, indent=1), encoding="utf-8")

    def report(self) -> str:
        d = self.done
        L = [f"Obsidian 笔记在「{self.folder}」：新建 {len(d['新建'])} 篇，更新 {len(d['更新'])} 篇，没变 {len(d['未变'])} 篇"
             + (f"，没动 {len(d['跳过'])} 篇" if d["跳过"] else "") + "。"]
        for name, why in d["跳过"]:
            L.append(f"  没动「{name}」：{why}。要按新内容重写，把这篇删掉（或改名）再跑一次；"
                     f"自己的想法写在「{MINE[3:]}」下面，下次不会被覆盖")
        if not self.vault:
            L.append("  提示：这个文件夹不在 Obsidian 笔记库里，要在 Obsidian 里「打开文件夹作为库」，或者把它挪进你的笔记库。")
        return "\n".join(L)


def unique(names: list[str]) -> list[str]:
    """同一批里重名的，后面加（2）（3）。"""
    seen: dict[str, int] = {}
    out = []
    for n in names:
        k = n.lower()
        seen[k] = seen.get(k, 0) + 1
        out.append(n if seen[k] == 1 else f"{n}（{seen[k]}）")
    return out
