"""读 EndNote 个人图书馆（只读）。

  EndNoteLibrary(路径)     路径可以是 xxx.enl、xxx.Data 文件夹、装着库的文件夹，或学员发来的 xxx.enlx 压缩包
  lib.groups / lib.sets    组（自定义组、智能组）和组集，按 EndNote 左栏的顺序
  lib.tags                 标签（EndNote 20 以后才有）
  lib.items(记录编号们)     转成 zy_zotero 的 Item：题录、作者、标签、附件（实际文件路径）、PDF 里的高亮批注、笔记

库的结构（EndNote 2025 实测，见 FORMAT.md）：
- xxx.enl 就是 SQLite，存盘后和 xxx.Data/sdb/sdb.eni 一样；EndNote 开着时可能还没写回 .enl，所以优先读 sdb.eni。
  不管读哪个，都先复制到临时目录再打开，原库一个字节都不碰。
- 附件：file_res 表，file_type 1 = 拷进 xxx.Data/PDF/ 的（路径相对），2 = 链接到原位置的绝对路径。
- 组：groups 表，spec 是 XML（名字、TYPE;3 自定义组、TYPE;4 智能组、TYPE;6 在线检索），members 是记录编号列表。
- 组集：misc 表 code 17（每个组集一行 XML），code 18（组集顺序）。
- 标签：tag_groups（定义）+ tag_members（记录 → 标签编号）。
- .enlx 是普通 zip，根目录是 xxx.enl、PDF/、sdb/（没有 .Data 这一层）。
"""
from __future__ import annotations

import ctypes
import os
import re
import shutil
import sqlite3
import struct
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path, PureWindowsPath

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import zy_zotero as zz  # noqa: E402
from zy_zotero import CJK, Annotation, Attachment, Creator, Item  # noqa: E402
from zy_tmp import make_tmp  # noqa: E402


class EndNoteError(zz.ZoteroError):
    """给用户看的错误（zy_zotero 的函数抛的 ZoteroError 也一起接住）。"""


HOME = Path.home()
ENLX_MAX_BYTES = 4 << 30       # 解压出来合计不超过 4 GB
ENLX_MAX_MEMBERS = 200000

# EndNote 文献类型编号 → （中文名，对应的 Zotero 类型）。Zotero 类型给 RIS / BibTeX / 改名规则用。
REF_TYPES = {
    0: ("期刊文献", "journalArticle"), 1: ("书籍", "book"), 2: ("学位论文", "thesis"),
    3: ("会议录文献", "conferencePaper"), 4: ("个人通信", "letter"), 5: ("报纸文章", "newspaperArticle"),
    6: ("计算机程序", "computerProgram"), 7: ("书籍章节", "bookSection"), 8: ("杂志文章", "magazineArticle"),
    9: ("编著", "book"), 10: ("报告", "report"), 11: ("地图", "map"), 12: ("视听材料", "film"),
    13: ("艺术作品", "artwork"), 15: ("专利", "patent"), 16: ("网页", "webpage"), 17: ("法案", "bill"),
    18: ("案例", "case"), 19: ("听证", "hearing"), 20: ("稿件", "manuscript"), 21: ("电影或广播作品", "film"),
    22: ("成文法令", "statute"), 25: ("附图", "document"), 26: ("图表", "document"), 27: ("方程式", "document"),
    28: ("电子文献", "journalArticle"), 29: ("电子图书", "book"), 30: ("在线数据库", "webpage"),
    31: ("通用", "document"), 32: ("政府文件", "report"), 33: ("会议文件", "conferencePaper"),
    34: ("在线多媒体", "webpage"), 35: ("古典作品", "book"), 36: ("法律法规", "statute"),
    37: ("未出版著作", "manuscript"), 38: ("古籍", "book"), 39: ("词典", "dictionaryEntry"),
    40: ("百科全书", "encyclopediaArticle"), 41: ("基金授权", "document"), 42: ("聚合数据库", "webpage"),
    43: ("博客", "blogPost"), 44: ("目录", "document"), 45: ("手册", "book"), 46: ("丛刊", "book"),
    47: ("标准", "standard"), 48: ("数据集", "dataset"), 49: ("电子图书章节", "bookSection"),
    50: ("音乐", "audioRecording"), 51: ("播客", "podcast"), 52: ("新闻稿", "document"),
    53: ("访谈", "interview"), 54: ("论坛", "forumPost"), 55: ("社交媒体", "forumPost"),
    56: ("电视剧集", "tvBroadcast"), 57: ("多媒体应用", "computerProgram"),
}

# EndNote 的「副标题」(secondary_title) 在不同类型下是期刊名、会议名、书名……；转成 Zotero 对应的字段名
SECONDARY_FIELD = {"journalArticle": "publicationTitle", "magazineArticle": "publicationTitle",
                   "newspaperArticle": "publicationTitle", "conferencePaper": "proceedingsTitle",
                   "bookSection": "bookTitle", "encyclopediaArticle": "encyclopediaTitle",
                   "dictionaryEntry": "dictionaryTitle", "blogPost": "blogTitle", "forumPost": "forumTitle"}
# 「出版商」在学位论文里是大学，在报告里是机构
PUBLISHER_FIELD = {"thesis": "university", "report": "institution"}

# 检查「缺期刊」时，各类型在 EndNote 里那一栏叫什么（中文界面）
SOURCE_LABEL = {0: ("secondary_title", "期刊"), 3: ("secondary_title", "会议名称"), 7: ("secondary_title", "书籍标题"),
                2: ("publisher", "大学"), 28: ("secondary_title", "期刊")}

_RADICAL = str.maketrans("⻄⻚⻅⻓⻔⻛⻜⻢⻥⻦⻨⻩⻬⻮⻰⻳⻋⻉⻝⻘", "西页见长门风飞马鱼鸟麦黄齐齿龙龟车贝食青")


def _fold_ch(ch: str) -> str:
    o = ord(ch)
    if 0x2E80 <= o <= 0x2FDF or 0xF900 <= o <= 0xFAFF or 0xFB00 <= o <= 0xFB06:
        return unicodedata.normalize("NFKC", ch)
    return ch


def fold(s: str) -> str:
    """PDF 里抽出来的字常是康熙部首、部首补充（⼈⼒⾼⻚）、连字（ﬁ），看着一样但不是同一个字，换回常用字。
    只换这几类，中文的全角标点（，：）保持原样。"""
    return "".join(_fold_ch(ch) for ch in (s or "").translate(_RADICAL))


# ---------------------------------------------------------------- 数据结构

@dataclass
class Group:
    id: int
    guid: str
    name: str
    kind: str              # custom 自定义组 / smart 智能组
    members: list[int]
    query: str = ""        # 智能组的检索条件（EndNote 存的 FlatQuery）
    set_name: str = ""     # 所在组集
    path: str = ""         # 「组集/组名」


@dataclass
class GroupSet:
    guid: str
    name: str
    groups: list[int] = field(default_factory=list)


@dataclass
class Tag:
    id: int
    name: str
    color: str


# ---------------------------------------------------------------- 找库

def find_libraries(roots: list[Path] | None = None, depth: int = 3) -> list[Path]:
    """在「文稿 / 桌面 / 下载」三层以内找 .enl 和 .enlx（.Data 文件夹里面不找）。"""
    roots = roots or [HOME / "Documents", HOME / "Desktop", HOME / "Downloads", HOME / "OneDrive" / "Documents",
                      HOME / "OneDrive" / "文档", HOME / "文档", HOME / "桌面"]
    out, seen = [], set()
    for root in roots:
        if not root.is_dir():
            continue
        stack = [(root, 0)]
        while stack:
            d, lv = stack.pop()
            try:
                entries = sorted(d.iterdir(), key=lambda p: p.name.lower())
            except OSError:
                continue
            for p in entries:
                n = p.name
                if n.startswith("."):
                    continue
                try:
                    if p.is_dir():
                        if lv + 1 < depth and not n.lower().endswith(".data") and n not in ("node_modules", "Library"):
                            stack.append((p, lv + 1))
                    elif n.lower().endswith((".enl", ".enlx")):
                        k = os.path.normcase(str(p.resolve()))
                        if k not in seen:
                            seen.add(k)
                            out.append(p)
                except OSError:
                    continue
    return out


def _lib_label(p: Path) -> str:
    try:
        return "~/" + p.relative_to(HOME).as_posix()
    except ValueError:
        return str(p)


def distinct_libraries(hits: list[Path]) -> list[Path]:
    """同一个文件夹里有同名的 .enl 和 .enlx（自己压缩出来的那份），算同一个库，用 .enl。"""
    enl = [h for h in hits if h.suffix.lower() == ".enl"]
    names = {h.with_suffix("").as_posix().lower() for h in enl}
    return enl + [h for h in hits if h.suffix.lower() == ".enlx" and h.with_suffix("").as_posix().lower() not in names]


def resolve_library(path: str | os.PathLike | None) -> Path:
    """用户给的路径（或不给）→ 一个 .enl 或 .enlx。找不到、找到好几个时抛 EndNoteError 并列出候选。"""
    if path:
        p = Path(path).expanduser()
        if not p.exists():
            raise EndNoteError(f"找不到「{path}」。请把 EndNote 库文件（.enl）或压缩包（.enlx）的完整路径发给我")
        if p.is_dir():
            if p.name.lower().endswith(".data"):
                enl = p.with_name(p.name[:-5] + ".enl")
                if enl.is_file():
                    return enl
                if (p / "sdb" / "sdb.eni").is_file():
                    return p
            hits = find_libraries([p], depth=2)
            if not hits:
                raise EndNoteError(f"「{p.name}」里没有 EndNote 库（.enl 或 .enlx）")
            if len(hits) > 1:
                raise EndNoteError(f"「{p.name}」里有 {len(hits)} 个 EndNote 库，不知道用哪个：\n"
                                   + "\n".join(f"  - {_lib_label(h)}" for h in hits[:20])
                                   + "\n请用 --library 写其中一个的完整路径再跑。")
            return hits[0]
        if p.suffix.lower() not in (".enl", ".enlx"):
            raise EndNoteError(f"「{p.name}」不是 EndNote 库。要的是 .enl 文件（旁边有同名的 .Data 文件夹）或 .enlx 压缩包")
        return p
    hits = find_libraries()
    if not hits:
        raise EndNoteError("在「文稿」「桌面」「下载」里没找到 EndNote 库（.enl）。请在 EndNote 里看一下库存在哪"
                           "（窗口标题就是库名，Mac 上按住 ⌘ 点标题能看到路径；Windows 在「文件 → 打开最近的文件」里看），"
                           "把 .enl 的完整路径发给我，加 --library 再跑")
    hits = distinct_libraries(hits)
    if len(hits) > 1:
        raise EndNoteError(f"找到 {len(hits)} 个 EndNote 库，不知道用哪个：\n"
                           + "\n".join(f"  - {_lib_label(h)}" for h in hits[:30])
                           + ("\n  ……" if len(hits) > 30 else "")
                           + "\n请问用户用的是哪个，加 --library \"路径\" 再跑。")
    return hits[0]


# ---------------------------------------------------------------- 读库

def _xml(s: str):
    try:
        return ET.fromstring(s)
    except ET.ParseError:
        return None


def _members(blob) -> list[int]:
    if not blob or len(blob) < 8:
        return []
    n = struct.unpack_from("<I", blob, 4)[0]
    n = min(n, (len(blob) - 8) // 4)
    return list(struct.unpack_from(f"<{n}I", blob, 8))


def _multi(s: str) -> list[str]:
    """EndNote 的多值字段（作者、关键词、网址）用回车分隔。"""
    return [x.strip() for x in re.split(r"[\r\n]+", s or "") if x.strip()]


def split_name(name: str, role: str) -> Creator:
    """「姓, 名」→ Creator；没有逗号的（机构、中文全名、挤在一起的几个人）整个放进 last。"""
    if "," in name and not re.search(r"[;；，、]", name):
        last, first = name.split(",", 1)
        last, first = last.strip(), first.strip()
        if last and first:
            return Creator(last, first, False, role)
    return Creator(name.strip(), "", True, role)


class EndNoteLibrary:
    """和 zy_zotero.Library 用法相近：with EndNoteLibrary(路径) as lib: …"""

    export = True     # 给 zy_zotero 的函数看：不是本机 Zotero（不要生成 zotero:// 链接，不写回 Zotero）

    def __init__(self, path: str | os.PathLike | None = None):
        self.source = resolve_library(path)
        self.enlx = self.source.suffix.lower() == ".enlx"
        self.prefs, self.version, self.group_ids, self.libraries = {}, "", {}, {1: "EndNote"}
        self.collections: dict = {}
        self.db = None
        self._tmp = make_tmp("zy-endnote-")
        self._ann_cache: dict[str, list[Annotation]] = {}
        try:
            if self.enlx:
                self._unpack()
            else:
                self._locate()
            self.db = self._open()
            self._load_meta()
        except Exception:
            self.close()
            raise

    # ---- 打开 ----

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()

    def close(self):
        if self.db is not None:
            self.db.close()
            self.db = None
        shutil.rmtree(self._tmp, ignore_errors=True)

    @property
    def dir(self) -> str:
        return str(self.source)

    @property
    def name(self) -> str:
        return self.source.stem if self.source.suffix else self.source.name

    def _locate(self):
        """本机的库：xxx.enl + xxx.Data/。"""
        if self.source.is_dir():               # 给的是只有 .Data 的文件夹
            self.data_dir, self.enl = self.source, None
        else:
            self.enl = self.source
            self.data_dir = self.source.with_name(self.source.stem + ".Data")
        self.sdb = self.data_dir / "sdb" / "sdb.eni"
        if not self.data_dir.is_dir():
            self.data_dir = None
        if not (self.sdb and self.sdb.is_file()) and not self.enl:
            raise EndNoteError(f"「{self.source}」里没有 sdb/sdb.eni，不是完整的 EndNote 库")

    def _unpack(self):
        """.enlx：解到临时目录（PDF 只解出要用的，其他都解），不在原位置解压，免得盖掉同名的库。"""
        try:
            zf = zipfile.ZipFile(self.source)
        except (zipfile.BadZipFile, OSError):
            raise EndNoteError(f"「{self.source.name}」打不开，可能没传完整。请对方在 EndNote 里重新"
                               "「文件 → 压缩个人图书馆 (.enlx)」再发一次") from None
        root = self._tmp / "enlx"
        root.mkdir()
        with zf:
            infos = zf.infolist()
            if len(infos) > ENLX_MAX_MEMBERS:
                raise EndNoteError("压缩包里的文件太多，不像是 EndNote 的 .enlx")
            total = 0
            names = []
            for i in infos:
                name = zz._zip_name(i).replace("\\", "/")
                if i.is_dir() or name.startswith("__MACOSX/") or "/._" in "/" + name:
                    continue
                parts = [x for x in name.split("/") if x not in ("", ".")]
                if not parts or ".." in parts or re.match(r"^[A-Za-z]:", parts[0]):
                    continue
                if (i.external_attr >> 16) & 0o170000 == 0o120000:   # 符号链接不解
                    continue
                total += i.file_size
                if total > ENLX_MAX_BYTES:
                    raise EndNoteError("压缩包解开超过 4 GB，太大了。请对方只把要用的组导出成新库再压缩")
                dst = root.joinpath(*parts)
                dst.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(i) as src, open(dst, "wb") as out:
                    shutil.copyfileobj(src, out, 1 << 20)
                names.append("/".join(parts))
        # 根目录是 xxx.enl + PDF/ + sdb/；有的人自己压缩时会多套一层文件夹，或带上 xxx.Data
        sdbs = sorted(p for p in root.rglob("sdb.eni") if p.parent.name == "sdb")
        enls = sorted(root.rglob("*.enl"))
        if not sdbs and not enls:
            raise EndNoteError(f"「{self.source.name}」里没有 EndNote 库（.enl 或 sdb/sdb.eni），不是 EndNote 的压缩个人图书馆")
        if len({p.parent.parent for p in sdbs}) > 1 or len(enls) > 1:
            raise EndNoteError(f"「{self.source.name}」里有不止一个 EndNote 库，一次发一个")
        self.sdb = sdbs[0] if sdbs else None
        self.enl = enls[0] if enls else None
        self.data_dir = self.sdb.parent.parent if self.sdb else None

    def _open(self) -> sqlite3.Connection:
        cands = [p for p in (self.sdb, self.enl) if p and p.is_file()]
        # 存盘后 .enl 和 sdb.eni 一样；不一样时取新的那个（EndNote 开着时 sdb.eni 先更新）
        cands.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        last = None
        for src in cands:
            dst = self._tmp / f"lib{len(list(self._tmp.glob('lib*')))}.sqlite"
            try:
                shutil.copyfile(src, dst)
            except OSError as e:
                last = EndNoteError(f"库文件复制不出来（{e.__class__.__name__}）。请先关掉 EndNote 再跑一次")
                continue
            try:
                db = sqlite3.connect(f"file:{dst.as_posix()}?mode=ro", uri=True)
                db.execute("select count(*) from refs").fetchone()
                return db
            except sqlite3.DatabaseError:
                last = EndNoteError(f"「{src.name}」读不出来：不是 EndNote 20 以后的库（EndNote X9 及更早的库请先用新版"
                                    "EndNote 打开一次），或者文件已损坏")
        raise last or EndNoteError(f"「{self.source.name}」旁边没有 .Data 文件夹，也读不到 .enl")

    def _q(self, sql: str, args=()):
        return self.db.execute(sql, args).fetchall()

    def _has_table(self, name: str) -> bool:
        return bool(self._q("select 1 from sqlite_master where name=?", (name,)))

    def _cols(self, table: str) -> set[str]:
        return {r[1] for r in self._q(f"pragma table_info({table})")}

    # ---- 组、组集、标签 ----

    def _load_meta(self):
        self.ref_cols = self._cols("refs")
        has_trash = "trash_state" in self.ref_cols
        rows = self._q("select id, " + ("trash_state" if has_trash else "0") + " from refs")
        self.live = sorted(r[0] for r in rows if not r[1])
        self.trash = sorted(r[0] for r in rows if r[1])
        live = set(self.live)

        self.groups: dict[int, Group] = {}
        by_guid: dict[str, int] = {}
        if self._has_table("groups"):
            for gid, spec, blob in self._q("select group_id, spec, members from groups order by group_id"):
                x = _xml(spec or "")
                if x is None:
                    continue
                rules = [r.text or "" for r in x.iter("rule")]
                kind = "smart" if "TYPE;4" in rules else "custom" if "TYPE;3" in rules else ""
                if not kind:
                    continue      # 在线检索连接（TYPE;6）、复合组等不管
                q = next((r[7:] for r in rules if r.startswith("SEARCH;")), "")
                m = re.search(r"<FlatQuery>(.*?)</FlatQuery>", q, re.S)
                g = Group(gid, (x.findtext("ids/id") or "").strip(), (x.findtext("ids/name") or "").strip() or f"组{gid}",
                          kind, [i for i in _members(blob) if i in live],
                          (m[1] if m else "").replace("&apos;", "'").replace("&quot;", '"'))
                self.groups[gid] = g
                by_guid[g.guid] = gid

        self.sets: list[GroupSet] = []
        if self._has_table("misc"):
            sets = {}
            for (val,) in self._q("select value from misc where code=17 order by subcode"):
                x = _xml(val or "")
                if x is None:
                    continue
                s = GroupSet((x.findtext("ids/id") or "").strip(), (x.findtext("ids/name") or "").strip(),
                             [by_guid[m.text.strip()] for m in x.iter("member") if m.text and m.text.strip() in by_guid])
                sets[s.guid] = s
            order = []
            for (val,) in self._q("select value from misc where code=18"):
                x = _xml(val or "")
                if x is not None:
                    order += [s.text.strip() for s in x.iter("set") if s.text]
            self.sets = [sets[g] for g in order if g in sets] + [s for g, s in sets.items() if g not in order]
        in_set = set()
        for s in self.sets:
            for gid in s.groups:
                g = self.groups[gid]
                if gid not in in_set:
                    g.set_name, g.path = s.name, f"{s.name}/{g.name}"
                in_set.add(gid)
        for g in self.groups.values():
            g.path = g.path or g.name

        self.tags: dict[int, Tag] = {}
        self.ref_tags: dict[int, list[int]] = {}
        if self._has_table("tag_groups"):
            for tid, spec in self._q("select group_id, spec from tag_groups order by group_id"):
                x = _xml(spec or "")
                if x is None:
                    continue
                rules = [r.text or "" for r in x.iter("rule")]
                color = next((r[6:] for r in rules if r.startswith("COLOR;")), "")
                self.tags[tid] = Tag(tid, (x.findtext("ids/name") or "").strip(), color)
            src = "tag_members_content" if self._has_table("tag_members_content") else \
                "tag_members" if self._has_table("tag_members") else ""
            if src:
                sql = "select id, c0 from tag_members_content" if src == "tag_members_content" else \
                    "select rowid, tag_ids from tag_members"
                for rid, s in self._q(sql):
                    ids = [int(t) for t in str(s or "").split() if t.isdigit() and int(t) in self.tags]
                    if ids and rid in live:
                        self.ref_tags[rid] = ids

        self.ref_groups: dict[int, list[int]] = {}
        for g in self.groups.values():
            for rid in g.members:
                self.ref_groups.setdefault(rid, []).append(g.id)
        # 给 zy_zotero.pick 用：collections[组编号].path
        self.collections = self.groups

    # ---- 查组 ----

    def ordered_groups(self) -> list[Group]:
        """按 EndNote 左栏的顺序：组集里的在前（组集里按 EndNote 存的顺序），不在组集里的在后。"""
        out, seen = [], set()
        for s in self.sets:
            for gid in s.groups:
                if gid not in seen:
                    out.append(self.groups[gid])
                    seen.add(gid)
        return out + [g for g in self.groups.values() if g.id not in seen]

    def find_group(self, name: str, set_name: str | None = None) -> list[Group]:
        n = _norm(name)
        groups = self.ordered_groups()
        if set_name:
            s = self.find_set(set_name)
            groups = [self.groups[g] for g in s.groups]
        exact = [g for g in groups if _norm(g.name) == n or _norm(g.path) == n]
        if exact:
            return exact
        return [g for g in groups if n and n in _norm(g.name)]

    def find_set(self, name: str) -> GroupSet:
        n = _norm(name)
        hits = [s for s in self.sets if _norm(s.name) == n] or [s for s in self.sets if n and n in _norm(s.name)]
        if not hits:
            raise EndNoteError(f"EndNote 里没有叫「{name}」的组集。现有的组集："
                               + ("、".join(s.name for s in self.sets) or "（没有）"))
        if len(hits) > 1:
            raise EndNoteError(f"「{name}」对上了 {len(hits)} 个组集：" + "、".join(s.name for s in hits) + "。请写全名")
        return hits[0]

    def set_members(self, s: GroupSet) -> list[int]:
        out = []
        for gid in s.groups:
            out += [i for i in self.groups[gid].members if i not in out]
        return out

    def find_tags(self, names: list[str]) -> list[Tag]:
        out = []
        for name in names:
            n = _norm(name)
            hits = [t for t in self.tags.values() if _norm(t.name) == n] or \
                   [t for t in self.tags.values() if n and n in _norm(t.name)]
            if not hits:
                have = "、".join(t.name for t in self.tags.values())
                raise EndNoteError(f"EndNote 里没有叫「{name}」的标签。" + (f"现有的标签：{have}" if have else
                                   "这个库里没有标签（EndNote 20 以后才有标签功能）"))
            if len(hits) > 1:
                raise EndNoteError(f"「{name}」对上了 {len(hits)} 个标签：" + "、".join(t.name for t in hits) + "。请写全名")
            out.append(hits[0])
        return out

    def tagged(self, tags: list[Tag]) -> list[int]:
        want = {t.id for t in tags}
        return [rid for rid in self.live if want <= set(self.ref_tags.get(rid, []))]

    def unfiled(self) -> list[int]:
        """不在任何自定义组里的（EndNote 左栏「未归档」；智能组不算）。"""
        filed = {i for g in self.groups.values() if g.kind == "custom" for i in g.members}
        return [i for i in self.live if i not in filed]

    # ---- 记录 → Item ----

    def resolve_file(self, raw: str, ftype: int) -> Path | None:
        raw = (raw or "").strip()
        if not raw:
            return None
        if ftype == 1:          # 拷进 .Data/PDF 的
            if not self.data_dir:
                return None
            return self.data_dir.joinpath("PDF", *[x for x in raw.replace("\\", "/").split("/") if x not in ("", ".", "..")])
        if re.match(r"^[A-Za-z]:[\\/]", raw) or raw.startswith("\\\\"):
            if os.name == "nt":
                return Path(raw)
            return None         # Windows 上链接的文件，在 Mac 上找不到
        if raw.startswith("file://"):
            from urllib.parse import unquote, urlparse
            raw = unquote(urlparse(raw).path)
        if os.name != "nt" and not raw.startswith("/") and not raw.startswith("~"):
            raw = "/" + raw     # 从 XML 导入的链接开头少一个 /
        return Path(raw).expanduser()

    def items(self, ids) -> list[Item]:
        ids = [int(i) for i in ids]
        if not ids:
            return []
        cols = self.ref_cols
        want = ["id", "reference_type", "author", "year", "title", "pages", "secondary_title", "volume", "number",
                "secondary_author", "place_published", "publisher", "edition", "keywords", "type_of_work", "date",
                "abstract", "label", "url", "notes", "isbn", "electronic_resource_number", "research_notes",
                "language", "added_to_library", "short_title", "alternate_title", "tertiary_title", "tertiary_author",
                "subsidiary_author", "translated_author", "translated_title", "accession_number", "name_of_database"]
        sel = [c if c in cols else f"'' as {c}" for c in want]
        recs = {}
        for k in range(0, len(ids), 500):
            chunk = ids[k:k + 500]
            for r in self._q(f"select {', '.join(sel)} from refs where id in ({','.join('?' * len(chunk))})", chunk):
                recs[r[0]] = dict(zip(want, r))
        files: dict[int, list[tuple]] = {}
        if self._has_table("file_res"):
            for k in range(0, len(ids), 500):
                chunk = ids[k:k + 500]
                for rid, path, ftype, pos in self._q(
                        f"select refs_id, file_path, file_type, file_pos from file_res where refs_id in "
                        f"({','.join('?' * len(chunk))}) order by refs_id, file_pos", chunk):
                    files.setdefault(rid, []).append((path or "", int(ftype or 0), pos))
        out = []
        for rid in ids:
            r = recs.get(rid)
            if r:
                out.append(self._item(r, files.get(rid, [])))
        return out

    def _item(self, r: dict, files: list[tuple]) -> Item:
        tid = int(r["reference_type"] or 0)
        zh, ztype = REF_TYPES.get(tid, ("其他", "document"))
        s = lambda k: str(r.get(k) or "").strip()  # noqa: E731
        f = {"title": s("title"), "date": s("year") or s("date"), "pages": s("pages"), "volume": s("volume"),
             "issue": s("number"), "language": s("language"), "abstractNote": s("abstract"),
             "DOI": _doi(s("electronic_resource_number")), "url": (_multi(s("url")) or [""])[0],
             "ISBN" if ztype in ("book", "bookSection", "thesis") else "ISSN": s("isbn"),
             "place": s("place_published"), "edition": s("edition"), "shortTitle": s("short_title"),
             "journalAbbreviation": s("alternate_title") if ztype == "journalArticle" else "",
             "thesisType": s("type_of_work") if ztype == "thesis" else "", "type": s("type_of_work"),
             "label": s("label"), "endnoteType": zh, "endnoteTypeId": tid,
             "seriesTitle": s("tertiary_title"), "translatedTitle": s("translated_title")}
        sec = s("secondary_title")
        if sec:
            f[SECONDARY_FIELD.get(ztype, "seriesTitle" if ztype in ("book", "report", "webpage", "thesis") else
                                  "publicationTitle")] = sec
        pub = s("publisher")
        if pub:
            f[PUBLISHER_FIELD.get(ztype, "publisher")] = pub
            if ztype in PUBLISHER_FIELD:
                f["publisher"] = pub
        creators = [split_name(a, "author") for a in _multi(s("author"))]
        creators += [split_name(a, "editor") for a in _multi(s("secondary_author"))]
        creators += [split_name(a, "seriesEditor") for a in _multi(s("tertiary_author"))]
        creators += [split_name(a, "translator") for a in _multi(s("translated_author"))]
        atts = []
        seen: set[tuple] = set()
        # 库里的拷贝排在链接前面：同一个 PDF 既链接了原位置、又拷进了库里时，用库里那份（挪了原文件也不丢）
        files = sorted(enumerate(files), key=lambda x: (x[1][1] != 1, x[0]))
        for k, (raw, ftype, _pos) in files:
            p = self.resolve_file(raw, ftype)
            exists = bool(p and p.is_file())
            if exists:
                try:
                    sig = (p.name.lower(), p.stat().st_size)
                except OSError:
                    sig = None
                if sig in seen:
                    continue        # 同一个文件附了两次（一个链接、一个拷贝），只算一个
                if sig:
                    seen.add(sig)
            ext = (p.suffix if p else Path(raw.replace("\\", "/")).suffix).lower()
            kind = "pdf" if ext == ".pdf" else "caj" if ext in zz.CAJ_EXT else "html" if ext in (".html", ".htm") \
                else "epub" if ext == ".epub" else "other"
            name = PureWindowsPath(raw).name if "\\" in raw else Path(raw).name
            att = Attachment(id=r["id"] * 1000 + k, key=f"{r['id']}-{k + 1}", title=name, link_mode=ftype,
                             content_type="application/pdf" if kind == "pdf" else "", path_raw=raw,
                             file=p if exists else (p if p else None), kind=kind, exists=exists)
            if exists and kind == "pdf":
                att.annotations = self.annotations(p)
            atts.append(att)
        urls = _multi(s("url"))
        if urls and not any(a.kind == "pdf" for a in atts):
            for u in urls[:1]:
                atts.append(Attachment(id=r["id"] * 1000 + 999, key=f"{r['id']}-url", title=u, link_mode=3,
                                       content_type="", path_raw=u, file=None, kind="link", exists=False))
        notes = []
        if s("research_notes"):
            notes.append("【研究笔记】\n" + s("research_notes"))
        if s("notes"):
            notes.append("【注释】\n" + s("notes"))
        added = ""
        try:
            if r.get("added_to_library"):
                import datetime as _dt
                added = _dt.datetime.fromtimestamp(int(r["added_to_library"])).strftime("%Y-%m-%d %H:%M:%S")
        except (ValueError, OSError, OverflowError):
            pass
        it = Item(id=r["id"], key=str(r["id"]), library=1, type=ztype, fields=f, creators=creators,
                  tags=[self.tags[t].name for t in self.ref_tags.get(r["id"], [])], attachments=atts, notes=notes,
                  collections=list(self.ref_groups.get(r["id"], [])), date_added=added)
        it.keywords = _multi(s("keywords"))
        it.raw = r
        return it

    # ---- PDF 里的高亮批注 ----

    def annotations(self, path: Path) -> list[Annotation]:
        k = str(path)
        if k not in self._ann_cache:
            try:
                self._ann_cache[k] = read_annotations(path)
            except Exception:  # noqa: BLE001  读不了注释不影响别的
                self._ann_cache[k] = []
        return self._ann_cache[k]

    def counts(self, ids) -> tuple[int, int]:
        """（篇数，本机有 PDF 的篇数）"""
        ids = list(ids)
        if not ids:
            return 0, 0
        n_pdf = 0
        if self._has_table("file_res"):
            rows = self._q(f"select refs_id, file_path, file_type from file_res where refs_id in ({','.join('?' * len(ids))})",
                           ids)
            have = set()
            for rid, raw, ft in rows:
                if rid in have or not str(raw or "").lower().endswith(".pdf"):
                    continue
                p = self.resolve_file(raw, int(ft or 0))
                if p and p.is_file():
                    have.add(rid)
            n_pdf = len(have)
        return len(ids), n_pdf


def _norm(s: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or ""))).lower()


def _doi(s: str) -> str:
    m = re.search(r"10\.\d{4,9}/\S+", s or "")
    return m[0].rstrip(".,;") if m else ""


# ---------------------------------------------------------------- PDF 注释

def join_lines(parts: list[str]) -> str:
    """把一行一行取出来的字接起来：中文直接接；英文两行之间补空格，行尾连字符断开的单词接回去。"""
    out = ""
    for p in parts:
        p = re.sub(r"\s+", " ", p or "").strip()
        if not p:
            continue
        if not out:
            out = p
        elif re.search(r"[A-Za-z]-$", out) and re.match(r"[a-z]", p):
            out = out[:-1] + p
        elif CJK.search(out[-1]) or CJK.search(p[0]) or out[-1] in "（(“‘" or p[0] in "，。；：、）)”’,.;:!?":
            out += p
        else:
            out += " " + p
    return out


def read_annotations(path: Path) -> list[Annotation]:
    """PDF 里的标准注释（EndNote 的 PDF 阅读器、Acrobat、预览、WPS 做的高亮批注都是这种）。
    高亮的文字按高亮框的位置从文字层取；一句话跨行时 EndNote 会拆成几个高亮，带同一条批注，这里合并成一条。"""
    import pypdfium2 as pdfium
    import pypdfium2.raw as R
    sub = {R.FPDF_ANNOT_HIGHLIGHT: "高亮", R.FPDF_ANNOT_UNDERLINE: "下划线", R.FPDF_ANNOT_STRIKEOUT: "删除线",
           R.FPDF_ANNOT_SQUIGGLY: "波浪线", R.FPDF_ANNOT_TEXT: "批注", R.FPDF_ANNOT_FREETEXT: "文字"}
    markup = {"高亮", "下划线", "删除线", "波浪线"}

    def sval(a, key: str) -> str:
        n = R.FPDFAnnot_GetStringValue(a, key.encode(), None, 0)
        if n <= 2:
            return ""
        buf = ctypes.create_string_buffer(n)
        R.FPDFAnnot_GetStringValue(a, key.encode(), ctypes.cast(buf, ctypes.POINTER(R.FPDF_WCHAR)), n)
        return buf.raw[:n - 2].decode("utf-16-le", errors="replace").replace("\r\n", "\n").replace("\r", "\n").strip()

    def color(a) -> str:
        r, g, b, al = (ctypes.c_uint() for _ in range(4))
        try:
            if R.FPDFAnnot_GetColor(a, R.FPDFANNOT_COLORTYPE_Color, r, g, b, al):
                return f"#{r.value:02x}{g.value:02x}{b.value:02x}"
        except Exception:  # noqa: BLE001
            pass
        return ""

    out: list[Annotation] = []
    doc = pdfium.PdfDocument(str(path))
    try:
        for i in range(len(doc)):
            page = doc[i]
            n = R.FPDFPage_GetAnnotCount(page.raw)
            if not n:
                page.close()
                continue
            try:
                label = doc.get_page_label(i) or ""
            except Exception:  # noqa: BLE001
                label = ""
            tp = page.get_textpage()
            for k in range(n):
                a = R.FPDFPage_GetAnnot(page.raw, k)
                try:
                    t = sub.get(R.FPDFAnnot_GetSubtype(a))
                    if not t:
                        continue
                    text = ""
                    top = 0.0
                    if t in markup:
                        parts = []
                        for q in range(R.FPDFAnnot_CountAttachmentPoints(a)):
                            qp = R.FS_QUADPOINTSF()
                            if not R.FPDFAnnot_GetAttachmentPoints(a, q, qp):
                                continue
                            xs, ys = (qp.x1, qp.x2, qp.x3, qp.x4), (qp.y1, qp.y2, qp.y3, qp.y4)
                            top = max(top, max(ys))
                            parts.append(tp.get_text_bounded(min(xs), min(ys), max(xs), max(ys)))
                        text = fold(join_lines(parts)).strip()
                    comment = sval(a, "Contents")
                    if t in markup and not text and not comment:
                        continue
                    if t not in markup and not comment:
                        continue
                    if not top:
                        rect = R.FS_RECTF()
                        if R.FPDFAnnot_GetRect(a, rect):
                            top = rect.top
                    prev = out[-1] if out else None
                    if (prev and t in markup and prev.type == t and prev.page_index == i and prev.comment == comment
                            and prev.text and text):
                        prev.text = join_lines([prev.text, text])   # 同一句跨行拆成的几个高亮
                        continue
                    out.append(Annotation(type=t, text=text, comment=comment, color=color(a), page_label=label,
                                          page_index=i, sort=f"{i:05d}|{-top:09.1f}|{k:04d}"))
                finally:
                    R.FPDFPage_CloseAnnot(a)
            tp.close()
            page.close()
    finally:
        doc.close()
    return out


# ---------------------------------------------------------------- 选文献

def select(lib: EndNoteLibrary, group: str | None = None, set_name: str | None = None, tags: list[str] | None = None,
           all_: bool = False, allow_all: bool = False, unfiled: bool = False) -> tuple[list[Item], str, dict]:
    """按组 / 组集 / 标签 / 全库选文献，返回（文献，范围说明，来源信息）。对不上或对上几个时抛 EndNoteError。"""
    name = (group or "").strip()
    tags = [t for t in (tags or []) if t and t.strip()]
    info: dict = {"endnote_library": str(lib.source)}
    note = ""
    if name:
        hits = lib.find_group(name, set_name)
        if not hits:
            # 用户说的可能是组集名
            if not set_name and any(_norm(s.name) == _norm(name) for s in lib.sets):
                return select(lib, None, name, tags, all_, allow_all, unfiled)
            where_ = f"组集「{set_name}」里" if set_name else "EndNote 里"
            raise EndNoteError(f"{where_}没有叫「{name}」的组。先跑 list 看看组的准确名字。")
        if len(hits) > 1:
            lines = "\n".join(f"  - {g.path}" + ("（智能组）" if g.kind == "smart" else "") for g in hits)
            raise EndNoteError(f"「{name}」对上了 {len(hits)} 个组，不知道是哪个：\n{lines}\n"
                               "请写全名，或加 --set 组集名再跑。")
        g = hits[0]
        if _norm(g.name) != _norm(name) and _norm(g.path) != _norm(name):
            print(f"按「{name}」找到组「{g.path}」")
        ids = list(g.members)
        desc = f"{'智能组' if g.kind == 'smart' else '组'}「{g.path}」"
        info.update({"group": g.name, "group_set": g.set_name, "group_kind": g.kind})
        if g.kind == "smart":
            note = ("智能组的成员用的是 EndNote 上次算好存下的结果（检索条件：" + (g.query or "看不到") +
                    "）。之后新加的文献要在 EndNote 里点一下这个智能组让它重算、存盘，再跑一次才会算进来")
    elif set_name:
        s = lib.find_set(set_name)
        ids = lib.set_members(s)
        desc = f"组集「{s.name}」（{len(s.groups)} 个组）"
        info.update({"group_set": s.name})
    elif unfiled:
        ids = lib.unfiled()
        desc = "未归档（不在任何组里）的文献"
    elif tags:
        ids = list(lib.live)
        desc = ""
    elif allow_all and all_:
        ids = list(lib.live)
        desc = "整个库"
    else:
        raise EndNoteError("要写组名" + ("、--set 组集、--tag 标签，或 --all 查整个库" if allow_all else "、--set 组集或 --tag 标签")
                           + "。组名先跑 list 看。")
    if tags:
        ts = lib.find_tags(tags)
        keep = set(lib.tagged(ts))
        ids = [i for i in ids if i in keep]
        desc = (desc + "里" if desc else "") + "带标签「" + "」「".join(t.name for t in ts) + "」的"
    if note:
        info["note"] = note
    items = lib.items(ids)
    items.sort(key=lambda it: (it.year or "9999", zz._sort_key(zz.first_author(it)), zz._sort_key(it.title)))
    return items, desc, info


def where(lib: EndNoteLibrary) -> str:
    s = f"EndNote 库：{_lib_label(lib.source)}"
    if lib.enlx:
        s += "（压缩包，解到临时文件夹读的，原文件没动）"
    elif lib.data_dir is None:
        s += "（旁边没有 .Data 文件夹，附件读不到）"
    return s + f"；文献 {len(lib.live)} 篇" + (f"，回收站 {len(lib.trash)} 篇（不算）" if lib.trash else "")


# ---------------------------------------------------------------- PDF 情况、复制出来

ATTACH = "在 EndNote 里选中这条，用「参考文献 → 文件附件 → 附加文件...」附上"


def _en_fix(s: str) -> str:
    return (s.replace("拖到 Zotero 里这条文献上", ATTACH.replace("在 EndNote 里选中这条，用", "用"))
            .replace("拖到这条文献上", ATTACH.replace("在 EndNote 里选中这条，用", "用")))


FIX = {k: _en_fix(zz.FIX[k]) for k in ("有", "扫描件", "加密", "打不开", "CAJ", "其他格式")}
FIX.update({
    "链接的文件不见了": "附件是「链接到原位置」的，那个位置现在没有这个文件（被移动、改名、删了，或是在别的电脑上附加的）："
                    + ATTACH + "（附加时默认会拷进库里，以后挪文件也不会丢）。「个人图书馆 → 查找失效的附件链接」能一次找出所有失效的",
    "链接在 Windows 上": "附件链接的是 Windows 电脑上的路径（C:\\…），这台电脑读不到：在附加它的那台电脑上打开库，"
                     "用「参考文献 → 文件附件 → 附加文件...」重新附加一次（会拷进库里），或者把 PDF 直接发给我",
    "库里的附件不见了": "附件应该在库旁边的 .Data/PDF 文件夹里，但没有这个文件（多半是只拷了 .enl、没拷完整的 .Data 文件夹）："
                    "把原来完整的 .Data 文件夹放到 .enl 旁边；找不回来的重新附加 PDF",
    "只有网页快照": "只存了网页，没有 PDF：到原网页下载 PDF，" + ATTACH.replace("在 EndNote 里选中这条，用", "用"),
    "只有链接": "只有网址，没有 PDF：在 EndNote 里选中这条，点「参考文献 → 查找全文」；找不到的打开网址下载 PDF，"
             + ATTACH.replace("在 EndNote 里选中这条，用", "用"),
    "没有附件": "这条只有题录，没有附件：在 EndNote 里选中这条，点「参考文献 → 查找全文」；找不到的到期刊网站或知网下载 PDF，"
             + ATTACH.replace("在 EndNote 里选中这条，用", "用"),
})
ENLX_TAIL = "。这是别人发来的压缩包，要请对方在他的 EndNote 里补好，重新「文件 → 压缩个人图书馆 (.enlx)」发来"


def pdf_state(lib: EndNoteLibrary, it: Item) -> tuple[str, list]:
    """返回（状态，可用的 PDF 附件，主文在前）。"""
    pdfs = it.local_pdfs
    if pdfs:
        return "有", sorted(pdfs, key=zz._main_first)
    if it.pdfs:
        a = it.pdfs[0]
        if a.link_mode == 1:
            return "库里的附件不见了", []
        if re.match(r"^[A-Za-z]:[\\/]", a.path_raw) and os.name != "nt":
            return "链接在 Windows 上", []
        return "链接的文件不见了", []
    kinds = {a.kind for a in it.attachments}
    if "caj" in kinds:
        return "CAJ", []
    if "html" in kinds:
        return "只有网页快照", []
    if kinds & {"epub", "other"}:
        return "其他格式", []
    if "link" in kinds:
        return "只有链接", []
    return "没有附件", []


def fix_text(lib: EndNoteLibrary, state: str) -> str:
    s = FIX.get(state, "")
    if s and lib.enlx and state not in ("有", "扫描件", "加密"):
        s += ENLX_TAIL
    return s


def broken_links(it: Item) -> list[Attachment]:
    """失效的附件（文件不在了的）。"""
    return [a for a in it.attachments if a.kind != "link" and not a.exists]


def export_items(items: list[Item]) -> list[Item]:
    """导出 RIS / BibTeX 时关键词用 EndNote 的「关键词」，不是标签（导入别的软件后关键词才对得上）。"""
    import dataclasses
    return [dataclasses.replace(it, tags=list(getattr(it, "keywords", []) or [])) for it in items]


def pick(lib: EndNoteLibrary, items: list[Item], out: Path, scope: str = "", info: dict | None = None,
         all_pdf: bool = False, tool: str = "endnote_tool pick") -> tuple[list[dict], int, bool]:
    """把 PDF 复制到 out，按「编号_作者_年份_题名」改名；写 清单.json、题录.ris、题录.bib、我的高亮和笔记.md。
    返回（每篇一行，删掉的旧文件数，有没有高亮笔记）。清单.json 和 Zotero 的同一个格式，文献素材表能直接接着用。"""
    import datetime as _dt
    import json
    out.mkdir(parents=True, exist_ok=True)
    old = zz._old_files(out)
    width = max(2, len(str(len(items))))
    rows, made = [], set()
    for no, it in enumerate(items, 1):
        state, pdfs = pdf_state(lib, it)
        row = {"no": no, "key": it.key, "library_id": 1, "type": it.type, "endnote_type": it.f("endnoteType"),
               "title": it.title, "authors": it.author_text, "year": it.year, "source": it.source, "doi": it.f("DOI"),
               "url": it.f("url"), "tags": it.tags, "keywords": list(getattr(it, "keywords", [])),
               "collections": [lib.groups[c].path for c in it.collections if c in lib.groups],
               "status": state, "files": [], "snapshot": "",
               "highlights": sum(len(x.annotations) for x in it.attachments), "notes": len(it.notes),
               "broken_links": len(broken_links(it)) if state == "有" else 0,
               "record": {**zz.record(it), "endnote_id": it.id, "endnote_type": it.f("endnoteType")},
               "annotations": zz.annotations_text(it)}
        use = pdfs if all_pdf else pdfs[:1]
        for k, att in enumerate(use):
            name = zz.file_name(no, width, it, extra="" if k == 0 else f"_附件{k + 1}")
            dst = out / name
            shutil.copy2(att.file, dst)
            made.add(name)
            prob = zz.text_problem(dst)
            row["files"].append({"file": name, "attachment_key": att.key, "md5": zz.md5(dst),
                                 "size": dst.stat().st_size, "problem": prob})
            if k == 0 and prob:
                row["status"] = prob
        if len(pdfs) > len(use):
            row["more_pdfs"] = len(pdfs) - len(use)
        row["fix"] = fix_text(lib, row["status"])
        rows.append(row)
    removed = zz._clean_old(out, old, made)
    # zotero_dir + export：文献素材表认这两个键；export=True 表示不是本机 Zotero，不会往 Zotero 写笔记
    manifest = {"tool": tool, "generated": _dt.datetime.now().isoformat(timespec="seconds"),
                "source": "endnote", "endnote_library": str(lib.source), "zotero_dir": str(lib.source),
                "zotero_version": "", "export": True, "scope": scope, **(info or {}), "items": rows}
    (out / zz.MANIFEST).write_text(json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8")
    ex = export_items(items)
    (out / "题录.ris").write_text(zz.to_ris(ex), encoding="utf-8")
    (out / "题录.bib").write_text(zz.to_bib(ex), encoding="utf-8")
    hl = highlights_md(items, rows)
    hl_path = out / "我的高亮和笔记.md"
    if hl:
        hl_path.write_text(hl, encoding="utf-8")
    elif hl_path.exists() and "我的高亮和笔记.md" in old:
        hl_path.unlink()
    return rows, removed, bool(hl)


def page_text(x: Annotation) -> str:
    if x.page_label and x.page_label != str((x.page_index or 0) + 1):
        return f"第 {x.page_label} 页（PDF 第 {x.page_index + 1} 页）" if x.page_index is not None else f"第 {x.page_label} 页"
    return f"第 {x.page_index + 1} 页" if x.page_index is not None else ""


def highlights_md(items: list[Item], rows: list[dict]) -> str:
    out = []
    for it, r in zip(items, rows):
        ann = [x for att in it.attachments for x in att.annotations if x.text or x.comment]
        if not ann and not it.notes:
            continue
        meta = "，".join(x for x in (it.author_text, it.year) if x)
        out += [f"## {r['no']:02d} {it.title}", ""] + ([meta, ""] if meta else [])
        for x in ann:
            page = page_text(x)
            line = f"- 〔{x.type}{'，' + page if page else ''}〕"
            if x.text:
                line += x.text.replace("\n", " ")
            if x.comment:
                line += ("　——我的批注：" if x.text else "我的批注：") + x.comment.replace("\n", " ")
            out.append(line)
        for n in it.notes:
            head, _, body = n.partition("\n")
            out += ["", f"**{head.strip('【】')}**", ""] + [f"> {ln}" for ln in body.splitlines()]
        out.append("")
    if not out:
        return ""
    return ("# 我在 EndNote 里的高亮和笔记\n\n高亮、下划线、批注是从 PDF 文件里读出来的（在 EndNote 的 PDF 阅读器里做的都存在 PDF 里），"
            "页码按 PDF 的第几页算；「研究笔记」「注释」是 EndNote 里这两栏的内容。原文照抄，没改。\n\n" + "\n".join(out))
