"""读本机 Zotero 文献库（只读）。

  Library(数据目录=None)          找到数据目录，把 zotero.sqlite 复制到临时目录再读；原库一个字节都不碰
  lib.libraries / lib.collections  文库（我的文库、群组）和分类（不含回收站里的）
  lib.find_collection(名称)        按名称、「父/子」路径或名称片段找分类，返回候选列表
  lib.items(分类ID们, 子分类=True)  分类下的文献：题录、作者、标签、附件（实际文件路径）、高亮批注、笔记
  to_ris(条目们) / to_bib(条目们)  导出题录
  select / pdf_state / pick         按分类或标签选文献、判断 PDF 情况、复制出来改名（各技能共用）

Zotero 的分类只是分组：PDF 实际放在 数据目录/storage/<附件编号>/ 下，分类和文件的对应关系只在数据库里。
Zotero 开着时数据库被它占着，直接读会报「database is locked」，所以先复制一份。
"""
from __future__ import annotations

import hashlib
import html
import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import unicodedata
import uuid
from dataclasses import dataclass, field
from pathlib import Path


class ZoteroError(Exception):
    """消息可以直接给用户看。"""


HOME = Path.home()
CJK = re.compile(r"[㐀-鿿]")
SET_DIR_HINT = ("请在 Zotero 里打开「编辑 → 设置 → 高级 → 文件和文件夹」（Mac 是「Zotero → 设置 → 高级」），"
                "把「数据存储位置」那一栏的路径告诉我，加 --zotero-dir 再跑。")

LINK_IMPORTED_FILE, LINK_IMPORTED_URL, LINK_LINKED_FILE, LINK_LINKED_URL = 0, 1, 2, 3
CAJ_EXT = {".caj", ".kdh", ".nh", ".teb", ".caa"}
ANNOT_TYPE = {1: "高亮", 2: "批注", 3: "框选", 4: "手绘", 5: "下划线", 6: "文字"}
# 「来源」按这个顺序取第一个有值的：期刊、会议论文集、书名、学校、机构、出版社、网站
SOURCE_FIELDS = ("publicationTitle", "proceedingsTitle", "bookTitle", "university", "institution", "publisher",
                 "websiteTitle", "blogTitle", "forumTitle", "programTitle", "encyclopediaTitle", "dictionaryTitle")


# ---------------------------------------------------------------- 找数据目录

def _profile_prefs() -> list[Path]:
    if sys.platform == "darwin":
        roots = [HOME / "Library" / "Application Support" / "Zotero" / "Profiles"]
    elif os.name == "nt":
        ap = os.environ.get("APPDATA")
        roots = [Path(ap) / "Zotero" / "Zotero" / "Profiles"] if ap else []
    else:
        roots = [HOME / ".zotero" / "zotero", HOME / ".var" / "app" / "org.zotero.Zotero" / ".zotero" / "zotero"]
    found = []
    for r in roots:
        try:
            found += [p for p in r.glob("*/prefs.js") if p.is_file()]
        except OSError:
            pass
    return sorted(found, key=lambda p: p.stat().st_mtime, reverse=True)


_PREF = re.compile(r'^user_pref\("extensions\.zotero\.([^"]+)",\s*(.*)\);\s*$', re.M)


def read_prefs(path: Path) -> dict:
    try:
        txt = Path(path).read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
    out = {}
    for k, v in _PREF.findall(txt):
        try:
            out[k] = json.loads(v)
        except ValueError:
            out[k] = v.strip('"')
    return out


def _has_db(p: Path | None) -> bool:
    try:
        return bool(p) and (p / "zotero.sqlite").is_file()
    except OSError:
        return False


def find_data_dir(explicit: str | os.PathLike | None = None) -> tuple[Path, dict]:
    """返回（数据目录，Zotero 设置）。找不到时抛 ZoteroError。"""
    profiles = _profile_prefs()
    if explicit:
        p = Path(explicit).expanduser()
        if p.is_file() and p.suffix == ".sqlite":
            p = p.parent
        if not _has_db(p):
            raise ZoteroError(f"「{p}」里没有 zotero.sqlite，不是 Zotero 的数据目录。" + SET_DIR_HINT)
        prefs = next((read_prefs(f) for f in profiles if _same(read_prefs(f).get("dataDir"), p)), None)
        if prefs is None and profiles and _same(HOME / "Zotero", p):
            prefs = read_prefs(profiles[0])  # 默认位置，设置里不写 dataDir
        return p.resolve(), prefs or {}
    cands: list[tuple[Path, dict]] = []
    env = os.environ.get("ZOTERO_DATA_DIR")
    if env:
        cands.append((Path(env).expanduser(), {}))
    for f in profiles:
        pr = read_prefs(f)
        d = pr.get("dataDir")
        if d and pr.get("useDataDir", True):
            cands.append((Path(str(d)).expanduser(), pr))
    first = read_prefs(profiles[0]) if profiles else {}
    cands.append((HOME / "Zotero", first))
    if os.name == "nt" and os.environ.get("USERPROFILE"):
        cands.append((Path(os.environ["USERPROFILE"]) / "Zotero", first))
    for f in profiles:  # 很老的版本把数据放在配置目录里
        cands.append((f.parent / "zotero", read_prefs(f)))
    for p, pr in cands:
        if _has_db(p):
            return p.resolve(), pr or first
    raise ZoteroError("没找到 Zotero 的数据目录（里面有 zotero.sqlite 和 storage 文件夹）。" + SET_DIR_HINT)


def _same(a, b: Path) -> bool:
    try:
        return bool(a) and Path(str(a)).expanduser().resolve() == Path(b).expanduser().resolve()
    except OSError:
        return False


# ---------------------------------------------------------------- 数据结构

@dataclass
class Collection:
    id: int
    name: str
    parent: int | None
    library: int
    key: str
    path: str = ""
    children: list[int] = field(default_factory=list)


@dataclass
class Annotation:
    type: str
    text: str
    comment: str
    color: str
    page_label: str
    page_index: int | None
    sort: str


@dataclass
class Attachment:
    id: int
    key: str
    title: str
    link_mode: int
    content_type: str
    path_raw: str
    file: Path | None
    kind: str          # pdf caj html epub link other
    exists: bool
    annotations: list[Annotation] = field(default_factory=list)


@dataclass
class Creator:
    last: str
    first: str
    single: bool
    role: str

    @property
    def display(self) -> str:
        if self.single or not self.first:
            return self.last
        if CJK.search(self.last + self.first):
            return self.last + self.first
        return f"{self.last}, {self.first}"


@dataclass
class Item:
    id: int
    key: str
    library: int
    type: str
    fields: dict
    creators: list[Creator]
    tags: list[str]
    attachments: list[Attachment]
    notes: list[str]
    collections: list[int]
    date_added: str = ""

    def f(self, name: str) -> str:
        return str(self.fields.get(name) or "").strip()

    @property
    def title(self) -> str:
        if self.type == "attachment" and self.attachments:
            return self.f("title") or (self.attachments[0].file.stem if self.attachments[0].file else "")
        return self.f("title")

    @property
    def year(self) -> str:
        m = re.search(r"\d{4}", self.f("date"))
        return m[0] if m else ""

    @property
    def source(self) -> str:
        return next((self.f(k) for k in SOURCE_FIELDS if self.f(k)), "")

    @property
    def authors(self) -> list[Creator]:
        a = [c for c in self.creators if c.role == "author"]
        return a or self.creators

    @property
    def author_text(self) -> str:
        return "; ".join(c.display for c in self.authors)

    @property
    def pdfs(self) -> list[Attachment]:
        return [a for a in self.attachments if a.kind == "pdf"]

    @property
    def local_pdfs(self) -> list[Attachment]:
        return [a for a in self.pdfs if a.exists]


# ---------------------------------------------------------------- 读库

def _mkdtemp() -> Path:
    # 不用 tempfile.mkdtemp：Windows 上它建的目录 Codex 沙箱进不去（见 zy_tmp.py）
    base = Path(tempfile.gettempdir())
    while True:
        d = base / f"zy-zotero-{uuid.uuid4().hex[:10]}"
        try:
            d.mkdir()
            return d
        except FileExistsError:
            continue


class Library:
    export = False  # 读的是本机文献库；ExportLibrary 读的是导出包

    def __init__(self, data_dir=None):
        self.dir, self.prefs = find_data_dir(data_dir)
        self._tmp = _mkdtemp()
        try:
            self.db = self._open()
            self._load_meta()
        except Exception:
            self.close()
            raise

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()

    def close(self):
        db = getattr(self, "db", None)
        if db is not None:
            db.close()
            self.db = None
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _open(self) -> sqlite3.Connection:
        src = self.dir / "zotero.sqlite"
        dst = self._tmp / "zotero.sqlite"
        try:
            shutil.copyfile(src, dst)
            # 复制时 Zotero 正好在写：带上日志文件，打开时 SQLite 自己回滚到写之前，读到的是完整的
            for ext in ("-journal", "-wal"):
                j = src.with_name(src.name + ext)
                if j.is_file():
                    shutil.copyfile(j, dst.with_name(dst.name + ext))
        except OSError as e:
            raise ZoteroError(f"Zotero 的数据库复制不出来（{type(e).__name__}）。请先关掉 Zotero 再跑一次；"
                              "这里只读，不会改你的文献库。") from None
        try:
            db = sqlite3.connect(dst)
            db.row_factory = sqlite3.Row
            self.schema = {r[0]: r[1] for r in db.execute("select schema, version from version")}
            db.execute("select 1 from items limit 1")
        except sqlite3.DatabaseError as e:
            raise ZoteroError(f"Zotero 的数据库读不出来（{e}）。可能复制时 Zotero 正在保存，等几秒再跑；"
                              "还不行就关掉 Zotero 再跑。") from None
        return db

    def _q(self, sql: str, args=()):
        return self.db.execute(sql, args).fetchall()

    def _chunks(self, sql: str, ids, extra=()):
        ids = list(ids)
        out = []
        for i in range(0, len(ids), 400):
            part = ids[i:i + 400]
            out += self._q(sql.replace("{ids}", ",".join("?" * len(part))), (*part, *extra))
        return out

    def _has_table(self, name: str) -> bool:
        return bool(self._q("select 1 from sqlite_master where type='table' and name=?", (name,)))

    def _load_meta(self):
        tt = "itemTypesCombined" if self._has_table("itemTypesCombined") else "itemTypes"
        ft = "fieldsCombined" if self._has_table("fieldsCombined") else "fields"
        self._types_sql, self._fields_sql = tt, ft
        self.item_types = {r[0]: r[1] for r in self._q(f"select itemTypeID, typeName from {tt}")}
        v = self._q("select value from settings where setting='client' and key='lastVersion'") \
            if self._has_table("settings") else []
        self.version = str(v[0][0]) if v else ""
        u = self._q("select value from settings where setting='account' and key='userID'") \
            if self._has_table("settings") else []
        self.user_id = int(u[0][0]) if u and str(u[0][0]).isdigit() else None  # 登录了同步账号才有
        self.deleted_items = {r[0] for r in self._q("select itemID from deletedItems")}
        dc = {r[0] for r in self._q("select collectionID from deletedCollections")} \
            if self._has_table("deletedCollections") else set()
        grows = self._q("select libraryID, groupID, name from groups") if self._has_table("groups") else []
        groups = {r["libraryID"]: r["name"] for r in grows}
        self.group_ids: dict[int, int] = {r["libraryID"]: r["groupID"] for r in grows}
        self.libraries: dict[int, str] = {}
        for r in self._q("select libraryID, type from libraries order by libraryID"):
            if r["type"] == "user":
                self.libraries[r["libraryID"]] = "我的文库"
            elif r["type"] == "group":
                self.libraries[r["libraryID"]] = groups.get(r["libraryID"], f"群组 {r['libraryID']}")
        cols = {}
        for r in self._q("select collectionID, collectionName, parentCollectionID, libraryID, key from collections"):
            if r["libraryID"] in self.libraries:
                cols[r[0]] = Collection(r[0], r[1], r[2], r[3], r[4])
        # 回收站里的分类连同它的子分类都不要
        def dead(c: Collection) -> bool:
            seen = set()
            while c:
                if c.id in dc or c.id in seen:
                    return True
                seen.add(c.id)
                c = cols.get(c.parent) if c.parent else None
            return False
        self.collections = {k: c for k, c in cols.items() if not dead(c)}
        for c in self.collections.values():
            if c.parent in self.collections:
                self.collections[c.parent].children.append(c.id)
        for c in self.collections.values():
            parts, x = [], c
            while x:
                parts.append(x.name)
                x = self.collections.get(x.parent) if x.parent else None
            c.path = "/".join(reversed(parts))
        for c in self.collections.values():
            c.children.sort(key=lambda i: _sort_key(self.collections[i].name))

    # ------------------------------------------------ 分类

    def roots(self, library: int) -> list[Collection]:
        r = [c for c in self.collections.values() if c.library == library and c.parent not in self.collections]
        return sorted(r, key=lambda c: _sort_key(c.name))

    def descendants(self, cid: int) -> list[int]:
        out, stack = [], [cid]
        while stack:
            x = stack.pop()
            out.append(x)
            stack += self.collections[x].children
        return out

    def library_id(self, name: str | None) -> int | None:
        if not name:
            return None
        n = _norm(name)
        hit = [k for k, v in self.libraries.items() if _norm(v) == n] or \
              [k for k, v in self.libraries.items() if n in _norm(v)]
        if len(hit) != 1:
            names = "、".join(self.libraries.values())
            raise ZoteroError(f"没有叫「{name}」的文库。现有：{names}")
        return hit[0]

    def find_collection(self, name: str, library: str | None = None) -> list[Collection]:
        lib = self.library_id(library)
        cs = [c for c in self.collections.values() if lib is None or c.library == lib]
        n = _norm(name).strip("/")
        for test in (lambda c: _norm(c.path) == n,
                     lambda c: _norm(c.name) == n,
                     lambda c: _norm(c.path).endswith("/" + n),
                     lambda c: n in _norm(c.name)):
            hit = [c for c in cs if test(c)]
            if hit:
                return sorted(hit, key=lambda c: (c.library, c.path))
        return []

    def collection_label(self, c: Collection) -> str:
        lib = self.libraries[c.library]
        return c.path if len(self.libraries) == 1 or lib == "我的文库" else f"{lib}：{c.path}"

    # ------------------------------------------------ 条目

    def top_item_ids(self, collection_ids) -> list[int]:
        rows = self._chunks("select distinct itemID from collectionItems where collectionID in ({ids})", collection_ids)
        return [r[0] for r in rows if r[0] not in self.deleted_items]

    def all_item_ids(self, library: int | None = None) -> list[int]:
        """文库里所有的文献（不含挂在文献下面的附件和笔记、批注）。"""
        rows = self._q(
            "select i.itemID, i.itemTypeID, i.libraryID, a.parentItemID as ap, n.parentItemID as np from items i "
            "left join itemAttachments a using(itemID) left join itemNotes n using(itemID) order by i.itemID")
        out = []
        for r in rows:
            t = self.item_types.get(r["itemTypeID"])
            if r["itemID"] in self.deleted_items or r["libraryID"] not in self.libraries:
                continue
            if library is not None and r["libraryID"] != library:
                continue
            if t in ("annotation", "note") or (t == "attachment" and r["ap"]):
                continue
            out.append(r["itemID"])
        return out

    def tagged_item_ids(self, tags: list[str], library: int | None = None) -> list[int]:
        ids = None
        for t in tags:
            rows = self._q("select it.itemID from itemTags it join tags t using(tagID) where t.name = ?", (t,))
            s = {r[0] for r in rows}
            ids = s if ids is None else ids & s
        out = []
        for i in sorted(ids or []):
            if i in self.deleted_items:
                continue
            r = self._q("select itemTypeID, libraryID from items where itemID=?", (i,))
            if not r or (library is not None and r[0][1] != library):
                continue
            if self.item_types.get(r[0][0]) in ("attachment", "note", "annotation"):
                # 标签打在附件上的，算它的父条目
                p = self._q("select parentItemID from itemAttachments where itemID=? union "
                            "select parentItemID from itemNotes where itemID=?", (i, i))
                if p and p[0][0]:
                    out.append(p[0][0])
                    continue
            out.append(i)
        return [i for i in dict.fromkeys(out) if i not in self.deleted_items]

    def items(self, ids) -> list[Item]:
        ids = [i for i in dict.fromkeys(ids) if i not in self.deleted_items]
        if not ids:
            return []
        base = {r["itemID"]: r for r in self._chunks(
            "select itemID, itemTypeID, key, libraryID, dateAdded from items where itemID in ({ids})", ids)}
        ids = [i for i in ids if i in base]
        fields = self._fields(ids)
        creators: dict[int, list[Creator]] = {}
        for r in self._chunks(
                "select ic.itemID, c.lastName, c.firstName, c.fieldMode, ct.creatorType from itemCreators ic "
                "join creators c using(creatorID) join creatorTypes ct using(creatorTypeID) "
                "where ic.itemID in ({ids}) order by ic.itemID, ic.orderIndex", ids):
            creators.setdefault(r[0], []).append(Creator((r[1] or "").strip(), (r[2] or "").strip(), r[3] == 1, r[4]))
        tags: dict[int, list[str]] = {}
        for r in self._chunks("select it.itemID, t.name from itemTags it join tags t using(tagID) "
                              "where it.itemID in ({ids}) order by t.name", ids):
            tags.setdefault(r[0], []).append(r[1])
        cols: dict[int, list[int]] = {}
        for r in self._chunks("select itemID, collectionID from collectionItems where itemID in ({ids})", ids):
            if r[1] in self.collections:
                cols.setdefault(r[0], []).append(r[1])
        types = {i: self.item_types.get(base[i]["itemTypeID"], "") for i in ids}
        # 附件：普通条目下挂的，加上分类里直接放的独立附件
        att_rows = [r for r in self._chunks(
            "select a.itemID, a.parentItemID, a.linkMode, a.contentType, a.path, i.key, i.dateAdded "
            "from itemAttachments a join items i using(itemID) where a.parentItemID in ({ids}) "
            "order by i.dateAdded, a.itemID", ids) if r[0] not in self.deleted_items]
        solo = [i for i in ids if types[i] == "attachment"]
        att_rows += self._chunks(
            "select a.itemID, a.itemID as parentItemID, a.linkMode, a.contentType, a.path, i.key, i.dateAdded "
            "from itemAttachments a join items i using(itemID) where a.itemID in ({ids})", solo)
        att_titles = self._fields([r[0] for r in att_rows])
        annots = self._annotations([r[0] for r in att_rows])
        atts: dict[int, list[Attachment]] = {}
        for r in att_rows:
            a = self._attachment(r, att_titles.get(r[0], {}).get("title", ""))
            a.annotations = annots.get(a.id, [])
            atts.setdefault(r[1], []).append(a)
        notes: dict[int, list[str]] = {}
        for r in self._chunks("select n.itemID, n.parentItemID, n.note from itemNotes n where n.parentItemID in ({ids}) "
                              "or n.itemID in ({ids}) order by n.itemID", ids, ids):
            if r[0] in self.deleted_items:
                continue
            owner = r[1] if r[1] in base else r[0]
            t = note_text(r[2] or "")
            if t:
                notes.setdefault(owner, []).append(t)
        out = []
        for i in ids:
            t = types[i]
            if t == "annotation":
                continue
            out.append(Item(i, base[i]["key"], base[i]["libraryID"], t, fields.get(i, {}), creators.get(i, []),
                            tags.get(i, []), atts.get(i, []), notes.get(i, []), cols.get(i, []),
                            str(base[i]["dateAdded"] or "")))
        return out

    def by_key(self, key: str, library: int | None = None) -> list[Item]:
        """按条目编号取（不同文库的编号可能撞上；回收站里的不要）。"""
        ids = [r[0] for r in self._q("select itemID, libraryID from items where key=?", (key,))
               if r[1] in self.libraries and (library is None or r[1] == library)]
        return self.items(ids)

    def unsynced(self, ids) -> set[int]:
        """从没同步到 zotero.org 的条目（版本号是 0）。"""
        try:
            return {r[0] for r in self._chunks("select itemID from items where version=0 and itemID in ({ids})", ids)}
        except sqlite3.Error:
            return set()

    def _fields(self, ids) -> dict[int, dict]:
        out: dict[int, dict] = {}
        for r in self._chunks(f"select d.itemID, f.fieldName, v.value from itemData d join {self._fields_sql} f "
                              "using(fieldID) join itemDataValues v using(valueID) where d.itemID in ({ids})", ids):
            out.setdefault(r[0], {})[r[1]] = r[2]
        return out

    def _annotations(self, att_ids) -> dict[int, list[Annotation]]:
        if not self._has_table("itemAnnotations"):
            return {}
        out: dict[int, list[Annotation]] = {}
        for r in self._chunks("select itemID, parentItemID, type, text, comment, color, pageLabel, sortIndex, position "
                              "from itemAnnotations where parentItemID in ({ids}) order by parentItemID, sortIndex",
                              att_ids):
            if r[0] in self.deleted_items:
                continue
            try:
                pi = json.loads(r["position"] or "{}").get("pageIndex")
            except ValueError:
                pi = None
            out.setdefault(r[1], []).append(Annotation(
                ANNOT_TYPE.get(r["type"], "其他"), (r["text"] or "").strip(), (r["comment"] or "").strip(),
                r["color"] or "", str(r["pageLabel"] or ""), pi if isinstance(pi, int) else None, r["sortIndex"] or ""))
        return out

    def _attachment(self, r, title: str) -> Attachment:
        aid, mode, ct, raw, key = r[0], r[2], r[3] or "", r[4] or "", r[5]
        f = self.resolve(key, mode, raw)
        exists = bool(f) and f.is_file()
        if f is not None and not exists and mode in (LINK_IMPORTED_FILE, LINK_IMPORTED_URL):
            # 数据库里的文件名和磁盘上的对不上（改过名、同步过来编码不同）：文件夹里只有一个同类文件就用它
            d = self.dir / "storage" / key
            same = [p for p in _files(d) if p.suffix.lower() == f.suffix.lower()] if f.suffix else []
            if len(same) == 1:
                f, exists = same[0], True
        return Attachment(aid, key, title, mode, ct, raw, f, att_kind(mode, ct, f.suffix if f else ""), exists)

    def resolve(self, key: str, mode: int, raw: str) -> Path | None:
        """附件在磁盘上的位置；只有网址的返回 None。"""
        if mode == LINK_LINKED_URL or not raw:
            return None
        if raw.startswith("storage:"):
            return self.dir / "storage" / key / raw[len("storage:"):]
        if raw.startswith("attachments:"):
            base = self.prefs.get("baseAttachmentPath")
            if not base:
                return None
            return Path(str(base)).expanduser().joinpath(*[x for x in re.split(r"[\\/]", raw[len("attachments:"):]) if x])
        return Path(raw).expanduser()

    def counts(self, cid: int) -> tuple[int, int]:
        """分类里直接放的文献数、其中本机有 PDF 的数（不含子分类，和 Zotero 左栏显示的数一致）。"""
        items = [i for i in self.items(self.top_item_ids([cid])) if i.type != "note"]
        return len(items), sum(1 for i in items if i.local_pdfs)


def att_kind(mode: int, ct: str, ext: str) -> str:
    ext = ext.lower()
    if mode == LINK_LINKED_URL:
        return "link"  # 只是网址（contentType 常写 text/html，但本机没有文件）
    if ct == "application/pdf" or ext == ".pdf":
        return "pdf"
    if ext in CAJ_EXT:
        return "caj"
    if ct in ("text/html", "application/xhtml+xml") or ext in (".html", ".htm"):
        return "html"
    if ct == "application/epub+zip" or ext == ".epub":
        return "epub"
    return "other"


def _files(d: Path) -> list[Path]:
    try:
        return [p for p in d.iterdir() if p.is_file() and not p.name.startswith(".")]
    except OSError:
        return []


def _norm(s: str) -> str:
    return re.sub(r"\s+", "", str(s)).lower()


def _sort_key(s: str):
    return re.sub(r"\s+", "", str(s)).lower()


def note_text(h: str) -> str:
    """Zotero 笔记是 HTML，转成纯文字。"""
    s = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", h)
    s = re.sub(r"(?i)<br\s*/?>|</(p|div|li|h[1-6]|tr|blockquote|pre)>", "\n", s)
    s = re.sub(r"(?i)<li[^>]*>", "· ", s)
    s = re.sub(r"<[^>]+>", "", s)
    s = html.unescape(s)
    lines = [re.sub(r"[ \t ]+", " ", x).strip() for x in s.splitlines()]
    return "\n".join(x for x in lines if x)


def html_text(h: str) -> str:
    """网页快照的正文。"""
    s = re.sub(r"(?is)<(script|style|noscript|svg|head|template)\b.*?</\1>", " ", h)
    s = re.sub(r"(?i)<br\s*/?>|</(p|div|li|h[1-6]|tr|section|article|blockquote|pre|td|th)>", "\n", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = html.unescape(s)
    lines = [re.sub(r"[ \t 　]+", " ", x).strip() for x in s.splitlines()]
    return "\n".join(x for x in lines if x)


# ---------------------------------------------------------------- 选文献、PDF 情况、复制出来（各技能共用）

def open_library(zotero_dir=None, base_dir=None) -> Library:
    lib = Library(zotero_dir)
    if base_dir:
        b = Path(base_dir).expanduser()
        if not b.is_dir():
            lib.close()
            raise ZoteroError(f"基础目录「{b}」不存在")
        lib.prefs["baseAttachmentPath"] = str(b)
    return lib


def where(lib: Library) -> str:
    if lib.export:
        miss = "；包里没有附件文件，导出时可能没勾「导出文件」" if not lib.packed_files else ""
        return f"Zotero 导出包：{lib.dir}{miss}"
    v = f"（Zotero {lib.version}）" if lib.version else ""
    return f"Zotero 数据目录：{lib.dir}{v}"


# ---------------------------------------------------------------- 导出包

# Zotero「文件 → 导出…」选 Zotero RDF、勾上「导出文件」：一个文件夹，里面是 名字.rdf 和 files/<编号>/文件。
# 用在 Zotero 不在这台电脑上、或者网页上传（把这个文件夹压成 zip）的时候。
_NS = {"rdf": "http://www.w3.org/1999/02/22-rdf-syntax-ns#", "z": "http://www.zotero.org/namespaces/export#",
       "dc": "http://purl.org/dc/elements/1.1/", "dcterms": "http://purl.org/dc/terms/",
       "bib": "http://purl.org/net/biblio#", "foaf": "http://xmlns.com/foaf/0.1/",
       "link": "http://purl.org/rss/1.0/modules/link/", "prism": "http://prismstandard.org/namespaces/1.2/basic/"}
RDF_, Z_, DC_, DCT_, BIB_, FOAF_, LINK_, PRISM_ = (_NS[k] for k in ("rdf", "z", "dc", "dcterms", "bib", "foaf", "link", "prism"))
EXPORT_MAX_BYTES = 1 << 30     # 解压出来的文件合计
EXPORT_MAX_MEMBERS = 20000
EXPORT_MAX_RDF = 64 << 20
EXPORT_HOW = ("在 Zotero 左栏右键这个分类 →「导出分类…」（整个文库是「文件 → 导出文献库…」），格式选「Zotero RDF」，"
              "勾上「导出文件」和「导出笔记」，导出的是一个文件夹")
CONTAINER_FIELD = {"journalArticle": "publicationTitle", "magazineArticle": "publicationTitle",
                   "newspaperArticle": "publicationTitle", "bookSection": "bookTitle",
                   "encyclopediaArticle": "encyclopediaTitle", "dictionaryEntry": "dictionaryTitle",
                   "conferencePaper": "proceedingsTitle", "webpage": "websiteTitle", "blogPost": "blogTitle",
                   "forumPost": "forumTitle"}


def _uri(tag: str) -> str:
    return tag[1:].replace("}", "", 1) if tag.startswith("{") else tag


class _Graph:
    """RDF/XML 读成 节点 → {types, props: [(谓词, 文字 或 ("ref", 节点))]}。只认 Zotero 导出时会写的那些写法。"""

    def __init__(self, root):
        self.nodes: dict[str, dict] = {}
        self._n = 0
        for el in root:
            self._node(el)

    def _node(self, el) -> str:
        a = el.get(f"{{{RDF_}}}about") or el.get(f"{{{RDF_}}}nodeID")
        if a is None and el.get(f"{{{RDF_}}}ID"):
            a = "#" + el.get(f"{{{RDF_}}}ID")
        if a is None:
            self._n += 1
            a = f"_:b{self._n}"
        n = self.nodes.setdefault(a, {"types": set(), "props": []})
        if _uri(el.tag) != RDF_ + "Description":
            n["types"].add(_uri(el.tag))
        for k, v in el.attrib.items():
            if not k.startswith(f"{{{RDF_}}}") and not k.startswith("{http://www.w3.org/XML/1998/namespace}"):
                n["props"].append((_uri(k), v))
        li = 0
        for p in el:
            pred = _uri(p.tag)
            if pred == RDF_ + "li":
                li += 1
                pred = f"{RDF_}_{li}"
            res = p.get(f"{{{RDF_}}}resource")
            if res is None and p.get(f"{{{RDF_}}}nodeID"):
                res = p.get(f"{{{RDF_}}}nodeID")
            if res is not None:
                if pred == RDF_ + "type":
                    n["types"].add(res)
                else:
                    n["props"].append((pred, ("ref", res)))
                continue
            kids = list(p)
            if kids:
                n["props"].append((pred, ("ref", self._node(kids[0]))))
            else:
                n["props"].append((pred, p.text or ""))
        return a

    def get(self, nid) -> dict:
        return self.nodes.get(nid) or {"types": set(), "props": []}

    def lits(self, nid, pred) -> list[str]:
        return [v.strip() for p, v in self.get(nid)["props"] if p == pred and isinstance(v, str) and v.strip()]

    def lit(self, nid, pred) -> str:
        x = self.lits(nid, pred)
        return x[0] if x else ""

    def refs(self, nid, pred) -> list[str]:
        return [v[1] for p, v in self.get(nid)["props"] if p == pred and isinstance(v, tuple)]

    def seq(self, nid) -> list[str]:
        out = []
        for p, v in self.get(nid)["props"]:
            m = re.fullmatch(re.escape(RDF_) + r"_(\d+)", p)
            if m and isinstance(v, tuple):
                out.append((int(m[1]), v[1]))
        return [x for _, x in sorted(out)]


def _zip_name(info) -> str:
    """Windows 自带压缩的中文文件名是 GBK，又没标 UTF-8，zipfile 会按 cp437 读成乱码。"""
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    for enc in ("utf-8", "gbk"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return name


class ExportLibrary(Library):
    """Zotero RDF 导出包（文件夹、.rdf 或压成的 zip），用法和 Library 一样。zip 只解出 RDF 里提到的文件。"""

    export = True

    def __init__(self, path: Path):
        import zipfile
        self.path = path
        self.dir = path.name
        self.prefs, self.version, self.schema = {}, "", {}
        self.db = None
        self.libraries, self.group_ids = {1: "导出包"}, {}
        self.user_id = None
        self.deleted_items: set = set()
        self.packed_files = 0
        self._used = 0
        self._zip = None
        self._tmp = _mkdtemp()
        try:
            if path.is_file() and path.suffix.lower() == ".zip":
                try:
                    self._zip = zipfile.ZipFile(path)
                except (zipfile.BadZipFile, OSError):
                    raise ZoteroError(f"「{path.name}」不是能打开的 zip，可能没传完整，重新压缩一次再试") from None
                data, self._rdf_dir = self._zip_rdf()
            else:
                rdf = self._find_rdf(path)
                self._root = (path if path.is_dir() else rdf.parent).resolve()
                if rdf.stat().st_size > EXPORT_MAX_RDF:
                    raise ZoteroError(f"「{rdf.name}」太大，不像是 Zotero 导出的题录")
                data, self._rdf_dir = rdf.read_bytes(), rdf.parent.resolve()
            self._load(data)
        except Exception:
            self.close()
            raise

    def close(self):
        if self._zip is not None:
            self._zip.close()
            self._zip = None
        shutil.rmtree(self._tmp, ignore_errors=True)

    # ---- 找 RDF、取文件 ----

    def _find_rdf(self, path: Path) -> Path:
        if path.is_file():
            if path.suffix.lower() != ".rdf":
                raise ZoteroError(f"「{path.name}」不是 Zotero 导出包。{EXPORT_HOW}，把那个文件夹（或压成的 zip）给我")
            return path
        if not path.is_dir():
            raise ZoteroError(f"找不到「{path}」")
        hits = sorted(path.glob("*.rdf")) or sorted(path.glob("*/*.rdf"))
        if not hits:
            raise ZoteroError(f"「{path.name}」里没有 .rdf 文件，不是 Zotero RDF 格式的导出包。{EXPORT_HOW}")
        if len(hits) > 1:
            raise ZoteroError(f"「{path.name}」里有 {len(hits)} 个 .rdf：" + "、".join(h.name for h in hits[:5])
                              + "。一次给一个导出包")
        return hits[0]

    def _zip_rdf(self) -> tuple[bytes, str]:
        import posixpath
        infos = self._zip.infolist()
        if len(infos) > EXPORT_MAX_MEMBERS:
            raise ZoteroError("压缩包里的文件太多了，不像是一个分类的导出包")
        self._members = {}
        for i in infos:
            name = _zip_name(i).replace("\\", "/")
            if i.is_dir() or name.startswith("__MACOSX/") or "/._" in "/" + name:
                continue
            self._members[name] = i
        rdfs = [n for n in self._members if n.lower().endswith(".rdf")]
        if not rdfs:
            raise ZoteroError(f"压缩包里没有 .rdf 文件，不是 Zotero RDF 格式的导出包。{EXPORT_HOW}，把整个文件夹压成 zip 再传")
        if len(rdfs) > 1:
            raise ZoteroError(f"压缩包里有 {len(rdfs)} 个 .rdf：" + "、".join(posixpath.basename(n) for n in rdfs[:5])
                              + "。一次传一个导出包")
        info = self._members[rdfs[0]]
        if info.file_size > EXPORT_MAX_RDF:
            raise ZoteroError("压缩包里的 .rdf 太大，不像是 Zotero 导出的题录")
        with self._zip.open(info) as f:
            data = f.read(EXPORT_MAX_RDF + 1)
        if len(data) > EXPORT_MAX_RDF:
            raise ZoteroError("压缩包里的 .rdf 太大，不像是 Zotero 导出的题录")
        return data, posixpath.dirname(rdfs[0])

    def _fetch(self, rel: str) -> Path | None:
        """RDF 里写的附件相对路径 → 本地文件；出了导出包范围的、链接、找不到的返回 None。"""
        import posixpath
        from urllib.parse import unquote
        rel = (rel or "").strip()
        if not rel or re.match(r"^[a-z][a-z0-9+.-]*:", rel, re.I) or rel.startswith(("/", "\\")):
            return None
        for cand in dict.fromkeys((rel, unquote(rel))):
            cand = cand.replace("\\", "/")
            if self._zip is None:
                p = (self._rdf_dir / cand).resolve()
                if (p == self._root or self._root in p.parents) and p.is_file():
                    return p
                continue
            norm = posixpath.normpath(posixpath.join(self._rdf_dir, cand))
            if norm.startswith("../") or norm == ".." or norm.startswith("/"):
                continue
            info = self._members.get(norm)
            if info is None or (info.external_attr >> 16) & 0o170000 == 0o120000:  # 符号链接不解
                continue
            return self._extract(info, posixpath.basename(norm))
        return None

    def _extract(self, info, name: str) -> Path:
        d = self._tmp / f"f{len(list(self._tmp.iterdir()))}"
        d.mkdir()
        dst = d / (safe(name, 120) or "附件")
        with self._zip.open(info) as src, open(dst, "wb") as out:
            while True:
                b = src.read(1 << 20)
                if not b:
                    break
                self._used += len(b)
                if self._used > EXPORT_MAX_BYTES:
                    raise ZoteroError("导出包解压出来太大了（超过 1 GB），请把分类拆小一点再导出")
                out.write(b)
        return dst

    # ---- 读 RDF ----

    def _load(self, data: bytes):
        import xml.etree.ElementTree as ET
        head = data[:4096].lower()
        if b"<!doctype" in head or b"<!entity" in data.lower():
            raise ZoteroError("这个 .rdf 不是 Zotero 导出的格式")
        try:
            root = ET.fromstring(data)
        except ET.ParseError as e:
            raise ZoteroError(f"这个 .rdf 读不出来（{e}），可能没导出完整，重新导出一次") from None
        if _uri(root.tag) != RDF_ + "RDF":
            raise ZoteroError("这个 .rdf 不是 Zotero 导出的格式")
        g = _Graph(root)
        typed = {nid: g.lit(nid, Z_ + "itemType") for nid in g.nodes}
        typed = {k: v for k, v in typed.items() if v}
        if not typed:
            raise ZoteroError(f"这个 .rdf 里没有 Zotero 的题录，导出格式可能选成了别的 RDF。{EXPORT_HOW}")
        linked = {r for nid, t in typed.items() if t not in ("attachment", "note") for r in g.refs(nid, LINK_ + "link")}
        self._items: dict[int, Item] = {}
        ids: dict[str, int] = {}
        att_no = [0]
        for nid, t in typed.items():
            if t == "note" or (t == "attachment" and nid in linked):
                continue
            iid = len(ids) + 1
            ids[nid] = iid
            self._items[iid] = self._item(g, nid, t, iid, att_no)
        self.item_types = {}
        cols: dict[int, Collection] = {}
        cid_of: dict[str, int] = {}
        for nid, n in g.nodes.items():
            if Z_ + "Collection" in n["types"]:
                cid_of[nid] = len(cid_of) + 1
                cols[cid_of[nid]] = Collection(cid_of[nid], g.lit(nid, DC_ + "title") or "未命名分类", None, 1, "")
        self._col_items: dict[int, list[int]] = {}
        for nid, cid in cid_of.items():
            for r in g.refs(nid, DCT_ + "hasPart"):
                if r in cid_of:
                    cols[cid_of[r]].parent = cid
                elif r in ids:
                    self._col_items.setdefault(cid, []).append(ids[r])
                    self._items[ids[r]].collections.append(cid)
        self.collections = cols
        for c in cols.values():
            if c.parent in cols:
                cols[c.parent].children.append(c.id)
        for c in cols.values():
            parts, x, seen = [], c, set()
            while x and x.id not in seen:
                seen.add(x.id)
                parts.append(x.name)
                x = cols.get(x.parent) if x.parent else None
            c.path = "/".join(reversed(parts))
            c.children.sort(key=lambda i: _sort_key(cols[i].name))

    def _ids(self, g: _Graph, nid: str, f: dict):
        for v in g.lits(nid, DC_ + "identifier"):
            m = re.match(r"(DOI|ISSN|ISBN)\s+(.+)", v)
            if m:
                f.setdefault(m[1], m[2].strip())
        for r in g.refs(nid, DC_ + "identifier"):
            if DCT_ + "URI" in g.get(r)["types"] and g.lit(r, RDF_ + "value"):
                f.setdefault("url", g.lit(r, RDF_ + "value"))

    def _item(self, g: _Graph, nid: str, t: str, iid: int, att_no: list) -> Item:
        f: dict = {}
        for p, v in g.get(nid)["props"]:
            if p.startswith(Z_) and isinstance(v, str) and v.strip() and p != Z_ + "itemType":
                f.setdefault(p[len(Z_):], v.strip())
        for key, pred in (("title", DC_ + "title"), ("date", DC_ + "date"), ("pages", BIB_ + "pages"),
                          ("abstractNote", DCT_ + "abstract"), ("extra", DC_ + "description"),
                          ("rights", DC_ + "rights"), ("edition", PRISM_ + "edition"),
                          ("volume", PRISM_ + "volume"), ("issue", PRISM_ + "number")):
            if g.lit(nid, pred):
                f[key] = g.lit(nid, pred)
        if g.lit(nid, DC_ + "type"):
            f["thesisType" if t == "thesis" else "type"] = g.lit(nid, DC_ + "type")
        if g.lit(nid, DCT_ + "dateSubmitted"):
            f.setdefault("accessDate", g.lit(nid, DCT_ + "dateSubmitted"))
        self._ids(g, nid, f)
        if not f.get("url") and re.match(r"https?://", nid):
            f["url"] = nid
        for r in g.refs(nid, DCT_ + "isPartOf"):
            self._container(g, r, t, f)
        for r in g.refs(nid, DC_ + "publisher"):
            name = g.lit(r, FOAF_ + "name")
            if name:
                f.setdefault({"thesis": "university", "report": "institution"}.get(t, "publisher"), name)
        for r in g.refs(nid, BIB_ + "presentedAt"):
            if g.lit(r, DC_ + "title"):
                f.setdefault("conferenceName", g.lit(r, DC_ + "title"))
        creators = []
        for p, v in g.get(nid)["props"]:
            if not isinstance(v, tuple):
                continue
            if p in (BIB_ + "authors", BIB_ + "editors", BIB_ + "contributors") or \
                    (p.startswith(Z_) and p.endswith("s") and p != Z_ + "Attachments"):
                role = p.rsplit("#", 1)[-1][:-1]
                for person in g.seq(v[1]):
                    last, first = g.lit(person, FOAF_ + "surname"), g.lit(person, FOAF_ + "givenName")
                    if last or first:
                        creators.append(Creator(last, first, not first, role))
        tags = []
        for p, v in g.get(nid)["props"]:
            if p != DC_ + "subject":
                continue
            if isinstance(v, str):
                if v.strip():
                    tags.append(v.strip())
            elif DCT_ + "LCC" in g.get(v[1])["types"]:
                f.setdefault("callNumber", g.lit(v[1], RDF_ + "value"))
            elif g.lit(v[1], RDF_ + "value"):
                tags.append(g.lit(v[1], RDF_ + "value"))
        notes = [x for x in (note_text(g.lit(r, RDF_ + "value")) for r in g.refs(nid, DCT_ + "isReferencedBy")) if x]
        if t == "attachment":
            atts = [self._att(g, nid, att_no)]
        else:
            atts = [self._att(g, r, att_no) for r in g.refs(nid, LINK_ + "link")]
        # 导出包里没有 Zotero 的条目 ID；用一个 Zotero 不会用的写法占位，写回时据此拒绝
        return Item(iid, f"rdf-{iid}", 1, t, f, creators, sorted(dict.fromkeys(tags)), atts, notes, [])

    def _container(self, g: _Graph, r: str, t: str, f: dict, depth: int = 0):
        if depth > 3:
            return
        types = g.get(r)["types"]
        title = g.lit(r, DC_ + "title")
        if BIB_ + "Part" in types:
            if title:
                f.setdefault("section", title)
        elif BIB_ + "Series" in types:
            if title:
                f.setdefault("series", title)
        else:
            if title:
                f.setdefault(CONTAINER_FIELD.get(t, "publicationTitle"), title)
            for key, pred in (("volume", PRISM_ + "volume"), ("issue", PRISM_ + "number"),
                              ("journalAbbreviation", DCT_ + "alternative")):
                if g.lit(r, pred):
                    f.setdefault(key, g.lit(r, pred))
            self._ids(g, r, f)
        for r2 in g.refs(r, DCT_ + "isPartOf"):
            self._container(g, r2, t, f, depth + 1)

    def _att(self, g: _Graph, nid: str, att_no: list) -> Attachment:
        att_no[0] += 1
        ct = g.lit(nid, LINK_ + "type")
        raw = next(iter(g.refs(nid, RDF_ + "resource")), "")
        mode_s = g.lit(nid, Z_ + "linkMode")
        f = self._fetch(raw) if raw else None
        if f is not None:
            self.packed_files += 1
        if raw:
            mode = LINK_LINKED_FILE if mode_s in ("2", "linked_file") else LINK_IMPORTED_FILE
        else:
            u = {}
            self._ids(g, nid, u)
            mode = LINK_LINKED_URL if (u.get("url") or mode_s in ("3", "linked_url")) else LINK_IMPORTED_FILE
        ext = Path(raw.replace("\\", "/").rsplit("/", 1)[-1]).suffix if raw else ""
        title = g.lit(nid, DC_ + "title")
        return Attachment(att_no[0], f"rdf-a{att_no[0]}", title, mode, ct, raw, f, att_kind(mode, ct, ext), f is not None)

    # ---- 和 Library 一样的查询 ----

    def top_item_ids(self, collection_ids) -> list[int]:
        out = []
        for c in collection_ids:
            out += self._col_items.get(c, [])
        return list(dict.fromkeys(out))

    def all_item_ids(self, library: int | None = None) -> list[int]:
        return list(self._items)

    def tagged_item_ids(self, tags: list[str], library: int | None = None) -> list[int]:
        return [i for i, it in self._items.items() if set(tags) <= set(it.tags)]

    def items(self, ids) -> list[Item]:
        return [self._items[i] for i in dict.fromkeys(ids) if i in self._items]

    def library_id(self, name: str | None) -> int | None:
        return None

    def counts(self, cid: int) -> tuple[int, int]:
        items = self.items(self.top_item_ids([cid]))
        return len(items), sum(1 for i in items if i.local_pdfs)


def open_export(path) -> ExportLibrary:
    p = Path(str(path)).expanduser()
    if not p.exists():
        raise ZoteroError(f"找不到「{p}」")
    return ExportLibrary(p)


def open_from_args(a) -> Library:
    """--zotero-export 给了导出包就读导出包，否则读本机 Zotero。"""
    exp = getattr(a, "zotero_export", None)
    if exp:
        return open_export(exp)
    return open_library(getattr(a, "zotero_dir", None), getattr(a, "base_dir", None))


def select(lib: Library, collection=None, tags=None, library=None, no_sub=False, all_=False,
           allow_all=False, opt: str = "") -> tuple[list[Item], str, dict]:
    """按分类 / 标签 / 全库选文献，返回（文献，范围说明，来源信息）。对不上或对上几个时抛 ZoteroError。
    opt：其他技能里参数的前缀（"zotero-"），提示里写对参数名。"""
    see = "先跑 list 看看分类的准确名字" if not opt else "分类名照 Zotero 左栏写"
    name = (collection or "").strip()
    tags = [t for t in (tags or []) if t and t.strip()]
    libid = lib.library_id(library)
    info: dict = {}
    if name:
        hits = lib.find_collection(name, library)
        if not hits:
            raise ZoteroError(f"Zotero 里没有叫「{name}」的分类。{see}（子分类用「父/子」写）。")
        exact = [c for c in hits if _norm(c.name) == _norm(name) or _norm(c.path) == _norm(name)]
        if len(hits) > 1:
            lines = "\n".join(f"  - {lib.collection_label(c)}" for c in hits)
            how = "用「父/子」写全路径" + (f"，或加 --{opt}library 指定文库" if len(lib.libraries) > 1 else "")
            raise ZoteroError(f"「{name}」对上了 {len(hits)} 个分类，不知道是哪个：\n{lines}\n请{how}再跑。")
        c = hits[0]
        cids = [c.id] if no_sub else lib.descendants(c.id)
        ids = lib.top_item_ids(cids)
        label = lib.collection_label(c)
        if not exact:
            print(f"按「{name}」找到分类「{label}」")
        desc = f"分类「{label}」" + ("" if no_sub or len(cids) == 1 else f"（含 {len(cids) - 1} 个子分类）")
        info = {"collection": c.path, "collection_key": c.key, "library": lib.libraries[c.library],
                "library_id": c.library, "group_id": lib.group_ids.get(c.library)}
        libid = c.library
    elif tags:
        ids = lib.all_item_ids(libid)
        desc = ""
    elif allow_all and all_:
        ids = lib.all_item_ids(libid)
        desc = "整个导出包" if lib.export else "整个文库" if libid is None else f"文库「{lib.libraries[libid]}」"
    else:
        raise ZoteroError("要写分类名" + ("、--tag 标签，或 --all 查整个文库" if allow_all else f"或 --{opt}tag 标签")
                          + ("。分类名先跑 list 看。" if not opt else "。"))
    if tags:
        keep = set(lib.tagged_item_ids(tags, libid))
        ids = [i for i in ids if i in keep]
        desc = (desc + "里" if desc else "") + "带标签「" + "」「".join(tags) + "」的"
    if not info and libid is not None and not lib.export:
        info = {"library": lib.libraries[libid], "library_id": libid, "group_id": lib.group_ids.get(libid)}
    items = [it for it in lib.items(ids) if it.type != "note"]
    items.sort(key=lambda it: (it.year or "9999", _sort_key(first_author(it)), _sort_key(it.title)))
    return items, desc, info


def first_author(it: Item) -> str:
    if not it.authors:
        return ""
    c = it.authors[0]
    return c.display if (c.single or CJK.search(c.last + c.first)) else c.last


_BAD = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def safe(s: str, n: int) -> str:
    s = unicodedata.normalize("NFC", _BAD.sub(" ", s or ""))
    s = re.sub(r"\s+", " ", s).strip(" .")
    return s[:n].rstrip(" .")


def file_name(no: int, width: int, it: Item, ext=".pdf", extra="") -> str:
    parts = [f"{no:0{width}d}"]
    a = safe(first_author(it), 16)
    if a:
        parts.append(a + ("等" if len(it.authors) > 1 and CJK.search(a) else (" et al" if len(it.authors) > 1 else "")))
    if it.year:
        parts.append(it.year)
    parts.append(safe(it.title, 40) or "无题名")
    return "_".join(parts) + extra + ext


def md5(p: Path) -> str:
    h = hashlib.md5()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def text_problem(path: Path) -> str:
    """看前三页有没有文字层：''、扫描件、加密、打不开。没装 pypdfium2 时返回 ''。"""
    try:
        import pypdfium2 as pdfium
    except ImportError:
        return ""
    try:
        doc = pdfium.PdfDocument(str(path))
    except Exception as e:  # noqa: BLE001
        return "加密" if "password" in str(e).lower() else "打不开"
    try:
        n = min(len(doc), 3)
        alnum = 0
        for i in range(n):
            page = doc[i]
            tp = page.get_textpage()
            alnum += sum(1 for ch in (tp.get_text_range() or "") if ch.isalnum())
            tp.close()
            page.close()
    except Exception:  # noqa: BLE001
        return "打不开"
    finally:
        doc.close()
    if n == 0:
        return "打不开"
    return "扫描件" if alnum < 80 * n else ""


FIX = {
    "有": "",
    "扫描件": "扫描版 PDF，没有文字层：AI 读不出字。请用 WPS、Acrobat 的「OCR 文字识别」转成能选中文字的 PDF，"
             "拖到 Zotero 里这条文献上，再跑一次",
    "加密": "PDF 有打开密码：用密码打开后另存一份不带密码的，拖到 Zotero 里这条文献上",
    "打不开": "PDF 打不开（文件可能没下载完或已损坏）：重新下载 PDF，拖到 Zotero 里这条文献上",
    "没下载到本机": "Zotero 里有这个附件，但这台电脑上没有文件（多半是在别的电脑上加的，文件没同步下来）："
                 "在 Zotero 里双击附件，能从云端下载就会下到本机；下不了的，重新下载 PDF 拖到这条文献上",
    "链接的文件不见了": "附件是「链接到文件」，原来的位置现在没有这个文件（被移动、改名或删了）："
                    "在 Zotero 里双击附件，按提示「定位…」重新找到文件",
    "基础目录没设": "附件用的是相对路径（ZotFile、Attanger 这类插件放的），但没读到基础目录：在 Zotero 设置 → 高级 → "
                "文件和文件夹 里看「链接附件的基础目录」，把路径告诉我，加 --base-dir 再跑",
    "只有网页快照": "只存了网页（知网、万方、期刊网站上一键抓的常这样），没有 PDF：到原网页下载 PDF，"
                "拖到 Zotero 里这条文献上（成为它的附件），再跑一次",
    "CAJ": "是知网的 CAJ 格式，AI 读不了：到知网下载页选「PDF 下载」重新下载，或用 CAJViewer 另存为 PDF，"
           "拖到 Zotero 里这条文献上",
    "只有链接": "附件只是一个网址：在 Zotero 里选中这条，右键「查找可用的 PDF」；找不到的到期刊网站或知网下载 PDF，拖到这条上",
    "没有附件": "这条只有题录，没有附件：在 Zotero 里选中这条，右键「查找可用的 PDF」；找不到的到期刊网站或知网下载 PDF，拖到这条上",
    "导出包里没有": "Zotero 里有这个 PDF，但导出包里没有文件：导出时要勾上「导出文件」；勾了还没有的，是导出的那台电脑上"
               "也没有这个文件，在 Zotero 里双击附件看能不能打开，打不开就重新下载 PDF 拖到这条文献上，再导出一次",
    "其他格式": "附件不是 PDF（Word、EPUB 等）：要 AI 读的话转成 PDF 拖到这条文献上；或者直接把那个文件发给我",
}


def pdf_state(lib: Library, it: Item) -> tuple[str, list]:
    """返回（状态，可用的 PDF 附件，主文在前）。"""
    pdfs = it.local_pdfs
    if pdfs:
        return "有", sorted(pdfs, key=_main_first)
    if it.pdfs and lib.export:
        return "导出包里没有", []
    if it.pdfs:
        a = it.pdfs[0]
        if a.path_raw.startswith("attachments:") and not lib.prefs.get("baseAttachmentPath"):
            return "基础目录没设", []
        if a.link_mode == LINK_LINKED_FILE:
            return "链接的文件不见了", []
        return "没下载到本机", []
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


_SUPP = re.compile(r"supplement|supporting|appendix|附录|补充材料|支撑材料|附件", re.I)


def _main_first(a) -> tuple:
    name = f"{a.title} {a.file.name if a.file else ''}"
    return (1 if _SUPP.search(name) else 0,)


MANIFEST = "清单.json"


def pick(lib: Library, items: list[Item], out: Path, scope: str = "", info: dict | None = None,
         all_pdf: bool = False, tool: str = "zotero_tool pick") -> tuple[list[dict], int, bool]:
    """把 PDF 复制到 out，按「编号_作者_年份_题名」改名；写 清单.json、题录.ris、题录.bib、我的高亮和笔记.md、
    网页快照。返回（每篇一行，删掉的旧文件数，有没有高亮笔记）。只删上次复制出来、大小没变的文件。"""
    import datetime as _dt
    out.mkdir(parents=True, exist_ok=True)
    old = _old_files(out)
    width = max(2, len(str(len(items))))
    rows, made = [], set()
    snap_dir = out / "网页快照"
    for no, it in enumerate(items, 1):
        state, pdfs = pdf_state(lib, it)
        row = {"no": no, "key": it.key, "library_id": it.library, "type": it.type, "title": it.title,
               "authors": it.author_text, "year": it.year, "source": it.source, "doi": it.f("DOI"),
               "url": it.f("url"), "tags": it.tags,
               "collections": [lib.collections[c].path for c in it.collections if c in lib.collections],
               "status": state, "files": [], "snapshot": "",
               "highlights": sum(len(x.annotations) for x in it.attachments), "notes": len(it.notes),
               "record": record(it), "annotations": annotations_text(it)}
        use = pdfs if all_pdf else pdfs[:1]
        for k, att in enumerate(use):
            name = file_name(no, width, it, extra="" if k == 0 else f"_附件{k + 1}")
            dst = out / name
            shutil.copy2(att.file, dst)
            made.add(name)
            prob = text_problem(dst)
            row["files"].append({"file": name, "attachment_key": att.key, "md5": md5(dst),
                                 "size": dst.stat().st_size, "problem": prob})
            if k == 0 and prob:
                row["status"] = prob
        if len(pdfs) > len(use):
            row["more_pdfs"] = len(pdfs) - len(use)
        if state == "只有网页快照":
            snap = next((x for x in it.attachments if x.kind == "html" and x.exists), None)
            if snap:
                txt = html_text(snap.file.read_text(encoding="utf-8", errors="replace"))
                if len(txt) > 200:
                    snap_dir.mkdir(exist_ok=True)
                    name = file_name(no, width, it, ext=".md")
                    (snap_dir / name).write_text(f"# {it.title}\n\n（Zotero 里存的网页快照正文，不是论文全文）\n\n{txt}\n",
                                                 encoding="utf-8")
                    made.add("网页快照/" + name)
                    row["snapshot"] = "网页快照/" + name
        row["fix"] = FIX.get(row["status"], "")
        if row["snapshot"]:
            row["fix"] += "。网页正文已存进「网页快照」文件夹，可以先参考"
        rows.append(row)
    removed = _clean_old(out, old, made)
    manifest = {"tool": tool, "generated": _dt.datetime.now().isoformat(timespec="seconds"),
                "zotero_dir": str(lib.dir), "zotero_version": lib.version, "scope": scope, **(info or {}),
                **({"export": True} if lib.export else {}),
                "items": rows}
    (out / MANIFEST).write_text(json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8")
    (out / "题录.ris").write_text(to_ris(items), encoding="utf-8")
    (out / "题录.bib").write_text(to_bib(items), encoding="utf-8")
    hl = highlights_md(items, rows)
    hl_path = out / "我的高亮和笔记.md"
    if hl:
        hl_path.write_text(hl, encoding="utf-8")
    elif hl_path.exists() and "我的高亮和笔记.md" in old:
        hl_path.unlink()
    return rows, removed, bool(hl)


def read_manifest(folder: Path) -> dict | None:
    """文件夹里有从 Zotero 复制出来时写的 清单.json 就读出来，没有返回 None。"""
    p = folder / MANIFEST
    if not p.is_file():
        return None
    try:
        m = json.loads(p.read_text(encoding="utf-8"))
    except ValueError:
        return None
    return m if isinstance(m, dict) and "zotero_dir" in m and isinstance(m.get("items"), list) else None


AUX_FILES = {MANIFEST, "清单.md", "清单.xlsx", "题录.ris", "题录.bib", "我的高亮和笔记.md"}


def is_aux(rel: str) -> bool:
    """复制 PDF 时一起写出来的清单、题录、网页快照。"""
    rel = rel.replace("\\", "/")
    return rel in AUX_FILES or rel.startswith("网页快照/")


def _old_files(out: Path) -> dict:
    """上次复制出来的文件：文件名 → 大小。"""
    p = out / MANIFEST
    if not p.is_file():
        return {}
    try:
        m = json.loads(p.read_text(encoding="utf-8"))
    except ValueError:
        return {}
    old = {"我的高亮和笔记.md": -1}
    for r in m.get("items", []):
        for f in r.get("files", []):
            old[f["file"]] = f.get("size")
        if r.get("snapshot"):
            old[r["snapshot"]] = -1
    return old


def _clean_old(out: Path, old: dict, made: set) -> int:
    n = 0
    for name, size in old.items():
        p = out / name
        if name in made or name == "我的高亮和笔记.md" or not p.is_file():
            continue
        # 只删大小没变的（就是上次复制的那份）；用户改过的留着
        if size == -1 or p.stat().st_size == size:
            p.unlink()
            n += 1
    return n


def highlights_md(items: list[Item], rows: list[dict]) -> str:
    out = []
    for it, r in zip(items, rows):
        ann = [x for att in it.attachments for x in att.annotations if x.text or x.comment]
        if not ann and not it.notes:
            continue
        head = f"## {r['no']:02d} {it.title}"
        meta = "，".join(x for x in (it.author_text, it.year) if x)
        out += [head, ""] + ([f"{meta}", ""] if meta else [])
        for x in ann:
            page = f"第 {x.page_label} 页" if x.page_label else (f"第 {x.page_index + 1} 页" if x.page_index is not None else "")
            line = f"- 〔{x.type}{'，' + page if page else ''}〕"
            if x.text:
                line += x.text.replace("\n", " ")
            if x.comment:
                line += ("　——我的批注：" if x.text else "我的批注：") + x.comment.replace("\n", " ")
            out.append(line)
        for n in it.notes:
            out += ["", "**我的笔记**", ""] + [f"> {ln}" for ln in n.splitlines()]
        out.append("")
    if not out:
        return ""
    return "# 我在 Zotero 里的高亮和笔记\n\n页码是 PDF 上印的页码（没有时按第几页算）。原文照 Zotero 里存的，没改。\n\n" + "\n".join(out)


def cell(s) -> str:
    return str(s or "").replace("|", "／").replace("\n", " ")


def todo_table(rows: list[dict]) -> list[str]:
    """没有能读的 PDF 的几篇：「要你补的」表（markdown 行）。"""
    bad = [r for r in rows if not r["files"] or r["status"] != "有"]
    if not bad:
        return []
    L = ["| 编号 | 题名 | 情况 | 怎么补 |", "|---|---|---|---|"]
    for r in bad:
        L.append(f"| {r['no']:02d} | {cell(r['title'])[:40]} | {r['status']} | {cell(r['fix'])} |")
    return L


def record(it: Item) -> dict:
    """一条文献的题录（给其他技能用）：作者是「名 姓」或中文全名的列表，年份是整数。"""
    names = []
    for c in it.authors:
        if c.single or not c.first:
            names.append(c.last)
        elif CJK.search(c.last + c.first):
            names.append(c.last + c.first)
        else:
            names.append(f"{c.first} {c.last}")
    return {"title": it.title, "authors": names, "year": int(it.year) if it.year else None, "venue": it.source,
            "volume": it.f("volume"), "issue": it.f("issue"), "pages": it.f("pages"), "doi": it.f("DOI"),
            "url": it.f("url"), "language": it.f("language"), "abstract": it.f("abstractNote"),
            "zotero_type": it.type, "key": it.key, "library_id": it.library}


def annotations_text(it: Item, limit: int = 40) -> list[str]:
    """用户在 Zotero 里的高亮、批注（带页码），一条一行。"""
    out = []
    for att in it.attachments:
        for x in att.annotations:
            if not (x.text or x.comment):
                continue
            page = f"第 {x.page_label} 页" if x.page_label else (f"第 {x.page_index + 1} 页" if x.page_index is not None else "")
            line = f"〔{x.type}{'，' + page if page else ''}〕" + (x.text or "").replace("\n", " ")
            if x.comment:
                line += ("　——批注：" if x.text else "批注：") + x.comment.replace("\n", " ")
            out.append(line)
    return out[:limit]


def add_args(p, prefix: str = "zotero"):
    """给其他技能加 --zotero 分类 等参数。"""
    p.add_argument(f"--{prefix}", metavar="分类", help="直接用本机 Zotero 里这个分类的文献（「父/子」写全路径）")
    p.add_argument(f"--{prefix}-tag", action="append", metavar="标签", help="只要 Zotero 里带这个标签的，可以写几个")
    p.add_argument(f"--{prefix}-library", metavar="群组名", help="Zotero 群组文库")
    p.add_argument(f"--{prefix}-no-sub", action="store_true", help="不含子分类")
    p.add_argument("--zotero-dir", help="Zotero 数据目录（找不到时用）")
    p.add_argument("--zotero-export", metavar="导出包",
                   help="Zotero 导出的 Zotero RDF 文件夹（或压成的 zip）；Zotero 不在这台电脑上时用")
    p.add_argument("--base-dir", help="Zotero 链接附件的基础目录（ZotFile 等插件用）")


def wants(a) -> bool:
    return bool(getattr(a, "zotero", None) or getattr(a, "zotero_tag", None) or getattr(a, "zotero_export", None))


def export_root(lib: Library) -> Collection | None:
    """导出包是右键一个分类导出的（只有一个顶层分类、所有文献都在它下面）：返回这个分类。"""
    roots = [c for c in lib.collections.values() if c.parent not in lib.collections]
    if not lib.export or len(roots) != 1:
        return None
    inside = set(lib.top_item_ids(lib.descendants(roots[0].id)))
    return roots[0] if set(lib.all_item_ids()) <= inside else None


def select_from_args(lib: Library, a) -> tuple[list[Item], str, dict]:
    name, tags = a.zotero, a.zotero_tag
    if lib.export and not name:
        root = export_root(lib)
        if root and not tags:
            name = root.path
        elif not root:
            return select(lib, None, tags, None, False, all_=True, allow_all=True, opt="zotero-")
    return select(lib, name, tags, a.zotero_library, a.zotero_no_sub, opt="zotero-")


# ---------------------------------------------------------------- 导出题录

RIS_TYPE = {"journalArticle": "JOUR", "book": "BOOK", "bookSection": "CHAP", "conferencePaper": "CPAPER",
            "thesis": "THES", "report": "RPRT", "webpage": "ELEC", "preprint": "UNPB", "newspaperArticle": "NEWS",
            "magazineArticle": "MGZN", "patent": "PAT", "dataset": "DATA", "standard": "STAND", "statute": "STAT",
            "manuscript": "UNPB", "presentation": "SLIDE", "map": "MAP", "film": "VIDEO", "computerProgram": "COMP"}
BIB_TYPE = {"journalArticle": "article", "magazineArticle": "article", "newspaperArticle": "article",
            "book": "book", "bookSection": "incollection", "conferencePaper": "inproceedings",
            "report": "techreport", "webpage": "online", "preprint": "online", "patent": "patent",
            "dataset": "dataset", "standard": "standard"}


def _pages(p: str) -> tuple[str, str]:
    m = re.match(r"\s*([^\-–—~～]+?)\s*[\-–—~～]+\s*(.+?)\s*$", p or "")
    return (m[1], m[2]) if m else ((p or "").strip(), "")


def to_ris(items: list[Item]) -> str:
    out = []
    for it in items:
        if it.type == "note":
            continue
        rows = [("TY", RIS_TYPE.get(it.type, "GEN")), ("TI", it.title)]
        rows += [("AU", c.display) for c in it.authors if c.role == "author" or not any(x.role == "author" for x in it.creators)]
        rows += [("A2", c.display) for c in it.creators if c.role == "editor"]
        d = it.f("date")
        rows += [("PY", it.year), ("DA", _ris_date(d))]
        src = it.source
        if it.type in ("journalArticle", "magazineArticle", "newspaperArticle"):
            rows += [("T2", src), ("J2", it.f("journalAbbreviation"))]
        elif it.type in ("thesis", "report", "book"):
            rows += [("PB", src)]
        else:
            rows += [("T2", src)]
        if it.type not in ("thesis", "report", "book") and it.f("publisher"):
            rows.append(("PB", it.f("publisher")))
        sp, ep = _pages(it.f("pages"))
        rows += [("VL", it.f("volume")), ("IS", it.f("issue")), ("SP", sp), ("EP", ep), ("SN", it.f("ISSN") or it.f("ISBN")),
                 ("DO", it.f("DOI")), ("UR", it.f("url")), ("LA", it.f("language")), ("AB", it.f("abstractNote"))]
        rows += [("KW", t) for t in it.tags]
        rows += [("ID", it.key)]
        out += [f"{k}  - {_one_line(v)}" for k, v in rows if str(v).strip()]
        out += ["ER  - ", ""]
    return "\n".join(out)


def _ris_date(d: str) -> str:
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", d or "")
    if not m:
        return ""
    y, mo, da = m.groups()
    if mo == "00":
        return ""
    return f"{y}/{mo}/{'' if da == '00' else da}"


def _one_line(v) -> str:
    return re.sub(r"\s*\n\s*", " ", str(v)).strip()


_BIB_ESC = str.maketrans({"&": r"\&", "%": r"\%", "#": r"\#", "_": r"\_", "$": r"\$"})


def _bib(v: str) -> str:
    v = _one_line(v).replace("{", "(").replace("}", ")")
    return v.translate(_BIB_ESC)


def cite_key(it: Item, used: set[str]) -> str:
    for line in it.f("extra").splitlines():
        m = re.match(r"\s*Citation Key:\s*(\S+)", line, re.I)
        if m:
            k = m[1]
            break
    else:
        k = it.f("citationKey")
        if not k:
            a = it.authors[0].last if it.authors else ""
            a = re.sub(r"[^A-Za-z]", "", a)
            k = f"{a or 'ref'}{it.year}_{it.key.replace('rdf-', 'n')}"
    base, n = k, 2
    while k in used:
        k, n = f"{base}_{n}", n + 1
    used.add(k)
    return k


def to_bib(items: list[Item]) -> str:
    out, used = [], set()
    for it in items:
        if it.type == "note":
            continue
        t = BIB_TYPE.get(it.type, "misc")
        if it.type == "thesis":
            t = "mastersthesis" if re.search(r"硕士|master", it.f("thesisType") + it.f("type"), re.I) else "phdthesis"
        rows = [("title", _bib(it.title)),
                ("author", " and ".join(_bib(c.display) for c in it.authors)),
                ("year", it.year)]
        src = _bib(it.source)
        key = {"article": "journal", "incollection": "booktitle", "inproceedings": "booktitle",
               "phdthesis": "school", "mastersthesis": "school", "techreport": "institution"}.get(t, "publisher")
        if t == "book":
            key = "publisher"
        rows.append((key, src))
        sp, ep = _pages(it.f("pages"))
        rows += [("volume", _bib(it.f("volume"))), ("number", _bib(it.f("issue"))),
                 ("pages", f"{sp}--{ep}" if ep else sp), ("doi", it.f("DOI")), ("url", it.f("url")),
                 ("language", _bib(it.f("language"))), ("keywords", _bib(", ".join(it.tags)))]
        body = ",\n".join(f"  {k} = {{{v}}}" for k, v in rows if str(v).strip())
        out.append(f"@{t}{{{cite_key(it, used)},\n{body}\n}}\n")
    return "\n".join(out)
