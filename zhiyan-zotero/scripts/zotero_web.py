"""写回 Zotero：走 Zotero 官方的网络接口（api.zotero.org），用用户自己的 API Key，改完 Zotero 同步后各台电脑都能看到。
不写本机数据库。先 plan 出改动清单（只读本机库的副本，不联网），用户确认后 apply --confirm 才改；
改之前把要动的条目原样备份，restore 能撤回。"""
from __future__ import annotations

import copy
import datetime as _dt
import json
import os
import re
import time
import urllib.error
import urllib.request
import uuid
from pathlib import Path

from zy_zotero import CJK, Item, Library, ZoteroError, note_text

SPLIT = re.compile(r"[,，;；、/]|\s和\s|\sand\s")
PLAN_JSON, PLAN_XLSX = "改动清单.json", "改动清单.xlsx"
SLEEP = time.sleep
KEY_HELP = ("API Key 在 zotero.org 登录后建：右上角 Settings → Security →「Create new private key」，"
            "勾上 Allow library access、Allow notes access、Allow write access；要改群组文库的，"
            "在 Default Group Permissions 里选 Read/Write。保存后把 Key 写进 ~/.zhiyan/zotero_key.txt"
            "（只写 Key 一行；Windows 是 C:\\Users\\用户名\\.zhiyan\\zotero_key.txt），不要发到对话里。")
NOT_SYNCED = ("还没同步到 zotero.org，网络接口改不到它。先在 Zotero 里打开同步（设置 → 同步，登录 zotero.org 账号）"
              "同步一次，再重新出改动清单")
EXPORT_MSG = ("这批文献是从 Zotero 导出包取的，导出包里的条目编号对不上 Zotero 里的条目，没法写回。"
              "请在装了 Zotero 的电脑上按分类名重新取一次，再出改动清单。")


# ---------------------------------------------------------------- Key 和网络接口

def key_file() -> Path:
    return Path.home() / ".zhiyan" / "zotero_key.txt"


def read_key() -> str:
    k = os.environ.get("ZOTERO_API_KEY", "").strip()
    f = key_file()
    if not k and f.exists():
        raw = f.read_bytes()
        # Windows PowerShell 5.1 的 `>` 存成 UTF-16，Set-Content -Encoding UTF8 带 BOM
        k = (raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff")
             else raw.decode("utf-8-sig", errors="ignore")).strip()
    if not k:
        raise ZoteroError("还没有 Zotero 的 API Key。" + KEY_HELP)
    if not re.fullmatch(r"[A-Za-z0-9]{10,64}", k):
        raise ZoteroError("zotero_key.txt 里的内容不像 Zotero 的 API Key（应该是一串字母和数字，只写一行）。" + KEY_HELP)
    return k


class ApiError(ZoteroError):
    def __init__(self, code: int, detail: str):
        self.code = code
        why = {403: "Zotero 不让改：Key 没有这个文库的写权限，或者 Key 已经失效",
               404: "zotero.org 上没有这一条",
               412: "这一条刚在别处被改过（可能 Zotero 正在同步）",
               428: "请求少了版本号"}.get(code, f"Zotero 的服务器返回 {code}")
        super().__init__(f"{why}（{detail.strip()[:120]}）" if detail.strip() else why)


def _num(v, default: float) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


class Api:
    def __init__(self, key: str, base: str | None = None):
        self._key = key
        self.base = (base or os.environ.get("ZOTERO_API_BASE") or "https://api.zotero.org").rstrip("/")
        self._until = 0.0
        self.calls = 0

    def __repr__(self):
        return f"Api({self.base})"

    def req(self, method: str, path: str, body=None, headers=None, ok=(200,)):
        """返回 (状态码, 响应头, JSON)。出错抛 ApiError；提示里不带 Key。"""
        h = {"Zotero-API-Key": self._key, "Zotero-API-Version": "3", "User-Agent": "zotero-writeback/1"}
        h.update(headers or {})
        data = None
        if body is not None:
            data = json.dumps(body, ensure_ascii=False).encode("utf-8")
            h["Content-Type"] = "application/json"
        for attempt in range(4):
            wait = self._until - time.time()
            if wait > 0:
                SLEEP(wait)
            r = urllib.request.Request(self.base + path, data=data, method=method, headers=h)
            self.calls += 1
            try:
                with urllib.request.urlopen(r, timeout=30) as resp:
                    code, hd, raw = resp.status, resp.headers, resp.read()
            except urllib.error.HTTPError as e:
                code, hd, raw = e.code, e.headers, e.read()
            except (urllib.error.URLError, TimeoutError, OSError) as e:
                if attempt < 3:
                    SLEEP(2 * (attempt + 1))
                    continue
                raise ZoteroError(f"连不上 Zotero 的服务器（{type(e).__name__}）。检查网络后再跑；"
                                  "已经改好的再跑会认出来，不会重复改。") from None
            b = hd.get("Backoff") if hd else None
            if b:
                self._until = time.time() + min(_num(b, 5), 120)
            if code in (429, 503) and attempt < 3:
                SLEEP(min(_num(hd.get("Retry-After") if hd else None, 5), 120))
                continue
            if code in ok:
                return code, hd, (json.loads(raw.decode("utf-8")) if raw and raw.strip() else None)
            raise ApiError(code, raw.decode("utf-8", "replace") if raw else "")
        raise ApiError(429, "请求太频繁，等几分钟再跑")


def prefix(ref, user_id) -> str:
    return f"/users/{user_id}" if ref == "user" else f"/groups/{ref}"


def check_access(api: Api, rows: list[dict], local_user: int | None) -> int:
    """核对 Key：是哪个账号的、对要改的文库有没有写权限。返回 userID。"""
    try:
        _, _, k = api.req("GET", "/keys/current")
    except ApiError as e:
        if e.code in (403, 404):
            raise ZoteroError("Zotero 不认这个 API Key（可能输错了、或已经删了）。" + KEY_HELP) from None
        raise
    uid = k.get("userID")
    if local_user and uid and int(uid) != int(local_user):
        raise ZoteroError("这个 API Key 是另一个 zotero.org 账号的，和这台电脑上 Zotero 登录的账号不一样。请用自己账号建的 Key。")
    acc = k.get("access") or {}
    bad = []
    for ref in sorted({r["lib"] for r in rows}, key=str):
        name = next(r["文库"] for r in rows if r["lib"] == ref)
        if ref == "user":
            u = acc.get("user") or {}
            if not (u.get("library") and u.get("write")):
                bad.append(f"「{name}」：Key 没勾 Allow write access")
            elif any(r["op"] == "note" and r["lib"] == "user" for r in rows) and not u.get("notes"):
                bad.append(f"「{name}」：要写笔记，Key 还要勾 Allow notes access")
        else:
            g = acc.get("groups") or {}
            gg = g.get(str(ref)) or g.get("all") or {}
            if not (gg.get("library") and gg.get("write")):
                bad.append(f"群组「{name}」：Key 没有这个群组的写权限（Default Group Permissions 选 Read/Write），"
                           "或者你在这个群组里只能看不能改")
    if bad:
        raise ZoteroError("API Key 的权限不够：" + "；".join(bad) + "。在 zotero.org 的 Settings → Security 里编辑这个 Key 再跑。")
    return int(uid)


# ---------------------------------------------------------------- 改动清单（plan，不联网）

OP_NAME = {"note": "写笔记", "creators": "拆开作者", "field": "改题录", "tags": "加标签", "collection": "放进子分类",
           "manual": "要你自己改"}
FIELD_NAME = {"language": "语言", "DOI": "DOI", "date": "日期"}


def lib_ref(lib: Library, lid: int):
    return lib.group_ids.get(lid, "user")


def _split_names(c) -> list[str]:
    return [x.strip() for x in SPLIT.split(c.last + c.first) if x.strip()]


class Planner:
    def __init__(self, lib: Library):
        self.lib = lib
        self.rows: list[dict] = []
        self._items: dict[tuple, Item | None] = {}

    def item(self, key: str, lid=None) -> Item | None:
        if (key, lid) not in self._items:
            got = self.lib.by_key(key, lid)
            self._items[(key, lid)] = got[0] if len(got) == 1 else None
        return self._items[(key, lid)]

    def add(self, it: Item, op: str, what: str, now, to, why: str, default="是", **data):
        self.rows.append({"op": op, "lib": lib_ref(self.lib, it.library), "文库": self.lib.libraries[it.library],
                          "key": it.key, "library_id": it.library, "题名": it.title or "（无题名）", "改什么": what,
                          "现在": now, "改成": to, "说明": why, "执行": default, **data})

    # ---- 素材卡写成笔记
    def cards(self, folder: Path) -> str:
        p = folder / "写回Zotero.json"
        if not p.is_file():
            raise ZoteroError(f"「{folder}」里没有 写回Zotero.json：先跑文献素材表的 build；"
                              "只有从本机 Zotero 取的文献（extract --zotero）才会生成它。")
        d = json.loads(p.read_text(encoding="utf-8"))
        if (d.get("Zotero") or {}).get("export") or any(str(n.get("key", "")).startswith("rdf-") for n in d["notes"]):
            raise ZoteroError(EXPORT_MSG)
        for n in d["notes"]:
            it = self.item(n["key"], n.get("library_id"))
            if it is None:
                self.rows.append({"op": "manual", "lib": None, "文库": "", "key": n["key"], "library_id": n.get("library_id"),
                                  "题名": n.get("题名", ""), "改什么": "写笔记", "现在": "", "改成": "", "执行": "不能改",
                                  "说明": "本机 Zotero 里找不到这一条了（可能删了），没法写"})
                continue
            has = any(t.splitlines()[0].strip() == n["title"] for t in it.notes if t.strip())
            self.add(it, "note", "写笔记", f"已有同名笔记「{n['title']}」" if has else "（没有）",
                     note_text(n["html"])[:300], ("更新已有的那条笔记，不重复加" if has else "挂在这篇文献下面")
                     + f"（素材表 {n['编号']}）", title=n["title"], html=n["html"])
        for s in d.get("skipped") or []:
            self.rows.append({"op": "manual", "lib": None, "文库": "", "key": s["key"], "library_id": s.get("library_id"),
                              "题名": s.get("题名", ""), "改什么": "写笔记", "现在": "", "改成": "", "执行": "不能改",
                              "说明": f"素材表 {s['编号']}：{s['原因']}，改好卡片重新 build 后再出清单"})
        return f"素材表「{d.get('研究主题') or folder.name}」的卡片"

    # ---- 体检查出来的：拆作者、语言；重复只列出来
    def check(self, folder: Path) -> str:
        p = folder / "体检.json"
        if not p.is_file():
            raise ZoteroError(f"「{folder}」里没有 体检.json：先跑 check。")
        d = json.loads(p.read_text(encoding="utf-8"))
        if d.get("export"):
            raise ZoteroError(EXPORT_MSG)
        seen_dup = set()
        for f in d["finds"]:
            it = self.item(f["key"], f.get("library_id"))
            if it is None:
                continue
            if f["kind"] == "author" and "挤在一个名字里" in f["problem"]:
                c = next((c for c in it.creators if CJK.search(c.last + c.first)
                          and (SPLIT.search(c.last) or SPLIT.search(c.first))), None)
                names = _split_names(c) if c else []
                if len(names) < 2:
                    continue
                self.add(it, "creators", "拆开作者", c.display, "；".join(names),
                         "一位作者一行，顺序照原来的写", src=c.display, names=names, role=c.role)
            elif f["kind"] == "lang" and CJK.search(it.title):
                self.add(it, "field", "语言", it.f("language") or "（空）", "zh-CN",
                         "按国标排参考文献时，三位以上作者写「等」而不是 et al", field="language", src=it.f("language"),
                         to_v="zh-CN")
            elif f["kind"] == "duplicate":
                grp = tuple(sorted(f.get("dups") or [f["key"]]))
                if grp in seen_dup:
                    continue
                seen_dup.add(grp)
                self.add(it, "manual", "合并重复条目", f"{len(grp)} 条重复", "合并成一条",
                         "网络接口合并不了（合并会把附件、笔记挪到一起，只能在 Zotero 里做）：" + f["fix"], default="不能改")
        return f"体检（{d.get('scope', '')}）"

    # ---- 参考文献核验查到的 DOI、年份
    def ref_check(self, folder: Path) -> str:
        p = folder / "Zotero对照.json"
        if not p.is_file():
            raise ZoteroError(f"「{folder}」里没有 Zotero对照.json：先用参考文献核验加 --zotero 跑一次。")
        d = json.loads(p.read_text(encoding="utf-8"))
        libs = {x["key"]: x.get("library_id") for x in d.get("items", [])}
        if any(str(k).startswith("rdf-") for k in libs):
            raise ZoteroError(EXPORT_MSG)
        for f in d.get("fixes", []):
            it = self.item(f["key"], libs.get(f["key"]))
            if it is None:
                continue
            if f["field"] == "DOI":
                self.add(it, "field", "DOI", it.f("DOI") or "（空）", f["suggest"], "数据库查到的 DOI",
                         field="DOI", src=it.f("DOI"), to_v=f["suggest"])
            elif f["field"] == "年份":
                old = it.f("date")
                new = re.sub(r"\d{4}", f["suggest"], old, count=1) if re.search(r"\d{4}", old) else f["suggest"]
                diff = bool(it.year)
                self.add(it, "field", "日期", old or "（空）", new,
                         ("数据库里的年份和 Zotero 不一样；网络首发和正式刊出常差一年，先对一下 PDF，确认要改再把「执行」改成「是」"
                          if diff else "数据库查到的年份"), default="否" if diff else "是",
                         field="date", src=old, to_v=new)
        return f"参考文献核验（{d.get('scope', '')}）"

    # ---- AI 按研究主题建议的标签、子分类（由你看过的 JSON）
    def suggest(self, path: Path) -> str:
        """{"标签": [{"key": 条目编号, "加": ["标签", ...]}],
            "子分类": [{"名字": "子分类名", "放在": "父分类（不写就放顶层）", "文库": "群组名（可不写）",
                       "条目": [条目编号, ...], "理由": "..."}]}"""
        try:
            d = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError) as e:
            raise ZoteroError(f"建议文件「{path}」读不出来（{type(e).__name__}），要是 UTF-8 的 JSON。") from None
        if not isinstance(d, dict):
            raise ZoteroError("建议文件的格式不对：最外层要是 {\"标签\": [...], \"子分类\": [...]}。")
        for t in d.get("标签") or []:
            it = self.item(str(t.get("key", "")), t.get("library_id"))
            add = [str(x).strip() for x in t.get("加") or [] if str(x).strip()]
            if it is None or not add:
                continue
            new = [x for x in dict.fromkeys(add) if x not in it.tags]
            if new:
                self.add(it, "tags", "加标签", "；".join(it.tags) or "（没有）", "；".join(new),
                         str(t.get("理由", "")).strip() or "按研究主题建议", tags=new)
        for c in d.get("子分类") or []:
            name = str(c.get("名字", "")).strip()
            if not name or "/" in name:
                continue
            parent = str(c.get("放在", "")).strip()
            pc = None
            if parent:
                hit = self.lib.find_collection(parent, c.get("文库"))
                hit = [h for h in hit if h.path == parent or h.name == parent] or hit
                if len(hit) != 1:
                    raise ZoteroError(f"建议里的父分类「{parent}」" + ("找不到" if not hit else "对上了好几个：" + "、".join(
                        self.lib.collection_label(h) for h in hit)) + "；把「放在」写成全路径，或加「文库」。")
                pc = hit[0]
            for k in c.get("条目") or []:
                it = self.item(str(k), pc.library if pc else None)
                if it is None:
                    continue
                if pc and it.library != pc.library:
                    continue
                same = [x for x in it.collections if self.lib.collections[x].name == name
                        and self.lib.collections[x].parent == (pc.id if pc else None)]
                if same:
                    continue
                path_ = f"{pc.path}/{name}" if pc else name
                exists = any(x.name == name and x.library == it.library and x.parent == (pc.id if pc else None)
                             for x in self.lib.collections.values())
                self.add(it, "collection", "放进子分类", "；".join(self.lib.collections[x].path for x in it.collections)
                         or "（不在分类里）", path_, ("已有这个分类" if exists else "新建这个分类")
                         + "；原来的分类不动（Zotero 里一篇可以在几个分类里）"
                         + (f"。{c['理由']}" if str(c.get("理由", "")).strip() else ""),
                         col_name=name, parent_key=pc.key if pc else None)
        return "按研究主题建议的标签和子分类"

    def finish(self):
        """没同步到 zotero.org 的条目改不了；同一条目同一处重复的去掉。"""
        ids = {}
        for r in self.rows:
            it = self._items.get((r["key"], r["library_id"])) or self.item(r["key"], r["library_id"])
            if it:
                ids[it.id] = it
        nosync = self.lib.unsynced(list(ids))
        bad = {(it.key, it.library) for i, it in ids.items() if i in nosync}
        seen = set()
        out = []
        for r in self.rows:
            sig = (r["op"], r["key"], r["library_id"], r.get("field"), r.get("col_name"), r.get("title"),
                   r["改什么"] if r["op"] == "manual" else "")
            if sig in seen:
                continue
            seen.add(sig)
            if r["op"] != "manual" and (r["key"], r["library_id"]) in bad:
                r["执行"], r["说明"] = "不能改", NOT_SYNCED
            out.append(r)
        for i, r in enumerate(out, 1):
            r["序号"] = i
        self.rows = out
        return len(bad)


def write_plan(out: Path, rows: list[dict], sources: list[str], lib: Library) -> dict:
    out.mkdir(parents=True, exist_ok=True)
    plan = {"tool": "zotero_tool plan", "generated": _dt.datetime.now().isoformat(timespec="seconds"),
            "zotero_dir": str(lib.dir), "user_id": lib.user_id, "sources": sources, "rows": rows}
    (out / PLAN_JSON).write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "改动清单"
    ws.append(["序号", "执行", "改什么", "题名", "文库", "现在", "改成", "说明", "Zotero 条目编号"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF4")
    for r in rows:
        ws.append([r["序号"], r["执行"], r["改什么"], r["题名"], r["文库"], str(r["现在"])[:1000], str(r["改成"])[:1000],
                   r["说明"], r["key"]])
    dv = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
    ws.add_data_validation(dv)
    for i, r in enumerate(rows, 2):
        cell = ws.cell(i, 2)
        if r["执行"] in ("是", "否"):
            dv.add(cell)
        cell.fill = PatternFill("solid", fgColor={"是": "C6EFCE", "否": "FFEB9C"}.get(r["执行"], "D9D9D9"))
    for i, w in enumerate([6, 8, 12, 40, 12, 30, 40, 50, 12]):
        ws.column_dimensions[chr(65 + i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws2 = wb.create_sheet("说明")
    for line in (f"生成时间：{_dt.datetime.now():%Y-%m-%d %H:%M}", "来自：" + "；".join(sources),
                 "「执行」写「是」的才会改；不想改的改成「否」，存盘后再执行。「不能改」的是网络接口做不了的，按「说明」在 Zotero 里自己改。",
                 "执行时走 Zotero 官方的网络接口，改完 Zotero 同步一下就能在各台电脑上看到；执行前会把要改的条目原样备份，可以撤回。",
                 "这份清单是按出清单时 Zotero 里的样子写的；执行时发现某一项在 Zotero 里已经被改过，就跳过那一项，不覆盖。"):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 100
    wb.save(out / PLAN_XLSX)
    return plan


def plan_md(rows: list[dict], out: Path, n_unsynced: int) -> str:
    do = [r for r in rows if r["执行"] == "是"]
    no = [r for r in rows if r["执行"] == "否"]
    cant = [r for r in rows if r["执行"] == "不能改"]
    L = [f"# 写回 Zotero 的改动清单：{len(rows)} 项", "",
         f"默认要改 {len(do)} 项" + (f"，默认不改 {len(no)} 项（要你先核对）" if no else "")
         + (f"，改不了 {len(cant)} 项" if cant else "") + "。还没有改你的 Zotero。", ""]
    by = {}
    for r in do:
        by[r["改什么"]] = by.get(r["改什么"], 0) + 1
    if by:
        L.append("要改的：" + "，".join(f"{k} {v} 项" for k, v in by.items()) + "。")
    if n_unsynced:
        L += ["", f"有 {n_unsynced} 篇{NOT_SYNCED}。"]
    if rows:
        L += ["", "| 序号 | 执行 | 改什么 | 题名 | 现在 | 改成 |", "|---|---|---|---|---|---|"]
        for r in rows[:60]:
            cell = lambda x: str(x).replace("|", "｜").replace("\n", " ")[:50]  # noqa: E731
            L.append(f"| {r['序号']} | {r['执行']} | {r['改什么']} | {cell(r['题名'])[:30]} | {cell(r['现在'])} | {cell(r['改成'])} |")
        if len(rows) > 60:
            L.append(f"\n（还有 {len(rows) - 60} 项，见 改动清单.xlsx）")
    L += ["", f"清单在「{out / PLAN_XLSX}」。看过以后，不想改的把「执行」改成「否」存盘；确认了再执行。"]
    return "\n".join(L)


def load_plan(path: Path) -> tuple[dict, Path]:
    """改动清单文件夹、.json 或 .xlsx 都行；「执行」一栏以 Excel 里用户改过的为准。"""
    path = Path(path).expanduser()
    d = path if path.is_dir() else path.parent
    j = d / PLAN_JSON
    if not j.is_file():
        raise ZoteroError(f"「{path}」里没有改动清单：先跑 plan。")
    plan = json.loads(j.read_text(encoding="utf-8"))
    x = d / PLAN_XLSX
    if x.is_file():
        from openpyxl import load_workbook
        ws = load_workbook(x, read_only=True)["改动清单"]
        pick = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row and row[0] is not None:
                pick[int(row[0])] = str(row[1] or "").strip()
        for r in plan["rows"]:
            v = pick.get(r["序号"], "")
            if r["执行"] != "不能改":
                r["执行"] = "是" if v in ("是", "Y", "y", "yes", "1", "√", "✓") else "否"
    return plan, d


# ---------------------------------------------------------------- 执行（apply，要 --confirm）

def _cname(c: dict) -> str:
    return (c.get("name") or (c.get("lastName", "") + c.get("firstName", ""))).strip()


def _note_title(h: str) -> str:
    t = note_text(h or "")
    return t.splitlines()[0].strip() if t else ""


class Writer:
    def __init__(self, api: Api, uid: int, out: Path):
        self.api, self.uid, self.out = api, uid, out
        stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.backup_path = out / f"备份_{stamp}.json"
        n = 2
        while self.backup_path.exists():
            self.backup_path = out / f"备份_{stamp}_{n}.json"
            n += 1
        self.backup = {"tool": "zotero_tool apply", "generated": _dt.datetime.now().isoformat(timespec="seconds"),
                       "user_id": uid, "items": {}, "changes": [], "created": []}

    def save(self):
        self.backup_path.write_text(json.dumps(self.backup, ensure_ascii=False, indent=1), encoding="utf-8")

    def fetch(self, pre: str, keys: list[str]) -> dict[str, dict]:
        got = {}
        for i in range(0, len(keys), 50):
            _, _, data = self.api.req("GET", f"{pre}/items?itemKey={','.join(keys[i:i + 50])}&format=json&includeTrashed=0")
            for x in data or []:
                got[x["key"]] = x
        return got

    def child_notes(self, pre: str, key: str) -> list[dict]:
        _, _, data = self.api.req("GET", f"{pre}/items/{key}/children?itemType=note&format=json&limit=100")
        return [x for x in data or [] if not x["data"].get("deleted")]

    def collections(self, pre: str) -> list[dict]:
        out, start = [], 0
        while True:
            _, hd, data = self.api.req("GET", f"{pre}/collections?format=json&limit=100&start={start}")
            out += data or []
            total = int(_num(hd.get("Total-Results") if hd else None, 0))
            start += 100
            if not data or start >= total:
                return out

    def post(self, pre: str, objs: list[dict]) -> list[tuple[str, str]]:
        """一次最多 50 个；返回每个对象的 (结果, 说明)：ok / unchanged / failed。"""
        res = []
        for i in range(0, len(objs), 50):
            part = objs[i:i + 50]
            _, _, d = self.api.req("POST", f"{pre}/items", part,
                                   headers={"Zotero-Write-Token": uuid.uuid4().hex})
            for j in range(len(part)):
                s = str(j)
                if s in (d.get("successful") or {}):
                    res.append(("ok", d["successful"][s].get("key", "")))
                elif s in (d.get("unchanged") or {}):
                    res.append(("unchanged", ""))
                else:
                    f = (d.get("failed") or {}).get(s) or {}
                    code = f.get("code")
                    msg = ("这一条刚在别处被改过，跳过了；在 Zotero 里同步一下，重新出清单" if code == 412
                           else f"Zotero 没接受（{code}：{str(f.get('message', ''))[:100]}）")
                    res.append(("failed", msg))
        return res

    # ---- 一个文库里的所有改动
    def apply_lib(self, ref, rows: list[dict]):
        pre = prefix(ref, self.uid)
        keys = sorted({r["key"] for r in rows})
        cur = self.fetch(pre, keys)
        for k in keys:
            if k in cur:
                self.backup["items"][f"{pre}|{k}"] = copy.deepcopy(cur[k])
        self.save()
        new_data: dict[str, dict] = {}
        touched: dict[str, set] = {}
        for r in rows:
            x = cur.get(r["key"])
            if x is None:
                r["结果"] = "zotero.org 上找不到这一条（可能还没同步上去，或已经删了）"
                continue
            if r["op"] == "note":
                continue
            d = new_data.setdefault(r["key"], copy.deepcopy(x["data"]))
            r["结果"] = self._change(r, d, pre)
            if r["结果"] == "ok":
                touched.setdefault(r["key"], set()).add({"creators": "creators", "tags": "tags",
                                                        "collection": "collections"}.get(r["op"], r.get("field")))
        objs = [{"key": k, "version": cur[k]["version"], **{f: new_data[k][f] for f in sorted(fs)}}
                for k, fs in touched.items()]
        for o, (st, msg) in zip(objs, self.post(pre, objs)):
            for r in rows:
                if r["key"] == o["key"] and r.get("结果") == "ok":
                    r["结果"] = "已改" if st in ("ok", "unchanged") else msg
            if st == "ok":
                self.backup["changes"].append({"prefix": pre, "key": o["key"],
                                               "fields": {f: o[f] for f in o if f not in ("key", "version")}})
        self.save()
        self._notes(pre, [r for r in rows if r["op"] == "note" and r["key"] in cur])

    def _change(self, r: dict, d: dict, pre: str) -> str:
        op = r["op"]
        if op == "field":
            f, now = r["field"], str(d.get(r["field"], "") or "").strip()
            if f == "date":
                y_now, y_src = re.search(r"\d{4}", now), re.search(r"\d{4}", r["src"] or "")
                if (y_now[0] if y_now else "") != (y_src[0] if y_src else ""):
                    return f"Zotero 里的日期已经是「{now or '空'}」，和出清单时不一样，没改"
                d[f] = re.sub(r"\d{4}", r["to_v"][:4], now, count=1) if y_now else r["to_v"]
                return "ok"
            if now.lower() == str(r["to_v"]).lower():
                return "已经是这样，不用改"
            if now.lower() != str(r["src"] or "").strip().lower():
                return f"Zotero 里已经是「{now}」，和出清单时不一样，没改"
            d[f] = r["to_v"]
            return "ok"
        if op == "creators":
            cs = d.get("creators") or []
            i = next((i for i, c in enumerate(cs) if _cname(c) == r["src"]), None)
            if i is None:
                names = [_cname(c) for c in cs]
                if any(names[j:j + len(r["names"])] == r["names"] for j in range(len(names))):
                    return "已经是这样，不用改"
                return "这位作者在 Zotero 里已经改过了，没改"
            d["creators"] = cs[:i] + [{"creatorType": r.get("role") or cs[i].get("creatorType", "author"), "name": n}
                                      for n in r["names"]] + cs[i + 1:]
            return "ok"
        if op == "tags":
            have = {t["tag"] for t in d.get("tags") or []}
            add = [t for t in r["tags"] if t not in have]
            if not add:
                return "已经有这些标签，不用改"
            d["tags"] = (d.get("tags") or []) + [{"tag": t} for t in add]
            return "ok"
        if op == "collection":
            ck = self.collection_key(pre, r["col_name"], r.get("parent_key"))
            if ck in (d.get("collections") or []):
                return "已经在这个分类里，不用改"
            d["collections"] = (d.get("collections") or []) + [ck]
            return "ok"
        return "这一项不能自动改"

    def collection_key(self, pre: str, name: str, parent: str | None) -> str:
        if not hasattr(self, "_cols"):
            self._cols = {}
        if pre not in self._cols:
            self._cols[pre] = self.collections(pre)
        for c in self._cols[pre]:
            dd = c["data"]
            if dd.get("name") == name and (dd.get("parentCollection") or None) == parent and not dd.get("deleted"):
                return c["key"]
        body = [{"name": name, **({"parentCollection": parent} if parent else {})}]
        _, _, res = self.api.req("POST", f"{pre}/collections", body, headers={"Zotero-Write-Token": uuid.uuid4().hex})
        ok = (res or {}).get("successful") or {}
        if "0" not in ok:
            f = ((res or {}).get("failed") or {}).get("0") or {}
            raise ZoteroError(f"建分类「{name}」没成功（{f.get('code')}：{str(f.get('message', ''))[:80]}）")
        key = ok["0"]["key"]
        self._cols[pre].append({"key": key, "data": {"name": name, "parentCollection": parent or False}})
        self.backup["created"].append({"prefix": pre, "kind": "collection", "key": key, "name": name})
        self.save()
        return key

    def _notes(self, pre: str, rows: list[dict]):
        new, upd = [], []
        for r in rows:
            old = next((n for n in self.child_notes(pre, r["key"]) if _note_title(n["data"].get("note", "")) == r["title"]), None)
            if old:
                if old["data"].get("note") == r["html"]:
                    r["结果"] = "已经是这样，不用改"
                    continue
                self.backup["items"][f"{pre}|{old['key']}"] = copy.deepcopy(old)
                upd.append((r, {"key": old["key"], "version": old["version"], "note": r["html"]}))
            else:
                new.append((r, {"itemType": "note", "parentItem": r["key"], "note": r["html"], "tags": [], "collections": []}))
        self.save()
        for batch, kind in ((upd, "upd"), (new, "new")):
            for (r, o), (st, msg) in zip(batch, self.post(pre, [o for _, o in batch])):
                if st == "failed":
                    r["结果"] = msg
                    continue
                r["结果"] = "已更新笔记" if kind == "upd" else "已写笔记"
                if kind == "upd" and st == "ok":
                    self.backup["changes"].append({"prefix": pre, "key": o["key"], "fields": {"note": o["note"]}})
                elif kind == "new":
                    self.backup["created"].append({"prefix": pre, "kind": "note", "key": msg, "parent": r["key"]})
        self.save()


def apply(plan_path: Path, confirm: bool, local_user: int | None = None) -> str:
    plan, d = load_plan(plan_path)
    rows = [r for r in plan["rows"] if r["执行"] == "是" and r["op"] != "manual"]
    if not rows:
        return "改动清单里没有「执行」写「是」的项，什么都没改。"
    key = read_key()
    if not confirm:
        by = {}
        for r in rows:
            by[r["改什么"]] = by.get(r["改什么"], 0) + 1
        return (f"要改 {len(rows)} 项：" + "，".join(f"{k} {v}" for k, v in by.items())
                + "。还没改：用户看过改动清单、明确说可以改以后，加 --confirm 再跑。")
    api = Api(key)
    uid = check_access(api, rows, local_user or plan.get("user_id"))
    w = Writer(api, uid, d)
    libs: dict = {}
    for r in rows:
        libs.setdefault(r["lib"], []).append(r)
    try:
        for ref, rs in libs.items():
            try:
                w.apply_lib(ref, rs)
            except ApiError as e:
                for r in rs:
                    r.setdefault("结果", str(e))
    finally:
        w.save()
    md = run_md(rows, w.backup_path, d)
    (d / f"执行记录_{w.backup_path.stem[3:]}.md").write_text(md, encoding="utf-8")
    return md


def run_md(rows: list[dict], backup: Path, d: Path) -> str:
    done = [r for r in rows if str(r.get("结果", "")).startswith("已") and "不用改" not in r["结果"]]
    same = [r for r in rows if "不用改" in str(r.get("结果", ""))]
    bad = [r for r in rows if r not in done and r not in same]
    L = [f"# 写回 Zotero：改了 {len(done)} 项", "",
         f"要改 {len(rows)} 项：改好 {len(done)} 项" + (f"，本来就是这样的 {len(same)} 项" if same else "")
         + (f"，没改成 {len(bad)} 项" if bad else "") + "。",
         "在 Zotero 里点一下同步（右上角的绿色箭头），就能看到改动。", ""]
    if bad:
        L += ["## 没改成的", "", "| 序号 | 改什么 | 题名 | 原因 |", "|---|---|---|---|"]
        L += [f"| {r['序号']} | {r['改什么']} | {str(r['题名'])[:30].replace('|', '｜')} | "
              f"{str(r.get('结果') or '没执行到').replace('|', '｜')} |" for r in bad]
        L.append("")
    L.append(f"改之前的样子备份在「{backup.name}」（和改动清单在同一个文件夹）。要撤回，用 restore 加这个备份文件。")
    return "\n".join(L)


def restore(backup_path: Path, confirm: bool) -> str:
    b = json.loads(Path(backup_path).expanduser().read_text(encoding="utf-8"))
    changes, created = b.get("changes") or [], b.get("created") or []
    if not changes and not created:
        return "这个备份里没有改过的东西，不用撤回。"
    if not confirm:
        return (f"会把 {len(changes)} 条改动改回原样、删掉新建的 {sum(1 for c in created if c['kind'] == 'note')} 条笔记和 "
                f"{sum(1 for c in created if c['kind'] == 'collection')} 个分类（只删本次新建的，里面的文献不删）。"
                "用户确认后加 --confirm 再跑。")
    api = Api(read_key())
    _, _, k = api.req("GET", "/keys/current")
    if b.get("user_id") and int(k.get("userID") or 0) != int(b["user_id"]):
        raise ZoteroError("这个 API Key 和改的时候用的不是同一个 zotero.org 账号。")
    done, fail = 0, []
    for c in changes:
        orig = b["items"].get(f"{c['prefix']}|{c['key']}")
        if not orig:
            continue
        try:
            _, _, now = api.req("GET", f"{c['prefix']}/items/{c['key']}?format=json")
            body = {f: orig["data"].get(f, [] if f in ("creators", "tags", "collections") else "") for f in c["fields"]}
            api.req("PATCH", f"{c['prefix']}/items/{c['key']}", body,
                    headers={"If-Unmodified-Since-Version": str(now["version"])}, ok=(204,))
            done += 1
        except ApiError as e:
            fail.append(f"{orig['data'].get('title') or c['key']}：{e}")
    for c in reversed(created):
        path = f"{c['prefix']}/{'items' if c['kind'] == 'note' else 'collections'}/{c['key']}"
        try:
            _, _, now = api.req("GET", path + "?format=json")
            api.req("DELETE", path, headers={"If-Unmodified-Since-Version": str(now["version"])}, ok=(204,))
            done += 1
        except ApiError as e:
            if e.code != 404:
                fail.append(f"新建的{'笔记' if c['kind'] == 'note' else '分类「' + c.get('name', '') + '」'}：{e}")
    msg = f"撤回了 {done} 项。在 Zotero 里点一下同步就能看到。"
    if fail:
        msg += "\n没撤回的：\n" + "\n".join(f"- {x}" for x in fail)
    return msg
