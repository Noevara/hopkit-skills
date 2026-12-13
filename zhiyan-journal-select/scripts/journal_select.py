"""选刊与投稿建议：读稿件，按检索结果找出常发同类论文的期刊，做期刊画像（范围、发文、费用、审稿周期、风险），
填写选刊.json 后程序核对，生成选刊报告、候选期刊对比表、Cover letter 草稿和投稿计划。

  extract  读稿件，按段编号，记下投稿要求（截止时间、APC 预算、OA），扫参考文献 DOI
  search   用英文检索词查 OpenAlex 近几年的论文，汇总成候选期刊（只发送检索词和 DOI）
  add      把用户自己想投的期刊加进候选（期刊名或 ISSN；中文期刊用 --manual）
  profile  给候选期刊做画像：Aims & Scope、刊内相近论文、发文结构、费用、审稿周期、风险提示
  scope    手动补 Aims & Scope 原文（官网打不开时用）
  import   导入用户提供的影响因子、JCR 分区、中科院分区
  find     按关键词在稿件里找段落
  check    核对选刊.json
  build    生成选刊报告.docx、候选期刊对比表.xlsx、Cover letter 草稿.docx、目标期刊.md
"""

from __future__ import annotations

import argparse
import calendar
import csv
import json
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import js_data  # noqa: E402
import zy_privacy as zp  # noqa: E402
import zy_zotero as zz  # noqa: E402
from zy_tmp import work_tmp  # noqa: E402
import js_report as report  # noqa: E402
import mr_search  # noqa: E402
from js_check import USER_FIELDS, Ctx, check_plan, load_json  # noqa: E402
from mr_read import MS_SUFFIX, UserError, check_suffix, is_cjk_text, md5_of, read_manuscript, read_text_file  # noqa: E402
from mr_search import FetchFailed, Http, NetworkDown, fold, norm_doi, title_key  # noqa: E402

SETTINGS = "设置.json"
PLAN = "选刊.json"
CAND_MD = "候选期刊.md"
PROFILE_MD = "期刊画像.md"
SCOPE_DIR = "范围原文"
METRICS_XLSX = "期刊指标.xlsx"
OA_CHOICES = ("接受", "不接受", "只要OA")
THIS_YEAR = js_data.THIS_YEAR
PROFILE_WORKERS = 4
SIMILAR_MAX = 10


def _cmd(*parts):
    tail = " ".join(f'"{p}"' for p in parts)
    return (f'node "{HERE / "zhiyan_env.mjs"}" run --req "{HERE.parent / "requirements.txt"}" '
            f'"{HERE / "journal_select.py"}" {tail}')


def arg_path(s: str) -> Path:
    # PowerShell 会把 "D:\目录\" 末尾的 \" 当成转义引号，传进来的路径末尾多一个 "
    return Path(s.strip().strip('"').strip()).expanduser()


def read_any(p: Path) -> str:
    """记事本「Unicode」、Excel「Unicode 文本」存的是 UTF-16；其他交给 read_text_file（UTF-8 / GBK）。"""
    raw = p.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16")
    return read_text_file(p)


def _jsort(ids):
    return sorted(ids, key=lambda j: int(j[1:]))


def _jname_key(s: str) -> str:
    s = fold(s).replace("&", " and ")
    s = re.sub(r"^the\s+", "", s.strip())
    return re.sub(r"[^0-9a-z㐀-鿿]+", "", s)


def _issn_key(s: str) -> str:
    return re.sub(r"[^0-9X]", "", str(s or "").upper())


class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        self.scope_dir = out / SCOPE_DIR
        path = out / SETTINGS
        if path.exists():
            d, err = load_json(path)
            if d is None:
                raise UserError(f"{path} {err}")
            self.settings = d
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = arg_path(out).resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是选刊的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  "
                            f"{_cmd('extract', '<稿件>')}")
        return cls(p)

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def _read(self, name: str, default):
        p = self.cache / name
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default

    def _write(self, name: str, data):
        self.cache.mkdir(parents=True, exist_ok=True)
        (self.cache / name).write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    def manuscript(self) -> tuple[list[dict], str]:
        p = self.cache / "manuscript.json"
        if not p.exists():
            raise UserError("结果目录里缺 .cache/manuscript.json，请重新运行 extract")
        d = json.loads(p.read_text(encoding="utf-8"))
        return d["units"], d["title"]

    def refs(self) -> list[str]:
        return self._read("refs.json", {}).get("dois", [])

    def search(self) -> dict:
        return self._read("search.json", {})

    def save_search(self, d: dict):
        self._write("search.json", d)

    def journals(self) -> dict:
        return self._read("journals.json", {}).get("期刊", {})

    def save_journals(self, J: dict):
        self._write("journals.json", {"期刊": J})

    def scope_path(self, j: str) -> Path:
        return self.scope_dir / f"{j}.txt"

    def scope_text(self, j: str) -> str:
        p = self.scope_path(j)
        return p.read_text(encoding="utf-8") if p.exists() else ""


def _finish(store: dict, title: str) -> list[dict]:
    for k, w in store.items():
        w["键"] = k
        if mr_search.is_self(w, title):
            w["本稿"] = True
    return mr_search.number(list(store.values()))


def _put(store: dict, rec: dict, q: str) -> str | None:
    """并入检索结果，返回这篇在 store 里的键；补上期刊 ID。"""
    if not rec.get("题目"):
        return None
    mr_search.merge(store, rec, q)
    k = rec["DOI"] or "t:" + title_key(rec["题目"])
    if k not in store:
        tk = title_key(rec["题目"])
        k = next((kk for kk, v in store.items() if title_key(v["题目"]) == tk), None)
        if k is None:
            return None
    hit = store[k]
    for f in ("期刊ID", "期刊类型"):
        if not hit.get(f) and rec.get(f):
            hit[f] = rec[f]
    return k


# ---------- extract ----------

def _deadline(s: str) -> str:
    s = s.strip()
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2})日?)?月?", s)
    if not m:
        raise UserError(f"--deadline 写成 2026-12-31 或 2026-12（现在是「{s}」）")
    y, mo = int(m.group(1)), int(m.group(2))
    d = int(m.group(3)) if m.group(3) else calendar.monthrange(y, mo)[1]
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        raise UserError(f"--deadline 日期不对：{s}")


def scan_dois(mpath: Path, units: list[dict], bibs: list[Path]) -> list[str]:
    texts = ["\n".join(u["文本"] for u in units)]
    suf = mpath.suffix.lower()
    if suf == ".pdf":
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(mpath.read_bytes())
        try:
            for i in range(len(pdf)):
                page = pdf[i]
                tp = page.get_textpage()
                texts.append(tp.get_text_range())
                tp.close()
                page.close()
        finally:
            pdf.close()
    elif suf == ".docx":
        from docx import Document

        texts.append("\n".join(p.text for p in Document(str(mpath)).paragraphs))
    else:
        raw = read_any(mpath)
        texts.append(raw)
        if suf == ".tex":
            for grp in re.findall(r"\\(?:bibliography|addbibresource)\{([^}]+)\}", raw):
                for name in grp.split(","):
                    name = name.strip()
                    p = mpath.parent / (name if name.endswith(".bib") else name + ".bib")
                    if p.exists():
                        texts.append(read_any(p))
    for b in bibs:
        texts.append(read_any(b))
    text = "\n".join(texts).replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"(10\.\d{4,9}/\S*?[/\-.])\n(?=\S)", r"\1", text)
    out = []
    for m in mr_search.DOI_RE.finditer(text):
        d = norm_doi(m.group(0).rstrip("}).,;]"))
        if d and d not in out:
            out.append(d)
    return out


def zotero_dois(a) -> tuple[list[str], str, int]:
    try:
        with zz.open_from_args(a) as lib:
            items, desc, _ = zz.select_from_args(lib, a)
            out = []
            for it in items:
                d = norm_doi(it.f("DOI"))
                if d and d not in out:
                    out.append(d)
            return out, desc, len(items)
    except zz.ZoteroError as e:
        raise UserError(str(e)) from None


def cmd_extract(a):
    mpath = arg_path(a.manuscript).resolve()
    check_suffix(mpath, MS_SUFFIX, "稿件")
    bibs = []
    for b in a.bib:
        p = arg_path(b).resolve()
        if not p.exists():
            raise UserError(f"找不到参考文献文件：{p}")
        bibs.append(p)
    zp.require(a, [mpath], mode="marks")
    if mpath.suffix.lower() not in (".pdf", ".docx") and mpath.read_bytes()[:2] in (b"\xff\xfe", b"\xfe\xff"):
        with work_tmp() as tmp:
            utf8 = tmp / mpath.name
            utf8.write_text(read_any(mpath), encoding="utf-8")
            units, title, _ = read_manuscript(utf8)
    else:
        units, title, _ = read_manuscript(mpath)
    body = [u["文本"] for u in units if u["类别"] == "正文"]
    cjk = is_cjk_text(body)
    n = sum(len(t) for t in body)
    full, least = (600, 120) if cjk else (1500, 400)
    if n < least:
        raise UserError(f"「{mpath.name}」只读到 {n} 个字符的正文。至少要有题目和完整摘要"
                        "（扫描版 PDF 请改用 Word 或带文字层的 PDF）")
    mode = "全文" if n >= full else "摘要"

    out = arg_path(a.out).resolve() if a.out else mpath.parent / f"选刊_{mpath.stem}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("稿件") and Path(s["稿件"]) != mpath:
        raise UserError(f"这个结果目录对应的是另一份稿件：{s['稿件']}。请用 --out 换一个结果目录")
    changed = bool(s.get("稿件md5")) and s["稿件md5"] != md5_of(mpath)
    s.update({"稿件": str(mpath), "稿件格式": mpath.suffix.lower(), "稿件md5": md5_of(mpath),
              "语言": a.lang or ("中文" if cjk else "英文"), "模式": mode})
    c = s.setdefault("约束", {})
    if a.deadline:
        c["截止时间"] = _deadline(a.deadline)
    if a.budget is not None:
        c["APC预算美元"] = a.budget
    if a.oa:
        c["OA"] = a.oa
    if a.require:
        c["其他要求"] = a.require
    if a.exclude:
        c["排除出版社"] = [x.strip() for e in a.exclude for x in re.split(r"[,，;；]", e) if x.strip()]
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))

    dois = scan_dois(mpath, units, bibs)
    n_scan = len(dois)
    zot = zotero_dois(a) if zz.wants(a) else None
    if zot:
        dois += [d for d in zot[0] if d not in dois]
    ws._write("manuscript.json", {"units": units, "title": title})
    ws._write("refs.json", {"dois": dois})
    ws.save()
    write_raw(ws, units, mpath)
    pp = out / PLAN
    fresh = not pp.exists()
    if fresh:
        pp.write_text(json.dumps(blank_plan(title), ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"结果目录：{out}")
    print(f"稿件：{mpath.name}，{len(units)} 段，正文 {n} 字符（{'全文' if mode == '全文' else '只有题目和摘要'}）"
          + (f"\n题目：{title[:120]}" if title else ""))
    if zot:
        print(f"参考文献里扫到 {n_scan} 个 DOI；Zotero {zot[1]} {zot[2]} 篇，有 DOI 的 {len(zot[0])} 篇，"
              f"合起来 {len(dois)} 个，用来找你常引的期刊")
    else:
        print(f"参考文献里扫到 {len(dois)} 个 DOI" + ("" if dois else "（扫不到也没关系；有 .bib 可以用 --bib 给，或用 --zotero 分类）"))
    if c:
        print("投稿要求：" + "；".join(f"{k} {'、'.join(v) if isinstance(v, list) else v}" for k, v in c.items()))
    else:
        print("还没记投稿要求。问用户：最晚什么时候要录用（--deadline）、版面费预算（--budget 美元）、"
              "能不能接受 OA（--oa）、学校或导师对期刊有什么要求（--require），然后重新运行 extract 补上")
    if mode == "摘要":
        print("注意：只有摘要，档次对比只能粗看。有全文的话换全文重新 extract")
    if changed:
        print("注意：稿件内容变了，段号已重新编排。请运行 check，按提示改选刊.json 里的段号")
    if not fresh:
        print(f"{PLAN} 已经存在，保留原内容没有覆盖")
    print("\n提醒用户：选刊过程中稿件内容会发送给 Codex 使用的模型服务；检索期刊只发送检索词、DOI 和期刊名，不发送稿件内容。")
    if cjk:
        print("稿件是中文：检索英文期刊要用英文检索词。想投中文期刊，请用户给出候选刊名，用 add --manual 加入。")
    print(f"\n下一步：读「原文/稿件.md」，按研究对象、方法、应用场景提 4～6 组英文检索词：\n  "
          f"{_cmd('search', out, '--q', '<检索词1>', '--q', '<检索词2>')}")


def blank_plan(title: str) -> dict:
    return {
        "稿件概况": {"题目": title, "研究问题": "", "主要贡献": "", "稿件类型": "", "学科": "",
                 "证据": [{"段": "", "原文": ""}]},
        "推荐": [{"期刊": "", "分层": "", "对口理由": "", "范围原文": [""], "相近论文": [], "档次对比": "",
                "稿件证据": [{"段": "", "原文": ""}], "风险与注意": "", "文章类型": "", "要改的地方": ""}],
        "不推荐": [{"期刊": "", "理由": ""}],
        "投稿计划": {"顺序": [], "说明": ""},
        "推荐审稿人": [{"姓名": "", "依据": [], "说明": ""}],
        "Cover letter": {"期刊": "", "正文": ""},
    }


def write_raw(ws: Workspace, units, mpath: Path):
    d = ws.out / "原文"
    d.mkdir(exist_ok=True)
    lines = [f"# 稿件（{mpath.name}）", "",
             f"共 {len(units)} 段。【第 n 段｜章节｜第 p 页】是段号、所在章节和 PDF 页码。",
             "选刊.json 里的「原文」从这里逐字复制（可以只取一段里连续的一部分），「段」写对应段号。", "", "---", ""]
    for u in units:
        tag = [u["类别"] if u["类别"] != "正文" else (u["章节"] or "开头")]
        if u.get("页"):
            tag.append(f"第 {u['页']} 页")
        lines += [f"【第 {u['段']} 段｜{'｜'.join(tag)}】{u['文本']}", ""]
    (d / "稿件.md").write_text("\n".join(lines), encoding="utf-8")


# ---------- search ----------

def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    _, title = ws.manuscript()
    old = ws.search()
    since = old.get("起始年份") or (THIS_YEAR - a.years)
    results = old.get("结果") or {}
    todo = [q for q in qs if q not in results]
    if not qs and not old:
        raise UserError("请用 --q 写英文检索词，每组一个 --q，如 --q \"perovskite solar cell self-assembled monolayer\"")
    store = {w["键"]: w for w in old.get("works", [])}
    notes = list(old.get("notes", []))
    http = Http()
    for q in todo:
        try:
            recs = js_data.search_works(http, q, since, a.n)
        except NetworkDown:
            raise UserError("连不上 OpenAlex，请检查网络后再运行 search。没有检索结果就不能找候选期刊，不要跳过这一步")
        except FetchFailed as e:
            print(f"「{q}」检索失败（{e}），稍后再运行一次")
            continue
        keys = []
        for r in recs:
            k = _put(store, r, q)
            if k and k not in keys:
                keys.append(k)
        results[q] = keys
        print(f"「{q}」：{len(recs)} 篇")
    refs = old.get("参考文献") or {}
    todo_d = [d for d in ws.refs() if d not in refs]
    if todo_d:
        try:
            got = js_data.resolve_dois(http, todo_d)
            for d in todo_d:
                refs[d] = got.get(d, {})
            print(f"参考文献 DOI：查到 {sum(1 for d in todo_d if refs[d])}/{len(todo_d)} 篇的发表期刊")
        except NetworkDown:
            notes.append("参考文献的期刊没查成（网络问题），候选期刊只按检索结果排")
    works = _finish(store, title)
    data = {"works": works, "queries": list(results), "结果": results, "起始年份": since, "参考文献": refs, "notes": notes}
    ws.save_search(data)

    J = ws.journals()
    J = aggregate(http, data, J, a.top)
    ws.save_journals(J)
    render_candidates(ws, J, data)
    ranked = [j for j in _jsort(J) if (J[j].get("统计") or {}).get("排名")]
    print(f"\n候选期刊 {len(J)} 本（检索 {len(results)} 组，{since} 年至今），写在「{CAND_MD}」")
    if any(w.get("本稿") for w in works):
        print("检索结果里有一篇像是本稿自己（预印本或已发表版本），已排除，不算发文证据")
    if len(ranked) < 5:
        print("候选太少：换更具体或更宽一点的说法（研究对象 + 方法 / 应用）再查几组")
    print(f"\n下一步：读「{CAND_MD}」。问用户有没有自己想投的期刊（add 加进来），然后做画像：\n  {_cmd('profile', ws.out)}")


def aggregate(http: Http, data: dict, J: dict, top: int) -> dict:
    """按「常发这类论文」给期刊排序：检索排名加权 + 覆盖的检索词数 + 参考文献里引了几篇。不是期刊档次排名。"""
    works = {w["键"]: w for w in data["works"]}
    score, hits, qhit, refcnt = {}, {}, {}, {}
    for q, keys in data["结果"].items():
        for rank, k in enumerate(keys):
            w = works.get(k)
            if not w or w.get("本稿") or not w.get("期刊ID") or w.get("期刊类型") not in ("journal", "conference"):
                continue
            sid = w["期刊ID"]
            score[sid] = score.get(sid, 0) + 1 / (1 + rank / 25)
            hits.setdefault(sid, [])
            if k not in hits[sid]:
                hits[sid].append(k)
            qhit.setdefault(sid, set()).add(q)
    for info in (data.get("参考文献") or {}).values():
        if info and info.get("期刊类型") in ("journal", "conference"):
            refcnt[info["期刊ID"]] = refcnt.get(info["期刊ID"], 0) + 1
    for sid in set(score) | set(refcnt):
        score[sid] = score.get(sid, 0) + len(qhit.get(sid, ())) + 1.5 * min(refcnt.get(sid, 0), 8)
    order = sorted(score, key=lambda x: -score[x])
    by_sid = {e.get("期刊ID"): j for j, e in J.items() if e.get("期刊ID")}
    nxt = max([int(j[1:]) for j in J] + [0]) + 1
    for sid in order[:top]:
        if sid not in by_sid:
            J[f"J{nxt}"] = {"期刊ID": sid, "来源": "检索"}
            by_sid[sid] = f"J{nxt}"
            nxt += 1
    need = [J[j]["期刊ID"] for j in J if J[j].get("期刊ID") and not J[j].get("元数据")]
    if need:
        try:
            meta = js_data.source_meta(http, need)
        except (FetchFailed, NetworkDown):
            meta = {}
        for j, e in J.items():
            if e.get("期刊ID") in meta:
                e["元数据"] = meta[e["期刊ID"]]
    for j, e in J.items():
        sid = e.get("期刊ID")
        if e.get("元数据"):
            e["期刊"] = e["元数据"].get("display_name") or e.get("期刊", "")
        if sid in score:
            lids = [works[k]["编号"] for k in sorted(hits.get(sid, []), key=lambda k: -(works[k].get("被引") or 0))
                    if works[k].get("编号")]
            e["统计"] = {"排名": order.index(sid) + 1, "分": round(score[sid], 2), "命中篇数": len(hits.get(sid, [])),
                       "检索词": len(qhit.get(sid, ())), "检索词总数": len(data["结果"]),
                       "参考文献引用": refcnt.get(sid, 0), "命中": lids[:8]}
        elif e.get("统计"):
            e["统计"] = {**e["统计"], "排名": None, "命中篇数": 0, "检索词": 0, "命中": []}
    return J


def _quick(e: dict, settings: dict) -> list[str]:
    if e.get("画像"):
        return list(e["画像"].get("风险") or [])
    if not e.get("元数据"):
        return []
    return js_data.flags(js_data.basic(e["元数据"]), settings)


def render_candidates(ws: Workspace, J: dict, data: dict):
    works = {w["编号"]: w for w in data.get("works", []) if w.get("编号")}
    last = str(THIS_YEAR - 1)
    nq = len(data.get("结果") or {})
    lines = ["# 候选期刊", "",
             f"按检索结果汇总（{data.get('起始年份', '')} 年至今的 OpenAlex），检索词：" +
             "；".join(f"「{q}」" for q in data.get("queries", [])), "",
             "> 排序只说明「哪些期刊近几年常发这类论文」，不是期刊档次排名，也不代表录用把握。"
             "「近两年篇均被引」是 OpenAlex 的口径，不是影响因子。", ""]
    if data.get("notes"):
        lines += ["检索时的情况：" + "；".join(data["notes"]), ""]
    lines += ["| 编号 | 期刊 | 出版社 | 命中 | 检索词覆盖 | 参考文献 | 费用 | 近两年篇均被引 | 去年发文 | 画像 | 提示 |",
              "|---|---|---|---|---|---|---|---|---|---|---|"]

    def key(j):
        r = (J[j].get("统计") or {}).get("排名")
        return (r is None, r or 0, int(j[1:]))

    order = sorted(J, key=key)
    for j in order:
        e = J[j]
        st = e.get("统计") or {}
        b = js_data.basic(e["元数据"]) if e.get("元数据") else {}
        src = {"用户添加": "（用户添加）", "手动": "（手动添加）"}.get(e.get("来源"), "")
        flags = _quick(e, ws.settings)
        cells = [j, (e.get("期刊") or "") + src, b.get("出版社", ""), st.get("命中篇数", ""),
                 f"{st.get('检索词', 0)}/{nq}" if st else "", st.get("参考文献引用", "") or "",
                 b.get("费用", ""), b.get("近两年篇均被引", "") if b.get("近两年篇均被引") is not None else "",
                 (b.get("年发文") or {}).get(last, ""), "有" if e.get("画像") else "", "；".join(flags)]
        lines.append("| " + " | ".join(str(c).replace("|", "/") for c in cells) + " |")
    lines += ["", "## 各刊命中的论文", ""]
    for j in order:
        st = J[j].get("统计") or {}
        if not st.get("命中"):
            continue
        lines.append(f"**{j}　{J[j].get('期刊', '')}**")
        for lid in st["命中"][:5]:
            w = works.get(lid)
            if w:
                lines.append(f"- {lid}　{w['题目']}（{w.get('年份') or ''}，被引 {w.get('被引') or 0}）")
        lines.append("")
    lines += ["下一步：用户自己想投的期刊用 add 加进来；然后 profile 做画像（默认前 12 本加用户添加的）。", ""]
    (ws.out / CAND_MD).write_text("\n".join(lines), encoding="utf-8")


# ---------- add ----------

def cmd_add(a):
    ws = Workspace.open(a.out)
    names = [x.strip() for x in a.names if x.strip()]
    if a.file:
        p = arg_path(a.file)
        if not p.exists():
            raise UserError(f"找不到 {p}")
        names += [ln.strip() for ln in read_any(p).splitlines() if ln.strip() and not ln.startswith("#")]
    if not names:
        raise UserError("请写期刊名或 ISSN，如 add 结果目录 \"Nature Energy\" 2058-7546")
    J = ws.journals()
    nxt = max([int(j[1:]) for j in J] + [0]) + 1
    by_sid = {e.get("期刊ID"): j for j, e in J.items() if e.get("期刊ID")}
    by_name = {_jname_key(e.get("期刊", "")): j for j, e in J.items()}
    http = Http()
    added, failed = [], []
    for name in names:
        if a.manual:
            if _jname_key(name) in by_name:
                print(f"「{name}」已经是 {by_name[_jname_key(name)]}")
                continue
            j = f"J{nxt}"
            nxt += 1
            J[j] = {"期刊": name, "来源": "手动", "手动": True}
            by_name[_jname_key(name)] = j
            added.append(j)
            print(f"{j}　{name}（手动添加：程序查不到这本刊的数据，画像、范围和相近论文要靠用户提供）")
            continue
        try:
            cands = js_data.find_sources(http, name)
        except NetworkDown:
            raise UserError("连不上 OpenAlex，请检查网络后再运行 add")
        except FetchFailed as e:
            print(f"「{name}」查询失败（{e}），稍后再试")
            failed.append(name)
            continue
        if js_data.ISSN_RE.match(name):
            pick = cands[0] if cands else None
        else:
            exact = [c for c in cands if _jname_key(c.get("display_name") or "") == _jname_key(name)]
            pick = exact[0] if len(exact) == 1 else None
        if pick is None:
            failed.append(name)
            if not cands:
                print(f"「{name}」在 OpenAlex 里找不到。确认刊名拼写，或改用 ISSN；中文期刊用 --manual")
            else:
                print(f"「{name}」没有完全一致的刊名，可能是下面这些，请改用 ISSN 再 add：")
                for c in cands[:6]:
                    print(f"    {c.get('display_name')}　ISSN {c.get('issn_l') or '、'.join(c.get('issn') or [])}　"
                          f"{c.get('host_organization_name') or ''}")
            continue
        sid = js_data.short_id(pick["id"])
        if sid in by_sid:
            e = J[by_sid[sid]]
            if e.get("来源") == "检索":
                e["来源"] = "用户添加"
            print(f"「{name}」已经在候选里：{by_sid[sid]}　{e.get('期刊')}")
            continue
        j = f"J{nxt}"
        nxt += 1
        J[j] = {"期刊ID": sid, "期刊": pick.get("display_name") or name, "来源": "用户添加", "元数据": pick}
        by_sid[sid] = j
        added.append(j)
        print(f"{j}　{pick.get('display_name')}（{pick.get('host_organization_name') or ''}，ISSN {pick.get('issn_l') or ''}）")
    ws.save_journals(J)
    render_candidates(ws, J, ws.search())
    if added:
        print(f"\n已加入 {len(added)} 本。做画像：\n  {_cmd('profile', ws.out, *added)}")
    if failed:
        print(f"没加上的：{'、'.join(failed)}")


# ---------- profile ----------

def cycle_text(t: dict) -> str:
    if not t:
        return "没有取到（Crossref 和 PubMed 都没有这本刊的收稿、录用日期）"
    s = (f"收稿到录用中位 {t['收稿到录用中位天数']} 天（中间一半在 {t['收稿到录用四分位'][0]}～{t['收稿到录用四分位'][1]} 天，"
         f"样本 {t['样本']} 篇，来源 {t['来源']}）")
    if t.get("录用到上线中位天数") is not None:
        s += f"；录用到上线中位 {t['录用到上线中位天数']} 天"
    return s


def cmd_profile(a):
    ws = Workspace.open(a.out)
    J = ws.journals()
    s = ws.search()
    if not s.get("works"):
        raise UserError(f"还没检索。先运行 search：\n  {_cmd('search', ws.out, '--q', '<检索词>')}")
    _, title = ws.manuscript()
    if a.ids:
        targets = [x.strip().upper() for x in a.ids]
        bad = [x for x in targets if x not in J]
        if bad:
            raise UserError(f"候选里没有 {'、'.join(bad)}（见{CAND_MD}）")
    else:
        mine = [j for j in _jsort(J) if J[j].get("来源") in ("用户添加", "手动")]
        ranked = sorted([j for j in J if (J[j].get("统计") or {}).get("排名")], key=lambda j: J[j]["统计"]["排名"])
        targets = list(dict.fromkeys(mine + ranked[:a.top]))
    if not a.force:
        targets = [j for j in targets if not J[j].get("画像")]
    if not targets:
        print(f"要做的期刊都有画像了（加 --force 重做）。画像在「{PROFILE_MD}」")
        render_profiles(ws, J, s)
        return
    queries = list(s.get("结果") or s.get("queries") or [])[:6]
    since = s.get("起始年份") or THIS_YEAR - 3
    store = {w["键"]: w for w in s["works"]}
    http = js_data.TimedHttp(a.minutes * 60)
    ws.scope_dir.mkdir(exist_ok=True)
    for j in [j for j in targets if J[j].get("手动")]:
        e = J[j]
        e["画像"] = {"期刊": e.get("期刊", ""), "手动": True, "风险": []}
        note = "有" if ws.scope_text(j) else f"没有，请用户提供（scope {j} --file 或 --text）"
        print(f"{j}　{e.get('期刊')}：手动添加的期刊，程序查不到数据。范围原文：{note}")
    ws.save_journals(J)
    auto = [j for j in targets if not J[j].get("手动")]
    if auto:
        print(f"做画像：{'、'.join(auto)}（每本要查十几次数据库，{PROFILE_WORKERS} 本同时做，"
              f"大约 {-(-len(auto) * 3 // 10)} 分钟）", flush=True)
    has_scope = {j: bool(ws.scope_text(j)) for j in auto}

    def work(j):
        e = J[j]
        sid = e["期刊ID"]
        meta = e.get("元数据") or js_data.source_meta(http, [sid]).get(sid)
        if not meta:
            return meta, None, None, None
        local: dict = {}
        p = js_data.profile(http, sid, meta, queries, since, local)
        scope = None if has_scope[j] else js_data.fetch_scope(http, p.get("主页") or "")
        if http.late():
            raise FetchFailed(f"数据库响应太慢，{a.minutes} 分钟内没做完")
        return meta, p, local, scope

    down = False
    with ThreadPoolExecutor(PROFILE_WORKERS) as pool:
        futs = {pool.submit(work, j): j for j in auto}
        for f in as_completed(futs):
            j = futs[f]
            e = J[j]
            try:
                meta, p, local, scope = f.result()
            except NetworkDown:
                down = True
                continue
            except FetchFailed as ex:
                print(f"{j}：数据没取全（{ex}），稍后再运行 profile {j}", flush=True)
                continue
            if not meta:
                print(f"{j}：OpenAlex 里查不到这本期刊的信息，跳过", flush=True)
                continue
            e["元数据"] = meta
            keys = p.pop("相近论文键")
            ranked = sorted((k for k in keys if k in local),
                            key=lambda k: (-len(local[k].get("检索词") or []), -(local[k].get("被引") or 0)))
            mine = []
            for k in ranked:
                rec = local[k]
                kk = None
                for q in rec.get("检索词") or [""]:
                    kk = _put(store, dict(rec, 检索词=[]), q) or kk
                if kk and kk not in mine:
                    store[kk].setdefault("期刊ID", e["期刊ID"])
                    mine.append(kk)
            works = _finish(store, title)
            p["相近论文"] = [store[k]["编号"] for k in mine
                         if store[k].get("编号") and not store[k].get("本稿")][:SIMILAR_MAX]
            p["风险"] = js_data.flags(p, ws.settings)
            e["画像"] = p
            scope_note = "有（已保存过）"
            if scope is not None:
                text, url, why = scope
                if text:
                    ws.scope_path(j).write_text(text, encoding="utf-8")
                    e["范围"] = {"网址": url, "来源": "程序抓取"}
                    scope_note = "已抓到"
                else:
                    e["范围"] = {"网址": url, "说明": why}
                    scope_note = f"没拿到（{why}）"
            s["works"] = works
            ws.save_search(s)
            ws.save_journals(J)
            print(f"{j}　{e.get('期刊')}：刊内相近论文 {len(p['相近论文'])} 篇；审稿周期 "
                  f"{('中位 ' + str(p['审稿周期']['收稿到录用中位天数']) + ' 天') if p['审稿周期'] else '没取到'}；"
                  f"范围原文 {scope_note}" + (f"；提示 {len(p['风险'])} 条" if p["风险"] else ""), flush=True)
    if down:
        raise UserError("连不上 OpenAlex，请检查网络后重新运行 profile（已做完的不会重做）")
    render_candidates(ws, J, s)
    render_profiles(ws, J, s)
    miss = [j for j in _jsort(J) if J[j].get("画像") and not ws.scope_text(j)]
    print(f"\n画像写在「{PROFILE_MD}」")
    if miss:
        print(f"这些期刊没有 Aims & Scope 原文：{'、'.join(miss)}。推荐它们之前要补上（出版社网站常拦截程序访问）：")
        print(f"  请用户在浏览器打开期刊官网的 Aims & Scope 页面，把文字复制存成 txt，然后：\n  "
              f"{_cmd('scope', ws.out, miss[0], '--file', '<保存的txt>')}")
    print(f"\n下一步：读「{PROFILE_MD}」，按 SKILL.md 填写 {PLAN}，然后：\n  {_cmd('check', ws.out)}")


def render_profiles(ws: Workspace, J: dict, s: dict):
    works = {w["编号"]: w for w in s.get("works", []) if w.get("编号")}
    lines = ["# 期刊画像", "",
             "数据来源：OpenAlex（期刊信息、发文量、篇均被引、刊内论文），Crossref / PubMed（收稿、录用日期），期刊官网（Aims & Scope）。", "",
             "> 「近两年篇均被引」是 OpenAlex 按近两年论文算的平均被引，口径和 JCR 影响因子不同，不能当影响因子写。"
             "影响因子和分区只有用户提供（import）后才会出现在「用户提供」一行。", "",
             "选刊.json 里：「范围原文」从各刊的 Aims & Scope 逐字复制；「相近论文」只能写这本期刊自己的 L 编号；"
             "比较用的数字从这里照抄。", ""]
    for j in _jsort(J):
        e = J[j]
        p = e.get("画像")
        if not p:
            continue
        lines += ["---", "", f"## {j}　{e.get('期刊', '')}", ""]
        if p.get("手动"):
            lines += ["手动添加的期刊，程序没有这本刊的数据。对口判断依据用户提供的范围原文；审稿周期、费用请用户查官网。", ""]
        else:
            yrs = p.get("年发文") or {}
            lines += [f"- 出版社：{p.get('出版社') or '（未知）'}　ISSN：{'、'.join(p.get('ISSN') or []) or '（无）'}　"
                      f"类型：{p.get('类型')}",
                      f"- 主页：{p.get('主页') or '（OpenAlex 里没有）'}",
                      f"- 费用：{p.get('费用')}" + ("（DOAJ 收录）" if p.get("DOAJ") else ""),
                      f"- OpenAlex 指标：近两年篇均被引 {p.get('近两年篇均被引')}，h 指数 {p.get('h指数')}",
                      "- 年发文：" + "，".join(f"{y} 年 {n} 篇" for y, n in yrs.items()),
                      f"- 近三年（{THIS_YEAR - 2} 年起）：研究论文 {p.get('近三年研究论文', 0)} 篇，综述 {p.get('近三年综述', 0)} 篇"
                      + (f"；含中国机构作者 {p['近三年含中国机构作者的论文']} 篇（占 {p['中国机构作者占比'] * 100:.1f}%）"
                         if p.get("中国机构作者占比") is not None else ""),
                      f"- 近五年撤稿：{p.get('近五年撤稿') if p.get('近五年撤稿') is not None else '没查到'} 篇",
                      f"- 审稿周期：{cycle_text(p.get('审稿周期') or {})}"]
        u = e.get("用户") or {}
        if any(u.get(k) for k in USER_FIELDS):
            lines.append("- 用户提供：" + "；".join(f"{k} {u[k]}" for k in USER_FIELDS if u.get(k))
                         + (f"（来自 {u['来源文件']}）" if u.get("来源文件") else ""))
        st = e.get("统计") or {}
        if st.get("命中篇数"):
            lines.append(f"- 检索命中：{st['命中篇数']} 篇，覆盖 {st['检索词']}/{st['检索词总数']} 组检索词"
                         + (f"；本稿参考文献引了这本刊 {st['参考文献引用']} 篇" if st.get("参考文献引用") else ""))
        for f in p.get("风险") or []:
            lines.append(f"- **程序提示**：{f}")
        lines.append("")
        scope = ws.scope_text(j)
        rng = e.get("范围") or {}
        lines.append(f"### Aims & Scope（范围原文/{j}.txt" + (f"，{rng['网址']}" if rng.get("网址") else "") + "）")
        lines.append("")
        if scope:
            body = scope[:2500] + ("\n…（后面还有，见原文件）" if len(scope) > 2500 else "")
            lines += ["> " + ln for ln in body.split("\n")] + [""]
        else:
            lines += [f"（没有：{rng.get('说明') or '还没抓取'}。用 scope {j} --url 或 --file 补上）", ""]
        sims = p.get("相近论文") or []
        lines += [f"### 刊内相近论文（{len(sims)} 篇）", ""]
        if not sims and not p.get("手动"):
            lines += ["（近几年没检索到和稿件相近的论文，对口程度存疑）", ""]
        for lid in sims:
            w = works.get(lid)
            if not w:
                continue
            au = w.get("作者") or []
            lines += [f"#### {lid}　{w['题目']}", "",
                      "　".join(x for x in (", ".join(au[:4]) + (" 等" if len(au) > 4 else ""), str(w.get("年份") or ""),
                                           w.get("类型") or "", f"被引 {w.get('被引') or 0}") if x), ""]
            ab = w.get("摘要") or ""
            lines += [("摘要：" + (ab[:900] + "…" if len(ab) > 900 else ab)) if ab else "摘要：（没有）", ""]
    (ws.out / PROFILE_MD).write_text("\n".join(lines), encoding="utf-8")


# ---------- scope ----------

def cmd_scope(a):
    ws = Workspace.open(a.out)
    J = ws.journals()
    j = a.j.strip().upper()
    if j not in J:
        raise UserError(f"候选里没有 {j}（见{CAND_MD}）")
    if a.url:
        page = js_data.get_text(Http(), a.url)
        if not page:
            raise UserError("网页打不开（出版社网站常拦截程序访问）。请用户在浏览器打开这个网址，把 Aims & Scope 文字复制"
                            f"存成 txt，再运行：\n  {_cmd('scope', ws.out, j, '--file', '<保存的txt>')}")
        full = js_data.html_text(page)
        text = js_data._scope_part(full) or full[:20000]
    elif a.file:
        p = arg_path(a.file)
        if not p.exists():
            raise UserError(f"找不到 {p}")
        raw = read_any(p)
        text = js_data.html_text(raw) if p.suffix.lower() in (".html", ".htm") else raw
    elif a.text:
        text = a.text
    else:
        raise UserError("用 --url、--file 或 --text 给出 Aims & Scope 原文")
    text = "\n".join(ln.strip() for ln in text.replace("\r\n", "\n").split("\n") if ln.strip())
    if len(text) < 100:
        raise UserError(f"只拿到 {len(text)} 个字符，不像完整的 Aims & Scope。请复制期刊官网的完整段落")
    ws.scope_dir.mkdir(exist_ok=True)
    ws.scope_path(j).write_text(text, encoding="utf-8")
    J[j]["范围"] = {"网址": a.url or "", "来源": "用户提供"}
    ws.save_journals(J)
    render_profiles(ws, J, ws.search())
    print(f"{j}　{J[j].get('期刊')}：已保存 Aims & Scope 原文 {len(text)} 字符（{SCOPE_DIR}/{j}.txt）。"
          f"请读一遍，确认是这本期刊的范围说明而不是网页上的别的内容")


# ---------- import ----------

METRIC_HEADS = ["编号", "期刊", "ISSN", "出版社", "影响因子", "JCR分区", "中科院分区", "备注"]


def _col_kind(h: str) -> str | None:
    h = re.sub(r"\s+", " ", str(h or "")).strip().lower()
    if not h:
        return None
    if h in ("编号", "id"):
        return "编号"
    if "issn" in h:
        return "ISSN"
    if "quartile" in h or "jcr" in h:
        return "JCR分区"
    if "中科院" in h or "分区" in h or h.startswith("cas"):
        return "中科院分区"
    if "影响因子" in h or "impact factor" in h or "jif" in h or h == "if":
        return "影响因子"
    if "备注" in h or h in ("note", "notes"):
        return "备注"
    if "出版" in h or "publisher" in h:
        return "出版社"
    if any(x in h for x in ("期刊", "刊名", "journal", "title", "source", "name")):
        return "期刊"
    return None


def _fmt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{round(v, 3):g}"
    return str(v).strip()


def _read_table(p: Path) -> list[dict]:
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            sh = wb["期刊指标"] if "期刊指标" in wb.sheetnames else wb.worksheets[0]
            rows = [list(r) for r in sh.iter_rows(values_only=True)]
        finally:
            wb.close()
    elif p.suffix.lower() in (".csv", ".txt", ".tsv"):
        text = read_any(p)
        dialect = "excel-tab" if "\t" in text.split("\n", 1)[0] else "excel"
        rows = [r for r in csv.reader(text.splitlines(), dialect)]
    else:
        raise UserError("只能导入 .xlsx 或 .csv")
    for i, r in enumerate(rows[:10]):
        kinds = [_col_kind(h) for h in r]
        if sum(1 for k in kinds if k) >= 2 and any(k in USER_FIELDS for k in kinds):
            out = []
            for row in rows[i + 1:]:
                d = {}
                for k, v in zip(kinds, row):
                    if not k or v in (None, ""):
                        continue
                    if k == "ISSN":
                        d.setdefault("ISSN", []).append(_fmt(v))
                    elif not d.get(k):
                        d[k] = _fmt(v)
                if d:
                    out.append(d)
            return out
    raise UserError(f"{p.name} 前 10 行里没找到表头。表头要有期刊名或 ISSN 列，以及影响因子 / JCR分区 / 中科院分区中的至少一列")


def _write_metrics(ws: Workspace, J: dict):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    sh = wb.active
    sh.title = "期刊指标"
    sh.append(METRIC_HEADS)
    for c in sh[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1B5C95")
    for col, w in zip("ABCDEFGH", (7, 42, 22, 26, 10, 10, 12, 30)):
        sh.column_dimensions[col].width = w

    def key(j):
        r = (J[j].get("统计") or {}).get("排名")
        return (not J[j].get("画像"), r is None, r or 0, int(j[1:]))

    for j in sorted(J, key=key):
        e = J[j]
        b = js_data.basic(e["元数据"]) if e.get("元数据") else {}
        u = e.get("用户") or {}
        sh.append([j, e.get("期刊", ""), "、".join(b.get("ISSN") or []), b.get("出版社", "")]
                  + [u.get(k, "") for k in USER_FIELDS] + [u.get("备注", "")])
    sh.freeze_panes = "C2"
    note = wb.create_sheet("说明")
    note.column_dimensions["A"].width = 100
    for t in ("在「期刊指标」表里填影响因子、JCR 分区、中科院分区（从 JCR、中科院分区表、学校认定目录等官方来源查），"
              "填好后保存关闭，再运行 import。", "没查到的留空。程序只用你填的数，不会自己补。",
              "也可以直接导入你手上的期刊列表（xlsx 或 csv）：import 结果目录 你的表格.xlsx，按期刊名或 ISSN 匹配。"):
        note.append([t])
    wb.save(ws.out / METRICS_XLSX)


def cmd_import(a):
    ws = Workspace.open(a.out)
    J = ws.journals()
    if not J:
        raise UserError("还没有候选期刊，先运行 search 或 add")
    tpl = ws.out / METRICS_XLSX
    if a.table:
        p = arg_path(a.table).resolve()
        if not p.exists():
            raise UserError(f"找不到 {p}")
    elif tpl.exists():
        p = tpl
    else:
        _write_metrics(ws, J)
        print(f"已生成「{METRICS_XLSX}」，列出了全部候选期刊。请用户填好影响因子 / 分区（没查到的留空），保存关闭后再运行：\n  "
              f"{_cmd('import', ws.out)}")
        return
    rows = _read_table(p)
    by_issn, by_name = {}, {}
    for j, e in J.items():
        b = js_data.basic(e["元数据"]) if e.get("元数据") else {}
        for x in (b.get("ISSN") or []) + [b.get("ISSN-L") or ""]:
            if _issn_key(x):
                by_issn[_issn_key(x)] = j
        by_name[_jname_key(e.get("期刊", ""))] = j
    hit, miss = {}, []
    for d in rows:
        vals = {k: d[k] for k in USER_FIELDS + ("备注",) if d.get(k)}
        if not vals:
            continue
        j = None
        if d.get("编号") and d["编号"].upper() in J and p == tpl:
            j = d["编号"].upper()
        for x in d.get("ISSN") or []:
            for part in re.split(r"[、,;/\s]+", x):
                j = j or by_issn.get(_issn_key(part))
        j = j or by_name.get(_jname_key(d.get("期刊", "")))
        if j:
            hit[j] = vals
        else:
            miss.append(d.get("期刊") or "、".join(d.get("ISSN") or []))
    for j, vals in hit.items():
        J[j]["用户"] = {**vals, "来源文件": p.name}
    ws.save_journals(J)
    _write_metrics(ws, J)
    render_profiles(ws, J, ws.search())
    print(f"从「{p.name}」导入 {len(hit)} 本期刊的指标：" + "、".join(_jsort(hit)) if hit else f"「{p.name}」里没有能对上候选期刊的行")
    if miss and p != tpl:
        print(f"另有 {len(miss)} 行不在候选里（正常，大表里大部分期刊和这篇稿件无关）")
    elif miss:
        print(f"没对上的行：{'；'.join(miss[:10])}")
    print("这些数值只在推荐里引用，程序不核实真假；报告里会注明「用户提供」")


# ---------- find ----------

def _matcher(word: str):
    if re.search(r"[㐀-鿿]", word):
        return lambda t: word.lower() in t.lower()
    flags = 0 if any(c.isupper() for c in word) else re.I
    left = r"(?<![A-Za-z0-9])" if word[:1].isalnum() else ""
    right = r"(?![A-Za-z0-9])" if len(word) <= 3 and word[-1:].isalnum() else ""
    rx = re.compile(left + re.escape(word) + right, flags)
    return lambda t: bool(rx.search(t))


def cmd_find(a):
    ws = Workspace.open(a.out)
    if not a.words:
        raise UserError("请写关键词")
    tests = [_matcher(w) for w in a.words]
    units, _ = ws.manuscript()
    hits = 0
    for u in units:
        if all(t(u["文本"]) for t in tests):
            tag = "｜".join(x for x in (u["类别"] if u["类别"] != "正文" else u.get("章节") or "",
                                        f"第 {u['页']} 页" if u.get("页") else "") if x)
            print(f"【第 {u['段']} 段" + (f"｜{tag}" if tag else "") + f"】{u['文本'][:600]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    if not hits:
        print(f"稿件里没有同时包含「{'」「'.join(a.words)}」的段落")
    else:
        print(f"\n共 {hits} 段")


# ---------- check / build ----------

def run_check(ws: Workspace):
    units, title = ws.manuscript()
    J = ws.journals()
    s = ws.search()
    scopes = {j: t for j in J if (t := ws.scope_text(j))}
    ctx = Ctx(units, title, ws.settings, J, s.get("works", []), scopes)
    plan, err = load_json(ws.out / PLAN)
    return check_plan(plan, err, ctx), ctx, s, title


def _stale(ws: Workspace) -> list[str]:
    p = Path(ws.settings.get("稿件", ""))
    if p.exists() and md5_of(p) != ws.settings.get("稿件md5"):
        return [f"稿件「{p.name}」在 extract 之后改过了。要按新稿件选刊，重新运行 extract（选刊.json 会保留），再 check 按提示改段号"]
    return []


def cmd_check(a):
    ws = Workspace.open(a.out)
    for w in _stale(ws):
        print(f"提醒：{w}")
    res, ctx, _, _ = run_check(ws)
    if not res.filled:
        print(f"{PLAN} 还没有填。请按 SKILL.md 先 search、profile，读完期刊画像再填写，然后运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    cnt = {t: sum(1 for r in res.recs if r["分层"] == t) for t in ("冲刺", "匹配", "保底")}
    print(f"\n推荐 {len(res.recs)} 本（" + "、".join(f"{k} {v}" for k, v in cnt.items()) + f"），不推荐 {len(res.rejects)} 本，"
          f"推荐审稿人 {len(res.reviewers)} 位，引用检索论文 {len(res.cited)} 篇")
    if res.ok:
        print(f"全部通过。先把推荐期刊（分层和理由）、投稿顺序列给用户看，再生成结果：\n  {_cmd('build', ws.out)}")
    else:
        print(f"还有 {len(res.errors)} 处要改")


def cmd_build(a):
    ws = Workspace.open(a.out)
    res, ctx, s, title = run_check(ws)
    if not res.filled:
        raise UserError(f"{PLAN} 还没有填")
    if not res.ok:
        raise UserError(f"还有 {len(res.errors)} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    data = report.collect(res, ctx, ws.settings, s, title)
    paths = [report.write_docx(ws.out, data), report.write_excel(ws.out, data),
             report.write_cover(ws.out, data), report.write_target(ws.out, data)]
    for w in _stale(ws):
        print(f"提醒：{w}")
    print("投稿顺序：")
    for row in data["timeline"]:
        print(f"  {row['序号']}. {row['期刊']}（{row['分层']}）　{row['周期说明']}")
    if data.get("deadline_note"):
        print(data["deadline_note"])
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))
    print("下一步：按「目标期刊.md」用「投稿前格式自查」「投稿前模拟审稿」技能检查稿件。")


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="journal_select.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读稿件，记下投稿要求，生成选刊.json")
    e.add_argument("manuscript", help="稿件（.pdf / .docx / .tex / .md / .txt）；只有题目和摘要也可以")
    e.add_argument("--deadline", help="最晚什么时候要录用，如 2026-12-31 或 2027-06")
    e.add_argument("--budget", type=int, help="版面费（APC）预算，美元")
    e.add_argument("--oa", choices=OA_CHOICES, help="能不能接受 OA 期刊")
    e.add_argument("--require", help="其他要求，如「学校要求 SCI 二区以上」「导师希望投 Elsevier」")
    e.add_argument("--exclude", action="append", default=[], help="不考虑的出版社，逗号分隔，可写多个")
    e.add_argument("--bib", action="append", default=[], help="参考文献文件（.bib / .txt），用来找本稿引得多的期刊")
    zz.add_args(e)
    e.add_argument("--lang", choices=("中文", "英文"), help="稿件语言，默认自动判断")
    e.add_argument("--out", help="结果目录，默认在稿件旁边新建「选刊_稿件名」")
    zp.add_args(e, full=False)
    s = sub.add_parser("search", help="检索近几年的同类论文，汇总候选期刊")
    s.add_argument("out", help="结果目录")
    s.add_argument("--q", action="append", default=[], help="英文检索词，可写多个 --q")
    s.add_argument("--years", type=int, default=3, help="查最近几年，默认 3（以第一次检索时为准）")
    s.add_argument("--n", type=int, default=100, help="每组检索词取几篇，默认 100")
    s.add_argument("--top", type=int, default=30, help="候选期刊取前几本，默认 30")
    d = sub.add_parser("add", help="加入用户想投的期刊")
    d.add_argument("out", help="结果目录")
    d.add_argument("names", nargs="*", help="期刊名或 ISSN")
    d.add_argument("--file", help="期刊清单（txt，一行一本）")
    d.add_argument("--manual", action="store_true", help="OpenAlex 里没有的期刊（如中文期刊），只记刊名")
    p = sub.add_parser("profile", help="给候选期刊做画像")
    p.add_argument("out", help="结果目录")
    p.add_argument("ids", nargs="*", help="期刊编号（J1 J3），默认前 --top 本加用户添加的")
    p.add_argument("--top", type=int, default=12, help="默认做前几本，默认 12")
    p.add_argument("--force", action="store_true", help="已有画像的也重做")
    p.add_argument("--minutes", type=float, default=10,
                   help="最多花几分钟，默认 10；到时还没做完的期刊这次跳过，重新运行 profile 补上")
    c = sub.add_parser("scope", help="补 Aims & Scope 原文")
    c.add_argument("out", help="结果目录")
    c.add_argument("j", help="期刊编号，如 J3")
    c.add_argument("--url", help="Aims & Scope 网页")
    c.add_argument("--file", help="保存好的 txt 或 html")
    c.add_argument("--text", help="直接给文字")
    m = sub.add_parser("import", help="导入用户提供的影响因子和分区")
    m.add_argument("out", help="结果目录")
    m.add_argument("table", nargs="?", help="xlsx 或 csv；不写就生成 / 读取结果目录里的期刊指标.xlsx")
    f = sub.add_parser("find", help="按关键词在稿件里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    k = sub.add_parser("check", help="核对选刊.json")
    k.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成选刊报告、对比表、Cover letter 草稿")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "search": cmd_search, "add": cmd_add, "profile": cmd_profile, "scope": cmd_scope,
         "import": cmd_import, "find": cmd_find, "check": cmd_check, "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS / Word 里打开，请先关掉再运行。"
                                                 if name.endswith((".xlsx", ".docx")) else ""), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
