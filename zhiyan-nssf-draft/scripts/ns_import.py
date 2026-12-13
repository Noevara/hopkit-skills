"""读知网导出的文献和国家社科基金同类项目清单。

文献：知网「导出与分析 → 导出文献」的 Refworks、EndNote、NoteExpress、自定义（SrcDatabase-来源库）、
GB/T 7714 引文格式，以及通用 RIS。记录格式和 mr_search 一致，编号 L1、L2…，「数据库」记为「知网导入」。
自定义格式里的「Fund-基金」会顺带认出国家社科基金项目（批准号、类别），并入同类项目。

同类项目：国家社科基金项目数据库（立项查询）复制或下载的清单，.xlsx / .csv / .txt，编号 P1、P2…。
"""

from __future__ import annotations

import csv
import io
import re
from pathlib import Path

from mr_read import read_text_file
from mr_search import ref_full, ref_short

DB = "知网导入"
PROJECT_NO = re.compile(r"(?<![A-Za-z\d])(\d{2})(&?[A-Z]{1,5})(\d{3,4})(?![A-Za-z\d])")
KINDS = ("重大", "重点", "一般", "青年", "西部", "后期资助", "冷门绝学", "中华学术外译", "专项")
_KIND_CODE = {"A": "重点", "B": "一般", "C": "青年", "X": "西部", "F": "后期资助", "ZD": "重大", "VJX": "专项"}


class ImportError_(Exception):
    pass


def _clean(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip(" ;；")


def _authors(s: str) -> list[str]:
    return [a.strip() for a in re.split(r"[;；,，]\s*", s or "") if a.strip()]


def _year(s: str):
    m = re.search(r"(?:19|20)\d{2}", s or "")
    return int(m.group(0)) if m else None


def _rec(title, authors, year, source, abstract="", kind="期刊论文", doi="", link="", keywords="", fund="") -> dict:
    return {"题目": _clean(title), "作者": authors, "年份": year, "来源": _clean(source), "类型": kind,
            "DOI": (doi or "").strip().lower(), "链接": link or "", "摘要": _clean(abstract), "被引": 0, "数据库": [DB],
            "关键词": _clean(keywords), "基金": _clean(fund)}


_KIND_MAP = (("学位论文|硕士|博士|Thesis|Dissertation", "学位论文"), ("会议|Conference", "会议论文"),
             ("报纸|Newspaper", "报纸"), ("图书|Book", "图书"), ("期刊|Journal", "期刊论文"))


def _kind(s: str) -> str:
    for rx, k in _KIND_MAP:
        if re.search(rx, s or "", re.I):
            return k
    return "期刊论文"


def _blocks(text: str, start: re.Pattern) -> list[list[str]]:
    out, cur = [], []
    for ln in text.splitlines():
        if start.match(ln) and cur:
            out.append(cur)
            cur = []
        if ln.strip():
            cur.append(ln.rstrip())
    if cur:
        out.append(cur)
    return out


def _tagged(lines: list[str], rx: re.Pattern) -> dict:
    d, last = {}, None
    for ln in lines:
        m = rx.match(ln)
        if m:
            last = m.group(1)
            d[last] = (d[last] + "；" + m.group(2).strip()) if last in d and last in ("A1", "AU", "%A", "Author", "K1", "KW") \
                else d.get(last) or m.group(2).strip()
        elif last and ln.startswith((" ", "\t")):
            d[last] += " " + ln.strip()
    return d


def parse_refworks(text: str) -> list[dict]:
    rx = re.compile(r"^([A-Z][A-Z0-9])\s(.*)$")
    out = []
    for b in _blocks(text, re.compile(r"^RT\s")):
        d = _tagged(b, rx)
        if not d.get("T1"):
            continue
        out.append(_rec(d.get("T1"), _authors(d.get("A1", "")), _year(d.get("YR", "") or d.get("FD", "")),
                        d.get("JF") or d.get("PB") or d.get("T2", ""), d.get("AB", ""), _kind(d.get("RT", "")),
                        d.get("DO", ""), d.get("LK", ""), d.get("K1", ""), d.get("FU", "")))
    return out


def parse_endnote(text: str) -> list[dict]:
    rx = re.compile(r"^(%[A-Z0-9@+*])\s(.*)$")
    out = []
    for b in _blocks(text, re.compile(r"^%0\s")):
        d = _tagged(b, rx)
        if not d.get("%T"):
            continue
        out.append(_rec(d.get("%T"), _authors(d.get("%A", "")), _year(d.get("%D", "")),
                        d.get("%J") or d.get("%B") or d.get("%I", ""), d.get("%X", ""), _kind(d.get("%0", "")),
                        d.get("%R", ""), d.get("%U", ""), d.get("%K", "")))
    return out


def parse_noteexpress(text: str) -> list[dict]:
    rx = re.compile(r"^\{([^}]+)\}:\s?(.*)$")
    out = []
    for b in _blocks(text, re.compile(r"^\{Reference Type\}:")):
        d = _tagged(b, rx)
        if not d.get("Title"):
            continue
        out.append(_rec(d.get("Title"), _authors(d.get("Author", "")), _year(d.get("Year", "")),
                        d.get("Journal") or d.get("Secondary Title") or d.get("Publisher", ""), d.get("Abstract", ""),
                        _kind(d.get("Reference Type", "")), d.get("DOI", ""), d.get("URL", ""), d.get("Keywords", ""),
                        d.get("Fund", "")))
    return out


def parse_custom(text: str) -> list[dict]:
    """知网「自定义」导出：SrcDatabase-来源库: 期刊 / Title-题名: … / Fund-基金: …"""
    rx = re.compile(r"^([A-Za-z]+)-[^:：]{1,10}[:：]\s?(.*)$")
    out = []
    for b in _blocks(text, re.compile(r"^SrcDatabase-")):
        d = _tagged(b, rx)
        if not d.get("Title"):
            continue
        out.append(_rec(d.get("Title"), _authors(d.get("Author", "")), _year(d.get("Year", "") or d.get("PubTime", "")),
                        d.get("Source", ""), d.get("Summary", ""), _kind(d.get("SrcDatabase", "")), d.get("DOI", ""),
                        d.get("Link", ""), d.get("Keyword", ""), d.get("Fund", "")))
    return out


def parse_ris(text: str) -> list[dict]:
    rx = re.compile(r"^([A-Z][A-Z0-9])  -\s?(.*)$")
    out = []
    for b in _blocks(text, re.compile(r"^TY  -")):
        d = _tagged(b, rx)
        title = d.get("TI") or d.get("T1")
        if not title:
            continue
        out.append(_rec(title, _authors(d.get("AU", "") or d.get("A1", "")), _year(d.get("PY", "") or d.get("Y1", "")),
                        d.get("T2") or d.get("JO") or d.get("JF") or d.get("PB", ""), d.get("AB", ""), _kind(d.get("TY", "")),
                        d.get("DO", ""), d.get("UR", ""), d.get("KW", "")))
    return out


_GB = re.compile(r"^\s*(?:\[\d+\]|\d+[.、])?\s*(?P<au>[^.．]{1,80}?)[.．]\s*(?P<ti>.+?)\[(?P<t>[A-Z](?:/OL)?)\][.．]?\s*"
                 r"(?P<src>[^,，.．]{1,60})[,，.．]?\s*(?P<rest>.*)$")


def parse_gbt(text: str) -> list[dict]:
    out = []
    for ln in text.splitlines():
        m = _GB.match(ln.strip())
        if not m:
            continue
        t = m.group("t")[0]
        kind = {"J": "期刊论文", "D": "学位论文", "C": "会议论文", "M": "图书", "N": "报纸"}.get(t, "其他")
        src = m.group("src")
        if t == "D":
            src = re.split(r"[:：]", src)[-1]
        out.append(_rec(m.group("ti"), _authors(m.group("au").replace("等", "")), _year(m.group("rest")) or _year(src),
                        src, kind=kind))
    return out


PARSERS = (("Refworks", re.compile(r"^RT\s", re.M), parse_refworks),
           ("EndNote", re.compile(r"^%0\s", re.M), parse_endnote),
           ("NoteExpress", re.compile(r"^\{Reference Type\}:", re.M), parse_noteexpress),
           ("知网自定义", re.compile(r"^SrcDatabase-", re.M), parse_custom),
           ("RIS", re.compile(r"^TY  -", re.M), parse_ris),
           ("GB/T 7714 引文", re.compile(r"\[[JDCMN](?:/OL)?\]"), parse_gbt))


def parse_works(path: Path) -> tuple[list[dict], str]:
    text = read_text_file(path)
    for name, probe, fn in PARSERS:
        if probe.search(text):
            recs = [r for r in fn(text) if r["题目"]]
            if recs:
                return recs, name
    raise ImportError_(f"「{path.name}」看不出是知网导出的文献。请在知网勾选文献 → 导出与分析 → 导出文献，选 Refworks、EndNote、"
                       f"NoteExpress 或「自定义」（勾上摘要和基金），导出成 .txt 再导入")


def funds_to_projects(recs: list[dict]) -> list[dict]:
    """从文献的基金字段里认出国家社科基金项目。"""
    out = []
    for r in recs:
        for piece in re.split(r"[;；]", r.get("基金") or ""):
            if not re.search(r"国家社会科学基金|国家社科基金", piece):
                continue
            m = PROJECT_NO.search(piece)
            kind = next((k for k in KINDS if k in piece), "") or (_code_kind(m) if m else "")
            out.append({"批准号": m.group(0) if m else "", "类别": kind, "名称": "", "学科": "",
                        "年份": 2000 + int(m.group(1)) if m else None, "来源": f"文献「{r['题目'][:40]}」的基金标注",
                        "相关成果": r["题目"]})
    return out


def _code_kind(m) -> str:
    letters = m.group(2).lstrip("&")
    if letters.startswith("ZD"):
        return "重大"
    return _KIND_CODE.get(letters[:1], "")


_HEAD = {"批准号": ("项目批准号", "批准号", "立项号", "项目编号"), "名称": ("项目名称", "课题名称", "名称", "题目"),
         "类别": ("项目类别", "类别", "项目类型"), "学科": ("学科分类", "学科", "学科类别"), "年份": ("立项时间", "立项年份", "年度", "年份")}


def _rows_xlsx(path: Path) -> list[list[str]]:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return [[_clean(c) for c in r] for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _rows_text(text: str) -> list[list[str]]:
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return []
    sample = "\n".join(lines[:5])
    if "\t" in sample:
        return [[_clean(c) for c in ln.split("\t")] for ln in lines]
    if sample.count(",") >= 2 * min(5, len(lines)):
        return [[_clean(c) for c in r] for r in csv.reader(io.StringIO("\n".join(lines)))]
    return [[_clean(ln)] for ln in lines]


def parse_projects(path: Path) -> list[dict]:
    suf = path.suffix.lower()
    if suf == ".xls":
        raise ImportError_("老版 .xls 读不了，请在 Excel / WPS 里另存为 .xlsx 或 .csv")
    rows = _rows_xlsx(path) if suf == ".xlsx" else _rows_text(read_text_file(path))
    if not rows:
        raise ImportError_(f"「{path.name}」是空的")
    head = rows[0]
    col = {k: next((i for i, h in enumerate(head) if h in names), None) for k, names in _HEAD.items()}
    out = []
    if col["名称"] is not None:
        for r in rows[1:]:
            get = lambda k: r[col[k]] if col[k] is not None and col[k] < len(r) else ""  # noqa: E731
            name = get("名称")
            if not name:
                continue
            no = get("批准号")
            m = PROJECT_NO.search(no or "")
            out.append({"批准号": no, "类别": get("类别"), "名称": name, "学科": get("学科"),
                        "年份": _year(get("年份")) or (2000 + int(m.group(1)) if m else None), "来源": path.name})
        return out
    for r in rows:
        line = " ".join(x for x in r if x)
        m = PROJECT_NO.search(line)
        rest = PROJECT_NO.sub(" ", line)
        kind = next((k for k in KINDS if re.search(k + r"(?:项目)?", rest)), "") or (_code_kind(m) if m else "")
        chunks = sorted(re.findall(r"[^\s\t,，|｜]{6,}", rest), key=len, reverse=True)
        name = next((c for c in chunks if re.search(r"[㐀-鿿]{4,}", c) and not re.fullmatch(r"[\d\-/.年月日]+", c)), "")
        if not name:
            continue
        name = re.sub(r"^(?:(?:国家社科基金)?(?:" + "|".join(KINDS) + r")项目)[:：]?", "", name)
        out.append({"批准号": m.group(0) if m else "", "类别": kind, "名称": name, "学科": "",
                    "年份": (2000 + int(m.group(1))) if m else _year(line), "来源": path.name})
    if not out:
        raise ImportError_(f"「{path.name}」里没认出项目。每行一个项目（批准号、类别、项目名称，空格或 Tab 分开），"
                           f"或带「项目名称」表头的 Excel / CSV")
    return out


def merge_projects(old: list[dict], new: list[dict]) -> tuple[list[dict], int]:
    def key(p):
        return p.get("批准号") or re.sub(r"\W", "", p.get("名称") or "")

    store = {key(p): p for p in old}
    added = 0
    for p in new:
        k = key(p)
        if not k:
            continue
        if k in store:
            for f in ("名称", "类别", "学科", "年份"):
                if not store[k].get(f) and p.get(f):
                    store[k][f] = p[f]
            continue
        store[k] = p
        added += 1
    nxt = max([int(p["编号"][1:]) for p in store.values() if p.get("编号")] + [0]) + 1
    for p in store.values():
        if not p.get("编号"):
            p["编号"] = f"P{nxt}"
            nxt += 1
    return sorted(store.values(), key=lambda p: int(p["编号"][1:])), added


def project_line(p: dict) -> str:
    bits = [p.get("批准号") or "", f"{p['类别']}项目" if p.get("类别") else "", str(p.get("年份") or ""), p.get("学科") or ""]
    head = "　".join(b for b in bits if b)
    name = p.get("名称") or (f"（名称未知，见于成果《{p['相关成果']}》的基金标注）" if p.get("相关成果") else "（名称未知）")
    return f"{p['编号']}　{name}" + (f"（{head}）" if head else "")


_CJK = re.compile(r"[㐀-鿿]")


# ---------- 引用格式和检索结果.md（评审、初稿两个技能共用） ----------

def work_short(w: dict) -> str:
    au = w.get("作者") or []
    if au and _CJK.search(au[0]):
        return f"{au[0]}{'等' if len(au) > 1 else ''}（{w.get('年份') or '年份不详'}）"
    return ref_short(w)


def work_full(w: dict) -> str:
    au = w.get("作者") or []
    if not (au and _CJK.search(au[0])):
        return ref_full(w)
    who = "，".join(au[:3]) + ("等" if len(au) > 3 else "")
    s = f"{who}. {w['题目']}. {w.get('来源') or ''}{'，' if w.get('来源') else ''}{w.get('年份') or ''}"
    return s.strip(" .，")


def project_short(p: dict) -> str:
    name = p.get("名称") or "名称未知"
    return f"《{name}》（{p.get('批准号') or (str(p.get('年份') or '') + '年')}）"


LEAD_REVIEW = ("意见和新意对比里提到的文献、同类项目只能来自这里：文献写编号（L3）或 DOI，同类项目写编号（P2）。"
               "没有相近的就如实写「未发现」。")


def render_search(data: dict, lead: str = LEAD_REVIEW) -> str:
    works = [w for w in data.get("works", []) if not w.get("本稿")]
    selfs = [w for w in data.get("works", []) if w.get("本稿")]
    projects = data.get("projects", [])
    imports = data.get("imports", [])
    out = ["# 检索和导入结果", "", lead, ""]
    wi = [x for x in imports if x["类型"] == "文献"]
    pi = [x for x in imports if x["类型"] == "项目"]
    out.append("知网导入：" + ("；".join(f"「{x['文件']}」{x.get('格式', '')} {x['条数']} 条" for x in wi) if wi else "（没有）"))
    out.append("")
    out.append("同类项目清单：" + ("；".join(f"「{x['文件']}」{x['条数']} 项" for x in pi) if pi else
                             "（没有导入。只有从知网文献基金标注里认出的项目）" if projects else "（没有）"))
    out.append("")
    if data.get("queries"):
        out += [f"外文检索：{data.get('起始年份', '')} 年至今的 OpenAlex 和 Semantic Scholar，只发送了关键词。检索词："
                + "；".join(f"「{q}」" for q in data["queries"]), ""]
    if data.get("notes"):
        out += ["检索时的情况：" + "；".join(data["notes"]), ""]
    if selfs:
        out += ["疑似本课题自己的成果（题目几乎一样），已排除：" + "；".join(f"{w['题目']}（{w.get('年份')}）" for w in selfs), ""]

    out += ["---", "", f"## 国家社科基金同类项目（{len(projects)} 项）", ""]
    if projects:
        out += [f"- {project_line(p)}" for p in projects] + [""]
    else:
        out += ["没有导入。请到国家社科基金项目数据库按关键词查近五年立项，复制结果后用 import --projects 导入。", ""]

    out += ["---", "", f"## 文献（{len(works)} 篇）", ""]
    for w in works:
        au = w.get("作者") or []
        out.append(f"### {w['编号']}　{w['题目']}")
        out.append("")
        meta = [("、" if au and _CJK.search(au[0]) else ", ").join(au[:4]) + (" 等" if len(au) > 4 else ""),
                str(w.get("年份") or ""), w.get("来源") or "", w.get("类型") or "",
                "知网导入" if "知网导入" in (w.get("数据库") or []) else f"被引 {w.get('被引') or 0}"]
        out.append("　".join(m for m in meta if m))
        out.append("")
        if w.get("DOI"):
            out.append(f"DOI：{w['DOI']}")
        elif w.get("链接"):
            out.append(f"链接：{w['链接']}")
        if w.get("基金"):
            out.append(f"基金：{w['基金']}")
        out.append(f"来源：{'；'.join(w.get('检索词') or [])}")
        out.append("")
        ab = w.get("摘要") or ""
        out.append(("摘要：" + (ab[:1500] + "…" if len(ab) > 1500 else ab)) if ab else "摘要：（没有摘要，只能看题目判断）")
        out.append("")
    return "\n".join(out)
