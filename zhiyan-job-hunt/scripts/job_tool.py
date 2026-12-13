"""求职与职业规划：改后简历的事实核对、offer 比较表、Markdown 导出 Word。

  facts 改后简历.md --source 原简历（打码版）.md [--source 补充经历.md ...]
        列出改后简历里新出现、原材料里找不到的数字、日期、技能词、单位名；退出码 0 没有，2 有
  offers 比较.json                 写「offer比较.md」和「offer比较.csv」（Excel 能直接打开）
  docx 简历.md [--kind resume]      导出 Word
  doctor                           检查环境
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

# ---------------------------------------------------------------- 事实核对

_NUM = re.compile(r"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*(%|％|万|千|百|亿|k|K|w|W)?")
_DATE = re.compile(r"((?:19|20)\d{2})\s*(?:[年./\-]\s*(\d{1,2})\s*月?)?")
_LATIN = re.compile(r"(?<![A-Za-z0-9])([A-Za-z][A-Za-z0-9+#.\-]*[A-Za-z0-9+#]|[A-Za-z]{2,})(?![A-Za-z0-9])")
_CODE = re.compile(r"[〔【\[][^〔〕【】\[\]\s]{1,8}?\d+[〕】\]]")
_COMMON_LATIN = {"and", "or", "the", "of", "to", "in", "for", "with", "on", "at", "by", "a", "an", "is", "as", "cv", "jd",
                 "hr", "ok", "vs", "etc", "eg", "ie", "pdf", "md", "word", "excel", "ppt", "star", "email", "tel", "id"}
_HEADER_WORDS = {"education", "experience", "skills", "projects", "awards", "summary", "profile", "work", "internship",
                 "publications", "languages", "certifications", "honors", "objective", "contact"}


def _norm(s: str) -> str:
    return unicodedata.normalize("NFKC", s)


def _num_key(v: str, unit: str | None) -> str:
    v = v.lstrip("0") or "0"
    if "." in v:
        v = v.rstrip("0").rstrip(".")
    u = (unit or "").lower().replace("％", "%")
    if u == "w":
        u = "万"
    return v + u


def _facts(text: str) -> list[tuple[int, str, str]]:
    """[(位置, 类别, 值)]"""
    t = _CODE.sub(lambda m: " " * len(m.group()), _norm(text))
    out, taken = [], []
    for m in _DATE.finditer(t):
        if m[2]:
            out.append((m.start(), "日期", f"{m[1]}-{int(m[2]):02d}"))
            taken.append((m.start(), m.end()))
        elif re.fullmatch(r"(?:19|20)\d{2}", m[0].strip()):
            out.append((m.start(), "年份", m[1]))
            taken.append((m.start(), m.end()))
    for m in _NUM.finditer(t):
        if any(a <= m.start() < b for a, b in taken):
            continue
        v = m[1]
        if "." not in v and int(v) <= 3 and not m[2]:
            continue
        out.append((m.start(), "数字", _num_key(v, m[2])))
    for m in _LATIN.finditer(t):
        w = m[1]
        if w.lower() in _COMMON_LATIN or w.lower() in _HEADER_WORDS or len(w) < 2:
            continue
        out.append((m.start(), "英文词", w))
    for f in zp.detect(t):
        if f.kind == "单位":
            out.append((f.start, "单位", f.value))
    return out


def _bare(v: str) -> str:
    return re.match(r"[\d.]+", v)[0]


def check_facts(draft: str, sources: list[str]) -> list[tuple[int, str, str, str]]:
    """改后简历里每个数字、日期、英文词、单位名，原材料里有没有。"""
    have: dict[str, set] = {"日期": set(), "年份": set(), "数字": set(), "英文词": set(), "单位": set()}
    for t in sources:
        for _, kind, v in _facts(t):
            have[kind].add(v.lower())
            if kind == "日期":
                have["年份"].add(v[:4])
            if kind == "数字":
                have["数字"].add(_bare(v))
    flat = re.sub(r"\s+", "", _norm("\n".join(sources))).lower()
    lines = draft.splitlines()
    out, seen = [], set()
    for pos, kind, v in _facts(draft):
        key = (kind, v.lower())
        if key in seen:
            continue
        seen.add(key)
        if kind == "数字":
            found = v.lower() in have["数字"] or _bare(v) in have["数字"]
        elif kind in ("英文词", "单位"):
            found = v.lower() in have[kind] or re.sub(r"\s+", "", v).lower() in flat
        else:
            found = v in have[kind]
        if not found:
            line = draft.count("\n", 0, pos) + 1
            out.append((line, kind, v, lines[line - 1].strip()[:60] if line <= len(lines) else ""))
    return out


def read_any(p: Path) -> str:
    try:
        doc = zp.read_doc(p)
    except zp.Unsupported as e:
        raise SystemExit(f"读不了「{p.name}」：{e}")
    return "\n".join(u.text for u in doc.units if not u.marks_only)

# ---------------------------------------------------------------- offer 比较


def _f(v, default=0.0) -> float:
    if v in (None, ""):
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().lower().replace(",", "")
    mult = 1
    if s.endswith(("k", "千")):
        mult, s = 1000, s[:-1]
    elif s.endswith(("w", "万")):
        mult, s = 10000, s[:-1]
    try:
        return float(s) * mult
    except ValueError:
        return default


def compare(data: dict) -> tuple[list[str], list[list], list[str]]:
    offers = data.get("offers") or []
    if len(offers) < 2:
        raise SystemExit("至少要两个 offer 才能比较。")
    w = {"薪资": 4, "通勤": 2, "成长": 3, "稳定": 2, **(data.get("weights") or {})}
    rows, notes = [], []
    for o in offers:
        monthly = _f(o.get("月薪"))
        months = _f(o.get("月数"), 12)
        cash = monthly * months + _f(o.get("年终奖")) + _f(o.get("每月补贴")) * 12 + _f(o.get("签字费"))
        base = _f(o.get("公积金基数"), monthly)
        hf = base * _f(o.get("公积金比例")) * 2 * 12
        commute = _f(o.get("单程通勤分钟")) * 2 * _f(o.get("每周到岗天"), 5) * 52 / 60
        work = _f(o.get("每周工时"), 40) * 50
        hourly = cash / (work + commute) if work + commute else 0
        if not o.get("来源"):
            notes.append(f"「{o.get('名称', '?')}」没写数字的来源（offer 邮件、HR 口头、JD），请补上。")
        rows.append({"o": o, "cash": cash, "hf": hf, "commute": commute, "hourly": hourly})
    cmax = max(r["cash"] for r in rows) or 1
    cmin = min(r["commute"] for r in rows)
    for r in rows:
        s_pay = 5 * r["cash"] / cmax
        s_com = 5 if r["commute"] == 0 else 5 * (cmin or r["commute"]) / r["commute"]
        s_grow = min(5.0, max(0.0, _f(r["o"].get("成长"), 3)))
        s_stab = min(5.0, max(0.0, _f(r["o"].get("稳定"), 3)))
        total = sum(w.values()) or 1
        r["score"] = (s_pay * w["薪资"] + s_com * w["通勤"] + s_grow * w["成长"] + s_stab * w["稳定"]) / total
        r["parts"] = (s_pay, s_com, s_grow, s_stab)
    head = ["offer", "年现金总包", "公积金（个人+公司）/年", "通勤 小时/年", "折算时薪", "薪资分", "通勤分", "成长分（你打的）",
            "稳定分（你打的）", f"加权总分（权重 薪资{w['薪资']} 通勤{w['通勤']} 成长{w['成长']} 稳定{w['稳定']}）", "来源", "备注"]
    table = []
    for r in sorted(rows, key=lambda r: -r["score"]):
        o = r["o"]
        table.append([o.get("名称", ""), round(r["cash"]), round(r["hf"]), round(r["commute"]), round(r["hourly"], 1),
                      *[round(x, 1) for x in r["parts"]], round(r["score"], 2), o.get("来源", ""), o.get("备注", "")])
    return head, table, notes


def write_compare(path: Path) -> tuple[Path, Path]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    head, table, notes = compare(data)
    md = ["# offer 比较", "",
          "> 年现金总包 = 月薪 × 月数 + 年终奖 + 每月补贴 × 12 + 签字费；折算时薪 = 年现金总包 ÷（每周工时 × 50 周 + 一年通勤小时）。",
          "> 薪资分、通勤分按几个 offer 互相比；成长分、稳定分是你自己打的。总分只是帮你看清自己在意什么，最后由你决定。", "",
          "| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    md += ["| " + " | ".join(str(c) for c in row) + " |" for row in table]
    if notes:
        md += ["", "**要补的：**", *[f"- {n}" for n in notes]]
    out_md = path.with_name("offer比较.md")
    out_csv = path.with_name("offer比较.csv")
    out_md.write_text("\n".join(md) + "\n", encoding="utf-8")
    with open(out_csv, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([head, *table])
    return out_md, out_csv

# ---------------------------------------------------------------- 命令行


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="job_tool.py")
    sub = ap.add_subparsers(dest="cmd", required=True)
    f = sub.add_parser("facts")
    f.add_argument("draft")
    f.add_argument("--source", action="append", required=True)
    o = sub.add_parser("offers")
    o.add_argument("file")
    d = sub.add_parser("docx")
    d.add_argument("file")
    d.add_argument("--kind", default="resume", choices=["resume", "letter"])
    d.add_argument("--out")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)

    if a.cmd == "doctor":
        try:
            import docx  # noqa: F401
            print("python-docx：可用")
        except ImportError:
            print("python-docx：没装（导出 Word 用不了）")
        return 0
    if a.cmd == "facts":
        draft = read_any(Path(a.draft).expanduser())
        srcs = [read_any(Path(s).expanduser()) for s in a.source]
        hits = check_facts(draft, srcs)
        if not hits:
            print("改后简历里的数字、日期、技能词、单位名，在原材料里都找得到。")
            return 0
        print(f"有 {len(hits)} 处在原材料里找不到，逐条问用户：是真的就让用户补进「补充经历」，不是就删掉。")
        for line, kind, v, ctx in hits:
            print(f"- 第 {line} 行 {kind}「{v}」：{ctx}")
        return 2
    if a.cmd == "offers":
        md, c = write_compare(Path(a.file).expanduser())
        print(f"已写：{md}\n      {c}")
        print(md.read_text(encoding="utf-8"))
        return 0
    if a.cmd == "docx":
        from zy_docx import md_to_docx
        p = Path(a.file).expanduser()
        out = Path(a.out).expanduser() if a.out else p.with_suffix(".docx")
        md_to_docx(zp.read_text_file(p)[0], out, a.kind)
        print(f"已导出：{out}")
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
