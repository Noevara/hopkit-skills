"""工作总结：本机从周报、日报、记录里按日期汇总时间线，核对总结里的数字有没有出处。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

KINDS = (".docx", ".md", ".txt", ".csv")
DATE = re.compile(r"(?P<y>(?:19|20)\d{2})\s*[年./-]\s*(?P<m>\d{1,2})\s*[月./-]\s*(?P<d>\d{1,2})\s*日?")
SHORT = re.compile(r"(?<![\d./-])(?P<m>\d{1,2})\s*月\s*(?P<d>\d{1,2})\s*[日号]")
NUM = re.compile(r"\d+(?:[.,]\d+)*\s*(?:%|％|万|亿|千|元|人|次|个|篇|场|家|件|台|天|小时|月|分|倍|项|份|户|单|期)?")
VAGUE = ["较好地完成", "圆满完成", "取得了一定", "一定的成绩", "不断提升", "进一步加强", "积极参与", "认真学习", "稳步推进", "有效提高", "显著提升", "大幅提升", "得到了一致好评", "受到广泛好评"]
OUT = {
    "年终总结": ["一、今年做成的几件事（每件：做了什么、结果、我的作用）", "二、没做好的和原因", "三、学到的", "四、明年的安排（事、时间、怎么算完成）"],
    "季度总结": ["一、本季度目标和完成情况（对照着写）", "二、没完成的和原因", "三、下季度安排"],
    "述职报告": ["一、岗位和职责", "二、履职情况（按职责一条一条写，有数字有事例）", "三、问题和不足", "四、下一步打算"],
    "转正总结": ["一、入职以来做的事", "二、学会了什么、还不会什么", "三、对照岗位要求的差距", "四、转正后的安排"],
    "个人总结": ["一、做了什么", "二、结果怎么样", "三、不足", "四、下一步"],
}


def find_date(ln, year):
    m = DATE.search(ln)
    try:
        if m:
            return dt.date(int(m["y"]), int(m["m"]), int(m["d"]))
        m = SHORT.search(ln)
        if m and year:
            return dt.date(year, int(m["m"]), int(m["d"]))
    except ValueError:
        pass
    return None


def gather(paths):
    fs = []
    for x in paths:
        p = Path(x).expanduser()
        if p.is_dir():
            fs += sorted(y for y in p.rglob("*") if y.is_file() and y.suffix.lower() in KINDS and not y.name.startswith(("~$", ".")))
        else:
            fs.append(hk.need_file(x, *KINDS))
    if not fs:
        raise hk.UserError("没有找到 docx、md、txt、csv 文件")
    return fs


def day(s):
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        raise hk.UserError(f"日期写成 2026-01-31 这样：{s}")


def cmd_collect(a):
    lo, hi = day(a.start) if a.start else None, day(a.end) if a.end else None
    year = (hi or lo).year if (hi or lo) else None
    dated, loose, names = [], [], []
    for k, f in enumerate(gather(a.paths), 1):
        names.append(f"S{k} {f.name}")
        cur = find_date(f.stem, year)
        for ln in hk.read_text(f).splitlines():
            t = ln.strip().lstrip("#-*• ").strip()
            if not t:
                continue
            d = find_date(t, year)
            if d:
                cur = d
                rest = SHORT.sub("", DATE.sub("", t)).strip(" ：:，,、-（）()周星期一二三四五六日天")
                if not rest:
                    continue
            (dated if cur else loose).append((cur, f"S{k}", t))
    inside = [x for x in dated if (not lo or x[0] >= lo) and (not hi or x[0] <= hi)]
    L = ["# 工作时间线", "", "- 范围：" + (f"{lo or '最早'} 到 {hi or '最晚'}" if lo or hi else "全部"),
         f"- 有日期的 {len(dated)} 条，范围内 {len(inside)} 条；没有日期的 {len(loose)} 条", "- 没写年份的日期按" + (f" {year} 年算" if year else "没有日期处理（没给 --from / --to）"), ""]
    last = None
    for d, s, t in sorted(inside, key=lambda x: x[0]):
        if (d.year, d.month) != last:
            last = (d.year, d.month)
            L += ["", f"## {d.year} 年 {d.month} 月", ""]
        L.append(f"- {d.isoformat()} 〔{s}〕{t}")
    if loose:
        L += ["", "## 没有日期的", ""] + [f"- 〔{s}〕{t}" for _, s, t in loose[:200]]
        if len(loose) > 200:
            L.append(f"- （共 {len(loose)} 条，只列前 200 条）")
    L += ["", "## 来源", ""] + [f"- {n}" for n in names]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("工作时间线.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L[:8]) + f"\n…\n已写：{out}")


def cmd_outline(a):
    k = a.kind or "个人总结"
    if k not in OUT:
        raise hk.UserError("有这几种：" + "、".join(OUT))
    print(f"# {k}\n\n" + "\n\n".join(f"## {x}\n\n【待填写】" for x in OUT[k]))


def nums(t):
    t = SHORT.sub("", DATE.sub("", t))
    return [re.sub(r"\s", "", m[0]) for m in NUM.finditer(t)]


def digits(t):
    """文字里的数字，去掉日期和千分位"""
    t = re.sub(r"(?<=\d),(?=\d{3})", "", SHORT.sub("", DATE.sub("", t)))
    return set(re.findall(r"\d+(?:\.\d+)?", t))


def cmd_check(a):
    t = hk.read_text(hk.need_file(a.file, ".docx", ".md", ".txt"))
    tl = hk.read_text(hk.need_file(a.timeline, ".md", ".txt", ".docx"))
    tl = tl.split("\n## 来源\n")[0]
    tl = re.sub(r"〔S\d+〕", "", "\n".join(x for x in tl.splitlines() if x.startswith("- ") and "〔S" in x))
    known = digits(tl)
    notes = hk.read_text(hk.need_file(a.notes, ".md", ".txt", ".docx")) if a.notes else ""
    known |= digits(notes)
    must, better = [], []
    if "【待" in t:
        must.append(f"还有 {t.count('【待')} 处【待…】没填")
    for i, ln in enumerate((x for x in t.splitlines() if x.strip()), 1):
        if ln.lstrip().startswith("#"):
            continue
        for n in dict.fromkeys(nums(ln)):
            v = re.sub(r"[^\d.]", "", n).strip(".")
            if v and v not in known and not re.fullmatch(r"(19|20)\d{2}", v):
                must.append(f"第 {i} 行「{n}」在时间线和补充里找不到：{ln.strip()[:40]}")
        hit = [w for w in VAGUE if w in ln]
        if hit:
            better.append(f"第 {i} 行「{'、'.join(hit)}」：换成做了什么、结果是多少")
    n = len(re.sub(r"[\s#*|>-]", "", t))
    L = [f"字数 {n}" + (f"（要求 {a.words}，差 {n - a.words:+d}）" if a.words else ""), "", "必须核对：", *([f"- {x}" for x in must] or ["- 没有"]),
         "", "建议改：", *([f"- {x}" for x in better] or ["- 没有"]), "", "数字对上了只说明材料里出现过，是不是用对了地方要本人看一遍。"]
    print("\n".join(L))
    return 1 if must else 0


def cmd_docx(a):
    from zy_docx import md_to_docx
    f = hk.need_file(a.file, ".md", ".txt")
    t = hk.read_text(f)
    if "【待" in t:
        print(f"⚠ 还有 {t.count('【待')} 处【待…】")
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_suffix(".docx"))
    md_to_docx(re.sub(r"(?m)^>\s?(?!>)", "", t), out, kind="letter")
    print(f"已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="summary.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("collect", help="从周报、日报汇总时间线"); c.add_argument("paths", nargs="+"); c.add_argument("--from", dest="start"); c.add_argument("--to", dest="end"); c.add_argument("--out")
    c = s.add_parser("outline", help="提纲"); c.add_argument("kind", nargs="?")
    c = s.add_parser("check", help="核对总结里的数字"); c.add_argument("file"); c.add_argument("timeline"); c.add_argument("--notes"); c.add_argument("--words", type=int)
    c = s.add_parser("docx", help="Markdown 出 Word"); c.add_argument("file"); c.add_argument("--out")
    return hk.run(p, {"collect": cmd_collect, "outline": cmd_outline, "check": cmd_check, "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
