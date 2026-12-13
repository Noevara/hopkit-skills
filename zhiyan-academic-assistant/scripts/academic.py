"""学术助手：本机体检论文稿、排时间表、找对应的技能。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

STAGES = [("选题和文献摸底", 10), ("开题报告和技术路线", 12), ("数据收集", 25), ("数据分析和作图", 15),
          ("写初稿", 20), ("修改、润色、自查", 10), ("排版和参考文献核验", 4), ("答辩或投稿准备", 4)]


def expand(s):
    out = []
    for part in re.split(r"[,，;；、]", s):
        m = re.fullmatch(r"\s*(\d+)\s*(?:[-–—~～]\s*(\d+))?\s*", part)
        if m:
            a, b = int(m[1]), int(m[2] or m[1])
            if 0 < a <= b <= a + 200:
                out += range(a, b + 1)
    return out


def check(text):
    issues, info = [], []
    lines = text.splitlines()
    ref_at = next((i for i in range(len(lines) - 1, -1, -1)
                   if re.fullmatch(r"#*\s*(参考文献|references|bibliography)\s*[:：]?", lines[i].strip(), re.I)), None)
    body = "\n".join(lines[:ref_at] if ref_at is not None else lines)
    refs = []
    if ref_at is not None:
        for ln in lines[ref_at + 1:]:
            if re.match(r"#|(附录|致谢|appendix|acknowledg)", ln.strip(), re.I):
                break
            m = re.match(r"\s*[\[［](\d+)[\]］]", ln)
            if m:
                refs.append(int(m[1]))
    cn, en = len(re.findall(r"[一-鿿]", body)), len(re.findall(r"[A-Za-z]+(?:[-'][A-Za-z]+)*", body))
    info.append(f"正文约 {cn} 个汉字、{en} 个英文词")

    cited = []
    for m in re.finditer(r"[\[［]([\d\s,，;；、\-–—~～]+)[\]］]", body):
        cited += expand(m[1])
    if ref_at is None:
        issues.append(("必须看", "没找到单独一行的「参考文献」标题"))
    elif refs:
        info.append(f"参考文献 {len(refs)} 条，正文引用到 {len(set(cited))} 条")
        miss, unused = sorted(set(cited) - set(refs)), sorted(set(refs) - set(cited))
        if miss:
            issues.append(("必须改", f"正文引用了、文末没有：{miss}"))
        if unused:
            issues.append(("必须看", f"文末列了、正文没引用：{unused}"))
        dup = sorted({r for r in refs if refs.count(r) > 1})
        if dup:
            issues.append(("必须改", f"文末编号重复：{dup}"))
        first = list(dict.fromkeys(cited))
        if cited and first != sorted(first):
            issues.append(("建议看", "引用编号不是按首次出现的顺序排的（顺序编码制要求按顺序）"))
    else:
        info.append("文末参考文献不是 [1] 这种编号（可能是著者-年份制，或 Word 自动编号），没有核对引用")

    for kind, pat in (("图", r"图"), ("表", r"表"), ("Figure", r"(?:Figure|Fig\.?)"), ("Table", r"Table")):
        cap = re.findall(rf"^\s*{pat}\s*(\d+(?:[-.]\d+)?)[\s:：.．　]+\S", body, re.M)
        if not cap:
            continue
        for n in sorted({c for c in cap if cap.count(c) > 1}):
            issues.append(("必须看", f"{kind} {n} 的题注出现了 {cap.count(n)} 次（也可能是正文句子以「{kind} {n}」开头）"))
        for n in dict.fromkeys(cap):
            if len(re.findall(rf"{pat}\s*{re.escape(n)}(?![\d]|[-.]\d)", body)) < 2:
                issues.append(("必须看", f"{kind} {n} 只有题注，正文里没有提到"))
        plain = sorted({int(c) for c in cap if c.isdigit()})
        gap = sorted(set(range(1, plain[-1] + 1)) - set(plain)) if plain else []
        if gap:
            issues.append(("必须看", f"{kind}编号不连续，缺 {gap}"))

    m = re.search(r"^#*\s*摘\s*要\s*[:：]?\s*(.*?)(?=^#*\s*(?:关键词|关键字))", body, re.S | re.M)
    if m:
        n = len(re.findall(r"[一-鿿]", m[1]))
        info.append(f"中文摘要约 {n} 字")
        if not 150 <= n <= 1200:
            issues.append(("建议看", f"中文摘要 {n} 字，期刊一般 200～400 字，学位论文按学校要求"))
    k = re.search(r"关键[词字]\s*[:：]\s*(.+)", body)
    if k:
        ks = [x for x in re.split(r"[;；,，、\s]+", k[1].strip()) if x]
        if not 3 <= len(ks) <= 8:
            issues.append(("建议看", f"关键词 {len(ks)} 个，一般 3～8 个"))
    for i, ln in enumerate(lines, 1):
        if re.search(r"TODO|XXX|待补|待填|此处插入|【.{0,8}(待|补|填).{0,8}】|\?\?\?|？？？|错误!未找到引用源|Error! Reference", ln):
            issues.append(("必须改", f"第 {i} 段有没写完的标记：{ln.strip()[:40]}"))
    long = [(i, s) for i, ln in enumerate(lines[:ref_at], 1) for s in re.split(r"[。！？]", ln)
            if len(re.findall(r"[一-鿿]", s)) > 100]
    for i, s in long[:8]:
        issues.append(("建议看", f"第 {i} 段有超过 100 字的长句：{s.strip()[:24]}…"))
    if len(long) > 8:
        issues.append(("建议看", f"超过 100 字的长句共 {len(long)} 句，上面只列了 8 句"))
    return info, issues


def cmd_check(a):
    f = hk.need_file(a.file, ".docx", ".md", ".txt")
    info, issues = check(hk.read_text(f))
    out = hk.new_path(f.with_name(f.stem + "-体检.md"))
    L = [f"# 论文体检：{f.name}", "", *[f"- {x}" for x in info], ""]
    for lv in ("必须改", "必须看", "建议看"):
        xs = [t for g, t in issues if g == lv]
        if xs:
            L += [f"## {lv}（{len(xs)}）", "", *[f"- {x}" for x in xs], ""]
    if not issues:
        L.append("这几项没查出问题。")
    L += ["", "> 只查结构、编号和引用对应，不判断内容对不对，也不联网核对文献真假。"]
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L))
    print(f"\n报告：{out}")


def cmd_plan(a):
    try:
        end = dt.date.fromisoformat(a.deadline)
        start = dt.date.fromisoformat(a.start) if a.start else dt.date.today()
    except ValueError:
        raise hk.UserError("日期写成 2027-05-20 这样")
    days = (end - start).days
    if days < 14:
        raise hk.UserError(f"从 {start} 到 {end} 只有 {days} 天，不够排全流程，直接列要做的事吧")
    tot, cur, acc = sum(w for _, w in STAGES), start, 0
    L = [f"# 论文时间表（{start} 到 {end}，共 {days} 天）", "", "| 阶段 | 开始 | 结束 | 天数 |", "|---|---|---|---|"]
    for name, w in STAGES:
        acc += w
        stop = start + dt.timedelta(days=round(days * acc / tot))
        L.append(f"| {name} | {cur} | {stop} | {(stop - cur).days} |")
        cur = stop
    L += ["", "按一般比例倒排，导师和学院的节点（开题、预答辩、送审）以通知为准，有冲突就改表。"]
    out = hk.new_path(Path(a.out).expanduser())
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="academic.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("check", help="体检论文稿（docx / md / txt）")
    c.add_argument("file")
    c = s.add_parser("plan", help="按截止日倒排时间表")
    c.add_argument("--deadline", required=True)
    c.add_argument("--start")
    c.add_argument("--out", default="论文时间表.md")
    return hk.run(p, {"check": cmd_check, "plan": cmd_plan}, argv)


if __name__ == "__main__":
    sys.exit(main())
