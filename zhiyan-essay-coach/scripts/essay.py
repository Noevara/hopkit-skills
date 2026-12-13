"""作文批改：本机数字数、看结构、出批改单，核对批改单里引的句子是不是原文、分数加得对不对。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk

RUB = {
    "小学": [("内容", 40, "写的是不是题目要的；事情说清楚没有；有没有自己看到、听到、想到的"), ("条理", 25, "先后顺序清楚；分段合理；开头结尾和中间接得上"),
           ("语句", 25, "句子通顺、完整；用词准确；标点用对"), ("书写", 10, "错别字、格式（开头空两格、标点占格）")],
    "初中": [("内容", 40, "切题；中心清楚；材料具体，有细节"), ("结构", 20, "层次清楚；详略得当；过渡自然"), ("语言", 25, "通顺、准确；有自己的表达"), ("规范", 15, "字数、错别字、标点、格式")],
    "高考": [("审题立意", 25, "符合题意和任务要求；立意明确"), ("内容", 25, "材料充实、贴切；论证或叙述站得住"), ("结构", 15, "完整、有层次，不是模板套出来的"),
           ("语言", 20, "准确、流畅、有分寸"), ("深度", 10, "分析到因果、条件、反面，不是喊口号"), ("规范", 5, "字数、标题、错别字、标点")],
}
WORDS = {"小学": (300, 600), "初中": (500, 800), "高考": (800, 1200)}
TYPO = {"在接再厉": "再接再厉", "迫不急待": "迫不及待", "穿流不息": "川流不息", "一愁莫展": "一筹莫展", "谈笑风声": "谈笑风生", "按步就班": "按部就班", "再所不惜": "在所不惜",
        "甘败下风": "甘拜下风", "自抱自弃": "自暴自弃", "走头无路": "走投无路", "名列前矛": "名列前茅", "默守成规": "墨守成规", "世外桃园": "世外桃源", "不径而走": "不胫而走", "必竟": "毕竟", "既使": "即使", "己经": "已经", "竞然": "竟然"}
RANK = re.compile(r"(?:全班|全年级|班级|年级)?(?:排名|名次|第\s*\d+\s*名|倒数|前\s*\d+\s*名)")
QUOTE = re.compile(r"[「『]([^」』]+)[」』]")
MODEL = 40  # 批改单里替孩子写的示范句最多这么长


def load(p):
    f = hk.need_file(p, ".txt", ".md", ".docx")
    return f, hk.read_text(f)


def grade(g):
    if g not in RUB:
        raise hk.UserError("--grade 填：" + "、".join(RUB))
    return g


def sents(t):
    return [s.strip() for s in re.findall(r"[^。！？!?…\n]+[。！？!?…]*[”」』]?", t) if s.strip()]


def flat(s):
    return re.sub(r"\s", "", s)


def cmd_rubric(a):
    for g in ([grade(a.grade)] if a.grade else RUB):
        print(f"## {g}（满分 100）")
        for n, w, d in RUB[g]:
            print(f"- {n} {w} 分：{d}")
        print()
    print("这是本技能自己的量表，不是考试院的评分细则。老师有自己的量表，按老师的来。")


def stat(t, g):
    ps = [p.strip() for p in t.splitlines() if p.strip() and not p.lstrip().startswith("#")]
    if len(ps) > 1 and len(ps[0]) <= 20 and not re.search(r"[。！？，!?]", ps[0]):
        ps = ps[1:]  # 第一行是题目
    body = "".join(ps)
    n = len(flat(body))
    lo, hi = WORDS[g]
    L = [f"- 正文 {n} 字（连标点），{len(ps)} 段：" + "、".join(str(len(flat(p))) for p in ps) + " 字"]
    if n < lo or n > hi:
        L.append(f"- 字数不在常见的 {lo}～{hi} 字内，以题目要求为准")
    if len(ps) >= 3 and n:
        for nm, p in (("开头", ps[0]), ("结尾", ps[-1])):
            if len(flat(p)) / n > 0.3:
                L.append(f"- {nm}占了 {round(len(flat(p)) / n * 100)}%，中间可能写得不够")
    if len(ps) < 3:
        L.append("- 少于 3 段，看看要不要分段")
    ss = sents(body)
    long = [s for s in ss if len(flat(s)) > 60]
    if long:
        L.append(f"- {len(long)} 句超过 60 字：" + "；".join(s[:18] + "…" for s in long[:3]))
    st = Counter(s[:2] for s in ss if len(s) > 4)
    rep = [(k, c) for k, c in st.items() if c >= 3 and c * 4 >= len(ss)]
    if rep:
        L.append("- 开头相同的句子多：" + "、".join(f"「{k}」{c} 句" for k, c in rep))
    ty = [f"{k}→{v}" for k, v in TYPO.items() if k in t]
    if ty:
        L.append("- 可能的错字（请对照原作）：" + "、".join(ty))
    for o, c in (("“", "”"), ("《", "》"), ("（", "）")):
        if t.count(o) != t.count(c):
            L.append(f"- {o}{c} 不成对")
    return L, ss


def cmd_stat(a):
    f, t = load(a.file)
    print("\n".join(stat(t, grade(a.grade))[0]))


def cmd_sheet(a):
    f, t = load(a.file)
    g = grade(a.grade)
    info, ss = stat(t, g)
    L = [f"# 作文批改单（{g}）", "", "> 给家长和老师用。分数是参考，不排名次。", "", "## 程序数出来的", "", *info, "", "## 打分", "", "| 项目 | 满分 | 得分 | 理由（引原句） |", "|---|---|---|---|"]
    L += [f"| {n} | {w} | 【待填】 | 【待填】 |" for n, w, _ in RUB[g]]
    L += [f"| 合计 | {sum(w for _, w, _ in RUB[g])} | 【待填】 | |", "", "## 写得好的（至少两处，引原句）", "", "- 「【待填】」：【待填】", "", "## 最该改的（不超过三处）", "",
          "- 「【待填】」：问题是【待填】；可以问孩子：【待填】", "", "## 问孩子的问题（3～5 个，由孩子自己回答、自己改）", "", "1. 【待填】", "", "## 原文句子编号", ""]
    L += [f"{i}. {s}" for i, s in enumerate(ss, 1)]
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-批改单.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print(f"已写：{out}")


def cmd_verify(a):
    _, sh = load(a.sheet)
    _, t = load(a.file)
    sh = sh.split("\n## 原文句子编号")[0]
    src, must = flat(t), []
    if "【待填】" in sh:
        must.append(f"还有 {sh.count('【待填】')} 处【待填】")
    for q in QUOTE.findall(sh):
        if "【待填】" not in q and flat(q).rstrip("。！？…") not in src:
            must.append(f"引的「{q[:30]}」不是原文里的句子")
    got, full, total = 0, 0, None
    for ln in sh.splitlines():
        c = [x.strip() for x in ln.strip().strip("|").split("|")]
        if not ln.strip().startswith("|") or len(c) < 3 or not re.fullmatch(r"\d+", c[1]):
            continue
        if not re.fullmatch(r"\d+(?:\.\d+)?", c[2]):
            continue
        v = float(c[2])
        if c[0] == "合计":
            total = v
            continue
        got, full = got + v, full + int(c[1])
        if v > int(c[1]):
            must.append(f"{c[0]} 给了 {c[2]}，超过满分 {c[1]}")
    if total is None and "【待填】" not in sh:
        must.append("没有合计分")
    if total is not None and abs(total - got) > 1e-6:
        must.append(f"各项加起来是 {got:g}，合计写的是 {total:g}")
    sh = sh.replace("分数是参考，不排名次。", "")
    if RANK.search(sh):
        must.append(f"不写名次：「{RANK.search(sh)[0]}」")
    for m in re.finditer(r"(?:改成|改为|示范|可以写成|范文)[：:]?\s*[“「\"]?([^。\n]*(?:。[^。\n]+)*)", sh):
        if len(flat(m[1])) > MODEL:
            must.append(f"替孩子写了 {len(flat(m[1]))} 字（最多 {MODEL} 字的一句示范）：{m[1][:24]}…　改成问题，让孩子自己写")
    print("\n".join(["必须改："] + [f"- {x}" for x in must] if must else ["核对通过：引的都是原句，分数加得对，没有名次。"]))
    return 1 if must else 0


def cmd_docx(a):
    from zy_docx import md_to_docx
    f, t = load(a.file)
    if "【待填】" in t:
        raise hk.UserError("批改单还有【待填】，填完、verify 通过再出 Word")
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_suffix(".docx"))
    md_to_docx(re.sub(r"(?m)^>\s?(?!>)", "", t.split("\n## 原文句子编号")[0]), out, kind="resume")
    print(f"已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="essay.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("rubric", help="看量表"); c.add_argument("grade", nargs="?")
    for n, h in (("stat", "数字数、看结构"), ("sheet", "出批改单")):
        c = s.add_parser(n, help=h); c.add_argument("file"); c.add_argument("--grade", required=True); c.add_argument("--out")
    c = s.add_parser("verify", help="核对批改单"); c.add_argument("sheet"); c.add_argument("file")
    c = s.add_parser("docx", help="批改单出 Word"); c.add_argument("file"); c.add_argument("--out")
    return hk.run(p, {"rubric": cmd_rubric, "stat": cmd_stat, "sheet": cmd_sheet, "verify": cmd_verify, "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
